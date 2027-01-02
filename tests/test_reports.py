"""Integration tests for Module C & Module D (Excel Workbooks, PowerPoint Deck & Per-Store Dispatch Packs)."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import openpyxl
import pandas as pd
from pptx import Presentation

from src.models import ValidationConfig
from src.pipeline import run_consolidation_pipeline
from src.report_excel import export_store_dispatch_packs, generate_anomaly_audit_workbook


def test_end_to_end_deliverables_structure_and_formulas(tmp_path: Path) -> None:
    in_dir = tmp_path / "inputs"
    out_dir = tmp_path / "outputs"
    in_dir.mkdir()

    roster_csv = tmp_path / "roster.csv"
    roster_csv.write_text(
        "Store_ID,Store_Name,Region\nS001,Orchard Ion,Central\nS002,Marina Bay Sands,Central\n",
        encoding="utf-8",
    )

    # Create S001 with 2 clean rows and 1 math error row; leave S002 missing to trigger R9
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append(["Transaction_ID", "Store_ID", "Sale_Date", "SKU_Code", "Category", "Quantity", "Unit_Price", "Discount", "Reported_Sales"])
    ws.append(["TXN-1", "S001", "2026-11-23", "SKU-1", "Snacks", 2, 5.00, 0.00, 10.00])
    ws.append(["TXN-2", "S001", "2026-11-24", "SKU-1", "Snacks", 1, 5.00, 0.00, 5.00])
    ws.append(["TXN-ERR", "S001", "2026-11-25", "SKU-1", "Snacks", 3, 5.00, 0.00, 99.00])
    wb.save(in_dir / "S001_Orchard.xlsx")

    cfg = ValidationConfig(
        period_start=date(2026, 11, 23),
        period_end=date(2026, 11, 29),
        roster_path=roster_csv,
    )
    res = run_consolidation_pipeline(in_dir, out_dir, cfg)

    master_path = res.output_files["master_report"]
    audit_path = res.output_files["audit_list"]
    pptx_path = res.output_files["management_pptx"]

    assert master_path.exists()
    assert audit_path.exists()
    assert pptx_path.exists()

    # Inspect Master Sales Workbook
    m_wb = openpyxl.load_workbook(master_path, data_only=False)
    assert m_wb.sheetnames == ["Executive_Summary", "Master_Sales_Data", "Store_File_Manifest"]

    ws_exec = m_wb["Executive_Summary"]
    assert str(ws_exec["B5"].value).startswith("=SUM(")
    assert "SUMIFS" in str(ws_exec["E5"].value)
    assert "COUNTIF" in str(ws_exec["H5"].value)

    ws_data = m_wb["Master_Sales_Data"]
    assert ws_data.freeze_panes == "A2"
    assert ws_data.max_row == 4  # 1 header + 3 transactions
    m_wb.close()

    # Inspect Anomaly Audit Workbook (1 R4 row error + 1 R9 missing S002 error = 2)
    a_wb = openpyxl.load_workbook(audit_path, data_only=True)
    assert "Actionable_Anomalies" in a_wb.sheetnames
    assert a_wb["Actionable_Anomalies"].max_row == 3
    a_wb.close()

    # Inspect Management Review PowerPoint
    prs = Presentation(str(pptx_path))
    assert len(prs.slides) == 5


def test_highlight_escalation_and_per_store_dispatch_packs(tmp_path: Path) -> None:
    in_dir = tmp_path / "inputs"
    out_dir = tmp_path / "outputs"
    in_dir.mkdir()

    roster_csv = tmp_path / "roster.csv"
    roster_csv.write_text(
        "Store_ID,Store_Name,Region\nS001,Orchard Ion,Central\nS002,Marina Bay Sands,Central\n",
        encoding="utf-8",
    )

    wb1 = openpyxl.Workbook()
    ws1 = wb1.active
    ws1.title = "Sales"
    ws1.append(["Transaction_ID", "Store_ID", "Sale_Date", "SKU_Code", "Category", "Quantity", "Unit_Price", "Discount", "Reported_Sales"])
    ws1.append(["TXN-H1", "S001", "2026-11-23", "SKU-VIP", "Luxury", 2, 400.00, 0.00, 800.00])
    wb1.save(in_dir / "S001_Orchard.xlsx")

    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.title = "Sales"
    ws2.append(["Transaction_ID", "Store_ID", "Sale_Date", "SKU_Code", "Category", "Quantity", "Unit_Price", "Discount", "Reported_Sales"])
    ws2.append(["TXN-E2", "S002", "2026-11-24", "SKU-REG", "Snacks", 2, 10.00, 0.00, 99.00])  # R4 math error
    wb2.save(in_dir / "S002_MBS.xlsx")

    cfg = ValidationConfig(
        period_start=date(2026, 11, 23),
        period_end=date(2026, 11, 29),
        roster_path=roster_csv,
    )
    cfg.watchlist.enabled = True
    cfg.watchlist.severity = "HIGHLIGHT"
    cfg.watchlist.watch_skus = ["SKU-VIP"]

    res = run_consolidation_pipeline(in_dir, out_dir, cfg)
    assert res.kpis["highlight_count"] == 1
    assert res.kpis["error_count"] == 1
    assert res.kpis["total_exposure"] == 879.0  # $800.00 W1 spotlight + $79.00 R4 math discrepancy

    # Verify HIGHLIGHT styling in Master_Sales_Data and W1 summary in Anomaly_Audit_List
    m_wb = openpyxl.load_workbook(res.output_files["master_report"], data_only=True)
    ws_data = m_wb["Master_Sales_Data"]
    statuses = [ws_data.cell(r, 15).value for r in range(2, ws_data.max_row + 1)]
    assert "HIGHLIGHT" in statuses
    m_wb.close()

    # Export store-isolated dispatch packs and verify data privacy isolation (S001 never sees S002)
    dispatch_dir = out_dir / "store_dispatches"
    packs = export_store_dispatch_packs(res.anomalies_df, cfg, dispatch_dir, date_tag="20261129")
    assert len(packs) == 2
    s001_pack = [p for p in packs if p.name.startswith("S001_")][0]
    d_wb = openpyxl.load_workbook(s001_pack, data_only=True)
    ws_d = d_wb["S001_Corrections"]
    assert ws_d.max_row == 5  # Rows 1-2 banner, Row 4 header, Row 5 single S001 finding
    assert ws_d.cell(5, 6).value == "TXN-H1"
    headers = [ws_d.cell(4, c).value for c in range(1, ws_d.max_column + 1)]
    assert "Store_Manager_Reply" in headers
    d_wb.close()


def test_anomaly_audit_source_link_hyperlink(tmp_path: Path) -> None:
    input_dir = tmp_path / "stores"
    input_dir.mkdir()
    source = input_dir / "S001_Orchard.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append(["Transaction_ID", "Store_ID", "Sale_Date", "SKU_Code", "Quantity", "Unit_Price", "Reported_Sales"])
    ws.append(["TXN-S001-00001", "S001", "2026-11-24", "SKU-1001", 1, 10.0, 10.0])
    wb.save(source)
    wb.close()

    anomalies = pd.DataFrame(
        [{
            "Scope": "ROW",
            "Store_ID": "S001",
            "Store_Name": "Orchard Ion",
            "Severity": "ERROR",
            "Triggered_Rules": "R4",
            "Diagnostic_Message": "[R4] test",
            "Recommended_Action": "Review",
            "Source_File": source.name,
            "Source_Sheet": "Sales",
            "Original_Row_Num": 2,
            "Transaction_ID": "TXN-S001-00001",
            "Sale_Date": "2026-11-24",
            "SKU_Code": "SKU-1001",
            "Category": "Snacks",
            "Quantity": 1,
            "Unit_Price": 10.0,
            "Discount": 0.0,
            "Reported_Sales": 10.0,
            "Impact_Amount": 0.0,
            "Review_Status": "Pending Review",
            "Auditor_Note": "",
        }]
    )
    cfg = ValidationConfig(period_start=date(2026, 11, 23), period_end=date(2026, 11, 29))
    out = tmp_path / "Anomaly_Audit_List.xlsx"
    generate_anomaly_audit_workbook(anomalies, cfg, out, input_dir=input_dir)
    audit_wb = openpyxl.load_workbook(out, data_only=False)
    ws_a = audit_wb["Actionable_Anomalies"]
    headers = [ws_a.cell(1, c).value for c in range(1, ws_a.max_column + 1)]
    link_col = headers.index("Source_Link") + 1
    formula = str(ws_a.cell(2, link_col).value)
    assert formula.startswith('=HYPERLINK("file:///')
    assert "#Sales!A2" in formula

