"""Unit tests for Module A: Multi-Source Excel/CSV Ingestion & Lineage Tagging."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import openpyxl

from src.ingestion import ingest_store_directory, parse_store_from_filename, scan_store_files
from src.models import ValidationConfig


def _default_cfg() -> ValidationConfig:
    return ValidationConfig(period_start=date(2026, 11, 23), period_end=date(2026, 11, 29))


def test_scan_ignores_lock_and_generated_files(tmp_path: Path) -> None:
    (tmp_path / "S001_Orchard.xlsx").write_bytes(b"dummy")
    (tmp_path / "~$S001_Orchard.xlsx").write_bytes(b"lock")
    (tmp_path / ".hidden.xlsx").write_bytes(b"hidden")
    (tmp_path / "Master_Sales_Report_20261129.xlsx").write_bytes(b"report")
    sub = tmp_path / "region_east"
    sub.mkdir()
    (sub / "S013_Tampines.csv").write_text("a,b\n1,2\n", encoding="utf-8")

    found = [p.name for p in scan_store_files(tmp_path)]
    assert found == ["S001_Orchard.xlsx", "S013_Tampines.csv"]


def test_parse_store_from_filename_handles_underscores() -> None:
    roster = {"S004": {"Store_ID": "S004", "Store_Name": "VivoCity HarbourFront", "Region": "Central"}}
    sid, sname = parse_store_from_filename("S004_VivoCity_Weekly_20261129.xlsx", roster)
    assert sid == "S004"
    assert sname == "VivoCity HarbourFront"


def test_banner_skipping_hidden_sheet_and_alias_mapping(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws_hidden = wb.active
    ws_hidden.title = "Sales"
    ws_hidden.sheet_state = "hidden"
    ws_hidden.append(["Txn_ID", "Shop Code", "Date", "Item_Code", "Qty", "Price", "Revenue"])
    ws_hidden.append(["WRONG-HIDDEN", "S001", "2026-11-24", "SKU-1", 1, 10.0, 10.0])

    ws_notes = wb.create_sheet("Cover_Notes")
    ws_notes.append(["Store manager weekly notes - not transaction data"])

    ws_tx = wb.create_sheet("Transactions")
    ws_tx.append(["ORCHARD ION WEEKLY POS REPORT"])
    ws_tx.append(["Generated on Sunday Evening"])
    ws_tx.append([])
    # Row 4 is actual header
    ws_tx.append(["Receipt No", "Outlet_ID", "Order_Date", "Barcode", "Dept", "Sold_Qty", "Selling_Price", "Promo_Deduction", "Total_Amount"])
    # Row 5 is first data row
    ws_tx.append(["TXN-9001", "S001", date(2026, 11, 25), "SKU-101", "Snacks", 3, 4.50, 0.50, 13.00])
    ws_tx.append([None, None, None, None, None, None, None, None, None])  # Blank trailing row

    fpath = tmp_path / "S001_Orchard.xlsx"
    wb.save(fpath)

    cfg = _default_cfg()
    cfg.enabled_rules["R9"] = False
    df, manifests, excs, _ = ingest_store_directory(tmp_path, cfg)

    assert len(excs) == 0
    assert len(df) == 1
    row = df.iloc[0]
    assert row["Transaction_ID"] == "TXN-9001"
    assert row["Store_ID"] == "S001"
    assert row["Sale_Date"] == "2026-11-25"
    assert row["SKU_Code"] == "SKU-101"
    assert row["Category"] == "Snacks"
    assert row["Quantity"] == 3
    assert float(row["Unit_Price"]) == 4.50
    assert float(row["Discount"]) == 0.50
    assert float(row["Reported_Sales"]) == 13.00
    assert row["Source_File"] == "S001_Orchard.xlsx"
    assert row["Source_Sheet"] == "Transactions"
    assert int(row["Original_Row_Num"]) == 5
    assert manifests[0].header_row == 4


def test_r1_missing_core_column_logs_exception(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    # Missing Reported_Sales and Unit_Price
    ws.append(["Transaction_ID", "Store_ID", "Sale_Date", "SKU_Code", "Quantity"])
    ws.append(["TXN-1", "S002", "2026-11-24", "SKU-1", 2])
    wb.save(tmp_path / "S002_Broken.xlsx")

    cfg = _default_cfg()
    df, manifests, excs, _ = ingest_store_directory(tmp_path, cfg)

    assert len(df) == 0
    assert manifests[0].ingestion_status == "STRUCTURAL_ERROR_R1"
    assert len(excs) == 1
    assert excs[0].rule_id == "R1"
    assert "Unit_Price" in excs[0].diagnostic_message
    assert "Reported_Sales" in excs[0].diagnostic_message
