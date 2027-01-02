"""Module C & D1: Master Sales Analytical Workbook & Anomaly Audit List Excel Generators."""

from __future__ import annotations

import io
import math
import re
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.models import ALL_RULE_IDS, ValidationConfig, load_default_rules_json

# Corporate Palette
NAVY_HEADER_FILL = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
SUBHEADER_FILL = PatternFill(start_color="2C5282", end_color="2C5282", fill_type="solid")
KPI_BG_FILL = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
ZEBRA_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

HIGHLIGHT_ROW_FILL = PatternFill(start_color="EDE9FE", end_color="EDE9FE", fill_type="solid")
ERROR_ROW_FILL = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
WARNING_ROW_FILL = PatternFill(start_color="FCF3CF", end_color="FCF3CF", fill_type="solid")
PASS_BADGE_FILL = PatternFill(start_color="D5F5E3", end_color="D5F5E3", fill_type="solid")
TOP5_FILL = PatternFill(start_color="D5F5E3", end_color="D5F5E3", fill_type="solid")
BOTTOM5_FILL = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
TOTAL_ROW_FILL = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")

FONT_BANNER = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
FONT_SUBBANNER = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
FONT_SECTION = Font(name="Calibri", size=12, bold=True, color="1B365D")
FONT_TBL_HEADER = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_KPI_TITLE = Font(name="Calibri", size=9, bold=True, color="4A5568")
FONT_KPI_VAL = Font(name="Calibri", size=15, bold=True, color="1B365D")
FONT_KPI_SUB = Font(name="Calibri", size=8, italic=True, color="718096")
FONT_BODY = Font(name="Calibri", size=10, color="1A202C")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="1A202C")

THIN_GRAY = Side(border_style="thin", color="CBD5E0")
MED_NAVY = Side(border_style="medium", color="1B365D")
CARD_BORDER = Border(left=THIN_GRAY, right=THIN_GRAY, top=MED_NAVY, bottom=THIN_GRAY)
CELL_BORDER = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
TOTAL_BORDER = Border(top=THIN_GRAY, bottom=MED_NAVY, left=THIN_GRAY, right=THIN_GRAY)

DAYS_ORDER = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
_COL_LETTERS_17: tuple[str, ...] = tuple(get_column_letter(i) for i in range(1, 18))
_XML_ESCAPE_TABLE = str.maketrans(
    {
        "&": "&amp;",
        "<": "&lt;",
        ">": "&gt;",
        **{chr(c): None for c in (*range(0, 9), 11, 12, *range(14, 32))},
    }
)
_ERR_MARKER = "__ERR_STYLE_PROBE__"


def _build_source_hyperlink(
    source_file: str,
    source_sheet: str,
    original_row: Any,
    input_dir: Path | None,
    master_report_path: Path | None,
) -> str:
    """Build an Excel/WPS HYPERLINK formula for a source row or aggregate fallback."""
    def _uri(path: Path) -> str:
        return path.resolve().as_posix()

    row_num = 1
    try:
        row_num = max(1, int(str(original_row).strip()))
    except (TypeError, ValueError):
        pass

    if input_dir is not None and source_file and source_file not in ("MISSING_SUBMISSION", "AGGREGATE_TIER4"):
        source_path = input_dir / source_file
        if source_path.exists():
            suffix = source_path.suffix.lower()
            if suffix in (".xlsx", ".xls") and source_sheet and source_sheet != "N/A":
                target = f"file:///{_uri(source_path)}#{source_sheet}!A{row_num}"
            else:
                target = f"file:///{_uri(source_path)}#A{row_num}"
            return f'=HYPERLINK("{target}","Open source")'

    if master_report_path is not None and master_report_path.exists():
        target = f"file:///{_uri(master_report_path)}#Master_Sales_Data!A1"
        return f'=HYPERLINK("{target}","Open Master_Sales_Data fallback")'

    return "Open source unavailable — use Master_Sales_Data fallback"


def _df_to_rows(df: pd.DataFrame) -> list[list[Any]]:
    """Convert a DataFrame to native Python rows (NaN -> None, numpy scalars -> Python types)."""
    if df.empty:
        return []
    obj = df.astype(object)
    obj = obj.where(obj.notna(), None)
    return obj.values.tolist()


def _set_col_widths(ws: Any, widths: dict[int, float]) -> None:
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def _build_master_sheetdata_xml(
    row1_xml: str,
    rows: list[list[Any]],
    hl_style_attr: str,
    err_style_attr: str,
    warn_style_attr: str,
) -> str:
    """Serialize 60,000+ Master_Sales_Data rows into OpenXML <sheetData> in ~1 second."""
    if not rows:
        return f"<sheetData>{row1_xml}</sheetData>"

    col_letters = _COL_LETTERS_17
    isfinite = math.isfinite
    xml_trans = _XML_ESCAPE_TABLE
    out_rows: list[str] = [row1_xml]

    for idx, row_vals in enumerate(rows, start=2):
        st = row_vals[14]  # Validation_Status column O
        if st == "PASS":
            s_attr = ""
        elif st == "HIGHLIGHT":
            s_attr = hl_style_attr
        elif st == "ERROR":
            s_attr = err_style_attr
        else:
            s_attr = warn_style_attr

        cells_xml: list[str] = []
        r_str = str(idx)
        for c_i, val in enumerate(row_vals):
            c_ref = f"{col_letters[c_i]}{r_str}"
            if val is None:
                if s_attr:
                    cells_xml.append(f'<c r="{c_ref}"{s_attr}/>')
                continue

            if isinstance(val, (int, float)) and not isinstance(val, bool):
                if isfinite(val):
                    cells_xml.append(f'<c r="{c_ref}"{s_attr}><v>{val}</v></c>')
                elif s_attr:
                    cells_xml.append(f'<c r="{c_ref}"{s_attr}/>')
                continue

            text = str(val).translate(xml_trans)
            if not text:
                if s_attr:
                    cells_xml.append(f'<c r="{c_ref}"{s_attr}/>')
                continue
            space_attr = ' xml:space="preserve"' if (text[0] == " " or text[-1] == " ") else ""
            cells_xml.append(
                f'<c r="{c_ref}"{s_attr} t="inlineStr"><is><t{space_attr}>{text}</t></is></c>'
            )

        out_rows.append(f'<row r="{r_str}">{"".join(cells_xml)}</row>')

    return f'<sheetData>{"".join(out_rows)}</sheetData>'


def _inject_fast_master_sheet(
    template_bytes: bytes,
    master_df: pd.DataFrame,
    last_row: int,
    output_path: Path,
) -> None:
    """Splice fast OpenXML <sheetData> into the openpyxl-generated Master_Sales_Data worksheet."""
    rows = _df_to_rows(master_df)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(io.BytesIO(template_bytes), "r") as zin:
        with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=1) as zout:
            for item in zin.infolist():
                raw = zin.read(item.filename)
                if item.filename == "xl/worksheets/sheet2.xml":
                    xml_text = raw.decode("utf-8")
                    if f'ref="A1:Q{last_row}"' in xml_text:
                        m_r1 = re.search(r'(<row r="1"\b.*?</row>)', xml_text, flags=re.DOTALL)
                        row1_xml = m_r1.group(1) if m_r1 else ""

                        m_a2 = re.search(r'<c r="A2"([^>]*)>', xml_text)
                        m_s2 = re.search(r'\bs="(\d+)"', m_a2.group(1)) if m_a2 else None
                        err_attr = f' s="{m_s2.group(1)}"' if m_s2 else ""

                        m_a3 = re.search(r'<c r="A3"([^>]*)>', xml_text)
                        m_s3 = re.search(r'\bs="(\d+)"', m_a3.group(1)) if m_a3 else None
                        warn_attr = f' s="{m_s3.group(1)}"' if m_s3 else ""

                        m_a4 = re.search(r'<c r="A4"([^>]*)>', xml_text)
                        m_s4 = re.search(r'\bs="(\d+)"', m_a4.group(1)) if m_a4 else None
                        hl_attr = f' s="{m_s4.group(1)}"' if m_s4 else err_attr

                        dim_end = f"A1:Q{last_row}" if rows else "A1:Q1"
                        xml_text = re.sub(
                            r'<dimension ref="[^"]+"/>',
                            f'<dimension ref="{dim_end}"/>',
                            xml_text,
                            count=1,
                        )
                        new_sd = _build_master_sheetdata_xml(row1_xml, rows, hl_attr, err_attr, warn_attr)
                        xml_text = re.sub(
                            r"<sheetData>.*?</sheetData>",
                            lambda _: new_sd,
                            xml_text,
                            count=1,
                            flags=re.DOTALL,
                        )
                        raw = xml_text.encode("utf-8")
                zout.writestr(item, raw)


def generate_master_sales_workbook(
    master_df: pd.DataFrame,
    manifest_df: pd.DataFrame,
    roster: dict[str, dict[str, str]],
    config: ValidationConfig,
    output_path: Path,
) -> Path:
    """
    Build Master_Sales_Report_YYYYMMDD.xlsx with 3 tabs:
      1. Executive_Summary (Live SUMIFS/COUNTIFS KPIs + 60-Store Pareto + Category + Day-of-Week)
      2. Master_Sales_Data (~60,000 rows with frozen panes, AutoFilter & conditional highlighting)
      3. Store_File_Manifest (60-store submission tracking)
    """
    wb = openpyxl.Workbook()
    ws_exec = wb.active
    ws_exec.title = "Executive_Summary"
    ws_data = wb.create_sheet(title="Master_Sales_Data")
    ws_man = wb.create_sheet(title="Store_File_Manifest")

    n_data_rows = len(master_df)
    last_row = max(2, n_data_rows + 1)

    # =========================================================================
    # TAB 2: Master_Sales_Data (Template header + style probes -> fast XML stream)
    # =========================================================================
    data_headers = list(master_df.columns) if len(master_df.columns) > 0 else [
        "Transaction_ID", "Store_ID", "Store_Name", "Sale_Date", "Day_of_Week",
        "SKU_Code", "Category", "Quantity", "Unit_Price", "Discount", "Reported_Sales",
        "Source_File", "Source_Sheet", "Original_Row_Num", "Validation_Status",
        "Triggered_Rules", "Diagnostic_Message",
    ]
    ws_data.append(data_headers)
    for col_idx in range(1, len(data_headers) + 1):
        cell = ws_data.cell(row=1, column=col_idx)
        cell.fill = NAVY_HEADER_FILL
        cell.font = FONT_TBL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws_data.row_dimensions[1].height = 26

    # Three tiny style-probe rows so openpyxl registers ERROR, WARNING & HIGHLIGHT fills in styles.xml
    ws_data.cell(row=2, column=1, value=_ERR_MARKER).fill = ERROR_ROW_FILL
    ws_data.cell(row=3, column=1, value="WARN_PROBE").fill = WARNING_ROW_FILL
    ws_data.cell(row=4, column=1, value="HL_PROBE").fill = HIGHLIGHT_ROW_FILL

    if n_data_rows > 0:
        data_range = f"A2:Q{last_row}"
        ws_data.conditional_formatting.add(
            data_range,
            FormulaRule(formula=['$O2="HIGHLIGHT"'], stopIfTrue=True, fill=HIGHLIGHT_ROW_FILL),
        )
        ws_data.conditional_formatting.add(
            data_range,
            FormulaRule(formula=['$O2="ERROR"'], stopIfTrue=True, fill=ERROR_ROW_FILL),
        )
        ws_data.conditional_formatting.add(
            data_range,
            FormulaRule(formula=['$O2="WARNING"'], stopIfTrue=True, fill=WARNING_ROW_FILL),
        )

    ws_data.freeze_panes = "A2"
    ws_data.auto_filter.ref = f"A1:Q{last_row}"
    _set_col_widths(
        ws_data,
        {
            1: 18, 2: 11, 3: 22, 4: 13, 5: 13, 6: 14, 7: 16,
            8: 11, 9: 12, 10: 11, 11: 15, 12: 26, 13: 15, 14: 16,
            15: 16, 16: 16, 17: 55,
        },
    )

    # =========================================================================
    # TAB 1: Executive_Summary (Live Excel Formulas linked to Master_Sales_Data)
    # =========================================================================
    ws_exec.views.sheetView[0].showGridLines = False

    ws_exec.merge_cells("B1:Q1")
    ws_exec["B1"] = "REGIONAL RETAIL OPERATIONS — WEEKLY SALES CONSOLIDATION & AUDIT SUMMARY"
    ws_exec["B1"].font = FONT_BANNER
    ws_exec["B1"].fill = NAVY_HEADER_FILL
    ws_exec["B1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_exec.row_dimensions[1].height = 32

    ws_exec.merge_cells("B2:Q2")
    gen_ts = datetime.now().strftime("%Y-%m-%d %H:%M")
    ws_exec["B2"] = (
        f"Reporting Period: {config.period_start.isoformat()} to {config.period_end.isoformat()}   |   "
        f"Rounding Tolerance: +/- ${config.rounding_tolerance:.2f}   |   "
        f"Generated: {gen_ts}"
    )
    ws_exec["B2"].font = FONT_SUBBANNER
    ws_exec["B2"].fill = SUBHEADER_FILL
    ws_exec["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_exec.row_dimensions[2].height = 20

    rng_sales = f"Master_Sales_Data!$K$2:$K${last_row}"
    rng_qty = f"Master_Sales_Data!$H$2:$H${last_row}"
    rng_status = f"Master_Sales_Data!$O$2:$O${last_row}"
    rng_store = f"Master_Sales_Data!$B$2:$B${last_row}"
    rng_cat = f"Master_Sales_Data!$G$2:$G${last_row}"
    rng_dow = f"Master_Sales_Data!$E$2:$E${last_row}"

    kpi_specs = [
        ("B", "C", "GROSS REPORTED SALES", f"=SUM({rng_sales})" if n_data_rows else "=0", "$#,##0.00", "All ingested rows"),
        ("E", "F", "CLEAN VALIDATED SALES", f'=SUMIFS({rng_sales},{rng_status},"PASS")' if n_data_rows else "=0", "$#,##0.00", "Strictly PASS rows"),
        ("H", "I", "CLEAN ORDERS", f'=COUNTIF({rng_status},"PASS")' if n_data_rows else "=0", "#,##0", f'=IFERROR("of "&COUNTA({rng_status})&" rows","0 rows")' if n_data_rows else "0 rows"),
        ("K", "L", "CLEAN UNITS SOLD", f'=SUMIFS({rng_qty},{rng_status},"PASS")' if n_data_rows else "=0", "#,##0", "Validated item volume"),
        ("N", "O", "AVG TRANSACTION VALUE", "=IFERROR(E5/H5,0)", "$#,##0.00", "Clean Sales / Clean Orders"),
        ("P", "Q", "DATA HEALTH SCORE", f'=IFERROR(H5/COUNTA({rng_status}),0)' if n_data_rows else "=0", "0.00%", "Clean row pass rate"),
    ]

    ws_exec.row_dimensions[4].height = 18
    ws_exec.row_dimensions[5].height = 28
    ws_exec.row_dimensions[6].height = 16

    for c_start, c_end, title, formula_str, num_fmt, subtitle in kpi_specs:
        ws_exec.merge_cells(f"{c_start}4:{c_end}4")
        ws_exec.merge_cells(f"{c_start}5:{c_end}5")
        ws_exec.merge_cells(f"{c_start}6:{c_end}6")

        ws_exec[f"{c_start}4"] = title
        ws_exec[f"{c_start}4"].font = FONT_KPI_TITLE
        ws_exec[f"{c_start}4"].alignment = Alignment(horizontal="center", vertical="center")

        ws_exec[f"{c_start}5"] = formula_str
        ws_exec[f"{c_start}5"].font = FONT_KPI_VAL
        ws_exec[f"{c_start}5"].number_format = num_fmt
        ws_exec[f"{c_start}5"].alignment = Alignment(horizontal="center", vertical="center")

        ws_exec[f"{c_start}6"] = subtitle
        ws_exec[f"{c_start}6"].font = FONT_KPI_SUB
        ws_exec[f"{c_start}6"].alignment = Alignment(horizontal="center", vertical="center")

        c1_idx = openpyxl.utils.column_index_from_string(c_start)
        c2_idx = openpyxl.utils.column_index_from_string(c_end)
        for r_i in (4, 5, 6):
            for c_i in range(c1_idx, c2_idx + 1):
                cell = ws_exec.cell(row=r_i, column=c_i)
                cell.fill = KPI_BG_FILL
                cell.border = CARD_BORDER if r_i == 4 else CELL_BORDER

    # Management Table 1: Full Store Performance Ranking
    ws_exec["B8"] = "1. Store Performance Ranking & Pareto Contribution (Top 5 Green / Bottom 5 Red)"
    ws_exec["B8"].font = FONT_SECTION

    if n_data_rows > 0:
        clean_mask = master_df["Validation_Status"] == "PASS"
        clean_sales_by_store = (
            pd.to_numeric(master_df.loc[clean_mask, "Reported_Sales"], errors="coerce")
            .fillna(0.0)
            .groupby(master_df.loc[clean_mask, "Store_ID"])
            .sum()
            .to_dict()
        )
        observed_names = master_df.groupby("Store_ID")["Store_Name"].first().to_dict()
    else:
        clean_sales_by_store = {}
        observed_names = {}

    all_store_ids = sorted(set(roster.keys()) | set(observed_names.keys()))
    if not all_store_ids:
        all_store_ids = ["S001"]

    ranked_stores = sorted(all_store_ids, key=lambda sid: (-clean_sales_by_store.get(sid, 0.0), sid))
    n_stores = len(ranked_stores)
    store_hdr_row = 9
    store_first_row = 10
    store_total_row = store_first_row + n_stores

    store_headers = [
        "Rank", "Store_ID", "Store_Name", "Gross Sales", "Clean Sales",
        "Revenue Share %", "Cumulative Pareto %", "Clean Orders", "Anomalies",
    ]
    for offset, h_text in enumerate(store_headers):
        cell = ws_exec.cell(row=store_hdr_row, column=2 + offset, value=h_text)
        cell.fill = NAVY_HEADER_FILL
        cell.font = FONT_TBL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws_exec.row_dimensions[store_hdr_row].height = 24

    for rank_idx, sid in enumerate(ranked_stores, start=1):
        r = store_first_row + rank_idx - 1
        sname = roster.get(sid, {}).get("Store_Name") or observed_names.get(sid, sid)

        ws_exec.cell(row=r, column=2, value=rank_idx).alignment = Alignment(horizontal="center")
        ws_exec.cell(row=r, column=3, value=sid).alignment = Alignment(horizontal="center")
        ws_exec.cell(row=r, column=4, value=sname)

        if n_data_rows > 0:
            ws_exec.cell(row=r, column=5, value=f"=SUMIFS({rng_sales},{rng_store},$C{r})")
            ws_exec.cell(row=r, column=6, value=f'=SUMIFS({rng_sales},{rng_store},$C{r},{rng_status},"PASS")')
            ws_exec.cell(row=r, column=7, value=f"=IFERROR(F{r}/$F${store_total_row},0)")
            ws_exec.cell(row=r, column=8, value=f"=SUM($G${store_first_row}:G{r})")
            ws_exec.cell(row=r, column=9, value=f'=COUNTIFS({rng_store},$C{r},{rng_status},"PASS")')
            ws_exec.cell(row=r, column=10, value=f'=COUNTIFS({rng_store},$C{r},{rng_status},"<>PASS")')
        else:
            for col_c in range(5, 11):
                ws_exec.cell(row=r, column=col_c, value=0)

        ws_exec.cell(row=r, column=5).number_format = "$#,##0.00"
        ws_exec.cell(row=r, column=6).number_format = "$#,##0.00"
        ws_exec.cell(row=r, column=7).number_format = "0.00%"
        ws_exec.cell(row=r, column=8).number_format = "0.00%"
        ws_exec.cell(row=r, column=9).number_format = "#,##0"
        ws_exec.cell(row=r, column=10).number_format = "#,##0"

        if rank_idx <= 5:
            row_fill = TOP5_FILL
        elif n_stores >= 10 and rank_idx > n_stores - 5:
            row_fill = BOTTOM5_FILL
        elif rank_idx % 2 == 0:
            row_fill = ZEBRA_FILL
        else:
            row_fill = None

        for col_c in range(2, 11):
            c_obj = ws_exec.cell(row=r, column=col_c)
            c_obj.font = FONT_BODY
            c_obj.border = CELL_BORDER
            if row_fill is not None:
                c_obj.fill = row_fill

    ws_exec.cell(row=store_total_row, column=2, value="")
    ws_exec.cell(row=store_total_row, column=3, value="TOTAL")
    ws_exec.cell(row=store_total_row, column=4, value=f"All {n_stores} Stores")
    ws_exec.cell(row=store_total_row, column=5, value=f"=SUM(E{store_first_row}:E{store_total_row - 1})").number_format = "$#,##0.00"
    ws_exec.cell(row=store_total_row, column=6, value=f"=SUM(F{store_first_row}:F{store_total_row - 1})").number_format = "$#,##0.00"
    ws_exec.cell(row=store_total_row, column=7, value=f"=SUM(G{store_first_row}:G{store_total_row - 1})").number_format = "0.00%"
    ws_exec.cell(row=store_total_row, column=8, value=1.0).number_format = "0.00%"
    ws_exec.cell(row=store_total_row, column=9, value=f"=SUM(I{store_first_row}:I{store_total_row - 1})").number_format = "#,##0"
    ws_exec.cell(row=store_total_row, column=10, value=f"=SUM(J{store_first_row}:J{store_total_row - 1})").number_format = "#,##0"
    for col_c in range(2, 11):
        tc = ws_exec.cell(row=store_total_row, column=col_c)
        tc.font = FONT_BOLD
        tc.fill = TOTAL_ROW_FILL
        tc.border = TOTAL_BORDER

    # Management Table 2: Category Sales Breakdown
    ws_exec["L8"] = "2. Category Sales Breakdown"
    ws_exec["L8"].font = FONT_SECTION

    categories = (
        sorted(master_df["Category"].fillna("Uncategorized").astype(str).unique().tolist())
        if n_data_rows > 0
        else ["Uncategorized"]
    )
    cat_hdr_row = 9
    cat_first_row = 10
    cat_total_row = cat_first_row + len(categories)
    cat_headers = ["Category", "Gross Sales", "Clean Sales", "Clean Units", "Share %", "Anomalies"]
    for offset, h_text in enumerate(cat_headers):
        cell = ws_exec.cell(row=cat_hdr_row, column=12 + offset, value=h_text)
        cell.fill = NAVY_HEADER_FILL
        cell.font = FONT_TBL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx_c, cat_name in enumerate(categories):
        r = cat_first_row + idx_c
        ws_exec.cell(row=r, column=12, value=cat_name)
        if n_data_rows > 0:
            ws_exec.cell(row=r, column=13, value=f"=SUMIFS({rng_sales},{rng_cat},$L{r})")
            ws_exec.cell(row=r, column=14, value=f'=SUMIFS({rng_sales},{rng_cat},$L{r},{rng_status},"PASS")')
            ws_exec.cell(row=r, column=15, value=f'=SUMIFS({rng_qty},{rng_cat},$L{r},{rng_status},"PASS")')
            ws_exec.cell(row=r, column=16, value=f"=IFERROR(N{r}/$N${cat_total_row},0)")
            ws_exec.cell(row=r, column=17, value=f'=COUNTIFS({rng_cat},$L{r},{rng_status},"<>PASS")')
        else:
            for col_c in range(13, 18):
                ws_exec.cell(row=r, column=col_c, value=0)

        ws_exec.cell(row=r, column=13).number_format = "$#,##0.00"
        ws_exec.cell(row=r, column=14).number_format = "$#,##0.00"
        ws_exec.cell(row=r, column=15).number_format = "#,##0"
        ws_exec.cell(row=r, column=16).number_format = "0.00%"
        ws_exec.cell(row=r, column=17).number_format = "#,##0"
        for col_c in range(12, 18):
            c_obj = ws_exec.cell(row=r, column=col_c)
            c_obj.font = FONT_BODY
            c_obj.border = CELL_BORDER
            if idx_c % 2 == 1:
                c_obj.fill = ZEBRA_FILL

    ws_exec.cell(row=cat_total_row, column=12, value="TOTAL")
    ws_exec.cell(row=cat_total_row, column=13, value=f"=SUM(M{cat_first_row}:M{cat_total_row - 1})").number_format = "$#,##0.00"
    ws_exec.cell(row=cat_total_row, column=14, value=f"=SUM(N{cat_first_row}:N{cat_total_row - 1})").number_format = "$#,##0.00"
    ws_exec.cell(row=cat_total_row, column=15, value=f"=SUM(O{cat_first_row}:O{cat_total_row - 1})").number_format = "#,##0"
    ws_exec.cell(row=cat_total_row, column=16, value=f"=SUM(P{cat_first_row}:P{cat_total_row - 1})").number_format = "0.00%"
    ws_exec.cell(row=cat_total_row, column=17, value=f"=SUM(Q{cat_first_row}:Q{cat_total_row - 1})").number_format = "#,##0"
    for col_c in range(12, 18):
        tc = ws_exec.cell(row=cat_total_row, column=col_c)
        tc.font = FONT_BOLD
        tc.fill = TOTAL_ROW_FILL
        tc.border = TOTAL_BORDER

    # Management Table 3: Day-of-Week Sales Trend Mon-Sun
    dow_title_row = cat_total_row + 3
    dow_hdr_row = dow_title_row + 1
    dow_first_row = dow_hdr_row + 1
    dow_total_row = dow_first_row + len(DAYS_ORDER)

    ws_exec.cell(row=dow_title_row, column=12, value="3. Day-of-Week Sales Trend (Mon - Sun)").font = FONT_SECTION
    dow_headers = ["Day of Week", "Clean Orders", "Clean Units", "Gross Sales", "Clean Sales", "Share %"]
    for offset, h_text in enumerate(dow_headers):
        cell = ws_exec.cell(row=dow_hdr_row, column=12 + offset, value=h_text)
        cell.fill = NAVY_HEADER_FILL
        cell.font = FONT_TBL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws_exec.row_dimensions[dow_hdr_row].height = 24

    for idx_d, day_name in enumerate(DAYS_ORDER):
        r = dow_first_row + idx_d
        ws_exec.cell(row=r, column=12, value=day_name)
        if n_data_rows > 0:
            ws_exec.cell(row=r, column=13, value=f'=COUNTIFS({rng_dow},$L{r},{rng_status},"PASS")')
            ws_exec.cell(row=r, column=14, value=f'=SUMIFS({rng_qty},{rng_dow},$L{r},{rng_status},"PASS")')
            ws_exec.cell(row=r, column=15, value=f"=SUMIFS({rng_sales},{rng_dow},$L{r})")
            ws_exec.cell(row=r, column=16, value=f'=SUMIFS({rng_sales},{rng_dow},$L{r},{rng_status},"PASS")')
            ws_exec.cell(row=r, column=17, value=f"=IFERROR(P{r}/$P${dow_total_row},0)")
        else:
            for col_c in range(13, 18):
                ws_exec.cell(row=r, column=col_c, value=0)

        ws_exec.cell(row=r, column=13).number_format = "#,##0"
        ws_exec.cell(row=r, column=14).number_format = "#,##0"
        ws_exec.cell(row=r, column=15).number_format = "$#,##0.00"
        ws_exec.cell(row=r, column=16).number_format = "$#,##0.00"
        ws_exec.cell(row=r, column=17).number_format = "0.00%"
        for col_c in range(12, 18):
            c_obj = ws_exec.cell(row=r, column=col_c)
            c_obj.font = FONT_BODY
            c_obj.border = CELL_BORDER
            if idx_d >= 5:
                c_obj.fill = KPI_BG_FILL

    ws_exec.cell(row=dow_total_row, column=12, value="WEEKLY TOTAL")
    ws_exec.cell(row=dow_total_row, column=13, value=f"=SUM(M{dow_first_row}:M{dow_total_row - 1})").number_format = "#,##0"
    ws_exec.cell(row=dow_total_row, column=14, value=f"=SUM(N{dow_first_row}:N{dow_total_row - 1})").number_format = "#,##0"
    ws_exec.cell(row=dow_total_row, column=15, value=f"=SUM(O{dow_first_row}:O{dow_total_row - 1})").number_format = "$#,##0.00"
    ws_exec.cell(row=dow_total_row, column=16, value=f"=SUM(P{dow_first_row}:P{dow_total_row - 1})").number_format = "$#,##0.00"
    ws_exec.cell(row=dow_total_row, column=17, value=f"=SUM(Q{dow_first_row}:Q{dow_total_row - 1})").number_format = "0.00%"
    for col_c in range(12, 18):
        tc = ws_exec.cell(row=dow_total_row, column=col_c)
        tc.font = FONT_BOLD
        tc.fill = TOTAL_ROW_FILL
        tc.border = TOTAL_BORDER

    _set_col_widths(
        ws_exec,
        {
            1: 3, 2: 8, 3: 12, 4: 24, 5: 16, 6: 16, 7: 15, 8: 18, 9: 14,
            10: 12, 11: 4, 12: 20, 13: 15, 14: 15, 15: 15, 16: 15, 17: 13,
        },
    )

    # =========================================================================
    # TAB 3: Store_File_Manifest
    # =========================================================================
    man_headers = list(manifest_df.columns) if not manifest_df.empty else [
        "Store_ID", "Store_Name", "Region", "Source_File", "Source_Sheet",
        "Header_Row_Detected", "Total_Rows", "Passed_Rows", "Warning_Rows",
        "Error_Rows", "Flagged_Rows", "Ingestion_Status", "Notes",
    ]
    ws_man.append(man_headers)
    for col_idx in range(1, len(man_headers) + 1):
        c_obj = ws_man.cell(row=1, column=col_idx)
        c_obj.fill = NAVY_HEADER_FILL
        c_obj.font = FONT_TBL_HEADER
        c_obj.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws_man.row_dimensions[1].height = 26

    for r_idx, row_tuple in enumerate(_df_to_rows(manifest_df), start=2):
        ws_man.append(row_tuple)
        status_val = str(row_tuple[11]) if len(row_tuple) > 11 else "OK"
        if status_val == "OK":
            s_fill = PASS_BADGE_FILL
        elif status_val == "HIGHLIGHTED_ROWS":
            s_fill = HIGHLIGHT_ROW_FILL
        elif status_val == "FLAGGED_ROWS":
            s_fill = WARNING_ROW_FILL
        else:
            s_fill = ERROR_ROW_FILL

        ws_man.cell(row=r_idx, column=12).fill = s_fill
        for c_i in range(1, len(man_headers) + 1):
            ws_man.cell(row=r_idx, column=c_i).border = CELL_BORDER
            ws_man.cell(row=r_idx, column=c_i).font = FONT_BODY

    last_man_row = max(2, len(manifest_df) + 1)
    ws_man.freeze_panes = "A2"
    ws_man.auto_filter.ref = f"A1:{get_column_letter(len(man_headers))}{last_man_row}"
    _set_col_widths(
        ws_man,
        {
            1: 11, 2: 24, 3: 13, 4: 30, 5: 16, 6: 18,
            7: 12, 8: 13, 9: 14, 10: 12, 11: 14, 12: 24, 13: 42,
        },
    )

    buf = io.BytesIO()
    wb.save(buf)
    _inject_fast_master_sheet(buf.getvalue(), master_df, last_row, output_path)
    return output_path


def generate_anomaly_audit_workbook(
    anomalies_df: pd.DataFrame,
    config: ValidationConfig,
    output_path: Path,
    input_dir: Path | None = None,
    master_report_path: Path | None = None,
) -> Path:
    """
    Build Anomaly_Audit_List_YYYYMMDD.xlsx with:
      - Tab 1: Actionable_Anomalies (filterable store correction list with diagnostics)
      - Tab 2: Store_And_Rule_Summary (counts by Rule ID and by Store)
    """
    wb = openpyxl.Workbook()
    ws_anom = wb.active
    ws_anom.title = "Actionable_Anomalies"
    ws_sum = wb.create_sheet(title="Store_And_Rule_Summary")

    headers = list(anomalies_df.columns)
    if "Source_Link" not in headers:
        headers.append("Source_Link")
    ws_anom.append(headers)
    for col_idx in range(1, len(headers) + 1):
        c_obj = ws_anom.cell(row=1, column=col_idx)
        c_obj.fill = NAVY_HEADER_FILL
        c_obj.font = FONT_TBL_HEADER
        c_obj.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws_anom.row_dimensions[1].height = 26

    for r_idx, row_tuple in enumerate(_df_to_rows(anomalies_df), start=2):
        if len(row_tuple) < len(headers):
            row_tuple = list(row_tuple) + [None] * (len(headers) - len(row_tuple))
        source_file = str(row_tuple[7]) if len(row_tuple) > 7 else ""
        source_sheet = str(row_tuple[8]) if len(row_tuple) > 8 else ""
        orig_row = row_tuple[9] if len(row_tuple) > 9 else None
        source_link = _build_source_hyperlink(
            source_file=source_file,
            source_sheet=source_sheet,
            original_row=orig_row,
            input_dir=input_dir,
            master_report_path=master_report_path,
        )
        row_tuple[-1] = source_link
        ws_anom.append(row_tuple)
        sev = str(row_tuple[3]) if len(row_tuple) > 3 else "WARNING"
        if sev == "HIGHLIGHT":
            r_fill = HIGHLIGHT_ROW_FILL
        elif sev == "ERROR":
            r_fill = ERROR_ROW_FILL
        else:
            r_fill = WARNING_ROW_FILL
        for c_idx in range(1, len(headers) + 1):
            cell = ws_anom.cell(row=r_idx, column=c_idx)
            cell.fill = r_fill
            cell.font = FONT_BODY
            cell.border = CELL_BORDER
        for curr_col in (16, 17, 18, 19):
            if curr_col <= len(headers):
                ws_anom.cell(row=r_idx, column=curr_col).number_format = "$#,##0.00"

    last_anom_row = max(2, len(anomalies_df) + 1)
    ws_anom.freeze_panes = "A2"
    ws_anom.auto_filter.ref = f"A1:{get_column_letter(max(1, len(headers)))}{last_anom_row}"
    _set_col_widths(
        ws_anom,
        {
            1: 13, 2: 11, 3: 22, 4: 12, 5: 15, 6: 58,
            7: 46, 8: 28, 9: 15, 10: 16, 11: 18, 12: 13,
            13: 14, 14: 16, 15: 11, 16: 12, 17: 11, 18: 15,
            19: 15, 20: 18, 21: 32,
        },
    )

    # TAB 2: Store_And_Rule_Summary
    ws_sum.views.sheetView[0].showGridLines = False
    ws_sum["B2"] = "ANOMALY BREAKDOWN BY VALIDATION & WATCHLIST RULE"
    ws_sum["B2"].font = FONT_SECTION

    rules_meta = dict(load_default_rules_json(config.rules_json_path).get("rules", {}))
    rules_meta["W1"] = {
        "name": "Custom Watchlist & Materiality Spotlight",
        "severity": config.watchlist.severity,
        "description": "User-configured store/SKU watchlists, max discount cap, or high-value transaction materiality.",
    }
    all_rids = [*ALL_RULE_IDS, "W1"]
    rule_counts: dict[str, int] = {rid: 0 for rid in all_rids}
    if not anomalies_df.empty:
        for r_str in anomalies_df["Triggered_Rules"].dropna().astype(str):
            for token in r_str.split(","):
                t = token.strip()
                if t in rule_counts:
                    rule_counts[t] += 1

    r_headers = ["Rule ID", "Rule Name", "Active Severity", "Status", "Flagged Count", "Business Rationale"]
    for off, h_text in enumerate(r_headers):
        c = ws_sum.cell(row=3, column=2 + off, value=h_text)
        c.fill = NAVY_HEADER_FILL
        c.font = FONT_TBL_HEADER
        c.alignment = Alignment(horizontal="center", vertical="center")

    for i, rid in enumerate(all_rids, start=4):
        rmeta = rules_meta.get(rid, {})
        cnt = rule_counts.get(rid, 0)
        if rid == "W1":
            active_sev = config.watchlist.severity if config.watchlist.has_active_conditions() else "OFF"
        else:
            active_sev = config.effective_severity(rid)
        vals = [
            rid,
            rmeta.get("name", rid),
            active_sev if active_sev != "OFF" else rmeta.get("severity", "ERROR"),
            "Active" if active_sev != "OFF" else "Ignored (OFF)",
            cnt,
            rmeta.get("description", ""),
        ]
        for off, val in enumerate(vals):
            cell = ws_sum.cell(row=i, column=2 + off, value=val)
            cell.font = FONT_BODY
            cell.border = CELL_BORDER
            if cnt > 0 and off == 4:
                cell.fill = (
                    HIGHLIGHT_ROW_FILL
                    if active_sev == "HIGHLIGHT"
                    else (ERROR_ROW_FILL if active_sev == "ERROR" else WARNING_ROW_FILL)
                )

    ws_sum["B16"] = "FLAGGED OUTLETS REQUIRING CORRECTION (SORTED BY ESCALATION & EXPOSURE)"
    ws_sum["B16"].font = FONT_SECTION
    s_headers = ["Store_ID", "Store_Name", "Source_File", "HIGHLIGHT", "ERROR", "WARNING", "Total Flagged", "Exposure ($)"]
    for off, h_text in enumerate(s_headers):
        c = ws_sum.cell(row=17, column=2 + off, value=h_text)
        c.fill = NAVY_HEADER_FILL
        c.font = FONT_TBL_HEADER
        c.alignment = Alignment(horizontal="center", vertical="center")

    if not anomalies_df.empty:
        grouped = (
            anomalies_df.groupby(["Store_ID", "Store_Name", "Source_File", "Severity"])
            .size()
            .unstack(fill_value=0)
            .reset_index()
        )
        for col_s in ("HIGHLIGHT", "ERROR", "WARNING"):
            if col_s not in grouped.columns:
                grouped[col_s] = 0
        grouped["Total"] = grouped["HIGHLIGHT"] + grouped["ERROR"] + grouped["WARNING"]
        if "Impact_Amount" in anomalies_df.columns:
            exp_map = (
                pd.to_numeric(anomalies_df["Impact_Amount"], errors="coerce")
                .fillna(0.0)
                .groupby(anomalies_df["Store_ID"])
                .sum()
                .to_dict()
            )
            grouped["Exposure"] = grouped["Store_ID"].map(exp_map).fillna(0.0)
        else:
            grouped["Exposure"] = 0.0

        grouped = grouped.sort_values(
            by=["HIGHLIGHT", "ERROR", "Exposure", "Total", "Store_ID"],
            ascending=[False, False, False, False, True],
        )

        for idx_g, grow in enumerate(grouped.itertuples(index=False), start=18):
            row_vals = [
                grow.Store_ID,
                grow.Store_Name,
                grow.Source_File,
                int(grow.HIGHLIGHT),
                int(grow.ERROR),
                int(grow.WARNING),
                int(grow.Total),
                float(grow.Exposure),
            ]
            for off, val in enumerate(row_vals):
                cell = ws_sum.cell(row=idx_g, column=2 + off, value=val)
                cell.font = FONT_BODY
                cell.border = CELL_BORDER
                if off == 7:
                    cell.number_format = "$#,##0.00"
                if int(grow.HIGHLIGHT) > 0:
                    cell.fill = HIGHLIGHT_ROW_FILL
                elif int(grow.ERROR) > 0:
                    cell.fill = ERROR_ROW_FILL
                elif int(grow.WARNING) > 0:
                    cell.fill = WARNING_ROW_FILL

    _set_col_widths(ws_sum, {1: 3, 2: 12, 3: 32, 4: 28, 5: 14, 6: 14, 7: 55, 8: 15, 9: 16})

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def export_store_dispatch_packs(
    anomalies_df: pd.DataFrame,
    config: ValidationConfig,
    dispatch_dir: Path,
    date_tag: str | None = None,
) -> list[Path]:
    """
    Generate store-isolated Excel correction packs (one workbook per flagged outlet)
    so Regional Managers can dispatch exceptions to individual Store Managers without
    exposing sibling store figures.
    """
    if anomalies_df is None or anomalies_df.empty:
        return []

    tag = date_tag or config.period_end.strftime("%Y%m%d")
    dispatch_dir.mkdir(parents=True, exist_ok=True)
    created: list[Path] = []

    for sid, sub_df in anomalies_df.groupby("Store_ID", sort=True):
        sid_str = str(sid).strip() or "UNKNOWN"
        sname = str(sub_df["Store_Name"].iloc[0] or sid_str)
        safe_sname = re.sub(r"[^A-Za-z0-9]+", "_", sname).strip("_")[:24]
        fpath = dispatch_dir / f"{sid_str}_{safe_sname}_Audit_Dispatch_{tag}.xlsx"

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = f"{sid_str}_Corrections"

        ws.merge_cells("A1:L1")
        ws["A1"] = f"STORE SALES AUDIT CORRECTION DISPATCH — {sid_str} ({sname})"
        ws["A1"].font = FONT_BANNER
        ws["A1"].fill = NAVY_HEADER_FILL
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 28

        exposure = float(pd.to_numeric(sub_df.get("Impact_Amount", 0.0), errors="coerce").fillna(0.0).sum())
        ws.merge_cells("A2:L2")
        ws["A2"] = (
            f"Period: {config.period_start.isoformat()} to {config.period_end.isoformat()}   |   "
            f"Flagged Items: {len(sub_df)}   |   Financial Exposure: ${exposure:,.2f}   |   "
            "Raw figures preserved — please fill Store_Manager_Reply and return."
        )
        ws["A2"].font = FONT_SUBBANNER
        ws["A2"].fill = SUBHEADER_FILL
        ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[2].height = 20

        cols = [
            "Severity",
            "Triggered_Rules",
            "Source_File",
            "Source_Sheet",
            "Original_Row_Num",
            "Transaction_ID",
            "Sale_Date",
            "SKU_Code",
            "Quantity",
            "Unit_Price",
            "Discount",
            "Reported_Sales",
            "Impact_Amount",
            "Diagnostic_Message",
            "Recommended_Action",
            "Review_Status",
            "Auditor_Note",
            "Store_Manager_Reply",
        ]
        avail_cols = [c for c in cols[:-1] if c in sub_df.columns]
        out_sub = sub_df[avail_cols].copy()
        out_sub["Store_Manager_Reply"] = ""

        hdr_row = 4
        for c_i, h_name in enumerate(out_sub.columns, start=1):
            cell = ws.cell(row=hdr_row, column=c_i, value=h_name)
            cell.fill = NAVY_HEADER_FILL
            cell.font = FONT_TBL_HEADER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[hdr_row].height = 24

        for r_off, r_vals in enumerate(_df_to_rows(out_sub), start=hdr_row + 1):
            for c_i, val in enumerate(r_vals, start=1):
                c_obj = ws.cell(row=r_off, column=c_i, value=val)
                sev = str(r_vals[0])
                c_obj.fill = (
                    HIGHLIGHT_ROW_FILL
                    if sev == "HIGHLIGHT"
                    else (ERROR_ROW_FILL if sev == "ERROR" else WARNING_ROW_FILL)
                )
                c_obj.font = FONT_BODY
                c_obj.border = CELL_BORDER
            for money_col in (10, 11, 12, 13):
                if money_col <= len(r_vals):
                    ws.cell(row=r_off, column=money_col).number_format = "$#,##0.00"

        last_r = max(hdr_row + 1, hdr_row + len(out_sub))
        ws.freeze_panes = "A5"
        ws.auto_filter.ref = f"A{hdr_row}:{get_column_letter(len(out_sub.columns))}{last_r}"
        _set_col_widths(
            ws,
            {
                1: 13, 2: 14, 3: 28, 4: 15, 5: 15, 6: 18, 7: 13, 8: 13,
                9: 10, 10: 12, 11: 11, 12: 14, 13: 14, 14: 52, 15: 44,
                16: 16, 17: 26, 18: 32,
            },
        )
        wb.save(fpath)
        created.append(fpath)

    return created
