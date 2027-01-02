"""Module A: Multi-Source Excel/CSV Consolidation Engine with Lineage Tagging."""

from __future__ import annotations

import csv
import os
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
import xlrd

try:
    import python_calamine
    _HAS_CALAMINE = True
except ImportError:
    _HAS_CALAMINE = False

from src.models import (
    CANONICAL_COLUMNS,
    FileLevelException,
    FileManifestEntry,
    PipelineCancelledError,
    ValidationConfig,
    get_resource_path,
    load_default_rules_json,
)

SUPPORTED_EXTENSIONS = {".xlsx", ".xls", ".csv"}
IGNORED_DIR_NAMES = {"__macosx", "__pycache__", ".venv", "venv", ".git", "sample_outputs", "dist", "build"}
GENERATED_FILE_PREFIXES = (
    "master_sales_report",
    "anomaly_audit_list",
    "weekly_management_review",
    "ground_truth",
    "master_store_roster",
)
NUMERIC_COLUMNS = {"Quantity", "Unit_Price", "Discount", "Reported_Sales"}

_BASE_COLUMNS: list[str] = list(CANONICAL_COLUMNS) + [
    "Remarks",
    "Source_File",
    "Source_Sheet",
    "Original_Row_Num",
]
_COL_POS: dict[str, int] = {name: idx for idx, name in enumerate(_BASE_COLUMNS)}


def normalize_header_token(value: Any) -> str:
    """Normalize a raw header string for resilient alias matching."""
    if value is None:
        return ""
    text = str(value).strip().lower()
    return re.sub(r"[^a-z0-9]+", "_", text).strip("_")


def build_alias_lookup(rules_meta: dict[str, Any]) -> dict[str, str]:
    """Map normalized alias strings to canonical schema column names."""
    lookup: dict[str, str] = {}
    aliases_cfg: dict[str, list[str]] = rules_meta.get("column_aliases", {})
    for canonical, alias_list in aliases_cfg.items():
        lookup[normalize_header_token(canonical)] = canonical
        for alias in alias_list:
            lookup[normalize_header_token(alias)] = canonical
    return lookup


def load_store_roster(roster_path: Path | None = None) -> dict[str, dict[str, str]]:
    """Load the master store roster keyed by uppercase Store_ID."""
    path = roster_path or get_resource_path("config/master_store_roster.csv")
    if not path.exists():
        return {}
    roster: dict[str, dict[str, str]] = {}
    with open(path, "r", encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        for row in reader:
            sid = str(row.get("Store_ID", "")).strip().upper()
            if sid:
                roster[sid] = {
                    "Store_ID": sid,
                    "Store_Name": str(row.get("Store_Name", "")).strip() or sid,
                    "Region": str(row.get("Region", "Unassigned")).strip() or "Unassigned",
                }
    return roster


def parse_store_from_filename(
    filename: str, roster: dict[str, dict[str, str]]
) -> tuple[str, str]:
    """Infer (Store_ID, Store_Name) from a filename and optional master roster."""
    stem = Path(filename).stem
    match = re.search(r"(?<![A-Za-z0-9])(S\d{3})(?![0-9])", stem, flags=re.IGNORECASE)
    store_id = match.group(1).upper() if match else ""

    if store_id and store_id in roster:
        return store_id, roster[store_id]["Store_Name"]

    cleaned = re.sub(r"[_\-]+", " ", stem)
    if store_id:
        cleaned = re.sub(rf"(?<![A-Za-z0-9]){re.escape(store_id)}(?![0-9])", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\b20\d{6}\b|\b20\d{2} \d{2} \d{2}\b", "", cleaned)
    cleaned = re.sub(r"\b(sales|weekly|report|transactions|pos|data|outlet|store)\b", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    store_name = cleaned.title() if cleaned else (store_id or stem)
    return store_id, store_name


def scan_store_files(input_dir: Path, exclude_dir: Path | None = None) -> list[Path]:
    """Recursively scan input_dir for .xlsx/.xls/.csv files while skipping temp/lock & output files."""
    discovered: list[Path] = []
    exclude_resolved = exclude_dir.resolve() if exclude_dir and exclude_dir.exists() else None

    for root, dirs, files in os.walk(input_dir):
        root_path = Path(root).resolve()
        if exclude_resolved and (root_path == exclude_resolved or exclude_resolved in root_path.parents):
            dirs[:] = []
            continue

        dirs[:] = [
            d for d in dirs
            if not d.startswith(".") and d.lower() not in IGNORED_DIR_NAMES
        ]

        for fname in files:
            if fname.startswith("~$") or fname.startswith("."):
                continue
            ext = Path(fname).suffix.lower()
            if ext not in SUPPORTED_EXTENSIONS:
                continue
            lower_name = fname.lower()
            if any(lower_name.startswith(prefix) for prefix in GENERATED_FILE_PREFIXES):
                continue
            discovered.append(Path(root) / fname)

    discovered.sort(key=lambda p: (p.name.lower(), str(p).lower()))
    return discovered


def _is_blank_cell(val: Any) -> bool:
    if val is None or val == "":
        return True
    if isinstance(val, str) and val.strip() == "":
        return True
    return False


def _format_raw_cell(val: Any, is_numeric_col: bool, is_qty_col: bool) -> Any:
    """
    Format native Excel datetime/date objects cleanly without altering store figures.
    Numeric-looking text in numeric columns (e.g. CSV '12.50') is typed as a number;
    unparseable text is preserved verbatim so the validator can flag it.
    """
    if val is None or val == "":
        return None
    if isinstance(val, float):
        if val != val:  # NaN
            return None
        if is_qty_col and val.is_integer():
            return int(val)
        return val
    if isinstance(val, int) and not isinstance(val, bool):
        return val
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, str):
        stripped = val.strip()
        if stripped == "":
            return None
        if is_numeric_col:
            cleaned = stripped.replace(",", "").replace("$", "")
            try:
                num = float(cleaned)
                if num.is_integer() and ("." not in cleaned or is_qty_col) and "e" not in cleaned.lower():
                    return int(num)
                return num
            except ValueError:
                return stripped
        return stripped
    return val


def detect_header_in_rows(
    preview_rows: list[tuple[int, list[Any] | tuple[Any, ...]]],
    alias_lookup: dict[str, str],
) -> tuple[int | None, dict[int, str]]:
    """
    Scan up to top 10 rows to locate the true header row.
    Returns (1-indexed header_row_num, {col_index_0_based: canonical_field}).
    """
    best_row_num: int | None = None
    best_col_map: dict[int, str] = {}
    best_score = 0

    for row_num, cells in preview_rows[:10]:
        col_map: dict[int, str] = {}
        seen_canonical: set[str] = set()
        non_empty_cells = 0
        long_banner_cell = False

        for idx, raw_val in enumerate(cells):
            if _is_blank_cell(raw_val):
                continue
            non_empty_cells += 1
            raw_str = str(raw_val).strip()
            if len(raw_str) > 45:
                long_banner_cell = True
            norm = normalize_header_token(raw_str)
            canonical = alias_lookup.get(norm)
            if canonical and canonical not in seen_canonical:
                col_map[idx] = canonical
                seen_canonical.add(canonical)

        score = len(col_map)
        if score >= 3 and score > best_score:
            best_score = score
            best_row_num = row_num
            best_col_map = col_map
            if score >= 6:
                break
        elif score == 2 and best_score < 2 and not long_banner_cell and non_empty_cells <= 12:
            best_score = score
            best_row_num = row_num
            best_col_map = col_map

    return best_row_num, best_col_map


def _rank_sheet_names(sheet_names: list[str], preferred_names: list[str]) -> list[str]:
    pref_set = {normalize_header_token(n) for n in preferred_names}
    tier1: list[str] = []
    tier2: list[str] = []
    tier3: list[str] = []

    for name in sheet_names:
        norm = normalize_header_token(name)
        if norm in pref_set:
            tier1.append(name)
        elif "sales" in norm or "transaction" in norm:
            tier2.append(name)
        else:
            tier3.append(name)
    return tier1 + tier2 + tier3


def _read_xlsx_calamine(
    file_path: Path,
    preferred_sheets: list[str],
    alias_lookup: dict[str, str],
    max_data_rows: int | None = None,
) -> tuple[str, int | None, dict[int, str], list[tuple[int, list[Any]]]]:
    """Fast Rust-backed .xlsx/.xls reader via python-calamine preserving exact 1-indexed row numbers."""
    wb = python_calamine.CalamineWorkbook.from_path(str(file_path))
    visible_names = [
        m.name for m in wb.sheets_metadata
        if m.visible == python_calamine.SheetVisibleEnum.Visible
    ]
    if not visible_names:
        visible_names = list(wb.sheet_names)
    ordered_names = _rank_sheet_names(visible_names, preferred_sheets)
    fallback_sheet = ordered_names[0] if ordered_names else ""

    for sname in ordered_names:
        sh = wb.get_sheet_by_name(sname)
        preview_raw = sh.to_python(skip_empty_area=False, nrows=10)
        preview = [(idx, row) for idx, row in enumerate(preview_raw, start=1)]
        h_row, col_map = detect_header_in_rows(preview, alias_lookup)
        if h_row is not None:
            nrows_arg = (h_row + max_data_rows) if max_data_rows is not None else None
            all_rows = sh.to_python(skip_empty_area=False, nrows=nrows_arg)
            data_rows = [(idx, all_rows[idx - 1]) for idx in range(h_row + 1, len(all_rows) + 1)]
            return sname, h_row, col_map, data_rows

    return fallback_sheet, None, {}, []


def _read_xlsx_openpyxl(
    file_path: Path,
    preferred_sheets: list[str],
    alias_lookup: dict[str, str],
    max_data_rows: int | None = None,
) -> tuple[str, int | None, dict[int, str], list[tuple[int, list[Any]]]]:
    """Fallback .xlsx reader via openpyxl read_only mode."""
    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    try:
        visible_names = [
            ws.title for ws in wb.worksheets
            if getattr(ws, "sheet_state", "visible") == "visible"
        ]
        if not visible_names:
            visible_names = list(wb.sheetnames)
        ordered_names = _rank_sheet_names(visible_names, preferred_sheets)

        fallback_sheet = ordered_names[0] if ordered_names else ""
        for sname in ordered_names:
            ws = wb[sname]
            preview: list[tuple[int, list[Any]]] = []
            row_iter = ws.iter_rows(values_only=True)
            for idx in range(1, 11):
                try:
                    row_vals = next(row_iter)
                except StopIteration:
                    break
                preview.append((idx, list(row_vals)))

            h_row, col_map = detect_header_in_rows(preview, alias_lookup)
            if h_row is not None:
                data_rows: list[tuple[int, list[Any]]] = [
                    (r_num, vals) for r_num, vals in preview if r_num > h_row
                ]
                current_row_num = len(preview)
                for row_vals in row_iter:
                    if max_data_rows is not None and len(data_rows) >= max_data_rows:
                        break
                    current_row_num += 1
                    data_rows.append((current_row_num, list(row_vals)))
                return sname, h_row, col_map, data_rows

        return fallback_sheet, None, {}, []
    finally:
        wb.close()


def _read_xls_sheet_rows(
    file_path: Path,
    preferred_sheets: list[str],
    alias_lookup: dict[str, str],
    max_data_rows: int | None = None,
) -> tuple[str, int | None, dict[int, str], list[tuple[int, list[Any]]]]:
    """Read a legacy .xls workbook via calamine or xlrd."""
    if _HAS_CALAMINE:
        try:
            return _read_xlsx_calamine(file_path, preferred_sheets, alias_lookup, max_data_rows=max_data_rows)
        except Exception:
            pass

    book = xlrd.open_workbook(str(file_path))
    visible_sheets = [s.name for s in book.sheets() if getattr(s, "visibility", 0) == 0]
    if not visible_sheets:
        visible_sheets = book.sheet_names()
    ordered_names = _rank_sheet_names(visible_sheets, preferred_sheets)
    fallback_sheet = ordered_names[0] if ordered_names else ""

    for sname in ordered_names:
        sheet = book.sheet_by_name(sname)
        preview = [(r_idx + 1, sheet.row_values(r_idx)) for r_idx in range(min(10, sheet.nrows))]
        h_row, col_map = detect_header_in_rows(preview, alias_lookup)
        if h_row is not None:
            data_rows: list[tuple[int, list[Any]]] = []
            stop_row = min(sheet.nrows, h_row + max_data_rows) if max_data_rows is not None else sheet.nrows
            for r_idx in range(h_row, stop_row):
                converted: list[Any] = []
                for c_idx in range(sheet.ncols):
                    ctype = sheet.cell_type(r_idx, c_idx)
                    cval = sheet.cell_value(r_idx, c_idx)
                    if ctype == xlrd.XL_CELL_DATE:
                        try:
                            cval = xlrd.xldate_as_datetime(cval, book.datemode).strftime("%Y-%m-%d")
                        except Exception:
                            pass
                    elif ctype == xlrd.XL_CELL_EMPTY:
                        cval = None
                    converted.append(cval)
                data_rows.append((r_idx + 1, converted))
            return sname, h_row, col_map, data_rows

    return fallback_sheet, None, {}, []


def _read_csv_rows(
    file_path: Path,
    alias_lookup: dict[str, str],
    max_data_rows: int | None = None,
) -> tuple[str, int | None, dict[int, str], list[tuple[int, list[Any]]]]:
    """Read a .csv store file with encoding fallback."""
    last_err: Exception | None = None
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            with open(file_path, "r", encoding=enc, newline="") as fh:
                reader = csv.reader(fh)
                if max_data_rows is None:
                    all_rows = [(idx, row) for idx, row in enumerate(reader, start=1)]
                else:
                    all_rows = []
                    for idx, row in enumerate(reader, start=1):
                        all_rows.append((idx, row))
                        if idx >= 10 + max_data_rows:
                            break
            h_row, col_map = detect_header_in_rows(all_rows[:10], alias_lookup)
            if h_row is None:
                return "CSV", None, {}, []
            data_rows = [(r_num, vals) for r_num, vals in all_rows if r_num > h_row]
            if max_data_rows is not None:
                data_rows = data_rows[:max_data_rows]
            return "CSV", h_row, col_map, data_rows
        except UnicodeDecodeError as err:
            last_err = err
            continue
    if last_err:
        raise last_err
    return "CSV", None, {}, []


def _extract_tuples_from_rows(
    raw_rows: list[tuple[int, list[Any]]],
    col_map: dict[int, str],
    inferred_sid: str,
    inferred_sname: str,
    roster: dict[str, dict[str, str]],
    fname: str,
    sname: str,
) -> tuple[list[list[Any]], str]:
    """Fast tuple builder avoiding per-row dict allocations across 60,000 rows."""
    mapped_specs = [
        (c_idx, _COL_POS[canon], canon in NUMERIC_COLUMNS, canon == "Quantity")
        for c_idx, canon in col_map.items()
        if canon in _COL_POS
    ]
    pos_sid = _COL_POS["Store_ID"]
    pos_sname = _COL_POS["Store_Name"]
    pos_cat = _COL_POS["Category"]
    pos_disc = _COL_POS["Discount"]

    default_sname = roster.get(inferred_sid, {}).get("Store_Name", inferred_sname) if inferred_sid else inferred_sname
    records: list[list[Any]] = []
    observed_store_id = inferred_sid
    format_cell = _format_raw_cell
    is_blank = _is_blank_cell

    for orig_row_num, vals in raw_rows:
        row_len = len(vals)
        if row_len == 0 or all(is_blank(v) for v in vals):
            continue

        rec: list[Any] = [
            None,                  # 0: Transaction_ID
            inferred_sid or None,  # 1: Store_ID
            None,                  # 2: Store_Name
            None,                  # 3: Sale_Date
            None,                  # 4: SKU_Code
            "Uncategorized",       # 5: Category
            None,                  # 6: Quantity
            None,                  # 7: Unit_Price
            0.00,                  # 8: Discount
            None,                  # 9: Reported_Sales
            None,                  # 10: Remarks
            fname,                 # 11: Source_File
            sname,                 # 12: Source_Sheet
            orig_row_num,          # 13: Original_Row_Num
        ]

        for c_idx, target_pos, is_num, is_qty in mapped_specs:
            if c_idx < row_len:
                formatted = format_cell(vals[c_idx], is_num, is_qty)
                if formatted is not None or target_pos not in (pos_sid, pos_cat, pos_disc):
                    rec[target_pos] = formatted

        raw_sid = rec[pos_sid]
        if raw_sid is not None:
            sid_clean = str(raw_sid).strip().upper()
            rec[pos_sid] = sid_clean
            if not observed_store_id:
                observed_store_id = sid_clean
        elif inferred_sid:
            rec[pos_sid] = inferred_sid

        if rec[pos_sname] is None:
            eff_sid = rec[pos_sid] or inferred_sid
            if eff_sid and eff_sid in roster:
                rec[pos_sname] = roster[eff_sid]["Store_Name"]
            else:
                rec[pos_sname] = default_sname

        if rec[pos_cat] is None:
            rec[pos_cat] = "Uncategorized"
        if rec[pos_disc] is None:
            rec[pos_disc] = 0.00

        records.append(rec)

    return records, observed_store_id


def ingest_single_file(
    file_path: Path,
    alias_lookup: dict[str, str],
    preferred_sheets: list[str],
    required_core_cols: list[str],
    roster: dict[str, dict[str, str]],
    check_r1: bool = True,
    as_tuples: bool = False,
    max_data_rows: int | None = None,
    r1_severity: str = "ERROR",
) -> tuple[list[Any], FileManifestEntry, list[FileLevelException]]:
    """Ingest one store file and return standardized rows, manifest entry, and any file-level R1 error."""
    fname = file_path.name
    inferred_sid, inferred_sname = parse_store_from_filename(fname, roster)
    region = roster.get(inferred_sid, {}).get("Region", "Unassigned") if inferred_sid else "Unassigned"
    exceptions: list[FileLevelException] = []

    try:
        ext = file_path.suffix.lower()
        if ext == ".xlsx":
            if _HAS_CALAMINE:
                sname, h_row, col_map, raw_rows = _read_xlsx_calamine(
                    file_path, preferred_sheets, alias_lookup, max_data_rows=max_data_rows
                )
            else:
                sname, h_row, col_map, raw_rows = _read_xlsx_openpyxl(
                    file_path, preferred_sheets, alias_lookup, max_data_rows=max_data_rows
                )
        elif ext == ".xls":
            sname, h_row, col_map, raw_rows = _read_xls_sheet_rows(
                file_path, preferred_sheets, alias_lookup, max_data_rows=max_data_rows
            )
        else:
            sname, h_row, col_map, raw_rows = _read_csv_rows(
                file_path, alias_lookup, max_data_rows=max_data_rows
            )
    except Exception as exc:
        manifest = FileManifestEntry(
            store_id=inferred_sid or "UNKNOWN",
            store_name=inferred_sname,
            region=region,
            source_file=fname,
            source_sheet="N/A",
            header_row=None,
            ingestion_status="CORRUPT_OR_UNREADABLE",
            notes=f"Failed to open file: {exc}",
        )
        if check_r1:
            exceptions.append(
                FileLevelException(
                    store_id=inferred_sid or "UNKNOWN",
                    store_name=inferred_sname,
                    severity=r1_severity,
                    rule_id="R1",
                    source_file=fname,
                    source_sheet="N/A",
                    original_row_num="FILE",
                    diagnostic_message=f"Corrupt or unreadable store file ({exc}).",
                    recommended_action="Request store manager to re-export and resubmit valid Excel/CSV report.",
                )
            )
        return [], manifest, exceptions

    if h_row is None:
        manifest = FileManifestEntry(
            store_id=inferred_sid or "UNKNOWN",
            store_name=inferred_sname,
            region=region,
            source_file=fname,
            source_sheet=sname or "N/A",
            header_row=None,
            ingestion_status="STRUCTURAL_ERROR_R1",
            notes="No recognizable sales header row found in top 10 rows.",
        )
        if check_r1:
            exceptions.append(
                FileLevelException(
                    store_id=inferred_sid or "UNKNOWN",
                    store_name=inferred_sname,
                    severity=r1_severity,
                    rule_id="R1",
                    source_file=fname,
                    source_sheet=sname or "N/A",
                    original_row_num="HEADER",
                    diagnostic_message="No recognizable sales headers found in top 10 rows (missing core sales schema).",
                    recommended_action="Verify worksheet tab and ensure standard column headers are present in rows 1-10.",
                )
            )
        return [], manifest, exceptions

    present_canonical = set(col_map.values())
    missing_cols = [
        col for col in required_core_cols
        if col not in present_canonical and not (col == "Store_ID" and inferred_sid)
    ]
    if missing_cols and check_r1:
        missing_str = ", ".join(missing_cols)
        manifest = FileManifestEntry(
            store_id=inferred_sid or "UNKNOWN",
            store_name=inferred_sname,
            region=region,
            source_file=fname,
            source_sheet=sname,
            header_row=h_row,
            ingestion_status="STRUCTURAL_ERROR_R1",
            notes=f"Missing required core columns: {missing_str}",
        )
        exceptions.append(
            FileLevelException(
                store_id=inferred_sid or "UNKNOWN",
                store_name=inferred_sname,
                severity=r1_severity,
                rule_id="R1",
                source_file=fname,
                source_sheet=sname,
                original_row_num=h_row,
                diagnostic_message=f"File missing core required column(s): {missing_str}.",
                recommended_action=f"Add missing column(s) [{missing_str}] and resubmit store file.",
            )
        )
        return [], manifest, exceptions

    tuple_rows, observed_store_id = _extract_tuples_from_rows(
        raw_rows, col_map, inferred_sid, inferred_sname, roster, fname, sname
    )

    final_sid = observed_store_id or inferred_sid or "UNKNOWN"
    final_sname = roster.get(final_sid, {}).get("Store_Name", inferred_sname)
    final_region = roster.get(final_sid, {}).get("Region", region)

    status = "OK" if len(tuple_rows) > 0 else "EMPTY_FILE_R9"
    notes = "" if len(tuple_rows) > 0 else "Workbook contains headers but 0 transaction rows."

    manifest = FileManifestEntry(
        store_id=final_sid,
        store_name=final_sname,
        region=final_region,
        source_file=fname,
        source_sheet=sname,
        header_row=h_row,
        total_rows=len(tuple_rows),
        ingestion_status=status,
        notes=notes,
    )

    if as_tuples:
        return tuple_rows, manifest, exceptions

    dict_rows = [dict(zip(_BASE_COLUMNS, r)) for r in tuple_rows]
    return dict_rows, manifest, exceptions


def ingest_store_directory(
    input_dir: Path,
    config: ValidationConfig,
    exclude_dir: Path | None = None,
    progress_callback: Any | None = None,
    cancel_event: Any | None = None,
) -> tuple[pd.DataFrame, list[FileManifestEntry], list[FileLevelException], dict[str, dict[str, str]]]:
    """
    Scan and ingest all store files, returning:
      - consolidated raw DataFrame with lineage columns
      - per-file manifest entries
      - file-level R1 exceptions
      - loaded master store roster
    """
    rules_meta = load_default_rules_json(config.rules_json_path)
    alias_lookup = build_alias_lookup(rules_meta)
    preferred_sheets = rules_meta.get("preferred_sheet_names", ["sales", "transactions"])
    required_core_cols = rules_meta.get(
        "required_core_columns",
        ["Transaction_ID", "Store_ID", "Sale_Date", "SKU_Code", "Quantity", "Unit_Price", "Reported_Sales"],
    )
    roster = load_store_roster(config.roster_path)

    files = scan_store_files(input_dir, exclude_dir=exclude_dir)
    total_files = len(files)

    all_tuples: list[list[Any]] = []
    manifests: list[FileManifestEntry] = []
    file_exceptions: list[FileLevelException] = []

    r1_sev = config.effective_severity("R1")
    check_r1 = r1_sev != "OFF"

    for idx, fpath in enumerate(files, start=1):
        if cancel_event is not None and cancel_event.is_set():
            raise PipelineCancelledError("Audit run cancelled by user.")
        recs, man, excs = ingest_single_file(
            fpath,
            alias_lookup,
            preferred_sheets,
            required_core_cols,
            roster,
            check_r1=check_r1,
            as_tuples=True,
            r1_severity=r1_sev,
        )
        all_tuples.extend(recs)
        manifests.append(man)
        file_exceptions.extend(excs)
        if progress_callback and (idx % 6 == 0 or idx == total_files):
            progress_callback(
                "ingestion",
                int(35 * idx / total_files),
                f"Ingested {idx}/{total_files} store files ({man.source_file})",
            )

    if all_tuples:
        df = pd.DataFrame.from_records(all_tuples, columns=_BASE_COLUMNS)
        all_tuples.clear()
        df = df.sort_values(
            by=["Store_ID", "Source_File", "Original_Row_Num"],
            kind="mergesort",
        ).reset_index(drop=True)
    else:
        df = pd.DataFrame(columns=_BASE_COLUMNS)

    return df, manifests, file_exceptions, roster
