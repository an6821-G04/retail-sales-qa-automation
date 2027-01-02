"""End-to-end Pipeline Orchestrator, Fast Folder Pre-Flight Scanner & KPI Aggregator."""

from __future__ import annotations

import time
from collections import Counter
from datetime import date, timedelta
from pathlib import Path
from typing import Any, Callable

import pandas as pd

from src.ingestion import (
    build_alias_lookup,
    ingest_single_file,
    ingest_store_directory,
    load_store_roster,
    parse_store_from_filename,
    scan_store_files,
)
from src.models import (
    ALL_RULE_IDS,
    PipelineCancelledError,
    PipelineResult,
    ValidationConfig,
    load_default_rules_json,
)
from src.report_excel import generate_anomaly_audit_workbook, generate_master_sales_workbook
from src.report_pptx import DAYS_ORDER, generate_management_pptx
from src.validator import parse_strict_date, validate_consolidated_data

ProgressCallback = Callable[[str, int, str], None]


def is_file_locked(filepath: Path) -> bool:
    """Return True if an existing output file is locked open by another process (e.g. Excel/PowerPoint)."""
    if not filepath.exists():
        return False
    try:
        with open(filepath, "r+b"):
            return False
    except OSError:
        return True


def resolve_writable_output_path(target_path: Path, allow_version_fallback: bool = True) -> tuple[Path, bool]:
    """
    Ensure target_path is writable. If locked open in Office and allow_version_fallback is True,
    automatically select an unlocked versioned filename (e.g. *_v2.xlsx) instead of crashing.
    """
    if not is_file_locked(target_path):
        return target_path, False

    if not allow_version_fallback:
        raise PermissionError(
            f"Output file '{target_path.name}' is currently open in Excel/PowerPoint. "
            "Close it and re-run, or enable conflict-safe versioned saving."
        )

    stem = target_path.stem
    suffix = target_path.suffix
    parent = target_path.parent
    for ver in range(2, 50):
        candidate = parent / f"{stem}_v{ver}{suffix}"
        if not is_file_locked(candidate):
            return candidate, True

    ts = int(time.time())
    return parent / f"{stem}_{ts}{suffix}", True


def compute_executive_kpis(
    master_df: pd.DataFrame,
    anomalies_df: pd.DataFrame,
    manifest_df: pd.DataFrame,
    roster: dict[str, dict[str, str]],
) -> dict[str, Any]:
    """Compute executive KPI metrics matching the live Excel summary formulas."""
    total_rows = int(len(master_df))
    if total_rows > 0:
        num_sales = pd.to_numeric(master_df["Reported_Sales"], errors="coerce").fillna(0.0)
        num_qty = pd.to_numeric(master_df["Quantity"], errors="coerce").fillna(0.0)
        pass_mask = master_df["Validation_Status"] == "PASS"
        hl_mask = master_df["Validation_Status"] == "HIGHLIGHT"
        warn_mask = master_df["Validation_Status"] == "WARNING"
        err_mask = master_df["Validation_Status"] == "ERROR"

        gross_sales = float(num_sales.sum())
        clean_sales = float(num_sales[pass_mask].sum())
        clean_orders = int(pass_mask.sum())
        clean_units_raw = float(num_qty[pass_mask].sum())
        clean_units = (
            int(round(clean_units_raw))
            if abs(clean_units_raw - round(clean_units_raw)) < 1e-6
            else round(clean_units_raw, 2)
        )
        highlight_rows = int(hl_mask.sum())
        warning_rows = int(warn_mask.sum())
        error_rows = int(err_mask.sum())
        flagged_rows = highlight_rows + warning_rows + error_rows
        atv = clean_sales / clean_orders if clean_orders > 0 else 0.0
        health_score_pct = (clean_orders / total_rows) * 100.0
    else:
        gross_sales = 0.0
        clean_sales = 0.0
        clean_orders = 0
        clean_units = 0
        highlight_rows = 0
        warning_rows = 0
        error_rows = 0
        flagged_rows = 0
        atv = 0.0
        health_score_pct = 0.0

    if not anomalies_df.empty:
        highlight_count = int((anomalies_df["Severity"] == "HIGHLIGHT").sum())
        error_count = int((anomalies_df["Severity"] == "ERROR").sum())
        warning_count = int((anomalies_df["Severity"] == "WARNING").sum())
        stores_with_anomalies = int(anomalies_df["Store_ID"].nunique())
        total_exposure = float(
            pd.to_numeric(anomalies_df.get("Impact_Amount", 0.0), errors="coerce").fillna(0.0).sum()
        )
    else:
        highlight_count = 0
        error_count = 0
        warning_count = 0
        stores_with_anomalies = 0
        total_exposure = 0.0

    if not manifest_df.empty:
        submitted_mask = manifest_df["Ingestion_Status"] != "MISSING_SUBMISSION_R9"
        stores_submitted = int(manifest_df.loc[submitted_mask, "Store_ID"].nunique())
    else:
        stores_submitted = 0

    stores_expected = len(roster) if roster else max(stores_submitted, len(manifest_df))
    disputed_variance = round(gross_sales - clean_sales, 2)

    return {
        "total_rows": total_rows,
        "clean_orders": clean_orders,
        "clean_units": clean_units,
        "gross_sales": round(gross_sales, 2),
        "clean_sales": round(clean_sales, 2),
        "disputed_variance": disputed_variance,
        "total_exposure": round(total_exposure, 2),
        "atv": round(atv, 2),
        "health_score_pct": round(health_score_pct, 2),
        "highlight_rows": highlight_rows,
        "warning_rows": warning_rows,
        "error_rows": error_rows,
        "flagged_rows": flagged_rows,
        "highlight_count": highlight_count,
        "error_count": error_count,
        "warning_count": warning_count,
        "total_anomalies": int(len(anomalies_df)),
        "stores_submitted": stores_submitted,
        "stores_expected": stores_expected,
        "stores_with_anomalies": stores_with_anomalies,
    }


def compute_visual_analytics(
    master_df: pd.DataFrame,
    anomalies_df: pd.DataFrame,
    manifest_df: pd.DataFrame,
    roster: dict[str, dict[str, str]],
) -> dict[str, Any]:
    """Precompute store ranking, risk index, discount/return benchmarks, category/day trends, and rule counts."""
    rule_counts: dict[str, int] = {rid: 0 for rid in (*ALL_RULE_IDS, "W1")}
    if not anomalies_df.empty:
        for r_str in anomalies_df["Triggered_Rules"].dropna().astype(str):
            for tok in r_str.split(","):
                t = tok.strip()
                if t in rule_counts:
                    rule_counts[t] += 1

    if not master_df.empty:
        sales_s = pd.to_numeric(master_df["Reported_Sales"], errors="coerce").fillna(0.0)
        qty_s = pd.to_numeric(master_df["Quantity"], errors="coerce").fillna(0.0)
        price_s = pd.to_numeric(master_df["Unit_Price"], errors="coerce").fillna(0.0)
        disc_s = pd.to_numeric(master_df["Discount"], errors="coerce").fillna(0.0)
        gross_line = (qty_s * price_s).clip(lower=0.0)
        pass_m = master_df["Validation_Status"] == "PASS"

        gross_by_store = sales_s.groupby(master_df["Store_ID"]).sum().to_dict()
        clean_by_store = sales_s[pass_m].groupby(master_df.loc[pass_m, "Store_ID"]).sum().to_dict()
        orders_by_store = master_df.loc[pass_m].groupby("Store_ID").size().to_dict()
        observed_names = master_df.groupby("Store_ID")["Store_Name"].first().to_dict()

        disc_sum_by_store = disc_s.clip(lower=0.0).groupby(master_df["Store_ID"]).sum().to_dict()
        gline_sum_by_store = gross_line.groupby(master_df["Store_ID"]).sum().to_dict()
        ret_cnt_by_store = (qty_s < 0).groupby(master_df["Store_ID"]).sum().to_dict()
        tot_cnt_by_store = master_df.groupby("Store_ID").size().to_dict()

        clean_df = master_df.loc[pass_m]
        cat_clean = sales_s[pass_m].groupby(clean_df["Category"].fillna("Uncategorized")).sum().sort_values(ascending=False)
        cat_units = qty_s[pass_m].groupby(clean_df["Category"].fillna("Uncategorized")).sum()

        dow_clean = sales_s[pass_m].groupby(clean_df["Day_of_Week"]).sum().reindex(DAYS_ORDER, fill_value=0.0)
        dow_orders = clean_df.groupby("Day_of_Week").size().reindex(DAYS_ORDER, fill_value=0)
    else:
        gross_by_store = {}
        clean_by_store = {}
        orders_by_store = {}
        observed_names = {}
        disc_sum_by_store = {}
        gline_sum_by_store = {}
        ret_cnt_by_store = {}
        tot_cnt_by_store = {}
        cat_clean = pd.Series(dtype=float)
        cat_units = pd.Series(dtype=float)
        dow_clean = pd.Series(0.0, index=DAYS_ORDER)
        dow_orders = pd.Series(0, index=DAYS_ORDER)

    hl_by_store: dict[str, int] = {}
    err_by_store: dict[str, int] = {}
    warn_by_store: dict[str, int] = {}
    exposure_by_store: dict[str, float] = {}
    if not anomalies_df.empty:
        sev_grp = anomalies_df.groupby(["Store_ID", "Severity"]).size().unstack(fill_value=0)
        if "HIGHLIGHT" in sev_grp.columns:
            hl_by_store = sev_grp["HIGHLIGHT"].to_dict()
        if "ERROR" in sev_grp.columns:
            err_by_store = sev_grp["ERROR"].to_dict()
        if "WARNING" in sev_grp.columns:
            warn_by_store = sev_grp["WARNING"].to_dict()
        if "Impact_Amount" in anomalies_df.columns:
            exposure_by_store = (
                pd.to_numeric(anomalies_df["Impact_Amount"], errors="coerce")
                .fillna(0.0)
                .groupby(anomalies_df["Store_ID"])
                .sum()
                .to_dict()
            )

    status_by_store: dict[str, str] = {}
    file_by_store: dict[str, str] = {}
    rows_by_store: dict[str, int] = {}
    if not manifest_df.empty:
        for rec in manifest_df.to_dict("records"):
            sid = str(rec["Store_ID"])
            status_by_store[sid] = str(rec["Ingestion_Status"])
            file_by_store[sid] = str(rec["Source_File"])
            rows_by_store[sid] = rows_by_store.get(sid, 0) + int(rec["Total_Rows"])

    all_sids = sorted(set(roster.keys()) | set(observed_names.keys()) | set(status_by_store.keys()))
    ranked_sids = sorted(all_sids, key=lambda s: (-clean_by_store.get(s, 0.0), s))
    total_chain_clean = sum(clean_by_store.get(s, 0.0) for s in ranked_sids)

    store_rows: list[dict[str, Any]] = []
    running_share = 0.0
    for rank_i, sid in enumerate(ranked_sids, start=1):
        c_val = round(clean_by_store.get(sid, 0.0), 2)
        g_val = round(gross_by_store.get(sid, 0.0), 2)
        share = (c_val / total_chain_clean * 100.0) if total_chain_clean > 0 else 0.0
        running_share += share

        hls = int(hl_by_store.get(sid, 0))
        errs = int(err_by_store.get(sid, 0))
        warns = int(warn_by_store.get(sid, 0))
        exp_val = round(float(exposure_by_store.get(sid, 0.0)), 2)
        st_code = status_by_store.get(sid, "OK")

        g_line_tot = float(gline_sum_by_store.get(sid, 0.0))
        disc_pct = (float(disc_sum_by_store.get(sid, 0.0)) / g_line_tot * 100.0) if g_line_tot > 0 else 0.0
        t_cnt = int(tot_cnt_by_store.get(sid, 0))
        ret_pct = (float(ret_cnt_by_store.get(sid, 0)) / t_cnt * 100.0) if t_cnt > 0 else 0.0

        if hls > 0:
            risk_tier = "PRIORITY ★"
        elif "MISSING" in st_code or "STRUCTURAL" in st_code or "EMPTY" in st_code or errs >= 3 or exp_val >= 250.0:
            risk_tier = "CRITICAL"
        elif errs > 0 or warns > 0:
            risk_tier = "ELEVATED"
        else:
            risk_tier = "CLEAN"

        store_rows.append(
            {
                "Rank": rank_i,
                "Store_ID": sid,
                "Store_Name": roster.get(sid, {}).get("Store_Name") or observed_names.get(sid, sid),
                "Region": roster.get(sid, {}).get("Region", "Unassigned"),
                "Risk_Tier": risk_tier,
                "Status": st_code,
                "Clean_Orders": int(orders_by_store.get(sid, 0)),
                "Clean_Sales": c_val,
                "Share_Pct": round(share, 2),
                "Pareto_Pct": round(min(100.0, running_share), 2),
                "Exposure_Amt": exp_val,
                "Discount_Pct": round(disc_pct, 2),
                "Return_Pct": round(ret_pct, 2),
                "Highlights": hls,
                "Errors": errs,
                "Warnings": warns,
                "Source_File": file_by_store.get(sid, "—"),
                "Total_Rows": rows_by_store.get(sid, 0),
                "Gross_Sales": g_val,
            }
        )

    total_cat = float(cat_clean.sum()) if len(cat_clean) else 0.0
    category_rows = [
        {
            "Category": str(cat),
            "Clean_Sales": round(float(val), 2),
            "Share_Pct": round((float(val) / total_cat * 100.0) if total_cat > 0 else 0.0, 2),
            "Clean_Units": int(round(float(cat_units.get(cat, 0.0)))),
        }
        for cat, val in cat_clean.items()
    ]

    total_dow = float(dow_clean.sum()) if len(dow_clean) else 0.0
    dow_rows = [
        {
            "Day": day,
            "Clean_Sales": round(float(dow_clean.get(day, 0.0)), 2),
            "Clean_Orders": int(dow_orders.get(day, 0)),
            "Share_Pct": round((float(dow_clean.get(day, 0.0)) / total_dow * 100.0) if total_dow > 0 else 0.0, 2),
        }
        for day in DAYS_ORDER
    ]

    return {
        "rule_counts": rule_counts,
        "store_ranking": store_rows,
        "categories": category_rows,
        "day_of_week": dow_rows,
    }


def detect_reporting_period_from_folder(
    input_dir: Path,
    exclude_dir: Path | None = None,
    roster_path: Path | None = None,
) -> tuple[date, date] | None:
    """Fast sub-20ms sample of up to 5 store files (top 40 rows each) to infer Monday-Sunday period."""
    files = scan_store_files(input_dir, exclude_dir=exclude_dir)
    if not files:
        return None

    rules_meta = load_default_rules_json()
    alias_lookup = build_alias_lookup(rules_meta)
    pref_sheets = rules_meta.get("preferred_sheet_names", ["sales", "transactions"])
    req_cols = rules_meta.get("required_core_columns", [])
    roster = load_store_roster(roster_path)

    monday_counter: Counter[date] = Counter()
    for fpath in files[:5]:
        recs, _, _ = ingest_single_file(
            fpath,
            alias_lookup,
            pref_sheets,
            req_cols,
            roster,
            check_r1=False,
            as_tuples=False,
            max_data_rows=40,
        )
        for row in recs:
            dt = parse_strict_date(row.get("Sale_Date"))
            if dt is not None:
                monday = dt - timedelta(days=dt.weekday())
                monday_counter[monday] += 1

    if not monday_counter:
        return None

    dominant_monday = monday_counter.most_common(1)[0][0]
    return dominant_monday, dominant_monday + timedelta(days=6)


def scan_folder_overview(
    input_dir: Path,
    exclude_dir: Path | None = None,
    roster_path: Path | None = None,
    detect_dates: bool = True,
) -> dict[str, Any]:
    """Non-blocking pre-flight folder diagnostic summary for instant UI readiness feedback."""
    roster = load_store_roster(roster_path)
    if not input_dir.exists() or not input_dir.is_dir():
        return {
            "exists": False,
            "file_count": 0,
            "xlsx_count": 0,
            "xls_count": 0,
            "csv_count": 0,
            "roster_count": len(roster),
            "matched_roster_stores": 0,
            "detected_period": None,
            "files": [],
        }

    files = scan_store_files(input_dir, exclude_dir=exclude_dir)
    xlsx_c = sum(1 for f in files if f.suffix.lower() == ".xlsx")
    xls_c = sum(1 for f in files if f.suffix.lower() == ".xls")
    csv_c = sum(1 for f in files if f.suffix.lower() == ".csv")

    matched_sids = set()
    for f in files:
        sid, _ = parse_store_from_filename(f.name, roster)
        if sid and (not roster or sid in roster):
            matched_sids.add(sid)

    period = (
        detect_reporting_period_from_folder(input_dir, exclude_dir=exclude_dir, roster_path=roster_path)
        if (detect_dates and files)
        else None
    )
    return {
        "exists": True,
        "file_count": len(files),
        "xlsx_count": xlsx_c,
        "xls_count": xls_c,
        "csv_count": csv_c,
        "roster_count": len(roster),
        "matched_roster_stores": len(matched_sids),
        "detected_period": period,
        "files": [f.name for f in files[:10]],
    }


def run_consolidation_pipeline(
    input_dir: Path,
    output_dir: Path,
    config: ValidationConfig,
    progress_callback: ProgressCallback | None = None,
    report_date_tag: str | None = None,
    cancel_event: Any | None = None,
    allow_version_fallback: bool = True,
) -> PipelineResult:
    """
    Execute the complete end-to-end consolidation, 13-rule validation, and 3-file reporting workflow.
    """
    def _notify(stage: str, pct: int, msg: str) -> None:
        if progress_callback is not None:
            progress_callback(stage, pct, msg)

    def _check_cancel() -> None:
        if cancel_event is not None and cancel_event.is_set():
            raise PipelineCancelledError("Audit run cancelled by user.")

    t0 = time.perf_counter()
    _check_cancel()
    _notify("init", 2, f"Scanning input directory: {input_dir}")

    # Stage 1: Module A Ingestion
    t_ing_start = time.perf_counter()
    raw_df, manifests, file_exceptions, roster = ingest_store_directory(
        input_dir=input_dir,
        config=config,
        exclude_dir=output_dir,
        progress_callback=progress_callback,
        cancel_event=cancel_event,
    )
    t_ing = time.perf_counter() - t_ing_start
    _check_cancel()
    _notify(
        "validation",
        40,
        f"Ingested {len(raw_df):,} transaction rows from {len(manifests)} files in {t_ing:.2f}s. Running 13-rule audit...",
    )

    # Stage 2: Module B 9-Rule Anomaly Detection
    t_val_start = time.perf_counter()
    master_df, anomalies_df, manifest_df = validate_consolidated_data(
        raw_df=raw_df,
        manifests=manifests,
        file_exceptions=file_exceptions,
        roster=roster,
        config=config,
    )
    kpis = compute_executive_kpis(master_df, anomalies_df, manifest_df, roster)
    analytics = compute_visual_analytics(master_df, anomalies_df, manifest_df, roster)
    t_val = time.perf_counter() - t_val_start
    _check_cancel()
    _notify(
        "excel_master",
        58,
        f"Validation complete in {t_val:.2f}s ({kpis['error_count']} Errors, {kpis['warning_count']} Warnings). Building Master Sales Report...",
    )

    date_tag = report_date_tag or config.period_end.strftime("%Y%m%d")
    output_dir.mkdir(parents=True, exist_ok=True)

    master_xlsx_path, v1 = resolve_writable_output_path(
        output_dir / f"Master_Sales_Report_{date_tag}.xlsx", allow_version_fallback
    )
    audit_xlsx_path, v2 = resolve_writable_output_path(
        output_dir / f"Anomaly_Audit_List_{date_tag}.xlsx", allow_version_fallback
    )
    mgmt_pptx_path, v3 = resolve_writable_output_path(
        output_dir / f"Weekly_Management_Review_{date_tag}.pptx", allow_version_fallback
    )
    kpis["versioned_fallback_used"] = bool(v1 or v2 or v3)

    # Stage 3: Module C Master Sales Workbook
    t_mx_start = time.perf_counter()
    generate_master_sales_workbook(
        master_df=master_df,
        manifest_df=manifest_df,
        roster=roster,
        config=config,
        output_path=master_xlsx_path,
    )
    t_mx = time.perf_counter() - t_mx_start
    _check_cancel()
    _notify("excel_audit", 80, f"Built {master_xlsx_path.name} in {t_mx:.2f}s. Building Anomaly Audit List...")

    # Stage 4: Module D1 Anomaly Audit Workbook
    t_ax_start = time.perf_counter()
    generate_anomaly_audit_workbook(
        anomalies_df=anomalies_df,
        config=config,
        output_path=audit_xlsx_path,
        input_dir=input_dir,
        master_report_path=master_xlsx_path,
    )
    t_ax = time.perf_counter() - t_ax_start
    _check_cancel()
    _notify("pptx", 88, f"Built {audit_xlsx_path.name} in {t_ax:.2f}s. Rendering Management Review PPTX...")

    # Stage 5: Module D2 Executive PowerPoint Deck
    t_pp_start = time.perf_counter()
    generate_management_pptx(
        master_df=master_df,
        anomalies_df=anomalies_df,
        manifest_df=manifest_df,
        kpis=kpis,
        roster=roster,
        config=config,
        output_path=mgmt_pptx_path,
    )
    t_pp = time.perf_counter() - t_pp_start
    t_total = time.perf_counter() - t0

    timings = {
        "ingestion_sec": round(t_ing, 3),
        "validation_sec": round(t_val, 3),
        "master_excel_sec": round(t_mx, 3),
        "audit_excel_sec": round(t_ax, 3),
        "pptx_sec": round(t_pp, 3),
        "total_sec": round(t_total, 3),
    }
    kpis["elapsed_sec"] = timings["total_sec"]

    _notify(
        "done",
        100,
        f"All 3 deliverables generated successfully in {t_total:.2f}s -> {output_dir}",
    )

    return PipelineResult(
        master_df=master_df,
        anomalies_df=anomalies_df,
        manifest_df=manifest_df,
        kpis=kpis,
        timings=timings,
        output_files={
            "master_report": master_xlsx_path,
            "audit_list": audit_xlsx_path,
            "management_pptx": mgmt_pptx_path,
        },
        analytics=analytics,
    )
