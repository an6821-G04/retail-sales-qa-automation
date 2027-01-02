"""Module B: Vectorized 13-Rule + Custom Watchlist (W1) Anomaly Detection Engine."""

from __future__ import annotations

import re
from collections import Counter
from datetime import date, datetime, timedelta
from typing import Any

import numpy as np
import pandas as pd

from src.models import (
    FileLevelException,
    FileManifestEntry,
    ValidationConfig,
    load_default_rules_json,
)

RULE_RECOMMENDED_ACTIONS: dict[str, str] = {
    "R1": "Add missing core header column(s) and resubmit store spreadsheet.",
    "R2": "Fill in missing/blank transaction field(s) from POS receipt log.",
    "R3": "Verify POS receipt log and remove duplicate pasted transaction row.",
    "R4": "Reconcile Quantity, Unit_Price, Discount, and Reported_Sales math.",
    "R5": "Correct invalid calendar date or move out-of-period row to proper week.",
    "R6": "Add 'Return/Refund' remark for legitimate returns or verify $0.00 giveaway.",
    "R7": "Check SKU unit price for decimal-shift typo or verify promo discount cap.",
    "R8": "Verify single-line unit quantity (check if barcode was scanned into Qty).",
    "R9": "Follow up with store manager for missing weekly report or zero-sales explanation.",
    "R10": "Review store/SKU sales against rolling history and verify promotion, closure, or data completeness.",
    "R11": "Review weekly sales volatility, check intermittent data, and verify promotion/closure calendar.",
    "R12": "Review robust statistical outlier and verify POS receipt, SKU master, or data extraction.",
    "R13": "Review Pareto concentration shift and verify core store/SKU contribution changes.",
    "W1": "Priority watchlist / materiality condition triggered — verify authorization & POS documentation.",
}

_DATE_FORMATS: tuple[str, ...] = (
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%d/%m/%Y",
    "%d-%m-%Y",
    "%Y-%m-%d %H:%M:%S",
    "%d/%m/%Y %H:%M:%S",
    "%d %b %Y",
    "%d %B %Y",
    "%b %d, %Y",
)


def parse_strict_date(val: Any) -> date | None:
    """Parse a raw Sale_Date value into a valid calendar date, returning None on invalid dates."""
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return None
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if 30000 <= float(val) <= 70000:
            try:
                return date(1899, 12, 30) + timedelta(days=int(val))
            except Exception:
                return None
        return None

    text = str(val).strip()
    if not text:
        return None

    if len(text) == 10 and text[4] == "-" and text[7] == "-":
        try:
            return date(int(text[0:4]), int(text[5:7]), int(text[8:10]))
        except ValueError:
            return None

    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _fmt_diff_currency(diff_val: float) -> str:
    sign = "+" if diff_val >= 0 else "-"
    return f"{sign}${abs(diff_val):,.2f}"


def _fmt_qty(val: float) -> str:
    if float(val).is_integer():
        return f"{int(val)}"
    return f"{val:.2f}"


def validate_consolidated_data(
    raw_df: pd.DataFrame,
    manifests: list[FileManifestEntry],
    file_exceptions: list[FileLevelException],
    roster: dict[str, dict[str, str]],
    config: ValidationConfig,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Execute the configured rules and Custom Watchlist W1 without mutating raw store figures.
    Supports per-rule severity escalation ('HIGHLIGHT' > 'ERROR' > 'WARNING' > 'PASS').
    """
    rules_meta = load_default_rules_json(config.rules_json_path)
    return_keywords: list[str] = [
        kw.lower()
        for kw in rules_meta.get("return_keywords", ["return", "refund", "exchange", "void", "credit"])
    ]

    df = raw_df.copy()
    n_rows = len(df)
    row_impact = np.zeros(n_rows, dtype=float)
    parsed_dates: list[date | None] = []
    extra_file_exceptions: list[FileLevelException] = []

    if n_rows > 0:
        date_cache: dict[Any, tuple[date | None, str, Any]] = {}
        day_of_week: list[str] = []
        normalized_sale_date: list[Any] = []

        for raw_v in df["Sale_Date"].tolist():
            cached = date_cache.get(raw_v)
            if cached is None:
                dt = parse_strict_date(raw_v)
                if dt is not None:
                    cached = (dt, dt.strftime("%A"), dt.isoformat())
                else:
                    cached = (None, "Invalid/Blank", raw_v)
                try:
                    date_cache[raw_v] = cached
                except TypeError:
                    pass
            parsed_dates.append(cached[0])
            day_of_week.append(cached[1])
            normalized_sale_date.append(cached[2])

        df["Sale_Date"] = pd.Series(normalized_sale_date, index=df.index, dtype="object")
        df["Day_of_Week"] = day_of_week

        num_qty = pd.to_numeric(df["Quantity"], errors="coerce")
        num_price = pd.to_numeric(df["Unit_Price"], errors="coerce")
        num_disc = pd.to_numeric(df["Discount"], errors="coerce").fillna(0.0)
        num_sales = pd.to_numeric(df["Reported_Sales"], errors="coerce")

        # Default financial exposure per row = |Reported_Sales| (fallback to |Qty * Unit_Price|)
        fallback_gross = (num_qty.fillna(0.0) * num_price.fillna(0.0)).abs()
        row_impact = num_sales.abs().fillna(fallback_gross).to_numpy(dtype=float, copy=True)

        txn_series = df["Transaction_ID"].fillna("").astype(str).str.strip()
        sku_series = df["SKU_Code"].fillna("").astype(str).str.strip()
        store_series = df["Store_ID"].fillna("").astype(str).str.strip().str.upper()
        sale_date_blank = df["Sale_Date"].isna() | (df["Sale_Date"].astype(str).str.strip() == "")

        row_rules: list[list[str]] = [[] for _ in range(n_rows)]
        row_msgs: list[list[str]] = [[] for _ in range(n_rows)]
        row_has_highlight = np.zeros(n_rows, dtype=bool)
        row_has_error = np.zeros(n_rows, dtype=bool)
        row_has_warning = np.zeros(n_rows, dtype=bool)

        def _mark_severity(idx_i: int, sev_level: str) -> None:
            if sev_level == "HIGHLIGHT":
                row_has_highlight[idx_i] = True
            elif sev_level == "ERROR":
                row_has_error[idx_i] = True
            elif sev_level == "WARNING":
                row_has_warning[idx_i] = True

        # ------------------------------------------------------------------
        # R2: Critical Null Values
        # ------------------------------------------------------------------
        sev_r2 = config.effective_severity("R2")
        if sev_r2 != "OFF":
            r2_txn = txn_series == ""
            r2_date = sale_date_blank
            r2_qty = num_qty.isna()
            r2_price = num_price.isna()
            r2_sales = num_sales.isna()
            r2_any = r2_txn | r2_date | r2_qty | r2_price | r2_sales

            for idx in np.flatnonzero(r2_any.to_numpy()):
                missing_fields: list[str] = []
                if r2_txn.iat[idx]:
                    missing_fields.append("Transaction_ID")
                if r2_date.iat[idx]:
                    missing_fields.append("Sale_Date")
                if r2_qty.iat[idx]:
                    missing_fields.append("Quantity")
                if r2_price.iat[idx]:
                    missing_fields.append("Unit_Price")
                if r2_sales.iat[idx]:
                    missing_fields.append("Reported_Sales")
                row_rules[idx].append("R2")
                row_msgs[idx].append(
                    f"[R2] Critical null or non-numeric value in: {', '.join(missing_fields)}."
                )
                _mark_severity(idx, sev_r2)

        # ------------------------------------------------------------------
        # R3: Duplicate Transaction IDs
        # ------------------------------------------------------------------
        sev_r3 = config.effective_severity("R3")
        if sev_r3 != "OFF":
            non_empty_txn = txn_series != ""
            dup_mask = non_empty_txn & txn_series.duplicated(keep="first")
            if dup_mask.any():
                first_seen: dict[str, tuple[str, Any, str]] = {}
                src_files = df["Source_File"].tolist()
                orig_rows = df["Original_Row_Num"].tolist()
                store_ids = store_series.tolist()
                txns = txn_series.tolist()

                for idx, tval in enumerate(txns):
                    if not tval:
                        continue
                    if tval not in first_seen:
                        first_seen[tval] = (src_files[idx], orig_rows[idx], store_ids[idx])
                    else:
                        f_file, f_row, f_sid = first_seen[tval]
                        scope = "intra-store" if f_file == src_files[idx] else f"cross-store ({f_sid})"
                        row_rules[idx].append("R3")
                        row_msgs[idx].append(
                            f"[R3] Duplicate Transaction_ID '{tval}' ({scope}; first seen in {f_file} Row {f_row})."
                        )
                        _mark_severity(idx, sev_r3)

        # ------------------------------------------------------------------
        # R4: Arithmetic Mismatch
        # ------------------------------------------------------------------
        sev_r4 = config.effective_severity("R4")
        if sev_r4 != "OFF":
            valid_math = num_qty.notna() & num_price.notna() & num_sales.notna()
            raw_expected = num_qty * num_price - num_disc
            rounded_expected = raw_expected.round(2)
            tol = float(config.rounding_tolerance) + 1e-9
            r4_mask = (
                valid_math
                & ((raw_expected - num_sales).abs() > tol)
                & ((rounded_expected - num_sales).abs() > tol)
            )
            for idx in np.flatnonzero(r4_mask.to_numpy()):
                q_v = float(num_qty.iat[idx])
                p_v = float(num_price.iat[idx])
                d_v = float(num_disc.iat[idx])
                exp_v = float(rounded_expected.iat[idx])
                rep_v = float(num_sales.iat[idx])
                diff_v = rep_v - exp_v
                row_impact[idx] = abs(diff_v)
                row_rules[idx].append("R4")
                row_msgs[idx].append(
                    f"[R4] Expected ${exp_v:,.2f} ({_fmt_qty(q_v)} x ${p_v:,.2f} - ${d_v:,.2f}), "
                    f"Reported ${rep_v:,.2f}, Diff {_fmt_diff_currency(diff_v)}."
                )
                _mark_severity(idx, sev_r4)

        # ------------------------------------------------------------------
        # R5: Out-of-Period / Invalid Date
        # ------------------------------------------------------------------
        sev_r5 = config.effective_severity("R5")
        if sev_r5 != "OFF":
            raw_dates_list = df["Sale_Date"].tolist()
            p_start = config.period_start
            p_end = config.period_end
            for idx, p_dt in enumerate(parsed_dates):
                if sale_date_blank.iat[idx]:
                    continue
                if p_dt is None:
                    row_rules[idx].append("R5")
                    row_msgs[idx].append(f"[R5] Invalid calendar Sale_Date '{raw_dates_list[idx]}'.")
                    _mark_severity(idx, sev_r5)
                elif p_dt < p_start or p_dt > p_end:
                    row_rules[idx].append("R5")
                    row_msgs[idx].append(
                        f"[R5] Out-of-period Sale_Date {p_dt.isoformat()} "
                        f"(expected {p_start.isoformat()} to {p_end.isoformat()})."
                    )
                    _mark_severity(idx, sev_r5)

        remarks_text = (
            df["Remarks"].fillna("").astype(str)
            + " "
            + txn_series
            + " "
            + df["Category"].fillna("").astype(str)
        ).str.lower()
        if return_keywords:
            kw_pattern = "|".join(re.escape(kw) for kw in return_keywords)
            has_return_tag = remarks_text.str.contains(kw_pattern, regex=True, na=False)
        else:
            has_return_tag = pd.Series(False, index=df.index)

        # ------------------------------------------------------------------
        # R6: Unmarked Negative / Zero Values
        # ------------------------------------------------------------------
        sev_r6 = config.effective_severity("R6")
        if sev_r6 != "OFF":
            zero_price = num_price.notna() & (num_price == 0.0)
            zero_qty = num_qty.notna() & (num_qty == 0.0)
            unmarked_neg = ((num_qty < 0) | (num_price < 0) | (num_sales < 0)) & (~has_return_tag)
            r6_mask = zero_price | zero_qty | unmarked_neg
            for idx in np.flatnonzero(r6_mask.to_numpy()):
                reasons: list[str] = []
                if zero_price.iat[idx]:
                    reasons.append("Unit_Price = $0.00 (unauthorized giveaway check)")
                if zero_qty.iat[idx]:
                    reasons.append("Quantity = 0 units")
                if unmarked_neg.iat[idx]:
                    q_s = _fmt_qty(float(num_qty.iat[idx])) if num_qty.notna().iat[idx] else "NaN"
                    p_s = f"${float(num_price.iat[idx]):,.2f}" if num_price.notna().iat[idx] else "NaN"
                    reasons.append(f"Negative value (Qty={q_s}, Price={p_s}) without Return/Refund tag")
                row_rules[idx].append("R6")
                row_msgs[idx].append(f"[R6] {'; '.join(reasons)}.")
                _mark_severity(idx, sev_r6)

        # ------------------------------------------------------------------
        # R7: Price & Discount Distortion
        # ------------------------------------------------------------------
        sev_r7 = config.effective_severity("R7")
        gross_amt = num_qty * num_price
        if sev_r7 != "OFF":
            disc_distort = (num_disc < -1e-9) | (
                gross_amt.notna() & (gross_amt > 0) & (num_disc > gross_amt + 1e-9)
            )

            valid_sku_price = (sku_series != "") & num_price.notna() & (num_price > 0)
            if valid_sku_price.any():
                temp_price_df = pd.DataFrame(
                    {"sku": sku_series[valid_sku_price], "price": num_price[valid_sku_price]}
                )
                sku_median_map = temp_price_df.groupby("sku")["price"].median().to_dict()
                mapped_medians = sku_series.map(sku_median_map)
                price_dev = (num_price - mapped_medians).abs() / mapped_medians
                price_distort = (
                    valid_sku_price
                    & mapped_medians.notna()
                    & (mapped_medians > 0)
                    & (price_dev > float(config.price_deviation_pct) + 1e-9)
                )
            else:
                mapped_medians = pd.Series(np.nan, index=df.index)
                price_distort = pd.Series(False, index=df.index)

            r7_mask = disc_distort | price_distort
            for idx in np.flatnonzero(r7_mask.to_numpy()):
                parts: list[str] = []
                if disc_distort.iat[idx]:
                    d_v = float(num_disc.iat[idx])
                    g_v = float(gross_amt.iat[idx]) if gross_amt.notna().iat[idx] else 0.0
                    parts.append(f"Discount ${d_v:,.2f} distorts gross line amount ${g_v:,.2f}")
                if price_distort.iat[idx]:
                    p_v = float(num_price.iat[idx])
                    m_v = float(mapped_medians.iat[idx])
                    pct = (p_v - m_v) / m_v
                    parts.append(
                        f"Unit_Price ${p_v:,.2f} deviates {pct:+.1%} from chain SKU median ${m_v:,.2f}"
                    )
                row_rules[idx].append("R7")
                row_msgs[idx].append(f"[R7] {'; '.join(parts)}.")
                _mark_severity(idx, sev_r7)

        # ------------------------------------------------------------------
        # R8: Extreme Quantity Outliers — Vectorized Leave-One-Out
        # ------------------------------------------------------------------
        sev_r8 = config.effective_severity("R8")
        if sev_r8 != "OFF":
            max_cap = float(config.max_single_line_qty)
            mult = float(config.qty_outlier_multiplier)
            pos_qty_mask = num_qty.notna() & (num_qty > 0)
            ref_mask = (sku_series != "") & pos_qty_mask & (num_qty <= max_cap)

            if ref_mask.any():
                ref_df = pd.DataFrame(
                    {
                        "store": store_series[ref_mask],
                        "sku": sku_series[ref_mask],
                        "qty": num_qty[ref_mask],
                    }
                )
                chain_sku_mean = ref_df.groupby("sku")["qty"].mean()
                ss_stats = ref_df.groupby(["store", "sku"])["qty"].agg(["sum", "count"])

                key_index = pd.MultiIndex.from_arrays([store_series, sku_series])
                s_sum_arr = ss_stats["sum"].reindex(key_index).fillna(0.0).to_numpy()
                s_cnt_arr = ss_stats["count"].reindex(key_index).fillna(0).to_numpy()
                chain_arr = sku_series.map(chain_sku_mean).fillna(0.0).to_numpy()
            else:
                s_sum_arr = np.zeros(n_rows, dtype=float)
                s_cnt_arr = np.zeros(n_rows, dtype=float)
                chain_arr = np.zeros(n_rows, dtype=float)

            qtys_arr = num_qty.fillna(0.0).to_numpy()
            ref_arr = ref_mask.to_numpy()

            loo_denom = np.maximum(s_cnt_arr - 1.0, 1.0)
            cnt_denom = np.maximum(s_cnt_arr, 1.0)
            baseline_arr = np.where(
                ref_arr & (s_cnt_arr >= 4),
                (s_sum_arr - qtys_arr) / loo_denom,
                np.where((~ref_arr) & (s_cnt_arr >= 3), s_sum_arr / cnt_denom, chain_arr),
            )

            over_cap_arr = pos_qty_mask.to_numpy() & (qtys_arr > max_cap)
            over_mult_arr = pos_qty_mask.to_numpy() & (baseline_arr > 0) & (qtys_arr > mult * baseline_arr + 1e-9)
            for idx in np.flatnonzero(over_cap_arr | over_mult_arr):
                qv = float(qtys_arr[idx])
                base_v = float(baseline_arr[idx])
                why: list[str] = []
                if over_cap_arr[idx]:
                    why.append(f"exceeds {int(max_cap)}-unit cap")
                if over_mult_arr[idx]:
                    why.append(f"exceeds {mult:g}x SKU average ({base_v:.1f} units)")
                row_rules[idx].append("R8")
                row_msgs[idx].append(
                    f"[R8] Extreme Quantity ({_fmt_qty(qv)} units) {' and '.join(why)}."
                )
                _mark_severity(idx, sev_r8)

        # ------------------------------------------------------------------
        # Tier 4: Commercial Performance & Stability (R10-R13)
        # ------------------------------------------------------------------
        tier4_active = any(config.effective_severity(rid) != "OFF" for rid in ("R10", "R11", "R12", "R13"))
        if tier4_active:
            current_week = config.period_end - timedelta(days=config.period_end.weekday())
            week_start = current_week - timedelta(weeks=config.tier4_rolling_weeks)
            row_week = pd.Series(
                [p_dt - timedelta(days=p_dt.weekday()) if p_dt is not None else None for p_dt in parsed_dates],
                index=df.index,
                dtype="object",
            )
            current_week_mask = row_week.eq(current_week)
            sales_by_row = num_sales.fillna(0.0)
            weekly_df = pd.DataFrame(
                {
                    "store": store_series,
                    "sku": sku_series,
                    "week": row_week,
                    "sales": sales_by_row,
                }
            ).dropna(subset=["week"])
            weekly_store = (
                weekly_df.groupby(["store", "week"], sort=True)["sales"].sum().reset_index()
            )
            weekly_sku = (
                weekly_df.groupby(["sku", "week"], sort=True)["sales"].sum().reset_index()
            )

            def _baseline_values(frame: pd.DataFrame, key_col: str, key: str) -> np.ndarray:
                sub = frame[
                    (frame[key_col] == key)
                    & (frame["week"] >= week_start)
                    & (frame["week"] < current_week)
                ]
                return sub["sales"].to_numpy(dtype=float)

            def _current_value(frame: pd.DataFrame, key_col: str, key: str) -> float | None:
                sub = frame[(frame[key_col] == key) & (frame["week"] == current_week)]
                if sub.empty:
                    return None
                return float(sub["sales"].iloc[0])

            def _robust_cv(values: np.ndarray) -> float:
                if len(values) == 0:
                    return 0.0
                med = float(np.median(values))
                if med <= 0.0:
                    return 0.0
                mad = float(np.median(np.abs(values - med)))
                return 1.4826 * mad / med

            def _outlier_flags(values: np.ndarray, x: float) -> tuple[bool, float]:
                positive = values[values > 0.0]
                if x <= 0.0 or len(positive) < config.tier4_min_peer_samples:
                    return False, 0.0
                med = float(np.median(positive))
                if med <= 0.0:
                    return False, 0.0
                mad = float(np.median(np.abs(positive - med)))
                modified_z = 0.0 if mad <= 0.0 else 0.6745 * (x - med) / mad
                q1, q3 = np.percentile(positive, [25.0, 75.0])
                iqr = float(q3 - q1)
                lower = float(q1 - config.tier4_iqr_multiplier * iqr)
                upper = float(q3 + config.tier4_iqr_multiplier * iqr)
                return (
                    abs(modified_z) > config.tier4_outlier_modified_z
                    or x < lower
                    or x > upper,
                    modified_z,
                )

            # R10: Underperformance / Drop
            sev_r10 = config.effective_severity("R10")
            r10_store: set[str] = set()
            r10_sku: set[str] = set()
            if sev_r10 != "OFF":
                for sid in sorted(set(store_series.tolist())):
                    if not sid:
                        continue
                    baseline = _baseline_values(weekly_store, "store", sid)
                    current = _current_value(weekly_store, "store", sid)
                    if current is None or len(baseline) < config.tier4_min_samples:
                        continue
                    base_med = float(np.median(baseline))
                    if base_med <= 0.0:
                        continue
                    drop = (base_med - current) / base_med
                    p10 = float(np.percentile(baseline, config.tier4_bottom_pct))
                    if drop > config.tier4_drop_pct or current < p10:
                        r10_store.add(sid)
                for sku in sorted(set(sku_series.tolist())):
                    if not sku:
                        continue
                    baseline = _baseline_values(weekly_sku, "sku", sku)
                    current = _current_value(weekly_sku, "sku", sku)
                    if current is None or len(baseline) < config.tier4_min_samples:
                        continue
                    base_med = float(np.median(baseline))
                    if base_med <= 0.0:
                        continue
                    drop = (base_med - current) / base_med
                    p10 = float(np.percentile(baseline, config.tier4_bottom_pct))
                    if drop > config.tier4_drop_pct or current < p10:
                        r10_sku.add(sku)
                representative_r10: dict[int, list[str]] = {}
                seen_r10_store: set[str] = set()
                seen_r10_sku: set[str] = set()
                for idx in np.flatnonzero(current_week_mask.to_numpy()):
                    sid = store_series.iat[idx]
                    sku = sku_series.iat[idx]
                    reasons: list[str] = []
                    if sid in r10_store and sid not in seen_r10_store:
                        reasons.append(f"Store {sid} underperformance")
                        seen_r10_store.add(sid)
                    if sku in r10_sku and sku not in seen_r10_sku:
                        reasons.append(f"SKU {sku} underperformance")
                        seen_r10_sku.add(sku)
                    if reasons:
                        representative_r10[idx] = reasons
                for idx, reasons in representative_r10.items():
                    row_rules[idx].append("R10")
                    row_msgs[idx].append(f"[R10] {'; '.join(reasons)} vs rolling baseline.")
                    _mark_severity(idx, sev_r10)

            # R11: Volatility / Instability
            sev_r11 = config.effective_severity("R11")
            r11_store: set[str] = set()
            r11_sku: set[str] = set()
            if sev_r11 != "OFF":
                for sid in sorted(set(store_series.tolist())):
                    if not sid:
                        continue
                    vals = _baseline_values(weekly_store, "store", sid)
                    current = _current_value(weekly_store, "store", sid)
                    if current is None:
                        continue
                    vals = np.append(vals, current)
                    if len(vals) < config.tier4_min_samples:
                        continue
                    mean = float(np.mean(vals))
                    positive = int(np.count_nonzero(vals > 0))
                    cv = float(np.std(vals, ddof=1) / mean) if mean > 0.0 and len(vals) > 1 else 0.0
                    if mean > 0.1 and positive >= 3 and (cv > config.tier4_cv_threshold or _robust_cv(vals) > config.tier4_cv_threshold):
                        r11_store.add(sid)
                for sku in sorted(set(sku_series.tolist())):
                    if not sku:
                        continue
                    vals = _baseline_values(weekly_sku, "sku", sku)
                    current = _current_value(weekly_sku, "sku", sku)
                    if current is None:
                        continue
                    vals = np.append(vals, current)
                    if len(vals) < config.tier4_min_samples:
                        continue
                    mean = float(np.mean(vals))
                    positive = int(np.count_nonzero(vals > 0))
                    cv = float(np.std(vals, ddof=1) / mean) if mean > 0.0 and len(vals) > 1 else 0.0
                    if mean > 0.1 and positive >= 3 and (cv > config.tier4_cv_threshold or _robust_cv(vals) > config.tier4_cv_threshold):
                        r11_sku.add(sku)
                representative_r11: dict[int, list[str]] = {}
                seen_r11_store: set[str] = set()
                seen_r11_sku: set[str] = set()
                for idx in np.flatnonzero(current_week_mask.to_numpy()):
                    sid = store_series.iat[idx]
                    sku = sku_series.iat[idx]
                    reasons: list[str] = []
                    if sid in r11_store and sid not in seen_r11_store:
                        reasons.append(f"Store {sid} volatility")
                        seen_r11_store.add(sid)
                    if sku in r11_sku and sku not in seen_r11_sku:
                        reasons.append(f"SKU {sku} volatility")
                        seen_r11_sku.add(sku)
                    if reasons:
                        representative_r11[idx] = reasons
                for idx, reasons in representative_r11.items():
                    row_rules[idx].append("R11")
                    row_msgs[idx].append(f"[R11] {'; '.join(reasons)} exceeds CV/MAD threshold.")
                    _mark_severity(idx, sev_r11)

            # R12: Robust Statistical Outlier
            sev_r12 = config.effective_severity("R12")
            r12_store: set[str] = set()
            r12_sku: set[str] = set()
            if sev_r12 != "OFF":
                current_store_vals = (
                    weekly_store[weekly_store["week"] == current_week].set_index("store")["sales"].to_dict()
                )
                current_sku_vals = (
                    weekly_sku[weekly_sku["week"] == current_week].set_index("sku")["sales"].to_dict()
                )
                store_peer = np.array(list(current_store_vals.values()), dtype=float)
                sku_peer = np.array(list(current_sku_vals.values()), dtype=float)
                for sid, x in current_store_vals.items():
                    flagged, _ = _outlier_flags(store_peer, float(x))
                    if flagged:
                        r12_store.add(sid)
                for sku, x in current_sku_vals.items():
                    flagged, _ = _outlier_flags(sku_peer, float(x))
                    if flagged:
                        r12_sku.add(sku)
                representative_r12: dict[int, list[str]] = {}
                seen_r12_store: set[str] = set()
                seen_r12_sku: set[str] = set()
                for idx in np.flatnonzero(current_week_mask.to_numpy()):
                    sid = store_series.iat[idx]
                    sku = sku_series.iat[idx]
                    reasons: list[str] = []
                    if sid in r12_store and sid not in seen_r12_store:
                        reasons.append(f"Store {sid} robust peer outlier")
                        seen_r12_store.add(sid)
                    if sku in r12_sku and sku not in seen_r12_sku:
                        reasons.append(f"SKU {sku} robust peer outlier")
                        seen_r12_sku.add(sku)
                    if reasons:
                        representative_r12[idx] = reasons
                for idx, reasons in representative_r12.items():
                    row_rules[idx].append("R12")
                    row_msgs[idx].append(f"[R12] {'; '.join(reasons)} (Modified Z/IQR).")
                    _mark_severity(idx, sev_r12)

            # R13: Pareto / Concentration Shift
            sev_r13 = config.effective_severity("R13")
            if sev_r13 != "OFF":
                def _concentration(frame: pd.DataFrame, key_col: str, week: date) -> float:
                    sub = frame[frame["week"] == week]
                    vals = sub["sales"].to_numpy(dtype=float)
                    if len(vals) == 0 or float(np.sum(vals)) <= 0.0:
                        return 0.0
                    top_n = max(1, int(np.ceil(len(vals) * 0.20)))
                    return float(np.sort(vals)[-top_n:].sum() / np.sum(vals))

                store_conc = []
                sku_conc = []
                for w in sorted(set(weekly_store["week"].tolist())):
                    if week_start <= w < current_week:
                        store_conc.append(_concentration(weekly_store, "store", w))
                        sku_conc.append(_concentration(weekly_sku, "sku", w))
                current_store_conc = _concentration(weekly_store, "store", current_week)
                current_sku_conc = _concentration(weekly_sku, "sku", current_week)
                if len(store_conc) >= config.tier4_min_samples and len(sku_conc) >= config.tier4_min_samples:
                    store_change = abs(current_store_conc - float(np.median(store_conc)))
                    sku_change = abs(current_sku_conc - float(np.median(sku_conc)))
                    if (
                        store_change > config.tier4_concentration_change_pct
                        or sku_change > config.tier4_concentration_change_pct
                    ):
                        extra_file_exceptions.append(
                            FileLevelException(
                                store_id="AGGREGATE",
                                store_name="Chain",
                                severity=sev_r13,
                                rule_id="R13",
                                source_file="AGGREGATE_TIER4",
                                source_sheet="Master_Sales_Data",
                                original_row_num="CURRENT_WEEK",
                                diagnostic_message=(
                                    f"[R13] Pareto concentration shift: Store top-20% share "
                                    f"{current_store_conc:.1%} vs baseline {np.median(store_conc):.1%}; "
                                    f"SKU top-20% share {current_sku_conc:.1%} vs baseline "
                                    f"{np.median(sku_conc):.1%}."
                                ),
                                recommended_action=RULE_RECOMMENDED_ACTIONS["R13"],
                            )
                        )

        # ------------------------------------------------------------------
        # W1: Custom User Watchlist & Materiality Highlight Triggers
        # ------------------------------------------------------------------
        wl = config.watchlist
        if wl.has_active_conditions():
            wl_sev = wl.severity.upper() if wl.severity.upper() in ("HIGHLIGHT", "ERROR", "WARNING") else "HIGHLIGHT"
            watch_st_set = {s.upper() for s in wl.watch_stores}
            watch_sk_set = {s.upper() for s in wl.watch_skus}

            m_store = store_series.isin(watch_st_set) if watch_st_set else pd.Series(False, index=df.index)
            m_sku = sku_series.str.upper().isin(watch_sk_set) if watch_sk_set else pd.Series(False, index=df.index)

            if wl.max_discount_pct > 0.0:
                disc_rate = np.where(
                    gross_amt.notna() & (gross_amt > 0),
                    num_disc / gross_amt,
                    0.0,
                )
                m_disc_cap = pd.Series(disc_rate > (wl.max_discount_pct + 1e-9), index=df.index)
            else:
                disc_rate = np.zeros(n_rows, dtype=float)
                m_disc_cap = pd.Series(False, index=df.index)

            if wl.high_value_threshold > 0.0:
                m_high_val = num_sales.notna() & (num_sales.abs() >= (wl.high_value_threshold - 1e-9))
            else:
                m_high_val = pd.Series(False, index=df.index)

            w1_mask = m_store | m_sku | m_disc_cap | m_high_val
            for idx in np.flatnonzero(w1_mask.to_numpy()):
                w_reasons: list[str] = []
                if m_store.iat[idx]:
                    w_reasons.append(f"Watchlist Store {store_series.iat[idx]}")
                if m_sku.iat[idx]:
                    w_reasons.append(f"Watchlist SKU {sku_series.iat[idx]}")
                if m_disc_cap.iat[idx]:
                    w_reasons.append(
                        f"Discount {float(disc_rate[idx]) * 100:.1f}% exceeds {wl.max_discount_pct * 100:.1f}% policy cap"
                    )
                if m_high_val.iat[idx]:
                    w_reasons.append(
                        f"High-value line ${abs(float(num_sales.iat[idx])):,.2f} >= ${wl.high_value_threshold:,.2f} materiality threshold"
                    )
                row_rules[idx].append("W1")
                row_msgs[idx].append(f"[W1] Custom Highlight: {'; '.join(w_reasons)}.")
                _mark_severity(idx, wl_sev)

        statuses_arr = np.where(
            row_has_highlight,
            "HIGHLIGHT",
            np.where(row_has_error, "ERROR", np.where(row_has_warning, "WARNING", "PASS")),
        )
        triggered_str = [""] * n_rows
        diag_str = [""] * n_rows
        for idx in np.flatnonzero(row_has_highlight | row_has_error | row_has_warning):
            triggered_str[idx] = ", ".join(row_rules[idx])
            diag_str[idx] = " | ".join(row_msgs[idx])

        df["Validation_Status"] = statuses_arr
        df["Triggered_Rules"] = triggered_str
        df["Diagnostic_Message"] = diag_str
    else:
        df["Day_of_Week"] = pd.Series(dtype="object")
        df["Validation_Status"] = pd.Series(dtype="object")
        df["Triggered_Rules"] = pd.Series(dtype="object")
        df["Diagnostic_Message"] = pd.Series(dtype="object")

    # ------------------------------------------------------------------
    # R9: Store-Level Missing / Zero-Sales Audit & Manifest Rollup
    # ------------------------------------------------------------------
    all_exceptions: list[FileLevelException] = list(file_exceptions) + extra_file_exceptions
    updated_manifests: list[FileManifestEntry] = []

    if n_rows > 0:
        file_status_counts = (
            df.groupby(["Source_File", "Validation_Status"]).size().unstack(fill_value=0)
        )
        store_sales_sums = (
            pd.to_numeric(df["Reported_Sales"], errors="coerce")
            .fillna(0.0)
            .groupby(df["Source_File"])
            .sum()
            .to_dict()
        )
    else:
        file_status_counts = pd.DataFrame()
        store_sales_sums = {}

    seen_store_ids: set[str] = set()
    store_file_counts = Counter(
        m.store_id for m in manifests if m.store_id and m.store_id != "UNKNOWN"
    )
    sev_r9 = config.effective_severity("R9")

    for man in manifests:
        if man.store_id and man.store_id != "UNKNOWN":
            seen_store_ids.add(man.store_id)
            if store_file_counts[man.store_id] > 1:
                dup_note = f"Multiple files ({store_file_counts[man.store_id]}) submitted for {man.store_id}."
                man.notes = f"{man.notes} {dup_note}".strip()

        if man.source_file in file_status_counts.index:
            row_cnts = file_status_counts.loc[man.source_file]
            man.passed_rows = int(row_cnts.get("PASS", 0))
            man.highlight_rows = int(row_cnts.get("HIGHLIGHT", 0))
            man.warning_rows = int(row_cnts.get("WARNING", 0))
            man.error_rows = int(row_cnts.get("ERROR", 0))
            if man.highlight_rows > 0 or man.error_rows > 0 or man.warning_rows > 0:
                man.ingestion_status = "HIGHLIGHTED_ROWS" if man.highlight_rows > 0 else "FLAGGED_ROWS"

        if sev_r9 != "OFF":
            if man.ingestion_status == "EMPTY_FILE_R9":
                if sev_r9 == "HIGHLIGHT":
                    man.highlight_rows = max(man.highlight_rows, 1)
                elif sev_r9 == "WARNING":
                    man.warning_rows = max(man.warning_rows, 1)
                else:
                    man.error_rows = max(man.error_rows, 1)
                all_exceptions.append(
                    FileLevelException(
                        store_id=man.store_id,
                        store_name=man.store_name,
                        severity=sev_r9,
                        rule_id="R9",
                        source_file=man.source_file,
                        source_sheet=man.source_sheet,
                        original_row_num="EMPTY",
                        diagnostic_message=f"[R9] Store file '{man.source_file}' contains 0 transaction rows.",
                        recommended_action=RULE_RECOMMENDED_ACTIONS["R9"],
                    )
                )
            elif man.total_rows > 0 and store_sales_sums.get(man.source_file, 0.0) <= 0.0:
                man.ingestion_status = "ZERO_SALES_R9"
                man.notes = "Total reported store sales <= $0.00."
                all_exceptions.append(
                    FileLevelException(
                        store_id=man.store_id,
                        store_name=man.store_name,
                        severity=sev_r9,
                        rule_id="R9",
                        source_file=man.source_file,
                        source_sheet=man.source_sheet,
                        original_row_num="STORE_TOTAL",
                        diagnostic_message=(
                            f"[R9] Store {man.store_id} ({man.store_name}) reported "
                            f"${store_sales_sums.get(man.source_file, 0.0):,.2f} total weekly sales."
                        ),
                        recommended_action=RULE_RECOMMENDED_ACTIONS["R9"],
                    )
                )

        updated_manifests.append(man)

    if sev_r9 != "OFF" and roster:
        for sid, meta in sorted(roster.items()):
            if sid not in seen_store_ids:
                updated_manifests.append(
                    FileManifestEntry(
                        store_id=sid,
                        store_name=meta["Store_Name"],
                        region=meta["Region"],
                        source_file="MISSING_SUBMISSION",
                        source_sheet="N/A",
                        header_row=None,
                        total_rows=0,
                        passed_rows=0,
                        highlight_rows=1 if sev_r9 == "HIGHLIGHT" else 0,
                        warning_rows=1 if sev_r9 == "WARNING" else 0,
                        error_rows=1 if sev_r9 == "ERROR" else 0,
                        ingestion_status="MISSING_SUBMISSION_R9",
                        notes="Expected store did not submit a weekly sales file.",
                    )
                )
                all_exceptions.append(
                    FileLevelException(
                        store_id=sid,
                        store_name=meta["Store_Name"],
                        severity=sev_r9,
                        rule_id="R9",
                        source_file="MISSING_SUBMISSION",
                        source_sheet="N/A",
                        original_row_num="MISSING",
                        diagnostic_message=(
                            f"[R9] Expected outlet {sid} ({meta['Store_Name']}) did not submit a weekly report."
                        ),
                        recommended_action=RULE_RECOMMENDED_ACTIONS["R9"],
                    )
                )

    ordered_master_cols = [
        "Transaction_ID",
        "Store_ID",
        "Store_Name",
        "Sale_Date",
        "Day_of_Week",
        "SKU_Code",
        "Category",
        "Quantity",
        "Unit_Price",
        "Discount",
        "Reported_Sales",
        "Source_File",
        "Source_Sheet",
        "Original_Row_Num",
        "Validation_Status",
        "Triggered_Rules",
        "Diagnostic_Message",
    ]
    master_df = df[ordered_master_cols].copy()

    # Build Anomalies Audit DataFrame (HIGHLIGHT sorted first, then ERROR, then WARNING)
    audit_records: list[dict[str, Any]] = []
    for exc in all_exceptions:
        audit_records.append(
            {
                "Scope": "FILE / STORE",
                "Store_ID": exc.store_id,
                "Store_Name": exc.store_name,
                "Severity": exc.severity,
                "Triggered_Rules": exc.rule_id,
                "Diagnostic_Message": exc.diagnostic_message,
                "Recommended_Action": exc.recommended_action,
                "Source_File": exc.source_file,
                "Source_Sheet": exc.source_sheet,
                "Original_Row_Num": exc.original_row_num,
                "Transaction_ID": None,
                "Sale_Date": None,
                "SKU_Code": None,
                "Category": None,
                "Quantity": None,
                "Unit_Price": None,
                "Discount": None,
                "Reported_Sales": None,
                "Impact_Amount": 0.0,
                "Review_Status": "Pending Review",
                "Auditor_Note": "",
            }
        )

    flagged_indices = np.flatnonzero((master_df["Validation_Status"] != "PASS").to_numpy()) if n_rows > 0 else []
    if len(flagged_indices) > 0:
        flagged_sub = master_df.iloc[flagged_indices]
        impacts_sub = row_impact[flagged_indices]
        for row, imp_v in zip(flagged_sub.to_dict("records"), impacts_sub):
            rules_tokens = [t.strip() for t in str(row["Triggered_Rules"]).split(",") if t.strip()]
            primary_rule = "W1" if ("W1" in rules_tokens and row["Validation_Status"] == "HIGHLIGHT") else (rules_tokens[0] if rules_tokens else "")
            action = RULE_RECOMMENDED_ACTIONS.get(primary_rule, "Review flagged source row and verify POS receipt.")
            audit_records.append(
                {
                    "Scope": "ROW",
                    "Store_ID": row["Store_ID"],
                    "Store_Name": row["Store_Name"],
                    "Severity": row["Validation_Status"],
                    "Triggered_Rules": row["Triggered_Rules"],
                    "Diagnostic_Message": row["Diagnostic_Message"],
                    "Recommended_Action": action,
                    "Source_File": row["Source_File"],
                    "Source_Sheet": row["Source_Sheet"],
                    "Original_Row_Num": row["Original_Row_Num"],
                    "Transaction_ID": row["Transaction_ID"],
                    "Sale_Date": row["Sale_Date"],
                    "SKU_Code": row["SKU_Code"],
                    "Category": row["Category"],
                    "Quantity": row["Quantity"],
                    "Unit_Price": row["Unit_Price"],
                    "Discount": row["Discount"],
                    "Reported_Sales": row["Reported_Sales"],
                    "Impact_Amount": round(float(imp_v), 2),
                    "Review_Status": "Pending Review",
                    "Auditor_Note": "",
                }
            )

    audit_cols = [
        "Scope",
        "Store_ID",
        "Store_Name",
        "Severity",
        "Triggered_Rules",
        "Diagnostic_Message",
        "Recommended_Action",
        "Source_File",
        "Source_Sheet",
        "Original_Row_Num",
        "Transaction_ID",
        "Sale_Date",
        "SKU_Code",
        "Category",
        "Quantity",
        "Unit_Price",
        "Discount",
        "Reported_Sales",
        "Impact_Amount",
        "Review_Status",
        "Auditor_Note",
    ]
    anomalies_df = pd.DataFrame(audit_records, columns=audit_cols)
    if not anomalies_df.empty:
        severity_rank = anomalies_df["Severity"].map({"HIGHLIGHT": 0, "ERROR": 1, "WARNING": 2}).fillna(3)
        anomalies_df = (
            anomalies_df.assign(_sev=severity_rank)
            .sort_values(by=["_sev", "Store_ID", "Source_File"], kind="mergesort")
            .drop(columns=["_sev"])
            .reset_index(drop=True)
        )

    manifest_rows = [
        {
            "Store_ID": m.store_id,
            "Store_Name": m.store_name,
            "Region": m.region,
            "Source_File": m.source_file,
            "Source_Sheet": m.source_sheet,
            "Header_Row_Detected": m.header_row if m.header_row is not None else "N/A",
            "Total_Rows": m.total_rows,
            "Passed_Rows": m.passed_rows,
            "Warning_Rows": m.warning_rows,
            "Error_Rows": m.error_rows + m.highlight_rows,
            "Flagged_Rows": m.highlight_rows + m.warning_rows + m.error_rows,
            "Ingestion_Status": m.ingestion_status,
            "Notes": (
                f"{m.notes} ({m.highlight_rows} Highlighted)".strip()
                if m.highlight_rows > 0
                else m.notes
            ),
        }
        for m in sorted(updated_manifests, key=lambda x: (x.store_id, x.source_file))
    ]
    manifest_df = pd.DataFrame(manifest_rows)

    return master_df, anomalies_df, manifest_df


def format_store_correction_request(
    anomalies_df: pd.DataFrame,
    period_start: date,
    period_end: date,
    store_id: str | None = None,
) -> str:
    """
    Build a plain-English Store Manager Correction Request message ready to paste
    into email, Teams, or Slack (scoped to one store or all flagged stores).
    """
    if anomalies_df is None or anomalies_df.empty:
        return (
            f"Weekly Sales Audit ({period_start.isoformat()} to {period_end.isoformat()}): "
            "No anomalies detected — all submitted records passed validation."
        )

    subset = anomalies_df
    if store_id and store_id.upper() != "ALL":
        subset = anomalies_df[anomalies_df["Store_ID"].astype(str).str.upper() == store_id.upper()]
        if subset.empty:
            return (
                f"Store {store_id.upper()} — Weekly Sales Audit "
                f"({period_start.isoformat()} to {period_end.isoformat()}): 0 anomalies flagged."
            )

    stores = subset["Store_ID"].astype(str).unique().tolist()
    hl_cnt = int((subset["Severity"] == "HIGHLIGHT").sum())
    err_cnt = int((subset["Severity"] == "ERROR").sum())
    warn_cnt = int((subset["Severity"] == "WARNING").sum())
    exposure = float(pd.to_numeric(subset.get("Impact_Amount", 0.0), errors="coerce").fillna(0.0).sum())

    hl_txt = f"{hl_cnt} Escalated Highlight, " if hl_cnt > 0 else ""
    if len(stores) == 1:
        sid = stores[0]
        sname = str(subset["Store_Name"].iloc[0] or sid)
        header = (
            f"Subject: [Action Required] Weekly Sales Report Audit Correction — {sid} ({sname})\n"
            f"Reporting Window: {period_start.isoformat()} to {period_end.isoformat()}\n\n"
            f"Hi {sname} Store Management Team,\n\n"
            f"Our automated weekly sales consolidation flagged {len(subset)} item(s) "
            f"({hl_txt}{err_cnt} Error, {warn_cnt} Warning | Financial Exposure: ${exposure:,.2f}) in your submission. "
            f"Because our audit policy preserves raw store figures without silent modification, "
            f"please verify and confirm the following line(s):\n"
        )
    else:
        header = (
            f"Subject: Weekly Regional Sales Audit Exception Summary "
            f"({period_start.isoformat()} to {period_end.isoformat()})\n"
            f"Flagged Outlets: {len(stores)}  |  Total Findings: {len(subset)} "
            f"({hl_txt}{err_cnt} Errors, {warn_cnt} Warnings | Total Exposure: ${exposure:,.2f})\n"
        )

    lines: list[str] = [header]
    for idx, rec in enumerate(subset.to_dict("records"), start=1):
        loc = f"{rec.get('Source_File', 'N/A')}"
        sheet = rec.get("Source_Sheet")
        if sheet and sheet not in ("N/A", "CSV"):
            loc += f" [Tab: {sheet}]"
        loc += f" • Row {rec.get('Original_Row_Num', 'N/A')}"
        txn = rec.get("Transaction_ID")
        txn_part = f" | Txn: {txn}" if txn not in (None, "", "None") else ""
        sev_label = f"★ {rec.get('Severity')}" if rec.get("Severity") == "HIGHLIGHT" else str(rec.get("Severity"))
        note = str(rec.get("Auditor_Note", "")).strip()
        note_line = f"\n   Auditor : {note}" if note else ""
        lines.append(
            f"{idx}. [{sev_label}] {rec.get('Store_ID')} — {loc}{txn_part}\n"
            f"   Finding : {rec.get('Diagnostic_Message')}\n"
            f"   Action  : {rec.get('Recommended_Action')}{note_line}"
        )

    lines.append(
        "\nPlease reply with the reconciled workbook or POS receipt confirmation. Thank you!"
    )
    return "\n".join(lines)
