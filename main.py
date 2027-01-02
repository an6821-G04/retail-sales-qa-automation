"""Main entry point for Sales Audit Studio — Multi-Store Sales Consolidation & Anomaly Checker."""

from __future__ import annotations

import argparse
import sys
from datetime import date
from pathlib import Path

from src.models import ALL_RULE_IDS, AUDIT_PRESETS, CustomWatchlistConfig, ValidationConfig, parse_code_list
from src.pipeline import detect_reporting_period_from_folder, run_consolidation_pipeline
from src.report_excel import export_store_dispatch_packs


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Sales Audit Studio — Multi-Store Sales Consolidation and 13-Rule Anomaly Workbench"
    )
    parser.add_argument(
        "--cli",
        action="store_true",
        help="Run in headless command-line mode instead of launching the Qt 6 desktop workbench.",
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=Path("sample_data/input_stores"),
        help="Directory containing store .xlsx/.xls/.csv files.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("sample_outputs"),
        help="Directory where output Excel and PowerPoint deliverables will be saved.",
    )
    parser.add_argument(
        "--roster",
        type=Path,
        default=None,
        help="Optional custom master_store_roster.csv path for Rule R9 compliance audit.",
    )
    parser.add_argument(
        "--preset",
        choices=list(AUDIT_PRESETS.keys()),
        default="standard",
        help="Audit preset profile: standard, strict, or errors_only (default: standard).",
    )
    parser.add_argument(
        "--start-date",
        type=str,
        default=None,
        help="Reporting period start date (YYYY-MM-DD). Auto-detected if omitted in CLI mode.",
    )
    parser.add_argument(
        "--end-date",
        type=str,
        default=None,
        help="Reporting period end date (YYYY-MM-DD). Auto-detected if omitted in CLI mode.",
    )
    parser.add_argument(
        "--tolerance",
        type=float,
        default=None,
        help="Override arithmetic rounding tolerance in dollars (e.g., 0.01).",
    )
    parser.add_argument(
        "--price-deviation",
        type=float,
        default=None,
        help="Override R7 SKU median price deviation ratio (e.g., 0.30 for +/-30%%).",
    )
    parser.add_argument(
        "--max-qty",
        type=int,
        default=None,
        help="Override R8 single-line maximum quantity cap (e.g., 500).",
    )
    parser.add_argument(
        "--qty-multiplier",
        type=float,
        default=None,
        help="Override R8 store-SKU average outlier multiplier (e.g., 10.0).",
    )
    parser.add_argument(
        "--disable-rules",
        type=str,
        default="",
        help="Comma-separated rule IDs to disable (e.g., 'R7,R8').",
    )
    parser.add_argument(
        "--highlight-rules",
        type=str,
        default="",
        help="Comma-separated rule IDs to escalate to HIGHLIGHT spotlight (e.g., 'R6,R7').",
    )
    parser.add_argument(
        "--watch-stores",
        type=str,
        default="",
        help="Comma-separated Store_IDs to highlight via Custom Watchlist W1 (e.g., 'S015,S031').",
    )
    parser.add_argument(
        "--watch-skus",
        type=str,
        default="",
        help="Comma-separated SKU_Codes to highlight via Custom Watchlist W1 (e.g., 'SKU-1005').",
    )
    parser.add_argument(
        "--max-discount-pct",
        type=float,
        default=0.0,
        help="Custom W1 line discount rate cap ratio (e.g., 0.25 flags discounts > 25%%).",
    )
    parser.add_argument(
        "--high-value",
        type=float,
        default=0.0,
        help="Custom W1 dollar materiality threshold (e.g., 200.0 highlights lines >= $200).",
    )
    parser.add_argument(
        "--export-dispatches",
        action="store_true",
        help="Also export per-store isolated Excel correction packs into <output>/store_dispatches/.",
    )
    return parser


def main() -> int:
    args = build_arg_parser().parse_args()

    if not args.cli:
        from src.gui.app import launch_gui

        in_dir = args.input if args.input.exists() else None
        launch_gui(initial_input_dir=in_dir, initial_output_dir=args.output)
        return 0

    if not args.input.exists():
        print(f"[ERROR] Input directory does not exist: {args.input}", file=sys.stderr)
        return 1

    if args.roster is not None and not args.roster.exists():
        print(f"[ERROR] Custom roster file does not exist: {args.roster}", file=sys.stderr)
        return 1

    if args.start_date and args.end_date:
        try:
            p_start = date.fromisoformat(args.start_date)
            p_end = date.fromisoformat(args.end_date)
        except ValueError as exc:
            print(f"[ERROR] Invalid ISO date format (expected YYYY-MM-DD): {exc}", file=sys.stderr)
            return 1
    else:
        detected = detect_reporting_period_from_folder(
            args.input, exclude_dir=args.output, roster_path=args.roster
        )
        if detected is None:
            print("[ERROR] Could not auto-detect reporting dates; pass --start-date and --end-date.", file=sys.stderr)
            return 1
        p_start, p_end = detected

    if p_end < p_start:
        print("[ERROR] End date cannot be earlier than start date.", file=sys.stderr)
        return 1

    cfg = ValidationConfig.from_preset(
        args.preset,
        period_start=p_start,
        period_end=p_end,
        roster_path=args.roster,
    )
    if args.tolerance is not None:
        cfg.rounding_tolerance = args.tolerance
    if args.price_deviation is not None:
        cfg.price_deviation_pct = args.price_deviation
    if args.max_qty is not None:
        cfg.max_single_line_qty = args.max_qty
    if args.qty_multiplier is not None:
        cfg.qty_outlier_multiplier = args.qty_multiplier

    highlighted = {tok.strip().upper() for tok in args.highlight_rules.split(",") if tok.strip()}
    disabled = {tok.strip().upper() for tok in args.disable_rules.split(",") if tok.strip()}
    for rid in ALL_RULE_IDS:
        if rid in highlighted:
            cfg.set_rule_severity(rid, "HIGHLIGHT")
        if rid in disabled:
            cfg.set_rule_severity(rid, "OFF")

    w_stores = parse_code_list(args.watch_stores)
    w_skus = parse_code_list(args.watch_skus)
    if w_stores or w_skus or args.max_discount_pct > 0.0 or args.high_value > 0.0:
        cfg.watchlist = CustomWatchlistConfig(
            enabled=True,
            severity="HIGHLIGHT",
            watch_stores=w_stores,
            watch_skus=w_skus,
            max_discount_pct=args.max_discount_pct,
            high_value_threshold=args.high_value,
        )

    res = run_consolidation_pipeline(
        input_dir=args.input,
        output_dir=args.output,
        config=cfg,
        progress_callback=lambda stg, pct, msg: print(f"[{pct:3d}%] {msg}"),
    )

    if args.export_dispatches and not res.anomalies_df.empty:
        dispatches = export_store_dispatch_packs(
            res.anomalies_df, cfg, args.output / "store_dispatches"
        )
        print(f"Exported {len(dispatches)} per-store dispatch workbook(s) -> {args.output / 'store_dispatches'}")

    k = res.kpis
    print("\n=== SUMMARY KPIs ===")
    print(f"Stores Reporting   : {k['stores_submitted']} / {k['stores_expected']}")
    print(f"Consolidated Rows  : {k['total_rows']:,} (Clean PASS: {k['clean_orders']:,})")
    print(f"Gross Sales        : ${k['gross_sales']:,.2f}")
    print(f"Clean Sales        : ${k['clean_sales']:,.2f}")
    print(f"Gross Exposure     : ${k.get('total_exposure', 0.0):,.2f}")
    print(f"Data Health Score  : {k['health_score_pct']:.2f}%")
    print(
        f"Anomalies Flagged  : {k['total_anomalies']} "
        f"({k.get('highlight_count', 0)} HIGHLIGHT, {k['error_count']} ERROR, {k['warning_count']} WARNING)"
    )
    print(f"Total Runtime      : {k['elapsed_sec']:.2f}s")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
