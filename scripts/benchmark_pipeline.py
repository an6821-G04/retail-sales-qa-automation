"""
End-to-end performance & ground-truth recall benchmark.

Runs the full pipeline on sample_data/input_stores, asserts total runtime <= 15.0s, and verifies
100% recall of every seeded anomaly in ground_truth_anomalies.csv by exact
(Source_File, Original_Row_Num, Expected_Rule) attribution.

Usage:
    python scripts/benchmark_pipeline.py
"""

from __future__ import annotations

import argparse
import csv
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from src.models import ValidationConfig  # noqa: E402
from src.pipeline import run_consolidation_pipeline  # noqa: E402
from scripts.generate_synthetic_data import PERIOD_END, PERIOD_START  # noqa: E402

SLA_SECONDS = 15.0


def evaluate_recall(anomalies_df, ground_truth_csv: Path) -> tuple[int, int, list[dict[str, str]]]:
    """Return (hits, total, missed_records)."""
    flagged: dict[tuple[str, int], set[str]] = {}
    row_level = anomalies_df[anomalies_df["Scope"] == "ROW"]
    for rec in row_level[["Source_File", "Original_Row_Num", "Triggered_Rules"]].itertuples(index=False):
        key = (str(rec.Source_File), int(rec.Original_Row_Num))
        flagged.setdefault(key, set()).update(t.strip() for t in str(rec.Triggered_Rules).split(",") if t.strip())

    with open(ground_truth_csv, "r", encoding="utf-8") as fh:
        truth = list(csv.DictReader(fh))

    missed = []
    for gt in truth:
        key = (gt["Source_File"], int(gt["Original_Row_Num"]))
        if gt["Expected_Rule"] not in flagged.get(key, set()):
            missed.append(gt)
    return len(truth) - len(missed), len(truth), missed


def main() -> int:
    parser = argparse.ArgumentParser(description="Benchmark pipeline speed and anomaly recall.")
    parser.add_argument("--input", type=Path, default=PROJECT_ROOT / "sample_data" / "input_stores")
    parser.add_argument("--output", type=Path, default=PROJECT_ROOT / "sample_outputs")
    parser.add_argument("--truth", type=Path, default=PROJECT_ROOT / "sample_data" / "ground_truth_anomalies.csv")
    args = parser.parse_args()

    cfg = ValidationConfig(period_start=PERIOD_START, period_end=PERIOD_END)
    res = run_consolidation_pipeline(args.input, args.output, cfg)

    k = res.kpis
    print("=== PIPELINE BENCHMARK ===")
    print(f"Store files       : {k['stores_submitted']} / {k['stores_expected']}")
    print(f"Rows consolidated : {k['total_rows']:,}")
    for name, sec in res.timings.items():
        print(f"  {name:<18}: {sec:6.2f}s")

    hits, total, missed = evaluate_recall(res.anomalies_df, args.truth)
    row_flags = int((res.anomalies_df["Scope"] == "ROW").sum())
    false_pos = row_flags - hits
    print(f"Anomaly recall    : {hits}/{total} ({hits / total * 100 if total else 0:.1f}%)")
    print(f"Flagged rows      : {row_flags} (extra beyond ground truth: {false_pos})")
    for m in missed:
        print(f"  MISSED {m['Anomaly_ID']}: {m['Source_File']} row {m['Original_Row_Num']} {m['Expected_Rule']} ({m['Injected_Detail']})")

    speed_ok = res.timings["total_sec"] <= SLA_SECONDS
    recall_ok = hits == total and total > 0
    print(f"SLA <= {SLA_SECONDS:.0f}s       : {'PASS' if speed_ok else 'FAIL'} ({res.timings['total_sec']:.2f}s)")
    print(f"100% recall       : {'PASS' if recall_ok else 'FAIL'}")
    for label, path in res.output_files.items():
        print(f"Output [{label}]: {path}")
    return 0 if (speed_ok and recall_ok) else 1


if __name__ == "__main__":
    raise SystemExit(main())
