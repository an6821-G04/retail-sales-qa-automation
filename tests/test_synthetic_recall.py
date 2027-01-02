"""Ground-Truth 60-Store Recall & 15-Second SLA Acceptance Test."""

from __future__ import annotations

from pathlib import Path

from scripts.benchmark_pipeline import SLA_SECONDS, evaluate_recall
from scripts.generate_synthetic_data import PERIOD_END, PERIOD_START, generate_main_dataset
from src.models import ValidationConfig
from src.pipeline import run_consolidation_pipeline


def test_60_store_100_percent_recall_and_sla(tmp_path: Path) -> None:
    project_root = Path(__file__).resolve().parent.parent
    in_dir = project_root / "sample_data" / "input_stores"
    gt_csv = project_root / "sample_data" / "ground_truth_anomalies.csv"

    if not in_dir.exists() or not gt_csv.exists():
        generate_main_dataset(project_root / "sample_data", seed=42)

    out_dir = tmp_path / "bench_outputs"
    cfg = ValidationConfig(period_start=PERIOD_START, period_end=PERIOD_END)
    res = run_consolidation_pipeline(in_dir, out_dir, cfg)

    hits, total, missed = evaluate_recall(res.anomalies_df, gt_csv)
    assert total == 50
    assert hits == 50, f"Missed ground-truth anomalies: {missed}"
    assert res.kpis["total_rows"] >= 55_000
    assert res.timings["total_sec"] <= SLA_SECONDS, (
        f"Exceeded {SLA_SECONDS}s SLA: {res.timings}"
    )
