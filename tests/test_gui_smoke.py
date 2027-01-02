"""End-to-end verification tests for the Qt 6 Executive Workbench, Layout Stability & Escalation Controls."""

from __future__ import annotations

import gc
import threading
from datetime import date
from pathlib import Path

import openpyxl
import pytest
from PySide6.QtCore import QDate, QPoint

from src.gui.app import SalesConsolidatorApp, get_or_create_qapp
from src.models import PipelineCancelledError, ValidationConfig
from src.pipeline import resolve_writable_output_path, run_consolidation_pipeline


def _create_mini_fixture(tmp_path: Path) -> tuple[Path, Path, Path]:
    in_dir = tmp_path / "stores"
    out_dir = tmp_path / "outputs"
    in_dir.mkdir()

    roster_csv = tmp_path / "roster.csv"
    roster_csv.write_text(
        "Store_ID,Store_Name,Region\n"
        "S001,Orchard Ion,Central\n"
        "S002,Marina Bay Sands,Central\n",
        encoding="utf-8",
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append([
        "Transaction_ID", "Store_ID", "Sale_Date", "SKU_Code", "Category",
        "Quantity", "Unit_Price", "Discount", "Reported_Sales",
    ])
    ws.append(["TXN-101", "S001", "2026-11-24", "SKU-1001", "Snacks", 2, 5.00, 0.00, 10.00])
    ws.append(["TXN-102", "S001", "2026-11-25", "SKU-1001", "Snacks", 3, 5.00, 0.00, 99.00])  # R4 math error
    wb.save(in_dir / "S001_Orchard.xlsx")
    wb.close()
    return in_dir, out_dir, roster_csv


def test_zero_dynamic_layout_shift_and_zero_right_panel_clipping(tmp_path: Path) -> None:
    """Priority-1 regression test: column widths and right-edge rule controls must never shift or clip during runs."""
    qapp = get_or_create_qapp()
    in_dir, out_dir, _ = _create_mini_fixture(tmp_path)

    win = SalesConsolidatorApp(initial_input_dir=in_dir, initial_output_dir=out_dir)
    try:
        # Confirm redundant duplicate cancel/run buttons were consolidated into single top-header button
        assert hasattr(win, "btn_header_run")
        assert not hasattr(win, "btn_primary_run")
        assert not hasattr(win.stepper, "btn_cancel")

        # Test across compact 150%-scaled laptop logical sizes (1080x700 & 1240x760) and desktop (1400x880)
        for win_w, win_h in ((1080, 700), (1240, 760), (1400, 880)):
            win.resize(win_w, win_h)
            win.show()
            qapp.processEvents()

            idle_left_w = win.setup_left_pane.width()
            idle_right_w = win.setup_right_card.width()
            viewport_w = win.setup_scroll.viewport().width()

            assert idle_left_w > 280
            assert idle_right_w > 340
            # Right card must sit completely inside the scroll viewport (never pushed off-screen)
            assert win.setup_right_card.geometry().right() <= viewport_w

            # Every rule severity selector AND the W1 watchlist right-edge toggle must fit inside right_card
            for rid, sel in win.rule_switches.items():
                top_right_in_card = sel.mapTo(win.setup_right_card, QPoint(sel.width(), 0))
                assert top_right_in_card.x() <= idle_right_w - 8, f"{rid} selector clipped at {win_w}x{win_h}"
            wl_right = win.sw_watchlist.mapTo(win.setup_right_card, QPoint(win.sw_watchlist.width(), 0))
            assert wl_right.x() <= idle_right_w - 8, f"W1 toggle clipped at {win_w}x{win_h}"

            # Simulate live multi-stage pipeline messages with extreme filename & status lengths
            progress_events = [
                ("ingestion", 18, "Ingested 42/60 store files (Weekly_Report_S009_Great_World_Extremely_Long_Outlet_Submission_20261129_Revised_Final_v3.xlsx)"),
                ("validation", 48, "Running 9-Rule Vectorized Audit & Custom Watchlist Spotlight across 60,048 consolidated POS rows..."),
                ("excel_master", 68, "Streaming OpenXML Master_Sales_Report_20261129.xlsx (Executive_Summary + Master_Sales_Data + Manifest)..."),
                ("excel_audit", 82, "Built Master_Sales_Report_20261129.xlsx in 2.40s. Writing Anomaly_Audit_List_20261129.xlsx..."),
                ("pptx", 94, "Built Anomaly_Audit_List_20261129.xlsx in 0.40s. Rendering Management Review PPTX..."),
                ("done", 100, "Audit complete in 6.2s — 60,048 rows consolidated, 3 deliverables exported."),
            ]
            win.stepper.start_run()
            qapp.processEvents()
            for stage, pct, msg in progress_events:
                win.stepper.update_stage(stage, pct, msg)
                qapp.processEvents()
                assert win.setup_left_pane.width() == idle_left_w, f"Left column shifted on stage {stage} at {win_w}x{win_h}"
                assert win.setup_right_card.width() == idle_right_w, f"Right column shifted on stage {stage} at {win_w}x{win_h}"
                assert win.setup_right_card.geometry().right() <= win.setup_scroll.viewport().width()
    finally:
        win.close()
        win.deleteLater()
        qapp.processEvents()
        gc.collect()


def test_qt_workbench_views_presets_escalation_triage_and_themes(tmp_path: Path) -> None:
    qapp = get_or_create_qapp()
    in_dir, out_dir, roster_csv = _create_mini_fixture(tmp_path)

    win = SalesConsolidatorApp(initial_input_dir=in_dir, initial_output_dir=out_dir)
    try:
        qapp.processEvents()
        assert len(win.rule_switches) == 13
        assert "1 valid store file(s) detected" in win.lbl_file_count.text()
        assert win.var_start_date.get() == "2026-11-23"
        assert win.var_end_date.get() == "2026-11-29"

        # Test Preset Profiles (including Strict Close ★ Highlight escalation)
        win._apply_preset("strict")
        assert win.spin_tolerance.value() == 0.0
        assert win.spin_max_qty.value() == 250
        assert win.rule_switches["R6"].severity() == "HIGHLIGHT"

        win._apply_preset("errors_only")
        assert not win.rule_switches["R6"].isChecked()
        assert win.rule_switches["R6"].severity() == "OFF"
        assert win.rule_switches["R4"].isChecked()
        assert "6 / 13 Rules" in win.ready_rules_badge.text()

        win._apply_preset("standard")
        assert all(sw.isChecked() for sw in win.rule_switches.values())

        # Test Custom Watchlist UI -> ValidationConfig assembly
        win.sw_watchlist.setChecked(True)
        win.txt_watch_stores.setText("S001")
        win.spin_high_val.setValue(5.0)
        assembled = win._assemble_config(date(2026, 11, 23), date(2026, 11, 29))
        assert assembled.watchlist.enabled is True
        assert assembled.watchlist.watch_stores == ["S001"]
        assert assembled.watchlist.high_value_threshold == 5.0

        # Test invalid date guidance state and recovery
        win.date_end.setDate(QDate(2026, 11, 20))
        assert "Invalid" in win.span_badge.text()
        win.date_end.setDate(QDate(2026, 11, 29))
        assert "7-Day Window" in win.span_badge.text()

        # Execute pipeline with R4 escalated to HIGHLIGHT and hydrate all 4 views
        cfg = ValidationConfig(
            period_start=date(2026, 11, 23),
            period_end=date(2026, 11, 29),
            roster_path=roster_csv,
        )
        cfg.set_rule_severity("R4", "HIGHLIGHT")
        win._last_config = cfg
        res = run_consolidation_pipeline(in_dir, out_dir, cfg)
        win._on_pipeline_complete(res)
        qapp.processEvents()

        # View 1 (Executive Overview) auto-activated
        assert win.stack.currentIndex() == 1
        assert win.card_clean.lbl_value.text() == "$10.00"
        assert win.card_anomalies.lbl_value.text() == "2"  # 1 R4 HIGHLIGHT row + 1 R9 ERROR missing S002
        assert "★ 1 Highlight" in win.card_anomalies.badge.text()
        assert all(btn.isEnabled() for btn in win._deliv_buttons.values())

        # View 2 (Anomaly Triage): ★ Highlighted filter, Auditor Sign-Off & Per-Store Dispatch Packs
        win.switch_view(2)
        qapp.processEvents()
        assert win.triage_model.rowCount() == 2

        # Filter to ★ Highlighted (id=1) -> only the escalated R4 row
        win.sev_group.button(1).setChecked(True)
        win._apply_anomaly_filters()
        assert win.triage_model.rowCount() == 1

        win.triage_table.selectRow(0)
        qapp.processEvents()
        assert "S001_Orchard.xlsx" in win.dr_lineage_lbl.text()
        assert "TXN-102" in win.dr_raw_box.toPlainText()

        # Save non-destructive Auditor Sign-Off Disposition & Note
        win.cmb_disposition.setCurrentText("Escalated to Store")
        win.txt_auditor_note.setText("Dispatched to Orchard manager; awaiting POS void receipt.")
        win._save_selected_disposition()
        assert res.anomalies_df.iloc[0]["Review_Status"] == "Escalated to Store"
        # Raw figure remains 99.00 (Zero Silent Modification)
        raw_r4 = res.master_df[res.master_df["Transaction_ID"] == "TXN-102"].iloc[0]
        assert float(raw_r4["Reported_Sales"]) == 99.00

        # Copy Store Memo includes auditor note
        win._copy_selected_store_memo()
        clip_txt = qapp.clipboard().text()
        assert "S001" in clip_txt and "TXN-102" in clip_txt and "POS void receipt" in clip_txt

        # Export Per-Store Dispatch Packs
        win._export_per_store_dispatches()
        dispatch_files = list((out_dir / "store_dispatches").glob("*.xlsx"))
        assert len(dispatch_files) == 2

        win._reset_anomaly_filters()
        assert win.triage_model.rowCount() == 2

        # View 3 (Stores Risk & Benchmark Matrix + Virtualized Master Ledger)
        win.switch_view(3)
        assert win.store_matrix_model.rowCount() == 2
        win._jump_to_ledger()
        assert win.ledger_model.rowCount() == 2
        win.cmb_ledger_status.setCurrentIndex(2)  # ★ HIGHLIGHT Only
        assert win.ledger_model.rowCount() == 1

        # Theme Toggle (Light -> Dark -> Light) & Responsive Resize
        win.toggle_theme()
        assert win._palette.name == "dark"
        win.resize(1100, 720)
        qapp.processEvents()
        win.toggle_theme()
        assert win._palette.name == "light"
    finally:
        win.close()
        win.deleteLater()
        qapp.processEvents()
        gc.collect()


def test_cooperative_cancellation_and_locked_file_version_fallback(tmp_path: Path) -> None:
    in_dir, out_dir, roster_csv = _create_mini_fixture(tmp_path)
    cfg = ValidationConfig(
        period_start=date(2026, 11, 23),
        period_end=date(2026, 11, 29),
        roster_path=roster_csv,
    )

    cancel_ev = threading.Event()
    cancel_ev.set()
    with pytest.raises(PipelineCancelledError):
        run_consolidation_pipeline(in_dir, out_dir, cfg, cancel_event=cancel_ev)
    assert not out_dir.exists()

    out_dir.mkdir(parents=True, exist_ok=True)
    target = out_dir / "Master_Sales_Report_20261129.xlsx"
    target.write_bytes(b"existing")
    resolved, used_fallback = resolve_writable_output_path(target, allow_version_fallback=True)
    assert resolved == target
    assert used_fallback is False
