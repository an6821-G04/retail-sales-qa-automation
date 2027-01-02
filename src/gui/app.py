"""Purpose-Built Qt 6 (PySide6) Executive Desktop Workbench for Regional Sales Managers."""

from __future__ import annotations

import json
import os
import subprocess
import sys
import threading
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import pandas as pd
from PySide6.QtCore import (
    QDate,
    QEasingCurve,
    QPropertyAnimation,
    QSize,
    Qt,
    QThread,
    QTimer,
    Signal,
)
from PySide6.QtGui import QAction, QFont, QGuiApplication, QKeySequence
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QButtonGroup,
    QComboBox,
    QDateEdit,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFrame,
    QGraphicsOpacityEffect,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QPlainTextEdit,
    QPushButton,
    QSizePolicy,
    QSpinBox,
    QStackedWidget,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from src.gui.components import (
    AnimatedKpiCard,
    AnimatedToggleSwitch,
    DailyCategoryChartWidget,
    DataFrameTableModel,
    DropFolderCard,
    ElidedLabel,
    ParetoChartWidget,
    PipelineStageStepper,
    RuleSeveritySelector,
    StatusBadge,
    ToastOverlay,
    ViewportLockedScrollArea,
    apply_card_shadow,
)
from src.gui.theme import (
    DARK_PALETTE,
    LIGHT_PALETTE,
    ThemePalette,
    build_stylesheet,
    mono_font,
    svg_icon,
    svg_pixmap,
    ui_font,
)
from src.models import (
    ALL_RULE_IDS,
    AUDIT_PRESETS,
    DEFAULT_RULE_SEVERITIES,
    RULE_TIERS,
    CustomWatchlistConfig,
    PipelineCancelledError,
    PipelineResult,
    ValidationConfig,
    get_resource_path,
    load_default_rules_json,
    parse_code_list,
)
from src.pipeline import resolve_writable_output_path, run_consolidation_pipeline, scan_folder_overview
from src.report_excel import export_store_dispatch_packs, generate_anomaly_audit_workbook
from src.validator import format_store_correction_request


def open_path_in_os(target: Path) -> bool:
    """Open a file or folder in the native OS viewer, returning False if missing."""
    if not target.exists():
        return False
    if sys.platform.startswith("win"):
        os.startfile(str(target))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])
    return True


def _human_filesize(path: Path) -> str:
    if not path.exists():
        return "Not generated yet"
    size = float(path.stat().st_size)
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024.0:
            return f"{size:.1f} {unit}" if unit != "B" else f"{int(size)} B"
        size /= 1024.0
    return f"{size:.1f} TB"


class FolderScanWorker(QThread):
    """Background worker for non-blocking folder pre-flight inspection & week detection."""

    scanFinished = Signal(int, dict)

    def __init__(
        self,
        request_id: int,
        input_dir: Path,
        exclude_dir: Path | None,
        roster_path: Path | None,
        detect_dates: bool,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._req_id = request_id
        self._in_dir = input_dir
        self._ex_dir = exclude_dir
        self._roster = roster_path
        self._detect = detect_dates

    def run(self) -> None:
        try:
            overview = scan_folder_overview(
                self._in_dir,
                exclude_dir=self._ex_dir,
                roster_path=self._roster,
                detect_dates=self._detect,
            )
        except Exception as exc:
            overview = {"exists": False, "file_count": 0, "error": str(exc)}
        self.scanFinished.emit(self._req_id, overview)


class PipelineRunWorker(QThread):
    """Background worker executing the 5-stage consolidation & 13-rule audit pipeline."""

    progressUpdated = Signal(str, int, str)
    completed = Signal(object)
    cancelled = Signal()
    failed = Signal(str)

    def __init__(
        self,
        input_dir: Path,
        output_dir: Path,
        config: ValidationConfig,
        cancel_event: threading.Event,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._in_dir = input_dir
        self._out_dir = output_dir
        self._cfg = config
        self._cancel_event = cancel_event

    def run(self) -> None:
        try:
            res = run_consolidation_pipeline(
                input_dir=self._in_dir,
                output_dir=self._out_dir,
                config=self._cfg,
                progress_callback=lambda stg, pct, msg: self.progressUpdated.emit(stg, pct, msg),
                cancel_event=self._cancel_event,
                allow_version_fallback=True,
            )
            self.completed.emit(res)
        except PipelineCancelledError:
            self.cancelled.emit()
        except Exception as exc:
            self.failed.emit(str(exc))


class DatasetGeneratorWorker(QThread):
    """Background worker to generate synthetic 60-store sample & structural demo datasets."""

    finishedGeneration = Signal(str)
    failedGeneration = Signal(str)

    def __init__(self, target_root: Path, seed: int, include_demo: bool, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._root = target_root
        self._seed = seed
        self._demo = include_demo

    def run(self) -> None:
        try:
            from scripts.generate_synthetic_data import generate_main_dataset, generate_structural_demo

            generate_main_dataset(self._root, self._seed)
            if self._demo:
                generate_structural_demo(self._root, self._seed)
            self.finishedGeneration.emit(str(self._root / "input_stores"))
        except Exception as exc:
            self.failedGeneration.emit(str(exc))


class SampleDatasetDialog(QDialog):
    """Guided onboarding modal for loading or generating synthetic benchmark store workbooks."""

    datasetSelected = Signal(str)

    def __init__(self, palette: ThemePalette, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Sample & Benchmark Store Datasets")
        self.setMinimumWidth(520)
        self._palette = palette
        self._gen_worker: DatasetGeneratorWorker | None = None

        sample_root = Path.cwd() / "sample_data"
        self._std_dir = sample_root / "input_stores"
        self._demo_dir = sample_root / "demo_structural"

        layout = QVBoxLayout(self)
        layout.setContentsMargins(22, 20, 22, 20)
        layout.setSpacing(14)

        title = QLabel("Quick-Load or Generate Store Test Workbooks")
        title.setFont(ui_font(13, QFont.Weight.Bold))
        layout.addWidget(title)

        sub = QLabel(
            "Test the 13-rule audit engine immediately using pre-built benchmark datasets "
            "or generate a fresh randomized 60-outlet batch (~60,000 rows + 50 ground-truth errors)."
        )
        sub.setProperty("role", "muted")
        sub.setWordWrap(True)
        layout.addWidget(sub)

        c1 = QFrame()
        c1.setProperty("card", "subtle")
        l1 = QHBoxLayout(c1)
        l1.setContentsMargins(14, 12, 14, 12)
        v1 = QVBoxLayout()
        t1 = QLabel("60-Store Weekly Benchmark (S001–S060 • ~60,000 rows)")
        t1.setFont(ui_font(10, QFont.Weight.Bold))
        d1 = QLabel("Heterogeneous .xlsx/.csv files, banner rows, aliases, and 50 seeded anomalies.")
        d1.setProperty("role", "muted")
        d1.setWordWrap(True)
        v1.addWidget(t1)
        v1.addWidget(d1)
        l1.addLayout(v1, 1)
        self.btn_load_std = QPushButton("Load 60 Stores")
        self.btn_load_std.setProperty("variant", "primary")
        self.btn_load_std.setEnabled(self._std_dir.exists())
        self.btn_load_std.clicked.connect(lambda: self._choose(str(self._std_dir)))
        l1.addWidget(self.btn_load_std)
        layout.addWidget(c1)

        c2 = QFrame()
        c2.setProperty("card", "subtle")
        l2 = QHBoxLayout(c2)
        l2.setContentsMargins(14, 12, 14, 12)
        v2 = QVBoxLayout()
        t2 = QLabel("Structural & Roster Edge-Case Demo (R1 / R8 / R9)")
        t2.setFont(ui_font(10, QFont.Weight.Bold))
        d2 = QLabel("Demonstrates missing core headers (R1), barcode-in-quantity (R8), empty & missing stores (R9).")
        d2.setProperty("role", "muted")
        d2.setWordWrap(True)
        v2.addWidget(t2)
        v2.addWidget(d2)
        l2.addLayout(v2, 1)
        self.btn_load_demo = QPushButton("Load Edge Demo")
        self.btn_load_demo.setEnabled(self._demo_dir.exists())
        self.btn_load_demo.clicked.connect(lambda: self._choose(str(self._demo_dir)))
        l2.addWidget(self.btn_load_demo)
        layout.addWidget(c2)

        c3 = QFrame()
        c3.setProperty("card", "subtle")
        l3 = QVBoxLayout(c3)
        l3.setContentsMargins(14, 12, 14, 12)
        t3 = QLabel("Generate Fresh Synthetic Dataset")
        t3.setFont(ui_font(10, QFont.Weight.Bold))
        l3.addWidget(t3)

        gen_row = QHBoxLayout()
        gen_row.addWidget(QLabel("Random Seed:"))
        self.spin_seed = QSpinBox()
        self.spin_seed.setRange(1, 999999)
        self.spin_seed.setValue(42)
        gen_row.addWidget(self.spin_seed)
        gen_row.addStretch()

        self.btn_generate = QPushButton("Generate 60 Workbooks (~12s)")
        self.btn_generate.setIcon(svg_icon("sparkles", palette.accent_primary, 15))
        self.btn_generate.clicked.connect(self._run_generator)
        gen_row.addWidget(self.btn_generate)
        l3.addLayout(gen_row)

        self.lbl_gen_status = QLabel("")
        self.lbl_gen_status.setProperty("role", "muted")
        l3.addWidget(self.lbl_gen_status)
        layout.addWidget(c3)

        foot = QHBoxLayout()
        foot.addStretch()
        btn_close = QPushButton("Close")
        btn_close.clicked.connect(self.reject)
        foot.addWidget(btn_close)
        layout.addLayout(foot)

    def _choose(self, path_str: str) -> None:
        self.datasetSelected.emit(path_str)
        self.accept()

    def _run_generator(self) -> None:
        self.btn_generate.setEnabled(False)
        self.lbl_gen_status.setText("Generating 60 Excel/CSV store files in background...")
        target_root = Path.cwd() / "sample_data"
        self._gen_worker = DatasetGeneratorWorker(target_root, self.spin_seed.value(), True, self)
        self._gen_worker.finishedGeneration.connect(self._on_gen_done)
        self._gen_worker.failedGeneration.connect(self._on_gen_err)
        self._gen_worker.start()

    def _on_gen_done(self, folder_path: str) -> None:
        self.btn_generate.setEnabled(True)
        self.btn_load_std.setEnabled(True)
        self.btn_load_demo.setEnabled(True)
        self.lbl_gen_status.setText("✓ Generated 60 store files + structural demo.")
        self._choose(folder_path)

    def _on_gen_err(self, err: str) -> None:
        self.btn_generate.setEnabled(True)
        self.lbl_gen_status.setText(f"Generation failed: {err}")


class _StringVarCompat:
    """Compatibility shim mirroring StringVar(.get/.set) for programmatic callers."""

    def __init__(self, getter: Any, setter: Any) -> None:
        self._get = getter
        self._set = setter

    def get(self) -> str:
        return str(self._get())

    def set(self, val: str) -> None:
        self._set(str(val))


class SalesConsolidatorApp(QMainWindow):
    """
    Main Executive Workbench Window for Sales Audit Studio.
    Organizes the product into 4 purpose-built, viewport-locked views:
      0: Configure & Run (Locked 2-column grid, 4-level rule severity escalation, custom W1 watchlists)
      1: Executive Overview (Animated KPIs, interactive vector Pareto/Category charts, deliverables)
      2: Anomaly Triage (Severity/Highlight/Rule/Store filters, Per-Store Dispatch Packs, Lineage Drawer + Sign-Off)
      3: Stores & Ledger (60-Store Risk & Benchmark Matrix, Virtualized 60k-Row Master Ledger, Telemetry Log)
    """

    def __init__(
        self,
        initial_input_dir: Path | None = None,
        initial_output_dir: Path | None = None,
    ) -> None:
        super().__init__()
        self._palette: ThemePalette = LIGHT_PALETTE
        self._rules_meta = load_default_rules_json()
        self._last_result: PipelineResult | None = None
        self._last_config: ValidationConfig | None = None
        self._is_running = False
        self._cancel_event = threading.Event()
        self._run_worker: PipelineRunWorker | None = None
        self._scan_worker: FolderScanWorker | None = None
        self._scan_req_counter = 0
        self._pending_auto_detect = False
        self._last_scan_overview: dict[str, Any] = {}
        self._custom_roster_path: Path | None = None
        self._selected_anomaly_rec: dict[str, Any] = {}

        self.setWindowTitle("Sales Audit Studio — Multi-Store Sales Consolidation & Anomaly Workbench")
        self.resize(1380, 880)
        self.setMinimumSize(1060, 690)

        default_in = initial_input_dir if initial_input_dir is not None else (Path.cwd() / "sample_data" / "input_stores")
        default_out = initial_output_dir if initial_output_dir is not None else (Path.cwd() / "sample_outputs")
        self._init_in_str = str(default_in) if default_in.exists() else ""
        self._init_out_str = str(default_out)

        today = date.today()
        last_mon = today - timedelta(days=today.weekday() + 7)
        last_sun = last_mon + timedelta(days=6)
        self._default_start = last_mon
        self._default_end = last_sun

        self.rule_switches: dict[str, RuleSeveritySelector] = {}

        self._build_shell()
        self._apply_theme(self._palette)

        self.var_input_dir = _StringVarCompat(self.input_card.path, lambda s: self.input_card.set_path(s, emit=True))
        self.var_output_dir = _StringVarCompat(self.output_card.path, lambda s: self.output_card.set_path(s, emit=False))
        self.var_start_date = _StringVarCompat(
            lambda: self.date_start.date().toPython().isoformat(),
            lambda s: self.date_start.setDate(QDate.fromString(s, "yyyy-MM-dd")),
        )
        self.var_end_date = _StringVarCompat(
            lambda: self.date_end.date().toPython().isoformat(),
            lambda s: self.date_end.setDate(QDate.fromString(s, "yyyy-MM-dd")),
        )

        self._scan_debounce = QTimer(self)
        self._scan_debounce.setSingleShot(True)
        self._scan_debounce.setInterval(140)
        self._scan_debounce.timeout.connect(self._execute_folder_scan)

        if self._init_in_str:
            self._run_sync_initial_scan()
        else:
            self._refresh_readiness_banner()

    # =========================================================================
    # UI Shell Construction
    # =========================================================================
    def _build_shell(self) -> None:
        canvas = QWidget()
        canvas.setObjectName("AppCanvas")
        self.setCentralWidget(canvas)

        root_h = QHBoxLayout(canvas)
        root_h.setContentsMargins(0, 0, 0, 0)
        root_h.setSpacing(0)

        # 1. Left Navigation Rail
        self.nav_rail = QFrame()
        self.nav_rail.setObjectName("NavRail")
        self.nav_rail.setFixedWidth(230)
        rail_v = QVBoxLayout(self.nav_rail)
        rail_v.setContentsMargins(14, 18, 14, 16)
        rail_v.setSpacing(6)

        brand_box = QVBoxLayout()
        brand_box.setSpacing(2)
        lbl_eyebrow = QLabel("REGIONAL RETAIL OPS")
        lbl_eyebrow.setFont(ui_font(8, QFont.Weight.Bold))
        lbl_eyebrow.setStyleSheet("color: #60A5FA; letter-spacing: 1px;")
        brand_box.addWidget(lbl_eyebrow)

        lbl_app = QLabel("Sales Audit Studio")
        lbl_app.setFont(ui_font(15, QFont.Weight.Bold))
        lbl_app.setStyleSheet("color: #F8FAFC;")
        brand_box.addWidget(lbl_app)

        lbl_ver = QLabel("Multi-Store Consolidation • v2.2")
        lbl_ver.setFont(ui_font(9))
        lbl_ver.setStyleSheet("color: #94A3B8;")
        brand_box.addWidget(lbl_ver)
        rail_v.addLayout(brand_box)
        rail_v.addSpacing(16)

        self.nav_group = QButtonGroup(self)
        self.nav_group.setExclusive(True)
        self.nav_buttons: list[QPushButton] = []

        nav_specs = [
            ("sliders", "Configure && Run"),
            ("dashboard", "Executive Overview"),
            ("shield_alert", "Anomaly Triage"),
            ("store", "Stores && Ledger"),
        ]
        for idx, (ic_name, label) in enumerate(nav_specs):
            btn = QPushButton(f"  {label}")
            btn.setProperty("navItem", "true")
            btn.setProperty("iconName", ic_name)
            btn.setCheckable(True)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setIconSize(QSize(18, 18))
            if idx == 0:
                btn.setChecked(True)
            self.nav_group.addButton(btn, idx)
            self.nav_buttons.append(btn)
            rail_v.addWidget(btn)

        self.nav_group.idClicked.connect(self.switch_view)
        rail_v.addStretch()

        self.btn_sample_modal = QPushButton("  Sample && Demo Data...")
        self.btn_sample_modal.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_sample_modal.setStyleSheet(
            "QPushButton { background-color: #172B4D; color: #E2E8F0; border: 1px solid #2A4365; "
            "border-radius: 8px; padding: 8px 12px; text-align: left; font-size: 12px; font-weight: 600; }"
            "QPushButton:hover { background-color: #1E3A5F; border-color: #60A5FA; }"
        )
        self.btn_sample_modal.setIcon(svg_icon("sparkles", "#93C5FD", 16))
        self.btn_sample_modal.clicked.connect(self._open_sample_dialog)
        rail_v.addWidget(self.btn_sample_modal)

        guard_frame = QFrame()
        guard_frame.setStyleSheet(
            "QFrame { background-color: #0A1526; border: 1px solid #1E3354; border-radius: 8px; }"
        )
        gv = QVBoxLayout(guard_frame)
        gv.setContentsMargins(10, 8, 10, 8)
        gv.setSpacing(2)
        gt = QLabel("Zero Silent Modification")
        gt.setFont(ui_font(9, QFont.Weight.Bold))
        gt.setStyleSheet("color: #34D399; border: none;")
        gd = QLabel("100% offline • Raw store figures preserved with full file & row lineage.")
        gd.setFont(ui_font(8))
        gd.setWordWrap(True)
        gd.setStyleSheet("color: #94A3B8; border: none;")
        gv.addWidget(gt)
        gv.addWidget(gd)
        rail_v.addWidget(guard_frame)

        root_h.addWidget(self.nav_rail)

        # 2. Main Right Workspace (Pinned Top Header + 4-Page Stack)
        workspace = QWidget()
        workspace.setMinimumWidth(0)
        ws_v = QVBoxLayout(workspace)
        ws_v.setContentsMargins(0, 0, 0, 0)
        ws_v.setSpacing(0)

        self.top_header = QFrame()
        self.top_header.setObjectName("TopHeader")
        self.top_header.setFixedHeight(64)
        th_h = QHBoxLayout(self.top_header)
        th_h.setContentsMargins(22, 10, 22, 10)
        th_h.setSpacing(12)

        title_col = QVBoxLayout()
        title_col.setSpacing(1)
        self.lbl_view_title = QLabel("Audit Configuration & Pipeline Execution")
        self.lbl_view_title.setFont(ui_font(14, QFont.Weight.Bold))
        self.lbl_view_subtitle = ElidedLabel(
            "Configure store folder, reporting week, rule escalation & watchlists."
        )
        self.lbl_view_subtitle.setProperty("role", "muted")
        self.lbl_view_subtitle.setFont(ui_font(9))
        title_col.addWidget(self.lbl_view_title)
        title_col.addWidget(self.lbl_view_subtitle)
        th_h.addLayout(title_col, 1)

        self.hdr_period_badge = StatusBadge("Period: —", tone="info", palette=self._palette)
        th_h.addWidget(self.hdr_period_badge)

        self.btn_theme = QPushButton("Dark Mode")
        self.btn_theme.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_theme.setToolTip("Switch between Light and Dark executive themes (Ctrl+T)")
        self.btn_theme.clicked.connect(self.toggle_theme)
        th_h.addWidget(self.btn_theme)

        # Single authoritative Run / Stop control across the entire workbench (no duplicate Cancel buttons)
        self.btn_header_run = QPushButton("Run Audit && Export")
        self.btn_header_run.setProperty("variant", "primary")
        self.btn_header_run.setIcon(svg_icon("play", "#FFFFFF", 15))
        self.btn_header_run.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_header_run.setToolTip("Execute consolidation, 13-rule + watchlist audit, and export 3 reports (Ctrl+R)")
        self.btn_header_run.clicked.connect(self._start_or_cancel_run)
        th_h.addWidget(self.btn_header_run)

        ws_v.addWidget(self.top_header)

        self.stack = QStackedWidget()
        self.page_setup = self._build_setup_page()
        self.page_overview = self._build_overview_page()
        self.page_triage = self._build_triage_page()
        self.page_stores = self._build_stores_page()

        self.stack.addWidget(self.page_setup)
        self.stack.addWidget(self.page_overview)
        self.stack.addWidget(self.page_triage)
        self.stack.addWidget(self.page_stores)
        ws_v.addWidget(self.stack, 1)

        root_h.addWidget(workspace, 1)

        self.toast = ToastOverlay(self)

        act_run = QAction(self)
        act_run.setShortcut(QKeySequence("Ctrl+R"))
        act_run.triggered.connect(self._start_or_cancel_run)
        self.addAction(act_run)

        act_theme = QAction(self)
        act_theme.setShortcut(QKeySequence("Ctrl+T"))
        act_theme.triggered.connect(self.toggle_theme)
        self.addAction(act_theme)

    # -------------------------------------------------------------------------
    # VIEW 0: Configure & Run (Strictly Viewport-Locked Two-Column Grid)
    # -------------------------------------------------------------------------
    def _build_setup_page(self) -> QWidget:
        scroll = ViewportLockedScrollArea()
        self.setup_scroll = scroll
        container = QWidget()
        container.setMinimumWidth(0)
        outer = QVBoxLayout(container)
        outer.setContentsMargins(20, 16, 20, 20)
        outer.setSpacing(12)

        # Pre-flight Readiness Guidance Banner (ElidedLabel prevents width expansion)
        self.readiness_card = QFrame()
        self.readiness_card.setProperty("card", "subtle")
        self.readiness_card.setMinimumWidth(0)
        rc_h = QHBoxLayout(self.readiness_card)
        rc_h.setContentsMargins(14, 9, 14, 9)
        rc_h.setSpacing(10)
        self.lbl_ready_icon = QLabel()
        self.lbl_ready_icon.setFixedSize(20, 20)
        rc_h.addWidget(self.lbl_ready_icon)

        self.lbl_file_count = ElidedLabel("Scanning store folder...")
        self.lbl_file_count.setFont(ui_font(9, QFont.Weight.DemiBold))
        rc_h.addWidget(self.lbl_file_count, 1)

        self.ready_rules_badge = StatusBadge(
            f"{len(ALL_RULE_IDS)} / {len(ALL_RULE_IDS)} Rules Active",
            tone="info",
            palette=self._palette,
        )
        rc_h.addWidget(self.ready_rules_badge)
        outer.addWidget(self.readiness_card)

        # Locked 2-Column QGridLayout: both column wrappers use Ignored horizontal sizePolicy
        # so dynamic text inside either column can NEVER shift the 46:54 column split!
        cols_grid = QGridLayout()
        cols_grid.setContentsMargins(0, 0, 0, 0)
        cols_grid.setHorizontalSpacing(16)
        cols_grid.setVerticalSpacing(0)

        # LEFT COLUMN WRAPPER
        left_pane = QWidget()
        self.setup_left_pane = left_pane
        left_pane.setMinimumWidth(0)
        left_pane.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        left_col = QVBoxLayout(left_pane)
        left_col.setContentsMargins(0, 0, 0, 0)
        left_col.setSpacing(12)

        self.input_card = DropFolderCard(
            title="1. Input Store Reports Directory",
            hint="Drag & drop a folder or browse. Recursively scans .xlsx, .xls, and .csv while ignoring ~$* lock files.",
            placeholder="e.g. D:/RetailReports/Week48_Stores",
            initial_path=self._init_in_str,
            palette=self._palette,
        )
        self.input_card.pathChanged.connect(lambda _: self._schedule_folder_scan(auto_detect_dates=True))
        apply_card_shadow(self.input_card)
        left_col.addWidget(self.input_card)

        self.output_card = DropFolderCard(
            title="2. Deliverables Destination Directory",
            hint="Exports Master_Sales_Report.xlsx, Anomaly_Audit_List.xlsx, and Weekly_Management_Review.pptx.",
            placeholder="e.g. D:/RetailReports/Outputs",
            initial_path=self._init_out_str,
            palette=self._palette,
        )
        self.output_card.status_badge.set_badge("3 files / run", tone="info")
        self.output_card.pathChanged.connect(lambda _: self._schedule_folder_scan(auto_detect_dates=False))
        apply_card_shadow(self.output_card)
        left_col.addWidget(self.output_card)

        # Step 3: Period & Roster Card
        period_card = QFrame()
        period_card.setProperty("card", "true")
        period_card.setMinimumWidth(0)
        apply_card_shadow(period_card)
        pc_v = QVBoxLayout(period_card)
        pc_v.setContentsMargins(16, 13, 16, 13)
        pc_v.setSpacing(9)

        ph_row = QHBoxLayout()
        lbl_p = QLabel("3. Reporting Window & Master Roster")
        lbl_p.setFont(ui_font(10, QFont.Weight.Bold))
        ph_row.addWidget(lbl_p)
        ph_row.addStretch()
        self.span_badge = StatusBadge("7-Day Window", tone="success", palette=self._palette, compact=True)
        ph_row.addWidget(self.span_badge)
        pc_v.addLayout(ph_row)

        d_grid = QGridLayout()
        d_grid.setHorizontalSpacing(10)
        d_grid.setVerticalSpacing(5)

        lbl_s = QLabel("Start Date (Mon):")
        lbl_s.setProperty("role", "secondary")
        self.date_start = QDateEdit()
        self.date_start.setMinimumWidth(0)
        self.date_start.setCalendarPopup(True)
        self.date_start.setDisplayFormat("yyyy-MM-dd")
        self.date_start.setDate(QDate(self._default_start.year, self._default_start.month, self._default_start.day))
        self.date_start.dateChanged.connect(self._on_dates_changed)

        lbl_e = QLabel("End Date (Sun):")
        lbl_e.setProperty("role", "secondary")
        self.date_end = QDateEdit()
        self.date_end.setMinimumWidth(0)
        self.date_end.setCalendarPopup(True)
        self.date_end.setDisplayFormat("yyyy-MM-dd")
        self.date_end.setDate(QDate(self._default_end.year, self._default_end.month, self._default_end.day))
        self.date_end.dateChanged.connect(self._on_dates_changed)

        d_grid.addWidget(lbl_s, 0, 0)
        d_grid.addWidget(lbl_e, 0, 1)
        d_grid.addWidget(self.date_start, 1, 0)
        d_grid.addWidget(self.date_end, 1, 1)
        pc_v.addLayout(d_grid)

        self.btn_auto_period = QPushButton("Auto-Detect Reporting Week from Files")
        self.btn_auto_period.setProperty("variant", "soft")
        self.btn_auto_period.setIcon(svg_icon("calendar", self._palette.accent_primary, 15))
        self.btn_auto_period.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_auto_period.setToolTip("Samples transaction dates across scanned files to detect the dominant Monday–Sunday week.")
        self.btn_auto_period.clicked.connect(lambda: self._schedule_folder_scan(auto_detect_dates=True))
        pc_v.addWidget(self.btn_auto_period)

        roster_row = QHBoxLayout()
        roster_row.setSpacing(8)
        self.lbl_roster = ElidedLabel("Master Roster: Default 60 Outlets (S001–S060)")
        self.lbl_roster.setProperty("role", "muted")
        self.lbl_roster.setFont(ui_font(8))
        roster_row.addWidget(self.lbl_roster, 1)

        btn_pick_roster = QPushButton("Roster CSV...")
        btn_pick_roster.setToolTip("Load a custom master_store_roster.csv (Store_ID, Store_Name, Region) for Rule R9 compliance.")
        btn_pick_roster.clicked.connect(self._browse_roster)
        roster_row.addWidget(btn_pick_roster)

        self.btn_reset_roster = QPushButton("Reset")
        self.btn_reset_roster.setVisible(False)
        self.btn_reset_roster.clicked.connect(self._reset_roster)
        roster_row.addWidget(self.btn_reset_roster)
        pc_v.addLayout(roster_row)
        left_col.addWidget(period_card)

        # Step 4: Zero-Jitter 5-Stage Pipeline Telemetry Card (no duplicate Cancel button)
        self.stepper = PipelineStageStepper(palette=self._palette)
        apply_card_shadow(self.stepper)
        left_col.addWidget(self.stepper)
        left_col.addStretch()

        # RIGHT COLUMN WRAPPER: 9-Rule Severity Escalation & Custom Watchlist Policy
        right_card = QFrame()
        self.setup_right_card = right_card
        right_card.setProperty("card", "true")
        right_card.setMinimumWidth(0)
        right_card.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        apply_card_shadow(right_card)
        rc_v = QVBoxLayout(right_card)
        rc_v.setContentsMargins(16, 14, 18, 16)
        rc_v.setSpacing(10)

        rh = QHBoxLayout()
        rh.setSpacing(6)
        rt = ElidedLabel("4. Rule Escalation & Watchlists")
        rt.setFont(ui_font(10, QFont.Weight.Bold))
        rh.addWidget(rt, 1)

        btn_load_pol = QPushButton("Load...")
        btn_load_pol.setToolTip("Load a saved JSON audit policy profile (severities, tolerances & watchlists).")
        btn_load_pol.clicked.connect(self._load_policy_json)
        rh.addWidget(btn_load_pol)

        btn_save_pol = QPushButton("Save...")
        btn_save_pol.setToolTip("Save current rule severities, thresholds, and watchlist triggers to a JSON profile.")
        btn_save_pol.clicked.connect(self._save_policy_json)
        rh.addWidget(btn_save_pol)

        btn_reset_all = QPushButton("Reset")
        btn_reset_all.setToolTip("Restore default Standard Weekly Audit severities and thresholds.")
        btn_reset_all.clicked.connect(lambda: self._apply_preset("standard"))
        rh.addWidget(btn_reset_all)
        rc_v.addLayout(rh)

        # Preset Chips
        preset_row = QHBoxLayout()
        preset_row.setSpacing(6)
        self.preset_group = QButtonGroup(self)
        self.preset_group.setExclusive(True)
        short_preset_labels = {
            "standard": "Standard Weekly",
            "strict": "Strict Close (★ Escalated)",
            "errors_only": "Errors Only",
        }
        for p_idx, (pkey, pmeta) in enumerate(AUDIT_PRESETS.items()):
            chip = QPushButton(short_preset_labels.get(pkey, pmeta["label"]))
            chip.setProperty("chip", "true")
            chip.setCheckable(True)
            chip.setCursor(Qt.CursorShape.PointingHandCursor)
            chip.setToolTip(f"{pmeta['label']}\n{pmeta['description']}")
            if pkey == "standard":
                chip.setChecked(True)
            chip.clicked.connect(lambda _checked, k=pkey: self._apply_preset(k))
            self.preset_group.addButton(chip, p_idx)
            preset_row.addWidget(chip)
        preset_row.addStretch()
        rc_v.addLayout(preset_row)

        # 4 Statistical Threshold Spinboxes (2x2 Grid)
        thresh_frame = QFrame()
        thresh_frame.setProperty("card", "subtle")
        thresh_frame.setMinimumWidth(0)
        tg = QGridLayout(thresh_frame)
        tg.setContentsMargins(10, 8, 10, 8)
        tg.setHorizontalSpacing(12)
        tg.setVerticalSpacing(6)
        tg.setColumnStretch(0, 1)
        tg.setColumnStretch(1, 1)

        self.spin_tolerance = QDoubleSpinBox()
        self.spin_tolerance.setMinimumWidth(0)
        self.spin_tolerance.setDecimals(2)
        self.spin_tolerance.setRange(0.00, 10.00)
        self.spin_tolerance.setSingleStep(0.01)
        self.spin_tolerance.setPrefix("$ ")
        self.spin_tolerance.setValue(0.01)
        self.spin_tolerance.setToolTip("Rule R4: Allowed rounding tolerance between (Qty × Unit_Price - Discount) and Reported_Sales.")

        self.spin_price_dev = QDoubleSpinBox()
        self.spin_price_dev.setMinimumWidth(0)
        self.spin_price_dev.setDecimals(0)
        self.spin_price_dev.setRange(5.0, 300.0)
        self.spin_price_dev.setSingleStep(5.0)
        self.spin_price_dev.setSuffix(" %")
        self.spin_price_dev.setValue(30.0)
        self.spin_price_dev.setToolTip("Rule R7: Flags SKU Unit_Price deviating more than +/- this % from chain weekly SKU median.")

        self.spin_max_qty = QSpinBox()
        self.spin_max_qty.setMinimumWidth(0)
        self.spin_max_qty.setRange(10, 100000)
        self.spin_max_qty.setSingleStep(50)
        self.spin_max_qty.setSuffix(" units")
        self.spin_max_qty.setValue(500)
        self.spin_max_qty.setToolTip("Rule R8: Single-line quantity cap (catches barcode scans into Qty cell).")

        self.spin_qty_mult = QDoubleSpinBox()
        self.spin_qty_mult.setMinimumWidth(0)
        self.spin_qty_mult.setDecimals(1)
        self.spin_qty_mult.setRange(2.0, 100.0)
        self.spin_qty_mult.setSingleStep(1.0)
        self.spin_qty_mult.setSuffix(" × avg")
        self.spin_qty_mult.setValue(10.0)
        self.spin_qty_mult.setToolTip("Rule R8: Flags single-line Quantity exceeding this multiple of leave-one-out SKU average.")

        for col_i, (lbl_txt, widget) in enumerate(
            [
                ("R4 Math Rounding Tolerance", self.spin_tolerance),
                ("R7 SKU Price Deviation Band", self.spin_price_dev),
                ("R8 Single-Line Max Qty Cap", self.spin_max_qty),
                ("R8 Store-SKU Outlier Multiple", self.spin_qty_mult),
            ]
        ):
            r_pos, c_pos = divmod(col_i, 2)
            cell_v = QVBoxLayout()
            cell_v.setSpacing(2)
            cap = QLabel(lbl_txt)
            cap.setProperty("role", "secondary")
            cap.setFont(ui_font(8, QFont.Weight.DemiBold))
            cell_v.addWidget(cap)
            cell_v.addWidget(widget)
            tg.addLayout(cell_v, r_pos, c_pos)
        rc_v.addWidget(thresh_frame)

        # Custom Highlight & Watchlist Spotlight Card (Rule W1)
        wl_card = QFrame()
        wl_card.setProperty("card", "subtle")
        wl_card.setMinimumWidth(0)
        wl_v = QVBoxLayout(wl_card)
        wl_v.setContentsMargins(10, 8, 12, 9)
        wl_v.setSpacing(6)

        wl_top = QHBoxLayout()
        wl_top.setSpacing(8)
        lbl_wlt = QLabel("W1  Custom Highlight & Watchlist Spotlight")
        lbl_wlt.setFont(ui_font(9, QFont.Weight.Bold))
        wl_top.addWidget(lbl_wlt, 1)

        self.sel_watchlist_sev = RuleSeveritySelector("HIGHLIGHT", palette=self._palette)
        self.sel_watchlist_sev.setToolTip("Escalation level applied when a custom watchlist store, SKU, discount cap, or materiality trigger fires.")
        self.sel_watchlist_sev.severityChanged.connect(self._refresh_readiness_banner)
        wl_top.addWidget(self.sel_watchlist_sev)

        self.sw_watchlist = AnimatedToggleSwitch(checked=False, palette=self._palette)
        self.sw_watchlist.setToolTip("Enable custom Watchlist Store/SKU & Materiality triggers (auto-enables when conditions are entered).")
        self.sw_watchlist.toggled.connect(self._refresh_readiness_banner)
        wl_top.addWidget(self.sw_watchlist)
        wl_v.addLayout(wl_top)

        wl_grid = QGridLayout()
        wl_grid.setHorizontalSpacing(10)
        wl_grid.setVerticalSpacing(5)
        wl_grid.setColumnStretch(0, 1)
        wl_grid.setColumnStretch(1, 1)

        self.txt_watch_stores = QLineEdit()
        self.txt_watch_stores.setMinimumWidth(0)
        self.txt_watch_stores.setPlaceholderText("Watch Stores (e.g. S015, S031)")
        self.txt_watch_stores.textEdited.connect(self._auto_enable_watchlist)

        self.txt_watch_skus = QLineEdit()
        self.txt_watch_skus.setMinimumWidth(0)
        self.txt_watch_skus.setPlaceholderText("Watch SKUs (e.g. SKU-1005)")
        self.txt_watch_skus.textEdited.connect(self._auto_enable_watchlist)

        self.spin_max_disc_pct = QDoubleSpinBox()
        self.spin_max_disc_pct.setMinimumWidth(0)
        self.spin_max_disc_pct.setDecimals(0)
        self.spin_max_disc_pct.setRange(0.0, 100.0)
        self.spin_max_disc_pct.setSingleStep(5.0)
        self.spin_max_disc_pct.setSpecialValueText("Max Disc %: Off")
        self.spin_max_disc_pct.setSuffix(" % disc cap")
        self.spin_max_disc_pct.setValue(0.0)
        self.spin_max_disc_pct.setToolTip("Highlight any row where Discount / Gross exceeds this % (0 = Off).")
        self.spin_max_disc_pct.valueChanged.connect(self._auto_enable_watchlist)

        self.spin_high_val = QDoubleSpinBox()
        self.spin_high_val.setMinimumWidth(0)
        self.spin_high_val.setDecimals(0)
        self.spin_high_val.setRange(0.0, 100000.0)
        self.spin_high_val.setSingleStep(50.0)
        self.spin_high_val.setSpecialValueText("High-Value $: Off")
        self.spin_high_val.setPrefix("Line >= $ ")
        self.spin_high_val.setValue(0.0)
        self.spin_high_val.setToolTip("Highlight high-value sales or refunds where |Reported_Sales| >= this dollar materiality threshold (0 = Off).")
        self.spin_high_val.valueChanged.connect(self._auto_enable_watchlist)

        wl_grid.addWidget(self.txt_watch_stores, 0, 0)
        wl_grid.addWidget(self.txt_watch_skus, 0, 1)
        wl_grid.addWidget(self.spin_max_disc_pct, 1, 0)
        wl_grid.addWidget(self.spin_high_val, 1, 1)
        wl_v.addLayout(wl_grid)
        rc_v.addWidget(wl_card)

        tier4_card = QFrame()
        tier4_card.setProperty("card", "subtle")
        tier4_v = QVBoxLayout(tier4_card)
        tier4_v.setContentsMargins(10, 8, 10, 8)
        tier4_v.setSpacing(6)
        tier4_title = QLabel("Tier 4 Statistical Thresholds")
        tier4_title.setFont(ui_font(9, QFont.Weight.Bold))
        tier4_v.addWidget(tier4_title)
        tier4_grid = QGridLayout()
        tier4_grid.setSpacing(6)

        self.spin_tier4_rolling = QSpinBox()
        self.spin_tier4_rolling.setRange(4, 52)
        self.spin_tier4_rolling.setValue(8)
        self.spin_tier4_rolling.setSuffix(" weeks")
        self.spin_tier4_min = QSpinBox()
        self.spin_tier4_min.setRange(2, 52)
        self.spin_tier4_min.setValue(4)
        self.spin_tier4_min.setSuffix(" samples")
        self.spin_tier4_drop = QDoubleSpinBox()
        self.spin_tier4_drop.setRange(0.0, 100.0)
        self.spin_tier4_drop.setDecimals(1)
        self.spin_tier4_drop.setValue(30.0)
        self.spin_tier4_drop.setSuffix("%")
        self.spin_tier4_bottom = QDoubleSpinBox()
        self.spin_tier4_bottom.setRange(1.0, 50.0)
        self.spin_tier4_bottom.setDecimals(1)
        self.spin_tier4_bottom.setValue(10.0)
        self.spin_tier4_bottom.setSuffix(" P")
        self.spin_tier4_cv = QDoubleSpinBox()
        self.spin_tier4_cv.setRange(0.0, 500.0)
        self.spin_tier4_cv.setDecimals(1)
        self.spin_tier4_cv.setValue(35.0)
        self.spin_tier4_cv.setSuffix("%")
        self.spin_tier4_modified_z = QDoubleSpinBox()
        self.spin_tier4_modified_z.setRange(1.0, 10.0)
        self.spin_tier4_modified_z.setDecimals(1)
        self.spin_tier4_modified_z.setValue(3.5)
        self.spin_tier4_iqr = QDoubleSpinBox()
        self.spin_tier4_iqr.setRange(0.5, 5.0)
        self.spin_tier4_iqr.setDecimals(1)
        self.spin_tier4_iqr.setValue(1.5)
        self.spin_tier4_concentration = QDoubleSpinBox()
        self.spin_tier4_concentration.setRange(0.0, 100.0)
        self.spin_tier4_concentration.setDecimals(1)
        self.spin_tier4_concentration.setValue(10.0)
        self.spin_tier4_concentration.setSuffix(" pp")
        self.spin_tier4_peer = QSpinBox()
        self.spin_tier4_peer.setRange(2, 100)
        self.spin_tier4_peer.setValue(8)
        self.spin_tier4_peer.setSuffix(" peers")

        tier4_grid.addWidget(QLabel("Rolling window"), 0, 0)
        tier4_grid.addWidget(self.spin_tier4_rolling, 0, 1)
        tier4_grid.addWidget(QLabel("Min history"), 0, 2)
        tier4_grid.addWidget(self.spin_tier4_min, 0, 3)
        tier4_grid.addWidget(QLabel("Drop threshold"), 1, 0)
        tier4_grid.addWidget(self.spin_tier4_drop, 1, 1)
        tier4_grid.addWidget(QLabel("Bottom percentile"), 1, 2)
        tier4_grid.addWidget(self.spin_tier4_bottom, 1, 3)
        tier4_grid.addWidget(QLabel("CV / robust CV"), 2, 0)
        tier4_grid.addWidget(self.spin_tier4_cv, 2, 1)
        tier4_grid.addWidget(QLabel("Modified Z"), 2, 2)
        tier4_grid.addWidget(self.spin_tier4_modified_z, 2, 3)
        tier4_grid.addWidget(QLabel("IQR multiplier"), 3, 0)
        tier4_grid.addWidget(self.spin_tier4_iqr, 3, 1)
        tier4_grid.addWidget(QLabel("Concentration shift"), 3, 2)
        tier4_grid.addWidget(self.spin_tier4_concentration, 3, 3)
        tier4_grid.addWidget(QLabel("Peer min"), 4, 0)
        tier4_grid.addWidget(self.spin_tier4_peer, 4, 1)
        tier4_v.addLayout(tier4_grid)
        rc_v.addWidget(tier4_card)

        # Grouped Rule Cards (Each rule has 4-level Escalation Selector)
        rules_dict = self._rules_meta.get("rules", {})
        for tier_title, tier_desc, rule_ids in RULE_TIERS:
            t_lbl = QLabel(tier_title)
            t_lbl.setFont(ui_font(9, QFont.Weight.Bold))
            t_lbl.setProperty("role", "secondary")
            t_lbl.setToolTip(tier_desc)
            rc_v.addWidget(t_lbl)

            for rid in rule_ids:
                rmeta = rules_dict.get(rid, {})
                default_sev = DEFAULT_RULE_SEVERITIES.get(rid, rmeta.get("severity", "ERROR"))
                rname = rmeta.get("name", rid)
                rdesc = rmeta.get("description", "")

                r_frame = QFrame()
                r_frame.setProperty("card", "subtle")
                r_frame.setMinimumWidth(0)
                r_frame.setToolTip(
                    f"{rid} — {rname}\n{rdesc}\n\n"
                    "Choose '★ Highlight' to escalate findings to top-priority purple spotlight, "
                    "'● Error' or '▲ Warning' for standard audit tiers, or '○ Ignored' to mute."
                )
                rh_l = QHBoxLayout(r_frame)
                rh_l.setContentsMargins(10, 7, 12, 7)
                rh_l.setSpacing(10)

                txt_box = QWidget()
                txt_box.setMinimumWidth(0)
                txt_box.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
                txt_v = QVBoxLayout(txt_box)
                txt_v.setContentsMargins(0, 0, 0, 0)
                txt_v.setSpacing(2)

                lbl_rn = ElidedLabel(f"{rid}  {rname}")
                lbl_rn.setFont(ui_font(9, QFont.Weight.Bold))
                txt_v.addWidget(lbl_rn)

                lbl_rd = QLabel(rdesc)
                lbl_rd.setProperty("role", "muted")
                lbl_rd.setFont(ui_font(8))
                lbl_rd.setWordWrap(True)
                lbl_rd.setMinimumWidth(0)
                lbl_rd.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
                txt_v.addWidget(lbl_rd)
                rh_l.addWidget(txt_box, 1)

                sel = RuleSeveritySelector(default_sev, palette=self._palette)
                sel.severityChanged.connect(lambda _: self._refresh_readiness_banner())
                self.rule_switches[rid] = sel
                rh_l.addWidget(sel, 0, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)

                rc_v.addWidget(r_frame)

        rc_v.addStretch()

        cols_grid.addWidget(left_pane, 0, 0)
        cols_grid.addWidget(right_card, 0, 1)
        cols_grid.setColumnStretch(0, 46)
        cols_grid.setColumnStretch(1, 54)
        outer.addLayout(cols_grid)

        scroll.setWidget(container)
        self._on_dates_changed()
        return scroll

    # -------------------------------------------------------------------------
    # VIEW 1: Executive Overview
    # -------------------------------------------------------------------------
    def _build_overview_page(self) -> QWidget:
        scroll = ViewportLockedScrollArea()
        container = QWidget()
        container.setMinimumWidth(0)
        layout = QVBoxLayout(container)
        layout.setContentsMargins(22, 16, 22, 20)
        layout.setSpacing(14)

        self.overview_empty_card = QFrame()
        self.overview_empty_card.setProperty("card", "subtle")
        eb_h = QHBoxLayout(self.overview_empty_card)
        eb_h.setContentsMargins(18, 14, 18, 14)
        eb_v = QVBoxLayout()
        eb_t = QLabel("No Weekly Audit Executed Yet in This Session")
        eb_t.setFont(ui_font(11, QFont.Weight.Bold))
        eb_d = QLabel(
            "Click 'Run Audit & Export' in the top-right header (or press Ctrl+R) to populate live KPIs, "
            "interactive 60-store Pareto & trading charts, and export the 3 Excel & PowerPoint deliverables."
        )
        eb_d.setProperty("role", "muted")
        eb_d.setWordWrap(True)
        eb_v.addWidget(eb_t)
        eb_v.addWidget(eb_d)
        eb_h.addLayout(eb_v, 1)
        layout.addWidget(self.overview_empty_card)

        kpi_grid = QGridLayout()
        kpi_grid.setHorizontalSpacing(14)
        kpi_grid.setVerticalSpacing(14)
        for c in range(3):
            kpi_grid.setColumnStretch(c, 1)

        self.card_gross = AnimatedKpiCard("Gross Reported Sales", "spreadsheet", "$0.00", "Awaiting run", palette=self._palette)
        self.card_clean = AnimatedKpiCard("Clean Validated Sales", "check_circle", "$0.00", "Strictly PASS rows", palette=self._palette)
        self.card_orders = AnimatedKpiCard("Clean Validated Orders", "store", "0", "0 consolidated rows", clickable=True, palette=self._palette)
        self.card_orders.clicked.connect(self._jump_to_ledger)
        self.card_atv = AnimatedKpiCard("Avg Transaction Value", "dashboard", "$0.00", "Clean Sales / Orders", palette=self._palette)
        self.card_health = AnimatedKpiCard("Data Health Score", "sparkles", "0.00%", "Click to view stores", clickable=True, palette=self._palette)
        self.card_health.clicked.connect(lambda: self.switch_view(3))
        self.card_anomalies = AnimatedKpiCard("Flagged Anomalies", "shield_alert", "0", "Click to triage", clickable=True, palette=self._palette)
        self.card_anomalies.clicked.connect(lambda: self.switch_view(2))

        self._kpi_cards = [
            self.card_gross,
            self.card_clean,
            self.card_orders,
            self.card_atv,
            self.card_health,
            self.card_anomalies,
        ]
        for idx, card in enumerate(self._kpi_cards):
            r, c = divmod(idx, 3)
            kpi_grid.addWidget(card, r, c)
        layout.addLayout(kpi_grid)

        c1_card = QFrame()
        c1_card.setProperty("card", "true")
        c1_card.setMinimumWidth(0)
        apply_card_shadow(c1_card)
        c1_l = QVBoxLayout(c1_card)
        c1_l.setContentsMargins(14, 10, 14, 10)
        self.pareto_chart = ParetoChartWidget(palette=self._palette)
        self.pareto_chart.storeClicked.connect(self._jump_to_store_triage)
        c1_l.addWidget(self.pareto_chart)
        layout.addWidget(c1_card)

        c2_card = QFrame()
        c2_card.setProperty("card", "true")
        c2_card.setMinimumWidth(0)
        apply_card_shadow(c2_card)
        c2_l = QVBoxLayout(c2_card)
        c2_l.setContentsMargins(14, 10, 14, 10)
        self.daily_cat_chart = DailyCategoryChartWidget(palette=self._palette)
        c2_l.addWidget(self.daily_cat_chart)
        layout.addWidget(c2_card)

        deliv_hdr = QHBoxLayout()
        lbl_dh = QLabel("Generated Executive Deliverables")
        lbl_dh.setProperty("role", "sectionTitle")
        deliv_hdr.addWidget(lbl_dh)
        deliv_hdr.addStretch()

        self.btn_open_out_dir = QPushButton("Open Output Folder")
        self.btn_open_out_dir.setIcon(svg_icon("folder", self._palette.text_secondary, 15))
        self.btn_open_out_dir.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_open_out_dir.clicked.connect(self._open_output_folder)
        deliv_hdr.addWidget(self.btn_open_out_dir)
        layout.addLayout(deliv_hdr)

        deliv_grid = QGridLayout()
        deliv_grid.setHorizontalSpacing(14)
        self._deliv_meta_labels: dict[str, ElidedLabel] = {}
        self._deliv_buttons: dict[str, QPushButton] = {}

        deliv_specs = [
            ("master_report", "spreadsheet", "Master Sales Workbook", "3 Tabs: Live SUMIFS Executive Summary, 60k Ledger & Manifest", "Open Master Excel"),
            ("audit_list", "shield_alert", "Anomaly Audit List", "Escalated HIGHLIGHT, ERROR & WARNING rows with dollar exposure", "Open Audit Excel"),
            ("management_pptx", "presentation", "Weekly Management PPTX", "5-Slide 16:9 Executive Deck with KPI Callouts & Pareto Charts", "Open Slide Deck"),
        ]
        for col_i, (key, ic_name, d_title, d_desc, btn_txt) in enumerate(deliv_specs):
            dcard = QFrame()
            dcard.setProperty("card", "true")
            dcard.setMinimumWidth(0)
            dcard.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
            apply_card_shadow(dcard)
            dv = QVBoxLayout(dcard)
            dv.setContentsMargins(16, 14, 16, 14)
            dv.setSpacing(6)

            dt = QLabel(d_title)
            dt.setFont(ui_font(10, QFont.Weight.Bold))
            dv.addWidget(dt)

            dd = QLabel(d_desc)
            dd.setProperty("role", "muted")
            dd.setFont(ui_font(8))
            dd.setWordWrap(True)
            dd.setMinimumWidth(0)
            dv.addWidget(dd)

            meta_lbl = ElidedLabel("Not generated yet")
            meta_lbl.setFont(mono_font(8))
            meta_lbl.setProperty("role", "secondary")
            dv.addWidget(meta_lbl)
            self._deliv_meta_labels[key] = meta_lbl

            btn_open = QPushButton(btn_txt)
            btn_open.setIcon(svg_icon(ic_name, self._palette.accent_primary, 15))
            btn_open.setEnabled(False)
            btn_open.setCursor(Qt.CursorShape.PointingHandCursor)
            btn_open.clicked.connect(lambda _c, k=key: self._open_deliverable(k))
            dv.addWidget(btn_open)
            self._deliv_buttons[key] = btn_open

            deliv_grid.addWidget(dcard, 0, col_i)
            deliv_grid.setColumnStretch(col_i, 1)

        layout.addLayout(deliv_grid)
        layout.addStretch()
        scroll.setWidget(container)
        return scroll

    # -------------------------------------------------------------------------
    # VIEW 2: Anomaly Triage Center + Auditor Sign-Off + Per-Store Dispatch Packs
    # -------------------------------------------------------------------------
    def _build_triage_page(self) -> QWidget:
        page = QWidget()
        page.setMinimumWidth(0)
        outer = QVBoxLayout(page)
        outer.setContentsMargins(22, 14, 22, 16)
        outer.setSpacing(10)

        toolbar = QFrame()
        toolbar.setProperty("card", "true")
        toolbar.setMinimumWidth(0)
        apply_card_shadow(toolbar, alpha=12, blur=14)
        tb_v = QVBoxLayout(toolbar)
        tb_v.setContentsMargins(14, 10, 14, 10)
        tb_v.setSpacing(8)

        row1 = QHBoxLayout()
        row1.setSpacing(6)

        self.sev_group = QButtonGroup(self)
        self.sev_group.setExclusive(True)
        self.btn_sev_all = QPushButton("All (0)")
        self.btn_sev_hl = QPushButton("★ Highlighted (0)")
        self.btn_sev_err = QPushButton("Errors (0)")
        self.btn_sev_warn = QPushButton("Warnings (0)")
        for idx, b in enumerate((self.btn_sev_all, self.btn_sev_hl, self.btn_sev_err, self.btn_sev_warn)):
            b.setProperty("chip", "true")
            b.setCheckable(True)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            self.sev_group.addButton(b, idx)
            row1.addWidget(b)
        self.btn_sev_all.setChecked(True)
        self.sev_group.idClicked.connect(lambda _: self._apply_anomaly_filters())

        row1.addStretch()

        btn_clear_f = QPushButton("Reset Filters")
        btn_clear_f.clicked.connect(self._reset_anomaly_filters)
        row1.addWidget(btn_clear_f)

        self.btn_export_dispatches = QPushButton("Export Per-Store Dispatch Packs")
        self.btn_export_dispatches.setIcon(svg_icon("send", self._palette.accent_primary, 14))
        self.btn_export_dispatches.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_export_dispatches.setToolTip(
            "Generate individual, privacy-isolated Excel correction sheets (one per flagged store) in output_dir/store_dispatches/."
        )
        self.btn_export_dispatches.clicked.connect(self._export_per_store_dispatches)
        row1.addWidget(self.btn_export_dispatches)

        self.btn_copy_store_memo = QPushButton("Copy Correction Memo")
        self.btn_copy_store_memo.setProperty("variant", "soft")
        self.btn_copy_store_memo.setIcon(svg_icon("copy", self._palette.accent_primary, 14))
        self.btn_copy_store_memo.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_copy_store_memo.setToolTip("Copy a formatted plain-English email/Teams correction memo for the active filter.")
        self.btn_copy_store_memo.clicked.connect(self._copy_filtered_correction_memo)
        row1.addWidget(self.btn_copy_store_memo)
        tb_v.addLayout(row1)

        row2 = QHBoxLayout()
        row2.setSpacing(10)
        self.cmb_rule_filter = QComboBox()
        self.cmb_rule_filter.setMinimumWidth(205)
        self.cmb_rule_filter.addItem("All Rules (R1–R13, W1)", "ALL")
        for rid in ALL_RULE_IDS:
            rname = self._rules_meta.get("rules", {}).get(rid, {}).get("name", rid)
            self.cmb_rule_filter.addItem(f"{rid}: {rname}", rid)
        self.cmb_rule_filter.addItem("W1: Custom Watchlist & Materiality", "W1")
        self.cmb_rule_filter.currentIndexChanged.connect(lambda _: self._apply_anomaly_filters())
        row2.addWidget(self.cmb_rule_filter)

        self.cmb_store_filter = QComboBox()
        self.cmb_store_filter.setMinimumWidth(215)
        self.cmb_store_filter.addItem("All Flagged Outlets", "ALL")
        self.cmb_store_filter.currentIndexChanged.connect(lambda _: self._apply_anomaly_filters())
        row2.addWidget(self.cmb_store_filter)

        self.txt_triage_search = QLineEdit()
        self.txt_triage_search.setMinimumWidth(0)
        self.txt_triage_search.setPlaceholderText("Search Transaction ID, SKU, filename, diagnostic, or auditor note...")
        self.txt_triage_search.textChanged.connect(lambda _: self._apply_anomaly_filters())
        row2.addWidget(self.txt_triage_search, 1)
        tb_v.addLayout(row2)
        outer.addWidget(toolbar)

        split_h = QHBoxLayout()
        split_h.setSpacing(12)

        table_wrap = QVBoxLayout()
        self.triage_model = DataFrameTableModel(palette=self._palette)
        self.triage_table = QTableView()
        self.triage_table.setMinimumWidth(0)
        self.triage_table.setModel(self.triage_model)
        self.triage_table.setAlternatingRowColors(True)
        self.triage_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.triage_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.triage_table.setSortingEnabled(True)
        self.triage_table.verticalHeader().setVisible(False)
        self.triage_table.horizontalHeader().setStretchLastSection(True)
        self.triage_table.selectionModel().selectionChanged.connect(self._on_anomaly_row_selected)
        table_wrap.addWidget(self.triage_table, 1)

        self.lbl_triage_hint = ElidedLabel(
            "Click any flagged row to inspect source-file lineage, record auditor disposition/sign-off notes, or copy store follow-up."
        )
        self.lbl_triage_hint.setProperty("role", "muted")
        self.lbl_triage_hint.setFont(ui_font(9))
        table_wrap.addWidget(self.lbl_triage_hint)
        split_h.addLayout(table_wrap, 1)

        # Slide-In Row Lineage, Disposition Sign-Off & Diagnostic Inspector Drawer
        self.inspector_drawer = QFrame()
        self.inspector_drawer.setObjectName("InspectorDrawer")
        self.inspector_drawer.setProperty("card", "true")
        self.inspector_drawer.setMaximumWidth(0)
        self.inspector_drawer.setMinimumWidth(0)
        apply_card_shadow(self.inspector_drawer)

        dr_v = QVBoxLayout(self.inspector_drawer)
        dr_v.setContentsMargins(15, 12, 15, 12)
        dr_v.setSpacing(7)

        dr_top = QHBoxLayout()
        lbl_dr = QLabel("Lineage & Sign-Off Inspector")
        lbl_dr.setFont(ui_font(10, QFont.Weight.Bold))
        dr_top.addWidget(lbl_dr)
        dr_top.addStretch()
        btn_close_dr = QPushButton()
        btn_close_dr.setFixedSize(26, 26)
        btn_close_dr.setIcon(svg_icon("close", self._palette.text_muted, 13))
        btn_close_dr.clicked.connect(lambda: self._animate_drawer(False))
        dr_top.addWidget(btn_close_dr)
        dr_v.addLayout(dr_top)

        badge_row = QHBoxLayout()
        self.dr_sev_badge = StatusBadge("ERROR", tone="danger", palette=self._palette)
        self.dr_rule_badge = StatusBadge("R4", tone="info", palette=self._palette)
        self.dr_impact_badge = StatusBadge("Impact: $0.00", tone="neutral", palette=self._palette)
        badge_row.addWidget(self.dr_sev_badge)
        badge_row.addWidget(self.dr_rule_badge)
        badge_row.addWidget(self.dr_impact_badge)
        badge_row.addStretch()
        dr_v.addLayout(badge_row)

        self.dr_lineage_lbl = QLabel("")
        self.dr_lineage_lbl.setFont(mono_font(8))
        self.dr_lineage_lbl.setWordWrap(True)
        dr_v.addWidget(self.dr_lineage_lbl)

        lbl_f = QLabel("DIAGNOSTIC & ACTION")
        lbl_f.setProperty("role", "eyebrow")
        dr_v.addWidget(lbl_f)

        self.dr_diag_lbl = QLabel("")
        self.dr_diag_lbl.setWordWrap(True)
        self.dr_diag_lbl.setFont(ui_font(9, QFont.Weight.DemiBold))
        dr_v.addWidget(self.dr_diag_lbl)

        self.dr_action_lbl = QLabel("")
        self.dr_action_lbl.setWordWrap(True)
        self.dr_action_lbl.setProperty("role", "secondary")
        self.dr_action_lbl.setFont(ui_font(8))
        dr_v.addWidget(self.dr_action_lbl)

        lbl_r = QLabel("PRESERVED RAW STORE RECORD")
        lbl_r.setProperty("role", "eyebrow")
        dr_v.addWidget(lbl_r)

        self.dr_raw_box = QPlainTextEdit()
        self.dr_raw_box.setReadOnly(True)
        self.dr_raw_box.setMaximumHeight(125)
        dr_v.addWidget(self.dr_raw_box)

        # Governance Sign-Off Disposition Section
        lbl_g = QLabel("AUDITOR TRIAGE DISPOSITION & SIGN-OFF")
        lbl_g.setProperty("role", "eyebrow")
        dr_v.addWidget(lbl_g)

        self.cmb_disposition = QComboBox()
        self.cmb_disposition.addItems([
            "Pending Review",
            "Escalated to Store",
            "Verified / Approved Override",
        ])
        dr_v.addWidget(self.cmb_disposition)

        disp_row = QHBoxLayout()
        disp_row.setSpacing(6)
        self.txt_auditor_note = QLineEdit()
        self.txt_auditor_note.setMinimumWidth(0)
        self.txt_auditor_note.setPlaceholderText("Sign-off note (e.g. Verified promo receipt)...")
        disp_row.addWidget(self.txt_auditor_note, 1)

        self.btn_save_disposition = QPushButton("Save")
        self.btn_save_disposition.setProperty("variant", "soft")
        self.btn_save_disposition.setIcon(svg_icon("save", self._palette.accent_primary, 13))
        self.btn_save_disposition.setToolTip("Persist disposition & note to Anomaly_Audit_List.xlsx without altering raw store figures.")
        self.btn_save_disposition.clicked.connect(self._save_selected_disposition)
        disp_row.addWidget(self.btn_save_disposition)
        dr_v.addLayout(disp_row)

        dr_v.addStretch()

        self.btn_open_source_file = QPushButton("Open Originating Store File")
        self.btn_open_source_file.setIcon(svg_icon("external_link", self._palette.accent_primary, 14))
        self.btn_open_source_file.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_open_source_file.clicked.connect(self._open_selected_source_file)
        dr_v.addWidget(self.btn_open_source_file)

        self.btn_copy_single_memo = QPushButton("Copy Store Correction Email")
        self.btn_copy_single_memo.setProperty("variant", "primary")
        self.btn_copy_single_memo.setIcon(svg_icon("copy", "#FFFFFF", 14))
        self.btn_copy_single_memo.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_copy_single_memo.clicked.connect(self._copy_selected_store_memo)
        dr_v.addWidget(self.btn_copy_single_memo)

        self._drawer_anim = QPropertyAnimation(self.inspector_drawer, b"maximumWidth", self)
        self._drawer_anim.setDuration(190)
        self._drawer_anim.setEasingCurve(QEasingCurve.Type.OutCubic)

        split_h.addWidget(self.inspector_drawer)
        outer.addLayout(split_h, 1)
        return page

    # -------------------------------------------------------------------------
    # VIEW 3: 60-Store Risk & Benchmark Matrix, Virtualized Ledger & Log
    # -------------------------------------------------------------------------
    def _build_stores_page(self) -> QWidget:
        page = QWidget()
        page.setMinimumWidth(0)
        outer = QVBoxLayout(page)
        outer.setContentsMargins(22, 14, 22, 16)
        outer.setSpacing(10)

        top_bar = QHBoxLayout()
        top_bar.setSpacing(8)
        self.sub_group = QButtonGroup(self)
        self.sub_group.setExclusive(True)

        self.btn_tab_matrix = QPushButton("60-Store Risk && Benchmark Matrix")
        self.btn_tab_ledger = QPushButton("Master Consolidated Ledger (Virtualized)")
        self.btn_tab_log = QPushButton("Execution && Telemetry Log")
        for idx, b in enumerate((self.btn_tab_matrix, self.btn_tab_ledger, self.btn_tab_log)):
            b.setProperty("chip", "true")
            b.setCheckable(True)
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            self.sub_group.addButton(b, idx)
            top_bar.addWidget(b)
        self.btn_tab_matrix.setChecked(True)

        top_bar.addStretch()

        self.cmb_ledger_status = QComboBox()
        self.cmb_ledger_status.addItems([
            "All Rows",
            "PASS Only",
            "★ HIGHLIGHT Only",
            "ERROR Only",
            "WARNING Only",
        ])
        self.cmb_ledger_status.setVisible(False)
        self.cmb_ledger_status.currentIndexChanged.connect(lambda _: self._filter_master_ledger())
        top_bar.addWidget(self.cmb_ledger_status)

        self.txt_matrix_search = QLineEdit()
        self.txt_matrix_search.setPlaceholderText("Quick search store, Risk Tier, Txn ID, or SKU...")
        self.txt_matrix_search.setMinimumWidth(240)
        self.txt_matrix_search.textChanged.connect(self._on_stores_search_changed)
        top_bar.addWidget(self.txt_matrix_search)
        outer.addLayout(top_bar)

        self.sub_stack = QStackedWidget()

        p_mat = QWidget()
        pm_l = QVBoxLayout(p_mat)
        pm_l.setContentsMargins(0, 0, 0, 0)
        self.store_matrix_model = DataFrameTableModel(palette=self._palette)
        self.store_matrix_table = QTableView()
        self.store_matrix_table.setModel(self.store_matrix_model)
        self.store_matrix_table.setAlternatingRowColors(True)
        self.store_matrix_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.store_matrix_table.setSortingEnabled(True)
        self.store_matrix_table.verticalHeader().setVisible(False)
        self.store_matrix_table.horizontalHeader().setStretchLastSection(True)
        self.store_matrix_table.doubleClicked.connect(self._on_store_matrix_double_clicked)
        pm_l.addWidget(self.store_matrix_table, 1)
        lbl_m_tip = ElidedLabel(
            "Benchmarks Clean Sales, Pareto %, Exposure ($), Discount %, and Return % across outlets — double-click any store to triage its findings."
        )
        lbl_m_tip.setProperty("role", "muted")
        lbl_m_tip.setFont(ui_font(9))
        pm_l.addWidget(lbl_m_tip)
        self.sub_stack.addWidget(p_mat)

        p_led = QWidget()
        pl_l = QVBoxLayout(p_led)
        pl_l.setContentsMargins(0, 0, 0, 0)
        self.ledger_model = DataFrameTableModel(palette=self._palette)
        self.ledger_table = QTableView()
        self.ledger_table.setModel(self.ledger_model)
        self.ledger_table.setAlternatingRowColors(True)
        self.ledger_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.ledger_table.setSortingEnabled(True)
        self.ledger_table.verticalHeader().setVisible(False)
        pl_l.addWidget(self.ledger_table, 1)
        self.lbl_ledger_count = ElidedLabel("0 rows loaded — virtualized O(1) viewport renders 60,000+ rows at 60fps.")
        self.lbl_ledger_count.setProperty("role", "muted")
        self.lbl_ledger_count.setFont(ui_font(9))
        pl_l.addWidget(self.lbl_ledger_count)
        self.sub_stack.addWidget(p_led)

        p_log = QWidget()
        plg_l = QVBoxLayout(p_log)
        plg_l.setContentsMargins(0, 0, 0, 0)
        self.txt_log = QPlainTextEdit()
        self.txt_log.setReadOnly(True)
        plg_l.addWidget(self.txt_log, 1)
        log_btns = QHBoxLayout()
        log_btns.addStretch()
        btn_copy_log = QPushButton("Copy Audit Log")
        btn_copy_log.setIcon(svg_icon("copy", self._palette.text_secondary, 14))
        btn_copy_log.clicked.connect(self._copy_audit_log)
        log_btns.addWidget(btn_copy_log)
        plg_l.addLayout(log_btns)
        self.sub_stack.addWidget(p_log)

        self.sub_group.idClicked.connect(self._switch_stores_subtab)
        outer.addWidget(self.sub_stack, 1)

        self._append_log("Sales Audit Studio initialized. Ready for 50–60 store consolidation.")
        return page

    # =========================================================================
    # Theme, Navigation & Smooth 60fps Transitions
    # =========================================================================
    def toggle_theme(self) -> None:
        new_p = DARK_PALETTE if self._palette.name == "light" else LIGHT_PALETTE
        self._apply_theme(new_p)

    def _apply_theme(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.setStyleSheet(build_stylesheet(palette))

        is_dark = palette.name == "dark"
        self.btn_theme.setText("Light Mode" if is_dark else "Dark Mode")
        self.btn_theme.setIcon(svg_icon("sun" if is_dark else "moon", palette.text_secondary, 15))
        self._refresh_nav_icons()

        self.hdr_period_badge.set_palette(palette)
        self.ready_rules_badge.set_palette(palette)
        self.span_badge.set_palette(palette)
        self.input_card.set_palette(palette)
        self.output_card.set_palette(palette)
        self.stepper.set_palette(palette)
        self.pareto_chart.set_palette(palette)
        self.daily_cat_chart.set_palette(palette)
        self.triage_model.set_palette(palette)
        self.store_matrix_model.set_palette(palette)
        self.ledger_model.set_palette(palette)
        self.dr_sev_badge.set_palette(palette)
        self.dr_rule_badge.set_palette(palette)
        self.dr_impact_badge.set_palette(palette)
        self.sw_watchlist.set_palette(palette)
        self.sel_watchlist_sev.set_palette(palette)

        for sel in self.rule_switches.values():
            sel.set_palette(palette)
        for card in self._kpi_cards:
            card.set_palette(palette)

        self._refresh_readiness_banner()

    def _refresh_nav_icons(self) -> None:
        for btn in self.nav_buttons:
            ic_name = str(btn.property("iconName"))
            color = "#FFFFFF" if btn.isChecked() else self._palette.rail_text_muted
            btn.setIcon(svg_icon(ic_name, color, 18))

    def switch_view(self, index: int) -> None:
        if not (0 <= index < self.stack.count()):
            return
        btn = self.nav_group.button(index)
        if btn and not btn.isChecked():
            btn.setChecked(True)
        self._refresh_nav_icons()

        titles = [
            (
                "Audit Configuration & Pipeline Execution",
                "Configure store folder, reporting week, rule escalation & watchlists.",
            ),
            (
                "Executive Overview & Commercial Analytics",
                "Validated chain KPIs, Pareto & category charts, and deliverable launchers.",
            ),
            (
                "Interactive Anomaly Triage & Sign-Off Inspector",
                "Filter findings, record auditor sign-offs, and export per-store dispatches.",
            ),
            (
                "60-Store Risk Matrix & Master Sales Ledger",
                "Benchmark store risk, exposure, discount/return %, and 60,000+ ledger rows.",
            ),
        ]
        t_text, s_text = titles[index]
        self.lbl_view_title.setText(t_text)
        self.lbl_view_subtitle.setText(s_text)

        if self.stack.currentIndex() == index:
            return

        self.stack.setCurrentIndex(index)
        target = self.stack.currentWidget()
        eff = QGraphicsOpacityEffect(target)
        target.setGraphicsEffect(eff)
        anim = QPropertyAnimation(eff, b"opacity", target)
        anim.setDuration(140)
        anim.setStartValue(0.35)
        anim.setEndValue(1.0)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        anim.finished.connect(lambda w=target: w.setGraphicsEffect(None))
        anim.start()
        self._active_page_anim = anim

    def _animate_drawer(self, show: bool) -> None:
        target_w = 395 if show else 0
        curr_w = self.inspector_drawer.maximumWidth()
        if curr_w == target_w:
            return
        self._drawer_anim.stop()
        self._drawer_anim.setStartValue(curr_w)
        self._drawer_anim.setEndValue(target_w)
        self._drawer_anim.start()

    # =========================================================================
    # Pre-Flight Scanning, Policy Persistence & Watchlist Controls
    # =========================================================================
    def _auto_enable_watchlist(self, *_args: Any) -> None:
        has_cond = bool(
            self.txt_watch_stores.text().strip()
            or self.txt_watch_skus.text().strip()
            or self.spin_max_disc_pct.value() > 0.0
            or self.spin_high_val.value() > 0.0
        )
        if has_cond and not self.sw_watchlist.isChecked():
            if self.sel_watchlist_sev.severity() == "OFF":
                self.sel_watchlist_sev.set_severity("HIGHLIGHT", emit=False)
            self.sw_watchlist.setChecked(True)
        self._refresh_readiness_banner()

    def _run_sync_initial_scan(self) -> None:
        in_p = Path(self.input_card.path())
        out_p = Path(self.output_card.path()) if self.output_card.path() else None
        overview = scan_folder_overview(in_p, exclude_dir=out_p, roster_path=self._custom_roster_path, detect_dates=True)
        self._apply_scan_overview(overview, auto_detect_dates=True, quiet=True)

    def _schedule_folder_scan(self, auto_detect_dates: bool = False) -> None:
        if auto_detect_dates:
            self._pending_auto_detect = True
        self._scan_debounce.start()

    def _execute_folder_scan(self) -> None:
        in_str = self.input_card.path()
        detect = self._pending_auto_detect
        self._pending_auto_detect = False
        if not in_str:
            self._apply_scan_overview({"exists": False, "file_count": 0}, auto_detect_dates=False)
            return

        self._scan_req_counter += 1
        out_str = self.output_card.path()
        out_p = Path(out_str) if out_str else None
        self._scan_worker = FolderScanWorker(
            self._scan_req_counter,
            Path(in_str),
            out_p,
            self._custom_roster_path,
            detect,
            self,
        )
        self._scan_worker.scanFinished.connect(
            lambda req_id, ov, d=detect: self._on_async_scan_done(req_id, ov, d)
        )
        self._scan_worker.start()

    def _on_async_scan_done(self, req_id: int, overview: dict[str, Any], auto_detect_dates: bool) -> None:
        if req_id != self._scan_req_counter:
            return
        self._apply_scan_overview(overview, auto_detect_dates=auto_detect_dates)

    def _apply_scan_overview(self, overview: dict[str, Any], auto_detect_dates: bool = False, quiet: bool = False) -> None:
        self._last_scan_overview = overview
        if not overview.get("exists", False):
            self.input_card.status_badge.set_badge("Folder not found", tone="danger")
        else:
            cnt = int(overview.get("file_count", 0))
            if cnt == 0:
                self.input_card.status_badge.set_badge("0 store files", tone="warning")
            else:
                parts = []
                if overview.get("xlsx_count"):
                    parts.append(f"{overview['xlsx_count']} .xlsx")
                if overview.get("xls_count"):
                    parts.append(f"{overview['xls_count']} .xls")
                if overview.get("csv_count"):
                    parts.append(f"{overview['csv_count']} .csv")
                detail = ", ".join(parts)
                self.input_card.status_badge.set_badge(f"{cnt} files ({detail})", tone="success")

            if auto_detect_dates and overview.get("detected_period"):
                p_start, p_end = overview["detected_period"]
                self.date_start.setDate(QDate(p_start.year, p_start.month, p_start.day))
                self.date_end.setDate(QDate(p_end.year, p_end.month, p_end.day))
                self._append_log(f"Auto-detected reporting period: {p_start.isoformat()} to {p_end.isoformat()}.")
                if not quiet:
                    self.toast.show_toast(
                        f"Auto-detected reporting week: {p_start.isoformat()} → {p_end.isoformat()}",
                        tone="info",
                        palette=self._palette,
                    )

        self._refresh_readiness_banner()

    def _on_dates_changed(self) -> None:
        d1 = self.date_start.date().toPython()
        d2 = self.date_end.date().toPython()
        self.hdr_period_badge.set_badge(f"Period: {d1.isoformat()} → {d2.isoformat()}", tone="info")
        if d2 < d1:
            self.span_badge.set_badge("Invalid: End < Start", tone="danger")
        else:
            days = (d2 - d1).days + 1
            tone = "success" if days == 7 else "info"
            self.span_badge.set_badge(f"{days}-Day Window", tone=tone)
        self._refresh_readiness_banner()

    def _refresh_readiness_banner(self) -> None:
        active_cnt = sum(1 for sel in self.rule_switches.values() if sel.isChecked())
        hl_rules = sum(1 for sel in self.rule_switches.values() if sel.severity() == "HIGHLIGHT")
        wl_on = self.sw_watchlist.isChecked() and self.sel_watchlist_sev.severity() != "OFF"
        badge_txt = f"{active_cnt} / {len(ALL_RULE_IDS)} Rules Active"
        if hl_rules > 0 or wl_on:
            extra = hl_rules + (1 if wl_on else 0)
            badge_txt += f" • ★ {extra} Escalated"
            self.ready_rules_badge.set_badge(badge_txt, tone="highlight")
        else:
            self.ready_rules_badge.set_badge(badge_txt, tone="info" if active_cnt > 0 else "warning")

        ov = self._last_scan_overview
        d1 = self.date_start.date().toPython()
        d2 = self.date_end.date().toPython()
        in_str = self.input_card.path()

        if not in_str:
            self.lbl_ready_icon.setPixmap(svg_pixmap("info", self._palette.accent_primary, 19))
            self.lbl_file_count.setText(
                "Select a store input directory or click 'Sample & Demo Data...' in the left rail to load 60 benchmark stores."
            )
            return

        if not ov.get("exists", False):
            self.lbl_ready_icon.setPixmap(svg_pixmap("x_circle", self._palette.danger_fg, 19))
            self.lbl_file_count.setText("Input directory does not exist — verify the folder path or click Browse.")
            return

        cnt = int(ov.get("file_count", 0))
        if cnt == 0:
            self.lbl_ready_icon.setPixmap(svg_pixmap("alert_triangle", self._palette.warning_fg, 19))
            self.lbl_file_count.setText("0 valid store files (.xlsx/.xls/.csv) detected in selected folder.")
            return

        if d2 < d1:
            self.lbl_ready_icon.setPixmap(svg_pixmap("x_circle", self._palette.danger_fg, 19))
            self.lbl_file_count.setText("Reporting End Date cannot be earlier than Start Date.")
            return

        matched = ov.get("matched_roster_stores", 0)
        rcnt = ov.get("roster_count", 60)
        self.lbl_ready_icon.setPixmap(svg_pixmap("check_circle", self._palette.success_fg, 19))
        self.lbl_file_count.setText(
            f"✓ {cnt} valid store file(s) detected ({matched}/{rcnt} roster outlets matched; ~$* lock files ignored) — Ready to run."
        )

    def _apply_preset(self, preset_key: str) -> None:
        p = AUDIT_PRESETS.get(preset_key, AUDIT_PRESETS["standard"])
        self.spin_tolerance.setValue(float(p["rounding_tolerance"]))
        self.spin_price_dev.setValue(float(p["price_deviation_pct"]) * 100.0)
        self.spin_max_qty.setValue(int(p["max_single_line_qty"]))
        self.spin_qty_mult.setValue(float(p["qty_outlier_multiplier"]))
        self.spin_tier4_rolling.setValue(int(p["tier4_rolling_weeks"]))
        self.spin_tier4_min.setValue(int(p["tier4_min_samples"]))
        self.spin_tier4_drop.setValue(float(p["tier4_drop_pct"]) * 100.0)
        self.spin_tier4_bottom.setValue(float(p["tier4_bottom_pct"]))
        self.spin_tier4_cv.setValue(float(p["tier4_cv_threshold"]) * 100.0)
        self.spin_tier4_modified_z.setValue(float(p["tier4_outlier_modified_z"]))
        self.spin_tier4_iqr.setValue(float(p["tier4_iqr_multiplier"]))
        self.spin_tier4_concentration.setValue(float(p["tier4_concentration_change_pct"]) * 100.0)
        self.spin_tier4_peer.setValue(int(p["tier4_min_peer_samples"]))
        for rid, sev in p["rule_severities"].items():
            if rid in self.rule_switches:
                self.rule_switches[rid].set_severity(str(sev), emit=False)
        if preset_key == "standard":
            self.sw_watchlist.setChecked(False)
            self.txt_watch_stores.clear()
            self.txt_watch_skus.clear()
            self.spin_max_disc_pct.setValue(0.0)
            self.spin_high_val.setValue(0.0)
            self.sel_watchlist_sev.set_severity("HIGHLIGHT", emit=False)
        self._refresh_readiness_banner()
        self.toast.show_toast(f"Applied preset: {p['label']}", tone="info", palette=self._palette)

    def _current_watchlist_config(self) -> CustomWatchlistConfig:
        wl_sev = self.sel_watchlist_sev.severity()
        enabled = bool(self.sw_watchlist.isChecked() and wl_sev != "OFF")
        return CustomWatchlistConfig(
            enabled=enabled,
            severity=wl_sev if wl_sev != "OFF" else "HIGHLIGHT",
            watch_stores=parse_code_list(self.txt_watch_stores.text()),
            watch_skus=parse_code_list(self.txt_watch_skus.text()),
            max_discount_pct=round(float(self.spin_max_disc_pct.value()) / 100.0, 4),
            high_value_threshold=round(float(self.spin_high_val.value()), 2),
        )

    def _save_policy_json(self) -> None:
        p_start = self.date_start.date().toPython()
        p_end = self.date_end.date().toPython()
        cfg = self._assemble_config(p_start, p_end)
        chosen, _ = QFileDialog.getSaveFileName(
            self,
            "Save Audit Policy Profile",
            str(Path.cwd() / "config" / "custom_audit_policy.json"),
            "JSON Policy (*.json)",
        )
        if chosen:
            Path(chosen).write_text(json.dumps(cfg.to_policy_dict(), indent=2), encoding="utf-8")
            self.toast.show_toast(f"Saved audit policy to {Path(chosen).name}", tone="success", palette=self._palette)

    def _load_policy_json(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            "Load Audit Policy Profile",
            str(Path.cwd() / "config"),
            "JSON Policy (*.json)",
        )
        if not chosen:
            return
        try:
            data = json.loads(Path(chosen).read_text(encoding="utf-8"))
            tmp = ValidationConfig(date.today(), date.today())
            tmp.apply_policy_dict(data)
            self.spin_tolerance.setValue(tmp.rounding_tolerance)
            self.spin_price_dev.setValue(tmp.price_deviation_pct * 100.0)
            self.spin_max_qty.setValue(tmp.max_single_line_qty)
            self.spin_qty_mult.setValue(tmp.qty_outlier_multiplier)
            self.spin_tier4_rolling.setValue(tmp.tier4_rolling_weeks)
            self.spin_tier4_min.setValue(tmp.tier4_min_samples)
            self.spin_tier4_drop.setValue(tmp.tier4_drop_pct * 100.0)
            self.spin_tier4_bottom.setValue(tmp.tier4_bottom_pct)
            self.spin_tier4_cv.setValue(tmp.tier4_cv_threshold * 100.0)
            self.spin_tier4_modified_z.setValue(tmp.tier4_outlier_modified_z)
            self.spin_tier4_iqr.setValue(tmp.tier4_iqr_multiplier)
            self.spin_tier4_concentration.setValue(tmp.tier4_concentration_change_pct * 100.0)
            self.spin_tier4_peer.setValue(tmp.tier4_min_peer_samples)
            for rid, sev in tmp.rule_severities.items():
                if rid in self.rule_switches:
                    self.rule_switches[rid].set_severity(sev, emit=False)
            wl = tmp.watchlist
            self.txt_watch_stores.setText(", ".join(wl.watch_stores))
            self.txt_watch_skus.setText(", ".join(wl.watch_skus))
            self.spin_max_disc_pct.setValue(wl.max_discount_pct * 100.0)
            self.spin_high_val.setValue(wl.high_value_threshold)
            self.sel_watchlist_sev.set_severity(wl.severity, emit=False)
            self.sw_watchlist.setChecked(wl.enabled)
            self._refresh_readiness_banner()
            self.toast.show_toast(f"Loaded policy '{Path(chosen).name}'", tone="success", palette=self._palette)
        except Exception as exc:
            self.toast.show_toast(f"Invalid policy JSON: {exc}", tone="danger", palette=self._palette)

    def _browse_roster(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            "Select Master Store Roster CSV",
            str(get_resource_path("config")),
            "CSV Files (*.csv)",
        )
        if chosen:
            self._custom_roster_path = Path(chosen)
            self.lbl_roster.setText(f"Master Roster: {self._custom_roster_path.name}")
            self.btn_reset_roster.setVisible(True)
            self._schedule_folder_scan(auto_detect_dates=False)

    def _reset_roster(self) -> None:
        self._custom_roster_path = None
        self.lbl_roster.setText("Master Roster: Default 60 Outlets (S001–S060)")
        self.btn_reset_roster.setVisible(False)
        self._schedule_folder_scan(auto_detect_dates=False)

    def _open_sample_dialog(self) -> None:
        dlg = SampleDatasetDialog(self._palette, self)
        dlg.datasetSelected.connect(lambda p: self.input_card.set_path(p, emit=True))
        dlg.exec()

    # =========================================================================
    # Pipeline Execution & Cooperative Cancellation
    # =========================================================================
    def _assemble_config(self, p_start: date, p_end: date) -> ValidationConfig:
        sevs = {rid: sel.severity() for rid, sel in self.rule_switches.items()}
        enabled = {rid: (s != "OFF") for rid, s in sevs.items()}
        return ValidationConfig(
            period_start=p_start,
            period_end=p_end,
            rounding_tolerance=round(float(self.spin_tolerance.value()), 4),
            price_deviation_pct=round(float(self.spin_price_dev.value()) / 100.0, 4),
            max_single_line_qty=int(self.spin_max_qty.value()),
            qty_outlier_multiplier=round(float(self.spin_qty_mult.value()), 2),
            tier4_rolling_weeks=int(self.spin_tier4_rolling.value()),
            tier4_min_samples=int(self.spin_tier4_min.value()),
            tier4_drop_pct=round(float(self.spin_tier4_drop.value()) / 100.0, 4),
            tier4_bottom_pct=round(float(self.spin_tier4_bottom.value()), 2),
            tier4_cv_threshold=round(float(self.spin_tier4_cv.value()) / 100.0, 4),
            tier4_outlier_modified_z=round(float(self.spin_tier4_modified_z.value()), 2),
            tier4_iqr_multiplier=round(float(self.spin_tier4_iqr.value()), 2),
            tier4_concentration_change_pct=round(float(self.spin_tier4_concentration.value()) / 100.0, 4),
            tier4_min_peer_samples=int(self.spin_tier4_peer.value()),
            enabled_rules=enabled,
            rule_severities=sevs,
            watchlist=self._current_watchlist_config(),
            roster_path=self._custom_roster_path,
        )

    def _build_validated_config(self) -> tuple[Path, Path, ValidationConfig] | None:
        in_str = self.input_card.path()
        if not in_str or not Path(in_str).is_dir():
            self.switch_view(0)
            self.toast.show_toast("Please select a valid directory containing store Excel/CSV files.", tone="danger", palette=self._palette)
            return None

        out_str = self.output_card.path()
        if not out_str:
            self.switch_view(0)
            self.toast.show_toast("Please select an output destination folder.", tone="danger", palette=self._palette)
            return None

        p_start = self.date_start.date().toPython()
        p_end = self.date_end.date().toPython()
        if p_end < p_start:
            self.switch_view(0)
            self.toast.show_toast("End Date must be on or after Start Date.", tone="danger", palette=self._palette)
            return None

        return Path(in_str), Path(out_str), self._assemble_config(p_start, p_end)

    def _start_or_cancel_run(self) -> None:
        if self._is_running:
            self._request_cancel()
            return

        validated = self._build_validated_config()
        if validated is None:
            return
        in_dir, out_dir, cfg = validated
        self._last_config = cfg

        self._is_running = True
        self._cancel_event.clear()
        self.stepper.start_run()

        self.btn_header_run.setText("Stop Audit")
        self.btn_header_run.setProperty("variant", "danger")
        self.btn_header_run.setIcon(svg_icon("stop", self._palette.danger_fg, 15))
        self.btn_header_run.style().unpolish(self.btn_header_run)
        self.btn_header_run.style().polish(self.btn_header_run)

        self._append_log("=" * 72)
        self._append_log(
            f"Starting audit | Period: {cfg.period_start}..{cfg.period_end} | "
            f"Tolerance: +/-${cfg.rounding_tolerance:.2f} | Price Band: +/-{cfg.price_deviation_pct * 100:.0f}% | "
            f"Watchlist Active: {cfg.watchlist.has_active_conditions()}"
        )

        self._run_worker = PipelineRunWorker(in_dir, out_dir, cfg, self._cancel_event, self)
        self._run_worker.progressUpdated.connect(self._on_worker_progress)
        self._run_worker.completed.connect(self._on_pipeline_complete)
        self._run_worker.cancelled.connect(self._on_pipeline_cancelled)
        self._run_worker.failed.connect(self._on_pipeline_failed)
        self._run_worker.start()

    def _request_cancel(self) -> None:
        if self._is_running:
            self._cancel_event.set()
            self.stepper.lbl_status.setText("Stopping cleanly at current workbook boundary...")
            self.btn_header_run.setEnabled(False)

    def _restore_run_buttons(self) -> None:
        self._is_running = False
        self.btn_header_run.setEnabled(True)
        self.btn_header_run.setText("Run Audit && Export")
        self.btn_header_run.setProperty("variant", "primary")
        self.btn_header_run.setIcon(svg_icon("play", "#FFFFFF", 15))
        self.btn_header_run.style().unpolish(self.btn_header_run)
        self.btn_header_run.style().polish(self.btn_header_run)

    def _on_worker_progress(self, stage: str, pct: int, msg: str) -> None:
        self.stepper.update_stage(stage, pct, msg)
        self._append_log(f"[{pct:3d}%] {msg}")

    def _on_pipeline_cancelled(self) -> None:
        self._restore_run_buttons()
        self.stepper.finish_run(0.0, success=False, message="Audit run cancelled cleanly — no partial files written.")
        self._append_log("Run cancelled by user.")
        self.toast.show_toast("Audit run cancelled.", tone="warning", palette=self._palette)

    def _on_pipeline_failed(self, err_msg: str) -> None:
        self._restore_run_buttons()
        self.stepper.finish_run(0.0, success=False, message=f"Audit failed: {err_msg}")
        self._append_log(f"[ERROR] {err_msg}")
        self.toast.show_toast(f"Run failed: {err_msg}", tone="danger", palette=self._palette, duration_ms=5000)

    def _on_pipeline_complete(self, res: PipelineResult) -> None:
        self._restore_run_buttons()
        self._last_result = res
        if self._last_config is None:
            self._last_config = self._assemble_config(
                self.date_start.date().toPython(),
                self.date_end.date().toPython(),
            )
        k = res.kpis
        elapsed = float(k.get("elapsed_sec", 0.0))

        self.stepper.finish_run(
            elapsed,
            success=True,
            message=f"Completed in {elapsed:.2f}s — {k['total_rows']:,} rows consolidated, {k['total_anomalies']} findings isolated.",
        )
        self.overview_empty_card.setVisible(False)

        anom_total = int(k["total_anomalies"])
        hl_cnt = int(k.get("highlight_count", 0))
        self.nav_buttons[2].setText(f"  Anomaly Triage  ({anom_total})")
        self.nav_buttons[3].setText(f"  Stores && Ledger  ({k['stores_submitted']}/{k['stores_expected']})")

        self.card_gross.animate_to(
            float(k["gross_sales"]),
            lambda v: f"${v:,.2f}",
            f"{k['stores_submitted']} / {k['stores_expected']} stores reporting",
            tone="info",
        )
        variance = float(k.get("disputed_variance", k["gross_sales"] - k["clean_sales"]))
        self.card_clean.animate_to(
            float(k["clean_sales"]),
            lambda v: f"${v:,.2f}",
            f"Variance: ${variance:+,.2f} isolated",
            tone="success",
        )
        self.card_orders.animate_to(
            float(k["clean_orders"]),
            lambda v: f"{int(round(v)):,}",
            f"of {k['total_rows']:,} rows • {k['clean_units']:,} units",
            tone="neutral",
        )
        self.card_atv.animate_to(
            float(k["atv"]),
            lambda v: f"${v:,.2f}",
            f"Processed in {elapsed:.2f}s (SLA <= 15s)",
            tone="success" if elapsed <= 15.0 else "warning",
        )
        health_tone = "success" if k["health_score_pct"] >= 99.0 else ("warning" if k["health_score_pct"] >= 95.0 else "danger")
        self.card_health.animate_to(
            float(k["health_score_pct"]),
            lambda v: f"{v:.2f}%",
            f"{k['stores_with_anomalies']} outlet(s) with findings",
            tone=health_tone,
        )

        if hl_cnt > 0:
            anom_tone = "highlight"
            anom_sub = f"★ {hl_cnt} Highlight • {k['error_count']} Err • {k['warning_count']} Warn"
        elif k["error_count"] > 0:
            anom_tone = "danger"
            anom_sub = f"{k['error_count']} Errors • {k['warning_count']} Warnings"
        elif k["warning_count"] > 0:
            anom_tone = "warning"
            anom_sub = f"0 Errors • {k['warning_count']} Warnings"
        else:
            anom_tone = "success"
            anom_sub = "Zero anomalies detected"

        self.card_anomalies.animate_to(
            float(anom_total),
            lambda v: f"{int(round(v)):,}",
            anom_sub,
            tone=anom_tone,
        )

        an = res.analytics or {}
        store_ranking = an.get("store_ranking", [])
        self.pareto_chart.set_data(store_ranking)
        self.daily_cat_chart.set_data(an.get("day_of_week", []), an.get("categories", []))

        for key, fpath in res.output_files.items():
            if key in self._deliv_meta_labels:
                self._deliv_meta_labels[key].setText(f"{fpath.name}  •  {_human_filesize(fpath)}")
                self._deliv_buttons[key].setEnabled(True)
            self._append_log(f"  -> Exported [{key}]: {fpath}")

        self._populate_triage_view(res.anomalies_df, an.get("rule_counts", {}))

        if store_ranking:
            self.store_matrix_model.set_dataframe(pd.DataFrame(store_ranking))
            self.store_matrix_table.resizeColumnsToContents()
            self.store_matrix_table.setColumnWidth(4, 110)  # Risk_Tier
            self.store_matrix_table.setColumnWidth(5, 130)  # Status
        self.ledger_model.set_dataframe(res.master_df)
        self.lbl_ledger_count.setText(
            f"Showing {len(res.master_df):,} consolidated transaction rows (Virtualized 60fps table)."
        )

        self.switch_view(1)
        if k.get("versioned_fallback_used"):
            self.toast.show_toast(
                "Previous report was open in Office — saved cleanly to versioned filename!",
                tone="warning",
                palette=self._palette,
                duration_ms=4800,
            )
        else:
            self.toast.show_toast(
                f"Audit complete in {elapsed:.2f}s — 3 executive deliverables ready.",
                tone="success",
                palette=self._palette,
            )

    # =========================================================================
    # Anomaly Triage, Sign-Off Disposition & Per-Store Dispatch Packs
    # =========================================================================
    def _populate_triage_view(self, anom_df: pd.DataFrame, rule_counts: dict[str, int]) -> None:
        total = len(anom_df)
        hls = int((anom_df["Severity"] == "HIGHLIGHT").sum()) if total else 0
        errs = int((anom_df["Severity"] == "ERROR").sum()) if total else 0
        warns = int((anom_df["Severity"] == "WARNING").sum()) if total else 0
        self.btn_sev_all.setText(f"All ({total})")
        self.btn_sev_hl.setText(f"★ Highlighted ({hls})")
        self.btn_sev_err.setText(f"Errors ({errs})")
        self.btn_sev_warn.setText(f"Warnings ({warns})")

        self.cmb_rule_filter.blockSignals(True)
        self.cmb_rule_filter.clear()
        self.cmb_rule_filter.addItem(f"All Rules ({total})", "ALL")
        for rid in ALL_RULE_IDS:
            rname = self._rules_meta.get("rules", {}).get(rid, {}).get("name", rid)
            rc = rule_counts.get(rid, 0)
            self.cmb_rule_filter.addItem(f"{rid}: {rname} ({rc})", rid)
        w1_cnt = rule_counts.get("W1", 0)
        self.cmb_rule_filter.addItem(f"W1: Custom Watchlist & Materiality ({w1_cnt})", "W1")
        self.cmb_rule_filter.blockSignals(False)

        self.cmb_store_filter.blockSignals(True)
        self.cmb_store_filter.clear()
        self.cmb_store_filter.addItem(f"All Flagged Outlets ({anom_df['Store_ID'].nunique() if total else 0})", "ALL")
        if total > 0:
            s_cnts = anom_df.groupby(["Store_ID", "Store_Name"]).size().reset_index(name="Cnt")
            for row in s_cnts.itertuples(index=False):
                self.cmb_store_filter.addItem(f"{row.Store_ID} — {row.Store_Name} ({row.Cnt})", str(row.Store_ID))
        self.cmb_store_filter.blockSignals(False)

        display_cols = [
            "Severity",
            "Triggered_Rules",
            "Store_ID",
            "Store_Name",
            "Impact_Amount",
            "Review_Status",
            "Source_File",
            "Original_Row_Num",
            "Transaction_ID",
            "Diagnostic_Message",
            "Auditor_Note",
            "Recommended_Action",
            "Scope",
            "Source_Sheet",
            "Sale_Date",
            "SKU_Code",
            "Category",
            "Quantity",
            "Unit_Price",
            "Discount",
            "Reported_Sales",
        ]
        ordered = [c for c in display_cols if c in anom_df.columns]
        self.triage_model.set_dataframe(anom_df[ordered] if ordered else anom_df)
        self._apply_anomaly_filters()
        self.triage_table.resizeColumnsToContents()
        if ordered and "Diagnostic_Message" in ordered:
            self.triage_table.setColumnWidth(ordered.index("Diagnostic_Message"), 320)

    def _reset_anomaly_filters(self) -> None:
        self.btn_sev_all.setChecked(True)
        self.cmb_rule_filter.setCurrentIndex(0)
        self.cmb_store_filter.setCurrentIndex(0)
        self.txt_triage_search.clear()
        self._apply_anomaly_filters()

    def _apply_anomaly_filters(self) -> None:
        df = self.triage_model.full_dataframe()
        if df.empty:
            self.triage_model.apply_filtered_view(df)
            self._animate_drawer(False)
            return

        mask = pd.Series(True, index=df.index)
        sev_id = self.sev_group.checkedId()
        if sev_id == 1:
            mask &= df["Severity"] == "HIGHLIGHT"
        elif sev_id == 2:
            mask &= df["Severity"] == "ERROR"
        elif sev_id == 3:
            mask &= df["Severity"] == "WARNING"

        rule_code = self.cmb_rule_filter.currentData()
        if rule_code and rule_code != "ALL":
            mask &= df["Triggered_Rules"].astype(str).str.contains(rf"\b{rule_code}\b", regex=True, na=False)

        store_code = self.cmb_store_filter.currentData()
        if store_code and store_code != "ALL":
            mask &= df["Store_ID"].astype(str) == str(store_code)

        q = self.txt_triage_search.text().strip().lower()
        if q:
            blob = (
                df["Store_ID"].fillna("").astype(str)
                + " "
                + df["Store_Name"].fillna("").astype(str)
                + " "
                + df["Transaction_ID"].fillna("").astype(str)
                + " "
                + df["SKU_Code"].fillna("").astype(str)
                + " "
                + df["Source_File"].fillna("").astype(str)
                + " "
                + df["Diagnostic_Message"].fillna("").astype(str)
                + " "
                + df.get("Auditor_Note", pd.Series("", index=df.index)).fillna("").astype(str)
            ).str.lower()
            mask &= blob.str.contains(q, regex=False, na=False)

        filtered = df.loc[mask].reset_index(drop=True)
        self.triage_model.apply_filtered_view(filtered)
        exposure = float(pd.to_numeric(filtered.get("Impact_Amount", 0.0), errors="coerce").fillna(0.0).sum()) if len(filtered) else 0.0
        self.lbl_triage_hint.setText(
            f"Showing {len(filtered)} of {len(df)} findings (Filtered Exposure: ${exposure:,.2f}) — click any row to inspect & sign off."
        )

    def _on_anomaly_row_selected(self) -> None:
        indexes = self.triage_table.selectionModel().selectedRows()
        if not indexes:
            return
        rec = self.triage_model.row_dict(indexes[0].row())
        if not rec:
            return
        self._selected_anomaly_rec = rec

        sev = str(rec.get("Severity", "ERROR"))
        sev_tone = "highlight" if sev == "HIGHLIGHT" else ("danger" if sev == "ERROR" else "warning")
        self.dr_sev_badge.set_badge(f"★ {sev}" if sev == "HIGHLIGHT" else sev, tone=sev_tone)
        self.dr_rule_badge.set_badge(str(rec.get("Triggered_Rules", "—")), tone="info")
        imp = float(rec.get("Impact_Amount") or 0.0)
        self.dr_impact_badge.set_badge(f"Exposure: ${imp:,.2f}", tone="neutral")

        self.dr_lineage_lbl.setText(
            f"Store      : {rec.get('Store_ID')} ({rec.get('Store_Name')})\n"
            f"Source File: {rec.get('Source_File')}\n"
            f"Worksheet  : {rec.get('Source_Sheet')}   •   Excel Row: {rec.get('Original_Row_Num')}"
        )
        self.dr_diag_lbl.setText(str(rec.get("Diagnostic_Message", "")))
        self.dr_action_lbl.setText(str(rec.get("Recommended_Action", "")))

        raw_lines = [
            f"Transaction_ID : {rec.get('Transaction_ID')}",
            f"Sale_Date      : {rec.get('Sale_Date')}",
            f"SKU_Code       : {rec.get('SKU_Code')} ({rec.get('Category')})",
            f"Quantity       : {rec.get('Quantity')}",
            f"Unit_Price     : {rec.get('Unit_Price')}",
            f"Discount       : {rec.get('Discount')}",
            f"Reported_Sales : {rec.get('Reported_Sales')}",
        ]
        self.dr_raw_box.setPlainText("\n".join(raw_lines))

        rev_st = str(rec.get("Review_Status") or "Pending Review")
        idx_d = self.cmb_disposition.findText(rev_st)
        self.cmb_disposition.setCurrentIndex(max(0, idx_d))
        self.txt_auditor_note.setText(str(rec.get("Auditor_Note") or ""))
        self._animate_drawer(True)

    def _save_selected_disposition(self) -> None:
        if self._last_result is None or not self._selected_anomaly_rec:
            return
        src_f = self._selected_anomaly_rec.get("Source_File")
        orig_r = self._selected_anomaly_rec.get("Original_Row_Num")
        sid = self._selected_anomaly_rec.get("Store_ID")
        new_status = self.cmb_disposition.currentText()
        new_note = self.txt_auditor_note.text().strip()

        for target_df in (self._last_result.anomalies_df, self.triage_model.full_dataframe()):
            if target_df.empty:
                continue
            match_m = (
                (target_df["Store_ID"].astype(str) == str(sid))
                & (target_df["Source_File"].astype(str) == str(src_f))
                & (target_df["Original_Row_Num"].astype(str) == str(orig_r))
            )
            target_df.loc[match_m, "Review_Status"] = new_status
            target_df.loc[match_m, "Auditor_Note"] = new_note

        self._apply_anomaly_filters()

        # Sync updated disposition & note to Anomaly_Audit_List workbook on disk
        audit_path = self._last_result.output_files.get("audit_list")
        if audit_path is not None and self._last_config is not None:
            writable_p, _ = resolve_writable_output_path(audit_path, allow_version_fallback=True)
            input_dir = Path(self.input_card.path()) if self.input_card.path() else None
            master_report_path = self._last_result.output_files.get("master_report")
            generate_anomaly_audit_workbook(
                self._last_result.anomalies_df,
                self._last_config,
                writable_p,
                input_dir=input_dir,
                master_report_path=master_report_path,
            )
            self._last_result.output_files["audit_list"] = writable_p

        self.toast.show_toast(
            f"Saved '{new_status}' sign-off on {sid} Row {orig_r} (raw figures untouched).",
            tone="success",
            palette=self._palette,
        )

    def _export_per_store_dispatches(self) -> None:
        if self._last_result is None or self._last_result.anomalies_df.empty:
            self.toast.show_toast("Run an audit with flagged anomalies first to export store dispatches.", tone="info", palette=self._palette)
            return
        cfg = self._last_config or self._assemble_config(
            self.date_start.date().toPython(),
            self.date_end.date().toPython(),
        )
        base_out = Path(self.output_card.path() or "sample_outputs")
        dispatch_dir = base_out / "store_dispatches"
        created = export_store_dispatch_packs(self._last_result.anomalies_df, cfg, dispatch_dir)
        self._append_log(f"Exported {len(created)} store-isolated dispatch workbooks -> {dispatch_dir}")
        self.toast.show_toast(
            f"Exported {len(created)} store-isolated Excel dispatch pack(s) to {dispatch_dir.name}/",
            tone="success",
            palette=self._palette,
            duration_ms=4200,
        )

    def _open_selected_source_file(self) -> None:
        fname = str(self._selected_anomaly_rec.get("Source_File", ""))
        if not fname or fname == "MISSING_SUBMISSION":
            self.toast.show_toast("No physical store file exists for a missing submission (Rule R9).", tone="warning", palette=self._palette)
            return
        in_dir = Path(self.input_card.path())
        matches = list(in_dir.rglob(fname)) if in_dir.exists() else []
        if matches and open_path_in_os(matches[0]):
            return
        self.toast.show_toast(f"Could not locate '{fname}' in input folder.", tone="warning", palette=self._palette)

    def _copy_filtered_correction_memo(self) -> None:
        if self._last_result is None:
            self.toast.show_toast("Run an audit first to generate store correction requests.", tone="info", palette=self._palette)
            return
        view_df = self.triage_model.view_dataframe()
        sid = self.cmb_store_filter.currentData()
        memo = format_store_correction_request(
            view_df,
            self.date_start.date().toPython(),
            self.date_end.date().toPython(),
            store_id=sid if sid != "ALL" else None,
        )
        QGuiApplication.clipboard().setText(memo)
        scope_lbl = f"Store {sid}" if sid and sid != "ALL" else f"{len(view_df)} filtered findings"
        self.toast.show_toast(f"Copied correction request ({scope_lbl}) to clipboard!", tone="success", palette=self._palette)

    def _copy_selected_store_memo(self) -> None:
        if self._last_result is None or not self._selected_anomaly_rec:
            return
        sid = str(self._selected_anomaly_rec.get("Store_ID", ""))
        memo = format_store_correction_request(
            self._last_result.anomalies_df,
            self.date_start.date().toPython(),
            self.date_end.date().toPython(),
            store_id=sid,
        )
        QGuiApplication.clipboard().setText(memo)
        self.toast.show_toast(f"Copied full correction email for {sid} to clipboard!", tone="success", palette=self._palette)

    def _jump_to_store_triage(self, store_id: str) -> None:
        self.switch_view(2)
        idx = self.cmb_store_filter.findData(store_id)
        if idx >= 0:
            self.cmb_store_filter.setCurrentIndex(idx)
        else:
            self._reset_anomaly_filters()
            self.toast.show_toast(f"Outlet {store_id} passed audit with 0 flagged anomalies!", tone="success", palette=self._palette)

    def _jump_to_ledger(self) -> None:
        self.switch_view(3)
        self.btn_tab_ledger.setChecked(True)
        self._switch_stores_subtab(1)

    def _switch_stores_subtab(self, idx: int) -> None:
        self.sub_stack.setCurrentIndex(idx)
        self.cmb_ledger_status.setVisible(idx == 1)
        self.txt_matrix_search.setVisible(idx in (0, 1))
        self._on_stores_search_changed()

    def _on_store_matrix_double_clicked(self, index: Any) -> None:
        rec = self.store_matrix_model.row_dict(index.row())
        if rec and rec.get("Store_ID"):
            self._jump_to_store_triage(str(rec["Store_ID"]))

    def _on_stores_search_changed(self) -> None:
        sub_idx = self.sub_stack.currentIndex()
        if sub_idx == 0:
            df = self.store_matrix_model.full_dataframe()
            if df.empty:
                return
            q = self.txt_matrix_search.text().strip().lower()
            if not q:
                self.store_matrix_model.apply_filtered_view(df)
                return
            blob = (
                df["Store_ID"].astype(str)
                + " "
                + df["Store_Name"].astype(str)
                + " "
                + df["Region"].astype(str)
                + " "
                + df["Risk_Tier"].astype(str)
                + " "
                + df["Status"].astype(str)
            ).str.lower()
            self.store_matrix_model.apply_filtered_view(df.loc[blob.str.contains(q, regex=False, na=False)].reset_index(drop=True))
        elif sub_idx == 1:
            self._filter_master_ledger()

    def _filter_master_ledger(self) -> None:
        df = self.ledger_model.full_dataframe()
        if df.empty:
            return
        mask = pd.Series(True, index=df.index)
        st_choice = self.cmb_ledger_status.currentIndex()
        if st_choice == 1:
            mask &= df["Validation_Status"] == "PASS"
        elif st_choice == 2:
            mask &= df["Validation_Status"] == "HIGHLIGHT"
        elif st_choice == 3:
            mask &= df["Validation_Status"] == "ERROR"
        elif st_choice == 4:
            mask &= df["Validation_Status"] == "WARNING"

        q = self.txt_matrix_search.text().strip().lower()
        if q:
            blob = (
                df["Transaction_ID"].fillna("").astype(str)
                + " "
                + df["Store_ID"].fillna("").astype(str)
                + " "
                + df["SKU_Code"].fillna("").astype(str)
                + " "
                + df["Source_File"].fillna("").astype(str)
            ).str.lower()
            mask &= blob.str.contains(q, regex=False, na=False)

        sub = df.loc[mask].reset_index(drop=True)
        self.ledger_model.apply_filtered_view(sub)
        self.lbl_ledger_count.setText(f"Showing {len(sub):,} of {len(df):,} consolidated rows (Virtualized 60fps table).")

    # =========================================================================
    # Deliverables & Logging Helpers
    # =========================================================================
    def _append_log(self, msg: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        self.txt_log.appendPlainText(f"[{ts}] {msg}")

    def _copy_audit_log(self) -> None:
        QGuiApplication.clipboard().setText(self.txt_log.toPlainText())
        self.toast.show_toast("Copied execution audit log to clipboard.", tone="info", palette=self._palette)

    def _open_output_folder(self) -> None:
        if self._last_result:
            first = next(iter(self._last_result.output_files.values()))
            if open_path_in_os(first.parent):
                return
        out_str = self.output_card.path()
        if out_str and open_path_in_os(Path(out_str)):
            return
        self.toast.show_toast("Output folder does not exist yet — run an audit first.", tone="warning", palette=self._palette)

    def _open_deliverable(self, key: str) -> None:
        if self._last_result and key in self._last_result.output_files:
            fpath = self._last_result.output_files[key]
            if open_path_in_os(fpath):
                return
        self.toast.show_toast("Deliverable file not found on disk.", tone="warning", palette=self._palette)

    def resizeEvent(self, event: Any) -> None:
        super().resizeEvent(event)
        if self.toast.isVisible():
            self.toast.move(max(20, self.width() - self.toast.width() - 24), 72)

    def closeEvent(self, event: Any) -> None:
        if self._is_running:
            self._cancel_event.set()
            if self._run_worker is not None:
                self._run_worker.wait(1500)
        super().closeEvent(event)


def get_or_create_qapp() -> QApplication:
    """Return existing QApplication singleton or initialize High-DPI aware Qt application."""
    app = QApplication.instance()
    if app is None:
        QApplication.setHighDpiScaleFactorRoundingPolicy(
            Qt.HighDpiScaleFactorRoundingPolicy.PassThrough
        )
        app = QApplication(sys.argv or ["SalesConsolidator"])
        app.setApplicationName("Sales Audit Studio")
        app.setFont(ui_font(10))
    return app  # type: ignore[return-value]


def launch_gui(
    initial_input_dir: Path | None = None,
    initial_output_dir: Path | None = None,
) -> None:
    """Instantiate and run the PySide6 executive workbench event loop."""
    app = get_or_create_qapp()
    win = SalesConsolidatorApp(
        initial_input_dir=initial_input_dir,
        initial_output_dir=initial_output_dir,
    )
    win.show()
    app.exec()
