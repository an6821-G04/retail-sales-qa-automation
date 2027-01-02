"""Reusable 60fps-Animated, Viewport-Locked & Virtualized Qt 6 Components."""

from __future__ import annotations

import time
from pathlib import Path
from typing import Any, Callable

import pandas as pd
from PySide6.QtCore import (
    QAbstractTableModel,
    QEasingCurve,
    QModelIndex,
    QPoint,
    QPropertyAnimation,
    QRectF,
    QSize,
    Qt,
    QTimer,
    QVariantAnimation,
    Signal,
)
from PySide6.QtGui import (
    QBrush,
    QColor,
    QCursor,
    QDragEnterEvent,
    QDropEvent,
    QFont,
    QFontMetrics,
    QLinearGradient,
    QMouseEvent,
    QPainter,
    QPainterPath,
    QPen,
    QResizeEvent,
    QShowEvent,
)
from PySide6.QtWidgets import (
    QAbstractButton,
    QComboBox,
    QFileDialog,
    QFrame,
    QGraphicsDropShadowEffect,
    QGraphicsOpacityEffect,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QToolTip,
    QVBoxLayout,
    QWidget,
)

from src.gui.theme import LIGHT_PALETTE, ThemePalette, mono_font, svg_icon, svg_pixmap, ui_font


def apply_card_shadow(widget: QWidget, alpha: int = 16, blur: int = 20, y_offset: int = 3) -> None:
    """Attach a soft executive elevation drop-shadow to a card frame."""
    shadow = QGraphicsDropShadowEffect(widget)
    shadow.setBlurRadius(blur)
    shadow.setOffset(0, y_offset)
    shadow.setColor(QColor(15, 23, 42, alpha))
    widget.setGraphicsEffect(shadow)


class ViewportLockedScrollArea(QScrollArea):
    """
    Vertical-only QScrollArea that strictly locks its inner content widget width
    to viewport().width(), making horizontal overflow or column pushing impossible.
    """

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWidgetResizable(True)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)

    def setWidget(self, widget: QWidget) -> None:
        super().setWidget(widget)
        self._clamp_content_width()

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._clamp_content_width()

    def showEvent(self, event: QShowEvent) -> None:
        super().showEvent(event)
        self._clamp_content_width()

    def _clamp_content_width(self) -> None:
        inner = self.widget()
        if inner is not None:
            vw = self.viewport().width()
            if vw > 50:
                inner.setMinimumWidth(vw)
                inner.setMaximumWidth(vw)


class ElidedLabel(QLabel):
    """
    Single-line QLabel whose horizontal sizePolicy is Ignored (minimumWidth = 0)
    and automatically truncates overflowing text with clean ellipsis + hover tooltip.
    Guarantees dynamic filenames/status strings never alter parent layout width.
    """

    def __init__(
        self,
        text: str = "",
        elide_mode: Qt.TextElideMode = Qt.TextElideMode.ElideRight,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__("", parent)
        self._full_text = text
        self._elide_mode = elide_mode
        self.setMinimumWidth(0)
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.setText(text)

    def setText(self, text: str) -> None:  # type: ignore[override]
        self._full_text = str(text)
        self.setToolTip(self._full_text if len(self._full_text) > 24 else "")
        self._update_elided()

    def fullText(self) -> str:
        return self._full_text

    def text(self) -> str:  # type: ignore[override]
        return self._full_text

    def resizeEvent(self, event: QResizeEvent) -> None:
        super().resizeEvent(event)
        self._update_elided()

    def _update_elided(self) -> None:
        avail = self.width()
        if avail <= 12:
            super().setText(self._full_text)
            return
        fm = QFontMetrics(self.font())
        elided = fm.elidedText(self._full_text, self._elide_mode, max(12, avail - 4))
        super().setText(elided)


class StatusBadge(QLabel):
    """Compact semantic pill badge (highlight, success, warning, danger, info, neutral)."""

    def __init__(
        self,
        text: str = "",
        tone: str = "neutral",
        palette: ThemePalette = LIGHT_PALETTE,
        compact: bool = False,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(text, parent)
        self._tone = tone
        self._palette = palette
        self._compact = compact
        self.setFont(ui_font(8 if compact else 9, QFont.Weight.DemiBold))
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._refresh_style()

    def set_badge(self, text: str, tone: str | None = None) -> None:
        self.setText(text)
        if tone is not None:
            self._tone = tone
        self._refresh_style()

    def set_palette(self, palette: ThemePalette) -> None:
        self._palette = palette
        self._refresh_style()

    def _refresh_style(self) -> None:
        p = self._palette
        tones = {
            "highlight": (p.highlight_fg, p.highlight_bg, p.highlight_border),
            "success": (p.success_fg, p.success_bg, p.success_border),
            "warning": (p.warning_fg, p.warning_bg, p.warning_border),
            "danger": (p.danger_fg, p.danger_bg, p.danger_border),
            "info": (p.accent_soft_fg, p.accent_soft_bg, p.border_focus),
            "neutral": (p.text_secondary, p.bg_surface_alt, p.border_subtle),
        }
        fg, bg, bd = tones.get(self._tone, tones["neutral"])
        pad = "2px 6px" if self._compact else "2px 9px"
        self.setStyleSheet(
            f"QLabel {{ color: {fg}; background-color: {bg}; border: 1px solid {bd}; "
            f"border-radius: 10px; padding: {pad}; font-weight: 600; }}"
        )


class RuleSeveritySelector(QComboBox):
    """
    Compact, fixed-width 4-level Rule Escalation & Severity selector:
      - HIGHLIGHT (★ Escalated spotlight)
      - ERROR     (● Hard validation error)
      - WARNING   (▲ Statistical / commercial advisory)
      - OFF       (○ Ignored / disabled)
    Exposes .isChecked() / .setChecked() shims for backwards compatibility.
    """

    severityChanged = Signal(str)

    _ITEMS: tuple[tuple[str, str], ...] = (
        ("★ Highlight", "HIGHLIGHT"),
        ("● Error", "ERROR"),
        ("▲ Warning", "WARNING"),
        ("○ Ignored", "OFF"),
    )

    def __init__(
        self,
        default_severity: str = "ERROR",
        palette: ThemePalette = LIGHT_PALETTE,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._default_sev = default_severity.upper() if default_severity.upper() != "OFF" else "ERROR"
        self._palette = palette
        self.setFixedWidth(116)
        self.setFixedHeight(28)
        self.setCursor(Qt.CursorShape.PointingHandCursor)

        for label, code in self._ITEMS:
            self.addItem(label, code)

        self.set_severity(default_severity, emit=False)
        self.currentIndexChanged.connect(self._on_idx_changed)

    def _on_idx_changed(self, _idx: int) -> None:
        self._refresh_visual_tone()
        self.severityChanged.emit(self.severity())

    def severity(self) -> str:
        val = self.currentData()
        return str(val) if val else "ERROR"

    def set_severity(self, sev: str, emit: bool = True) -> None:
        code = str(sev).strip().upper()
        idx = self.findData(code)
        if idx < 0:
            idx = self.findData(self._default_sev)
        if not emit:
            self.blockSignals(True)
        self.setCurrentIndex(max(0, idx))
        if not emit:
            self.blockSignals(False)
        self._refresh_visual_tone()

    def isChecked(self) -> bool:
        return self.severity() != "OFF"

    def setChecked(self, enabled: bool) -> None:
        if enabled and self.severity() == "OFF":
            self.set_severity(self._default_sev)
        elif not enabled:
            self.set_severity("OFF")

    def set_palette(self, palette: ThemePalette) -> None:
        self._palette = palette
        self._refresh_visual_tone()

    def _refresh_visual_tone(self) -> None:
        p = self._palette
        sev = self.severity()
        tones = {
            "HIGHLIGHT": (p.highlight_fg, p.highlight_bg, p.highlight_border),
            "ERROR": (p.danger_fg, p.danger_bg, p.danger_border),
            "WARNING": (p.warning_fg, p.warning_bg, p.warning_border),
            "OFF": (p.text_muted, p.bg_surface_alt, p.border_subtle),
        }
        fg, bg, bd = tones.get(sev, tones["ERROR"])
        self.setStyleSheet(
            f"QComboBox {{ color: {fg}; background-color: {bg}; border: 1px solid {bd}; "
            f"border-radius: 7px; padding: 2px 8px; font-size: 11.5px; font-weight: 700; min-height: 22px; }}"
            f"QComboBox::drop-down {{ border: none; width: 18px; }}"
            f"QComboBox QAbstractItemView {{ background-color: {p.bg_surface}; color: {p.text_primary}; "
            f"selection-background-color: {p.accent_soft_bg}; selection-color: {p.text_primary}; }}"
        )


class AnimatedToggleSwitch(QAbstractButton):
    """Smooth 60fps pill toggle switch with OutCubic knob animation."""

    def __init__(self, checked: bool = True, palette: ThemePalette = LIGHT_PALETTE, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setCheckable(True)
        self.setChecked(checked)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFixedSize(40, 22)
        self._palette = palette
        self._knob_pos = 1.0 if checked else 0.0

        self._anim = QVariantAnimation(self)
        self._anim.setDuration(150)
        self._anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._anim.valueChanged.connect(self._on_anim_step)
        self.toggled.connect(self._start_anim)

    def set_palette(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.update()

    def sizeHint(self) -> QSize:
        return QSize(40, 22)

    def _start_anim(self, is_checked: bool) -> None:
        self._anim.stop()
        self._anim.setStartValue(self._knob_pos)
        self._anim.setEndValue(1.0 if is_checked else 0.0)
        self._anim.start()

    def _on_anim_step(self, val: Any) -> None:
        self._knob_pos = float(val)
        self.update()

    def hitButton(self, pos: QPoint) -> bool:
        return self.contentsRect().contains(pos)

    def paintEvent(self, _event: Any) -> None:
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        off_color = QColor(self._palette.border_strong)
        on_color = QColor(self._palette.accent_primary)
        if not self.isEnabled():
            track_color = QColor(self._palette.border_subtle)
        else:
            r = int(off_color.red() + (on_color.red() - off_color.red()) * self._knob_pos)
            g = int(off_color.green() + (on_color.green() - off_color.green()) * self._knob_pos)
            b = int(off_color.blue() + (on_color.blue() - off_color.blue()) * self._knob_pos)
            track_color = QColor(r, g, b)

        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QBrush(track_color))
        painter.drawRoundedRect(QRectF(0, 0, self.width(), self.height()), 11.0, 11.0)

        knob_d = 16.0
        x = 3.0 + self._knob_pos * (self.width() - knob_d - 6.0)
        painter.setBrush(QBrush(QColor("#FFFFFF")))
        painter.drawEllipse(QRectF(x, 3.0, knob_d, knob_d))
        painter.end()


class AnimatedKpiCard(QFrame):
    """Executive KPI card with 60fps value count-up animation and optional click navigation."""

    clicked = Signal()

    def __init__(
        self,
        title: str,
        icon_name: str,
        initial_text: str,
        subtitle: str,
        clickable: bool = False,
        palette: ThemePalette = LIGHT_PALETTE,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setProperty("card", "true")
        self.setMinimumWidth(0)
        self._palette = palette
        self._icon_name = icon_name
        self._accent_color = palette.accent_primary
        self._last_tone = "neutral"
        self._clickable = clickable
        self._fmt_fn: Callable[[float], str] | None = None
        self._current_num = 0.0

        if clickable:
            self.setCursor(Qt.CursorShape.PointingHandCursor)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(6)

        top = QHBoxLayout()
        top.setSpacing(8)
        self.lbl_title = QLabel(title.upper())
        self.lbl_title.setProperty("role", "eyebrow")
        self.lbl_title.setFont(ui_font(8, QFont.Weight.Bold))
        top.addWidget(self.lbl_title)
        top.addStretch()

        self.lbl_icon = QLabel()
        self.lbl_icon.setFixedSize(22, 22)
        self.lbl_icon.setAlignment(Qt.AlignmentFlag.AlignCenter)
        top.addWidget(self.lbl_icon)
        layout.addLayout(top)

        self.lbl_value = QLabel(initial_text)
        self.lbl_value.setFont(ui_font(19, QFont.Weight.Bold))
        layout.addWidget(self.lbl_value)

        self.badge = StatusBadge(subtitle, tone="neutral", palette=palette)
        self.badge.setSizePolicy(QSizePolicy.Policy.Maximum, QSizePolicy.Policy.Fixed)
        layout.addWidget(self.badge)

        self._anim = QVariantAnimation(self)
        self._anim.setDuration(420)
        self._anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._anim.valueChanged.connect(self._on_anim_tick)

        self._refresh_visuals()
        apply_card_shadow(self, alpha=14, blur=18, y_offset=2)

    def set_palette(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.badge.set_palette(palette)
        self._apply_tone_colors(self._last_tone)
        self._refresh_visuals()

    def _apply_tone_colors(self, tone: str) -> None:
        self._last_tone = tone
        tones_fg = {
            "highlight": self._palette.highlight_fg,
            "success": self._palette.success_fg,
            "warning": self._palette.warning_fg,
            "danger": self._palette.danger_fg,
            "info": self._palette.accent_primary,
            "neutral": self._palette.accent_primary,
        }
        self._accent_color = tones_fg.get(tone, self._palette.accent_primary)
        val_fg = (
            self._accent_color
            if tone in ("highlight", "danger", "warning", "success")
            else self._palette.text_primary
        )
        self.lbl_value.setStyleSheet(f"color: {val_fg};")

    def _refresh_visuals(self) -> None:
        self.lbl_icon.setPixmap(svg_pixmap(self._icon_name, self._accent_color, 18))

    def animate_to(
        self,
        target: float,
        formatter: Callable[[float], str],
        subtitle: str,
        tone: str = "neutral",
    ) -> None:
        self._fmt_fn = formatter
        self._apply_tone_colors(tone)
        self.badge.set_badge(subtitle, tone=tone)
        self._refresh_visuals()

        self._anim.stop()
        self._anim.setStartValue(self._current_num)
        self._anim.setEndValue(float(target))
        self._anim.start()
        self.lbl_value.setText(formatter(float(target)))

    def _on_anim_tick(self, value: Any) -> None:
        self._current_num = float(value)
        if self._fmt_fn is not None:
            self.lbl_value.setText(self._fmt_fn(self._current_num))

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if self._clickable and event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit()
        super().mouseReleaseEvent(event)


class DropFolderCard(QFrame):
    """Drag-and-drop directory input card with live diagnostic badge and Browse button."""

    pathChanged = Signal(str)

    def __init__(
        self,
        title: str,
        hint: str,
        placeholder: str,
        initial_path: str = "",
        palette: ThemePalette = LIGHT_PALETTE,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setProperty("card", "dropzone")
        self.setAcceptDrops(True)
        self.setMinimumWidth(0)
        self._palette = palette

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(7)

        hdr = QHBoxLayout()
        hdr.setSpacing(8)
        lbl_t = QLabel(title)
        lbl_t.setFont(ui_font(10, QFont.Weight.Bold))
        hdr.addWidget(lbl_t)
        hdr.addStretch()
        self.status_badge = StatusBadge("Awaiting folder", tone="neutral", palette=palette, compact=True)
        hdr.addWidget(self.status_badge)
        layout.addLayout(hdr)

        lbl_h = QLabel(hint)
        lbl_h.setProperty("role", "muted")
        lbl_h.setFont(ui_font(8))
        lbl_h.setWordWrap(True)
        lbl_h.setMinimumWidth(0)
        lbl_h.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        layout.addWidget(lbl_h)

        row = QHBoxLayout()
        row.setSpacing(8)
        self.edit = QLineEdit(initial_path)
        self.edit.setMinimumWidth(0)
        self.edit.setPlaceholderText(placeholder)
        self.edit.editingFinished.connect(lambda: self.pathChanged.emit(self.edit.text().strip()))
        row.addWidget(self.edit, 1)

        self.btn_browse = QPushButton("Browse...")
        self.btn_browse.setIcon(svg_icon("folder", palette.text_secondary, 15))
        self.btn_browse.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_browse.clicked.connect(self._on_browse)
        row.addWidget(self.btn_browse)
        layout.addLayout(row)

    def path(self) -> str:
        return self.edit.text().strip()

    def set_path(self, new_path: str, emit: bool = True) -> None:
        self.edit.setText(new_path)
        if emit:
            self.pathChanged.emit(new_path.strip())

    def set_palette(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.status_badge.set_palette(palette)
        self.btn_browse.setIcon(svg_icon("folder", palette.text_secondary, 15))

    def _on_browse(self) -> None:
        start_dir = self.path() if Path(self.path()).exists() else str(Path.cwd())
        chosen = QFileDialog.getExistingDirectory(self, "Select Directory", start_dir)
        if chosen:
            self.set_path(chosen, emit=True)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                local = Path(url.toLocalFile())
                if local.is_dir() or local.suffix.lower() in {".xlsx", ".xls", ".csv"}:
                    self.setProperty("dragActive", "true")
                    self.style().unpolish(self)
                    self.style().polish(self)
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dragLeaveEvent(self, _event: Any) -> None:
        self.setProperty("dragActive", "false")
        self.style().unpolish(self)
        self.style().polish(self)

    def dropEvent(self, event: QDropEvent) -> None:
        self.setProperty("dragActive", "false")
        self.style().unpolish(self)
        self.style().polish(self)
        for url in event.mimeData().urls():
            local = Path(url.toLocalFile())
            target = local if local.is_dir() else local.parent
            if target.exists():
                self.set_path(str(target), emit=True)
                event.acceptProposedAction()
                return


class PipelineStageStepper(QFrame):
    """
    Zero-jitter 5-stage animated execution progress tracker.
    Uses ElidedLabel (Ignored horizontal size policy) and a uniform 5-column QGridLayout
    for stage pills so dynamic filenames and stage transitions NEVER change card width.
    """

    STAGES: tuple[tuple[str, str], ...] = (
        ("ingestion", "1. Ingest"),
        ("validation", "2. Audit"),
        ("excel_master", "3. Master"),
        ("excel_audit", "4. Triage"),
        ("pptx", "5. Slides"),
    )

    def __init__(self, palette: ThemePalette = LIGHT_PALETTE, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setProperty("card", "true")
        self.setMinimumWidth(0)
        self._palette = palette
        self._start_ts = 0.0

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 13, 16, 13)
        layout.setSpacing(9)

        top = QHBoxLayout()
        top.setSpacing(8)
        self.lbl_status = ElidedLabel(
            "Ready — click 'Run Audit & Export' (top right, or Ctrl+R) to generate all deliverables.",
            elide_mode=Qt.TextElideMode.ElideMiddle,
        )
        self.lbl_status.setFont(ui_font(9, QFont.Weight.DemiBold))
        top.addWidget(self.lbl_status, 1)

        self.lbl_timer = QLabel("0.0s")
        self.lbl_timer.setFixedWidth(56)
        self.lbl_timer.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        self.lbl_timer.setFont(mono_font(9, QFont.Weight.Bold))
        self.lbl_timer.setProperty("role", "muted")
        top.addWidget(self.lbl_timer)
        layout.addLayout(top)

        self.bar = QProgressBar()
        self.bar.setRange(0, 1000)
        self.bar.setValue(0)
        self.bar.setTextVisible(False)
        layout.addWidget(self.bar)

        pills_grid = QGridLayout()
        pills_grid.setContentsMargins(0, 0, 0, 0)
        pills_grid.setHorizontalSpacing(6)
        self._stage_badges: dict[str, StatusBadge] = {}
        for col_i, (key, label) in enumerate(self.STAGES):
            badge = StatusBadge(label, tone="neutral", palette=palette, compact=True)
            badge.setMinimumWidth(0)
            badge.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)
            pills_grid.addWidget(badge, 0, col_i)
            pills_grid.setColumnStretch(col_i, 1)
            self._stage_badges[key] = badge
        layout.addLayout(pills_grid)

        self._bar_anim = QVariantAnimation(self)
        self._bar_anim.setDuration(170)
        self._bar_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._bar_anim.valueChanged.connect(self._on_bar_anim)

        self._stopwatch = QTimer(self)
        self._stopwatch.setInterval(60)
        self._stopwatch.timeout.connect(self._tick_timer)

    def set_palette(self, palette: ThemePalette) -> None:
        self._palette = palette
        for badge in self._stage_badges.values():
            badge.set_palette(palette)

    def start_run(self) -> None:
        self._start_ts = time.perf_counter()
        self.bar.setValue(20)
        for key, label in self.STAGES:
            self._stage_badges[key].set_badge(label, tone="neutral")
        self._stage_badges["ingestion"].set_badge("1. Ingest •", tone="info")
        self._stopwatch.start()

    def update_stage(self, stage: str, pct: int, message: str) -> None:
        self.lbl_status.setText(message)
        target_val = max(0, min(1000, pct * 10))
        self._bar_anim.stop()
        self._bar_anim.setStartValue(self.bar.value())
        self._bar_anim.setEndValue(target_val)
        self._bar_anim.start()

        stage_keys = [k for k, _ in self.STAGES]
        if stage in stage_keys:
            active_idx = stage_keys.index(stage)
            for i, (k, label) in enumerate(self.STAGES):
                if i < active_idx:
                    self._stage_badges[k].set_badge(f"✓ {label}", tone="success")
                elif i == active_idx:
                    self._stage_badges[k].set_badge(f"{label} •", tone="info")
                else:
                    self._stage_badges[k].set_badge(label, tone="neutral")
        elif stage == "done":
            for k, label in self.STAGES:
                self._stage_badges[k].set_badge(f"✓ {label}", tone="success")

    def finish_run(self, elapsed_sec: float, success: bool = True, message: str = "") -> None:
        self._stopwatch.stop()
        self.lbl_timer.setText(f"{elapsed_sec:.2f}s")
        if success:
            self.bar.setValue(1000)
            for k, label in self.STAGES:
                self._stage_badges[k].set_badge(f"✓ {label}", tone="success")
        if message:
            self.lbl_status.setText(message)

    def _on_bar_anim(self, val: Any) -> None:
        self.bar.setValue(int(val))

    def _tick_timer(self) -> None:
        elapsed = time.perf_counter() - self._start_ts
        self.lbl_timer.setText(f"{elapsed:.1f}s")


class DataFrameTableModel(QAbstractTableModel):
    """
    Virtualized O(1) table model capable of scrolling 60,000+ rows at 60fps with
    zero pandas .iloc overhead, semantic row tinting (HIGHLIGHT/ERROR/WARNING), and sorting.
    """

    CURRENCY_COLS = {
        "Unit_Price",
        "Discount",
        "Reported_Sales",
        "Gross_Sales",
        "Clean_Sales",
        "Impact_Amount",
        "Exposure_Amt",
    }
    PCT_COLS = {"Share_Pct", "Pareto_Pct", "Discount_Pct", "Return_Pct"}
    INT_COLS = {
        "Rank",
        "Total_Rows",
        "Clean_Orders",
        "Highlights",
        "Errors",
        "Warnings",
        "Original_Row_Num",
        "Passed_Rows",
        "Warning_Rows",
        "Error_Rows",
        "Flagged_Rows",
    }

    def __init__(self, palette: ThemePalette = LIGHT_PALETTE, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._palette = palette
        self._headers: list[str] = []
        self._full_df: pd.DataFrame = pd.DataFrame()
        self._view_df: pd.DataFrame = pd.DataFrame()
        self._cols_data: list[list[Any]] = []
        self._n_rows = 0
        self._n_cols = 0
        self._severity_col_idx: int | None = None

        self._rebuild_brushes()

    def set_palette(self, palette: ThemePalette) -> None:
        self._palette = palette
        self._rebuild_brushes()
        if self._n_rows > 0 and self._n_cols > 0:
            self.dataChanged.emit(
                self.index(0, 0),
                self.index(self._n_rows - 1, self._n_cols - 1),
            )

    def _rebuild_brushes(self) -> None:
        p = self._palette
        self._hl_bg = QBrush(QColor(p.highlight_bg))
        self._err_bg = QBrush(QColor(p.danger_bg))
        self._warn_bg = QBrush(QColor(p.warning_bg))
        self._hl_fg = QBrush(QColor(p.highlight_fg))
        self._err_fg = QBrush(QColor(p.danger_fg))
        self._warn_fg = QBrush(QColor(p.warning_fg))
        self._ok_fg = QBrush(QColor(p.success_fg))
        self._bold_font = ui_font(9, QFont.Weight.Bold)
        self._mono_font = mono_font(9)

    def set_dataframe(self, df: pd.DataFrame) -> None:
        self._full_df = df.copy() if df is not None else pd.DataFrame()
        self._sync_view(self._full_df)

    def apply_filtered_view(self, filtered_df: pd.DataFrame) -> None:
        self._sync_view(filtered_df)

    def full_dataframe(self) -> pd.DataFrame:
        return self._full_df

    def view_dataframe(self) -> pd.DataFrame:
        return self._view_df

    def row_dict(self, row_idx: int) -> dict[str, Any]:
        if 0 <= row_idx < self._n_rows:
            return {self._headers[c]: self._cols_data[c][row_idx] for c in range(self._n_cols)}
        return {}

    def _sync_view(self, df: pd.DataFrame) -> None:
        self.beginResetModel()
        self._view_df = df
        self._headers = list(df.columns)
        self._n_cols = len(self._headers)
        self._n_rows = len(df)
        self._cols_data = [df[col].tolist() for col in self._headers] if self._n_cols > 0 else []
        self._severity_col_idx = None
        for sev_name in ("Severity", "Validation_Status", "Risk_Tier", "Status", "Ingestion_Status"):
            if sev_name in self._headers:
                self._severity_col_idx = self._headers.index(sev_name)
                break
        self.endResetModel()

    def rowCount(self, parent: QModelIndex = QModelIndex()) -> int:
        return 0 if parent.isValid() else self._n_rows

    def columnCount(self, parent: QModelIndex = QModelIndex()) -> int:
        return 0 if parent.isValid() else self._n_cols

    def headerData(self, section: int, orientation: Qt.Orientation, role: int = Qt.ItemDataRole.DisplayRole) -> Any:
        if role == Qt.ItemDataRole.DisplayRole:
            if orientation == Qt.Orientation.Horizontal and 0 <= section < self._n_cols:
                h = self._headers[section]
                aliases = {
                    "Impact_Amount": "Impact ($)",
                    "Exposure_Amt": "Exposure ($)",
                    "Discount_Pct": "Disc %",
                    "Return_Pct": "Return %",
                }
                return aliases.get(h, h.replace("_", " "))
            if orientation == Qt.Orientation.Vertical:
                return str(section + 1)
        return None

    def sort(self, column: int, order: Qt.SortOrder = Qt.SortOrder.AscendingOrder) -> None:
        if self._view_df.empty or not (0 <= column < self._n_cols):
            return
        col_name = self._headers[column]
        asc = order == Qt.SortOrder.AscendingOrder
        try:
            sorted_df = self._view_df.sort_values(
                by=col_name, ascending=asc, kind="mergesort", na_position="last"
            ).reset_index(drop=True)
        except TypeError:
            sorted_df = (
                self._view_df.assign(_s=self._view_df[col_name].astype(str))
                .sort_values(by="_s", ascending=asc, kind="mergesort")
                .drop(columns=["_s"])
                .reset_index(drop=True)
            )
        self._sync_view(sorted_df)

    def data(self, index: QModelIndex, role: int = Qt.ItemDataRole.DisplayRole) -> Any:
        if not index.isValid():
            return None
        r = index.row()
        c = index.column()
        col_name = self._headers[c]
        raw = self._cols_data[c][r]

        if role == Qt.ItemDataRole.DisplayRole:
            if raw is None or (isinstance(raw, float) and raw != raw):
                return "—"
            if col_name in ("Severity", "Validation_Status") and raw == "HIGHLIGHT":
                return "★ HIGHLIGHT"
            if col_name in self.CURRENCY_COLS and isinstance(raw, (int, float)):
                return f"${raw:,.2f}"
            if col_name in self.PCT_COLS and isinstance(raw, (int, float)):
                return f"{raw:.2f}%"
            if col_name in self.INT_COLS and isinstance(raw, (int, float)):
                return f"{int(raw):,}"
            if col_name == "Quantity" and isinstance(raw, (int, float)):
                return f"{int(raw):,}" if float(raw).is_integer() else f"{raw:,.2f}"
            return str(raw)

        if role == Qt.ItemDataRole.TextAlignmentRole:
            if col_name in self.CURRENCY_COLS or col_name in self.PCT_COLS or col_name in self.INT_COLS or col_name == "Quantity":
                return int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            if col_name in ("Store_ID", "Severity", "Validation_Status", "Risk_Tier", "Status", "Scope", "Triggered_Rules", "Review_Status"):
                return int(Qt.AlignmentFlag.AlignCenter)
            return int(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

        if role == Qt.ItemDataRole.BackgroundRole and self._severity_col_idx is not None:
            sev_val = str(self._cols_data[self._severity_col_idx][r])
            if "HIGHLIGHT" in sev_val or "PRIORITY" in sev_val:
                return self._hl_bg
            if sev_val in ("ERROR", "CRITICAL", "STRUCTURAL_ERROR_R1", "MISSING_SUBMISSION_R9", "EMPTY_FILE_R9", "ZERO_SALES_R9", "CORRUPT_OR_UNREADABLE"):
                return self._err_bg
            if sev_val in ("WARNING", "ELEVATED", "FLAGGED_ROWS"):
                return self._warn_bg

        if role == Qt.ItemDataRole.ForegroundRole:
            if col_name in ("Severity", "Validation_Status", "Risk_Tier", "Status", "Ingestion_Status"):
                sval = str(raw)
                if "HIGHLIGHT" in sval or "PRIORITY" in sval:
                    return self._hl_fg
                if "ERROR" in sval or "CRITICAL" in sval or "MISSING" in sval or "EMPTY" in sval or "ZERO" in sval or "CORRUPT" in sval:
                    return self._err_fg
                if "WARN" in sval or "ELEVATED" in sval or "FLAGGED" in sval:
                    return self._warn_fg
                if sval in ("PASS", "OK", "CLEAN"):
                    return self._ok_fg

        if role == Qt.ItemDataRole.FontRole:
            if col_name in ("Severity", "Validation_Status", "Risk_Tier", "Status", "Triggered_Rules"):
                return self._bold_font
            if col_name in ("Transaction_ID", "SKU_Code", "Store_ID"):
                return self._mono_font

        if role == Qt.ItemDataRole.ToolTipRole and col_name in ("Diagnostic_Message", "Recommended_Action", "Source_File", "Notes", "Auditor_Note"):
            if raw is not None and str(raw).strip():
                return str(raw)

        return None


class ParetoChartWidget(QWidget):
    """Native High-DPI QPainter vector chart: Top 7 vs Bottom 7 Stores & 60-Store Pareto Curve."""

    storeClicked = Signal(str)

    def __init__(self, palette: ThemePalette = LIGHT_PALETTE, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._palette = palette
        self._stores: list[dict[str, Any]] = []
        self._hit_rects: list[tuple[QRectF, dict[str, Any]]] = []
        self.setMouseTracking(True)
        self.setMinimumHeight(265)
        self.setMinimumWidth(0)

    def set_palette(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.update()

    def set_data(self, store_ranking: list[dict[str, Any]]) -> None:
        self._stores = list(store_ranking)
        self.update()

    def paintEvent(self, _event: Any) -> None:
        p = self._palette
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        self._hit_rects.clear()

        w = float(self.width())
        h = float(self.height())
        if not self._stores:
            painter.setPen(QColor(p.text_muted))
            painter.setFont(ui_font(10))
            painter.drawText(QRectF(0, 0, w, h), Qt.AlignmentFlag.AlignCenter, "Run an audit to visualize store revenue & Pareto curve.")
            painter.end()
            return

        left_w = w * 0.48
        painter.setPen(QColor(p.text_primary))
        painter.setFont(ui_font(10, QFont.Weight.Bold))
        painter.drawText(QRectF(8, 4, left_w - 16, 20), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, "Top 7 vs. Bottom 7 Outlets (Clean Sales)")

        if len(self._stores) >= 14:
            subset = self._stores[:7] + self._stores[-7:]
            is_top_flags = [True] * 7 + [False] * 7
        else:
            mid = max(1, len(self._stores) // 2)
            subset = self._stores
            is_top_flags = [i < mid for i in range(len(subset))]

        max_sales = max((float(s["Clean_Sales"]) for s in subset), default=1.0) or 1.0
        top_y = 30.0
        avail_h = h - top_y - 12.0
        row_h = avail_h / max(1, len(subset))
        label_w = min(132.0, left_w * 0.36)
        bar_max_w = max(36.0, left_w - label_w - 64.0)

        painter.setFont(ui_font(8, QFont.Weight.DemiBold))
        for i, (srec, is_top) in enumerate(zip(subset, is_top_flags)):
            ry = top_y + i * row_h
            lbl = f"{srec['Store_ID']} {str(srec['Store_Name'])[:12]}"
            painter.setPen(QColor(p.text_secondary))
            painter.drawText(QRectF(4, ry, label_w - 8, row_h), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, lbl)

            val = float(srec["Clean_Sales"])
            bw = max(3.0, (val / max_sales) * bar_max_w)
            bar_rect = QRectF(label_w, ry + row_h * 0.18, bw, max(6.0, row_h * 0.64))
            color = QColor(p.success_fg if is_top else p.danger_fg)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QBrush(color))
            painter.drawRoundedRect(bar_rect, 3.0, 3.0)

            painter.setPen(QColor(p.text_muted))
            painter.drawText(
                QRectF(label_w + bw + 5, ry, 58, row_h),
                Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
                f"${val / 1000.0:.1f}k",
            )
            self._hit_rects.append((QRectF(4, ry, left_w - 8, row_h), srec))

        rx0 = left_w + 16.0
        rw = w - rx0 - 14.0
        painter.setPen(QColor(p.text_primary))
        painter.setFont(ui_font(10, QFont.Weight.Bold))
        painter.drawText(
            QRectF(rx0, 4, rw, 20),
            Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
            f"Chain {len(self._stores)}-Store Pareto Distribution (80% Line)",
        )

        plot_x = rx0 + 28.0
        plot_y = 34.0
        plot_w = max(60.0, rw - 64.0)
        plot_h = max(60.0, h - plot_y - 26.0)

        grid_pen = QPen(QColor(p.chart_grid), 1.0, Qt.PenStyle.DashLine)
        painter.setFont(ui_font(8))
        for pct_tick in (0.25, 0.50, 0.75, 1.0):
            gy = plot_y + plot_h * (1.0 - pct_tick)
            painter.setPen(grid_pen)
            painter.drawLine(int(plot_x), int(gy), int(plot_x + plot_w), int(gy))
            painter.setPen(QColor(p.text_muted))
            painter.drawText(QRectF(plot_x + plot_w + 4, gy - 8, 34, 16), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, f"{int(pct_tick * 100)}%")

        y80 = plot_y + plot_h * 0.20
        painter.setPen(QPen(QColor(p.danger_fg), 1.2, Qt.PenStyle.DotLine))
        painter.drawLine(int(plot_x), int(y80), int(plot_x + plot_w), int(y80))

        n_st = len(self._stores)
        chain_max = max((float(s["Clean_Sales"]) for s in self._stores), default=1.0) or 1.0
        slot_w = plot_w / max(1, n_st)
        bar_w = max(2.0, slot_w * 0.72)

        curve_path = QPainterPath()
        painter.setPen(Qt.PenStyle.NoPen)
        for idx, srec in enumerate(self._stores):
            bx = plot_x + idx * slot_w + (slot_w - bar_w) * 0.5
            bh = (float(srec["Clean_Sales"]) / chain_max) * plot_h
            brect = QRectF(bx, plot_y + plot_h - bh, bar_w, bh)
            bar_col = p.highlight_fg if int(srec.get("Highlights", 0)) > 0 else p.chart_bar_primary
            painter.setBrush(QBrush(QColor(bar_col)))
            painter.drawRoundedRect(brect, 1.5, 1.5)
            self._hit_rects.append((QRectF(plot_x + idx * slot_w, plot_y, slot_w, plot_h), srec))

            cx = plot_x + (idx + 0.5) * slot_w
            cy = plot_y + plot_h * (1.0 - float(srec["Pareto_Pct"]) / 100.0)
            if idx == 0:
                curve_path.moveTo(cx, cy)
            else:
                curve_path.lineTo(cx, cy)

        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.setPen(QPen(QColor(p.chart_line_gold), 2.2))
        painter.drawPath(curve_path)

        painter.setPen(QColor(p.text_muted))
        painter.drawText(QRectF(plot_x, plot_y + plot_h + 4, plot_w, 18), Qt.AlignmentFlag.AlignCenter, f"Outlets Ranked #1 → #{n_st} (Click any bar to inspect store)")
        painter.end()

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        pos = event.position()
        for rect, srec in self._hit_rects:
            if rect.contains(pos):
                tip = (
                    f"Rank #{srec['Rank']} — {srec['Store_ID']} ({srec['Store_Name']}) [{srec.get('Risk_Tier', 'CLEAN')}]\n"
                    f"Clean Sales: ${srec['Clean_Sales']:,.2f} ({srec['Share_Pct']:.2f}% share | Pareto {srec['Pareto_Pct']:.1f}%)\n"
                    f"Findings: {srec.get('Highlights', 0)} Highlight, {srec['Errors']} Error, {srec['Warnings']} Warning "
                    f"(Exposure: ${srec.get('Exposure_Amt', 0.0):,.2f})"
                )
                QToolTip.showText(QCursor.pos(), tip, self)
                self.setCursor(Qt.CursorShape.PointingHandCursor)
                return
        self.setCursor(Qt.CursorShape.ArrowCursor)
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            pos = event.position()
            for rect, srec in self._hit_rects:
                if rect.contains(pos):
                    self.storeClicked.emit(str(srec["Store_ID"]))
                    return
        super().mouseReleaseEvent(event)


class DailyCategoryChartWidget(QWidget):
    """Native High-DPI QPainter vector chart: Mon-Sun Daily Sales & Merchandise Category Mix."""

    def __init__(self, palette: ThemePalette = LIGHT_PALETTE, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._palette = palette
        self._dow: list[dict[str, Any]] = []
        self._cats: list[dict[str, Any]] = []
        self._hit_rects: list[tuple[QRectF, str]] = []
        self.setMouseTracking(True)
        self.setMinimumHeight(245)
        self.setMinimumWidth(0)

    def set_palette(self, palette: ThemePalette) -> None:
        self._palette = palette
        self.update()

    def set_data(self, dow_rows: list[dict[str, Any]], cat_rows: list[dict[str, Any]]) -> None:
        self._dow = list(dow_rows)
        self._cats = list(cat_rows)
        self.update()

    def paintEvent(self, _event: Any) -> None:
        p = self._palette
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        self._hit_rects.clear()

        w = float(self.width())
        h = float(self.height())
        if not self._dow and not self._cats:
            painter.setPen(QColor(p.text_muted))
            painter.setFont(ui_font(10))
            painter.drawText(QRectF(0, 0, w, h), Qt.AlignmentFlag.AlignCenter, "Daily rhythm and category revenue mix will appear here.")
            painter.end()
            return

        left_w = w * 0.47
        painter.setPen(QColor(p.text_primary))
        painter.setFont(ui_font(10, QFont.Weight.Bold))
        painter.drawText(QRectF(8, 4, left_w - 12, 20), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, "Weekly Trading Rhythm (Mon – Sun)")

        px = 14.0
        py = 36.0
        pw = max(60.0, left_w - 28.0)
        ph = max(60.0, h - py - 28.0)

        max_d = max((float(d["Clean_Sales"]) for d in self._dow), default=1.0) or 1.0
        n_d = max(1, len(self._dow))
        slot = pw / n_d
        bw = min(38.0, slot * 0.62)

        painter.setFont(ui_font(8, QFont.Weight.DemiBold))
        for i, drec in enumerate(self._dow):
            val = float(drec["Clean_Sales"])
            bh = (val / max_d) * (ph - 16.0)
            bx = px + i * slot + (slot - bw) * 0.5
            by = py + ph - bh
            is_wknd = i >= 5
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QBrush(QColor(p.chart_bar_weekend if is_wknd else p.chart_bar_primary)))
            painter.drawRoundedRect(QRectF(bx, by, bw, bh), 4.0, 4.0)

            painter.setPen(QColor(p.text_muted))
            painter.drawText(QRectF(px + i * slot, by - 16, slot, 14), Qt.AlignmentFlag.AlignCenter, f"${val / 1000.0:.0f}k")
            painter.setPen(QColor(p.text_secondary))
            painter.drawText(QRectF(px + i * slot, py + ph + 4, slot, 18), Qt.AlignmentFlag.AlignCenter, str(drec["Day"])[:3])
            self._hit_rects.append(
                (
                    QRectF(px + i * slot, py, slot, ph),
                    f"{drec['Day']}\nClean Sales: ${val:,.2f} ({drec['Share_Pct']:.1f}%)\nClean Orders: {drec['Clean_Orders']:,}",
                )
            )

        rx0 = left_w + 16.0
        rw = w - rx0 - 12.0
        painter.setPen(QColor(p.text_primary))
        painter.setFont(ui_font(10, QFont.Weight.Bold))
        painter.drawText(QRectF(rx0, 4, rw, 20), Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, "Merchandise Category Mix")

        if self._cats:
            max_c = max((float(c["Clean_Sales"]) for c in self._cats), default=1.0) or 1.0
            row_h = (h - 38.0) / max(1, len(self._cats))
            lbl_w = min(104.0, rw * 0.30)
            b_max = max(36.0, rw - lbl_w - 92.0)

            painter.setFont(ui_font(8, QFont.Weight.DemiBold))
            for i, crec in enumerate(self._cats):
                ry = 32.0 + i * row_h
                painter.setPen(QColor(p.text_secondary))
                painter.drawText(QRectF(rx0, ry, lbl_w - 8, row_h), Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, str(crec["Category"])[:14])

                cval = float(crec["Clean_Sales"])
                cw = max(4.0, (cval / max_c) * b_max)
                grad = QLinearGradient(rx0 + lbl_w, ry, rx0 + lbl_w + cw, ry)
                grad.setColorAt(0.0, QColor(p.accent_primary))
                grad.setColorAt(1.0, QColor(p.accent_hover))
                painter.setPen(Qt.PenStyle.NoPen)
                painter.setBrush(QBrush(grad))
                painter.drawRoundedRect(QRectF(rx0 + lbl_w, ry + row_h * 0.2, cw, max(7.0, row_h * 0.6)), 3.5, 3.5)

                painter.setPen(QColor(p.text_muted))
                painter.drawText(
                    QRectF(rx0 + lbl_w + cw + 6, ry, 86, row_h),
                    Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
                    f"${cval / 1000.0:.1f}k ({crec['Share_Pct']:.1f}%)",
                )
                self._hit_rects.append(
                    (
                        QRectF(rx0, ry, rw, row_h),
                        f"{crec['Category']}\nClean Sales: ${cval:,.2f} ({crec['Share_Pct']:.1f}%)\nUnits Sold: {crec['Clean_Units']:,}",
                    )
                )

        painter.end()

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        pos = event.position()
        for rect, tip in self._hit_rects:
            if rect.contains(pos):
                QToolTip.showText(QCursor.pos(), tip, self)
                return
        super().mouseMoveEvent(event)


class ToastOverlay(QFrame):
    """Floating non-blocking notification banner with smooth fade animation."""

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self.setFixedHeight(44)
        self.setMinimumWidth(300)
        self.setMaximumWidth(560)
        self.hide()

        layout = QHBoxLayout(self)
        layout.setContentsMargins(14, 8, 14, 8)
        layout.setSpacing(10)

        self.lbl_icon = QLabel()
        self.lbl_icon.setFixedSize(18, 18)
        layout.addWidget(self.lbl_icon)

        self.lbl_msg = QLabel("")
        self.lbl_msg.setFont(ui_font(9, QFont.Weight.DemiBold))
        layout.addWidget(self.lbl_msg, 1)

        self._opacity_eff = QGraphicsOpacityEffect(self)
        self.setGraphicsEffect(self._opacity_eff)

        self._fading_out = False
        self._fade_anim = QPropertyAnimation(self._opacity_eff, b"opacity", self)
        self._fade_anim.setDuration(200)
        self._fade_anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        self._fade_anim.finished.connect(self._on_fade_finished)

        self._hide_timer = QTimer(self)
        self._hide_timer.setSingleShot(True)
        self._hide_timer.timeout.connect(self._fade_out)

    def _on_fade_finished(self) -> None:
        if self._fading_out:
            self.hide()

    def show_toast(self, message: str, tone: str = "info", palette: ThemePalette = LIGHT_PALETTE, duration_ms: int = 3400) -> None:
        tones = {
            "highlight": ("star", palette.highlight_fg, palette.highlight_bg, palette.highlight_border),
            "success": ("check_circle", palette.success_fg, palette.success_bg, palette.success_border),
            "warning": ("alert_triangle", palette.warning_fg, palette.warning_bg, palette.warning_border),
            "danger": ("x_circle", palette.danger_fg, palette.danger_bg, palette.danger_border),
            "info": ("info", palette.accent_soft_fg, palette.accent_soft_bg, palette.border_focus),
        }
        icon_name, fg, bg, bd = tones.get(tone, tones["info"])
        self.setStyleSheet(
            f"QFrame {{ background-color: {bg}; border: 1.5px solid {bd}; border-radius: 10px; }}"
            f"QLabel {{ color: {fg}; border: none; background: transparent; }}"
        )
        self.lbl_icon.setPixmap(svg_pixmap(icon_name, fg, 17))
        self.lbl_msg.setText(message)
        self.adjustSize()

        pw = self.parentWidget().width() if self.parentWidget() else 1100
        self.move(max(20, pw - self.width() - 24), 72)
        self.raise_()
        self.show()

        self._hide_timer.stop()
        self._fade_anim.stop()
        self._fading_out = False
        self._fade_anim.setStartValue(0.0)
        self._fade_anim.setEndValue(1.0)
        self._fade_anim.start()
        self._hide_timer.start(duration_ms)

    def _fade_out(self) -> None:
        self._fade_anim.stop()
        self._fading_out = True
        self._fade_anim.setStartValue(1.0)
        self._fade_anim.setEndValue(0.0)
        self._fade_anim.start()
