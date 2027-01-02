"""Executive Design System, Color Tokens, Vector SVG Icon Factory & Qt Stylesheet."""

from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtCore import QByteArray, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QIcon, QPainter, QPixmap
from PySide6.QtSvg import QSvgRenderer


@dataclass(frozen=True)
class ThemePalette:
    """Semantic surface, typography, and status tokens for Light and Dark executive themes."""

    name: str
    bg_canvas: str
    bg_rail: str
    bg_rail_hover: str
    bg_rail_active: str
    rail_text: str
    rail_text_muted: str
    rail_border: str

    bg_surface: str
    bg_surface_alt: str
    bg_input: str
    bg_hover: str
    border_subtle: str
    border_strong: str
    border_focus: str

    text_primary: str
    text_secondary: str
    text_muted: str

    accent_primary: str
    accent_hover: str
    accent_pressed: str
    accent_soft_bg: str
    accent_soft_fg: str

    success_fg: str
    success_bg: str
    success_border: str

    warning_fg: str
    warning_bg: str
    warning_border: str

    danger_fg: str
    danger_bg: str
    danger_border: str

    highlight_fg: str
    highlight_bg: str
    highlight_border: str

    chart_bar_primary: str
    chart_bar_weekend: str
    chart_line_gold: str
    chart_grid: str


LIGHT_PALETTE = ThemePalette(
    name="light",
    bg_canvas="#F3F6FA",
    bg_rail="#0F1E36",
    bg_rail_hover="#182C4D",
    bg_rail_active="#1D4ED8",
    rail_text="#F8FAFC",
    rail_text_muted="#94A3B8",
    rail_border="#1E3354",
    bg_surface="#FFFFFF",
    bg_surface_alt="#F8FAFC",
    bg_input="#F8FAFC",
    bg_hover="#F1F5F9",
    border_subtle="#E2E8F0",
    border_strong="#CBD5E1",
    border_focus="#2563EB",
    text_primary="#0F172A",
    text_secondary="#334155",
    text_muted="#64748B",
    accent_primary="#1D4ED8",
    accent_hover="#1E40AF",
    accent_pressed="#1E3A8A",
    accent_soft_bg="#EFF6FF",
    accent_soft_fg="#1D4ED8",
    success_fg="#047857",
    success_bg="#ECFDF5",
    success_border="#A7F3D0",
    warning_fg="#B45309",
    warning_bg="#FFFBEB",
    warning_border="#FDE68A",
    danger_fg="#B91C1C",
    danger_bg="#FEF2F2",
    danger_border="#FECACA",
    highlight_fg="#6D28D9",
    highlight_bg="#F3E8FF",
    highlight_border="#DDD6FE",
    chart_bar_primary="#2563EB",
    chart_bar_weekend="#0F1E36",
    chart_line_gold="#D97706",
    chart_grid="#E2E8F0",
)

DARK_PALETTE = ThemePalette(
    name="dark",
    bg_canvas="#0B1120",
    bg_rail="#070C17",
    bg_rail_hover="#111C33",
    bg_rail_active="#2563EB",
    rail_text="#F8FAFC",
    rail_text_muted="#94A3B8",
    rail_border="#1E293B",
    bg_surface="#111827",
    bg_surface_alt="#172033",
    bg_input="#0F172A",
    bg_hover="#1E293B",
    border_subtle="#1E293B",
    border_strong="#334155",
    border_focus="#3B82F6",
    text_primary="#F8FAFC",
    text_secondary="#CBD5E1",
    text_muted="#94A3B8",
    accent_primary="#2563EB",
    accent_hover="#3B82F6",
    accent_pressed="#1D4ED8",
    accent_soft_bg="#172554",
    accent_soft_fg="#93C5FD",
    success_fg="#34D399",
    success_bg="#064E3B",
    success_border="#065F46",
    warning_fg="#FBBF24",
    warning_bg="#451A03",
    warning_border="#78350F",
    danger_fg="#F87171",
    danger_bg="#450A0A",
    danger_border="#7F1D1D",
    highlight_fg="#C4B5FD",
    highlight_bg="#2E1065",
    highlight_border="#5B21B6",
    chart_bar_primary="#3B82F6",
    chart_bar_weekend="#60A5FA",
    chart_line_gold="#FBBF24",
    chart_grid="#1E293B",
)

UI_FONT_FAMILY = "Segoe UI"
MONO_FONT_FAMILY = "Consolas"


def ui_font(size_pt: int = 10, weight: QFont.Weight = QFont.Weight.Normal) -> QFont:
    """Create a crisp ClearType Latin sans-serif QFont immune to CJK SimSun fallback."""
    font = QFont(UI_FONT_FAMILY, size_pt, weight)
    font.setStyleHint(QFont.StyleHint.SansSerif)
    font.setHintingPreference(QFont.HintingPreference.PreferFullHinting)
    return font


def mono_font(size_pt: int = 9, weight: QFont.Weight = QFont.Weight.Normal) -> QFont:
    """Create a tabular monospace QFont for IDs, row lineage, and audit logs."""
    font = QFont(MONO_FONT_FAMILY, size_pt, weight)
    font.setStyleHint(QFont.StyleHint.Monospace)
    return font


# Clean 24x24 Lucide-inspired vector SVG inner paths
_SVG_PATHS: dict[str, str] = {
    "sliders": (
        '<line x1="4" y1="21" x2="4" y2="14"/><line x1="4" y1="10" x2="4" y2="3"/>'
        '<line x1="12" y1="21" x2="12" y2="12"/><line x1="12" y1="8" x2="12" y2="3"/>'
        '<line x1="20" y1="21" x2="20" y2="16"/><line x1="20" y1="12" x2="20" y2="3"/>'
        '<line x1="1" y1="14" x2="7" y2="14"/><line x1="9" y1="8" x2="15" y2="8"/>'
        '<line x1="17" y1="16" x2="23" y2="16"/>'
    ),
    "dashboard": (
        '<rect x="3" y="3" width="7" height="9" rx="1.5"/>'
        '<rect x="14" y="3" width="7" height="5" rx="1.5"/>'
        '<rect x="14" y="12" width="7" height="9" rx="1.5"/>'
        '<rect x="3" y="16" width="7" height="5" rx="1.5"/>'
    ),
    "shield_alert": (
        '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/>'
        '<line x1="12" y1="8" x2="12" y2="12"/>'
        '<line x1="12" y1="16" x2="12.01" y2="16"/>'
    ),
    "store": (
        '<path d="M3 9l2-5h14l2 5"/>'
        '<path d="M3 9a3 3 0 0 0 6 0 3 3 0 0 0 6 0 3 3 0 0 0 6 0"/>'
        '<path d="M5 12v8h14v-8"/><rect x="9" y="15" width="6" height="5"/>'
    ),
    "folder": (
        '<path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/>'
    ),
    "calendar": (
        '<rect x="3" y="4" width="18" height="18" rx="2" ry="2"/>'
        '<line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/>'
        '<line x1="3" y1="10" x2="21" y2="10"/>'
    ),
    "play": '<polygon points="6 4 20 12 6 20 6 4"/>',
    "stop": '<rect x="6" y="6" width="12" height="12" rx="2"/>',
    "sparkles": (
        '<path d="M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9L12 3z"/>'
        '<path d="M19 16l.9 2.1L22 19l-2.1.9L19 22l-.9-2.1L16 19l2.1-.9L19 16z"/>'
    ),
    "check_circle": (
        '<path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/>'
        '<polyline points="22 4 12 14.01 9 11.01"/>'
    ),
    "alert_triangle": (
        '<path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/>'
        '<line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/>'
    ),
    "x_circle": (
        '<circle cx="12" cy="12" r="10"/>'
        '<line x1="15" y1="9" x2="9" y2="15"/><line x1="9" y1="9" x2="15" y2="15"/>'
    ),
    "spreadsheet": (
        '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>'
        '<polyline points="14 2 14 8 20 8"/>'
        '<line x1="8" y1="13" x2="16" y2="13"/><line x1="8" y1="17" x2="16" y2="17"/>'
        '<line x1="12" y1="11" x2="12" y2="19"/>'
    ),
    "presentation": (
        '<rect x="2" y="3" width="20" height="14" rx="2"/>'
        '<line x1="8" y1="21" x2="16" y2="21"/><line x1="12" y1="17" x2="12" y2="21"/>'
        '<polyline points="7 12 10 9 13 11 17 7"/>'
    ),
    "copy": (
        '<rect x="9" y="9" width="13" height="13" rx="2" ry="2"/>'
        '<path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/>'
    ),
    "external_link": (
        '<path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"/>'
        '<polyline points="15 3 21 3 21 9"/><line x1="10" y1="14" x2="21" y2="3"/>'
    ),
    "search": (
        '<circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>'
    ),
    "sun": (
        '<circle cx="12" cy="12" r="5"/>'
        '<line x1="12" y1="1" x2="12" y2="3"/><line x1="12" y1="21" x2="12" y2="23"/>'
        '<line x1="4.22" y1="4.22" x2="5.64" y2="5.64"/><line x1="18.36" y1="18.36" x2="19.78" y2="19.78"/>'
        '<line x1="1" y1="12" x2="3" y2="12"/><line x1="21" y1="12" x2="23" y2="12"/>'
        '<line x1="4.22" y1="19.78" x2="5.64" y2="18.36"/><line x1="18.36" y1="5.64" x2="19.78" y2="4.22"/>'
    ),
    "moon": '<path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/>',
    "refresh": (
        '<polyline points="23 4 23 10 17 10"/>'
        '<path d="M20.49 15a9 9 0 1 1-2.12-9.36L23 10"/>'
    ),
    "close": '<line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>',
    "star": '<polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/>',
    "send": '<line x1="22" y1="2" x2="11" y2="13"/><polygon points="22 2 15 22 11 13 2 9 22 2"/>',
    "save": '<path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/>',
    "info": (
        '<circle cx="12" cy="12" r="10"/>'
        '<line x1="12" y1="16" x2="12" y2="12"/><line x1="12" y1="8" x2="12.01" y2="8"/>'
    ),
}

_PIXMAP_CACHE: dict[tuple[str, str, int], QPixmap] = {}


def svg_pixmap(name: str, color: str = "#1D4ED8", size: int = 18) -> QPixmap:
    """Render a crisp High-DPI QPixmap from a named vector icon."""
    key = (name, color, size)
    cached = _PIXMAP_CACHE.get(key)
    if cached is not None:
        return cached

    inner = _SVG_PATHS.get(name, _SVG_PATHS["info"])
    svg_xml = (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" '
        f'fill="none" stroke="{color}" stroke-width="2" '
        f'stroke-linecap="round" stroke-linejoin="round">{inner}</svg>'
    )
    dpr = 2.0
    px_size = int(size * dpr)
    pixmap = QPixmap(px_size, px_size)
    pixmap.fill(Qt.GlobalColor.transparent)

    renderer = QSvgRenderer(QByteArray(svg_xml.encode("utf-8")))
    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    renderer.render(painter, QRectF(0, 0, px_size, px_size))
    painter.end()

    pixmap.setDevicePixelRatio(dpr)
    _PIXMAP_CACHE[key] = pixmap
    return pixmap


def svg_icon(name: str, color: str = "#1D4ED8", size: int = 18) -> QIcon:
    """Wrap svg_pixmap into a QIcon."""
    return QIcon(svg_pixmap(name, color, size))


def build_stylesheet(p: ThemePalette) -> str:
    """Compile a cohesive executive Qt Stylesheet (QSS) from semantic palette tokens."""
    return f"""
    QMainWindow, QWidget#AppCanvas {{
        background-color: {p.bg_canvas};
        color: {p.text_primary};
        font-family: "{UI_FONT_FAMILY}";
    }}
    QDialog {{
        background-color: {p.bg_surface};
        color: {p.text_primary};
        font-family: "{UI_FONT_FAMILY}";
    }}
    QLabel {{
        color: {p.text_primary};
        background: transparent;
    }}
    QLabel[role="muted"] {{
        color: {p.text_muted};
    }}
    QLabel[role="secondary"] {{
        color: {p.text_secondary};
    }}
    QLabel[role="sectionTitle"] {{
        color: {p.text_primary};
        font-size: 15px;
        font-weight: 700;
    }}
    QLabel[role="eyebrow"] {{
        color: {p.text_muted};
        font-size: 11px;
        font-weight: 700;
        letter-spacing: 0.6px;
    }}

    /* Left Navigation Rail */
    QFrame#NavRail {{
        background-color: {p.bg_rail};
        border-right: 1px solid {p.rail_border};
    }}
    QPushButton[navItem="true"] {{
        background-color: transparent;
        color: {p.rail_text_muted};
        border: none;
        border-radius: 8px;
        padding: 10px 14px;
        text-align: left;
        font-size: 13px;
        font-weight: 600;
    }}
    QPushButton[navItem="true"]:hover {{
        background-color: {p.bg_rail_hover};
        color: {p.rail_text};
    }}
    QPushButton[navItem="true"]:checked {{
        background-color: {p.bg_rail_active};
        color: #FFFFFF;
    }}

    /* Top Header Bar */
    QFrame#TopHeader {{
        background-color: {p.bg_surface};
        border-bottom: 1px solid {p.border_subtle};
    }}

    /* Surface Cards */
    QFrame[card="true"] {{
        background-color: {p.bg_surface};
        border: 1px solid {p.border_subtle};
        border-radius: 12px;
    }}
    QFrame[card="subtle"] {{
        background-color: {p.bg_surface_alt};
        border: 1px solid {p.border_subtle};
        border-radius: 10px;
    }}
    QFrame[card="dropzone"] {{
        background-color: {p.bg_surface};
        border: 1.5px solid {p.border_strong};
        border-radius: 12px;
    }}
    QFrame[card="dropzone"][dragActive="true"] {{
        background-color: {p.accent_soft_bg};
        border: 2px dashed {p.accent_primary};
    }}
    QFrame#InspectorDrawer {{
        background-color: {p.bg_surface};
        border-left: 1px solid {p.border_strong};
    }}

    /* Buttons Hierarchy */
    QPushButton {{
        background-color: {p.bg_surface};
        color: {p.text_primary};
        border: 1px solid {p.border_strong};
        border-radius: 8px;
        padding: 7px 14px;
        font-size: 12.5px;
        font-weight: 600;
    }}
    QPushButton:hover {{
        background-color: {p.bg_hover};
        border-color: {p.text_muted};
    }}
    QPushButton:pressed {{
        background-color: {p.border_subtle};
    }}
    QPushButton:disabled {{
        color: {p.text_muted};
        background-color: {p.bg_surface_alt};
        border-color: {p.border_subtle};
    }}

    QPushButton[variant="primary"] {{
        background-color: {p.accent_primary};
        color: #FFFFFF;
        border: 1px solid {p.accent_primary};
        font-size: 13.5px;
        font-weight: 700;
        padding: 10px 20px;
    }}
    QPushButton[variant="primary"]:hover {{
        background-color: {p.accent_hover};
        border-color: {p.accent_hover};
    }}
    QPushButton[variant="primary"]:pressed {{
        background-color: {p.accent_pressed};
    }}
    QPushButton[variant="primary"]:disabled {{
        background-color: {p.border_strong};
        border-color: {p.border_strong};
        color: {p.bg_surface};
    }}

    QPushButton[variant="danger"] {{
        background-color: {p.danger_bg};
        color: {p.danger_fg};
        border: 1px solid {p.danger_border};
        font-weight: 700;
    }}
    QPushButton[variant="danger"]:hover {{
        background-color: {p.danger_border};
    }}

    QPushButton[variant="soft"] {{
        background-color: {p.accent_soft_bg};
        color: {p.accent_soft_fg};
        border: 1px solid transparent;
    }}
    QPushButton[variant="soft"]:hover {{
        border-color: {p.accent_primary};
    }}

    QPushButton[chip="true"] {{
        border-radius: 14px;
        padding: 4px 12px;
        font-size: 12px;
        font-weight: 600;
        background-color: {p.bg_surface_alt};
        color: {p.text_secondary};
        border: 1px solid {p.border_subtle};
    }}
    QPushButton[chip="true"]:hover {{
        background-color: {p.bg_hover};
    }}
    QPushButton[chip="true"]:checked {{
        background-color: {p.accent_primary};
        color: #FFFFFF;
        border-color: {p.accent_primary};
    }}

    /* Form Controls */
    QLineEdit, QDateEdit, QDoubleSpinBox, QSpinBox, QComboBox {{
        background-color: {p.bg_input};
        color: {p.text_primary};
        border: 1px solid {p.border_strong};
        border-radius: 8px;
        padding: 6px 10px;
        font-size: 12.5px;
        min-height: 22px;
    }}
    QLineEdit:focus, QDateEdit:focus, QDoubleSpinBox:focus, QSpinBox:focus, QComboBox:focus {{
        border: 1.5px solid {p.border_focus};
        background-color: {p.bg_surface};
    }}
    QComboBox::drop-down, QDateEdit::drop-down {{
        border: none;
        width: 24px;
    }}
    QAbstractSpinBox::up-button {{
        subcontrol-origin: border;
        subcontrol-position: top right;
        width: 20px;
        border-left: 1px solid {p.border_subtle};
        border-bottom: 1px solid {p.border_subtle};
        border-top-right-radius: 7px;
        background-color: {p.bg_surface_alt};
    }}
    QAbstractSpinBox::down-button {{
        subcontrol-origin: border;
        subcontrol-position: bottom right;
        width: 20px;
        border-left: 1px solid {p.border_subtle};
        border-bottom-right-radius: 7px;
        background-color: {p.bg_surface_alt};
    }}
    QAbstractSpinBox::up-button:hover, QAbstractSpinBox::down-button:hover {{
        background-color: {p.bg_hover};
    }}
    QAbstractSpinBox::up-arrow {{
        width: 0px;
        height: 0px;
        border-left: 4px solid transparent;
        border-right: 4px solid transparent;
        border-bottom: 5px solid {p.text_secondary};
    }}
    QAbstractSpinBox::down-arrow {{
        width: 0px;
        height: 0px;
        border-left: 4px solid transparent;
        border-right: 4px solid transparent;
        border-top: 5px solid {p.text_secondary};
    }}
    QPlainTextEdit {{
        background-color: {p.bg_input};
        color: {p.text_primary};
        border: 1px solid {p.border_subtle};
        border-radius: 8px;
        padding: 8px;
        font-family: "{MONO_FONT_FAMILY}";
        font-size: 12px;
    }}

    /* Tables */
    QTableView {{
        background-color: {p.bg_surface};
        alternate-background-color: {p.bg_surface_alt};
        color: {p.text_primary};
        border: 1px solid {p.border_subtle};
        border-radius: 10px;
        gridline-color: {p.border_subtle};
        selection-background-color: {p.accent_soft_bg};
        selection-color: {p.text_primary};
        font-size: 12.5px;
    }}
    QHeaderView::section {{
        background-color: {p.bg_surface_alt};
        color: {p.text_secondary};
        font-weight: 700;
        font-size: 11.5px;
        padding: 8px 10px;
        border: none;
        border-bottom: 1px solid {p.border_strong};
        border-right: 1px solid {p.border_subtle};
    }}

    /* ScrollAreas & ScrollBars */
    QScrollArea {{
        background: transparent;
        border: none;
    }}
    QScrollBar:vertical {{
        background: transparent;
        width: 10px;
        margin: 2px;
    }}
    QScrollBar::handle:vertical {{
        background: {p.border_strong};
        border-radius: 4px;
        min-height: 28px;
    }}
    QScrollBar::handle:vertical:hover {{
        background: {p.text_muted};
    }}
    QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
        height: 0px;
    }}
    QScrollBar:horizontal {{
        background: transparent;
        height: 10px;
        margin: 2px;
    }}
    QScrollBar::handle:horizontal {{
        background: {p.border_strong};
        border-radius: 4px;
        min-width: 28px;
    }}
    QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{
        width: 0px;
    }}

    /* Progress Bar */
    QProgressBar {{
        background-color: {p.bg_hover};
        border: none;
        border-radius: 5px;
        min-height: 10px;
        max-height: 10px;
        text-align: center;
    }}
    QProgressBar::chunk {{
        background-color: {p.accent_primary};
        border-radius: 5px;
    }}

    /* Tooltips */
    QToolTip {{
        background-color: #0F172A;
        color: #F8FAFC;
        border: 1px solid #334155;
        border-radius: 6px;
        padding: 6px 10px;
        font-size: 12px;
    }}
    """
