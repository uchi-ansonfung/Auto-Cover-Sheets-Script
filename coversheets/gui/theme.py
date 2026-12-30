"""Qt appearance helpers for the desktop GUI."""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QBrush, QColor, QFont, QPainter, QPalette, QPen, QPixmap
from PySide6.QtWidgets import QApplication, QWidget

APPEARANCE_MODES = ("System", "Light", "Dark")
DEFAULT_WINDOW_GEOMETRY = "1100x740"
MIN_WINDOW_WIDTH = 960
MIN_WINDOW_HEIGHT = 680

WINDOW_MARGIN = 16
LAYOUT_SPACING = 11
BODY_POINT_SIZE = 10
BUTTON_RADIUS = 6
TABLE_ROW_HEIGHT = 30

_ACTIVE_COLORS: dict[str, str] = {}
_ACTIVE_DARK = False
_ACTIVE_MODE = "System"


def normalize_appearance_mode(mode: str | None) -> str:
    """Return a valid appearance mode name."""
    text = (mode or "System").strip().title()
    if text not in APPEARANCE_MODES:
        return "System"
    return text


def parse_window_geometry(raw: str | None) -> tuple[int, int, int | None, int | None]:
    """
    Parse Tk-style geometry ``WxH`` or ``WxH+X+Y``.

    Old CustomTkinter prefs use this format. Invalid values fall back to the
    default size.
    """
    text = (raw or "").strip() or DEFAULT_WINDOW_GEOMETRY
    width, height = 1100, 740
    x: int | None = None
    y: int | None = None
    try:
        size, *rest = text.replace("-", "+-").split("+")
        w_text, h_text = size.lower().split("x", 1)
        width = max(MIN_WINDOW_WIDTH, int(w_text))
        height = max(MIN_WINDOW_HEIGHT, int(h_text))
        coords = [part for part in rest if part != ""]
        if len(coords) >= 2:
            x = int(coords[0])
            y = int(coords[1])
    except (TypeError, ValueError):
        width, height = 1100, 740
        x = y = None
    return width, height, x, y


def format_window_geometry(width: int, height: int, x: int, y: int) -> str:
    """Return a Tk-compatible geometry string."""
    return f"{int(width)}x{int(height)}+{int(x)}+{int(y)}"


def _light_tokens() -> dict[str, str]:
    return {
        "window": "#f4f5f7",
        "window_text": "#1c1f24",
        "base": "#ffffff",
        "alt_base": "#eef1f5",
        "text": "#1c1f24",
        "muted": "#6b7280",
        "button": "#e8ebf0",
        "button_hover": "#dde2ea",
        "button_text": "#1c1f24",
        "accent": "#2f6fed",
        "accent_hover": "#2563d9",
        "accent_text": "#ffffff",
        "highlight_text": "#ffffff",
        "border": "#d5dae2",
        "well": "#e6e9ef",
        "drop_well": "#f7f8fb",
        "header": "#f0f2f6",
        "selection": "#d6e4fc",
        "tooltip_base": "#ffffff",
        "tooltip_text": "#1c1f24",
        "input_border": "#c5ccd6",
        "disabled": "#9aa3af",
        "paper_edge": "#d0d5dd",
    }


def _dark_tokens() -> dict[str, str]:
    return {
        "window": "#1e2228",
        "window_text": "#e8eaed",
        "base": "#161a1f",
        "alt_base": "#252a31",
        "text": "#e8eaed",
        "muted": "#9aa3af",
        "button": "#2b313a",
        "button_hover": "#353c47",
        "button_text": "#e8eaed",
        "accent": "#4c8dff",
        "accent_hover": "#6aa0ff",
        "accent_text": "#0b1220",
        "highlight_text": "#0b1220",
        "border": "#3a414c",
        "well": "#14181d",
        "drop_well": "#1a1f26",
        "header": "#22272e",
        "selection": "#24344f",
        "tooltip_base": "#2b313a",
        "tooltip_text": "#e8eaed",
        "input_border": "#4b5563",
        "disabled": "#6b7280",
        "paper_edge": "#4b5563",
    }


def active_colors() -> dict[str, str]:
    """Return the color tokens for the currently applied appearance."""
    if _ACTIVE_COLORS:
        return dict(_ACTIVE_COLORS)
    return _light_tokens()


def active_is_dark() -> bool:
    """True when the applied appearance uses the Dark token set."""
    return _ACTIVE_DARK


def active_appearance_mode() -> str:
    """Return the last applied System / Light / Dark mode name."""
    return _ACTIVE_MODE


def _palette_from_tokens(tokens: dict[str, str], *, dark: bool) -> QPalette:
    palette = QPalette()
    palette.setColor(QPalette.ColorRole.Window, QColor(tokens["window"]))
    palette.setColor(QPalette.ColorRole.WindowText, QColor(tokens["window_text"]))
    palette.setColor(QPalette.ColorRole.Base, QColor(tokens["base"]))
    palette.setColor(QPalette.ColorRole.AlternateBase, QColor(tokens["alt_base"]))
    palette.setColor(QPalette.ColorRole.Text, QColor(tokens["text"]))
    palette.setColor(QPalette.ColorRole.Button, QColor(tokens["button"]))
    palette.setColor(QPalette.ColorRole.ButtonText, QColor(tokens["button_text"]))
    palette.setColor(QPalette.ColorRole.Highlight, QColor(tokens["accent"]))
    palette.setColor(QPalette.ColorRole.HighlightedText, QColor(tokens["highlight_text"]))
    palette.setColor(QPalette.ColorRole.ToolTipBase, QColor(tokens["tooltip_base"]))
    palette.setColor(QPalette.ColorRole.ToolTipText, QColor(tokens["tooltip_text"]))
    palette.setColor(QPalette.ColorRole.PlaceholderText, QColor(tokens["muted"]))
    palette.setColor(QPalette.ColorRole.Mid, QColor(tokens["muted"]))
    if dark:
        palette.setColor(QPalette.ColorRole.Dark, QColor("#6b7280"))
        palette.setColor(QPalette.ColorRole.Light, QColor("#3a414c"))
        palette.setColor(QPalette.ColorRole.Shadow, QColor("#0b0d10"))
    return palette


def _system_prefers_dark(app: QApplication) -> bool:
    palette = app.style().standardPalette() if app.style() is not None else app.palette()
    return palette.color(QPalette.ColorRole.Window).lightness() < 140


def platform_ui_font() -> QFont:
    """Return a 10 pt platform UI font."""
    font = QFont()
    if sys.platform == "win32":
        families = ["Segoe UI", "Segoe UI Variable"]
    elif sys.platform == "darwin":
        families = ["SF Pro Text", "SF Pro", ".AppleSystemUIFont", "Helvetica Neue"]
    else:
        families = ["Noto Sans", "Inter", "Cantarell"]
    font.setFamilies(families)
    font.setPointSize(BODY_POINT_SIZE)
    return font


def refresh_style(widget: QWidget) -> None:
    """Re-apply stylesheet rules after a dynamic property change."""
    style = widget.style()
    if style is None:
        return
    style.unpolish(widget)
    style.polish(widget)
    widget.update()


def set_button_role(button: QWidget, role: str) -> None:
    """Mark a button as primary, secondary, toolbar, or disclosure."""
    button.setProperty("role", role)
    refresh_style(button)


def _icon_dir() -> Path:
    path = Path(tempfile.gettempdir()) / "coversheets-qt-indicators"
    path.mkdir(parents=True, exist_ok=True)
    return path


def _save_checkbox_icon(path: Path, *, checked: bool, dark: bool) -> None:
    pix = QPixmap(16, 16)
    pix.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pix)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    border = QColor("#d1d5db" if dark else "#4b5563")
    fill = QColor("#4c8dff" if checked else ("#11151a" if dark else "#ffffff"))
    if checked and not dark:
        fill = QColor("#2f6fed")
    painter.setPen(QPen(border, 1.2))
    painter.setBrush(QBrush(fill))
    painter.drawRoundedRect(QRectF(1.5, 1.5, 13, 13), 2, 2)
    if checked:
        painter.setPen(QPen(QColor("#ffffff"), 1.8))
        painter.drawLine(4, 8, 7, 12)
        painter.drawLine(7, 12, 12, 4)
    painter.end()
    pix.save(str(path), "PNG")


def _save_radio_icon(path: Path, *, checked: bool, dark: bool) -> None:
    pix = QPixmap(16, 16)
    pix.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pix)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    border = QColor("#d1d5db" if dark else "#4b5563")
    fill = QColor("#11151a" if dark else "#ffffff")
    painter.setPen(QPen(border, 1.2))
    painter.setBrush(QBrush(fill))
    painter.drawEllipse(QRectF(1.5, 1.5, 13, 13))
    if checked:
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QBrush(QColor("#4c8dff" if dark else "#2f6fed")))
        painter.drawEllipse(QRectF(5, 5, 6, 6))
    painter.end()
    pix.save(str(path), "PNG")


def _indicator_urls(*, dark: bool) -> dict[str, str]:
    folder = _icon_dir()
    suffix = "dark" if dark else "light"
    files = {
        "check_off": folder / f"check-off-{suffix}.png",
        "check_on": folder / f"check-on-{suffix}.png",
        "radio_off": folder / f"radio-off-{suffix}.png",
        "radio_on": folder / f"radio-on-{suffix}.png",
    }
    _save_checkbox_icon(files["check_off"], checked=False, dark=dark)
    _save_checkbox_icon(files["check_on"], checked=True, dark=dark)
    _save_radio_icon(files["radio_off"], checked=False, dark=dark)
    _save_radio_icon(files["radio_on"], checked=True, dark=dark)
    return {key: path.as_posix() for key, path in files.items()}


def _app_stylesheet(tokens: dict[str, str], *, dark: bool) -> str:
    """Shared control stylesheet for System, Light, and Dark."""
    icons = _indicator_urls(dark=dark)
    return f"""
        QWidget {{
            color: {tokens["text"]};
            font-size: {BODY_POINT_SIZE}pt;
        }}
        QMainWindow, QDialog {{
            background: {tokens["window"]};
        }}
        QLabel {{
            color: {tokens["text"]};
            background: transparent;
        }}
        QLabel[role="muted"], QLabel[role="caption"], QLabel[role="example"] {{
            color: {tokens["muted"]};
        }}
        QLabel[role="section"] {{
            color: {tokens["muted"]};
            font-weight: 600;
        }}
        QLabel[role="step"][state="current"] {{
            color: {tokens["accent"]};
            font-weight: 700;
        }}
        QLabel[role="step"][state="done"] {{
            color: {tokens["text"]};
            font-weight: 600;
        }}
        QLabel[role="step"][state="later"] {{
            color: {tokens["muted"]};
            font-weight: 500;
        }}
        QLabel[role="stepArrow"] {{
            color: {tokens["muted"]};
        }}
        QLineEdit, QComboBox, QPlainTextEdit {{
            background: {tokens["base"]};
            color: {tokens["text"]};
            border: 1px solid {tokens["input_border"]};
            border-radius: {BUTTON_RADIUS}px;
            padding: 5px 8px;
            selection-background-color: {tokens["accent"]};
            selection-color: {tokens["highlight_text"]};
        }}
        QComboBox::drop-down {{
            border: 0px;
            width: 20px;
        }}
        QPushButton {{
            background: {tokens["button"]};
            color: {tokens["button_text"]};
            border: 1px solid transparent;
            border-radius: {BUTTON_RADIUS}px;
            padding: 6px 14px;
        }}
        QPushButton:hover {{
            background: {tokens["button_hover"]};
        }}
        QPushButton:disabled {{
            color: {tokens["disabled"]};
        }}
        QPushButton[role="primary"] {{
            background: {tokens["accent"]};
            color: {tokens["accent_text"]};
            border: 1px solid {tokens["accent"]};
            font-weight: 600;
            padding: 7px 16px;
        }}
        QPushButton[role="primary"]:hover {{
            background: {tokens["accent_hover"]};
            border-color: {tokens["accent_hover"]};
        }}
        QPushButton[role="primary"]:disabled {{
            background: {tokens["button"]};
            color: {tokens["disabled"]};
            border-color: {tokens["border"]};
        }}
        QPushButton[role="toolbar"], QPushButton[role="secondary"] {{
            background: {tokens["button"]};
            color: {tokens["button_text"]};
            border: 1px solid transparent;
            padding: 5px 12px;
        }}
        QPushButton[role="disclosure"] {{
            background: transparent;
            color: {tokens["accent"]};
            border: none;
            border-radius: 4px;
            padding: 2px 0px;
            text-align: left;
            font-weight: 600;
        }}
        QPushButton[role="disclosure"]:hover {{
            background: transparent;
            color: {tokens["accent_hover"]};
        }}
        QPushButton[role="help"] {{
            padding: 4px 0px;
            min-width: 28px;
            max-width: 32px;
        }}
        QCheckBox, QRadioButton {{
            color: {tokens["text"]};
            spacing: 6px;
        }}
        QCheckBox::indicator, QRadioButton::indicator,
        QTableView::indicator, QAbstractItemView::indicator {{
            width: 16px;
            height: 16px;
        }}
        QCheckBox::indicator:unchecked, QTableView::indicator:unchecked,
        QAbstractItemView::indicator:unchecked {{
            image: url({icons["check_off"]});
        }}
        QCheckBox::indicator:checked, QTableView::indicator:checked,
        QAbstractItemView::indicator:checked {{
            image: url({icons["check_on"]});
        }}
        QRadioButton::indicator:unchecked {{
            image: url({icons["radio_off"]});
        }}
        QRadioButton::indicator:checked {{
            image: url({icons["radio_on"]});
        }}
        QHeaderView::section {{
            background: {tokens["header"]};
            color: {tokens["muted"]};
            padding: 6px 8px;
            border: 0px;
            border-bottom: 1px solid {tokens["border"]};
            font-weight: 600;
        }}
        QTableView {{
            background: {tokens["base"]};
            alternate-background-color: {tokens["alt_base"]};
            color: {tokens["text"]};
            border: 1px solid {tokens["border"]};
            border-radius: 8px;
            gridline-color: transparent;
            selection-background-color: {tokens["selection"]};
            selection-color: {tokens["text"]};
            outline: none;
        }}
        QTableView::item {{
            padding: 4px 8px;
        }}
        QTableView::item:selected {{
            background: {tokens["selection"]};
            color: {tokens["text"]};
        }}
        QTableView::item:hover {{
            background: {tokens["alt_base"]};
        }}
        QWidget#dropWell {{
            background: {tokens["drop_well"]};
            border: 2px dashed {tokens["input_border"]};
            border-radius: 12px;
        }}
        QWidget#previewWell {{
            background: {tokens["well"]};
            border: 1px solid {tokens["border"]};
            border-radius: 10px;
        }}
        QLabel#previewPaper {{
            background: #ffffff;
            color: #1c1f24;
            border: 1px solid {tokens["paper_edge"]};
            border-radius: 2px;
        }}
        QLabel#previewPaper[empty="true"] {{
            background: {tokens["well"]};
            color: {tokens["muted"]};
            border: none;
        }}
        QProgressBar {{
            background: {tokens["button"]};
            border: none;
            border-radius: 5px;
            min-height: 10px;
            max-height: 10px;
            text-align: center;
        }}
        QProgressBar::chunk {{
            background: {tokens["accent"]};
            border-radius: 5px;
        }}
        QSplitter::handle {{
            background: transparent;
            width: 8px;
        }}
        QToolTip {{
            background: {tokens["tooltip_base"]};
            color: {tokens["tooltip_text"]};
            border: 1px solid {tokens["border"]};
            padding: 4px 6px;
        }}
    """


def apply_appearance(mode: str | None = "System") -> str:
    """Apply System / Light / Dark to the running QApplication."""
    global _ACTIVE_COLORS, _ACTIVE_DARK, _ACTIVE_MODE
    normalized = normalize_appearance_mode(mode)
    app = QApplication.instance()
    if app is None:
        return normalized
    if app.style() is None or app.style().objectName().lower() != "fusion":
        app.setStyle("Fusion")
    app.setFont(platform_ui_font())
    if normalized == "Dark":
        dark = True
    elif normalized == "Light":
        dark = False
    else:
        dark = _system_prefers_dark(app)
    tokens = _dark_tokens() if dark else _light_tokens()
    _ACTIVE_COLORS = tokens
    _ACTIVE_DARK = dark
    _ACTIVE_MODE = normalized
    app.setPalette(_palette_from_tokens(tokens, dark=dark))
    app.setStyleSheet(_app_stylesheet(tokens, dark=dark))
    return normalized
