"""Qt appearance helpers for the desktop GUI."""

from __future__ import annotations

import tempfile
from pathlib import Path

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QBrush, QColor, QPainter, QPalette, QPen, QPixmap
from PySide6.QtWidgets import QApplication

APPEARANCE_MODES = ("System", "Light", "Dark")
DEFAULT_WINDOW_GEOMETRY = "1100x740"
MIN_WINDOW_WIDTH = 960
MIN_WINDOW_HEIGHT = 680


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


def _light_palette() -> QPalette:
    palette = QPalette()
    palette.setColor(QPalette.ColorRole.Window, QColor("#f4f5f7"))
    palette.setColor(QPalette.ColorRole.WindowText, QColor("#1c1f24"))
    palette.setColor(QPalette.ColorRole.Base, QColor("#ffffff"))
    palette.setColor(QPalette.ColorRole.AlternateBase, QColor("#eef1f5"))
    palette.setColor(QPalette.ColorRole.Text, QColor("#1c1f24"))
    palette.setColor(QPalette.ColorRole.Button, QColor("#e6e9ee"))
    palette.setColor(QPalette.ColorRole.ButtonText, QColor("#1c1f24"))
    palette.setColor(QPalette.ColorRole.Highlight, QColor("#2f6fed"))
    palette.setColor(QPalette.ColorRole.HighlightedText, QColor("#ffffff"))
    palette.setColor(QPalette.ColorRole.ToolTipBase, QColor("#ffffff"))
    palette.setColor(QPalette.ColorRole.ToolTipText, QColor("#1c1f24"))
    palette.setColor(QPalette.ColorRole.PlaceholderText, QColor("#6b7280"))
    return palette


def _dark_palette() -> QPalette:
    palette = QPalette()
    palette.setColor(QPalette.ColorRole.Window, QColor("#1e2228"))
    palette.setColor(QPalette.ColorRole.WindowText, QColor("#e8eaed"))
    palette.setColor(QPalette.ColorRole.Base, QColor("#161a1f"))
    palette.setColor(QPalette.ColorRole.AlternateBase, QColor("#252a31"))
    palette.setColor(QPalette.ColorRole.Text, QColor("#e8eaed"))
    palette.setColor(QPalette.ColorRole.Button, QColor("#2b313a"))
    palette.setColor(QPalette.ColorRole.ButtonText, QColor("#e8eaed"))
    palette.setColor(QPalette.ColorRole.Highlight, QColor("#4c8dff"))
    palette.setColor(QPalette.ColorRole.HighlightedText, QColor("#0b1220"))
    palette.setColor(QPalette.ColorRole.ToolTipBase, QColor("#2b313a"))
    palette.setColor(QPalette.ColorRole.ToolTipText, QColor("#e8eaed"))
    palette.setColor(QPalette.ColorRole.PlaceholderText, QColor("#9aa3af"))
    palette.setColor(QPalette.ColorRole.Mid, QColor("#9aa3af"))
    palette.setColor(QPalette.ColorRole.Dark, QColor("#6b7280"))
    palette.setColor(QPalette.ColorRole.Light, QColor("#3a414c"))
    palette.setColor(QPalette.ColorRole.Shadow, QColor("#0b0d10"))
    return palette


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


def _indicator_stylesheet(*, dark: bool) -> str:
    """Keep checkbox and radio marks visible against Light or Dark palettes."""
    if dark:
        border = "#c5ced9"
        checked = "#4c8dff"
        text = "#e8eaed"
        window = "#1e2228"
        base = "#161a1f"
        button = "#2b313a"
    else:
        border = "#4b5563"
        checked = "#2f6fed"
        text = "#1c1f24"
        window = "#f4f5f7"
        base = "#ffffff"
        button = "#e6e9ee"
    icons = _indicator_urls(dark=dark)
    return f"""
        QWidget {{
            color: {text};
        }}
        QMainWindow, QDialog {{
            background: {window};
        }}
        QLineEdit, QComboBox, QPlainTextEdit, QTableView {{
            background: {base};
            color: {text};
            selection-background-color: {checked};
        }}
        QPushButton {{
            background: {button};
            color: {text};
            border: 1px solid {border};
            padding: 4px 10px;
        }}
        QCheckBox, QRadioButton {{
            color: {text};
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
            background: {button};
            color: {text};
            padding: 4px;
            border: 0px;
        }}
    """


def apply_appearance(mode: str | None = "System") -> str:
    """Apply System / Light / Dark to the running QApplication."""
    normalized = normalize_appearance_mode(mode)
    app = QApplication.instance()
    if app is None:
        return normalized
    if app.style() is None or app.style().objectName().lower() != "fusion":
        app.setStyle("Fusion")
    if normalized == "Light":
        app.setPalette(_light_palette())
        app.setStyleSheet(_indicator_stylesheet(dark=False))
    elif normalized == "Dark":
        app.setPalette(_dark_palette())
        app.setStyleSheet(_indicator_stylesheet(dark=True))
    else:
        app.setPalette(app.style().standardPalette())
        app.setStyleSheet("")
    return normalized
