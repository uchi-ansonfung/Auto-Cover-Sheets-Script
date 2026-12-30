"""Cover preview: mock card, or a raster of the real cover when possible."""

from __future__ import annotations

from PySide6.QtCore import QRect, Qt
from PySide6.QtGui import QImage, QPixmap
from PySide6.QtWidgets import QLabel, QVBoxLayout, QWidget

from coversheets.cover import (
    DEFAULT_VERTICAL_POSITION,
    create_cover_sheet,
    normalize_vertical_position,
    preview_rely_for_position,
)
from coversheets.gui.theme import refresh_style

LETTER_ASPECT = 11.0 / 8.5


def pypdfium2_available() -> bool:
    """True when cover pages can be rasterized."""
    try:
        import pypdfium2  # noqa: F401
    except Exception:
        return False
    return True


def rasterize_cover_page(
    title: str,
    *,
    vertical_position: str = DEFAULT_VERTICAL_POSITION,
    scale: float = 1.4,
) -> QImage | None:
    """Render the generated cover PDF to a QImage, or None if unavailable."""
    if not pypdfium2_available():
        return None
    try:
        import pypdfium2 as pdfium

        buffer = create_cover_sheet(title, vertical_position=vertical_position)
        pdf = pdfium.PdfDocument(buffer.getvalue())
        page = pdf[0]
        bitmap = page.render(scale=scale)
        pil = bitmap.to_pil().convert("RGB")
        data = pil.tobytes("raw", "RGB")
        image = QImage(
            data,
            pil.width,
            pil.height,
            pil.width * 3,
            QImage.Format.Format_RGB888,
        )
        return image.copy()
    except Exception:
        return None


class _PreviewWell(QWidget):
    """Muted surround that keeps a letter-sized paper page centered."""

    def __init__(self, page: QLabel, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("previewWell")
        self._page = page
        self._page.setParent(self)
        self.setMinimumSize(180, 240)

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        self.layout_page()

    def layout_page(self) -> None:
        pad = 14
        avail_w = max(40, self.width() - pad * 2)
        avail_h = max(40, self.height() - pad * 2)
        width = avail_w
        height = int(round(width * LETTER_ASPECT))
        if height > avail_h:
            height = avail_h
            width = int(round(height / LETTER_ASPECT))
        x = (self.width() - width) // 2
        y = (self.height() - height) // 2
        self._page.setGeometry(QRect(x, y, width, height))


class CoverPreview(QWidget):
    """Portrait preview of the selected cover title."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._title = ""
        self._filename = ""
        self._vertical_position = DEFAULT_VERTICAL_POSITION
        self._updating = False
        self._empty_list = True

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(8)
        heading = QLabel("Cover preview")
        font = heading.font()
        font.setBold(True)
        heading.setFont(font)
        layout.addWidget(heading)

        self._page = QLabel("Select a file to preview")
        self._page.setObjectName("previewPaper")
        self._page.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._page.setWordWrap(True)
        self._page.setProperty("empty", True)
        self._well = _PreviewWell(self._page)
        layout.addWidget(self._well, 1)

        self._caption = QLabel("")
        self._caption.setProperty("role", "caption")
        self._caption.setWordWrap(False)
        self._caption.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self._caption)
        self._apply_paper_state(empty=True)

    def set_list_empty(self, empty: bool) -> None:
        """Show a muted placeholder while the job list is empty."""
        self._empty_list = empty
        if empty:
            self.clear("Drop PDFs or a folder to preview a cover.")
        elif not self._title:
            self.clear("Select a file to preview its cover.")

    def refresh_theme(self) -> None:
        self._apply_paper_state(empty=not bool(self._title))
        if self._title:
            self.show_cover(title=self._title, filename=self._filename)

    def clear(self, message: str = "Select a file to preview its cover.") -> None:
        self._title = ""
        self._filename = ""
        self._page.setPixmap(QPixmap())
        self._page.setText(message)
        self._caption.setText("")
        self._apply_paper_state(empty=True)
        self._well.layout_page()

    def show_cover(self, *, title: str, filename: str = "") -> None:
        text = (title or "").strip() or "(empty title)"
        self._title = text
        self._filename = filename
        self._apply_paper_state(empty=False)
        self._well.layout_page()
        image = rasterize_cover_page(
            text, vertical_position=self._vertical_position
        )
        if image is not None:
            pix = QPixmap.fromImage(image)
            target = self._page.size()
            if target.width() < 40 or target.height() < 40:
                target = self._page.minimumSize()
            self._page.setPixmap(
                pix.scaled(
                    target,
                    Qt.AspectRatioMode.KeepAspectRatio,
                    Qt.TransformationMode.SmoothTransformation,
                )
            )
            self._page.setText("")
        else:
            self._page.setPixmap(QPixmap())
            rely = preview_rely_for_position(self._vertical_position)
            if rely < 0.4:
                self._page.setAlignment(
                    Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop
                )
                self._page.setContentsMargins(12, 28, 12, 12)
            else:
                self._page.setAlignment(Qt.AlignmentFlag.AlignCenter)
                self._page.setContentsMargins(12, 12, 12, 12)
            self._page.setText(text)
        self._caption.setText(filename)

    def set_vertical_position(self, vertical_position: str) -> None:
        self._vertical_position = normalize_vertical_position(vertical_position)
        if self._title:
            self.show_cover(title=self._title, filename=self._filename)

    def resizeEvent(self, event) -> None:  # noqa: N802
        super().resizeEvent(event)
        self._well.layout_page()
        if self._updating:
            return
        if self._title and self._page.pixmap() is not None and not self._page.pixmap().isNull():
            self._updating = True
            try:
                self.show_cover(title=self._title, filename=self._filename)
            finally:
                self._updating = False

    def _apply_paper_state(self, *, empty: bool) -> None:
        self._page.setProperty("empty", empty)
        refresh_style(self._page)
        if empty:
            self._page.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self._page.setContentsMargins(12, 12, 12, 12)
