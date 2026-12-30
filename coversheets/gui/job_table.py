"""Job table model and view for the Qt GUI."""

from __future__ import annotations

from collections.abc import Sequence

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt, Signal
from PySide6.QtGui import QBrush, QColor, QPainter, QPalette, QPen
from PySide6.QtWidgets import (
    QAbstractItemView,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QPushButton,
    QStackedWidget,
    QStyle,
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from coversheets.cover import cover_label_from_filename
from coversheets.gui.copy import truncate_middle
from coversheets.gui.theme import TABLE_ROW_HEIGHT, active_colors, set_button_role
from coversheets.process import JobItem

COL_INCLUDE = 0
COL_FILE = 1
COL_LABEL = 2
COL_FOLDER = 3
HEADERS = ("Include", "PDF file", "Cover title", "Location")


class CoverTitleDelegate(QStyledItemDelegate):
    """Draw a faint underline so Cover title looks editable."""

    def paint(self, painter: QPainter, option: QStyleOptionViewItem, index: QModelIndex) -> None:
        super().paint(painter, option, index)
        if not index.isValid():
            return
        hovered = bool(option.state & QStyle.StateFlag.State_MouseOver)
        selected = bool(option.state & QStyle.StateFlag.State_Selected)
        colors = active_colors()
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, False)
        cue = QColor(colors["accent"] if hovered or selected else colors["muted"])
        cue.setAlpha(180 if hovered or selected else 110)
        pen = QPen(cue)
        pen.setStyle(Qt.PenStyle.DotLine)
        painter.setPen(pen)
        rect = option.rect.adjusted(10, 0, -10, -6)
        painter.drawLine(rect.bottomLeft(), rect.bottomRight())
        painter.restore()


class JobTableModel(QAbstractTableModel):
    """Table model over a list of JobItem rows."""

    jobs_changed = Signal()

    def __init__(self, jobs: Sequence[JobItem] | None = None) -> None:
        super().__init__()
        self._jobs: list[JobItem] = list(jobs or [])

    @property
    def jobs(self) -> list[JobItem]:
        return self._jobs

    def set_jobs(self, jobs: Sequence[JobItem]) -> None:
        self.beginResetModel()
        self._jobs = list(jobs)
        self.endResetModel()
        self.jobs_changed.emit()

    def rowCount(self, parent: QModelIndex = QModelIndex()) -> int:  # noqa: N802
        if parent.isValid():
            return 0
        return len(self._jobs)

    def columnCount(self, parent: QModelIndex = QModelIndex()) -> int:  # noqa: N802
        if parent.isValid():
            return 0
        return 4

    def headerData(  # noqa: N802
        self,
        section: int,
        orientation: Qt.Orientation,
        role: int = Qt.ItemDataRole.DisplayRole,
    ):
        if (
            orientation == Qt.Orientation.Horizontal
            and role == Qt.ItemDataRole.DisplayRole
            and 0 <= section < len(HEADERS)
        ):
            return HEADERS[section]
        return None

    def flags(self, index: QModelIndex) -> Qt.ItemFlag:
        if not index.isValid():
            return Qt.ItemFlag.NoItemFlags
        flags = Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
        if index.column() == COL_INCLUDE:
            flags |= Qt.ItemFlag.ItemIsUserCheckable
        if index.column() == COL_LABEL:
            flags |= Qt.ItemFlag.ItemIsEditable
        return flags

    def data(self, index: QModelIndex, role: int = Qt.ItemDataRole.DisplayRole):
        if not index.isValid() or not (0 <= index.row() < len(self._jobs)):
            return None
        job = self._jobs[index.row()]
        column = index.column()
        if column == COL_INCLUDE:
            if role == Qt.ItemDataRole.CheckStateRole:
                return (
                    Qt.CheckState.Checked if job.include else Qt.CheckState.Unchecked
                )
            return None
        if role == Qt.ItemDataRole.ForegroundRole and column == COL_FOLDER:
            return QBrush(QColor(active_colors()["muted"]))
        if role == Qt.ItemDataRole.ToolTipRole and column == COL_LABEL:
            return "Click to edit the cover title"
        if role not in (
            Qt.ItemDataRole.DisplayRole,
            Qt.ItemDataRole.EditRole,
            Qt.ItemDataRole.ToolTipRole,
        ):
            return None
        if column == COL_FILE:
            return job.source.name
        if column == COL_LABEL:
            return job.label
        if column == COL_FOLDER:
            path = str(job.source.parent)
            if role == Qt.ItemDataRole.ToolTipRole:
                return path
            return truncate_middle(path, 28)
        return None

    def setData(  # noqa: N802
        self, index: QModelIndex, value: object, role: int = Qt.ItemDataRole.EditRole
    ) -> bool:
        if not index.isValid() or not (0 <= index.row() < len(self._jobs)):
            return False
        job = self._jobs[index.row()]
        if index.column() == COL_INCLUDE and role == Qt.ItemDataRole.CheckStateRole:
            job.include = Qt.CheckState(value) == Qt.CheckState.Checked
            self.dataChanged.emit(index, index, [role])
            self.jobs_changed.emit()
            return True
        if index.column() == COL_LABEL and role == Qt.ItemDataRole.EditRole:
            text = str(value).strip()
            if not text:
                text = cover_label_from_filename(job.source)
            job.label = text
            self.dataChanged.emit(
                index,
                index,
                [Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.EditRole],
            )
            self.jobs_changed.emit()
            return True
        return False

    def include_all(self, include: bool) -> None:
        if not self._jobs:
            return
        for job in self._jobs:
            job.include = include
        top = self.index(0, COL_INCLUDE)
        bottom = self.index(len(self._jobs) - 1, COL_INCLUDE)
        self.dataChanged.emit(top, bottom, [Qt.ItemDataRole.CheckStateRole])
        self.jobs_changed.emit()

    def reset_labels(self, rows: Sequence[int] | None = None) -> None:
        targets = list(rows) if rows else list(range(len(self._jobs)))
        for row in targets:
            if 0 <= row < len(self._jobs):
                job = self._jobs[row]
                job.label = cover_label_from_filename(job.source)
        if self._jobs:
            top = self.index(0, COL_LABEL)
            bottom = self.index(len(self._jobs) - 1, COL_LABEL)
            self.dataChanged.emit(
                top,
                bottom,
                [Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.EditRole],
            )
            self.jobs_changed.emit()

    def remove_rows(self, rows: Sequence[int]) -> None:
        for row in sorted({r for r in rows if 0 <= r < len(self._jobs)}, reverse=True):
            self.beginRemoveRows(QModelIndex(), row, row)
            del self._jobs[row]
            self.endRemoveRows()
        self.jobs_changed.emit()

    def refresh_theme(self) -> None:
        if not self._jobs:
            return
        top = self.index(0, 0)
        bottom = self.index(len(self._jobs) - 1, self.columnCount() - 1)
        self.dataChanged.emit(top, bottom, [Qt.ItemDataRole.ForegroundRole])


class JobTableWidget(QWidget):
    """Empty state or editable job table."""

    jobs_changed = Signal()
    selection_changed = Signal()
    open_folder_requested = Signal()
    add_pdfs_requested = Signal()

    def __init__(self, empty_blurb: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.model = JobTableModel()
        self.model.jobs_changed.connect(self.jobs_changed)

        self.stack = QStackedWidget(self)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(self.stack)

        empty = QWidget()
        empty.setObjectName("dropWell")
        empty_layout = QVBoxLayout(empty)
        empty_layout.setContentsMargins(28, 28, 28, 28)
        empty_layout.setSpacing(10)
        empty_layout.addStretch(1)
        title = QLabel("No PDFs yet")
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        font = title.font()
        font.setPointSize(16)
        font.setBold(True)
        title.setFont(font)
        empty_layout.addWidget(title)
        self._blurb = QLabel(empty_blurb)
        self._blurb.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self._blurb.setWordWrap(True)
        self._blurb.setProperty("role", "muted")
        empty_layout.addWidget(self._blurb)
        btn_row = QWidget()
        btn_layout = QHBoxLayout(btn_row)
        btn_layout.setContentsMargins(0, 8, 0, 0)
        btn_layout.addStretch(1)
        open_btn = QPushButton("Open a folder of PDFs")
        add_btn = QPushButton("Choose PDF files")
        set_button_role(open_btn, "primary")
        set_button_role(add_btn, "secondary")
        open_btn.clicked.connect(self.open_folder_requested)
        add_btn.clicked.connect(self.add_pdfs_requested)
        btn_layout.addWidget(open_btn)
        btn_layout.addWidget(add_btn)
        btn_layout.addStretch(1)
        empty_layout.addWidget(btn_row)
        empty_layout.addStretch(2)

        self.table = QTableView()
        self.table.setModel(self.model)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setVisible(False)
        self.table.verticalHeader().setDefaultSectionSize(TABLE_ROW_HEIGHT)
        self.table.verticalHeader().setMinimumSectionSize(28)
        self.table.setShowGrid(False)
        self.table.setMouseTracking(True)
        self.table.viewport().setMouseTracking(True)
        self.table.setItemDelegateForColumn(COL_LABEL, CoverTitleDelegate(self.table))
        header = self.table.horizontalHeader()
        header.setHighlightSections(False)
        header.setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        header.setSectionResizeMode(COL_INCLUDE, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(COL_FILE, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(COL_LABEL, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(COL_FOLDER, QHeaderView.ResizeMode.Interactive)
        self.table.setColumnWidth(COL_FOLDER, 148)
        self.table.selectionModel().selectionChanged.connect(
            lambda *_: self.selection_changed.emit()
        )
        self.model.dataChanged.connect(self._on_label_edited)

        self.stack.addWidget(empty)
        self.stack.addWidget(self.table)
        self._show_empty(True)
        self.refresh_theme()

    def set_empty_blurb(self, text: str) -> None:
        self._blurb.setText(text)

    def refresh_theme(self) -> None:
        self.model.refresh_theme()
        colors = active_colors()
        palette = self.table.palette()
        palette.setColor(QPalette.ColorRole.Highlight, QColor(colors["selection"]))
        palette.setColor(QPalette.ColorRole.HighlightedText, QColor(colors["text"]))
        self.table.setPalette(palette)
        self.table.viewport().update()

    @property
    def jobs(self) -> list[JobItem]:
        return self.model.jobs

    def set_jobs(self, jobs: Sequence[JobItem]) -> None:
        self.model.set_jobs(jobs)
        self._show_empty(not jobs)
        if jobs:
            self.table.selectRow(0)
        self.selection_changed.emit()

    def selected_rows(self) -> list[int]:
        rows = {index.row() for index in self.table.selectionModel().selectedRows()}
        return sorted(rows)

    def current_row(self) -> int | None:
        index = self.table.currentIndex()
        if index.isValid():
            return index.row()
        rows = self.selected_rows()
        return rows[-1] if rows else None

    def select_all_rows(self) -> None:
        self.table.selectAll()

    def _show_empty(self, empty: bool) -> None:
        self.stack.setCurrentIndex(0 if empty else 1)

    def _on_label_edited(self, *_args: object) -> None:
        self.selection_changed.emit()
