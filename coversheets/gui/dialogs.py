"""Progress and completion dialogs for the Qt GUI."""

from __future__ import annotations

from collections.abc import Callable, Sequence
from pathlib import Path

from PySide6.QtWidgets import (
    QDialog,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from coversheets.gui.copy import done_headline
from coversheets.process import BatchResult
from coversheets.util import format_result_summary, open_in_file_manager


class ProgressWindow(QDialog):
    """Progress dialog shown while generating cover sheets."""

    def __init__(
        self,
        parent: QWidget | None = None,
        *,
        total: int,
        on_cancel: Callable[[], None] | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Creating cover sheets…")
        self.setModal(True)
        self.resize(520, 340)
        self._total = max(total, 1)
        self._on_cancel = on_cancel
        self._cancel_requested = False
        self._allow_close = False

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Please wait — cover pages are being added to your PDFs."))
        self.status_label = QLabel("Starting…")
        layout.addWidget(self.status_label)

        bar_row = QHBoxLayout()
        self.bar = QProgressBar()
        self.bar.setRange(0, self._total)
        self.bar.setValue(0)
        self.count_label = QLabel(f"0 / {total}")
        bar_row.addWidget(self.bar, 1)
        bar_row.addWidget(self.count_label)
        layout.addLayout(bar_row)

        layout.addWidget(QLabel("Progress"))
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        layout.addWidget(self.log, 1)

        btn_row = QHBoxLayout()
        btn_row.addWidget(QLabel("Cancel finishes the current file, then stops."))
        btn_row.addStretch(1)
        self.cancel_btn = QPushButton("Cancel")
        self.cancel_btn.clicked.connect(self._request_cancel)
        btn_row.addWidget(self.cancel_btn)
        layout.addLayout(btn_row)

    def force_close(self) -> None:
        self._allow_close = True
        self.close()

    def closeEvent(self, event) -> None:  # noqa: N802
        if self._allow_close:
            event.accept()
            return
        if self._cancel_requested:
            QMessageBox.information(
                self,
                "Stopping",
                "Already stopping after the current file.\n"
                "This window will close when that file finishes.",
            )
            event.ignore()
            return
        answer = QMessageBox.question(
            self,
            "Stop now?",
            "Stop after the current file finishes?\n\n"
            "Files already written will be kept.",
        )
        if answer == QMessageBox.StandardButton.Yes:
            self._request_cancel()
        event.ignore()

    def _request_cancel(self) -> None:
        if self._cancel_requested:
            return
        self._cancel_requested = True
        self.cancel_btn.setEnabled(False)
        self.cancel_btn.setText("Cancelling…")
        self.status_label.setText("Stopping after the current file…")
        self.append_log("Cancel requested — will stop after the current file.")
        if self._on_cancel is not None:
            self._on_cancel()

    def set_progress(self, current: int, total: int, name: str) -> None:
        total = max(total, 1)
        self._total = total
        self.bar.setRange(0, total)
        self.bar.setValue(max(current - 1, 0))
        self.count_label.setText(f"{current} / {total}")
        if not self._cancel_requested:
            self.status_label.setText(f"Working on: {name}")

    def append_log(self, line: str) -> None:
        if not line:
            return
        self.log.appendPlainText(line.rstrip())

    def mark_complete(self, *, cancelled: bool = False) -> None:
        if not cancelled:
            self.bar.setValue(self._total)
        self.count_label.setText(f"{self._total} / {self._total}")
        self.status_label.setText("Stopped." if cancelled else "Finished.")
        self.cancel_btn.setEnabled(False)


class DoneDialog(QDialog):
    """Success / summary dialog with optional open-folder actions."""

    def __init__(
        self,
        parent: QWidget | None = None,
        *,
        result: BatchResult,
        folders: Sequence[Path],
        open_when_done: bool,
    ) -> None:
        super().__init__(parent)
        self.folders = [Path(p) for p in folders]
        ok = result.ok and result.failed == 0 and not result.was_cancelled
        title, headline = done_headline(result)
        self.setWindowTitle(title)
        self.setModal(True)

        layout = QVBoxLayout(self)
        head = QLabel(headline)
        font = head.font()
        font.setBold(True)
        head.setFont(font)
        head.setWordWrap(True)
        layout.addWidget(head)
        layout.addWidget(QLabel(format_result_summary(result)))

        if result.errors:
            layout.addWidget(QLabel("These files need attention:"))
            err = QPlainTextEdit()
            err.setReadOnly(True)
            err.setPlainText(
                "\n".join(f"• {name}: {msg}" for name, msg in result.errors)
            )
            layout.addWidget(err)

        if self.folders:
            folder_label = (
                str(self.folders[0])
                if len(self.folders) == 1
                else f"{len(self.folders)} folders (next to each original)"
            )
            where = QLabel(f"Where to look: {folder_label}")
            where.setWordWrap(True)
            layout.addWidget(where)

        btn_row = QHBoxLayout()
        if self.folders:
            open_label = (
                "Show in folder" if len(self.folders) == 1 else "Show in folders"
            )
            open_btn = QPushButton(open_label)
            open_btn.clicked.connect(self._open_folders)
            btn_row.addWidget(open_btn)
        btn_row.addStretch(1)
        close_btn = QPushButton("Close")
        close_btn.clicked.connect(self.accept)
        btn_row.addWidget(close_btn)
        layout.addLayout(btn_row)

        if open_when_done and self.folders and ok:
            self._open_folders()

    def _open_folders(self) -> None:
        errors: list[str] = []
        for folder in self.folders:
            try:
                open_in_file_manager(folder)
            except OSError as exc:
                errors.append(f"{folder}: {exc}")
        if errors:
            QMessageBox.critical(self, "Could not open folder", "\n".join(errors))
