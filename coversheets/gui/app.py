"""Main Qt window: guided list UI for non-technical users."""

from __future__ import annotations

import queue
import sys
import threading
from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QAction, QDragEnterEvent, QDropEvent, QIcon, QKeySequence
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QSplitter,
    QStatusBar,
    QVBoxLayout,
    QWidget,
)

from coversheets import OUTPUT_PREFIX, __version__
from coversheets.bundled_tools import configure_bundled_tools
from coversheets.gui.copy import (
    STEP_LABELS,
    empty_list_blurb,
    plain_option_lines,
    plain_progress_line,
    preview_target_index,
    status_for_jobs,
)
from coversheets.gui.dialogs import DoneDialog, ProgressWindow
from coversheets.gui.dnd import paths_from_mime_urls
from coversheets.gui.job_table import JobTableWidget
from coversheets.gui.options_panel import OptionsPanel
from coversheets.gui.preview import CoverPreview
from coversheets.gui.theme import (
    APPEARANCE_MODES,
    DEFAULT_WINDOW_GEOMETRY,
    LAYOUT_SPACING,
    MIN_WINDOW_HEIGHT,
    MIN_WINDOW_WIDTH,
    WINDOW_MARGIN,
    apply_appearance,
    format_window_geometry,
    normalize_appearance_mode,
    parse_window_geometry,
    refresh_style,
    set_button_role,
)
from coversheets.gui.welcome import WelcomeDialog
from coversheets.options import ProcessOptions
from coversheets.pdf_ops import linearize_available, ocr_available
from coversheets.prefs import AppPreferences, load_preferences, save_preferences
from coversheets.process import (
    BatchResult,
    JobItem,
    is_output_filename,
    jobs_from_folder,
    jobs_from_paths,
    process_jobs,
)
from coversheets.util import format_result_summary, resolve_app_asset, resolve_result_folders


class CoverSheetsApp(QMainWindow):
    """Main window: editable list of PDFs and cover titles."""

    def __init__(self, initial_folder: Path | None = None) -> None:
        super().__init__()
        configure_bundled_tools()
        self.setWindowTitle(f"Automatic Exhibit Cover Sheets v{__version__}")
        self.setMinimumSize(MIN_WINDOW_WIDTH, MIN_WINDOW_HEIGHT)
        self.setAcceptDrops(True)
        self._apply_window_icon()

        self._prefs = load_preferences()
        self._prefs_path: Path | None = None
        self._initial_folder_arg = initial_folder
        apply_appearance(self._prefs.appearance_mode)

        self._worker: threading.Thread | None = None
        self._msg_queue: queue.Queue[tuple[str, Any]] = queue.Queue()
        self._busy = False
        self._cancel_event = threading.Event()
        self._progress_win: ProgressWindow | None = None
        self._run_output_dir: Path | None = None
        self._run_jobs: list[JobItem] = []
        self._toolbar_buttons: list[QPushButton] = []
        self._list_action_buttons: list[QPushButton] = []

        width, height, x, y = parse_window_geometry(
            self._prefs.window_geometry or DEFAULT_WINDOW_GEOMETRY
        )
        self.resize(width, height)
        if x is not None and y is not None:
            self.move(x, y)

        self._build_ui()
        select_all = QAction(self)
        select_all.setShortcut(QKeySequence.StandardKey.SelectAll)
        select_all.triggered.connect(self._on_select_all)
        self.addAction(select_all)

        self._poll_timer = QTimer(self)
        self._poll_timer.timeout.connect(self._poll_queue)
        self._poll_timer.start(100)
        QTimer.singleShot(80, self._restore_session)
        QTimer.singleShot(200, self._maybe_show_welcome)

    def _apply_window_icon(self) -> None:
        try:
            ico = resolve_app_asset("app-icon.ico")
            png = resolve_app_asset("app-icon.png")
            path = ico if sys.platform == "win32" and ico is not None else png or ico
            if path is not None:
                self.setWindowIcon(QIcon(str(path)))
        except Exception:
            return

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(WINDOW_MARGIN, WINDOW_MARGIN, WINDOW_MARGIN, WINDOW_MARGIN)
        root.setSpacing(LAYOUT_SPACING)

        top = QHBoxLayout()
        top.setSpacing(8)
        self._step_labels: list[QLabel] = []
        self._step_arrows: list[QLabel] = []
        for i, text in enumerate(STEP_LABELS):
            lbl = QLabel(text)
            lbl.setProperty("role", "step")
            lbl.setProperty("state", "later")
            top.addWidget(lbl)
            self._step_labels.append(lbl)
            if i < len(STEP_LABELS) - 1:
                arrow = QLabel("→")
                arrow.setProperty("role", "stepArrow")
                top.addWidget(arrow)
                self._step_arrows.append(arrow)
        top.addStretch(1)
        self._help_btn = QPushButton("?")
        set_button_role(self._help_btn, "help")
        self._help_btn.setFixedWidth(32)
        self._help_btn.clicked.connect(self._show_welcome)
        top.addWidget(self._help_btn)
        theme_label = QLabel("Theme")
        theme_label.setProperty("role", "muted")
        top.addWidget(theme_label)
        self.appearance_menu = QComboBox()
        self.appearance_menu.addItems(list(APPEARANCE_MODES))
        self.appearance_menu.setCurrentText(
            normalize_appearance_mode(self._prefs.appearance_mode)
        )
        self.appearance_menu.currentTextChanged.connect(self._on_appearance_change)
        top.addWidget(self.appearance_menu)
        root.addLayout(top)

        toolbar = QHBoxLayout()
        toolbar.setSpacing(8)
        for text, cmd in (
            ("Open folder…", self._on_open_folder),
            ("Add PDFs…", self._on_add_pdfs),
        ):
            btn = QPushButton(text)
            set_button_role(btn, "toolbar")
            btn.clicked.connect(cmd)
            toolbar.addWidget(btn)
            self._toolbar_buttons.append(btn)
        toolbar.addSpacing(16)
        for text, cmd in (
            ("Remove selected", self._on_remove),
            ("Clear list", self._on_remove_all),
            ("Reset titles", self._on_reset_labels),
            ("Include all", self._on_include_all),
            ("Exclude all", self._on_exclude_all),
        ):
            btn = QPushButton(text)
            set_button_role(btn, "toolbar")
            btn.clicked.connect(cmd)
            toolbar.addWidget(btn)
            self._toolbar_buttons.append(btn)
            self._list_action_buttons.append(btn)
        toolbar.addStretch(1)
        root.addLayout(toolbar)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        self.job_table = JobTableWidget(empty_list_blurb(dnd_available=True))
        self.job_table.jobs_changed.connect(self._on_jobs_changed)
        self.job_table.selection_changed.connect(self._on_selection_changed)
        self.job_table.open_folder_requested.connect(self._on_open_folder)
        self.job_table.add_pdfs_requested.connect(self._on_add_pdfs)
        self.preview = CoverPreview()
        splitter.addWidget(self.job_table)
        splitter.addWidget(self.preview)
        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 1)
        root.addWidget(splitter, 1)

        self.options = OptionsPanel(
            self._prefs,
            on_change=self._on_options_changed,
            dialog_initial_dir=self._dialog_initial_dir,
        )
        root.addWidget(self.options)
        self._sync_preview_position()

        bottom = QHBoxLayout()
        self.status_label = QLabel(status_for_jobs(0, 0))
        self.status_label.setProperty("role", "muted")
        bottom.addWidget(self.status_label, 1)
        self.generate_btn = QPushButton("Generate cover sheets")
        set_button_role(self.generate_btn, "primary")
        self.generate_btn.setDefault(True)
        self.generate_btn.setAutoDefault(True)
        self.generate_btn.clicked.connect(self._on_generate)
        bottom.addWidget(self.generate_btn)
        root.addLayout(bottom)

        status = QStatusBar()
        status.hide()
        self.setStatusBar(status)
        self._sync_list_actions()
        self.preview.set_list_empty(True)
        self.job_table.refresh_theme()
        self._update_steps()
        QTimer.singleShot(0, self.generate_btn.setFocus)

    def _dialog_initial_dir(self) -> str | None:
        path = self._prefs.resolved_file_dialog_dir()
        return str(path) if path is not None else None

    def _collect_preferences(self) -> AppPreferences:
        geo = format_window_geometry(
            self.width(), self.height(), self.x(), self.y()
        )
        base = self.options.collect_into_prefs(self._prefs)
        base.window_geometry = geo
        base.appearance_mode = normalize_appearance_mode(
            self.appearance_menu.currentText()
        )
        base.last_folder = self._prefs.last_folder
        base.last_file_dialog_dir = self._prefs.last_file_dialog_dir
        base.show_welcome = self._prefs.show_welcome
        return base

    def _save_preferences(self) -> None:
        self._prefs = self._collect_preferences()
        try:
            save_preferences(self._prefs, self._prefs_path)
        except OSError:
            pass

    def _remember_folder(self, folder: Path) -> None:
        folder = folder.expanduser().resolve()
        self._prefs.last_folder = str(folder)
        self._prefs.last_file_dialog_dir = str(folder)

    def _restore_session(self) -> None:
        if self._initial_folder_arg is not None:
            self._load_folder(self._initial_folder_arg)
            return
        last = self._prefs.resolved_last_folder()
        if last is not None:
            self._load_folder(last, remember=True, from_prefs=True)

    def _maybe_show_welcome(self) -> None:
        if self._prefs.show_welcome:
            self._show_welcome()

    def _show_welcome(self) -> None:
        def finish(dont_show: bool) -> None:
            if dont_show:
                self._prefs.show_welcome = False
                self._save_preferences()

        WelcomeDialog(self, on_finish=finish).exec()

    def _on_appearance_change(self, mode: str) -> None:
        apply_appearance(mode)
        self._refresh_theme_widgets()
        self._save_preferences()

    def _refresh_theme_widgets(self) -> None:
        self._update_steps()
        self.job_table.refresh_theme()
        self.preview.refresh_theme()
        for widget in (
            self.generate_btn,
            self._help_btn,
            *self._toolbar_buttons,
        ):
            refresh_style(widget)

    def _on_options_changed(self) -> None:
        self._update_steps()
        self._sync_preview_position()
        try:
            self._prefs = self._collect_preferences()
        except Exception:
            pass

    def _sync_preview_position(self) -> None:
        try:
            self.preview.set_vertical_position(self.options.vertical_position_id())
        except Exception:
            pass

    def _update_steps(self) -> None:
        jobs = self.job_table.jobs
        included = sum(1 for j in jobs if j.include)
        if not jobs:
            active = 0
        elif included == 0:
            active = 1
        else:
            active = 2
        for i, lbl in enumerate(self._step_labels):
            if i == active:
                state = "current"
            elif i < active:
                state = "done"
            else:
                state = "later"
            lbl.setProperty("state", state)
            refresh_style(lbl)

    def _on_selection_changed(self) -> None:
        jobs = self.job_table.jobs
        selected = set(self.job_table.selected_rows())
        idx = preview_target_index(
            selected,
            anchor=self.job_table.current_row(),
            job_count=len(jobs),
        )
        if idx is None:
            if not jobs:
                self.preview.set_list_empty(True)
            else:
                self.preview.set_list_empty(False)
                self.preview.clear("Select a file to preview its cover.")
            return
        job = jobs[idx]
        self.preview.show_cover(title=job.label, filename=job.source.name)

    def _on_jobs_changed(self) -> None:
        jobs = self.job_table.jobs
        included = sum(1 for j in jobs if j.include)
        self.status_label.setText(status_for_jobs(len(jobs), included))
        self._sync_list_actions()
        self.preview.set_list_empty(not jobs)
        self._update_steps()
        self._on_selection_changed()

    def _sync_list_actions(self) -> None:
        has_jobs = bool(self.job_table.jobs)
        for btn in self._list_action_buttons:
            btn.setVisible(has_jobs)
            btn.setEnabled(has_jobs and not self._busy)

    def _on_select_all(self) -> None:
        focus = QApplication.focusWidget()
        if focus is not None and focus.inherits("QLineEdit"):
            return
        self.job_table.select_all_rows()

    def _merge_jobs(self, new_jobs: list[JobItem], *, replace: bool) -> None:
        if replace:
            jobs = list(new_jobs)
        else:
            jobs = list(self.job_table.jobs)
            existing = {job.source for job in jobs}
            for job in new_jobs:
                if job.source not in existing:
                    jobs.append(job)
                    existing.add(job.source)
            jobs.sort(key=lambda j: j.source.name.casefold())
        self.job_table.set_jobs(jobs)

    def _load_folder(
        self,
        folder: Path,
        *,
        remember: bool = True,
        from_prefs: bool = False,
    ) -> None:
        folder = folder.expanduser().resolve()
        if not folder.is_dir():
            if not from_prefs:
                QMessageBox.critical(self, "Invalid folder", f"Not a directory:\n{folder}")
            return
        jobs = jobs_from_folder(folder)
        if not jobs and not from_prefs:
            QMessageBox.information(
                self,
                "No PDFs found",
                f"No PDFs found in:\n{folder}\n\n"
                f"(Files starting with “{OUTPUT_PREFIX}” are skipped — "
                "those look like previous outputs.)",
            )
        self._merge_jobs(jobs, replace=True)
        if (
            self.options.output_mode() == "folder"
            and not self.options.output_entry.text().strip()
        ):
            self.options.set_output_dir(str(folder))
        if remember:
            self._remember_folder(folder)
            self._save_preferences()
        if from_prefs and jobs:
            included = sum(1 for j in self.job_table.jobs if j.include)
            self.status_label.setText(
                f"Restored last folder · {status_for_jobs(len(self.job_table.jobs), included)}"
            )

    def _on_drop_paths(self, paths: list[Path]) -> None:
        if self._busy:
            return
        folders = [p for p in paths if p.is_dir()]
        files = [p for p in paths if p.is_file()]
        if folders:
            self._load_folder(folders[0])
            return
        if not files:
            return
        filtered = [p for p in files if p.suffix.lower() == ".pdf"]
        filtered = [p for p in filtered if not is_output_filename(p.name)]
        if not filtered:
            QMessageBox.information(
                self,
                "Nothing to add",
                "Drop PDF files (not folders that already start with "
                f"“{OUTPUT_PREFIX}”).",
            )
            return
        jobs = jobs_from_paths(filtered)
        self._merge_jobs(jobs, replace=False)
        if jobs:
            parent = jobs[0].source.parent
            self._prefs.last_file_dialog_dir = str(parent)
            if not self._prefs.last_folder:
                self._prefs.last_folder = str(parent)
            self._save_preferences()

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:  # noqa: N802
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event: QDropEvent) -> None:  # noqa: N802
        paths = paths_from_mime_urls(event.mimeData().urls())
        if paths:
            self._on_drop_paths(paths)
            event.acceptProposedAction()
        else:
            event.ignore()

    def _on_open_folder(self) -> None:
        if self._busy:
            return
        path = QFileDialog.getExistingDirectory(
            self,
            "Select a folder containing PDFs",
            self._dialog_initial_dir() or "",
        )
        if path:
            self._load_folder(Path(path))

    def _on_add_pdfs(self) -> None:
        if self._busy:
            return
        paths, _filter = QFileDialog.getOpenFileNames(
            self,
            "Select PDF files",
            self._dialog_initial_dir() or "",
            "PDF files (*.pdf);;All files (*)",
        )
        if not paths:
            return
        filtered = [Path(p) for p in paths if not is_output_filename(Path(p).name)]
        skipped = len(paths) - len(filtered)
        jobs = jobs_from_paths(filtered)
        self._merge_jobs(jobs, replace=False)
        if jobs:
            parent = jobs[0].source.parent
            self._prefs.last_file_dialog_dir = str(parent)
            if not self._prefs.last_folder:
                self._prefs.last_folder = str(parent)
            self._save_preferences()
        if skipped:
            QMessageBox.information(
                self,
                "Skipped previous outputs",
                f"Skipped {skipped} file(s) that look like prior outputs "
                f"(name starts with “{OUTPUT_PREFIX}”).",
            )

    def _on_remove(self) -> None:
        if self._busy:
            return
        rows = self.job_table.selected_rows()
        if not rows:
            QMessageBox.information(
                self,
                "Nothing selected",
                "Click a row to select it, then Remove selected.\n\n"
                "Tip: hold Ctrl (⌘ on Mac) to select more than one.",
            )
            return
        self.job_table.model.remove_rows(rows)

    def _on_remove_all(self) -> None:
        if self._busy:
            return
        if not self.job_table.jobs:
            return
        answer = QMessageBox.question(
            self,
            "Clear the list?",
            f"Remove all {len(self.job_table.jobs)} PDF(s) from the list?\n\n"
            "This does not delete any files on disk.",
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        self.job_table.set_jobs([])

    def _on_reset_labels(self) -> None:
        if self._busy:
            return
        rows = self.job_table.selected_rows()
        self.job_table.model.reset_labels(rows or None)

    def _on_include_all(self) -> None:
        if self._busy:
            return
        self.job_table.model.include_all(True)

    def _on_exclude_all(self) -> None:
        if self._busy:
            return
        self.job_table.model.include_all(False)

    def _on_generate(self) -> None:
        if self._busy:
            return
        jobs = list(self.job_table.jobs)
        included = [j for j in jobs if j.include]
        if not included:
            QMessageBox.warning(
                self,
                "Nothing to process",
                "Include at least one PDF.\n\n"
                "Use the Include checkbox on each row, or click Include all.",
            )
            return

        cap_err = self.options.ensure_capabilities_or_warn()
        if cap_err:
            QMessageBox.critical(self, "Option not available", cap_err)
            return

        output_dir = self.options.resolved_output_dir()
        if self.options.output_mode() == "folder":
            if output_dir is None:
                QMessageBox.critical(
                    self,
                    "Choose a folder",
                    "You chose “One folder…” — pick where finished PDFs should go.",
                )
                return
            try:
                output_dir.mkdir(parents=True, exist_ok=True)
            except OSError as exc:
                QMessageBox.critical(self, "Output folder", str(exc))
                return

        jobs_snapshot = [
            JobItem(source=j.source, label=j.label, include=j.include) for j in jobs
        ]
        options = ProcessOptions(
            compress=self.options.compress_cb.isChecked(),
            force=self.options.force_cb.isChecked(),
            dry_run=False,
            rename_to_label=self.options.rename_cb.isChecked(),
            strip_metadata=self.options.strip_cb.isChecked(),
            ocr=self.options.ocr_cb.isChecked() and ocr_available(),
            ocr_language=self.options.ocr_lang_entry.text().strip() or "eng",
            ocr_skip_text=True,
            optimize=self.options.optimize_cb.isChecked(),
            linearize=self.options.linearize_cb.isChecked() and linearize_available(),
            vertical_position=self.options.vertical_position_id(),
        )
        open_when_done = self.options.open_cb.isChecked()

        self._save_preferences()
        self._run_output_dir = output_dir
        self._run_jobs = jobs_snapshot
        self._cancel_event.clear()
        self._set_busy(True)
        self.status_label.setText("Creating cover sheets…")

        self._progress_win = ProgressWindow(
            self,
            total=len(included),
            on_cancel=self._cancel_event.set,
        )
        self._progress_win.append_log(
            f"Creating cover sheets for {len(included)} PDF(s)…"
        )
        for line in plain_option_lines(options):
            self._progress_win.append_log(f"• {line}")
        self._progress_win.show()

        def worker() -> None:
            def log(msg: str) -> None:
                text = plain_progress_line(msg)
                if text:
                    self._msg_queue.put(("log", text))

            def progress(current: int, total: int, name: str) -> None:
                self._msg_queue.put(("progress", (current, total, name)))

            try:
                result = process_jobs(
                    jobs_snapshot,
                    output_dir=output_dir,
                    options=options,
                    progress=progress,
                    log=log,
                    cancel_check=self._cancel_event.is_set,
                )
                self._msg_queue.put(("done", (result, open_when_done)))
            except Exception as exc:  # pragma: no cover - defensive
                self._msg_queue.put(("error", str(exc)))

        self._worker = threading.Thread(target=worker, daemon=True)
        self._worker.start()

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        self.generate_btn.setEnabled(not busy)
        for btn in self._toolbar_buttons:
            btn.setEnabled(not busy)
        self._sync_list_actions()
        self.appearance_menu.setEnabled(not busy)
        self._help_btn.setEnabled(not busy)
        self.options.set_enabled_all(not busy)
        self.job_table.setEnabled(not busy)

    def _close_progress_window(self) -> None:
        win = self._progress_win
        self._progress_win = None
        if win is not None:
            win.force_close()
            win.deleteLater()

    def _poll_queue(self) -> None:
        try:
            while True:
                kind, payload = self._msg_queue.get_nowait()
                if kind == "progress":
                    current, total, name = payload
                    if self._progress_win is not None:
                        self._progress_win.set_progress(current, total, name)
                    self.status_label.setText(f"[{current}/{total}] {name}")
                elif kind == "log":
                    if self._progress_win is not None:
                        self._progress_win.append_log(str(payload))
                elif kind == "done":
                    result, open_when_done = payload
                    self._on_done(result, open_when_done=open_when_done)
                elif kind == "error":
                    self._close_progress_window()
                    self._set_busy(False)
                    QMessageBox.critical(self, "Something went wrong", str(payload))
                    self.status_label.setText("Failed.")
        except queue.Empty:
            pass

    def _on_done(self, result: BatchResult, *, open_when_done: bool) -> None:
        if self._progress_win is not None:
            self._progress_win.mark_complete(cancelled=result.was_cancelled)
            QTimer.singleShot(
                250,
                lambda: self._finish_done(result, open_when_done=open_when_done),
            )
        else:
            self._finish_done(result, open_when_done=open_when_done)

    def _finish_done(self, result: BatchResult, *, open_when_done: bool) -> None:
        self._close_progress_window()
        self._set_busy(False)
        self.status_label.setText(format_result_summary(result))
        folders = resolve_result_folders(self._run_jobs, self._run_output_dir)
        DoneDialog(
            self,
            result=result,
            folders=folders,
            open_when_done=open_when_done,
        ).exec()

    def closeEvent(self, event) -> None:  # noqa: N802
        if self._busy:
            answer = QMessageBox.question(
                self,
                "Still working",
                "Cover sheets are still being created.\n\n"
                "Quit anyway? The current file may finish writing, "
                "but remaining files will stop.",
            )
            if answer != QMessageBox.StandardButton.Yes:
                event.ignore()
                return
            self._cancel_event.set()
        self._save_preferences()
        self._close_progress_window()
        event.accept()


def run_app(initial_folder: Path | None = None) -> int:
    """Launch the GUI and block until the window closes."""
    app = QApplication.instance() or QApplication(sys.argv)
    app.setStyle("Fusion")
    window = CoverSheetsApp(initial_folder=initial_folder)
    window.show()
    return app.exec()
