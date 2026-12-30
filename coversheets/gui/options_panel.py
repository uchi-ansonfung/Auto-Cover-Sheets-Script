"""Legal-workflow options, advanced section, presets, and output mode."""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path

from PySide6.QtCore import QPoint, QRect, QSize, Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLayout,
    QLineEdit,
    QPushButton,
    QRadioButton,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

from coversheets.cover import DEFAULT_VERTICAL_POSITION, normalize_vertical_position
from coversheets.gui.copy import (
    PRESET_LABELS,
    VERTICAL_POSITION_LABELS,
    linearize_unavailable_message,
    ocr_unavailable_message,
    output_example,
)
from coversheets.gui.theme import set_button_role
from coversheets.pdf_ops import linearize_available, ocr_available
from coversheets.prefs import AppPreferences


class FlowLayout(QLayout):
    """Left-to-right layout that wraps onto the next row when needed."""

    def __init__(
        self,
        parent: QWidget | None = None,
        *,
        margin: int = 0,
        hspacing: int = 12,
        vspacing: int = 6,
    ) -> None:
        super().__init__(parent)
        self._items: list = []
        self._hspacing = hspacing
        self._vspacing = vspacing
        self.setContentsMargins(margin, margin, margin, margin)

    def addItem(self, item) -> None:  # noqa: N802
        self._items.append(item)

    def count(self) -> int:
        return len(self._items)

    def itemAt(self, index: int):  # noqa: N802
        if 0 <= index < len(self._items):
            return self._items[index]
        return None

    def takeAt(self, index: int):  # noqa: N802
        if 0 <= index < len(self._items):
            return self._items.pop(index)
        return None

    def expandingDirections(self) -> Qt.Orientation:  # noqa: N802
        return Qt.Orientation(0)

    def hasHeightForWidth(self) -> bool:  # noqa: N802
        return True

    def heightForWidth(self, width: int) -> int:  # noqa: N802
        return self._do_layout(QRect(0, 0, width, 0), test_only=True)

    def setGeometry(self, rect: QRect) -> None:  # noqa: N802
        super().setGeometry(rect)
        self._do_layout(rect, test_only=False)

    def sizeHint(self) -> QSize:  # noqa: N802
        return self.minimumSize()

    def minimumSize(self) -> QSize:  # noqa: N802
        size = QSize()
        for item in self._items:
            size = size.expandedTo(item.minimumSize())
        left, top, right, bottom = self.getContentsMargins()
        size += QSize(left + right, top + bottom)
        return size

    def _do_layout(self, rect: QRect, *, test_only: bool) -> int:
        left, top, right, bottom = self.getContentsMargins()
        effective = rect.adjusted(left, top, -right, -bottom)
        x = effective.x()
        y = effective.y()
        line_height = 0
        for item in self._items:
            hint = item.sizeHint()
            next_x = x + hint.width() + self._hspacing
            if next_x - self._hspacing > effective.right() and line_height > 0:
                x = effective.x()
                y = y + line_height + self._vspacing
                next_x = x + hint.width() + self._hspacing
                line_height = 0
            if not test_only:
                item.setGeometry(QRect(QPoint(x, y), hint))
            x = next_x
            line_height = max(line_height, hint.height())
        return y + line_height - rect.y() + bottom


def _section_label(text: str) -> QLabel:
    label = QLabel(text)
    label.setProperty("role", "section")
    return label


class OptionsPanel(QWidget):
    """Front-and-center legal options plus collapsed More options."""

    def __init__(
        self,
        prefs: AppPreferences,
        *,
        on_change: Callable[[], None] | None = None,
        dialog_initial_dir: Callable[[], str | None] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._on_change = on_change
        self._dialog_initial_dir = dialog_initial_dir
        self._suppress_preset = False
        self._advanced_open = bool(prefs.advanced_expanded)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(10)

        save_group = QVBoxLayout()
        save_group.setSpacing(6)
        top = QHBoxLayout()
        top.setSpacing(8)
        top.addWidget(_section_label("Preset"))
        self.preset_menu = QComboBox()
        self.preset_menu.addItems(list(PRESET_LABELS.values()))
        self.preset_menu.setCurrentText(
            PRESET_LABELS.get(prefs.preset, PRESET_LABELS["recommended"])
        )
        self.preset_menu.currentTextChanged.connect(self._on_preset_chosen)
        top.addWidget(self.preset_menu)
        top.addSpacing(12)
        top.addWidget(_section_label("Save results"))
        self.beside_radio = QRadioButton("Next to each original")
        self.folder_radio = QRadioButton("One folder…")
        if (prefs.output_mode or "beside") == "folder":
            self.folder_radio.setChecked(True)
        else:
            self.beside_radio.setChecked(True)
        self.beside_radio.toggled.connect(self._on_output_mode)
        top.addWidget(self.beside_radio)
        top.addWidget(self.folder_radio)
        top.addStretch(1)
        save_group.addLayout(top)

        self._out_row = QWidget()
        out_layout = QHBoxLayout(self._out_row)
        out_layout.setContentsMargins(0, 0, 0, 0)
        self.output_entry = QLineEdit(prefs.output_dir or "")
        self.output_entry.textChanged.connect(self._on_field_change)
        self.browse_btn = QPushButton("Choose folder…")
        set_button_role(self.browse_btn, "secondary")
        self.browse_btn.clicked.connect(self._on_browse_output)
        out_layout.addWidget(self.output_entry, 1)
        out_layout.addWidget(self.browse_btn)
        save_group.addWidget(self._out_row)

        self.example_label = QLabel("")
        self.example_label.setWordWrap(True)
        self.example_label.setProperty("role", "example")
        save_group.addWidget(self.example_label)
        layout.addLayout(save_group)

        pos_group = QHBoxLayout()
        pos_group.setSpacing(8)
        pos_group.addWidget(_section_label("Title position"))
        self.center_pos_radio = QRadioButton(VERTICAL_POSITION_LABELS["center"])
        self.top_third_pos_radio = QRadioButton(VERTICAL_POSITION_LABELS["top_third"])
        position_id = normalize_vertical_position(prefs.vertical_position)
        if position_id == "top_third":
            self.top_third_pos_radio.setChecked(True)
        else:
            self.center_pos_radio.setChecked(True)
        self.center_pos_radio.toggled.connect(self._on_vertical_position)
        pos_group.addWidget(self.center_pos_radio)
        pos_group.addWidget(self.top_third_pos_radio)
        pos_group.addStretch(1)
        layout.addLayout(pos_group)

        legal_host = QWidget()
        legal_policy = legal_host.sizePolicy()
        legal_policy.setHeightForWidth(True)
        legal_host.setSizePolicy(legal_policy)
        legal = FlowLayout(legal_host, hspacing=16, vspacing=6)
        self.strip_cb = QCheckBox("Remove hidden document info")
        self.strip_cb.setChecked(prefs.strip_metadata)
        self.ocr_cb = QCheckBox("Make text searchable (OCR)")
        self.ocr_cb.setChecked(prefs.ocr)
        self.force_cb = QCheckBox("Replace existing +files")
        self.force_cb.setChecked(prefs.force)
        self.open_cb = QCheckBox("Open folder when finished")
        self.open_cb.setChecked(prefs.open_when_done)
        for cb in (self.strip_cb, self.ocr_cb, self.force_cb, self.open_cb):
            cb.toggled.connect(self._on_toggle)
            legal.addWidget(cb)
        layout.addWidget(legal_host)

        self._ocr_hint = QLabel("")
        self._ocr_hint.setWordWrap(True)
        self._ocr_hint.setProperty("role", "muted")
        layout.addWidget(self._ocr_hint)

        self._adv_toggle = QPushButton(self._advanced_button_text())
        set_button_role(self._adv_toggle, "disclosure")
        self._adv_toggle.setCursor(Qt.CursorShape.PointingHandCursor)
        self._adv_toggle.setFlat(True)
        self._adv_toggle.clicked.connect(self._toggle_advanced)
        toggle_row = QHBoxLayout()
        toggle_row.setContentsMargins(0, 0, 0, 0)
        toggle_row.addWidget(self._adv_toggle, 0, Qt.AlignmentFlag.AlignLeft)
        toggle_row.addStretch(1)
        layout.addLayout(toggle_row)

        self._adv_body = QWidget()
        adv_layout = QVBoxLayout(self._adv_body)
        adv_layout.setContentsMargins(16, 4, 0, 0)
        adv_layout.setSpacing(8)
        adv_host = QWidget()
        adv_policy = adv_host.sizePolicy()
        adv_policy.setHeightForWidth(True)
        adv_host.setSizePolicy(adv_policy)
        adv_flow = FlowLayout(adv_host, hspacing=16, vspacing=6)
        self.compress_cb = QCheckBox("Compress PDF data")
        self.compress_cb.setChecked(prefs.compress)
        self.optimize_cb = QCheckBox("Shrink duplicate PDF data")
        self.optimize_cb.setChecked(prefs.optimize)
        self.linearize_cb = QCheckBox("Faster web viewing")
        self.linearize_cb.setChecked(prefs.linearize)
        self.rename_cb = QCheckBox("Name output file after cover title")
        self.rename_cb.setChecked(prefs.rename_to_label)
        for cb in (self.compress_cb, self.optimize_cb, self.linearize_cb, self.rename_cb):
            cb.toggled.connect(self._on_toggle)
            adv_flow.addWidget(cb)
        adv_layout.addWidget(adv_host)
        lang_row = QHBoxLayout()
        lang_row.addWidget(QLabel("OCR language:"))
        self.ocr_lang_entry = QLineEdit(prefs.ocr_language or "eng")
        self.ocr_lang_entry.setMaximumWidth(80)
        self.ocr_lang_entry.textChanged.connect(self._on_field_change)
        lang_row.addWidget(self.ocr_lang_entry)
        hint = QLabel("Usually eng for English")
        hint.setProperty("role", "muted")
        lang_row.addWidget(hint)
        lang_row.addStretch(1)
        adv_layout.addLayout(lang_row)
        layout.addWidget(self._adv_body)
        self._adv_body.setVisible(self._advanced_open)

        self._sync_output_widgets()
        self._update_example()
        self._apply_capability_states()

    def collect_into_prefs(self, base: AppPreferences) -> AppPreferences:
        preset_id = self._preset_id_from_label(self.preset_menu.currentText())
        return AppPreferences(
            version=base.version,
            last_folder=base.last_folder,
            last_file_dialog_dir=base.last_file_dialog_dir,
            output_dir=self.output_entry.text().strip(),
            output_mode="folder" if self.folder_radio.isChecked() else "beside",
            window_geometry=base.window_geometry,
            appearance_mode=base.appearance_mode,
            compress=self.compress_cb.isChecked(),
            force=self.force_cb.isChecked(),
            rename_to_label=self.rename_cb.isChecked(),
            strip_metadata=self.strip_cb.isChecked(),
            optimize=self.optimize_cb.isChecked(),
            linearize=self.linearize_cb.isChecked(),
            ocr=self.ocr_cb.isChecked(),
            ocr_language=self.ocr_lang_entry.text().strip() or "eng",
            open_when_done=self.open_cb.isChecked(),
            vertical_position=self.vertical_position_id(),
            show_welcome=base.show_welcome,
            advanced_expanded=self._advanced_open,
            preset=preset_id,
        )

    def vertical_position_id(self) -> str:
        if self.top_third_pos_radio.isChecked():
            return "top_third"
        return DEFAULT_VERTICAL_POSITION

    def output_mode(self) -> str:
        return "folder" if self.folder_radio.isChecked() else "beside"

    def resolved_output_dir(self) -> Path | None:
        if not self.folder_radio.isChecked():
            return None
        raw = self.output_entry.text().strip()
        if not raw:
            return None
        path = Path(raw).expanduser()
        try:
            return path.resolve()
        except OSError:
            return path

    def set_output_dir(self, path: str) -> None:
        self.output_entry.setText(path)

    def mark_custom_if_needed(self) -> None:
        if self._suppress_preset:
            return
        label = PRESET_LABELS["custom"]
        if self.preset_menu.currentText() != label:
            self.preset_menu.setCurrentText(label)

    def _advanced_button_text(self) -> str:
        return "▾ More options" if self._advanced_open else "▸ More options"

    def _toggle_advanced(self) -> None:
        self._advanced_open = not self._advanced_open
        self._adv_toggle.setText(self._advanced_button_text())
        self._adv_body.setVisible(self._advanced_open)
        self._notify()

    def _apply_capability_states(self) -> None:
        if ocr_available():
            self.ocr_cb.setEnabled(True)
            self._ocr_hint.setText("")
            self._ocr_hint.hide()
        else:
            self.ocr_cb.setChecked(False)
            self.ocr_cb.setEnabled(False)
            self._ocr_hint.setText(
                "Searchable text isn’t available in this install "
                "(use the Windows full setup package)."
            )
            self._ocr_hint.show()
        if linearize_available():
            self.linearize_cb.setEnabled(True)
        else:
            self.linearize_cb.setChecked(False)
            self.linearize_cb.setEnabled(False)

    def _sync_output_widgets(self) -> None:
        folder_mode = self.folder_radio.isChecked()
        self._out_row.setVisible(folder_mode)
        self.output_entry.setEnabled(folder_mode)
        self.browse_btn.setEnabled(folder_mode)

    def _update_example(self) -> None:
        self.example_label.setText(
            output_example(
                mode=self.output_mode(),
                folder=self.output_entry.text().strip() or None,
                rename_to_label=self.rename_cb.isChecked(),
            )
        )

    def _on_output_mode(self, _checked: bool = False) -> None:
        self._sync_output_widgets()
        self._update_example()
        self.mark_custom_if_needed()
        self._notify()

    def _on_vertical_position(self, _checked: bool = False) -> None:
        self.mark_custom_if_needed()
        self._notify()

    def _on_browse_output(self) -> None:
        initial = self.output_entry.text().strip()
        if not initial and self._dialog_initial_dir is not None:
            initial = self._dialog_initial_dir() or ""
        path = QFileDialog.getExistingDirectory(
            self, "Choose a folder for finished PDFs", initial
        )
        if path:
            self.folder_radio.setChecked(True)
            self.output_entry.setText(path)
            self._sync_output_widgets()
            self._update_example()
            self.mark_custom_if_needed()
            self._notify()

    def _on_toggle(self, _checked: bool = False) -> None:
        self.mark_custom_if_needed()
        self._update_example()
        self._notify()

    def _on_field_change(self, *_args: object) -> None:
        self.mark_custom_if_needed()
        self._update_example()
        self._notify()

    def _preset_id_from_label(self, label: str) -> str:
        for key, value in PRESET_LABELS.items():
            if value == label:
                return key
        return "custom"

    def _on_preset_chosen(self, label: str) -> None:
        preset_id = self._preset_id_from_label(label)
        if preset_id == "custom":
            self._notify()
            return
        self._suppress_preset = True
        try:
            self.compress_cb.setChecked(True)
            self.optimize_cb.setChecked(True)
            self.linearize_cb.setChecked(False)
            self.rename_cb.setChecked(False)
            self.strip_cb.setChecked(True)
            self.force_cb.setChecked(False)
            self.open_cb.setChecked(True)
            self.ocr_lang_entry.setText("eng")
            if preset_id == "recommended":
                self.ocr_cb.setChecked(False)
            elif preset_id == "searchable":
                if ocr_available():
                    self.ocr_cb.setChecked(True)
                else:
                    self.ocr_cb.setChecked(False)
                    self.preset_menu.setCurrentText(PRESET_LABELS["recommended"])
            self._apply_capability_states()
            self._update_example()
        finally:
            self._suppress_preset = False
        self._notify()

    def _notify(self) -> None:
        if self._on_change is not None:
            self._on_change()

    def ensure_capabilities_or_warn(self) -> str | None:
        if self.ocr_cb.isChecked() and not ocr_available():
            return ocr_unavailable_message()
        if self.linearize_cb.isChecked() and not linearize_available():
            return linearize_unavailable_message()
        return None

    def set_enabled_all(self, enabled: bool) -> None:
        self.setEnabled(enabled)
