"""Qt GUI helpers that can run offscreen."""

from __future__ import annotations

import os
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

pytest.importorskip("PySide6")

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication

from coversheets.gui.dialogs import ProgressWindow
from coversheets.gui.job_table import COL_INCLUDE, COL_LABEL, JobTableModel
from coversheets.gui.preview import pypdfium2_available, rasterize_cover_page
from coversheets.gui.theme import (
    apply_appearance,
    format_window_geometry,
    parse_window_geometry,
)
from coversheets.process import JobItem


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def test_parse_window_geometry_defaults_and_clamps() -> None:
    width, height, x, y = parse_window_geometry("800x500+12+34")
    assert width == 960
    assert height == 680
    assert (x, y) == (12, 34)
    width, height, x, y = parse_window_geometry("not-a-size")
    assert (width, height, x, y) == (1100, 740, None, None)
    assert format_window_geometry(1100, 740, 8, 9) == "1100x740+8+9"


def test_job_table_model_edit_and_include(qapp: QApplication, tmp_path: Path) -> None:
    source = tmp_path / "Exhibit_A.pdf"
    source.write_bytes(b"%PDF-1.4\n")
    model = JobTableModel([JobItem.from_path(source)])
    assert model.rowCount() == 1
    assert model.data(model.index(0, COL_LABEL)) == "Exhibit_A"

    assert model.setData(model.index(0, COL_LABEL), "Exhibit A", Qt.ItemDataRole.EditRole)
    assert model.jobs[0].label == "Exhibit A"

    assert model.setData(
        model.index(0, COL_INCLUDE),
        Qt.CheckState.Unchecked,
        Qt.ItemDataRole.CheckStateRole,
    )
    assert model.jobs[0].include is False


def test_rasterize_cover_page_when_pypdfium2_present(qapp: QApplication) -> None:
    if not pypdfium2_available():
        pytest.skip("pypdfium2 is not installed")
    image = rasterize_cover_page("Exhibit A", vertical_position="center")
    assert image is not None
    assert image.width() > 100
    assert image.height() > 100


def test_system_appearance_keeps_shared_stylesheet(qapp: QApplication) -> None:
    apply_appearance("Light")
    light_sheet = qapp.styleSheet()
    apply_appearance("System")
    system_sheet = qapp.styleSheet()
    assert light_sheet
    assert system_sheet
    assert "QPushButton[role=\"primary\"]" in system_sheet
    apply_appearance("Dark")
    assert qapp.styleSheet()
    assert "#4c8dff" in qapp.styleSheet()


def test_progress_bar_matches_displayed_count(qapp: QApplication) -> None:
    win = ProgressWindow(total=3)
    win.set_progress(2, 3, "Exhibit_B_Invoice.pdf")
    assert win.count_label.text() == "2 / 3"
    assert win.bar.value() == 2
    assert win.status_label.text() == "Exhibit_B_Invoice.pdf"
    win.force_close()
