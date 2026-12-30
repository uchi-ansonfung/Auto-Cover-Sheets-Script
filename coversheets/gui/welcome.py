"""First-run welcome dialog for non-technical users."""

from __future__ import annotations

from collections.abc import Callable

from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from coversheets import OUTPUT_PREFIX, __author__, __version__
from coversheets.gui.theme import set_button_role


class WelcomeDialog(QDialog):
    """Short guided intro shown once (unless the user opts out)."""

    def __init__(
        self,
        parent: QWidget | None = None,
        *,
        on_finish: Callable[[bool], None] | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Welcome")
        self.setModal(True)
        self.setMinimumWidth(440)
        self._on_finish = on_finish

        layout = QVBoxLayout(self)
        layout.setContentsMargins(24, 22, 24, 20)
        layout.setSpacing(10)
        heading = QLabel("Add cover sheets to exhibit PDFs")
        font = heading.font()
        font.setPointSize(14)
        font.setBold(True)
        heading.setFont(font)
        heading.setWordWrap(True)
        layout.addWidget(heading)

        steps = [
            "1. Open a folder of PDFs (or add files).",
            "2. Check each cover title — edit if you like.",
            "3. Click Generate cover sheets.",
            f"4. Find new files named {OUTPUT_PREFIX}…pdf "
            "(your originals stay unchanged).",
        ]
        for line in steps:
            label = QLabel(line)
            label.setWordWrap(True)
            layout.addWidget(label)
            layout.addSpacing(4)

        tip = QLabel(
            "Tip: turn on “Make text searchable” if the scans should be searchable."
        )
        tip.setWordWrap(True)
        tip.setProperty("role", "muted")
        layout.addWidget(tip)

        self._dont_show = QCheckBox("Don’t show this again")
        layout.addWidget(self._dont_show)

        credit = QLabel(f"{__author__} · v{__version__}")
        credit.setProperty("role", "muted")
        layout.addWidget(credit)

        buttons = QHBoxLayout()
        buttons.addStretch(1)
        start = QPushButton("Get started")
        set_button_role(start, "primary")
        start.setDefault(True)
        start.clicked.connect(self.accept)
        buttons.addWidget(start)
        layout.addLayout(buttons)

    def done(self, result: int) -> None:  # noqa: N802
        dont = self._dont_show.isChecked()
        super().done(result)
        if self._on_finish is not None:
            self._on_finish(dont)
