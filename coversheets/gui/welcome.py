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

from coversheets import OUTPUT_PREFIX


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
        self._on_finish = on_finish

        layout = QVBoxLayout(self)
        heading = QLabel("Add cover sheets to exhibit PDFs")
        font = heading.font()
        font.setPointSize(14)
        font.setBold(True)
        heading.setFont(font)
        layout.addWidget(heading)

        steps = [
            "1. Open a folder of PDFs (or add files).",
            "2. Check each cover title — edit if you like.",
            "3. Click Generate cover sheets.",
            f"4. Find new files named {OUTPUT_PREFIX}…pdf "
            "(your originals stay unchanged).",
        ]
        for line in steps:
            layout.addWidget(QLabel(line))

        tip = QLabel(
            "Tip: turn on “Make text searchable” if the scans should be searchable."
        )
        tip.setWordWrap(True)
        layout.addWidget(tip)

        self._dont_show = QCheckBox("Don’t show this again")
        layout.addWidget(self._dont_show)

        buttons = QHBoxLayout()
        buttons.addStretch(1)
        start = QPushButton("Get started")
        start.setDefault(True)
        start.clicked.connect(self.accept)
        buttons.addWidget(start)
        layout.addLayout(buttons)

    def done(self, result: int) -> None:  # noqa: N802
        dont = self._dont_show.isChecked()
        super().done(result)
        if self._on_finish is not None:
            self._on_finish(dont)
