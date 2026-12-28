"""A bar at the bottom of a window that tells what was done, with a button to undo it."""

from typing import Callable, Optional

from PySide6.QtCore import QEvent, Qt, QTimer
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QPushButton, QWidget


class UndoBar(QFrame):
    """Floats above the other widgets. Bars with a lower level stay below the others."""

    def __init__(self, parent: QWidget, level: int = 0):
        super().__init__(parent)
        self.setObjectName("undoBar")
        self._level = level
        self._handler: Optional[Callable] = None
        layout = QHBoxLayout(self)
        layout.setContentsMargins(16, 8, 8, 8)
        layout.setSpacing(14)
        self.label = QLabel()
        self.label.setTextFormat(Qt.TextFormat.PlainText)
        layout.addWidget(self.label)
        self.button = QPushButton("Undo")
        self.button.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.button.clicked.connect(self._undo)
        layout.addWidget(self.button)
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self.hide)
        parent.installEventFilter(self)
        self.hide()

    def offer(self, text: str, handler: Callable, seconds: float):
        """Show the bar for some time. The handler runs when the user wants to undo."""
        self.label.setText(self.label.fontMetrics().elidedText(text, Qt.TextElideMode.ElideRight, 420))
        self._handler = handler
        self._timer.start(int(seconds * 1000))
        self._place()
        self.show()
        self.raise_()

    def _undo(self):
        self.hide()
        if self._handler:
            self._handler()

    def hideEvent(self, event):
        super().hideEvent(event)
        if not event.spontaneous():
            self._timer.stop()

    def _place(self):
        self.adjustSize()
        parent = self.parentWidget()
        bottom = parent.height() - 40 - self._level * (self.height() + 8)
        self.move((parent.width() - self.width()) // 2, bottom - self.height())

    def eventFilter(self, watched, event):
        if event.type() == QEvent.Type.Resize and not self.isHidden():
            self._place()
        return super().eventFilter(watched, event)
