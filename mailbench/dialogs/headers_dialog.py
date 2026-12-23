"""Window with the full headers of an email."""

from typing import Optional

from PySide6.QtCore import QTimer
from PySide6.QtGui import QFontDatabase
from PySide6.QtWidgets import QApplication, QDialog, QHBoxLayout, QPlainTextEdit, QPushButton, QVBoxLayout


class HeadersDialog(QDialog):
    """Shows the headers as they came. Opens right away and gets them later."""

    def __init__(self, parent, subject: str):
        super().__init__(parent)
        self.closed = False  # The headers may arrive after that
        self.setWindowTitle(f"Headers - {subject or '(No Subject)'}")
        self.resize(820, 560)

        layout = QVBoxLayout(self)
        self.text = QPlainTextEdit()
        self.text.setReadOnly(True)
        font = QFontDatabase.systemFont(QFontDatabase.SystemFont.FixedFont)
        font.setPointSizeF(QApplication.font().pointSizeF())
        self.text.setFont(font)
        self.text.setPlaceholderText("Loading headers…")
        layout.addWidget(self.text)

        buttons = QHBoxLayout()
        self.copy_button = QPushButton("Copy")
        self.copy_button.setEnabled(False)
        self.copy_button.clicked.connect(self._copy)
        buttons.addWidget(self.copy_button)
        buttons.addStretch(1)
        close_button = QPushButton("Close")
        close_button.clicked.connect(self.reject)
        buttons.addWidget(close_button)
        layout.addLayout(buttons)

        self._copied_timer = QTimer(self)
        self._copied_timer.setSingleShot(True)
        self._copied_timer.timeout.connect(lambda: self.copy_button.setText("Copy"))
        self.finished.connect(self._on_finished)

    def _on_finished(self):
        self.closed = True
        self.deleteLater()

    def show_result(self, success: bool, headers: Optional[str], error: Optional[str] = None):
        """Show the headers, or why they could not be loaded."""
        if self.closed:
            return
        if success:
            self.text.setPlainText(headers)
            self.copy_button.setEnabled(True)
        else:
            self.text.setPlaceholderText(f"Could not load the headers: {error or headers}")

    def _copy(self):
        QApplication.clipboard().setText(self.text.toPlainText())
        self.copy_button.setText("Copied")
        self._copied_timer.start(1500)
