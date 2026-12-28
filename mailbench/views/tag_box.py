"""A text field with tags in front of it, for the search box and for email addresses."""

from typing import Callable, Optional

from PySide6.QtCore import QEvent, QSize, Qt
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QLineEdit, QScrollBar, QSizePolicy, QToolButton

from mailbench import theme


class Tag(QFrame):
    """A short text with a button to remove it."""

    def __init__(self, text: str, on_remove: Callable, parent, tooltip: str = ""):
        super().__init__(parent)
        self.setObjectName("tag")
        self.text = text
        self.on_double_click: Optional[Callable] = None
        self.setToolTip(tooltip or text)
        self.setCursor(Qt.CursorShape.ArrowCursor)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(7, 0, 2, 0)
        layout.setSpacing(1)
        self._label = QLabel(text)
        self._label.setTextFormat(Qt.TextFormat.PlainText)
        layout.addWidget(self._label)
        self.remove_button = QToolButton()
        self.remove_button.setText("×")
        self.remove_button.setAccessibleName(f"Remove {text}")
        # Backspace does it with the keyboard. With the focus here, Delete would delete messages
        self.remove_button.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.remove_button.clicked.connect(lambda: on_remove())
        layout.addWidget(self.remove_button)

    def mousePressEvent(self, event):
        """Ignore single clicks. The box would scroll to its text field."""

    def mouseDoubleClickEvent(self, event):
        if self.on_double_click:
            self.on_double_click()

    def fit(self, width: int) -> int:
        """Shorten the text to fit a width. Returns the width that the tag needs."""
        self._label.setText(self.text)
        self.layout().activate()
        needed = self.sizeHint().width()
        if needed > width:
            room = max(0, self._label.sizeHint().width() - (needed - width) - 2)
            self._label.setText(self._label.fontMetrics().elidedText(self.text, Qt.TextElideMode.ElideRight, room))
            self.layout().activate()
        return min(self.sizeHint().width(), width)


class TagBox(QFrame):
    """Shows tags and a text field from left to right, on as many lines as needed. Scrolls after MAX_LINES."""

    LEFT = RIGHT = 5  # Space beside the tags
    MAX_LINES = 4
    SHORTEST = 8  # Characters of the text field, before it gets a line of its own

    def __init__(self, edit: QLineEdit, placeholder: str = "", parent=None):
        super().__init__(parent)
        self.setCursor(Qt.CursorShape.IBeamCursor)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self._tags: list[Tag] = []
        self._placeholder = placeholder
        self._scroll_bar = QScrollBar(Qt.Orientation.Vertical, self)
        self._scroll_bar.hide()
        self._scroll_bar.setCursor(Qt.CursorShape.ArrowCursor)
        self._scroll_bar.valueChanged.connect(lambda: self._arrange())
        self.edit = edit
        edit.setParent(self)
        edit.setPlaceholderText(placeholder)
        edit.installEventFilter(self)
        self.setFocusProxy(edit)
        self._arrange()

    def setPlaceholderText(self, text: str):
        """Set the text that shows while the box is empty."""
        self._placeholder = text
        self.edit.setPlaceholderText("" if self._tags else text)

    def set_tags(self, tags: list[Tag]):
        """Replace all tags."""
        for tag in self._tags:
            tag.hide()
            tag.deleteLater()  # Its button may be what was clicked
        self._tags = tags
        for tag in tags:
            tag.show()
        self.setPlaceholderText(self._placeholder)
        self._arrange()
        if self.edit.hasFocus():
            self._show_edit()

    def _show_edit(self):
        self._scroll_bar.setValue(self._scroll_bar.maximum())

    def _line_height(self) -> int:
        return self.edit.fontMetrics().height() + 12

    def _flow(self, right: int) -> tuple[list[tuple[int, int, int]], int, int]:
        """Get the (x, y, width) of each tag, and the x and y of the text field, for lines that end at right."""
        line = self._line_height()
        shortest = min(self.edit.fontMetrics().averageCharWidth() * self.SHORTEST, right - self.LEFT)
        x, y, places = self.LEFT, 0, []
        for tag in self._tags:
            width = tag.fit(right - self.LEFT)
            if x > self.LEFT and x + width > right:
                x, y = self.LEFT, y + line
            places.append((x, y, width))
            x += width + 4
        if x > self.LEFT and x + shortest > right:
            x, y = self.LEFT, y + line
        return places, x, y

    def _arrange(self):
        line = self._line_height()
        right = max(self.width() - self.RIGHT, self.LEFT + 80)
        places, x, y = self._flow(right)
        scrolls = y >= self.MAX_LINES * line
        if scrolls:
            right -= 12
            places, x, y = self._flow(right)
        height = min(y + line, self.MAX_LINES * line)

        bar = self._scroll_bar
        bar.blockSignals(True)
        bar.setRange(0, y + line - height)
        bar.setSingleStep(line)
        bar.setPageStep(height)
        bar.blockSignals(False)
        bar.setGeometry(self.width() - 13, 2, 11, height - 4)
        bar.setVisible(scrolls)
        top = bar.value()
        for tag, (tag_x, tag_y, width) in zip(self._tags, places):
            tag.setGeometry(tag_x, tag_y + 4 - top, width, line - 8)
        self.edit.setGeometry(x, y + 1 - top, right - x, line - 2)
        if self.minimumHeight() != height or self.maximumHeight() != height:
            self.setFixedHeight(height)

    def sizeHint(self) -> QSize:
        return QSize(250, self._line_height())

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if hasattr(self, "edit"):
            self._arrange()

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() in (QEvent.Type.FontChange, QEvent.Type.StyleChange) and hasattr(self, "edit"):
            self._arrange()

    def wheelEvent(self, event):
        if self._scroll_bar.isVisible():
            self._scroll_bar.setValue(self._scroll_bar.value() - event.angleDelta().y() * self._line_height() // 120)
            event.accept()
        else:
            super().wheelEvent(event)

    def mousePressEvent(self, event):
        self.edit.setFocus()

    def eventFilter(self, watched, event):
        """Look active while the text field is."""
        if watched is self.edit and event.type() in (QEvent.Type.FocusIn, QEvent.Type.FocusOut):
            theme.set_property(self, "active", event.type() == QEvent.Type.FocusIn)
            if event.type() == QEvent.Type.FocusIn:
                self._show_edit()
        return super().eventFilter(watched, event)
