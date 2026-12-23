"""Module switcher panel for navigating between Mail, Contacts, Calendar, etc."""

from PySide6.QtCore import QRectF, QSize, Qt, Signal
from PySide6.QtWidgets import (
    QWidget, QBoxLayout, QToolButton, QButtonGroup, QFrame, QSizePolicy
)
from PySide6.QtGui import QColor, QPainter

from mailbench import theme
from mailbench.icons import set_icon


class ModuleButton(QToolButton):
    """A styled button for the module switcher."""

    def __init__(self, module_id: str, tooltip: str, parent=None):
        super().__init__(parent)
        self.module_id = module_id
        set_icon(self, f"module_{module_id}")
        self.setToolTip(tooltip)
        self.setAccessibleName(tooltip)
        self.setCheckable(True)
        self.setAutoRaise(True)
        self.setIconSize(QSize(22, 22))
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self._name = tooltip
        self._badge = ""

    def set_badge(self, count: int):
        """Show a number of unread items on the icon, or nothing for 0."""
        self._badge = "99+" if count > 99 else str(count) if count else ""
        self.setToolTip(f"{self._name} ({count} unread)" if count else self._name)
        self.update()

    def paintEvent(self, event):
        super().paintEvent(event)
        if not self._badge:
            return
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        font = painter.font()
        font.setPixelSize(10)
        font.setBold(True)
        painter.setFont(font)
        width = max(16, painter.fontMetrics().horizontalAdvance(self._badge) + 8)
        area = QRectF(self.width() - width - 1, 1, width, 16)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor("#d93025"))
        painter.drawRoundedRect(area, 8, 8)
        painter.setPen(QColor("white"))
        painter.drawText(area, Qt.AlignmentFlag.AlignCenter, self._badge)


class ModuleSwitcher(QWidget):
    """Icons of the modules for navigation, below each other or as a row."""

    moduleSelected = Signal(str)  # Emits: 'mail', 'calendar', 'contacts', 'tasks', 'notes'

    def __init__(self, parent=None):
        super().__init__(parent)
        self._current_module = 'mail'
        self._setup_ui()

    def _setup_ui(self):
        layout = QBoxLayout(QBoxLayout.Direction.TopToBottom, self)

        # Create button group for exclusive selection
        self._button_group = QButtonGroup(self)
        self._button_group.setExclusive(True)

        # Module buttons
        modules = [
            ('mail', 'Mail', True),
            ('contacts', 'Contacts', True),
            ('calendar', 'Calendar', True),
            ('tasks', 'Tasks', True),
            ('notes', 'Notes', True),
        ]

        self._buttons = {}
        for module_id, tooltip, enabled in modules:
            btn = ModuleButton(module_id, tooltip, self)
            btn.setEnabled(enabled)
            if not enabled:
                btn.setToolTip(f"{tooltip} (Coming Soon)")
            btn.clicked.connect(lambda checked, m=module_id: self._on_button_clicked(m))
            self._button_group.addButton(btn)
            self._buttons[module_id] = btn
            layout.addWidget(btn)

        layout.addStretch()
        self.set_horizontal(False)

        # Set initial selection
        self._buttons['mail'].setChecked(True)

        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)

    def set_horizontal(self, horizontal: bool):
        """Show the icons as a row that fits under a side panel, instead of a strip."""
        layout = self.layout()
        policy = QSizePolicy.Policy
        if horizontal:
            layout.setDirection(QBoxLayout.Direction.LeftToRight)
            layout.setContentsMargins(0, 6, 0, 0)
            layout.setSpacing(2)
            self.setSizePolicy(policy.Expanding, policy.Fixed)
        else:
            layout.setDirection(QBoxLayout.Direction.TopToBottom)
            layout.setContentsMargins(4, 8, 4, 8)
            layout.setSpacing(4)
            self.setSizePolicy(policy.Fixed, policy.Expanding)
        layout.setStretch(layout.count() - 1, 0 if horizontal else 1)  # Keeps the strip at the top
        for button in self._buttons.values():
            button.setMinimumSize(30 if horizontal else 40, 40)
            button.setMaximumSize(60 if horizontal else 40, 40)
            button.setSizePolicy(policy.Expanding if horizontal else policy.Fixed, policy.Fixed)
        theme.set_property(self, "horizontal", horizontal)

    def _on_button_clicked(self, module_id: str):
        if module_id != self._current_module:
            self._current_module = module_id
            self.moduleSelected.emit(module_id)

    def current_module(self) -> str:
        """Return the currently selected module."""
        return self._current_module

    def set_module(self, module_id: str):
        """Programmatically select a module."""
        if module_id in self._buttons:
            self._buttons[module_id].setChecked(True)
            self._current_module = module_id

    def set_badge(self, module_id: str, count: int):
        """Show a number of unread items on a module's icon, or nothing for 0."""
        self._buttons[module_id].set_badge(count)

    def set_module_enabled(self, module_id: str, enabled: bool):
        """Enable or disable a module button."""
        if module_id in self._buttons:
            self._buttons[module_id].setEnabled(enabled)
