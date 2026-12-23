"""Module switcher panel for navigating between Mail, Contacts, Calendar, etc."""

from PySide6.QtCore import QRectF, QSize, Qt, Signal
from PySide6.QtWidgets import (
    QWidget, QVBoxLayout, QToolButton, QButtonGroup, QFrame, QSizePolicy
)
from PySide6.QtGui import QColor, QPainter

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
        self.setFixedSize(40, 40)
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
    """Vertical panel with module icons for navigation."""

    moduleSelected = Signal(str)  # Emits: 'mail', 'calendar', 'contacts', 'tasks', 'notes'

    def __init__(self, parent=None):
        super().__init__(parent)
        self._current_module = 'mail'
        self._setup_ui()

    def _setup_ui(self):
        self.setFixedWidth(48)
        self.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Expanding)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(4, 8, 4, 8)
        layout.setSpacing(4)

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

        # Add stretch to push buttons to top
        layout.addStretch()

        # Set initial selection
        self._buttons['mail'].setChecked(True)

        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)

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
