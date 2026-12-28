"""Widgets shared by the modules: buttons, folder tree, and the header above an email."""

import os
from datetime import datetime
from typing import Callable, Optional

from PySide6.QtCore import QEvent, QRect, QRectF, QSize, Qt
from PySide6.QtGui import QAction, QColor, QFontMetrics, QKeySequence, QPainter, QPalette, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView, QFrame, QHBoxLayout, QLabel, QLineEdit, QMenu, QPushButton, QScrollArea, QSizePolicy, QStyle,
    QStyledItemDelegate, QToolButton, QTreeView, QVBoxLayout, QWidget
)

from mailbench import theme
from mailbench.html_safety import PAPER_LIMITS
from mailbench.icons import get_icon, set_icon

try:
    from PySide6.QtWebEngineCore import QWebEngineScript, QWebEngineSettings
except ImportError:
    QWebEngineSettings = None

COUNT_ROLE = Qt.ItemDataRole.UserRole + 1  # Unread messages in a folder
ICON_ROLE = Qt.ItemDataRole.UserRole + 2  # Name of a folder's icon


def icon_button(action: QAction) -> QToolButton:
    """Create a flat icon button for an action."""
    button = QToolButton()
    button.setDefaultAction(action)
    button.setProperty("flat", True)
    button.setIconSize(QSize(20, 20))
    button.setCursor(Qt.CursorShape.PointingHandCursor)
    button.setAccessibleName(action.text())
    return button


def labeled_button(action: QAction) -> QToolButton:
    """Create a button with the icon and text of an action."""
    button = icon_button(action)
    button.setProperty("labeled", True)
    button.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
    return button


def add_key(widget: QWidget, key: str, handler: Callable) -> QShortcut:
    """Run a handler when a key is pressed in a widget or something inside it."""
    shortcut = QShortcut(QKeySequence(key), widget)
    shortcut.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
    shortcut.activated.connect(lambda: handler())
    return shortcut


def paper_variables() -> dict:
    """Get the CSS variables that fit the light backgrounds of emails to the current colors."""
    dark = theme.is_dark() and hasattr(QWebEngineSettings.WebAttribute, "ForceDarkMode")
    colors = theme.paper_colors(len(PAPER_LIMITS)) if dark else ["initial"] * len(PAPER_LIMITS)  # Leaves them alone
    return {f"--paper-{i}": color for i, color in enumerate(colors)}


def update_web_view(view):
    """Show the page of a browser view in the current colors. Only changes how it looks here."""
    attribute = getattr(QWebEngineSettings.WebAttribute, "ForceDarkMode", None)  # Since Qt 6.7
    if attribute is not None:
        view.settings().setAttribute(attribute, theme.is_dark())
        # A page can't be given a dark background, as that would be changed too
        view.page().setBackgroundColor(QColor("transparent" if theme.is_dark() else theme.SURFACE))
    if not view.settings().testAttribute(QWebEngineSettings.WebAttribute.JavascriptEnabled):  # Shows a received email
        code = "".join(f"document.documentElement.style.setProperty('{name}', '{color}');"
                       for name, color in paper_variables().items())
        # Security: apart from the scripts of emails, which stay off
        view.page().runJavaScript(code, QWebEngineScript.ScriptWorldId.ApplicationWorld.value)


def style_search(edit: QLineEdit, placeholder: str):
    """Make a field look like a search box."""
    edit.setPlaceholderText(placeholder)
    edit.setAccessibleName(placeholder)
    edit.setProperty("search", True)
    edit.setClearButtonEnabled(True)
    action = QAction(edit)
    set_icon(action, "search")
    edit.addAction(action, QLineEdit.ActionPosition.LeadingPosition)


class ClickableCard(QFrame):
    """A frame that can be clicked, if it has a handler."""

    def __init__(self, on_click: Optional[Callable] = None, parent=None):
        super().__init__(parent)
        self._on_click = on_click
        self._pressed = False
        if on_click:
            self.setCursor(Qt.CursorShape.PointingHandCursor)

    def mousePressEvent(self, event):
        self._pressed = event.button() == Qt.MouseButton.LeftButton

    def mouseDoubleClickEvent(self, event):
        self._pressed = False  # The first click was enough

    def mouseReleaseEvent(self, event):
        clicked = self._pressed and event.button() == Qt.MouseButton.LeftButton
        self._pressed = False
        if clicked and self._on_click and self.rect().contains(event.position().toPoint()):
            self._on_click()


def create_attachment_card(name: str, size: str, actions: list[tuple[str, Callable]],
                           on_click: Optional[Callable] = None) -> QFrame:
    """Create a card for an attached file, with a menu of (text, handler)."""
    card = ClickableCard(on_click)
    card.setObjectName("attachCard")
    layout = QHBoxLayout(card)
    layout.setContentsMargins(10, 5, 4, 5)
    layout.setSpacing(8)

    is_image = os.path.splitext(name.lower())[1] in {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".svg"}
    icon_label = QLabel()
    set_icon(icon_label, "image" if is_image else "file", size=22)
    layout.addWidget(icon_label)

    lines = QVBoxLayout()
    lines.setSpacing(0)
    # Names often differ only at the end, where the extension is too
    name_label = ElidedLabel(mode=Qt.TextElideMode.ElideMiddle)
    name_label.setText(name)
    name_label.setMaximumWidth(name_label.fontMetrics().averageCharWidth() * 50)
    name_label.setToolTip(name)
    lines.addWidget(name_label)
    size_label = QLabel(size)
    size_label.setStyleSheet("font-size: 9pt;")
    theme.set_role(size_label, "muted")
    lines.addWidget(size_label)
    layout.addLayout(lines, 1)

    menu_btn = QToolButton()
    menu_btn.setProperty("flat", True)
    set_icon(menu_btn, "more")
    menu_btn.setAccessibleName(f"Actions for {name}")
    menu_btn.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
    menu = QMenu(menu_btn)
    for text, handler in actions:
        menu.addAction(text).triggered.connect(lambda _=False, run=handler: run())
    menu_btn.setMenu(menu)
    layout.addWidget(menu_btn)
    return card


class SideDelegate(QStyledItemDelegate):
    """Paints the rows of a SideTree."""

    def sizeHint(self, option, index) -> QSize:
        return QSize(60, QFontMetrics(option.font).height() + 14)

    def paint(self, painter: QPainter, option, index):
        painter.save()
        area = option.rect.adjusted(2, 0, -10, 0)
        is_folder = bool(index.flags() & Qt.ItemFlag.ItemIsSelectable)
        selected = bool(option.state & QStyle.StateFlag.State_Selected)
        count = index.data(COUNT_ROLE) or 0

        icon = index.data(ICON_ROLE)
        if icon:
            if not index.model().hasChildren(index):
                # Without an arrow, so its room can be used. The icon starts right below the text of the parent.
                area.setLeft(area.left() - self.parent().indentation())
            get_icon(icon, theme.ACCENT_TEXT if selected else "").paint(painter, QRect(area.left(), area.top(), 18, area.height()))
            area.setLeft(area.left() + 26)

        if count:
            text = f"{count:,}"
            painter.setFont(theme.scaled_font(option.font, -2, bold=True))
            # A circle, or wider for more digits
            metrics = painter.fontMetrics()
            height = metrics.height() + 2
            width = max(height, metrics.horizontalAdvance(text) + 12)
            badge = QRectF(area.right() - width + 1, area.center().y() - height / 2 + 0.5, width, height)
            painter.setRenderHint(QPainter.RenderHint.Antialiasing)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(theme.ACCENT))
            painter.drawRoundedRect(badge, height / 2, height / 2)
            painter.setPen(QColor("white"))
            painter.drawText(badge, Qt.AlignmentFlag.AlignCenter, text)
            area.setRight(area.right() - width - 8)

        if is_folder:
            font = theme.scaled_font(option.font, 0, bold=bool(count))
        else:
            font = theme.scaled_font(option.font, -1, bold=True)
        painter.setFont(font)
        painter.setPen(QColor(theme.ACCENT_TEXT if selected else theme.TEXT if is_folder else theme.MUTED))
        text = QFontMetrics(font).elidedText(index.data() or "", Qt.TextElideMode.ElideRight, area.width())
        painter.drawText(area, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, text)
        painter.restore()


class SideTree(QTreeView):
    """The folder tree of a side panel."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setHeaderHidden(True)
        self.setIndentation(14)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.setMouseTracking(True)
        self.setItemDelegate(SideDelegate(self))
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        # drawRow paints the selection
        colors = self.palette()
        colors.setColor(QPalette.ColorRole.Base, Qt.GlobalColor.transparent)
        colors.setColor(QPalette.ColorRole.Highlight, Qt.GlobalColor.transparent)
        self.setPalette(colors)

    def is_marked(self, index) -> bool:
        """Check if a row must stand out, as messages are dragged over it."""
        return False

    def drawRow(self, painter, option, index):
        area = QRectF(option.rect).adjusted(4, 1, -4, -1)
        if self.is_marked(index):
            painter.fillRect(option.rect, QColor(theme.DROP))
        elif index.flags() & Qt.ItemFlag.ItemIsSelectable:
            painter.save()
            painter.setRenderHint(QPainter.RenderHint.Antialiasing)
            hovered = self.indexAt(self.viewport().mapFromGlobal(self.cursor().pos())) == index
            theme.draw_row(painter, area, self.selectionModel().isSelected(index), hovered)
            painter.restore()
        super().drawRow(painter, option, index)


class ElidedLabel(QLabel):
    """Label for a single line that is shortened instead of widening the window."""

    def __init__(self, parent=None, mode=Qt.TextElideMode.ElideRight):
        super().__init__(parent)
        self._mode = mode
        self.setTextFormat(Qt.TextFormat.PlainText)
        self.setSizePolicy(QSizePolicy.Policy.Maximum, QSizePolicy.Policy.Preferred)

    def minimumSizeHint(self) -> QSize:
        return QSize(min(130, self.sizeHint().width()), super().minimumSizeHint().height())

    def paintEvent(self, event):
        painter = QPainter(self)
        text = self.fontMetrics().elidedText(self.text(), self._mode, self.width())
        painter.setPen(self.palette().color(self.foregroundRole()))
        painter.drawText(self.rect(), Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, text)


class Avatar(QWidget):
    """A circle with someone's initials."""

    def __init__(self, size: int, parent=None):
        super().__init__(parent)
        self.setFixedSize(size, size)
        self._name = self._key = ""

    def set_person(self, name: str, key: str = ""):
        self._name = name
        self._key = key
        self.update()

    def paintEvent(self, event):
        if self._name or self._key:
            theme.draw_avatar(QPainter(self), QRectF(self.rect()), self._name or self._key, self._key)


def parse_kerio_date(text: str) -> Optional[datetime]:
    """Parse a date like '20260131T235900...'."""
    try:
        return datetime.strptime(text[:8] + text[9:15], "%Y%m%d%H%M%S")
    except (TypeError, ValueError):
        return None


def format_full_date(text: str) -> str:
    """Format the date of an email with its time."""
    date = parse_kerio_date(text)
    if not date:
        return text or ""
    year = f", {date.year}" if date.year != datetime.now().year else ""
    return f"{date:%a, %b} {date.day}{year}, {date.hour % 12 or 12}:{date:%M %p}"


class RecipientList(QScrollArea):
    """Everyone who got an email. Scrolls if there are too many, to leave room for the email."""

    MAX_LINES = 6

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setWidgetResizable(True)
        self.label = QLabel()
        self.label.setTextFormat(Qt.TextFormat.PlainText)
        self.label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.label.setWordWrap(True)
        self.label.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)
        theme.set_role(self.label, "muted")
        self.setWidget(self.label)
        self.label.setAutoFillBackground(False)
        self.viewport().setAutoFillBackground(False)
        self.label.installEventFilter(self)  # Its font follows the font size setting

    def set_recipients(self, to: str, cc: str):
        self.label.setText("\n".join(f"{name}: {people}" for name, people in (("To", to), ("Cc", cc)) if people))
        self.verticalScrollBar().setValue(0)
        self.setVisible(bool(self.label.text()))
        self._fit()

    def _fit(self):
        height = max(0, self.label.heightForWidth(self.width()))  # -1 without text
        limit = self.label.fontMetrics().lineSpacing() * self.MAX_LINES
        # Otherwise a scroll bar can take room from the text, which then needs one more line
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded if height > limit
                                        else Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setFixedHeight(min(height, limit))

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._fit()

    def eventFilter(self, watched, event):
        if watched is self.widget() and event.type() in (QEvent.Type.FontChange, QEvent.Type.StyleChange):
            self._fit()
        return super().eventFilter(watched, event)


class AttachmentGrid(QScrollArea):
    """Cards in as many equal columns as fit. Scrolls if there are too many, to leave room for the email."""

    MAX_ROWS = 3
    GAP = 8

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self._cards = []
        self.setWidget(QWidget())
        self.widget().setAutoFillBackground(False)
        self.viewport().setAutoFillBackground(False)

    def set_cards(self, cards: list[QWidget], keep_position: bool = False):
        position = self.verticalScrollBar().value() if keep_position else 0
        for card in self._cards:
            card.hide()
            card.deleteLater()
        self._cards = cards
        for card in cards:
            card.setParent(self.widget())
            card.show()
        self._arrange()
        self.verticalScrollBar().setValue(position)

    def _arrange(self):
        if not self._cards:
            self.setFixedHeight(0)
            return
        width = self.viewport().width()
        # Room for about 25 letters beside the icon and the menu
        wanted = self.fontMetrics().averageCharWidth() * 25 + 90
        columns = max(1, (width + self.GAP) // (wanted + self.GAP))
        # A few cards don't need the whole width
        card_width = min((width - (columns - 1) * self.GAP) // columns, wanted * 3 // 2)
        card_height = max(card.sizeHint().height() for card in self._cards)
        step = card_height + self.GAP
        for i, card in enumerate(self._cards):
            card.setGeometry(i % columns * (card_width + self.GAP), i // columns * step, card_width, card_height)
        rows = (len(self._cards) + columns - 1) // columns
        self.widget().resize(width, rows * step - self.GAP)
        self.verticalScrollBar().setSingleStep(step // 2)
        # The half row at the bottom shows that there are more
        self.setFixedHeight(rows * step - self.GAP if rows <= self.MAX_ROWS else self.MAX_ROWS * step + card_height // 2)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._arrange()

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() in (QEvent.Type.FontChange, QEvent.Type.StyleChange):
            self._arrange()


class AttachmentArea(QWidget):
    """The attached files of an email, below their number. Hidden without any."""

    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)
        self.count = QLabel()
        self.count.setStyleSheet("font-weight: 600;")
        theme.set_role(self.count, "muted")
        row = QHBoxLayout()
        row.setSpacing(12)
        row.addWidget(self.count)
        self._on_save_all: Optional[Callable] = None
        self.save_all_button = QPushButton("Save All...")
        self.save_all_button.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.save_all_button.clicked.connect(lambda: self._on_save_all())
        row.addWidget(self.save_all_button)
        row.addStretch(1)
        layout.addLayout(row)
        self.grid = AttachmentGrid()
        layout.addWidget(self.grid)
        self.hide()

    def set_cards(self, cards: list[QWidget], keep_position: bool = False, on_save_all: Optional[Callable] = None):
        """Show cards from create_attachment_card, in place of the current ones."""
        self.count.setText(f"{len(cards)} attachments")
        self.count.setVisible(len(cards) > 1)
        self._on_save_all = on_save_all
        self.save_all_button.setVisible(len(cards) > 1 and on_save_all is not None)
        self.grid.set_cards(cards, keep_position)
        self.setVisible(bool(cards))


class ButtonRow(QWidget):
    """Labeled buttons for actions, or only their icons where the text doesn't fit. The last one is set apart."""

    def __init__(self, actions: list[QAction], parent=None):
        super().__init__(parent)
        self._buttons = [labeled_button(action) for action in actions]
        self._layout = QHBoxLayout(self)
        self._layout.setContentsMargins(0, 0, 0, 0)
        self._layout.setSpacing(6)
        for button in self._buttons:
            if button is self._buttons[-1]:
                self._layout.addSpacing(16)
            self._layout.addWidget(button)
        self._layout.addStretch(1)
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Fixed)

    def minimumSizeHint(self) -> QSize:
        return QSize(0, super().minimumSizeHint().height())

    def _fit(self):
        for style in (Qt.ToolButtonStyle.ToolButtonTextBesideIcon, Qt.ToolButtonStyle.ToolButtonIconOnly):
            for button in self._buttons:
                button.setToolButtonStyle(style)
            if self._layout.sizeHint().width() <= self.width():
                break

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._fit()

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() in (QEvent.Type.FontChange, QEvent.Type.StyleChange):
            self._fit()


class MessageHeader(QWidget):
    """The actions, subject, sender and recipients above an email. The last action is to delete it.

    print_action and headers_action get an icon at the far right.
    """

    def __init__(self, actions: list[QAction], print_action: QAction, headers_action: QAction, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 4)
        layout.setSpacing(10)

        # Near the message list, and always in the same place
        self.buttons = ButtonRow(actions)
        row = QHBoxLayout()
        row.setSpacing(6)
        row.addWidget(self.buttons, 1)
        row.addWidget(icon_button(print_action))
        self.headers_button = icon_button(headers_action)
        row.addWidget(self.headers_button)
        layout.addLayout(row)

        self.subject = QLabel()
        self.subject.setTextFormat(Qt.TextFormat.PlainText)
        self.subject.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.subject.setStyleSheet("font-size: 15pt; font-weight: 600;")
        self.subject.setWordWrap(True)
        layout.addWidget(self.subject)

        person = QHBoxLayout()
        person.setSpacing(10)
        self._avatar = Avatar(38)
        person.addWidget(self._avatar, 0, Qt.AlignmentFlag.AlignTop)
        lines = QVBoxLayout()
        lines.setSpacing(0)
        person.addLayout(lines, 1)
        layout.addLayout(person)

        sender = QHBoxLayout()
        sender.setSpacing(6)
        self.sender = ElidedLabel()
        self.sender.setStyleSheet("font-weight: 600;")
        sender.addWidget(self.sender)
        self.warning = QLabel()  # About the sender
        self.warning.hide()
        sender.addWidget(self.warning)
        # Always in view, as names can be faked
        self.address = ElidedLabel()
        theme.set_role(self.address, "muted")
        sender.addWidget(self.address)
        sender.addStretch(1)
        self.date = QLabel()
        theme.set_role(self.date, "muted")
        sender.addWidget(self.date)
        lines.addLayout(sender)

        self.recipients = RecipientList()
        lines.addWidget(self.recipients)

        self.attachments = AttachmentArea()
        layout.addWidget(self.attachments)
        self.setSizePolicy(QSizePolicy.Policy.Preferred, QSizePolicy.Policy.Minimum)  # Grows with long subjects
        self.clear()

    def clear(self):
        """Hide everything while no email is shown."""
        self.subject.clear()
        self.warning.hide()
        self.recipients.set_recipients("", "")
        self.attachments.set_cards([])
        self.hide()

    def set_message(self, name: str, email: str, subject: str, date: str):
        """Show an email, before its recipients are known."""
        self.subject.setText(subject)
        self._avatar.set_person(name or email or "Unknown", email)
        self.sender.setText(name or email or "Unknown")
        self.address.setText(email if name else "")
        self.address.setToolTip(email)
        self.date.setText(format_full_date(date))
        self.recipients.set_recipients("", "")
        self.show()


class ImagesBanner(QWidget):
    """The bar above an email whose images were blocked. Hidden until needed."""

    def __init__(self, on_load: Callable, on_trust: Callable, parent=None):
        super().__init__(parent)
        self.setObjectName("imagesBanner")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(8, 6, 8, 6)
        layout.setSpacing(6)
        layout.addWidget(QLabel("Images blocked."))
        self.load_button = QPushButton("Load images")
        self.load_button.clicked.connect(lambda: on_load())
        self.trust_button = QPushButton()
        self.trust_button.clicked.connect(lambda: on_trust())
        for button in (self.load_button, self.trust_button):
            button.setCursor(Qt.CursorShape.PointingHandCursor)
            layout.addWidget(button)
        layout.addStretch()
        self.hide()

    def show_for(self, email: str):
        """Show the bar for an email from an address."""
        self.trust_button.setText(f"Always Load from {email}")
        self.trust_button.setVisible(bool(email))
        self.show()
