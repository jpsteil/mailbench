"""Contact list model and delegate for Qt views."""

import json
from typing import Optional, List

from PySide6.QtCore import QAbstractListModel, QModelIndex, QRect, QRectF, QSize, Qt
from PySide6.QtWidgets import QStyledItemDelegate, QStyle
from PySide6.QtGui import QColor, QFontMetrics, QPainter

from mailbench import theme


class ContactListModel(QAbstractListModel):
    """Model for displaying contacts in a list view."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._contacts: List[dict] = []
        self._filtered_contacts: List[dict] = []
        self._filter_text: str = ""

    def rowCount(self, parent=QModelIndex()) -> int:
        if parent.isValid():
            return 0
        return len(self._filtered_contacts)

    def data(self, index: QModelIndex, role: int = Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None

        contact = self._filtered_contacts[index.row()]

        if role == Qt.ItemDataRole.DisplayRole:
            return contact.get("common_name", "")
        elif role == Qt.ItemDataRole.UserRole:
            return contact
        elif role == Qt.ItemDataRole.UserRole + 1:
            # Primary email
            emails = contact.get("email_addresses", [])
            if isinstance(emails, str):
                try:
                    emails = json.loads(emails)
                except (json.JSONDecodeError, TypeError):
                    emails = []
            if emails:
                first = emails[0]
                if isinstance(first, dict):
                    return first.get("address", "")
                return str(first)
            return ""
        elif role == Qt.ItemDataRole.UserRole + 2:
            # Company
            return contact.get("company", "")

        return None

    def set_contacts(self, contacts: List[dict]):
        """Set the full contact list."""
        self.beginResetModel()
        # Sort contacts by name
        self._contacts = sorted(contacts, key=lambda c: (
            c.get("common_name") or
            f"{c.get('last_name', '')} {c.get('first_name', '')}".strip() or
            ""
        ).lower())
        self._apply_filter()
        self.endResetModel()

    def clear(self):
        """Clear all contacts."""
        self.beginResetModel()
        self._contacts = []
        self._filtered_contacts = []
        self.endResetModel()

    def set_filter(self, text: str):
        """Filter contacts by search text."""
        self.beginResetModel()
        self._filter_text = text.lower().strip()
        self._apply_filter()
        self.endResetModel()

    def _apply_filter(self):
        """Apply current filter to contacts."""
        if not self._filter_text:
            self._filtered_contacts = self._contacts[:]
            return

        self._filtered_contacts = []
        for contact in self._contacts:
            # Search in name
            name = contact.get("common_name", "") or ""
            first = contact.get("first_name", "") or ""
            last = contact.get("last_name", "") or ""
            company = contact.get("company", "") or ""

            # Search in emails
            emails_str = ""
            emails = contact.get("email_addresses", [])
            if isinstance(emails, str):
                emails_str = emails
            elif isinstance(emails, list):
                for e in emails:
                    if isinstance(e, dict):
                        emails_str += e.get("address", "") + " "
                    else:
                        emails_str += str(e) + " "

            search_text = f"{name} {first} {last} {company} {emails_str}".lower()
            if self._filter_text in search_text:
                self._filtered_contacts.append(contact)

    def get_contact(self, row: int) -> Optional[dict]:
        """Get contact data by row index."""
        if 0 <= row < len(self._filtered_contacts):
            return self._filtered_contacts[row]
        return None

    def find_index(self, item_id: str) -> QModelIndex:
        """Find model index for a contact by item_id."""
        for i, contact in enumerate(self._filtered_contacts):
            if contact.get("item_id") == item_id:
                return self.createIndex(i, 0)
        return QModelIndex()

    def refresh(self):
        """Refresh the view."""
        self.beginResetModel()
        self._apply_filter()
        self.endResetModel()


class ContactDelegate(QStyledItemDelegate):
    """Custom delegate for rendering contact list items."""

    AVATAR = 36

    def __init__(self, parent=None):
        super().__init__(parent)

    def sizeHint(self, option, index) -> QSize:
        lines = QFontMetrics(option.font).height() + QFontMetrics(theme.scaled_font(option.font, -1)).height()
        return QSize(100, max(self.AVATAR, lines + 3) + 18)

    def paint(self, painter: QPainter, option, index: QModelIndex):
        painter.save()

        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        theme.draw_row(painter, QRectF(option.rect).adjusted(6, 1, -6, -1),
                       bool(option.state & QStyle.StateFlag.State_Selected),
                       bool(option.state & QStyle.StateFlag.State_MouseOver))

        # Get contact data
        contact = index.data(Qt.ItemDataRole.UserRole)
        if not contact:
            painter.restore()
            return

        name = contact.get("common_name", "") or ""
        if not name:
            first = contact.get("first_name", "") or ""
            last = contact.get("last_name", "") or ""
            name = f"{first} {last}".strip()

        # Get primary email
        emails = contact.get("email_addresses", [])
        if isinstance(emails, str):
            try:
                emails = json.loads(emails)
            except (json.JSONDecodeError, TypeError):
                emails = []
        primary_email = ""
        if emails:
            first_email = emails[0]
            if isinstance(first_email, dict):
                primary_email = first_email.get("address", "")
            else:
                primary_email = str(first_email)

        # Get primary phone if no email
        phones = contact.get("phone_numbers", [])
        if isinstance(phones, str):
            try:
                phones = json.loads(phones)
            except (json.JSONDecodeError, TypeError):
                phones = []
        primary_phone = ""
        if phones:
            first_phone = phones[0]
            if isinstance(first_phone, dict):
                primary_phone = first_phone.get("number", "")
            else:
                primary_phone = str(first_phone)

        company = contact.get("company", "") or ""

        area = option.rect.adjusted(16, 0, -16, 0)
        avatar = QRectF(area.left(), area.top() + (area.height() - self.AVATAR) / 2, self.AVATAR, self.AVATAR)
        theme.draw_avatar(painter, avatar, name or primary_email, primary_email)

        # Name, with the email, phone, or company below
        name_font = theme.scaled_font(option.font, bold=True)
        detail_font = theme.scaled_font(option.font, -1)
        heights = [QFontMetrics(name_font).height(), QFontMetrics(detail_font).height()]
        detail = primary_email or primary_phone or company
        left = area.left() + self.AVATAR + 10
        top = area.top() + (area.height() - sum(heights) - 3) // 2
        for text, font, height, color in ((name or "(No Name)", name_font, heights[0], theme.TEXT),
                                          (detail, detail_font, heights[1], theme.MUTED)):
            line = QRect(left, top, area.right() - left, height)
            painter.setFont(font)
            painter.setPen(QColor(color))
            painter.drawText(line, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
                             QFontMetrics(font).elidedText(text, Qt.TextElideMode.ElideRight, line.width()))
            top += height + 3

        painter.restore()
