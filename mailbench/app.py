"""Main application window using PySide6."""

import sys
import os
import html
import logging
import re
import subprocess
import platform
from datetime import datetime, date, timedelta
from typing import Optional, Any
import threading

from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QSplitter, QTreeView, QListView, QTextEdit, QLabel,
    QStatusBar, QMenu, QMenuBar, QMessageBox, QFrame,
    QStyledItemDelegate, QStyle, QAbstractItemView, QSizePolicy,
    QPushButton, QDialog, QFileDialog, QGridLayout, QStackedWidget,
    QToolButton, QProgressDialog, QInputDialog
)
try:
    from PySide6.QtWebEngineWidgets import QWebEngineView
    from PySide6.QtWebEngineCore import QWebEngineSettings
    HAS_WEBENGINE = True
except ImportError:
    HAS_WEBENGINE = False
from PySide6.QtCore import (
    Qt, QAbstractListModel, QModelIndex, QSize, Signal, Slot,
    QTimer, QThread, QObject, QSettings, QMetaObject, Q_ARG, QGenericArgument,
    QEvent, QPoint, QMimeData, QRect, QRectF, QUrl
)
from PySide6.QtGui import (
    QFont, QFontMetrics, QPainter, QColor, QPen, QBrush, QAction,
    QStandardItemModel, QStandardItem, QPalette, QIcon, QKeySequence,
    QShortcut, QPixmap, QDrag, QDesktopServices
)

from PySide6.QtPrintSupport import QPrintDialog, QPrinter
from shiboken6 import isValid

from mailbench.database import Database
from mailbench.kerio_client import KerioConnectionPool, SyncManager, KerioConfig
from mailbench.blocklist import BlocklistManager
from mailbench.calendar_manager import CalendarManager
from mailbench.contacts_manager import ContactsManager
from mailbench.folder_items import NoteManager, TaskManager
from mailbench.addresses import format_address
from mailbench.assistant_access import AssistantAccess
from mailbench.log import get_log_path, set_up as set_up_log
from mailbench.mailto import MailtoListener, needs_confirmation, parse_mailto, request_from_args, send_to_running
from mailbench.message_search import MessageSearch
from mailbench.new_mail import NewMailPopups
from mailbench.opened_files import OpenedFiles, new_path
from mailbench.outbox import Outbox
from mailbench.undo import MoveBatch
from mailbench import app_icon, launcher, printing, spelling, theme
from mailbench.dialogs.headers_dialog import HeadersDialog
from mailbench.html_safety import block_remote_images, link_addresses, name_papers, sanitize_html, with_content_policy
from mailbench.icons import get_icon, set_icon, update_icons
from mailbench.quoted_text import FOLD_STYLE, fold_quotes, text_to_html
from mailbench.version import __version__
from mailbench.views.calendar_view import CalendarView
from mailbench.views.folder_panel import MESSAGE_MIME_TYPE, FolderPanel
from mailbench.views.module_switcher import ModuleSwitcher
from mailbench.views.contacts_panel import ContactsPanel
from mailbench.views.contact_detail import ContactDetailView
from mailbench.views.notes_view import NotesView
from mailbench.views.search_box import SearchBox
from mailbench.views.tasks_view import TasksView
from mailbench.views.undo_bar import UndoBar
from mailbench.views.widgets import (
    ImagesBanner, MessageHeader, add_key, create_attachment_card, icon_button, paper_variables, parse_kerio_date,
    update_web_view
)


log = logging.getLogger(__name__)


def display_html(body: str, subject: str, allow_images: bool, fold: bool = True) -> tuple[str, bool]:
    """Prepare a received HTML body for display.

    Returns (html, whether remote images were blocked). Without fold, the
    quoted messages, web addresses and fonts are left as they are, for QTextEdit.
    """
    body = sanitize_html(body)
    blocked = False
    if not allow_images:
        original = body
        body = block_remote_images(body)
        blocked = body != original
    if fold:
        body, rules = name_papers(link_addresses(fold_quotes(body, subject)))
        rules += " :root {" + "".join(f" {name}: {color};" for name, color in paper_variables().items()) + " }"
        body = with_content_policy(with_style(body, rules), allow_images)
    return body, blocked


def with_style(body: str, rules: str = "") -> str:
    """Add the default fonts and spacing, and other style rules, to an HTML body."""
    style = ("<style>body { font-family: sans-serif; margin: 8px 3px; } p { margin: 0.3em 0; } div { margin: 0; }"
             f"{FOLD_STYLE}{rules}</style>")
    if body.lower().strip().startswith(('<!doctype', '<html')):
        # Insert style after <head> or <html> tag
        for tag in ['<head>', '<HEAD>', '<html>', '<HTML>']:
            if tag in body:
                return body.replace(tag, tag + style, 1)
        return body
    return f"<html><head>{style}</head><body>{body}</body></html>"


def display_text(body: str, subject: str) -> str:
    """Convert a received plain text body to HTML for display."""
    return with_style("<div style='white-space: pre-wrap; overflow-wrap: anywhere;'>"
                      f"{link_addresses(text_to_html(body, subject))}</div>")


def detect_homograph(domain: str) -> tuple[bool, str]:
    """Detect potential homograph attacks in a domain.

    Returns (is_homograph, explanation).
    """
    # Common lookalike substitutions
    lookalikes = {
        # Cyrillic lookalikes for Latin
        '\u0430': 'a',  # Cyrillic а
        '\u0435': 'e',  # Cyrillic е
        '\u043e': 'o',  # Cyrillic о
        '\u0440': 'p',  # Cyrillic р
        '\u0441': 'c',  # Cyrillic с
        '\u0445': 'x',  # Cyrillic х
        '\u0443': 'y',  # Cyrillic у
        # Greek lookalikes
        '\u03b1': 'a',  # Greek α
        '\u03bf': 'o',  # Greek ο
        # Common number/letter substitutions
        '0': 'o',
        '1': 'l',
        '5': 's',
        # Common typosquatting
        'rn': 'm',  # "rn" looks like "m"
    }

    # Check for mixed scripts (Latin + Cyrillic/Greek)
    has_latin = bool(re.search(r'[a-zA-Z]', domain))
    has_cyrillic = bool(re.search(r'[\u0400-\u04FF]', domain))
    has_greek = bool(re.search(r'[\u0370-\u03FF]', domain))

    if has_latin and (has_cyrillic or has_greek):
        return (True, "Domain mixes Latin with Cyrillic/Greek characters (possible homograph attack)")

    # Check for lookalike characters
    domain_lower = domain.lower()
    for char, looks_like in lookalikes.items():
        if char in domain_lower:
            return (True, f"Domain contains characters that look like '{looks_like}'")

    # Check for "rn" -> "m" substitution in common words
    common_targets = ['paypal', 'amazon', 'google', 'microsoft', 'apple', 'bank', 'secure', 'login']
    for target in common_targets:
        # Check if domain contains something like "arnazon" (rn instead of m)
        rn_variant = target.replace('m', 'rn')
        if rn_variant in domain_lower and target not in domain_lower:
            return (True, f"Domain may be impersonating '{target}'")

    return (False, "")


def analyze_url_safety(url_str: str) -> tuple[bool, str, list[str]]:
    """Analyze a URL for potential security risks.

    Returns (is_suspicious, domain, warnings_list).
    """
    from urllib.parse import urlparse

    warnings = []

    try:
        parsed = urlparse(url_str)
        domain = parsed.netloc or parsed.path.split('/')[0]

        # Remove port if present for display
        display_domain = domain.split(':')[0] if ':' in domain else domain

        # Check for IP address instead of domain name
        ip_pattern = r'^(\d{1,3}\.){3}\d{1,3}$'
        if re.match(ip_pattern, display_domain):
            warnings.append("This link uses an IP address instead of a domain name")

        # Check for punycode/IDN (internationalized domain)
        if 'xn--' in domain.lower():
            warnings.append("This link uses an internationalized domain name (IDN)")

        # Check for homograph attacks
        is_homograph, homograph_warning = detect_homograph(display_domain)
        if is_homograph:
            warnings.append(homograph_warning)

        # Common URL shorteners (potential for hiding malicious URLs)
        shorteners = {'bit.ly', 'tinyurl.com', 't.co', 'goo.gl', 'ow.ly', 'is.gd',
                      'buff.ly', 'adf.ly', 'j.mp', 'tr.im', 'v.gd', 'shorturl.at'}
        if display_domain.lower() in shorteners:
            warnings.append("This is a URL shortener - the final destination is hidden")

        # Check for suspicious patterns in domain
        # Double extensions like .com.evil.com
        parts = display_domain.lower().split('.')
        trusted_tlds = {'com', 'org', 'net', 'edu', 'gov', 'io', 'co'}
        for i, part in enumerate(parts[:-1]):  # Skip the actual TLD
            if part in trusted_tlds:
                warnings.append(f"Domain contains '{part}' but it's not the actual domain")
                break

        # HTTP instead of HTTPS
        if parsed.scheme == 'http':
            warnings.append("This link uses unencrypted HTTP (not HTTPS)")

        is_suspicious = len(warnings) > 0
        return (is_suspicious, display_domain, warnings)

    except Exception:
        return (True, url_str, ["Could not parse URL"])


def show_link_warning(url_str: str, parent=None) -> bool:
    """Show a warning dialog for external links.

    Returns True if user wants to proceed, False otherwise.
    """
    is_suspicious, domain, warnings = analyze_url_safety(url_str)

    if is_suspicious:
        # Show warning dialog
        msg = QMessageBox(parent)
        msg.setWindowTitle("Security Warning")
        msg.setIcon(QMessageBox.Icon.Warning)
        msg.setText(f"You are about to open a link to:\n\n{domain}")

        warning_text = "\n".join(f"• {w}" for w in warnings)
        msg.setInformativeText(f"Warnings:\n{warning_text}\n\nDo you want to continue?")
        msg.setDetailedText(f"Full URL:\n{url_str}")
        msg.setStandardButtons(QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        msg.setDefaultButton(QMessageBox.StandardButton.No)
        return msg.exec() == QMessageBox.StandardButton.Yes
    else:
        # Show confirmation for normal links
        msg = QMessageBox(parent)
        msg.setWindowTitle("Open Link")
        msg.setIcon(QMessageBox.Icon.Question)
        msg.setText(f"Open link to:\n\n{domain}")
        msg.setDetailedText(f"Full URL:\n{url_str}")
        msg.setStandardButtons(QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        msg.setDefaultButton(QMessageBox.StandardButton.Yes)
        return msg.exec() == QMessageBox.StandardButton.Yes


# Custom WebEngine page to intercept link clicks
if HAS_WEBENGINE:
    from PySide6.QtWebEngineCore import QWebEnginePage

    from mailbench.fit_images import fit_images

    class ExternalLinkPage(QWebEnginePage):
        """Dummy page that captures URL and opens in external browser."""

        def __init__(self, parent_page):
            super().__init__(parent_page)
            self._parent_page = parent_page

        def acceptNavigationRequest(self, url, nav_type, is_main_frame):
            url_str = url.toString()
            if url_str.startswith('http://') or url_str.startswith('https://'):
                if show_link_warning(url_str):
                    from PySide6.QtGui import QDesktopServices
                    QDesktopServices.openUrl(url)
            # Always reject - this page is just for capturing the URL
            self.deleteLater()
            return False

    class SafeLinkPage(QWebEnginePage):
        """WebEngine page that intercepts link clicks for safety checks."""

        imageBlocked = Signal()  # By the content policy of the email

        def __init__(self, parent=None):
            super().__init__(parent)
            fit_images(self)

        def javaScriptConsoleMessage(self, level, message, line, source):
            """Notice blocked images. Not printed, as addresses can contain the session ID."""
            if "Content Security Policy" in message and "image" in message:
                self.imageBlocked.emit()

        def createWindow(self, window_type):
            """Handle target="_blank" links by creating a dummy page to capture URL."""
            # Return a dummy page that will capture the URL and open externally
            return ExternalLinkPage(self)

        def acceptNavigationRequest(self, url, nav_type, is_main_frame):
            url_str = url.toString()

            # Allow internal navigation (data: URLs for setHtml, about:blank)
            if url_str.startswith('data:') or url_str == 'about:blank':
                return True

            # Skip empty or javascript URLs
            if not url_str or url_str.startswith('javascript:'):
                return False

            # External URL (http/https) - show warning and open in default browser
            if url_str.startswith('http://') or url_str.startswith('https://'):
                if show_link_warning(url_str):
                    from PySide6.QtGui import QDesktopServices
                    QDesktopServices.openUrl(url)
                return False  # Don't navigate in the email viewer

            # Block other URL schemes
            return False


class MessageData:
    """Container for message data."""
    def __init__(self, data: dict):
        self.item_id = data.get('item_id', '')
        self.sender_name = data.get('sender_name', '')
        self.sender_email = data.get('sender_email', '')
        self.to_name = data.get('to_name', '')
        self.to_email = data.get('to_email', '')
        self.to_count = data.get('to_count', 0)
        self.recipients = data.get('to_all') or f"{self.to_name}\n{self.to_email}"  # All of them, for searching
        self.subject = data.get('subject', '') or '(No Subject)'
        self.date_received = data.get('date_received', '')
        self.size = data.get('size', 0)
        self.is_read = data.get('is_read', True)
        self.is_flagged = data.get('is_flagged', False)
        self.is_answered = data.get('is_answered', False)
        self.is_forwarded = data.get('is_forwarded', False)
        self.has_attachments = data.get('has_attachments', False)
        self._raw = data
        received = parse_kerio_date(self.date_received)
        self.day: Optional[date] = received.date() if received else None

    @property
    def sender_display(self) -> str:
        return self.sender_name or self.sender_email or 'Unknown'

    @property
    def recipient_display(self) -> str:
        """Display string for recipients (used in Sent/Drafts folders)."""
        name = self.to_name or self.to_email or 'Unknown'
        if self.to_count > 1:
            return f"{name} (+{self.to_count - 1})"
        return name

    @property
    def date_display(self) -> str:
        """Format date for display."""
        try:
            if not self.date_received or len(self.date_received) < 15:
                return self.date_received or ""
            date_part = self.date_received[:8]
            time_part = self.date_received[9:15]
            dt = datetime.strptime(f"{date_part}{time_part}", "%Y%m%d%H%M%S")

            today = date.today()
            msg_date = dt.date()

            if msg_date == today:
                hour = dt.hour % 12 or 12
                return f"{hour}:{dt.strftime('%M')} {dt.strftime('%p')}"
            elif msg_date == today - timedelta(days=1):
                hour = dt.hour % 12 or 12
                return f"{hour}:{dt.strftime('%M')} {dt.strftime('%p')}"
            elif today - timedelta(days=7) < msg_date < today:
                return f"{dt:%a} {dt.month}/{dt.day}"
            else:
                return f"{dt.month}/{dt.day}/{dt.year}"
        except Exception:
            return self.date_received or ""

    @property
    def size_display(self) -> str:
        """Format size for display."""
        if not self.size:
            return ""
        if self.size < 1024:
            return f"{self.size} B"
        elif self.size < 1024 * 1024:
            return f"{self.size / 1024:.1f} kB"
        else:
            return f"{self.size / (1024 * 1024):.1f} MB"


def day_heading(day: Optional[date], today: date) -> str:
    """Get the heading a day's messages are listed under."""
    if day is None:
        return ""
    if day >= today:
        return "Today"
    if day == today - timedelta(days=1):
        return "Yesterday"
    if day > today - timedelta(days=7):
        return "Last 7 days"
    return f"{day:%B}" if day.year == today.year else f"{day:%B %Y}"


class MessageListModel(QAbstractListModel):
    """Model for the message list."""

    HEADING_ROLE = Qt.ItemDataRole.UserRole + 1  # Text above the first message of a period

    def __init__(self, parent=None):
        super().__init__(parent)
        self._messages: list[MessageData] = []
        self._message_map: dict[str, int] = {}  # item_id -> index
        self._filtered_messages: list[MessageData] = []
        self._search = MessageSearch()

    def rowCount(self, parent=QModelIndex()) -> int:
        return len(self._filtered_messages)

    def data(self, index: QModelIndex, role: int = Qt.ItemDataRole.DisplayRole) -> Any:
        if not index.isValid() or index.row() >= len(self._filtered_messages):
            return None

        msg = self._filtered_messages[index.row()]

        if role == Qt.ItemDataRole.DisplayRole:
            return msg
        elif role == Qt.ItemDataRole.UserRole:
            return msg.item_id
        elif role == Qt.ItemDataRole.AccessibleTextRole:
            state = "" if msg.is_read else "Unread, "
            return f"{state}{msg.sender_display}, {msg.subject}, {msg.date_display}"
        elif role == self.HEADING_ROLE:
            return self.heading(index.row())

        return None

    def heading(self, row: int) -> str:
        """Get the heading above a message, if it's the first one of its period."""
        day = self._filtered_messages[row].day
        previous = self._filtered_messages[row - 1].day if row else None
        if day == previous:
            return ""
        today = date.today()
        heading = day_heading(day, today)
        return heading if heading != day_heading(previous, today) else ""

    def flags(self, index: QModelIndex) -> Qt.ItemFlag:
        """Return item flags - enable dragging."""
        default_flags = super().flags(index)
        if index.isValid():
            return default_flags | Qt.ItemFlag.ItemIsDragEnabled
        return default_flags

    def mimeTypes(self) -> list[str]:
        """Return supported MIME types for drag."""
        return [MESSAGE_MIME_TYPE]

    def mimeData(self, indexes: list[QModelIndex]):
        """Create MIME data for drag operation."""
        from PySide6.QtCore import QMimeData
        mime_data = QMimeData()
        item_ids = []
        for index in indexes:
            if index.isValid():
                msg = self._filtered_messages[index.row()]
                item_ids.append(msg.item_id)
        if item_ids:
            mime_data.setData(MESSAGE_MIME_TYPE, ",".join(item_ids).encode())
        return mime_data

    def supportedDragActions(self) -> Qt.DropAction:
        """Return supported drag actions."""
        return Qt.DropAction.MoveAction

    def clear(self):
        """Clear all messages."""
        self.beginResetModel()
        self._messages.clear()
        self._filtered_messages.clear()
        self._message_map.clear()
        self.endResetModel()

    def set_search(self, search: MessageSearch):
        """Show only the messages that match a search."""
        self._search = search
        self.beginResetModel()
        self._filtered_messages = [msg for msg in self._messages if search.matches(msg)]
        self.endResetModel()

    def add_messages(self, messages: list[dict]):
        """Append messages, keeping selection and scroll position."""
        new_messages = []
        for msg_data in messages:
            item_id = msg_data.get('item_id')
            if item_id and item_id not in self._message_map:
                msg = MessageData(msg_data)
                self._message_map[item_id] = len(self._messages)
                self._messages.append(msg)
                new_messages.append(msg)

        visible = [msg for msg in new_messages if self._search.matches(msg)]
        if visible:
            first = len(self._filtered_messages)
            self.beginInsertRows(QModelIndex(), first, first + len(visible) - 1)
            self._filtered_messages.extend(visible)
            self.endInsertRows()

    def get_message(self, item_id: str) -> Optional[MessageData]:
        """Get message by item_id."""
        idx = self._message_map.get(item_id)
        if idx is not None and idx < len(self._messages):
            return self._messages[idx]
        return None

    def total_count(self) -> int:
        """Number of messages, including ones hidden by the filter."""
        return len(self._messages)

    def is_filtered(self) -> bool:
        """Check if a filter is active."""
        return self._search.is_active()

    def get_message_at(self, index: int) -> Optional[MessageData]:
        """Get message at filtered index."""
        if 0 <= index < len(self._filtered_messages):
            return self._filtered_messages[index]
        return None

    def update_message(self, item_id: str, is_read: bool = None, is_flagged: bool = None):
        """Update message state."""
        idx = self._message_map.get(item_id)
        if idx is not None and idx < len(self._messages):
            if is_read is not None:
                self._messages[idx].is_read = is_read
            if is_flagged is not None:
                self._messages[idx].is_flagged = is_flagged
            # Find in filtered list
            for i, msg in enumerate(self._filtered_messages):
                if msg.item_id == item_id:
                    model_index = self.index(i)
                    self.dataChanged.emit(model_index, model_index)
                    break

    def update_messages(self, messages_data: list[dict]):
        """Update multiple messages (for auto-refresh without disruption)."""
        changed = False
        for msg_data in messages_data:
            item_id = msg_data.get('item_id')
            idx = self._message_map.get(item_id)
            if idx is not None and idx < len(self._messages):
                old_msg = self._messages[idx]
                new_is_read = msg_data.get('is_read', old_msg.is_read)
                new_is_flagged = msg_data.get('is_flagged', old_msg.is_flagged)
                if old_msg.is_read != new_is_read or old_msg.is_flagged != new_is_flagged:
                    old_msg.is_read = new_is_read
                    old_msg.is_flagged = new_is_flagged
                    changed = True
        if changed:
            # Emit data changed for entire list
            if self._filtered_messages:
                self.dataChanged.emit(
                    self.index(0),
                    self.index(len(self._filtered_messages) - 1)
                )

    def remove_message(self, item_id: str):
        """Remove a message."""
        idx = self._message_map.get(item_id)
        if idx is not None:
            del self._messages[idx]
            del self._message_map[item_id]
            # Rebuild map for shifted indices
            for i, msg in enumerate(self._messages[idx:], start=idx):
                self._message_map[msg.item_id] = i
            self.beginResetModel()
            self._filtered_messages = [msg for msg in self._filtered_messages if msg.item_id != item_id]
            self.endResetModel()

    def sync_incrementally(self, messages_data: list[dict], complete: bool = True) -> tuple[int, list[str]]:
        """Sync with the server's list (newest first): add, remove and update messages.

        If complete is False, messages_data holds only the newest messages, and
        older messages in the model are left alone.

        Returns (added_count, removed_item_ids).
        """
        # Update existing messages (read/flagged status)
        self.update_messages(messages_data)

        synced = []
        synced_ids = set()
        added = 0
        for msg_data in messages_data:
            item_id = msg_data.get('item_id')
            if not item_id or item_id in synced_ids:
                continue
            synced_ids.add(item_id)
            msg = self.get_message(item_id)
            if msg is None:
                msg = MessageData(msg_data)
                added += 1
            synced.append(msg)

        if complete:
            older = []
        else:
            # Everything up to the last message we both know is covered by the sync
            covered = max((self._message_map[i] for i in synced_ids if i in self._message_map), default=-1) + 1
            # Messages sharing the oldest date may have been cut off, so keep them
            oldest_date = synced[-1].date_received if synced else None
            older = [msg for i, msg in enumerate(self._messages)
                     if msg.item_id not in synced_ids and
                     (i >= covered or msg.date_received == oldest_date)]

        messages = synced + older
        kept_ids = {msg.item_id for msg in messages}
        removed_ids = [msg.item_id for msg in self._messages if msg.item_id not in kept_ids]
        self._replace_messages(messages)

        return added, removed_ids

    def _replace_messages(self, messages: list[MessageData]):
        """Change to a new message list with row inserts/removes, so the view keeps its state."""
        self._messages = messages
        self._message_map = {msg.item_id: i for i, msg in enumerate(messages)}

        # A message found as unread stays when it's read, until the search changes
        shown_ids = {msg.item_id for msg in self._filtered_messages}
        target = [msg for msg in messages if msg.item_id in shown_ids or self._search.matches(msg)]
        target_ids = {msg.item_id for msg in target}
        rows = self._filtered_messages

        # Remove runs of rows that are gone, from the bottom up
        last = len(rows) - 1
        while last >= 0:
            if rows[last].item_id in target_ids:
                last -= 1
                continue
            first = last
            while first > 0 and rows[first - 1].item_id not in target_ids:
                first -= 1
            self.beginRemoveRows(QModelIndex(), first, last)
            del rows[first:last + 1]
            self.endRemoveRows()
            last = first - 1

        row_ids = {msg.item_id for msg in rows}
        if [msg.item_id for msg in rows] != [msg.item_id for msg in target if msg.item_id in row_ids]:
            # Order changed - can't express as inserts
            self.beginResetModel()
            self._filtered_messages = target
            self.endResetModel()
            return

        # Insert runs of new rows, from the top down
        first = 0
        while first < len(target):
            if target[first].item_id in row_ids:
                first += 1
                continue
            end = first
            while end < len(target) and target[end].item_id not in row_ids:
                end += 1
            self.beginInsertRows(QModelIndex(), first, end - 1)
            rows[first:first] = target[first:end]
            self.endInsertRows()
            first = end


class MessageDelegate(QStyledItemDelegate):
    """Paints the messages, with a heading above the first one of a period."""

    AVATAR = 34
    SIDE = 6  # Space beside the rounded background
    PADDING = 10  # Inside of it
    ICON = 16

    # Signal emitted when flag icon is clicked (item_id, new_flagged_state)
    flagClicked = Signal(str, bool)

    def __init__(self, parent=None, font_size=12):
        super().__init__(parent)
        self._show_recipients = False  # True for Sent/Drafts folders
        self.set_font_size(font_size)

    def set_show_recipients(self, show: bool):
        """Set whether to show recipients instead of sender (for Sent/Drafts)."""
        self._show_recipients = show

    def set_font_size(self, size: int):
        """Update font size."""
        font = QApplication.font()
        font.setPointSize(size)
        self._font = font
        self._bold_font = theme.scaled_font(font, bold=True)
        self._small_font = theme.scaled_font(font, -1)
        self._small_bold_font = theme.scaled_font(font, -1, bold=True)
        self._heading_font = theme.scaled_font(font, -1, bold=True)
        self._line = QFontMetrics(self._bold_font).height()
        self._small_line = QFontMetrics(self._small_bold_font).height()
        self._row_height = max(self.AVATAR, self._line + self._small_line + 3) + 18
        self._heading_height = QFontMetrics(self._heading_font).height() + 16

    def sizeHint(self, option, index) -> QSize:
        heading = index.data(MessageListModel.HEADING_ROLE)
        return QSize(100, self._row_height + (self._heading_height if heading else 0))

    def message_rect(self, rect: QRect, index: QModelIndex) -> QRect:
        """Get the part of a row below the heading."""
        heading = index.data(MessageListModel.HEADING_ROLE)
        return rect.adjusted(0, self._heading_height, 0, 0) if heading else rect

    def _flag_rect(self, rect: QRect) -> QRect:
        """Get the area of the flag in a message's part of the row."""
        top = rect.top() + 9 + self._line + 3 + (self._small_line - self.ICON) // 2
        return QRect(rect.right() - self.SIDE - self.PADDING - self.ICON, top, self.ICON, self.ICON)

    def paint(self, painter: QPainter, option, index: QModelIndex):
        msg: MessageData = index.data(Qt.ItemDataRole.DisplayRole)
        if not msg:
            return

        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        is_selected = bool(option.state & QStyle.StateFlag.State_Selected)
        is_hovered = bool(option.state & QStyle.StateFlag.State_MouseOver)
        align = Qt.AlignmentFlag

        rect = self.message_rect(option.rect, index)
        left = rect.left() + self.SIDE + self.PADDING
        right = rect.right() - self.SIDE - self.PADDING
        if rect.top() != option.rect.top():
            painter.setFont(self._heading_font)
            painter.setPen(QColor(theme.MUTED))
            painter.drawText(QRect(left, option.rect.top(), right - left, self._heading_height - 4),
                             align.AlignLeft | align.AlignBottom, index.data(MessageListModel.HEADING_ROLE))

        area = QRectF(rect).adjusted(self.SIDE, 1, -self.SIDE, -1)
        theme.draw_row(painter, area, is_selected, is_hovered, marked=not msg.is_read)

        # Sender (or Recipient for Sent/Drafts folders)
        if self._show_recipients:
            name, key = msg.recipient_display, msg.to_email
            initials_of = msg.to_name or msg.to_email
        else:
            name, key = msg.sender_display, msg.sender_email
            initials_of = name
        avatar_top = rect.top() + (rect.height() - self.AVATAR) / 2
        theme.draw_avatar(painter, QRectF(left, avatar_top, self.AVATAR, self.AVATAR), initials_of, key)

        text_left = left + self.AVATAR + 10
        top = rect.top() + 9
        if not is_selected and not is_hovered:
            painter.setPen(QColor(theme.HOVER))
            painter.drawLine(text_left, rect.bottom(), right, rect.bottom())

        # Date
        painter.setFont(self._small_font if msg.is_read else self._small_bold_font)
        painter.setPen(QColor(theme.MUTED if msg.is_read else theme.ACCENT_TEXT))
        date_width = painter.fontMetrics().horizontalAdvance(msg.date_display)
        painter.drawText(QRect(right - date_width, top, date_width, self._line),
                         align.AlignRight | align.AlignVCenter, msg.date_display)

        self._draw_line(painter, QRect(text_left, top, right - date_width - 8 - text_left, self._line),
                        name, self._font if msg.is_read else self._bold_font, theme.TEXT)

        # Icons below the date. The flag can be clicked while the mouse is over the row.
        icon_area = self._flag_rect(rect)
        icons_left = right
        if msg.is_flagged or is_hovered:
            get_icon("flag", theme.FLAG if msg.is_flagged else theme.MUTED).paint(painter, icon_area)
            icons_left = icon_area.left() - 4
        for shown, icon in ((msg.has_attachments, "attachment"), (msg.is_answered, "reply"),
                            (msg.is_forwarded and not msg.is_answered, "forward")):
            if shown:
                icon_area.moveRight(icons_left)
                get_icon(icon).paint(painter, icon_area)
                icons_left = icon_area.left() - 4

        self._draw_line(painter, QRect(text_left, top + self._line + 3, icons_left - 4 - text_left, self._small_line),
                        msg.subject, self._small_font if msg.is_read else self._small_bold_font,
                        theme.MUTED if msg.is_read else theme.TEXT)
        painter.restore()

    @staticmethod
    def _draw_line(painter: QPainter, area: QRect, text: str, font: QFont, color: str):
        """Paint a line of text, shortened to fit."""
        if area.width() < 10:
            return
        painter.setFont(font)
        painter.setPen(QColor(color))
        text = QFontMetrics(font).elidedText(text, Qt.TextElideMode.ElideRight, area.width())
        painter.drawText(area, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter, text)

    def editorEvent(self, event, model, option, index) -> bool:
        """Handle mouse events - detect clicks on flag area."""
        if event.type() == QEvent.Type.MouseButtonRelease and event.button() == Qt.MouseButton.LeftButton:
            area = self._flag_rect(self.message_rect(option.rect, index)).adjusted(-4, -4, 6, 6)
            msg: MessageData = index.data(Qt.ItemDataRole.DisplayRole)
            if msg and area.contains(event.position().toPoint()):
                self.flagClicked.emit(msg.item_id, not msg.is_flagged)
                return True

        return super().editorEvent(event, model, option, index)


class DraggableListView(QListView):
    """List view that signals when dragging starts/ends."""

    dragStarted = Signal()
    dragEnded = Signal()

    def indexAt(self, position: QPoint) -> QModelIndex:
        """Get the message at a position. The headings don't belong to one."""
        index = super().indexAt(position)
        if index.isValid() and position.y() < self.itemDelegate().message_rect(self.visualRect(index), index).top():
            return QModelIndex()
        return index

    def startDrag(self, supportedActions):
        """Override to create drag with offset hotspot so cursor stays visible."""
        indexes = self.selectedIndexes()
        if not indexes:
            return

        self.dragStarted.emit()

        # Get mime data from model
        mime_data = self.model().mimeData(indexes)
        if not mime_data:
            self.dragEnded.emit()
            return

        # Create drag with small indicator pixmap instead of full row
        # This keeps the cursor area clear for seeing drop targets
        drag = QDrag(self)
        drag.setMimeData(mime_data)

        count = len(indexes)
        label = f"{count} message{'s' if count > 1 else ''}"

        # Create pixmap with label
        font = self.font()
        fm = QFontMetrics(font)
        text_width = fm.horizontalAdvance(label) + 24
        text_height = fm.height() + 10

        pixmap = QPixmap(text_width, text_height)
        pixmap.fill(Qt.GlobalColor.transparent)

        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(theme.ACCENT))
        painter.drawRoundedRect(pixmap.rect(), 7, 7)
        painter.setPen(QColor(255, 255, 255))
        painter.setFont(font)
        painter.drawText(pixmap.rect(), Qt.AlignmentFlag.AlignCenter, label)
        painter.end()

        drag.setPixmap(pixmap)
        # Offset hotspot so pixmap appears below and right of cursor
        drag.setHotSpot(QPoint(-10, -10))

        # Execute drag
        drag.exec(supportedActions)

        self.dragEnded.emit()


class BlockDropZone(QLabel):
    """Drop zone for blocking email senders."""

    itemDropped = Signal(str, bool)  # sender_email, is_domain

    def __init__(self, text: str, is_domain: bool = False, parent=None):
        super().__init__(text, parent)
        self.is_domain = is_domain
        self.setAcceptDrops(True)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setMinimumHeight(32)
        self._update_style(False)

    def _update_style(self, highlight: bool):
        """Update visual style based on drag state."""
        theme.set_property(self, "highlight", highlight)

    def dragEnterEvent(self, event):
        """Handle drag enter - accept if it's a message."""
        if event.mimeData().hasFormat(MESSAGE_MIME_TYPE):
            event.acceptProposedAction()
            self._update_style(True)
        else:
            event.ignore()

    def dragLeaveEvent(self, event):
        """Handle drag leave - remove highlight."""
        self._update_style(False)

    def dropEvent(self, event):
        """Handle drop - extract sender and emit signal."""
        self._update_style(False)

        data = event.mimeData()
        if not data.hasFormat(MESSAGE_MIME_TYPE):
            return

        # Get the sender email from the dropped data
        # The MIME data contains message IDs, we need to look up the sender
        raw_data = data.data(MESSAGE_MIME_TYPE).data().decode()
        item_ids = [id.strip() for id in raw_data.split(",") if id.strip()]

        if item_ids:
            # Emit with first item ID - parent will look up sender
            self.itemDropped.emit(item_ids[0], self.is_domain)

        event.acceptProposedAction()


class ComposeWindow(QMainWindow):
    """Separate window for a message that came back from the outbox while another one is being written."""

    def __init__(self, parent, message: dict):
        super().__init__(parent)
        from mailbench.views.compose import ComposeWidget

        self.setWindowTitle(message['subject'] or "(No Subject)")
        self.resize(800, 600)
        self._compose_widget = ComposeWidget(
            self, parent.db, parent.sync_manager, message['account_id'], restored=message, outbox=parent._outbox,
            font_size=parent.font_size, zoom=parent._preview_zoom,
            default_attach_dir=parent._get_default_downloads_dir()
        )
        self._compose_widget.message_sent.connect(self.close)
        self._compose_widget.compose_cancelled.connect(self.close)
        if parent._address_book:
            self._compose_widget.set_address_book(parent._address_book)
        self.setCentralWidget(self._compose_widget)

    def closeEvent(self, event):
        if not self._compose_widget.confirm_discard():
            event.ignore()
            return
        event.accept()
        windows = self.parent()._message_windows
        if self in windows:
            windows.remove(self)
        self.deleteLater()


class MessageWindow(QMainWindow):
    """Separate window for viewing a message."""

    def __init__(self, parent, msg_data: dict, full_data: dict = None, dark_mode: bool = False, account_id: int = None,
                 allow_images: bool = False):
        super().__init__(parent)
        self.msg_data = msg_data
        self._allow_images = allow_images  # Remote ones, which include those in signatures
        self.full_data = full_data or {}
        self.account_id = account_id
        self._folder_id = parent._current_folder_id  # Where the message is
        self._dark_mode = dark_mode
        self._compose_widget = None

        subject = msg_data.get('subject', '(No Subject)')
        self.setWindowTitle(subject)
        self.resize(800, 600)

        self._create_ui()
        self._apply_theme()
        self._restore_geometry()

    def _restore_geometry(self):
        """Restore window geometry from settings."""
        settings = QSettings("Mailbench", "Mailbench")
        geometry = settings.value("message_window_geometry")
        if geometry:
            self.restoreGeometry(geometry)

    def closeEvent(self, event):
        """Save geometry on close, unless the user wants to keep writing."""
        if not self.confirm_close():
            event.ignore()
            return

        settings = QSettings("Mailbench", "Mailbench")
        settings.setValue("message_window_geometry", self.saveGeometry())
        event.accept()
        # Otherwise it stays in memory, with its browser page
        windows = self.parent()._message_windows
        if self in windows:
            windows.remove(self)
        self.deleteLater()

    def confirm_close(self) -> bool:
        """Ask before losing an unsent message. Returns True if closing is fine."""
        return not self._compose_widget or self._compose_widget.confirm_discard()

    def _create_ui(self):
        actions = []
        for icon, text, handler in (("reply", "Reply", self._reply), ("reply_all", "Reply All", self._reply_all),
                                    ("forward", "Forward", self._forward), ("delete", "Delete", self._delete)):
            action = QAction(text, self)
            set_icon(action, icon)
            action.triggered.connect(handler)
            actions.append(action)
        headers_action = QAction("Show Headers", self)
        set_icon(headers_action, "headers")
        headers_action.triggered.connect(self._show_headers)
        print_action = QAction("Print", self)
        print_action.setToolTip("Print (Ctrl+P)")
        set_icon(print_action, "print")
        print_action.triggered.connect(self._print)

        # Use stacked widget to switch between message view and compose
        self._stack = QStackedWidget()
        self.setCentralWidget(self._stack)

        # Message view widget (index 0)
        self._message_widget = theme.make_panel(QWidget(), "contentPanel")
        layout = QVBoxLayout(self._message_widget)
        layout.setContentsMargins(18, 14, 14, 6)

        subject = self.msg_data.get('subject', '(No Subject)')
        self._header = MessageHeader(actions, print_action, headers_action)
        self._header.set_message(self.msg_data.get('sender_name', ''), self.msg_data.get('sender_email', ''),
                                 subject, self.msg_data.get('date_received', ''))
        self._header.recipients.set_recipients(self.full_data.get('to', ''), self.full_data.get('cc', ''))
        attachments = self.full_data.get('attachments', [])
        self._header.attachments.set_cards(
            [self.parent().create_received_attachment_card(att, self.account_id, self) for att in attachments],
            on_save_all=lambda: self.parent().save_all_attachments(attachments, self.account_id, self))
        layout.addWidget(self._header)

        self._images_banner = ImagesBanner(self._load_images, self._trust_sender)
        layout.addWidget(self._images_banner)

        # Body - use WebEngine if available, stretches to fill space
        if HAS_WEBENGINE:
            self.body_text = QWebEngineView()
            # Use custom page for link safety
            self._body_page = SafeLinkPage(self.body_text)
            self._body_page.imageBlocked.connect(self._on_image_blocked)
            self.body_text.setPage(self._body_page)
            # Disable JavaScript for security
            self.body_text.settings().setAttribute(QWebEngineSettings.WebAttribute.JavascriptEnabled, False)
        else:
            self.body_text = QTextEdit()
            self.body_text.setReadOnly(True)
            self.body_text.setOpenExternalLinks(True)
            self.body_text.setFont(QFont("Sans Serif", 12))
        self._show_body()
        layout.addWidget(self.body_text, 1)  # stretch factor = 1

        # Not while writing, which happens in another widget of the stack
        for key, action in zip(("R", "A", "F", "Delete"), actions):
            action.setToolTip(f"{action.text()} ({key})")
            add_key(self._message_widget, key, action.trigger)
        add_key(self._message_widget, "Ctrl+P", print_action.trigger)

        # Add message widget to stack
        self._stack.addWidget(self._message_widget)
        self.body_text.setFocus()  # For scrolling with the keyboard. Only works once it is in the window.

    def _show_body(self):
        """Show the body, with a bar above it if images were blocked."""
        body = self.full_data.get('body', '')
        subject = self.msg_data.get('subject', '(No Subject)')
        blocked = False
        if self.full_data.get('body_type', 'text') == 'html':
            body, blocked = display_html(body, subject, self._allow_images, fold=HAS_WEBENGINE)
            self.body_text.setHtml(body)
        elif HAS_WEBENGINE:
            self.body_text.setHtml(display_text(body, subject))
        else:
            self.body_text.setPlainText(body)

        if blocked:
            self._images_banner.show_for(self.msg_data.get('sender_email', ''))
        else:
            self._images_banner.hide()

    def _on_image_blocked(self):
        """Offer to load images that only the browser engine noticed."""
        if not self._allow_images:
            self._images_banner.show_for(self.msg_data.get('sender_email', ''))

    def _load_images(self):
        """Load remote images for this message only."""
        self._allow_images = True
        self._show_body()

    def _trust_sender(self):
        """Always load images from this sender, starting with this message."""
        self.parent().trust_sender(self.msg_data.get('sender_email', ''))
        self._load_images()

    def _show_compose(self, reply_to=None, forward=None):
        """Show compose widget in this window."""
        from mailbench.views.compose import ComposeWidget

        # Remove old compose widget if exists
        if self._compose_widget:
            if not self._compose_widget.confirm_discard():
                return
            self._stack.removeWidget(self._compose_widget)
            self._compose_widget.deleteLater()
            self._compose_widget = None

        parent = self.parent()
        signature = parent._signatures.get(self.account_id, "") if self.account_id else ""

        self._compose_widget = ComposeWidget(
            self, parent.db, parent.sync_manager, self.account_id,
            reply_to=reply_to, forward=forward, signature=signature, outbox=parent._outbox,
            font_size=parent.font_size, zoom=parent._preview_zoom,
            default_attach_dir=parent._get_default_downloads_dir()
        )
        self._compose_widget.message_sent.connect(self._on_compose_done)
        self._compose_widget.compose_cancelled.connect(self._on_compose_cancelled)

        if parent._address_book:
            self._compose_widget.set_address_book(parent._address_book)

        self._stack.addWidget(self._compose_widget)
        self._stack.setCurrentWidget(self._compose_widget)

        # Update window title
        if reply_to:
            self.setWindowTitle("Re: " + reply_to.get('subject', ''))
        elif forward:
            self.setWindowTitle("Fwd: " + forward.get('subject', ''))

        QTimer.singleShot(0, self._compose_widget.focus_to_field)

    def _on_compose_done(self):
        """Message sent - close the window."""
        self.close()

    def _on_compose_cancelled(self):
        """Compose cancelled - go back to message view."""
        self._stack.setCurrentWidget(self._message_widget)
        self.setWindowTitle(self.msg_data.get('subject', '(No Subject)'))

        if self._compose_widget:
            self._stack.removeWidget(self._compose_widget)
            self._compose_widget.deleteLater()
            self._compose_widget = None

    def _reply(self):
        """Reply to the message."""
        reply_data = {
            'from_name': self.msg_data.get('sender_name', ''),
            'from_email': self.msg_data.get('sender_email', ''),
            'subject': self.msg_data.get('subject', ''),
            'date': self.msg_data.get('date_received', ''),
            'to': self.full_data.get('to', ''),
            'body': self.full_data.get('body', ''),
            'body_type': self.full_data.get('body_type', 'text'),
            'reply_all': False,
            'allow_remote_images': self._allow_images
        }
        self._show_compose(reply_to=reply_data)

    def _reply_all(self):
        """Reply all to the message."""
        reply_data = {
            'from_name': self.msg_data.get('sender_name', ''),
            'from_email': self.msg_data.get('sender_email', ''),
            'subject': self.msg_data.get('subject', ''),
            'date': self.msg_data.get('date_received', ''),
            'to': self.full_data.get('to', ''),
            'cc': self.full_data.get('cc', ''),
            'body': self.full_data.get('body', ''),
            'body_type': self.full_data.get('body_type', 'text'),
            'reply_all': True,
            'allow_remote_images': self._allow_images
        }
        self._show_compose(reply_to=reply_data)

    def _forward(self):
        """Forward the message."""
        forward_data = {
            'from_name': self.msg_data.get('sender_name', ''),
            'from_email': self.msg_data.get('sender_email', ''),
            'subject': self.msg_data.get('subject', ''),
            'date': self.msg_data.get('date_received', ''),
            'to': self.full_data.get('to', ''),
            'body': self.full_data.get('body', ''),
            'body_type': self.full_data.get('body_type', 'text'),
            'allow_remote_images': self._allow_images,
            'attachments': self.full_data.get('attachments', [])
        }
        self._show_compose(forward=forward_data)

    def _show_headers(self):
        """Show all headers of the message."""
        self.parent().show_headers(self.account_id, self.msg_data.get('item_id'), self.msg_data.get('subject', ''), self)

    def _print(self):
        """Print the message."""
        self.parent().print_message(self.msg_data, self.full_data, self._allow_images, self)

    def _delete(self):
        """Delete the message."""
        item_id = self.msg_data.get('item_id')
        if not item_id or not self.account_id:
            return

        parent = self.parent()
        batch = parent.start_move(self.account_id, self._folder_id, 1)

        def on_deleted(success, error):
            batch.finish_one()
            parent._on_message_deleted(success, error, item_id, -1)

        parent.sync_manager.delete_message(self.account_id, item_id, callback=on_deleted, on_new_id=batch.add)
        self.close()

    def _apply_theme(self):
        """Color the message. The rest follows the main window's style sheet."""
        if HAS_WEBENGINE:
            update_web_view(self.body_text)


class MailbenchWindow(QMainWindow):
    """Main application window."""

    # Signal for thread-safe callback execution
    _invoke_callback = Signal(object)

    WIDE_WINDOW = 1600  # From this width, the module icons have their own strip
    ASK_DEFAULT_DAYS = 7  # Before asking again to be the default mail app
    UNDO_SECONDS = 10  # How long the button to undo a deletion stays. Ctrl+Z works until the next one.
    HIDDEN_FOLDERS = {  # Non-mail folders and system folders
        'archive', 'public folders', 'public', 'calendar', 'contacts', 'notes', 'tasks',
        'suggested contacts', 'infocenter', 'outbox'
    }

    def __init__(self):
        super().__init__()
        self.setWindowTitle(f"Mailbench v{__version__}")
        self.resize(1200, 800)

        # Connect signal for thread-safe callbacks
        self._invoke_callback.connect(self._execute_callback, Qt.ConnectionType.QueuedConnection)

        # Initialize backend
        self.db = Database()
        # Migrate any plaintext passwords to secure keyring storage
        migrated = self.db.migrate_passwords_to_keyring()
        if migrated > 0:
            log.info(f"Migrated {migrated} password(s) to secure keyring storage")
        try:
            self.db.remove_stored_bodies()
        except Exception as e:  # Tried again at the next start
            log.warning("Stored email texts not removed: %s", e)
        spelling.apply(self.db)  # Before the first browser view
        self._opened_files = OpenedFiles()
        self.kerio_pool = KerioConnectionPool()
        self.sync_manager = SyncManager(self.kerio_pool, self.db, self)
        self.blocklist_manager = BlocklistManager(self.db, self.sync_manager)
        self.contacts_manager = ContactsManager(self.db, self.sync_manager)
        self.calendar_manager = CalendarManager(self.db, self.sync_manager)
        self.assistant_access = AssistantAccess(self.db)
        self._junk_folder_id: Optional[str] = None
        self._popups = NewMailPopups(
            self, self.sync_manager, self.db.get_setting,
            lambda sender: self.blocklist_manager.is_blocked(sender)[0], self._open_new_message)

        # Module state
        self._current_module = 'mail'
        self._contacts_loaded = False

        # Track state
        self.connected_accounts: set[int] = set()
        self._current_account_id: Optional[int] = None
        self._address_book: list[dict] = []  # For email autocomplete
        self._signatures: dict[int, str] = {}  # account_id -> signature
        self._signatures_loaded: set[int] = set()  # Also has the accounts without one
        self._pending_request: Optional[tuple[str, list]] = None  # A mailto link and files, opened once connected
        self._mailto_listener = MailtoListener(self.open_request, self)
        self.offer_default = False  # Whether to ask to be the default mail app once connected
        self._current_folder_id: Optional[str] = None
        self._current_message_id: Optional[str] = None
        self._waiting_message_id: Optional[str] = None  # Selected once it is in the list
        self._messages_by_id: dict[str, dict] = {}
        self._messages_loading = False  # Folder is still being loaded page by page
        self._full_sync_due = False  # Next refresh should check the whole folder
        self._blocked_move_ids: set[str] = set()  # Already sent to Junk from this folder
        self._current_message_full_data: Optional[dict] = None
        self._message_windows: list[MessageWindow] = []
        self._showing_drafts = False
        self._sync_failed = False  # The status bar says so
        self._last_move: Optional[tuple] = None  # (account_id, folder_id, item IDs) to undo it
        self._finishing = False  # Sending the last messages before closing

        self._theme_setting = self.db.get_setting("theme", "System")
        self._dark_mode = self._detect_dark_mode()

        # Font size from settings
        self.font_size = int(self.db.get_setting("font_size", "12"))

        # Preview zoom level (50-200%, default 100)
        self._preview_zoom = int(self.db.get_setting("preview_zoom", "100"))

        # Build UI
        self._create_menu()
        self._create_actions()
        self._create_main_layout()
        self._create_statusbar()
        self._undo_bar = UndoBar(self)
        self._outbox = Outbox(self, self.sync_manager, self.db.get_setting, UndoBar(self, level=1),
                              self._reopen_message, self._statusbar.showMessage)

        # Keyboard shortcuts
        self._create_shortcuts()

        # Apply theme, font, and zoom
        self._apply_theme()
        QApplication.styleHints().colorSchemeChanged.connect(self._on_system_theme_changed)
        self._apply_font_size()
        self._apply_preview_zoom()

        # Restore geometry
        self._restore_geometry()

        # Load accounts
        QTimer.singleShot(100, self._load_accounts)

        # Update notification button (hidden until update available)
        self._update_btn = None
        self._upgrade_result = None  # (success, message) of the last upgrade
        self._checking_updates = False
        self._available_version = None

        # Check for updates after startup, then every hour
        QTimer.singleShot(2000, self._check_for_updates)
        self._update_timer = QTimer(self)
        self._update_timer.timeout.connect(self._check_for_updates)
        self._update_timer.start(3600000)  # 1 hour

        # Auto-refresh timer (check for new mail every 10 seconds)
        self._refresh_timer = QTimer(self)
        self._refresh_timer.timeout.connect(self._auto_check_mail)
        self._refresh_timer.start(10000)  # 10 seconds
        self._refresh_count = 0  # Counter for periodic folder sync

        # Refreshes only check the newest messages; this follows up on server
        # changes with a full check, at most every 30 seconds
        self._full_sync_timer = QTimer(self)
        self._full_sync_timer.setSingleShot(True)
        self._full_sync_timer.setInterval(30000)
        self._full_sync_timer.timeout.connect(self._full_check_mail)

    @Slot(object)
    def _execute_callback(self, callback):
        """Execute a callback on the main thread."""
        if callable(callback):
            callback()

    def after(self, ms: int, callback):
        """Tkinter-compatible method for scheduling callbacks on main thread.

        The SyncManager uses root.after() - this provides Qt compatibility.
        Uses a signal to safely cross thread boundaries.
        """
        # Emit signal to execute callback on main thread (thread-safe)
        self._invoke_callback.emit(callback)

    def _create_shortcuts(self):
        """Create keyboard shortcuts."""
        # Delete key
        delete_shortcut = QShortcut(QKeySequence(Qt.Key.Key_Delete), self)
        delete_shortcut.activated.connect(self._delete_messages)
        self._mail_shortcuts = [delete_shortcut]

        # Ctrl+N for new message
        new_shortcut = QShortcut(QKeySequence("Ctrl+N"), self)
        new_shortcut.activated.connect(self._new_message)

        # F5 for refresh
        refresh_shortcut = QShortcut(QKeySequence(Qt.Key.Key_F5), self)
        refresh_shortcut.activated.connect(self._check_mail)

        # Ctrl+R for reply
        reply_shortcut = QShortcut(QKeySequence("Ctrl+R"), self)
        reply_shortcut.activated.connect(self._reply)
        self._mail_shortcuts.append(reply_shortcut)

        # Ctrl+Shift+R for reply all
        reply_all_shortcut = QShortcut(QKeySequence("Ctrl+Shift+R"), self)
        reply_all_shortcut.activated.connect(self._reply_all)
        self._mail_shortcuts.append(reply_all_shortcut)

        # Ctrl+F for forward
        forward_shortcut = QShortcut(QKeySequence("Ctrl+Shift+F"), self)
        forward_shortcut.activated.connect(self._forward)
        self._mail_shortcuts.append(forward_shortcut)

        # Single keys only work in the message list and the open message, never while typing
        for widget in (self._message_list, self._preview_widget):
            for key, handler in (("R", self._reply), ("A", self._reply_all), ("F", self._forward)):
                self._mail_shortcuts.append(add_key(widget, key, handler))
            self._mail_shortcuts.append(add_key(widget, "Ctrl+Z", self._undo_move))

        # Escape to clear the search
        escape_shortcut = QShortcut(QKeySequence(Qt.Key.Key_Escape), self)
        escape_shortcut.activated.connect(self._clear_search)

        # Zoom shortcuts
        zoom_in_shortcut = QShortcut(QKeySequence("Ctrl+="), self)
        zoom_in_shortcut.activated.connect(self._preview_zoom_in)
        zoom_in_shortcut2 = QShortcut(QKeySequence("Ctrl++"), self)
        zoom_in_shortcut2.activated.connect(self._preview_zoom_in)
        zoom_out_shortcut = QShortcut(QKeySequence("Ctrl+-"), self)
        zoom_out_shortcut.activated.connect(self._preview_zoom_out)
        zoom_reset_shortcut = QShortcut(QKeySequence("Ctrl+0"), self)
        zoom_reset_shortcut.activated.connect(self._preview_zoom_reset)

    def _create_menu(self):
        """Create the menu bar."""
        menubar = self.menuBar()

        # File menu
        file_menu = menubar.addMenu("&File")

        new_action = QAction("&New Message", self)
        new_action.setShortcut("Ctrl+N")
        new_action.triggered.connect(self._new_message)
        file_menu.addAction(new_action)

        refresh_action = QAction("&Check Mail", self)
        refresh_action.setShortcut("F5")
        refresh_action.triggered.connect(self._check_mail)
        file_menu.addAction(refresh_action)

        file_menu.addSeparator()

        new_folder_action = QAction("New &Folder...", self)
        new_folder_action.triggered.connect(lambda: self._new_folder(self._current_account_id))
        file_menu.addAction(new_folder_action)

        file_menu.addSeparator()

        print_action = QAction("&Print...", self)
        print_action.setShortcut("Ctrl+P")
        print_action.triggered.connect(lambda: self._print_current())
        file_menu.addAction(print_action)

        pdf_action = QAction("Save as PD&F...", self)
        pdf_action.triggered.connect(lambda: self._print_current(to_pdf=True))
        file_menu.addAction(pdf_action)

        file_menu.addSeparator()

        self._dark_mode_action = QAction("&Dark Mode", self)
        self._dark_mode_action.setCheckable(True)
        self._dark_mode_action.setChecked(self._dark_mode)
        self._dark_mode_action.triggered.connect(self._toggle_dark_mode)
        file_menu.addAction(self._dark_mode_action)

        settings_action = QAction("&Settings...", self)
        settings_action.triggered.connect(self._show_settings)
        file_menu.addAction(settings_action)

        blocked_senders_action = QAction("Blocked &Senders...", self)
        blocked_senders_action.triggered.connect(self._show_blocklist_dialog)
        file_menu.addAction(blocked_senders_action)

        file_menu.addSeparator()

        exit_action = QAction("E&xit", self)
        exit_action.triggered.connect(self.close)
        file_menu.addAction(exit_action)

        # Accounts menu
        accounts_menu = menubar.addMenu("&Accounts")

        add_account_action = QAction("&Add Account...", self)
        add_account_action.triggered.connect(self._add_account)
        accounts_menu.addAction(add_account_action)

        manage_accounts_action = QAction("&Manage Accounts...", self)
        manage_accounts_action.triggered.connect(self._manage_accounts)
        accounts_menu.addAction(manage_accounts_action)

        # Help menu
        help_menu = menubar.addMenu("&Help")

        log_action = QAction("Show &Log File", self)
        log_action.triggered.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(str(get_log_path()))))
        help_menu.addAction(log_action)

        updates_action = QAction("Check for &Updates...", self)
        updates_action.triggered.connect(lambda: self.check_for_updates_now())
        help_menu.addAction(updates_action)

        about_action = QAction("&About", self)
        about_action.triggered.connect(self._show_about)
        help_menu.addAction(about_action)

    def _create_actions(self):
        """Create the actions of the icon buttons."""
        def create(icon, text, tooltip, handler):
            action = QAction(text, self)
            set_icon(action, icon)
            action.setToolTip(tooltip)
            action.triggered.connect(handler)
            return action

        self._refresh_action = create("refresh", "Refresh", "Check for new mail (F5)", self._check_mail)
        self._reply_action = create("reply", "Reply", "Reply to sender (R or Ctrl+R)", self._reply)
        self._reply_all_action = create("reply_all", "Reply All", "Reply to all (A or Ctrl+Shift+R)", self._reply_all)
        self._forward_action = create("forward", "Forward", "Forward message (F or Ctrl+Shift+F)", self._forward)
        self._delete_action = create("delete", "Delete", "Delete selected messages (Delete)", self._delete_messages)
        self._headers_action = create("headers", "Show Headers", "Show headers", self._show_current_headers)
        self._print_action = create("print", "Print", "Print (Ctrl+P)", lambda: self._print_current())

        # Initially disable message actions (no message selected)
        self._update_message_actions(False)

    def _update_message_actions(self, enabled: bool):
        """Enable or disable the actions for the open message."""
        self._reply_action.setEnabled(enabled)
        self._reply_all_action.setEnabled(enabled)
        self._forward_action.setEnabled(enabled)
        self._delete_action.setEnabled(enabled)
        self._headers_action.setEnabled(enabled)
        self._print_action.setEnabled(enabled)

    def _create_main_layout(self):
        """Create the main layout with module switcher and content area."""
        central = QWidget()
        self.setCentralWidget(central)

        layout = QHBoxLayout(central)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        # Module switcher, leftmost or under the side panel of the module
        self._module_switcher = ModuleSwitcher()
        self._module_switcher.moduleSelected.connect(self._on_module_selected)
        layout.addWidget(self._module_switcher)

        # Content stack for different modules
        self._content_stack = QStackedWidget()

        # Index 0: Mail view
        self._mail_widget = self._create_mail_view()
        self._content_stack.addWidget(self._mail_widget)

        # Index 1: Contacts view
        self._contacts_view_widget = self._create_contacts_view()
        self._content_stack.addWidget(self._contacts_view_widget)

        # Index 2: Calendar view
        self._calendar_view = CalendarView(self.calendar_manager)
        self._calendar_view.statusMessage.connect(lambda text: self._on_module_status('calendar', text))
        self._content_stack.addWidget(self._calendar_view)

        # Tasks and notes views
        self._item_views = {'tasks': TasksView(TaskManager(self.db, self.sync_manager)),
                            'notes': NotesView(NoteManager(self.db, self.sync_manager))}
        for module, view in self._item_views.items():
            view.statusMessage.connect(lambda text, m=module: self._on_module_status(m, text))
            self._content_stack.addWidget(view)

        layout.addWidget(self._content_stack, 1)
        self._side_layouts = {
            'mail': self._folder_layout, 'contacts': self._contacts_panel.side_layout,
            'calendar': self._calendar_view.side_layout,
            **{module: view.side_layout for module, view in self._item_views.items()}}

        # Number of unread messages on the mail icon
        self._unread_check = 0  # Number of the latest check, whose result counts
        self._inbox_ids: dict[int, str] = {}  # account_id -> folder_id

    def _create_mail_view(self) -> QWidget:
        """Create the mail view with folder panel, message list, and preview."""
        mail_widget = QWidget()
        mail_layout = QHBoxLayout(mail_widget)
        mail_layout.setContentsMargins(0, 0, 0, 0)
        mail_layout.setSpacing(0)

        # Main splitter
        self._splitter = QSplitter(Qt.Orientation.Horizontal)
        mail_layout.addWidget(self._splitter)

        # Left pane - Folder panel
        folder_widget = theme.make_panel(QWidget(), "sidePanel")
        folder_layout = self._folder_layout = QVBoxLayout(folder_widget)
        folder_layout.setContentsMargins(6, 10, 0, 6)
        folder_layout.setSpacing(8)

        new_row = QHBoxLayout()
        new_row.setContentsMargins(4, 0, 6, 0)
        self._new_message_btn = theme.make_primary(QPushButton("+ New Message"))
        self._new_message_btn.setToolTip("Compose new message (Ctrl+N)")
        self._new_message_btn.clicked.connect(self._new_message)
        new_row.addWidget(self._new_message_btn, 1)
        new_row.addWidget(icon_button(self._refresh_action))
        folder_layout.addLayout(new_row)

        self._folder_panel = FolderPanel()
        self._folder_panel.folderSelected.connect(self._on_folder_selected)
        self._folder_panel.messagesDropped.connect(self._on_messages_dropped)
        self._folder_panel.contextMenuRequested.connect(self._on_folder_context_menu)
        folder_layout.addWidget(self._folder_panel, 1)

        # Block drop zones at bottom of folder panel (hidden until drag starts)
        self._block_frame = QFrame()
        self._block_frame.setFrameShape(QFrame.Shape.NoFrame)
        block_layout = QVBoxLayout(self._block_frame)
        block_layout.setContentsMargins(4, 4, 4, 4)
        block_layout.setSpacing(4)

        # Block Domain drop zone
        self._block_domain_zone = BlockDropZone("Block Domain", is_domain=True)
        self._block_domain_zone.itemDropped.connect(self._on_block_drop)
        block_layout.addWidget(self._block_domain_zone)

        # Block Email drop zone
        self._block_email_zone = BlockDropZone("Block Email", is_domain=False)
        self._block_email_zone.itemDropped.connect(self._on_block_drop)
        block_layout.addWidget(self._block_email_zone)

        self._block_frame.hide()  # Hidden by default, shown during drag
        folder_layout.addWidget(self._block_frame)

        self._splitter.addWidget(folder_widget)

        # Right splitter (message list | preview)
        self._right_splitter = QSplitter(Qt.Orientation.Horizontal)
        self._splitter.addWidget(self._right_splitter)

        # Middle pane - Message list
        message_widget = theme.make_panel(QWidget(), "contentPanel")
        message_layout = QVBoxLayout(message_widget)
        message_layout.setContentsMargins(0, 10, 0, 0)

        # Search box
        filter_layout = QHBoxLayout()
        filter_layout.setContentsMargins(6, 0, 10, 0)
        self._search_box = SearchBox("Search messages", self.db.get_setting("search_favorites", ""),
                                     lambda favorites: self.db.set_setting("search_favorites", favorites))
        self._search_box.changed.connect(self._search_messages)
        self._search_box.leftDown.connect(self._jump_to_message_list)
        filter_layout.addWidget(self._search_box)
        message_layout.addLayout(filter_layout)

        # Message list
        self._message_model = MessageListModel()
        self._new_ids: set[str] = set()  # Unread messages that arrived while the folder was open
        self._new_text = ""  # How the status bar tells about them
        self._message_model.dataChanged.connect(self._update_new_text)
        self._message_model.rowsRemoved.connect(self._update_new_text)
        self._headings_day = date.today()
        self._message_delegate = MessageDelegate(font_size=self.font_size)
        self._message_delegate.flagClicked.connect(self._on_flag_clicked)

        self._message_list = DraggableListView()
        self._message_list.setModel(self._message_model)
        self._message_list.setItemDelegate(self._message_delegate)
        self._message_list.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self._message_list.setFrameShape(QFrame.Shape.NoFrame)
        self._message_list.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self._message_list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self._message_list.setMouseTracking(True)  # To repaint the row under the mouse
        self._message_list.setSpacing(0)
        self._message_list.clicked.connect(self._on_message_clicked)
        self._message_list.doubleClicked.connect(self._on_message_double_clicked)
        self._message_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._message_list.customContextMenuRequested.connect(self._show_context_menu)
        # Enable drag
        self._message_list.setDragEnabled(True)
        self._message_list.setDragDropMode(QAbstractItemView.DragDropMode.DragOnly)
        # Connect drag signals to show/hide block drop zones
        self._message_list.dragStarted.connect(self._show_block_zones)
        self._message_list.dragEnded.connect(self._hide_block_zones)
        # Handle keyboard navigation
        self._message_list.selectionModel().currentChanged.connect(self._on_message_selection_changed)
        message_layout.addWidget(self._message_list)

        message_widget.setMinimumWidth(150)
        self._right_splitter.addWidget(message_widget)

        # Right pane - Stacked widget for Preview/Compose
        self._preview_stack = QStackedWidget()

        # Index 0: Preview widget
        self._preview_widget = theme.make_panel(QWidget(), "contentPanel")
        preview_layout = QVBoxLayout(self._preview_widget)
        preview_layout.setContentsMargins(14, 12, 10, 4)
        preview_layout.setSpacing(6)

        self._preview_header = MessageHeader(
            [self._reply_action, self._reply_all_action, self._forward_action, self._delete_action],
            self._print_action, self._headers_action)
        preview_layout.addWidget(self._preview_header)

        # Images blocked banner (hidden by default)
        self._images_banner = ImagesBanner(self._load_images_once, self._trust_sender)
        preview_layout.addWidget(self._images_banner)

        # Track current message data for image loading
        self._current_sender_email: Optional[str] = None
        self._current_body_html: Optional[str] = None
        self._images_blocked: bool = False
        self._remote_images_allowed: bool = False  # Trusted sender or user loaded images

        # Timer for delayed mark-as-read (3 second delay)
        self._read_timer = QTimer(self)
        self._read_timer.setSingleShot(True)
        self._read_timer.timeout.connect(self._mark_current_as_read)
        self._pending_read_item_id: Optional[str] = None
        self._skip_auto_mark_read: bool = False  # Set when user manually marks unread
        self._suppress_auto_read: bool = False  # Suppress during background sync

        # Preview body - use WebEngine if available for proper HTML/image support
        if HAS_WEBENGINE:
            self._preview_body = QWebEngineView()
            # Use custom page for link safety
            self._preview_page = SafeLinkPage(self._preview_body)
            self._preview_page.imageBlocked.connect(self._on_image_blocked)
            self._preview_body.setPage(self._preview_page)
            # Disable JavaScript for security
            self._preview_body.settings().setAttribute(QWebEngineSettings.WebAttribute.JavascriptEnabled, False)
            self._preview_body.setHtml("<html><body></body></html>")
            self._use_webengine = True
        else:
            self._preview_body = QTextEdit()
            self._preview_body.setReadOnly(True)
            self._preview_body.setOpenExternalLinks(True)
            self._preview_body.setFont(QFont("Sans Serif", 12))
            self._use_webengine = False

        # Body takes remaining space
        self._preview_body.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        preview_layout.addWidget(self._preview_body, 1)  # stretch factor = 1

        # Install event filter for Ctrl+scroll zoom
        # For WebEngineView, we need to filter on the focusProxy (render widget)
        self._preview_body.installEventFilter(self)
        if HAS_WEBENGINE and isinstance(self._preview_body, QWebEngineView):
            # WebEngineView's child widget receives the actual wheel events
            QTimer.singleShot(100, self._install_webengine_event_filter)

        self._preview_stack.addWidget(self._preview_widget)  # Index 0

        # Index 1: Compose widget (created on demand)
        self._compose_widget = None

        self._preview_stack.setMinimumWidth(200)
        self._right_splitter.addWidget(self._preview_stack)

        # Set splitter sizes
        self._splitter.setSizes([200, 1000])
        self._right_splitter.setSizes([400, 600])

        # Allow widgets to be resized freely
        self._splitter.setChildrenCollapsible(False)
        self._right_splitter.setChildrenCollapsible(False)

        return mail_widget

    def _create_contacts_view(self) -> QWidget:
        """Create the contacts view with folder panel, contact list, and detail view."""
        contacts_widget = QWidget()
        contacts_layout = QHBoxLayout(contacts_widget)
        contacts_layout.setContentsMargins(0, 0, 0, 0)
        contacts_layout.setSpacing(0)

        # Splitter for contacts panel and detail view
        contacts_splitter = QSplitter(Qt.Orientation.Horizontal)

        # Left: Contacts panel (folders + list)
        self._contacts_panel = ContactsPanel()
        self._contacts_panel.folderSelected.connect(self._on_contact_folder_selected)
        self._contacts_panel.contactSelected.connect(self._on_contact_selected)
        self._contacts_panel.contactDoubleClicked.connect(self._on_contact_double_clicked)
        self._contacts_panel.newContactRequested.connect(self._on_new_contact)
        self._contacts_panel.newMessageToContact.connect(self._compose_to_contact)
        contacts_splitter.addWidget(self._contacts_panel)

        # Right: Contact detail view
        self._contact_detail = ContactDetailView()
        self._contact_detail.saveRequested.connect(self._on_contact_save)
        self._contact_detail.deleteRequested.connect(self._on_contact_delete)
        self._contact_detail.newMessageRequested.connect(self._compose_to_contact)
        contacts_splitter.addWidget(self._contact_detail)

        # Set splitter sizes
        contacts_splitter.setSizes([400, 500])
        contacts_splitter.setChildrenCollapsible(False)

        contacts_layout.addWidget(contacts_splitter)
        return contacts_widget

    def _on_module_selected(self, module: str):
        """Handle module selection from the switcher."""
        self._current_module = module
        if module == 'mail':
            self._content_stack.setCurrentIndex(0)
        elif module == 'contacts':
            self._content_stack.setCurrentIndex(1)
            self._ensure_contacts_loaded()
        elif module == 'calendar':
            self._content_stack.setCurrentIndex(2)
            self._ensure_calendar_loaded()
        elif module in self._item_views:
            self._content_stack.setCurrentWidget(self._item_views[module])
            self._ensure_items_loaded(module)

        self._place_module_switcher()

        # The mail actions would change messages that aren't visible
        for shortcut in self._mail_shortcuts:
            shortcut.setEnabled(module == 'mail')

    def _place_module_switcher(self):
        """Put the module icons under the side panel when the window is narrow, to leave more room for the content."""
        narrow = self.width() < self.WIDE_WINDOW
        target = self._side_layouts[self._current_module] if narrow else self.centralWidget().layout()
        if target.indexOf(self._module_switcher) >= 0:
            return
        focused = QApplication.focusWidget()
        had_focus = focused and self._module_switcher.isAncestorOf(focused)
        self._module_switcher.set_horizontal(narrow)
        if narrow:
            target.addWidget(self._module_switcher)
        else:
            target.insertWidget(0, self._module_switcher)
        if had_focus:
            focused.setFocus()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if hasattr(self, '_side_layouts'):
            self._place_module_switcher()

    def _ensure_calendar_loaded(self):
        """Load the current account's calendars when they aren't shown yet."""
        account_id = self._current_account_id or next(iter(self.connected_accounts), None)
        if account_id not in self.connected_accounts:
            self._statusbar.showMessage("The calendar loads once the account is connected")
            return
        self._calendar_view.set_address_book(self._address_book)
        if self.calendar_manager.account_id != account_id or not self.calendar_manager.calendars:
            self._calendar_view.load_account(account_id)
        else:
            self._calendar_view.refresh()

    def _ensure_items_loaded(self, module: str):
        """Load the current account's tasks or notes when they aren't shown yet."""
        view = self._item_views[module]
        account_id = self._current_account_id or next(iter(self.connected_accounts), None)
        if account_id not in self.connected_accounts:
            self._statusbar.showMessage(f"The {module} load once the account is connected")
        elif view._manager.account_id != account_id or not view._manager.folders:
            view.load_account(account_id)
        else:
            view.refresh()

    def _on_module_status(self, module: str, text: str):
        """Show a message from a module while it's open."""
        if self._current_module == module:
            self._statusbar.showMessage(text)

    def _ensure_contacts_loaded(self):
        """Ensure contacts are loaded for the current account."""
        if not self._current_account_id or not self.connected_accounts:
            return

        if self._contacts_loaded:
            return

        # Get account info
        account = self.db.get_account(self._current_account_id)
        if not account:
            return

        self._contacts_panel.set_account(self._current_account_id, account.get('email', ''))

        # Initialize contacts manager and sync folders
        def on_folders_synced(success, error, folders):
            if not success:
                self._statusbar.showMessage(f"Failed to load contacts: {error}")
                return

            # Add folders to panel
            for folder in folders:
                self._contacts_panel.add_folder(
                    folder.get("folder_id", ""),
                    folder.get("name", ""),
                    folder.get("is_default", False)
                )

            # If we have folders, load contacts from the first one
            if folders:
                first_folder = folders[0]
                self._load_contacts_folder(first_folder.get("folder_id", ""))

            self._contacts_loaded = True
            self._statusbar.showMessage("Contacts loaded")

        self.contacts_manager.initialize(self._current_account_id, on_folders_synced)

    def _load_contacts_folder(self, folder_id: str):
        """Load contacts from a folder."""
        if not self._current_account_id:
            return

        def on_contacts_loaded(success, error, contacts):
            if not success:
                self._statusbar.showMessage(f"Failed to load contacts: {error}")
                return

            # Keep every field, as the detail view edits what it gets from here
            display_contacts = [{**c, "is_gal": c.get("is_gal", False)} for c in contacts]
            self._contacts_panel.set_contacts(display_contacts)

        if folder_id == "__all__":
            # Load all contacts
            self.contacts_manager.sync_all_contacts(on_contacts_loaded)
        elif folder_id == "__company__":
            # Load users from server's Global Address List (GAL)
            self.sync_manager.fetch_server_users(
                self._current_account_id,
                on_contacts_loaded
            )
        else:
            self.contacts_manager.sync_contacts(folder_id, on_contacts_loaded)

    def _on_contact_folder_selected(self, account_id: int, folder_id: str, folder_name: str):
        """Handle contact folder selection."""
        self._load_contacts_folder(folder_id)

    def _on_contact_selected(self, account_id: int, item_id: str):
        """Handle contact selection."""
        # First try to get from panel's current selection (works for GAL contacts)
        contact = self._contacts_panel.get_selected_contact()
        if not contact:
            # Fallback to contacts_manager for regular contacts
            contact = self.contacts_manager.get_contact(item_id)
        if contact:
            self._contact_detail.set_contact(contact)

    def _on_contact_double_clicked(self, account_id: int, item_id: str):
        """Handle contact double-click (enter edit mode)."""
        # First try to get from panel's current selection (works for GAL contacts)
        contact = self._contacts_panel.get_selected_contact()
        if not contact:
            # Fallback to contacts_manager for regular contacts
            contact = self.contacts_manager.get_contact(item_id)
        if contact:
            self._contact_detail.set_contact(contact)
            # Only enter edit mode for non-GAL contacts
            if not contact.get("is_gal"):
                self._contact_detail._enter_edit_mode()

    def _on_new_contact(self):
        """Handle new contact creation."""
        folder_id = self._contacts_panel.current_folder_id()
        if folder_id and folder_id != "__all__":
            self._contact_detail.start_new_contact(folder_id)
        else:
            # Get first available folder
            folders = self.contacts_manager.get_folders()
            if folders:
                self._contact_detail.start_new_contact(folders[0].get("folder_id", ""))

    def _on_contact_save(self, contact_data: dict):
        """Handle contact save request."""
        item_id = contact_data.get("item_id", "")

        def on_saved(success, error, *args):
            if not success:
                QMessageBox.critical(self, "Error", f"Failed to save contact: {error}")
                return

            # Reload contacts
            folder_id = self._contacts_panel.current_folder_id()
            if folder_id:
                self._load_contacts_folder(folder_id)
            self._statusbar.showMessage("Contact saved")

        if item_id:
            # Update existing
            self.contacts_manager.update_contact(item_id, contact_data, on_saved)
        else:
            # Create new
            folder_id = self._contacts_panel.current_folder_id()
            if folder_id and folder_id != "__all__":
                self.contacts_manager.create_contact(folder_id, contact_data, on_saved)

    def _on_contact_delete(self, item_id: str):
        """Handle contact delete request."""
        def on_deleted(success, error):
            if not success:
                QMessageBox.critical(self, "Error", f"Failed to delete contact: {error}")
                return

            self._contact_detail.clear()
            folder_id = self._contacts_panel.current_folder_id()
            if folder_id:
                self._load_contacts_folder(folder_id)
            self._statusbar.showMessage("Contact deleted")

        self.contacts_manager.delete_contact(item_id, on_deleted)

    def _compose_to_contact(self, email: str, name: str):
        """Compose a new message to a contact."""
        # Switch to mail module
        self._module_switcher.set_module('mail')
        self._on_module_selected('mail')

        # Open compose window with recipient
        self._show_compose(initial_to=format_address(name, email))

    def _create_statusbar(self):
        """Create the status bar."""
        self._statusbar = QStatusBar()
        self.setStatusBar(self._statusbar)
        self._statusbar.showMessage("Ready")

        # Permanent zoom indicator on the right side
        self._zoom_label = QLabel(f"Zoom: {self._preview_zoom}%")
        self._zoom_label.setStyleSheet("padding: 0 10px;")
        self._statusbar.addPermanentWidget(self._zoom_label)

    def _apply_theme(self):
        """Show all windows in the colors of the theme."""
        chosen = self._theme_setting in theme.DARK_THEMES
        theme.set_theme(self._theme_setting if chosen else "Dark" if self._dark_mode else "Light")
        QApplication.instance().setPalette(theme.palette())
        self.setStyleSheet(theme.stylesheet())
        update_icons(self)
        for view in [self._calendar_view, *self._item_views.values()]:
            view.update_colors()
        if HAS_WEBENGINE:
            # In the preview, an email being written, and message windows
            for web_view in self.findChildren(QWebEngineView):
                update_web_view(web_view)
        # Painted parts
        for widget in self.findChildren(QWidget):
            widget.update()

    def _apply_font_size(self):
        """Apply font size to UI elements."""
        # Set application-wide font
        font = QApplication.font()
        font.setPointSize(self.font_size)
        QApplication.setFont(font)

        # Update message delegate
        self._message_delegate.set_font_size(self.font_size)
        self._message_list.scheduleDelayedItemsLayout()

        self._folder_panel.update_font()
        self._contacts_panel.update_font()

        # Widgets with a style sheet only take the new font when it's set again
        self.setStyleSheet(theme.stylesheet())

    def eventFilter(self, obj, event):
        """Filter events for Ctrl+scroll zoom on child widgets."""
        if event.type() == event.Type.Wheel:
            if event.modifiers() == Qt.KeyboardModifier.ControlModifier:
                delta = event.angleDelta().y()
                if delta > 0:
                    self._preview_zoom_in()
                elif delta < 0:
                    self._preview_zoom_out()
                return True  # Event handled
        return super().eventFilter(obj, event)

    def _install_webengine_event_filter(self):
        """Install event filter on WebEngineView's child widget for wheel events."""
        if HAS_WEBENGINE and isinstance(self._preview_body, QWebEngineView):
            # The focusProxy is the widget that actually receives input events
            child = self._preview_body.focusProxy()
            if child:
                child.installEventFilter(self)

    def _preview_zoom_in(self):
        """Increase preview zoom level."""
        if self._preview_zoom < 200:
            self._preview_zoom = min(200, self._preview_zoom + 10)
            self._apply_preview_zoom()

    def _preview_zoom_out(self):
        """Decrease preview zoom level."""
        if self._preview_zoom > 50:
            self._preview_zoom = max(50, self._preview_zoom - 10)
            self._apply_preview_zoom()

    def _preview_zoom_reset(self):
        """Reset preview zoom to 100%."""
        self._preview_zoom = 100
        self._apply_preview_zoom()

    def _apply_preview_zoom(self):
        """Apply current zoom level to preview and compose."""
        # Save zoom level
        self.db.set_setting("preview_zoom", str(self._preview_zoom))

        # Apply to preview body
        zoom_factor = self._preview_zoom / 100.0
        if HAS_WEBENGINE and isinstance(self._preview_body, QWebEngineView):
            self._preview_body.setZoomFactor(zoom_factor)
        else:
            # For QTextEdit, scale font (preserve sans-serif)
            font = QFont("Sans Serif", int(12 * zoom_factor))
            self._preview_body.setFont(font)

        # Apply to compose widget if open
        if self._compose_widget is not None:
            self._compose_widget.set_zoom(zoom_factor)

        # Update permanent zoom indicator
        if hasattr(self, '_zoom_label'):
            self._zoom_label.setText(f"Zoom: {self._preview_zoom}%")

    def _detect_dark_mode(self) -> bool:
        """Detect if dark mode should be used based on theme setting."""
        if sys.platform == "win32":
            # So Windows draws its parts, like title bars and lists, in the same colors
            schemes = {"Light": Qt.ColorScheme.Light, **dict.fromkeys(theme.DARK_THEMES, Qt.ColorScheme.Dark)}
            # Unknown follows Windows
            QApplication.styleHints().setColorScheme(schemes.get(self._theme_setting, Qt.ColorScheme.Unknown))
        if self._theme_setting in theme.DARK_THEMES:
            return True
        elif self._theme_setting == "Light":
            return False
        else:  # System
            return QApplication.styleHints().colorScheme() == Qt.ColorScheme.Dark

    def _on_system_theme_changed(self, *_):
        """Follow the desktop's colors, unless the user chose some."""
        if self._theme_setting == "System":
            self._apply_theme_setting("System")

    def _apply_theme_setting(self, theme_name: str):
        """Apply a theme setting: System, Light or one of the dark themes."""
        self._theme_setting = theme_name
        if theme_name in theme.DARK_THEMES:
            self.db.set_setting("dark_theme", theme_name)  # For the Dark Mode menu item
        self._dark_mode = self._detect_dark_mode()
        self._dark_mode_action.setChecked(self._dark_mode)
        self._apply_theme()

    def _toggle_dark_mode(self):
        """Switch between Light and the dark theme that was used last, ignoring System."""
        setting = "Light" if self._dark_mode else self.db.get_setting("dark_theme", "Dark")
        self.db.set_setting("theme", setting)
        self._apply_theme_setting(setting)

    def _save_geometry(self):
        """Save window geometry and splitter positions."""
        settings = QSettings("Mailbench", "Mailbench")
        settings.setValue("geometry", self.saveGeometry())
        settings.setValue("splitter", self._splitter.saveState())
        settings.setValue("right_splitter", self._right_splitter.saveState())

    def _restore_geometry(self):
        """Restore window geometry and splitter positions."""
        settings = QSettings("Mailbench", "Mailbench")
        geometry = settings.value("geometry")
        if geometry:
            self.restoreGeometry(geometry)
        splitter = settings.value("splitter")
        if splitter:
            self._splitter.restoreState(splitter)
        right_splitter = settings.value("right_splitter")
        if right_splitter:
            self._right_splitter.restoreState(right_splitter)

    # ==================== Account/Folder Methods ====================

    def _load_accounts(self):
        """Load accounts from database."""
        accounts = self.db.get_accounts()

        # Auto-connect first account
        if accounts:
            self._connect_account(accounts[0]['id'])

    def _connect_account(self, account_id: int):
        """Connect to an account."""
        account = self.db.get_account(account_id)
        if not account:
            return

        self._statusbar.showMessage(f"Connecting to {account['email']}...")

        config = KerioConfig(
            email=account['email'],
            username=account['username'],
            password=account['password'],
            server=account['server']
        )

        def do_connect():
            try:
                self.kerio_pool.connect(account_id, config)
                self.after(0, lambda: self._on_connected(account_id, account['email'], True, None))
            except Exception as e:
                # Python clears e before the callback runs
                self.after(0, lambda err=str(e): self._on_connected(account_id, account['email'], False, err))

        threading.Thread(target=do_connect, daemon=True).start()

    def _on_connected(self, account_id: int, email: str, success: bool, error: str):
        """Handle connection result."""
        if success:
            self.connected_accounts.add(account_id)

            # Update account display name from Kerio if available
            session = self.kerio_pool.get_session(account_id)
            if session and session.config.display_name:
                display_name = session.config.display_name
                # Update account name in database
                account = self.db.get_account(account_id)
                if account:
                    self.db.save_account(
                        name=display_name,
                        email=account['email'],
                        server=account['server'],
                        username=account['username'],
                        password=account['password'],
                        auth_type=account.get('auth_type', 'basic'),
                        account_id=account_id
                    )

            self._folder_panel.set_account(account_id, email.split('@')[0], email, connected=True)
            self._statusbar.showMessage(f"Connected to {email}")
            if self._current_module == 'calendar':
                self._ensure_calendar_loaded()
            elif self._current_module in self._item_views:
                self._ensure_items_loaded(self._current_module)
            self._load_folders(account_id)
            self._load_address_book(account_id)
            self._load_signature(account_id)
            # Initialize blocklist system
            self._initialize_blocklist(account_id)
            # Start listening for mailbox changes (push notifications)
            self.sync_manager.start_change_listener(
                account_id,
                callback=lambda aid, changes: self._on_mailbox_changes(aid, changes)
            )
        else:
            self._statusbar.showMessage(f"Connection failed: {error}")
            QMessageBox.warning(self, "Connection Failed", str(error))

    def _on_mailbox_changes(self, account_id: int, changes: list):
        """Handle mailbox changes from server push."""
        if not changes:
            return

        if account_id == self.calendar_manager.account_id and self._current_module == 'calendar':
            if any(change.get("itemType") == "itCalendar" for change in changes):
                self._calendar_view.schedule_refresh()
        view = self._item_views.get(self._current_module)
        if view and account_id == view._manager.account_id:
            item_type = {'tasks': "itTask", 'notes': "itNote"}[self._current_module]
            if any(change.get("itemType") == item_type for change in changes):
                view.schedule_refresh()

        # Check if any changes are for the current folder
        needs_refresh = False
        for change in changes:
            change_type = change.get("type", "")
            folder_id = change.get("folderId", "")

            # Refresh if changes affect current folder or if it's a general mail change
            if change_type in ("mtMail", "mtFolder"):
                if folder_id == self._current_folder_id or not folder_id:
                    needs_refresh = True
                    break

        if needs_refresh and self._current_account_id == account_id:
            self._refresh_messages(announce=True)
            # The change may be to an older message, so follow up with a full check
            if not self._full_sync_timer.isActive():
                self._full_sync_timer.start()

    def _load_address_book(self, account_id: int):
        """Load contacts, users and the company's addresses, like groups, for email autocomplete."""
        self._address_book = []

        def on_users(success, error, users):
            if success and users:
                for u in users:
                    self._address_book.append({
                        'name': u.get('name', ''),
                        'email': u.get('email', ''),
                        'type': 'user'
                    })

        def on_company(success, error, addresses):
            if success:
                self._address_book.extend(addresses)
            else:
                log.warning("Company addresses not loaded: %s", error)

        def on_contacts(success, error, contacts):
            if success and contacts:
                for c in contacts:
                    self._address_book.append({
                        'name': c.get('name', ''),
                        'email': c.get('email', ''),
                        'type': 'contact'
                    })
            # Also add cached emails from sent messages
            cached = self.db.get_cached_emails()
            for entry in cached:
                email = entry.get('email', '')
                # Check if already in address book
                if email and not any(a['email'].lower() == email.lower() for a in self._address_book):
                    self._address_book.append({
                        'name': entry.get('name', ''),
                        'email': email,
                        'type': 'recent',
                        'send_count': entry.get('send_count', 0)
                    })

        self.sync_manager.fetch_users(account_id, callback=on_users)
        self.sync_manager.fetch_company_addresses(account_id, callback=on_company)
        self.sync_manager.fetch_contacts(account_id, callback=on_contacts)

    def _load_signature(self, account_id: int):
        """Load email signature from Kerio server."""
        def on_signature(success, error, signature):
            if success and signature:
                self._signatures[account_id] = signature
            self._signatures_loaded.add(account_id)
            self._open_pending_request()
            self._offer_to_be_default()

        self.sync_manager.fetch_signature(account_id, callback=on_signature)

    def _load_folders(self, account_id: int):
        """Load folders for an account."""
        def on_folders_synced(success, error=None):
            if success:
                # Read folders from database (sync_folders saves them there)
                folders = self.db.get_folders(account_id)
                self._folder_panel.clear_folders(account_id)

                # Sort folders: standard folders first in specific order
                standard_order = ['inbox', 'sent', 'drafts', 'junk', 'trash']

                def folder_sort_key(f):
                    if f['folder_type'] in standard_order:
                        return (0, standard_order.index(f['folder_type']), f['name'])
                    # Other folders come after, sorted alphabetically
                    return (1, 0, f['name'].lower())

                sorted_folders = sorted(folders, key=folder_sort_key)

                seen_trash = False
                for folder in sorted_folders:
                    name = folder['name'].lower()

                    # Skip hidden folders
                    if name in self.HIDDEN_FOLDERS:
                        continue

                    # Skip folders starting with ~ (user root folders)
                    if folder['name'].startswith('~'):
                        continue

                    # Skip duplicate trash folder (Deleted Items = Trash)
                    if folder['folder_type'] == 'trash':
                        if seen_trash:
                            continue
                        seen_trash = True

                    # Determine if this is a base folder
                    is_base = folder['folder_type'] in standard_order

                    self._folder_panel.add_folder(
                        account_id,
                        folder['folder_id'],
                        folder['name'],
                        folder.get('unread_count', 0),
                        is_base_folder=is_base
                    )

                # Restore "Folders" section expanded state
                settings = QSettings("Mailbench", "Mailbench")
                folders_expanded = settings.value(f"folders_expanded_{account_id}", True, type=bool)
                self._folder_panel.set_folders_expanded(folders_expanded)

                # Select inbox only on initial connection (no folder selected yet)
                if not self._current_folder_id:
                    self._select_inbox(account_id)
                elif self._folder_panel.has_folder(account_id, self._current_folder_id):
                    self._folder_panel.select_folder(account_id, self._current_folder_id)
            else:
                self._statusbar.showMessage(f"Failed to load folders: {error}")

        self.sync_manager.sync_folders(account_id, callback=on_folders_synced)

    def _select_inbox(self, account_id: int):
        """Select the inbox folder."""
        # Find inbox folder ID from database
        folders = self.db.get_folders(account_id)
        for folder in folders:
            if folder['folder_type'] == 'inbox':
                self._folder_panel.select_folder(account_id, folder['folder_id'])
                self._load_messages(account_id, folder['folder_id'])
                break

    def _on_folder_selected(self, account_id: int, folder_id: str, folder_name: str):
        """Handle folder selection from panel."""
        self._load_messages(account_id, folder_id)

        # Save expanded state when FOLDERS section is toggled
        if self._current_account_id:
            settings = QSettings("Mailbench", "Mailbench")
            settings.setValue(
                f"folders_expanded_{self._current_account_id}",
                self._folder_panel.is_folders_expanded()
            )

    # ==================== Message Methods ====================

    def _load_messages(self, account_id: int, folder_id: str):
        """Load messages for a folder, showing them as they arrive."""
        self.sync_manager.cancel_message_load()
        self._messages_loading = False
        self._full_sync_due = False
        self._full_sync_timer.stop()
        self._blocked_move_ids.clear()
        self._waiting_message_id = None
        if account_id != self._current_account_id:
            self._module_switcher.set_badge('mail', 0)
        self._current_account_id = account_id
        self._current_folder_id = folder_id
        self._update_unread_badge()
        self._new_ids.clear()
        self._message_model.clear()
        self._messages_by_id.clear()
        self._search_box.clear()

        # Check folder type to determine if we show recipients (Sent/Drafts)
        folder_type = self.db.get_folder_type(account_id, folder_id)
        show_recipients = folder_type in ('sent', 'drafts', 'outbox')
        self._showing_drafts = folder_type == 'drafts'
        self._message_delegate.set_show_recipients(show_recipients)

        # Clear preview pane and current message state
        self._preview_header.clear()
        self._images_banner.hide()
        self._clear_attachments_display()
        if self._use_webengine:
            self._preview_body.setHtml("<html><body></body></html>")
        else:
            self._preview_body.clear()
        self._current_message_id = None
        self._current_message_full_data = None
        self._update_message_actions(False)

        if account_id not in self.connected_accounts:
            # Show cached messages
            messages = self.db.get_messages(account_id, folder_id, limit=50)
            self._display_messages(list(messages))
            return

        self._statusbar.showMessage("Loading messages...")

        self._messages_loading = True
        blocked_msgs = []

        def on_page(messages_data, total_items):
            page, blocked = self._split_blocked_messages(messages_data)
            blocked_msgs.extend(blocked)
            if self._message_model.rowCount() == 0 and not self._message_model.is_filtered():
                self._display_messages(page)
            else:
                self._append_messages(page)
            loaded = len(self._messages_by_id) + len(blocked_msgs)
            self._statusbar.showMessage(f"Loading messages... {loaded} of {max(loaded, total_items)}")

        def on_done(success, error):
            self._messages_loading = False
            # Moving messages earlier would shift the pages still to be loaded
            self._move_blocked_messages(blocked_msgs, account_id)
            if not success:
                self._full_sync_due = True  # Let the next refresh fill in the rest
                self._statusbar.showMessage(f"Error: {error}")
                return
            self._show_message_count(len(blocked_msgs))

        self.sync_manager.load_messages(account_id, folder_id, on_page, on_done)

    def _append_messages(self, messages: list[dict]):
        """Add messages to the end of the list."""
        for msg in messages:
            item_id = msg.get('item_id')
            if item_id:
                self._messages_by_id[item_id] = msg

        self._message_model.add_messages(messages)

    def _display_messages(self, messages: list[dict]):
        """Display messages in the list and select the first one, or the one that a popup was clicked for."""
        self._append_messages(messages)

        # Auto-select first message and focus list for keyboard navigation
        if not self._select_waiting_message() and self._message_model.rowCount() > 0:
            first_index = self._message_model.index(0)
            self._message_list.setCurrentIndex(first_index)
            self._on_message_clicked(first_index)
        self._message_list.setFocus()

    def _search_messages(self, search: MessageSearch):
        """Show the messages that match the search box."""
        self._message_model.set_search(search)
        # While loading, the status bar shows the progress instead
        if self._current_folder_id and not self._messages_loading:
            self._show_message_count()

    def _show_message_count(self, blocked: int = 0):
        """Show the number of messages, as 'x of y' when filtered."""
        text = f"{self._message_model.total_count():,} messages"
        if self._message_model.is_filtered():
            text = f"{self._message_model.rowCount():,} of {text}"
        if blocked:
            text += f" ({blocked:,} blocked)"
        self._statusbar.showMessage(text)

    def _update_new_text(self, *_, announce: bool = False) -> bool:
        """Keep the number of new messages in the status bar right, as they are read or removed, here or elsewhere.

        Returns whether it's shown. Other texts are only replaced to announce new messages.
        """
        messages = map(self._message_model.get_message, self._new_ids)
        self._new_ids = {msg.item_id for msg in messages if msg and not msg.is_read}
        shown = bool(self._new_text) and self._statusbar.currentMessage() == self._new_text
        count = len(self._new_ids)
        if not count:
            self._new_text = ""
            if shown:
                self._show_message_count()
            return False
        if shown or announce:
            self._new_text = f"{count} new message{'s' if count > 1 else ''}"
            self._statusbar.showMessage(self._new_text)
        return shown or announce

    def _clear_search(self):
        """Show all messages again."""
        self._search_box.clear()

    def _jump_to_message_list(self):
        """Jump to the first message in the list when down arrow pressed in filter."""
        if self._message_model.rowCount() > 0:
            self._message_list.setFocus()
            first_index = self._message_model.index(0, 0)
            self._message_list.setCurrentIndex(first_index)

    def _on_message_selection_changed(self, current: QModelIndex, previous: QModelIndex):
        """Handle message selection change (keyboard navigation)."""
        if self._suppress_auto_read:
            return  # Don't process selection changes during background sync
        if current.isValid():
            self._on_message_clicked(current)

    def _on_message_clicked(self, index: QModelIndex):
        """Handle message selection."""
        msg: MessageData = index.data(Qt.ItemDataRole.DisplayRole)
        if not msg:
            return

        self._waiting_message_id = None  # The user went on to another one
        if msg.item_id == self._current_message_id:
            return

        # Reset auto-mark-read state when selecting a different message
        self._read_timer.stop()
        self._pending_read_item_id = None
        self._skip_auto_mark_read = False

        self._current_message_id = msg.item_id
        # Until the body arrives, don't let replies use the previous message's
        self._current_message_full_data = None
        self._current_body_html = None
        self._remote_images_allowed = False
        self._update_message_actions(True)
        self._show_message_preview(msg)

        # Fetch full body
        if self._current_account_id:
            self.sync_manager.fetch_message_body(
                self._current_account_id,
                msg.item_id,
                callback=lambda success, data, error=None, item_id=msg.item_id:
                    self._on_body_fetched(item_id, success, data, error)
            )

    def _on_message_double_clicked(self, index: QModelIndex):
        """Handle message double-click - open in new window."""
        msg: MessageData = index.data(Qt.ItemDataRole.DisplayRole)
        if not msg:
            return

        account_id = self._current_account_id
        msg_data = self._messages_by_id.get(msg.item_id, {})

        is_draft = self._showing_drafts

        def open_window(full_data):
            if is_draft:
                self._show_compose(draft={**full_data, 'item_id': msg.item_id, 'subject': msg_data.get('subject', '')})
                return
            # Show the same images as the preview, where they may have been loaded for this message only
            sender = msg_data.get('sender_email', '')
            allow_images = bool(sender) and self.blocklist_manager.is_trusted_sender(sender)
            if msg.item_id == self._current_message_id and self._remote_images_allowed:
                allow_images = True
            win = MessageWindow(self, msg_data, full_data, False, account_id, allow_images)
            win.show()
            self._message_windows.append(win)

        full_data = self._current_message_full_data
        if full_data and full_data.get('item_id') == msg.item_id:
            open_window(full_data)
        elif account_id:
            # Body hasn't arrived yet, so open the window once it has
            def on_fetched(success, data, error=None):
                if success and data:
                    open_window(data)
                else:
                    self._statusbar.showMessage(f"Could not open message: {error or data}")

            self.sync_manager.fetch_message_body(account_id, msg.item_id, callback=on_fetched)

    def _update_sender_verification(self, sender_email: str, sender_name: str):
        """Update sender verification indicator based on sender analysis.

        Only shows warnings - known contacts don't need an indicator.
        """
        if not sender_email:
            self._preview_header.warning.hide()
            return

        sender_email_lower = sender_email.lower()
        is_known = False
        is_external = False
        is_suspicious = False
        suspicious_reason = ""

        # Check if sender is in address book
        if self._address_book:
            for contact in self._address_book:
                if contact.get('email', '').lower() == sender_email_lower:
                    is_known = True
                    break

        # Check if sender domain is external (different from user's domain)
        if self._current_account_id:
            for acc in self.db.get_accounts():
                if acc['id'] == self._current_account_id:
                    user_email = acc.get('email', '')
                    if '@' in user_email and '@' in sender_email:
                        user_domain = user_email.split('@')[1].lower()
                        sender_domain = sender_email.split('@')[1].lower()
                        if user_domain != sender_domain:
                            is_external = True
                    break

        # Check for suspicious display name (name looks like email but doesn't match)
        if sender_name and '@' in sender_name:
            name_email = sender_name.lower()
            if sender_email_lower not in name_email:
                is_suspicious = True
                suspicious_reason = "Display name contains a different email address - possible spoofing attempt"

        # Only show warnings, not positive indicators
        warning = self._preview_header.warning
        if is_suspicious:
            text, color = suspicious_reason, "DANGER"
        elif is_external and not is_known:
            text, color = "External sender - not from your organization", "WARNING"
        else:
            warning.hide()
            warning.setToolTip("")
            return
        set_icon(warning, "warning", color, size=18)
        warning.setToolTip(text)
        warning.setAccessibleName(text)
        warning.setCursor(Qt.CursorShape.WhatsThisCursor)
        warning.show()

    def _show_message_preview(self, msg: MessageData):
        """Show message in preview pane."""
        self._preview_header.set_message(msg.sender_name, msg.sender_email, msg.subject, msg.date_received)

        # Update sender verification indicator
        self._update_sender_verification(msg.sender_email, msg.sender_name)

        # Store sender email for image loading banner
        self._current_sender_email = msg.sender_email

        # Hide images banner while loading
        self._images_banner.hide()

        # Show loading message
        if self._use_webengine:
            self._preview_body.setHtml("<html><body><p>Loading...</p></body></html>")
        else:
            self._preview_body.setText("Loading...")

        # Clear attachments
        self._clear_attachments_display()

    def _on_body_fetched(self, item_id: str, success: bool, data: dict, error: str = None):
        """Handle message body fetch completion."""
        if item_id != self._current_message_id:
            return  # Another message was selected meanwhile

        if not success or not data:
            # Some failures pass the error in place of the data
            error = html.escape(str(error or data or "Unknown error"))
            if self._use_webengine:
                self._preview_body.setHtml(f"<html><body><p>Error loading message: {error}</p></body></html>")
            else:
                self._preview_body.setText(f"Error loading message: {error}")
            return

        # Store full data
        self._current_message_full_data = data

        self._preview_header.recipients.set_recipients(data.get('to', ''), data.get('cc', ''))

        # Show attachments
        attachments = data.get('attachments', [])
        self._show_attachments(attachments)

        # Show body
        body = data.get('body', '')
        body_type = data.get('body_type', 'text')

        # Track body for image loading (sender_email set in _show_message_preview)
        self._current_body_html = body if body_type == 'html' else None
        self._images_blocked = False

        # Check if sender is trusted for remote images
        sender_trusted = self.blocklist_manager.is_trusted_sender(self._current_sender_email) if self._current_sender_email else False
        self._remote_images_allowed = sender_trusted

        subject = self._preview_header.subject.text()
        if body_type == 'html':
            body, self._images_blocked = display_html(body, subject, sender_trusted, fold=self._use_webengine)
            self._preview_body.setHtml(body)
        elif self._use_webengine:
            self._preview_body.setHtml(display_text(body, subject))
        else:
            self._preview_body.setPlainText(body)

        # Show/hide images blocked banner
        if self._images_blocked:
            self._images_banner.show_for(self._current_sender_email)
        else:
            self._images_banner.hide()

        # Start 3 second timer to mark as read (unless user manually marked unread)
        if self._current_account_id and not self._skip_auto_mark_read:
            self._pending_read_item_id = item_id
            self._read_timer.start(3000)  # 3 second delay

    def _on_image_blocked(self):
        """Offer to load images that only the browser engine noticed."""
        if self._current_body_html and not self._remote_images_allowed:
            self._images_blocked = True
            self._images_banner.show_for(self._current_sender_email)

    def _load_images_once(self):
        """Load remote images for current message only."""
        if not self._current_body_html:
            return

        subject = self._preview_header.subject.text()
        self._preview_body.setHtml(
            display_html(self._current_body_html, subject, True, fold=self._use_webengine)[0])

        self._images_banner.hide()
        self._images_blocked = False
        self._remote_images_allowed = True

    def _mark_current_as_read(self):
        """Timer callback to mark the current message as read."""
        item_id = self._pending_read_item_id
        if not item_id or not self._current_account_id:
            return

        # Mark locally
        self._message_model.update_message(item_id, is_read=True)

        # Sync to server
        self.sync_manager.mark_as_read(
            self._current_account_id, item_id, True,
            callback=self._update_unread_badge
        )

        # Update in local cache
        if item_id in self._messages_by_id:
            self._messages_by_id[item_id]['is_read'] = True

        self._pending_read_item_id = None

    def _trust_sender(self):
        """Add current sender to trusted list and load images."""
        if not self._current_sender_email:
            return

        self.trust_sender(self._current_sender_email)
        self._load_images_once()

    def trust_sender(self, email: str):
        """Always load images in emails from an address."""
        self.blocklist_manager.add_trusted_sender(email)
        self._statusbar.showMessage(f"Added {email} to trusted senders (synced)")

    def _clear_attachments_display(self):
        """Clear attachments display."""
        self._preview_header.attachments.set_cards([])

    def _format_file_size(self, size_bytes: int) -> str:
        """Format file size in human-readable form."""
        if size_bytes < 1024:
            return f"{size_bytes} B"
        elif size_bytes < 1024 * 1024:
            return f"{size_bytes / 1024:.1f} KB"
        else:
            return f"{size_bytes / (1024 * 1024):.1f} MB"

    def _show_attachments(self, attachments: list):
        """Show attachments in preview header with card-style display."""
        self._preview_header.attachments.set_cards(
            [self.create_received_attachment_card(att, self._current_account_id, self) for att in attachments],
            on_save_all=lambda account_id=self._current_account_id: self.save_all_attachments(
                attachments, account_id, self))

    def create_received_attachment_card(self, attachment: dict, account_id: int, window: QWidget) -> QWidget:
        """Create a card for an attachment of a received email. Its dialogs belong to the given window."""
        def open_file():
            self._open_attachment_direct(attachment, account_id, window)

        return create_attachment_card(
            attachment.get('name', 'attachment'), self._format_file_size(attachment.get('size', 0)),
            [("Open", open_file),
             ("Save As...", lambda: self._save_attachment_direct(attachment, account_id, window))],
            on_click=open_file)

    def _open_attachment_direct(self, attachment: dict, account_id: int, window: QWidget):
        """Open attachment directly without prompting."""
        name = attachment.get('name', 'attachment')
        url = attachment.get('url', '')

        if not url or not account_id:
            return

        session = self.kerio_pool.get_session(account_id)
        if not session:
            return

        # Check for dangerous file types
        is_dangerous, warning = self._get_attachment_warning(name)
        if is_dangerous:
            msg = QMessageBox(window)
            msg.setWindowTitle("Security Warning")
            msg.setIcon(QMessageBox.Icon.Warning)
            msg.setText(f"Warning: {name}")
            msg.setInformativeText(f"{warning}\n\nDo you want to continue?")
            msg.setStandardButtons(QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
            msg.setDefaultButton(QMessageBox.StandardButton.No)
            if msg.exec() != QMessageBox.StandardButton.Yes:
                return

        full_url = f"https://{session.config.server}{url}"
        self._open_attachment(full_url, name, session)

    def _get_default_downloads_dir(self) -> str:
        """Get the default downloads directory from settings or OS default."""
        # Check saved setting first
        saved_dir = self.db.get_setting("default_save_directory", "")
        if saved_dir and os.path.isdir(saved_dir):
            return saved_dir

        # Fall back to OS-appropriate default
        system = platform.system()
        if system == "Darwin":
            return os.path.join(os.path.expanduser("~"), "Downloads")
        elif system == "Windows":
            return os.path.join(os.path.expanduser("~"), "Downloads")
        else:
            # Linux - try XDG
            try:
                result = subprocess.run(
                    ["xdg-user-dir", "DOWNLOAD"],
                    capture_output=True, text=True, timeout=2
                )
                if result.returncode == 0 and result.stdout.strip():
                    path = result.stdout.strip()
                    if os.path.isdir(path):
                        return path
            except Exception:
                pass
            return os.path.join(os.path.expanduser("~"), "Downloads")

    def _save_attachment_direct(self, attachment: dict, account_id: int, window: QWidget):
        """Save attachment directly without prompting."""
        name = attachment.get('name', 'attachment')
        url = attachment.get('url', '')

        if not url or not account_id:
            return

        session = self.kerio_pool.get_session(account_id)
        if not session:
            return

        # Use default downloads directory
        default_dir = self._get_default_downloads_dir()
        default_path = os.path.join(default_dir, name)

        save_path, _ = QFileDialog.getSaveFileName(window, "Save Attachment", default_path)
        if save_path:
            full_url = f"https://{session.config.server}{url}"
            self._save_attachment(full_url, save_path, session)

    def save_all_attachments(self, attachments: list, account_id: int, window: QWidget):
        """Save the attachments of a received email in a folder. Keeps files that are already there."""
        folder = QFileDialog.getExistingDirectory(window, "Save All Attachments", self._get_default_downloads_dir())
        if not folder:
            return
        progress = QProgressDialog("Saving attachments...", "Cancel", 0, len(attachments), window)
        progress.setWindowTitle("Save All Attachments")
        progress.setWindowModality(Qt.WindowModality.WindowModal)
        progress.setMinimumDuration(500)
        progress.setAutoClose(False)
        progress.setAutoReset(False)
        saved, errors, stopped = [], [], threading.Event()

        def close_progress():
            if isValid(progress):
                progress.close()
                progress.deleteLater()

        def on_cancelled():
            stopped.set()
            self._statusbar.showMessage(f"Saved {len(saved)} of {len(attachments)} attachments in {folder}")
            close_progress()

        def on_file(index, content, error):
            if stopped.is_set():
                return
            name = attachments[index].get('name') or 'attachment'
            if error is None:
                try:
                    path = new_path(folder, name)
                    with open(path, 'xb') as f:
                        f.write(content)
                    saved.append(path)
                except OSError as e:
                    error = str(e)
            if error is not None:
                errors.append(f"{name}: {error}")
            if isValid(progress):
                progress.setValue(index + 1)

        def on_done():
            if stopped.is_set():
                return
            stopped.set()
            close_progress()
            self._statusbar.showMessage(f"Saved {len(saved)} attachments in {folder}")
            if errors:
                QMessageBox.warning(window if isValid(window) else self, "Save All Attachments",
                                    "These attachments could not be saved:\n\n" + "\n".join(errors))

        progress.canceled.connect(on_cancelled)
        self.sync_manager.fetch_attachments(account_id, attachments, on_file, on_done, stopped.is_set)

    # ==================== Printing ====================

    def print_message(self, message: dict, details: dict, allow_images: bool, window: QWidget, to_pdf: bool = False):
        """Print an email after asking for the printer, or save it as a PDF file."""
        path = None
        if to_pdf:
            path = os.path.join(self._get_default_downloads_dir(), printing.pdf_name(message.get('subject', '')))
            path, _ = QFileDialog.getSaveFileName(window, "Save as PDF", path, "PDF files (*.pdf)")
            if not path:
                return
            if not path.lower().endswith('.pdf'):
                path += '.pdf'
            target = path
        else:
            target = QPrinter(QPrinter.PrinterMode.HighResolution)
            printing.prepare(target)
            target.setDocName(message.get('subject') or "Email")
            dialog = QPrintDialog(target, window)
            accepted = dialog.exec() == QDialog.DialogCode.Accepted
            dialog.deleteLater()
            if not accepted:
                return

        def on_done(success):
            self._statusbar.showMessage((f"Saved: {path}" if to_pdf else "Sent to the printer") if success
                                        else "Not saved" if to_pdf else "Not printed")
            if not success:
                QMessageBox.warning(self, "Save as PDF" if to_pdf else "Print",
                                    f"The file could not be written:\n\n{path}" if to_pdf else
                                    "The email could not be printed. Check the printer and try again.")

        self._statusbar.showMessage("Saving as PDF..." if to_pdf else "Printing...")
        printing.PrintJob(self, printing.document(message, details, allow_images), target, on_done)

    def _print_current(self, to_pdf: bool = False):
        """Print the message in the preview."""
        if self._current_module != 'mail' or self._preview_stack.currentWidget() is not self._preview_widget:
            self._statusbar.showMessage("Only received messages can be printed")
        elif self._is_message_ready():
            self.print_message(self._messages_by_id.get(self._current_message_id, {}), self._current_message_full_data,
                               self._remote_images_allowed, self, to_pdf)

    def _print_listed(self, msg: MessageData, to_pdf: bool):
        """Print a message of the list, which may not be loaded yet."""
        message, account_id = self._messages_by_id.get(msg.item_id, {}), self._current_account_id
        allow_images = self.blocklist_manager.is_trusted_sender(msg.sender_email) if msg.sender_email else False

        def on_fetched(success, details, error=None):
            if success and details:
                self.print_message(message, details, allow_images, self, to_pdf)
            else:
                self._statusbar.showMessage(f"Could not open message: {error or details}")

        details = self._current_message_full_data
        if msg.item_id == self._current_message_id and details and details.get('item_id') == msg.item_id:
            allow_images = self._remote_images_allowed
            on_fetched(True, details)
        else:
            self.sync_manager.fetch_message_body(account_id, msg.item_id, callback=on_fetched)

    def _get_attachment_warning(self, filename: str) -> tuple[bool, str]:
        """Check if attachment is potentially dangerous and return warning message.

        Returns (is_dangerous, warning_message).
        """
        _, ext = os.path.splitext(filename.lower().rstrip(' .'))

        # Executable extensions - very dangerous
        executables = {'.exe', '.msi', '.bat', '.cmd', '.com', '.scr', '.pif'}
        # Script extensions - dangerous
        scripts = {'.js', '.vbs', '.vbe', '.jse', '.wsf', '.wsh', '.ps1', '.psm1'}
        # Office macros - potentially dangerous
        office_macros = {'.docm', '.xlsm', '.pptm', '.dotm', '.xltm', '.potm'}
        # Archives that can hide malware
        archives = {'.zip', '.rar', '.7z', '.tar', '.gz', '.iso', '.img'}
        # Open in the browser, outside of the protections for emails
        web_pages = {'.html', '.htm', '.xhtml', '.shtml', '.mht', '.mhtml', '.svg', '.svgz'}
        # Other potentially dangerous
        other_risky = {'.jar', '.hta', '.cpl', '.msc', '.lnk', '.reg', '.dll'}

        if ext in executables:
            return (True, f"This is an executable file ({ext}). Executable files can harm your computer if they contain malware. Only open if you trust the sender and were expecting this file.")
        elif ext in scripts:
            return (True, f"This is a script file ({ext}). Script files can run code on your computer. Only open if you trust the sender and were expecting this file.")
        elif ext in office_macros:
            return (True, f"This Office file ({ext}) may contain macros. Macros can run code on your computer. Only open if you trust the sender.")
        elif ext in web_pages:
            return (True, f"This file ({ext}) opens as a web page. Fake login pages are often sent this way. Only open it if you were expecting it, and don't enter a password on it.")
        elif ext in archives:
            return (False, f"This is an archive file ({ext}). Archives can contain hidden executable files. Scan the contents before opening any files inside.")
        elif ext in other_risky:
            return (True, f"This file type ({ext}) can be used to install software or change settings. Only open if you trust the sender.")

        return (False, "")

    def _download_attachment(self, attachment: dict):
        """Download an attachment."""
        name = attachment.get('name', 'attachment')
        url = attachment.get('url', '')

        if not url:
            QMessageBox.warning(self, "Error", "Attachment URL not available")
            return

        if not self._current_account_id:
            return

        session = self.kerio_pool.get_session(self._current_account_id)
        if not session:
            QMessageBox.warning(self, "Error", "Account not connected")
            return

        # Check for dangerous file types
        is_dangerous, warning = self._get_attachment_warning(name)

        if is_dangerous:
            # Show warning for dangerous files
            msg = QMessageBox(self)
            msg.setWindowTitle("Security Warning")
            msg.setIcon(QMessageBox.Icon.Warning)
            msg.setText(f"Warning: {name}")
            msg.setInformativeText(f"{warning}\n\nDo you want to continue?")
            msg.setStandardButtons(QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
            msg.setDefaultButton(QMessageBox.StandardButton.No)

            if msg.exec() != QMessageBox.StandardButton.Yes:
                return
        elif warning:
            # Show info for files that need caution (archives)
            msg = QMessageBox(self)
            msg.setWindowTitle("Caution")
            msg.setIcon(QMessageBox.Icon.Information)
            msg.setText(f"Note: {name}")
            msg.setInformativeText(warning)
            msg.setStandardButtons(QMessageBox.StandardButton.Ok)
            msg.exec()

        # Ask user what to do
        result = QMessageBox.question(
            self, "Download Attachment",
            f"What do you want to do with '{name}'?",
            QMessageBox.StandardButton.Open | QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Cancel
        )

        full_url = f"https://{session.config.server}{url}"

        if result == QMessageBox.StandardButton.Open:
            self._open_attachment(full_url, name, session)
        elif result == QMessageBox.StandardButton.Save:
            default_dir = self._get_default_downloads_dir()
            default_path = os.path.join(default_dir, name)
            save_path, _ = QFileDialog.getSaveFileName(self, "Save Attachment", default_path)
            if save_path:
                self._save_attachment(full_url, save_path, session)

    def _open_attachment(self, url: str, filename: str, session):
        """Download attachment to temp file and open."""
        def do_open():
            try:
                import requests
                cookies = {session.cookie_name: session.cookie_value} if hasattr(session, 'cookie_name') else {}
                headers = {"X-Token": session.token} if hasattr(session, 'token') else {}

                response = requests.get(url, cookies=cookies, headers=headers, verify=True, timeout=60)
                response.raise_for_status()

                temp_path = self._opened_files.add(filename, response.content)

                system = platform.system()
                if system == "Darwin":
                    subprocess.run(["open", temp_path])
                elif system == "Windows":
                    os.startfile(temp_path)
                else:
                    subprocess.run(["xdg-open", temp_path])

                self.after(0, lambda: self._statusbar.showMessage("Opened attachment"))
            except Exception as e:
                self.after(0, lambda err=str(e): QMessageBox.warning(self, "Error", f"Failed to open: {err}"))

        self._statusbar.showMessage("Downloading attachment...")
        threading.Thread(target=do_open, daemon=True).start()

    def _save_attachment(self, url: str, save_path: str, session):
        """Save attachment to file."""
        def do_save():
            try:
                import requests
                cookies = {session.cookie_name: session.cookie_value} if hasattr(session, 'cookie_name') else {}
                headers = {"X-Token": session.token} if hasattr(session, 'token') else {}

                response = requests.get(url, cookies=cookies, headers=headers, verify=True, timeout=60)
                response.raise_for_status()

                with open(save_path, 'wb') as f:
                    f.write(response.content)

                self.after(0, lambda p=save_path: self._statusbar.showMessage(f"Saved: {p}"))
            except Exception as e:
                self.after(0, lambda err=str(e): QMessageBox.warning(self, "Error", f"Failed to save: {err}"))

        self._statusbar.showMessage("Downloading attachment...")
        threading.Thread(target=do_save, daemon=True).start()

    # ==================== Context Menu ====================

    def _show_context_menu(self, position):
        """Show context menu for message list."""
        indexes = self._message_list.selectedIndexes()
        if not indexes:
            return

        menu = QMenu(self)

        # Open
        open_action = menu.addAction("Edit Draft" if self._showing_drafts else "Open")
        open_action.triggered.connect(lambda: self._on_message_double_clicked(indexes[0]))

        menu.addSeparator()

        # Reply options
        reply_action = menu.addAction("Reply")
        reply_action.triggered.connect(self._reply)
        reply_all_action = menu.addAction("Reply All")
        reply_all_action.triggered.connect(self._reply_all)
        forward_action = menu.addAction("Forward")
        forward_action.triggered.connect(self._forward)

        menu.addSeparator()

        # Mark as read/unread
        msg: MessageData = indexes[0].data(Qt.ItemDataRole.DisplayRole)
        if msg and msg.is_read:
            mark_action = menu.addAction("Mark as Unread")
            mark_action.triggered.connect(lambda: self._mark_messages(is_read=False))
        else:
            mark_action = menu.addAction("Mark as Read")
            mark_action.triggered.connect(lambda: self._mark_messages(is_read=True))

        # Flag/unflag
        if msg and msg.is_flagged:
            flag_action = menu.addAction("Remove Flag")
            flag_action.triggered.connect(lambda: self._toggle_flag_selected(False))
        else:
            flag_action = menu.addAction("Flag")
            flag_action.triggered.connect(lambda: self._toggle_flag_selected(True))

        menu.addSeparator()

        # Move to folder submenu
        if self._current_account_id:
            move_menu = menu.addMenu("Move to")
            folders = self.db.get_folders(self._current_account_id)
            for folder in folders:
                folder_name = folder.get('name', '')
                folder_id = folder.get('folder_id', '')
                if folder_id and folder_id != self._current_folder_id:
                    action = move_menu.addAction(folder_name)
                    action.triggered.connect(lambda checked, fid=folder_id: self._move_to_folder(fid))

        # Block Sender submenu
        if msg and msg.sender_email:
            block_menu = menu.addMenu("Block Sender")
            sender_email = msg.sender_email
            domain = sender_email.split('@')[1] if '@' in sender_email else None

            block_email_action = block_menu.addAction(f"Block email: {sender_email}")
            block_email_action.triggered.connect(
                lambda: self._block_sender(sender_email, is_domain=False)
            )

            if domain:
                block_domain_action = block_menu.addAction(f"Block domain: {domain}")
                block_domain_action.triggered.connect(
                    lambda: self._block_sender(domain, is_domain=True)
                )

        if msg and len(indexes) == 1:
            headers_action = menu.addAction("Show Headers")
            headers_action.triggered.connect(
                lambda: self.show_headers(self._current_account_id, msg.item_id, msg.subject, self))
            print_action = menu.addAction("Print...")
            print_action.triggered.connect(lambda: self._print_listed(msg, to_pdf=False))
            pdf_action = menu.addAction("Save as PDF...")
            pdf_action.triggered.connect(lambda: self._print_listed(msg, to_pdf=True))

        menu.addSeparator()

        # Delete
        count = len(indexes)
        delete_label = f"Delete ({count} messages)" if count > 1 else "Delete"
        delete_action = menu.addAction(delete_label)
        delete_action.triggered.connect(self._delete_messages)

        menu.exec_(self._message_list.mapToGlobal(position))

    def _show_current_headers(self):
        """Show all headers of the message in the preview."""
        msg_data = self._messages_by_id.get(self._current_message_id, {})
        self.show_headers(self._current_account_id, self._current_message_id, msg_data.get('subject', ''), self)

    def show_headers(self, account_id: int, item_id: str, subject: str, window: QWidget):
        """Open a window with all headers of a message."""
        if not account_id or not item_id:
            return
        dialog = HeadersDialog(window, subject)
        dialog.show()
        self.sync_manager.fetch_message_headers(account_id, item_id, dialog.show_result)

    def _on_folder_context_menu(self, position: QPoint, account_id: int, folder_id: str, folder_name: str):
        """Show context menu for folder."""
        menu = self._create_folder_menu(account_id, folder_id, folder_name)
        menu.exec_(position)
        menu.deleteLater()

    def _create_folder_menu(self, account_id: int, folder_id: str, folder_name: str) -> QMenu:
        """Create the menu of a folder, or of the account without a folder_id."""
        menu = QMenu(self)
        menu.addAction("New Folder...").triggered.connect(lambda: self._new_folder(account_id))
        if folder_id:
            # The table is empty during a sync
            kind = (self.db.get_folder_type(account_id, folder_id)
                    or self.sync_manager.get_folder_type({"name": folder_name}))
            if kind == "custom":  # The server needs the others
                menu.addSeparator()
                menu.addAction("Rename...").triggered.connect(
                    lambda: self._rename_folder(account_id, folder_id, folder_name))
                menu.addAction("Delete...").triggered.connect(
                    lambda: self._delete_folder(account_id, folder_id, folder_name))
            elif kind == "trash":
                menu.addSeparator()
                menu.addAction("Empty Trash").triggered.connect(lambda: self._empty_trash(account_id, folder_id))
        return menu

    def _ask_folder_name(self, account_id: int, title: str, name: str = "", folder_id: str = "") -> Optional[str]:
        """Ask for the name of a new or renamed folder, until it can be used. Returns None if cancelled."""
        while True:
            name, ok = QInputDialog.getText(self, title, "Name:", text=name)
            name = name.strip()
            if not ok or not name:
                return None
            taken = {f['name'].lower() for f in self.db.get_folders(account_id) if f['folder_id'] != folder_id}
            if name.lower() in taken:
                problem = f"There is already a folder named “{name}”."
            elif (name.lower() in self.HIDDEN_FOLDERS or name.startswith('~')
                  or self.sync_manager.get_folder_type({"name": name, "subType": "FSubNone"}) != "custom"):
                problem = f"“{name}” is used by the mail server. Please choose another name."
            else:
                return name
            QMessageBox.warning(self, title, problem)

    def _on_folder_changed(self, account_id: int, title: str, success: bool, error: str):
        """Show the folders of the server after a change."""
        self._load_folders(account_id)
        if not success:
            QMessageBox.warning(self, title, f"The server reported an error:\n\n{error}")

    def _new_folder(self, account_id: Optional[int]):
        """Create a mail folder."""
        if account_id not in self.connected_accounts:
            self._statusbar.showMessage("Not connected")
            return
        name = self._ask_folder_name(account_id, "New Folder")
        if not name:
            return
        parent_id = next((f['parent_id'] for f in self.db.get_folders(account_id) if f['folder_type'] == 'inbox'), "")

        def on_done(success, error):
            self._folder_panel.set_folders_expanded(True)
            self._on_folder_changed(account_id, "New Folder", success, error)

        self.sync_manager.create_item_folder(account_id, name, "FMail", parent_id, on_done)

    def _rename_folder(self, account_id: int, folder_id: str, old_name: str):
        """Rename a mail folder."""
        name = self._ask_folder_name(account_id, "Rename Folder", old_name, folder_id)
        if name and name != old_name:
            self.sync_manager.rename_item_folder(
                account_id, folder_id, name,
                lambda success, error: self._on_folder_changed(account_id, "Rename Folder", success, error))

    def _delete_folder(self, account_id: int, folder_id: str, name: str):
        """Delete a mail folder, after moving its messages to the trash."""
        trash = next((f for f in self.db.get_folders(account_id) if f['folder_type'] == 'trash'), None)
        if not trash:
            self._statusbar.showMessage("The folders haven't loaded yet, try again in a moment")
            return
        button = QMessageBox.StandardButton
        if QMessageBox.question(
                self, "Delete Folder", f"Delete the folder “{name}”?\n\nIts messages move to {trash['name']}.",
                button.Yes | button.No, button.No) != button.Yes:
            return

        def on_done(success, error):
            if success:
                self._statusbar.showMessage(f"Deleted the folder {name}")
                if self._last_move and self._last_move[1] == folder_id:
                    self._last_move = None  # Nowhere to go back to
                    self._undo_bar.hide()
                if (self._current_account_id, self._current_folder_id) == (account_id, folder_id):
                    self._current_folder_id = None  # Opens the inbox
            self._on_folder_changed(account_id, "Delete Folder", success, error)

        self._statusbar.showMessage(f"Deleting the folder {name}...")
        self.sync_manager.delete_mail_folder(account_id, folder_id, trash['folder_id'], on_done)

    def _empty_trash(self, account_id: int, folder_id: str):
        """Empty the trash folder - permanently delete all messages."""
        # Confirm with user
        result = QMessageBox.warning(
            self,
            "Empty Trash",
            "Permanently delete all messages in Trash?\n\nThis action cannot be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No
        )

        if result != QMessageBox.StandardButton.Yes:
            return

        # Show indeterminate progress dialog
        progress = QProgressDialog("Emptying trash...", None, 0, 0, self)
        progress.setWindowTitle("Empty Trash")
        progress.setWindowModality(Qt.WindowModality.WindowModal)
        progress.setMinimumDuration(0)
        progress.setCancelButton(None)  # Can't cancel server-side operation
        progress.show()

        def on_empty_complete(success: bool, error: str, count: int):
            progress.close()
            if success:
                self._statusbar.showMessage(f"Deleted {count} messages from trash")
                # Refresh the folder if we're viewing it
                if self._current_folder_id == folder_id:
                    self._message_model.clear()
                    self._current_message_id = None
                    self._clear_preview()
                self._message_list.setFocus()
            else:
                self._statusbar.showMessage(f"Failed to empty trash: {error}")
                QMessageBox.warning(self, "Error", f"Failed to empty trash: {error}")

        self.sync_manager.empty_trash(account_id, folder_id, callback=on_empty_complete)

    def _clear_preview(self):
        """Clear the message preview pane."""
        self._preview_header.clear()
        self._images_banner.hide()
        if self._use_webengine:
            self._preview_body.setHtml("<html><body></body></html>")
        else:
            self._preview_body.setText("")

    def _mark_messages(self, is_read: bool):
        """Mark selected messages as read/unread."""
        if not self._current_account_id:
            return

        # If marking as unread, stop auto-mark timer and set skip flag
        if not is_read:
            self._read_timer.stop()
            self._pending_read_item_id = None
            self._skip_auto_mark_read = True

        for index in self._message_list.selectedIndexes():
            msg: MessageData = index.data(Qt.ItemDataRole.DisplayRole)
            if msg:
                self._message_model.update_message(msg.item_id, is_read=is_read)
                self.sync_manager.mark_as_read(
                    self._current_account_id, msg.item_id, is_read,
                    callback=self._update_unread_badge
                )

    def _toggle_flag_selected(self, flagged: bool):
        """Toggle flag on selected messages."""
        if not self._current_account_id:
            return

        for index in self._message_list.selectedIndexes():
            msg: MessageData = index.data(Qt.ItemDataRole.DisplayRole)
            if msg:
                self._message_model.update_message(msg.item_id, is_flagged=flagged)
                self.sync_manager.set_flag(
                    self._current_account_id, msg.item_id, flagged,
                    callback=lambda s, e: None
                )

    def _on_flag_clicked(self, item_id: str, flagged: bool):
        """Handle flag icon click from delegate."""
        if not self._current_account_id:
            return

        self._message_model.update_message(item_id, is_flagged=flagged)
        self.sync_manager.set_flag(
            self._current_account_id, item_id, flagged,
            callback=lambda s, e: None
        )

    def _move_to_folder(self, folder_id: str):
        """Move selected messages to folder."""
        if not self._current_account_id:
            return

        messages = [index.data(Qt.ItemDataRole.DisplayRole) for index in self._message_list.selectedIndexes()]
        self._move_messages([msg.item_id for msg in messages if msg], folder_id)

    def _move_messages(self, item_ids: list, folder_id: str):
        """Move messages of the open folder to another one."""
        batch = self.start_move(self._current_account_id, self._current_folder_id, len(item_ids), folder_id)

        def on_moved(success, error, item_id):
            self._on_message_moved(success, error, item_id)
            batch.finish_one()

        for item_id in item_ids:
            self.sync_manager.move_message(
                self._current_account_id, item_id, folder_id,
                callback=lambda s, e, iid=item_id: on_moved(s, e, iid), on_new_id=batch.add
            )

    def start_move(self, account_id: int, source_id: str, count: int, target_id: str = "") -> MoveBatch:
        """Prepare to undo moving messages out of a folder. Without a target, they are deleted."""
        folders = {f['folder_id']: f for f in self.db.get_folders(account_id)}
        target = "" if folders.get(target_id, {}).get('folder_type') == 'trash' else target_id

        def on_done(new_ids):
            if not new_ids or not source_id or folders.get(source_id, {}).get('folder_type') == 'trash' and not target:
                return
            self._last_move = (account_id, source_id, new_ids)
            text = "Message" if len(new_ids) == 1 else f"{len(new_ids)} messages"
            name = folders.get(target, {}).get('name')
            text += f" moved to {name}" if name else " moved" if target else " deleted"
            self._undo_bar.offer(text, self._undo_move, self.UNDO_SECONDS)

        return MoveBatch(count, on_done)

    def _undo_move(self):
        """Move the messages back that were deleted or moved last."""
        if not self._last_move:
            self._statusbar.showMessage("Nothing to undo")
            return
        account_id, folder_id, item_ids = self._last_move
        self._last_move = None
        self._undo_bar.hide()
        errors = []

        def on_done(new_ids):
            count = len(item_ids) - len(errors)
            self._statusbar.showMessage(f"Moved back {count} message{'' if count == 1 else 's'}"
                                        + (f". Failed: {errors[0]}" if errors else ""))
            if (self._current_account_id, self._current_folder_id) == (account_id, folder_id):
                if new_ids and not self._compose_widget:
                    self._waiting_message_id = new_ids[0]
                self._full_check_mail()  # They can be old
            self._update_unread_badge()

        batch = MoveBatch(len(item_ids), on_done)

        def on_moved(success, error):
            if not success:
                errors.append(error)
            batch.finish_one()

        self._statusbar.showMessage("Moving back...")
        for item_id in item_ids:
            self.sync_manager.move_message(account_id, item_id, folder_id, callback=on_moved, on_new_id=batch.add)

    def _on_message_moved(self, success: bool, error: str, item_id: str):
        """Handle message moved."""
        if success:
            self._message_model.remove_message(item_id)
            self._show_message_count()
            self._message_list.setFocus()
        else:
            self._statusbar.showMessage(f"Move failed: {error}")

    def _on_messages_dropped(self, item_ids: list, account_id: int, folder_id: str):
        """Handle messages dropped on a folder (drag and drop)."""
        if not item_ids or account_id != self._current_account_id or folder_id == self._current_folder_id:
            return

        # Show status
        count = len(item_ids)
        self._statusbar.showMessage(f"Moving {count} message{'s' if count > 1 else ''}...")

        self._move_messages(item_ids, folder_id)

    # ==================== Compose (Inline) ====================

    def _show_compose(self, reply_to=None, forward=None, initial_to=None, draft=None, prefill=None, restored=None):
        """Show the compose widget inline, replacing the preview pane."""
        from mailbench.views.compose import ComposeWidget

        # Remove old compose widget if it exists
        if self._compose_widget:
            if not self._compose_widget.confirm_discard():
                self._preview_stack.setCurrentWidget(self._compose_widget)
                return
            self._preview_stack.removeWidget(self._compose_widget)
            self._compose_widget.deleteLater()
            self._compose_widget = None

        # Get signature from Kerio server (cached on connect)
        account_id = self._current_account_id or next(iter(self.connected_accounts), None)
        signature = self._signatures.get(account_id, "") if account_id else ""

        # Create new compose widget
        self._compose_widget = ComposeWidget(
            self, self.db, self.sync_manager, account_id,
            reply_to=reply_to, forward=forward, draft=draft, signature=signature, prefill=prefill,
            outbox=self._outbox, restored=restored,
            font_size=self.font_size, zoom=self._preview_zoom,
            default_attach_dir=self._get_default_downloads_dir()
        )
        self._compose_widget.message_sent.connect(self._on_compose_done)
        self._compose_widget.compose_cancelled.connect(self._on_compose_done)

        # Set address book for autocomplete
        if self._address_book:
            self._compose_widget.set_address_book(self._address_book)

        # Set initial recipient if provided
        if initial_to:
            self._compose_widget.set_initial_recipient(initial_to)

        # Add to stack and switch to it
        self._preview_stack.addWidget(self._compose_widget)
        self._preview_stack.setCurrentWidget(self._compose_widget)

        # Focus the appropriate field after widget is shown
        QTimer.singleShot(0, self._compose_widget.focus_first_empty if prefill or restored
                          else self._compose_widget.focus_to_field)

    def _reopen_message(self, message: dict, error: Optional[str]):
        """Continue writing a message that was not sent, because of the user or an error."""
        if self._compose_widget:
            window = ComposeWindow(self, message)
            self._message_windows.append(window)
            window.show()
        else:
            if self._current_module != 'mail':
                self._module_switcher.set_module('mail')
                self._on_module_selected('mail')
            self._show_compose(restored=message)
        if error is not None:
            from mailbench.views.compose import show_send_error
            show_send_error(self, error, message['editor'].get('maybe_sent', False))

    def listen_for_mailto(self):
        """Open the mailto links and files that come while Mailbench is running."""
        self._mailto_listener.start()

    def open_request(self, url: str, files: list):
        """Write a message with the contents of a mailto link and with files, once connected."""
        self._pending_request = (url, files)
        if self.isMinimized():
            self.setWindowState(self.windowState() & ~Qt.WindowState.WindowMinimized)
        self.raise_()
        self.activateWindow()
        self._open_pending_request()
        if self._pending_request:
            self._statusbar.showMessage("The new message opens once an account is connected")

    def _offer_to_be_default(self):
        """Ask to become the default mail app, unless the user is writing or doesn't want to be asked now."""
        if not self.offer_default or self._compose_widget or QApplication.activeModalWidget():
            return
        self.offer_default = False  # Once per start is enough
        today = date.today().isoformat()
        ask_after = self.db.get_setting("ask_default_after", "")  # A date, or "never"
        if ask_after == "never" or ask_after > today or not launcher.can_be_default() or launcher.is_default():
            return

        box = QMessageBox(QMessageBox.Icon.Question, "Default Mail App",
                          "Use Mailbench as your default mail app?", parent=self)
        box.setInformativeText("Email links in your browser and other apps will open in Mailbench. "
                               "You can also do this later in Settings.")
        use = theme.make_primary(QPushButton("Use Mailbench"))  # Before adding it, to make room for the bold text
        box.addButton(use, QMessageBox.ButtonRole.AcceptRole)
        later = box.addButton("Ask Me Later", QMessageBox.ButtonRole.RejectRole)
        never = box.addButton("Don't Ask Again", QMessageBox.ButtonRole.DestructiveRole)
        box.setDefaultButton(use)
        box.setEscapeButton(later)

        def on_answer():
            clicked = box.clickedButton()
            if clicked is never:
                self.db.set_setting("ask_default_after", "never")
                return
            # Also after a yes, as another app can become the default later
            again = date.today() + timedelta(days=self.ASK_DEFAULT_DAYS)
            self.db.set_setting("ask_default_after", again.isoformat())
            if clicked is use:
                if launcher.make_default():
                    self._statusbar.showMessage("Mailbench is the default mail app now")
                else:
                    QMessageBox.warning(self, "Error", "Mailbench couldn't be made the default mail app. "
                                                       "Help > Show Log File has the reason.")

        box.finished.connect(on_answer)
        box.finished.connect(box.deleteLater)
        box.open()

    def _open_pending_request(self):
        # The signature is part of the message, so wait for it
        if not self._pending_request or not self.connected_accounts & self._signatures_loaded:
            return
        url, files = self._pending_request
        self._pending_request = None
        prefill = parse_mailto(url or "mailto:")
        if not needs_confirmation(prefill) or self._confirm_link_files(prefill["files"]):
            files = files + prefill["files"]
        if self._current_module != 'mail':
            self._module_switcher.set_module('mail')
            self._on_module_selected('mail')
        previous = self._compose_widget
        self._show_compose(prefill=prefill)
        if files and self._compose_widget is not previous:  # Otherwise the user kept the previous message
            self._compose_widget.attach_files(files)

    def _confirm_link_files(self, files: list) -> bool:
        """Ask before attaching the files in a link, as it could be from a website that wants to get them."""
        button = QMessageBox.StandardButton
        return QMessageBox.question(
            self, "Attach Files", "The link you opened wants to attach these files from your computer:\n\n"
            + "\n".join(files) + "\n\nOnly attach them if you expected this. Attach them?",
            button.Yes | button.No, button.No) == button.Yes

    def _on_compose_done(self):
        """Handle compose completed (sent or cancelled)."""
        # Switch back to preview
        self._preview_stack.setCurrentWidget(self._preview_widget)

        # Clean up compose widget
        if self._compose_widget:
            self._preview_stack.removeWidget(self._compose_widget)
            self._compose_widget.deleteLater()
            self._compose_widget = None

        self._message_list.setFocus()

    def _new_message(self):
        """Create new message."""
        if self._current_module != 'mail':
            self._module_switcher.set_module('mail')
            self._on_module_selected('mail')
        self._show_compose()

    def _is_message_ready(self) -> bool:
        """Check that the selected message is fully loaded, so it can be replied to."""
        if not self._current_message_id:
            return False
        if not self._current_message_full_data:
            self._statusbar.showMessage("The message hasn't loaded yet, try again in a moment")
            return False
        return True

    def _reply(self):
        """Reply to message."""
        if not self._is_message_ready():
            return

        msg_data = self._messages_by_id.get(self._current_message_id, {})
        full_data = self._current_message_full_data

        reply_data = {
            'from_name': msg_data.get('sender_name', ''),
            'from_email': msg_data.get('sender_email', ''),
            'subject': msg_data.get('subject', ''),
            'date': msg_data.get('date_received', ''),
            'to': full_data.get('to', ''),
            'body': full_data.get('body', ''),
            'body_type': full_data.get('body_type', 'text'),
            'reply_all': False,
            'allow_remote_images': self._remote_images_allowed
        }

        self._show_compose(reply_to=reply_data)

    def _reply_all(self):
        """Reply all."""
        if not self._is_message_ready():
            return

        msg_data = self._messages_by_id.get(self._current_message_id, {})
        full_data = self._current_message_full_data

        reply_data = {
            'from_name': msg_data.get('sender_name', ''),
            'from_email': msg_data.get('sender_email', ''),
            'subject': msg_data.get('subject', ''),
            'date': msg_data.get('date_received', ''),
            'to': full_data.get('to', ''),
            'cc': full_data.get('cc', ''),
            'body': full_data.get('body', ''),
            'body_type': full_data.get('body_type', 'text'),
            'reply_all': True,
            'allow_remote_images': self._remote_images_allowed
        }

        self._show_compose(reply_to=reply_data)

    def _forward(self):
        """Forward message."""
        if not self._is_message_ready():
            return

        msg_data = self._messages_by_id.get(self._current_message_id, {})
        full_data = self._current_message_full_data

        forward_data = {
            'from_name': msg_data.get('sender_name', ''),
            'from_email': msg_data.get('sender_email', ''),
            'subject': msg_data.get('subject', ''),
            'date': msg_data.get('date_received', ''),
            'to': full_data.get('to', ''),
            'body': full_data.get('body', ''),
            'body_type': full_data.get('body_type', 'text'),
            'allow_remote_images': self._remote_images_allowed,
            'attachments': full_data.get('attachments', [])
        }

        self._show_compose(forward=forward_data)

    def _delete_messages(self):
        """Delete selected messages."""
        selection = self._message_list.selectedIndexes()
        if not selection:
            return

        count = len(selection)
        if count > 1:
            if QMessageBox.question(
                self, "Delete Messages",
                f"Delete {count} selected messages?"
            ) != QMessageBox.StandardButton.Yes:
                return

        # Remember the row to select after deletion
        next_row = selection[0].row() if count == 1 else 0

        # Collect message IDs to delete
        messages_to_delete = []
        for index in selection:
            msg: MessageData = index.data(Qt.ItemDataRole.DisplayRole)
            if msg and self._current_account_id:
                messages_to_delete.append(msg.item_id)

        if not messages_to_delete:
            return

        # Show progress dialog for multiple messages
        if count > 1:
            progress = QProgressDialog("Deleting messages...", "Cancel", 0, count, self)
            progress.setWindowTitle("Delete")
            progress.setWindowModality(Qt.WindowModality.WindowModal)
            progress.setMinimumDuration(0)
            progress.setValue(0)
        else:
            progress = None

        deleted_count = [0]  # Use list to allow modification in nested function
        cancelled = [False]

        def on_deleted(success, error, item_id):
            if cancelled[0]:
                return

            if progress and progress.wasCanceled():
                cancelled[0] = True
                if progress:
                    progress.close()
                self._message_list.setFocus()
                return

            deleted_count[0] += 1

            if success:
                self._message_model.remove_message(item_id)
                if item_id in self._messages_by_id:
                    del self._messages_by_id[item_id]

            if progress:
                progress.setValue(deleted_count[0])

            # All done?
            if deleted_count[0] >= count:
                if progress:
                    progress.close()

                # Select next message
                row_count = self._message_model.rowCount()
                if row_count > 0:
                    new_row = min(max(0, next_row), row_count - 1)
                    new_index = self._message_model.index(new_row)
                    self._message_list.setCurrentIndex(new_index)
                    self._on_message_clicked(new_index)
                else:
                    self._current_message_id = None
                    self._clear_preview()

                self._show_message_count()
                self._message_list.setFocus()

        batch = self.start_move(self._current_account_id, self._current_folder_id, len(messages_to_delete))

        answers, errors = [], []

        def on_answer(success, error, item_id):
            on_deleted(success, error, item_id)
            batch.finish_one()
            answers.append(item_id)
            if not success:
                errors.append(error)
            if errors and len(answers) == len(messages_to_delete):
                if len(answers) == 1:
                    self._statusbar.showMessage(f"Delete failed: {errors[0]}")
                else:
                    self._statusbar.showMessage(f"{len(errors)} of {len(answers)} messages not deleted")
                    QMessageBox.warning(self, "Delete Messages", f"{len(errors)} of {len(answers)} messages could "
                                        f"not be deleted:\n\n" + "\n".join(dict.fromkeys(errors)))

        # Start deletions
        for item_id in messages_to_delete:
            self.sync_manager.delete_message(
                self._current_account_id,
                item_id,
                callback=lambda s, e, iid=item_id: on_answer(s, e, iid),
                on_new_id=batch.add
            )

    def _on_message_deleted(self, success: bool, error: str, item_id: str, select_row: int = -1):
        """Handle message deletion."""
        if success:
            # Get current selection before removing
            current_index = self._message_list.currentIndex()
            current_row = current_index.row() if current_index.isValid() else select_row

            self._message_model.remove_message(item_id)

            # Always select next available message
            row_count = self._message_model.rowCount()
            if row_count > 0:
                # Use the row we were at, clamped to valid range
                target_row = current_row if current_row >= 0 else select_row
                new_row = min(max(0, target_row), row_count - 1)
                new_index = self._message_model.index(new_row)
                self._message_list.setCurrentIndex(new_index)
                self._on_message_clicked(new_index)
            else:
                # No messages left, clear preview
                self._current_message_id = None
                self._preview_header.clear()
                self._images_banner.hide()
                if self._use_webengine:
                    self._preview_body.setHtml("<html><body></body></html>")
                else:
                    self._preview_body.clear()
            self._message_list.setFocus()
        else:
            self._statusbar.showMessage(f"Delete failed: {error}")

    def _check_mail(self):
        """Refresh current folder and folders list (full refresh, clears preview)."""
        if self._current_account_id and self._current_folder_id:
            # Sync folders first to catch any deleted/added folders
            self._load_folders(self._current_account_id)
            # Then refresh messages
            self._load_messages(self._current_account_id, self._current_folder_id)

    def _auto_check_mail(self):
        """Auto-refresh: update message list without disrupting current view."""
        if not self._current_account_id or not self._current_folder_id:
            return
        if self._current_account_id not in self.connected_accounts:
            return

        if self._headings_day != date.today():  # "Today" is now "Yesterday"
            self._headings_day = date.today()
            self._message_list.scheduleDelayedItemsLayout()

        # Periodic folder sync (every 30 refreshes = 5 minutes)
        self._refresh_count += 1
        if self._refresh_count >= 30:
            self._refresh_count = 0
            self._load_folders(self._current_account_id)
            self._full_sync_due = True

        self._refresh_messages()
        self._update_unread_badge()

    # ==================== Unread Mail Badge ====================

    def is_showing_folder(self, account_id: int, folder_id: str) -> bool:
        """Check if the user is looking at a folder right now."""
        return (self.isActiveWindow() and self._current_module == 'mail'
                and (self._current_account_id, self._current_folder_id) == (account_id, folder_id))

    def _open_new_message(self, account_id: int, folder_id: str, item_id: str):
        """Show the message of a popup, or the one that the user is writing, if any."""
        if not self._compose_widget:
            for window in self._message_windows:
                if window._compose_widget and window.isVisible():
                    if window.isMinimized():
                        window.showNormal()
                    window.raise_()
                    window.activateWindow()
                    return
        if self._current_module != 'mail':
            self._module_switcher.set_module('mail')
            self._on_module_selected('mail')
        if self._compose_widget:
            return
        self._open_folder(account_id, folder_id)
        self._waiting_message_id = item_id
        if not self._select_waiting_message():
            self._refresh_messages()  # Does nothing while the folder loads, which also selects it

    def _select_waiting_message(self) -> bool:
        """Select the message that a popup was clicked for. Returns False if it isn't in the list (yet)."""
        item_id = self._waiting_message_id
        if not item_id or not self._message_model.get_message(item_id):
            return False
        self._waiting_message_id = None
        for attempt in range(2):
            for row in range(self._message_model.rowCount()):
                if self._message_model.get_message_at(row).item_id == item_id:
                    index = self._message_model.index(row)
                    self._message_list.setCurrentIndex(index)
                    self._on_message_clicked(index)
                    self._message_list.scrollTo(index)
                    self._message_list.setFocus()
                    return True
            self._clear_search()  # It hides the message
        return False

    def _open_folder(self, account_id: int, folder_id: str):
        """Show a mail folder, as if the user clicked on it."""
        if self._current_module != 'mail':
            self._module_switcher.set_module('mail')
            self._on_module_selected('mail')
        if (self._current_account_id, self._current_folder_id) != (account_id, folder_id):
            self._folder_panel.select_folder(account_id, folder_id)
            self._load_messages(account_id, folder_id)

    def _get_inbox_id(self, account_id: int) -> Optional[str]:
        """Get an account's inbox. Kept, as the folder table is empty during a sync."""
        if account_id not in self._inbox_ids:
            for folder in self.db.get_folders(account_id):
                if folder['folder_type'] == 'inbox':
                    self._inbox_ids[account_id] = folder['folder_id']
        return self._inbox_ids.get(account_id)

    def _update_unread_badge(self, *_):
        """Show how many messages are unread, in each folder and on the mail icon for the inbox."""
        account_id = self._current_account_id
        self._unread_check += 1
        check = self._unread_check
        inbox_id = self._get_inbox_id(account_id)
        if not inbox_id or account_id not in self.connected_accounts:
            return

        def on_counted(success, error=None, count=0, folder_counts=None, folders=None):
            if success and check == self._unread_check:
                self._popups.check(account_id, folders or [])
                self._module_switcher.set_badge('mail', count)
                for folder_id, unread in (folder_counts or {}).items():
                    self._folder_panel.update_unread_count(account_id, folder_id, unread)

        # Messages from blocked senders go to Junk
        is_blocked = (lambda sender: self.blocklist_manager.is_blocked(sender)[0]) if self._junk_folder_id else None
        self.sync_manager.count_unread(account_id, inbox_id, is_blocked, on_counted)

    def _full_check_mail(self):
        """Check the whole current folder for changes."""
        self._full_sync_due = True
        self._refresh_messages()

    def _refresh_messages(self, announce: bool = False):
        """Update the message list from the server without disrupting the view.

        Checks only the newest messages unless a full check is due.
        """
        account_id = self._current_account_id
        folder_id = self._current_folder_id
        if not account_id or not folder_id or account_id not in self.connected_accounts:
            return
        if self._messages_loading:
            # Changes may affect pages that are already loaded
            if announce:
                self._full_sync_due = True
            return

        full = self._full_sync_due
        load_token = self.sync_manager.message_load_token

        def on_synced(success, error=None, messages_data=None, total_items=0):
            if load_token != self.sync_manager.message_load_token:
                return  # Folder was switched or reloaded meanwhile
            if not success or messages_data is None:
                self._sync_failed = True
                self._statusbar.showMessage(f"Can't check for new mail: {error}")
                return
            recovered = self._sync_failed
            self._sync_failed = False
            if not messages_data and total_items:
                return  # Inconsistent response, don't clear the list

            count = len(messages_data)
            complete = full or (count < self.sync_manager.FIRST_PAGE_SIZE and count >= total_items)
            if complete:
                self._full_sync_due = False

            messages, blocked = self._split_blocked_messages(messages_data)
            self._move_blocked_messages(blocked, account_id)

            # Suppress auto-read during background sync
            self._suppress_auto_read = True
            new_ids = {msg['item_id'] for msg in messages if not self._message_model.get_message(msg['item_id'])}
            try:
                _, removed_ids = self._message_model.sync_incrementally(messages, complete)

                if complete:
                    self._messages_by_id.clear()
                for item_id in removed_ids:
                    self._messages_by_id.pop(item_id, None)
                for msg in messages:
                    self._messages_by_id[msg['item_id']] = msg

                if self._current_message_id in removed_ids:
                    # Don't let the selection slide to a message that isn't being shown
                    self._message_list.setCurrentIndex(QModelIndex())
                    self._message_list.clearSelection()
                elif (self._current_message_id in self._messages_by_id and
                      not self._message_list.currentIndex().isValid()):
                    # The list was reset, so select the shown message again
                    for row in range(self._message_model.rowCount()):
                        if self._message_model.get_message_at(row).item_id == self._current_message_id:
                            self._message_list.setCurrentIndex(self._message_model.index(row, 0))
                            break

                self._new_ids |= new_ids
                if not self._update_new_text(announce=bool(new_ids)) and (announce or recovered):
                    self._show_message_count()
            finally:
                self._suppress_auto_read = False
            self._select_waiting_message()

        self.sync_manager.sync_messages(
            account_id, folder_id,
            limit=-1 if full else self.sync_manager.FIRST_PAGE_SIZE,
            callback=on_synced
        )

    def _add_account(self):
        """Add new account."""
        from mailbench.dialogs.dialogs import AccountDialog
        dialog = AccountDialog(self, self.db, self.kerio_pool, app=self)
        dialog.exec()
        self._refresh_accounts()
        self._message_list.setFocus()

    def _manage_accounts(self):
        """Manage accounts."""
        from mailbench.dialogs.dialogs import AccountDialog
        dialog = AccountDialog(self, self.db, self.kerio_pool, app=self)
        dialog.exec()
        self._refresh_accounts()
        self._message_list.setFocus()

    def _refresh_accounts(self):
        """Refresh account list after changes."""
        # Clear and reload
        self._folder_panel.clear_all()
        self._load_accounts()

    def _show_settings(self):
        """Show settings dialog."""
        from mailbench.dialogs.dialogs import SettingsDialog
        dialog = SettingsDialog(self, self.db, self)
        dialog.exec()
        self._popups.apply_setting()  # Also when cancelled, after a test
        self._message_list.setFocus()

    def _show_about(self):
        """Show about dialog."""
        QMessageBox.about(
            self, "About Mailbench",
            f"Mailbench v{__version__}\n\nA Python email client for Kerio Connect.\n\n"
            f"Built with PySide6 (Qt6)"
        )

    def _check_for_updates(self):
        """Check for updates in the background, and offer a new version with a button."""
        from mailbench.version import get_pypi_version, is_newer_version

        def do_check():
            latest = get_pypi_version()
            self.after(0, lambda: on_checked(latest))

        def on_checked(latest):
            upgraded = self._upgrade_result and self._upgrade_result[0]
            upgrading = self._update_btn and not self._update_btn.isEnabled()
            if upgraded or upgrading or not latest:
                return
            if is_newer_version(latest, self._available_version or __version__):
                self._available_version = latest
                self._show_update_button()

        threading.Thread(target=do_check, daemon=True).start()

    def check_for_updates_now(self, parent=None):
        """Check for updates because the user asked for it, and always tell the result."""
        parent = parent or self
        if self._upgrade_result and self._upgrade_result[0]:
            QMessageBox.information(parent, "Updates", "Mailbench has been upgraded. Restart it to use the new version.")
            return
        if self._update_btn and not self._update_btn.isEnabled():
            QMessageBox.information(parent, "Updates", "Mailbench is being upgraded right now.")
            return
        if self._checking_updates:
            return
        self._checking_updates = True
        self._statusbar.showMessage("Checking for updates...")

        from mailbench.version import get_pypi_version, is_newer_version

        def do_check():
            latest = get_pypi_version()
            self.after(0, lambda: on_checked(latest))

        def on_checked(latest):
            self._checking_updates = False
            if self._statusbar.currentMessage() == "Checking for updates...":
                self._statusbar.clearMessage()
            window = parent if isValid(parent) and parent.isVisible() else self  # Settings may be closed by now
            if not latest:
                QMessageBox.warning(window, "Updates", "Could not check for updates. Check the internet connection "
                                    "and try again.")
            elif is_newer_version(latest, __version__):
                self._available_version = latest
                self._show_update_button()
                self._on_upgrade_clicked(window)
            else:
                QMessageBox.information(window, "Updates", f"Mailbench is up to date (version {__version__}).")

        threading.Thread(target=do_check, daemon=True).start()

    def _show_update_button(self):
        """Show upgrade button on menu bar."""
        if self._update_btn:
            self._update_btn.setText(f"⬆ Upgrade to v{self._available_version}")
            return

        self._update_btn = QPushButton(f"⬆ Upgrade to v{self._available_version}")
        self._update_btn.setStyleSheet("""
            QPushButton {
                background-color: #28a745;
                color: white;
                border: none;
                padding: 4px 12px;
                border-radius: 4px;
                font-weight: bold;
            }
            QPushButton:hover {
                background-color: #218838;
            }
            QPushButton:pressed {
                background-color: #1e7e34;
            }
        """)
        self._update_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self._update_btn.clicked.connect(lambda: self._on_upgrade_clicked())

        # Add to menu bar corner
        self.menuBar().setCornerWidget(self._update_btn, Qt.Corner.TopRightCorner)
        self._update_btn.show()
        self.menuBar().update()

    def _on_upgrade_clicked(self, parent=None):
        """Ask whether to upgrade."""
        result = QMessageBox.question(
            parent or self, "Upgrade Mailbench",
            f"Upgrade to Mailbench v{self._available_version}?\n\n"
            f"The application will restart after upgrading.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        if result == QMessageBox.StandardButton.Yes:
            self._run_upgrade()

    def _run_upgrade(self):
        """Run pipx upgrade in background."""
        self._upgrade_result = None

        # Update button to show progress
        if self._update_btn:
            self._update_btn.setText("⏳ Upgrading...")
            self._update_btn.setEnabled(False)
            self._update_btn.setStyleSheet("""
                QPushButton {
                    background-color: #6c757d;
                    color: white;
                    border: none;
                    padding: 4px 12px;
                    border-radius: 4px;
                    font-weight: bold;
                }
            """)

        def do_upgrade():
            try:
                result = subprocess.run(
                    # Eager, to also get security fixes of the browser engine
                    ["pipx", "upgrade", "--pip-args=--no-cache-dir --upgrade-strategy=eager", "mailbench"],
                    capture_output=True, text=True,
                    stdin=subprocess.DEVNULL, timeout=600)
                if result.returncode == 0:
                    self._upgrade_result = (True, "Mailbench has been upgraded.")
                else:
                    error = result.stderr or result.stdout or "Unknown error"
                    self._upgrade_result = (False, f"Failed to upgrade:\n{error}")
            except subprocess.TimeoutExpired:
                self._upgrade_result = (False, "Upgrade timed out. Please upgrade manually:\n\npipx upgrade mailbench")
            except FileNotFoundError:
                self._upgrade_result = (False, "pipx not found. Please upgrade manually:\n\npipx upgrade mailbench")
            except Exception as e:
                self._upgrade_result = (False, f"Failed to upgrade:\n{e}")

        def poll_result():
            result = self._upgrade_result
            if result is None:
                QTimer.singleShot(500, poll_result)
                return
            success, message = result
            self._statusbar.showMessage("Upgrade complete" if success else "Upgrade failed", 3000)
            if success:
                # Hide the update button
                if self._update_btn:
                    self._update_btn.hide()
                result = QMessageBox.question(
                    self, "Upgrade Complete",
                    "Mailbench has been upgraded.\n\nWould you like to restart now?",
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
                if result == QMessageBox.StandardButton.Yes:
                    self._restart_app()
            else:
                # Re-enable button on failure
                if self._update_btn:
                    self._update_btn.setText(f"⬆ Upgrade to v{self._available_version}")
                    self._update_btn.setEnabled(True)
                    self._update_btn.setStyleSheet("""
                        QPushButton {
                            background-color: #28a745;
                            color: white;
                            border: none;
                            padding: 4px 12px;
                            border-radius: 4px;
                            font-weight: bold;
                        }
                        QPushButton:hover {
                            background-color: #218838;
                        }
                    """)
                QMessageBox.warning(self, "Upgrade Failed", message)

        self._statusbar.showMessage("Upgrading Mailbench...")
        thread = threading.Thread(target=do_upgrade, daemon=True)
        thread.start()
        QTimer.singleShot(2000, poll_result)

    def _restart_app(self):
        """Restart the application."""
        if not self._confirm_close():
            return

        self._save_geometry()
        self._mailto_listener.stop()  # So the new process can listen

        # Start new process before closing
        if sys.argv[0].endswith('mailbench') or 'mailbench' in sys.argv[0]:
            subprocess.Popen([sys.argv[0]])
        else:
            subprocess.Popen([sys.executable, '-m', 'mailbench'])

        self.close()
        os._exit(0)

    # ==================== Blocklist ====================

    def _show_block_zones(self):
        """Show block drop zones when dragging starts."""
        self._block_frame.show()

    def _hide_block_zones(self):
        """Hide block drop zones when dragging ends."""
        self._block_frame.hide()

    def _on_block_drop(self, item_id: str, is_domain: bool):
        """Handle drop on block zone."""
        # Look up the sender email from the message
        msg_data = self._messages_by_id.get(item_id)
        if not msg_data:
            return

        sender_email = msg_data.get('sender_email', '')
        if not sender_email:
            return

        if is_domain and '@' in sender_email:
            value = sender_email.split('@')[1]
        else:
            value = sender_email

        self._block_sender(value, is_domain)

    def _block_sender(self, value: str, is_domain: bool):
        """Block a sender email or domain."""
        if not self._current_account_id:
            return

        type_label = "domain" if is_domain else "email"

        # Show progress dialog
        progress = QProgressDialog(f"Blocking {type_label}: {value}...", None, 0, 0, self)
        progress.setWindowTitle("Blocking Sender")
        progress.setWindowModality(Qt.WindowModality.WindowModal)
        progress.setMinimumDuration(0)
        progress.setValue(0)
        progress.show()
        QApplication.processEvents()

        def on_blocked(success, error):
            if success:
                self._statusbar.showMessage(f"Blocked {type_label}: {value}", 3000)
                # Scan current folder for matches (pass progress dialog)
                self._scan_folder_for_blocked(progress, value, is_domain)
            else:
                progress.close()
                self._statusbar.showMessage(f"Failed to block {type_label}: {error}", 5000)

        if is_domain:
            self.blocklist_manager.add_domain(value, on_blocked)
        else:
            self.blocklist_manager.add_email(value, on_blocked)

    def _scan_folder_for_blocked(self, progress=None, blocked_value=None, is_domain=False):
        """Scan current folder and move blocked messages to Junk."""
        if not self._current_account_id or not self._current_folder_id:
            if progress:
                progress.close()
            return
        if not self._junk_folder_id:
            if progress:
                progress.close()
            return

        # Check each message in current view
        messages_to_move = []
        for item_id, msg_data in self._messages_by_id.items():
            sender_email = msg_data.get('sender_email', '')
            is_blocked, match_type = self.blocklist_manager.is_blocked(sender_email)
            if is_blocked:
                messages_to_move.append((item_id, sender_email, match_type))

        if not messages_to_move:
            if progress:
                progress.close()
            return

        # Update progress dialog for moving messages
        if progress:
            type_label = "domain" if is_domain else "email"
            progress.setLabelText(f"Moving {len(messages_to_move)} message(s) from {blocked_value} to Junk...")
            progress.setMaximum(len(messages_to_move))
            progress.setValue(0)
            QApplication.processEvents()

        # Track completion
        self._block_move_completed = 0
        self._block_move_total = len(messages_to_move)
        self._block_move_progress = progress

        # Move messages to Junk folder
        for item_id, sender_email, match_type in messages_to_move:
            def on_moved(success, error, iid=item_id, email=sender_email, mtype=match_type):
                if success:
                    # Increment blocked count
                    if mtype == 'domain' and '@' in email:
                        self.blocklist_manager.increment_blocked(email.split('@')[1], True)
                    else:
                        self.blocklist_manager.increment_blocked(email, False)

                # Update progress
                self._block_move_completed += 1
                if self._block_move_progress:
                    self._block_move_progress.setValue(self._block_move_completed)
                    QApplication.processEvents()

                # Check if all done
                if self._block_move_completed >= self._block_move_total:
                    if self._block_move_progress:
                        self._block_move_progress.close()
                        self._block_move_progress = None
                    # Refresh folder view
                    self._on_folder_selected(self._current_account_id, self._current_folder_id)

            self.sync_manager.move_message(
                self._current_account_id, item_id,
                self._junk_folder_id, on_moved
            )

        self._statusbar.showMessage(f"Moving {len(messages_to_move)} blocked message(s) to Junk...", 3000)

    def _show_blocklist_dialog(self):
        """Show the blocked senders management dialog."""
        from mailbench.dialogs.blocklist_dialog import BlocklistDialog
        dialog = BlocklistDialog(self.blocklist_manager, self)
        dialog.exec()
        self._message_list.setFocus()

    def _initialize_blocklist(self, account_id: int):
        """Initialize blocklist for an account after connecting."""
        def on_blocklist_init(success, error):
            if success:
                # Start periodic sync
                self.blocklist_manager.start_periodic_sync()
                # Get the Junk folder for blocked messages
                self.sync_manager.get_junk_folder(
                    account_id, self._on_junk_folder_ready
                )
            else:
                log.warning(f"Blocklist init failed: {error}")

        # Get user's email to add their domain to allowed list
        account = self.db.get_account(account_id)
        user_email = account.get('email') if account else None
        self.blocklist_manager.initialize(account_id, user_email, on_blocklist_init)

    def _on_junk_folder_ready(self, success, error, folder_id):
        """Called when Junk folder is ready."""
        if success and folder_id:
            self._junk_folder_id = folder_id

    def _split_blocked_messages(self, messages: list) -> tuple[list, list]:
        """Split the current folder's messages into (allowed, blocked) by sender."""
        # Blocked messages belong in Junk, so show them there
        if not self._junk_folder_id or self._current_folder_id == self._junk_folder_id:
            return messages, []

        allowed = []
        blocked = []
        for msg in messages:
            is_blocked, _ = self.blocklist_manager.is_blocked(msg.get('sender_email', ''))
            (blocked if is_blocked else allowed).append(msg)

        return allowed, blocked

    def _move_blocked_messages(self, messages: list, account_id: int):
        """Move blocked messages to the Junk folder, once each."""
        for msg in messages:
            item_id = msg.get('item_id')
            if not item_id or item_id in self._blocked_move_ids:
                continue
            self._blocked_move_ids.add(item_id)
            self.sync_manager.move_message(account_id, item_id, self._junk_folder_id)

            # Increment blocked count
            sender_email = msg.get('sender_email', '')
            _, match_type = self.blocklist_manager.is_blocked(sender_email)
            if match_type == 'domain' and '@' in sender_email:
                self.blocklist_manager.increment_blocked(sender_email.split('@')[1], True)
            else:
                self.blocklist_manager.increment_blocked(sender_email, False)

    def _confirm_close(self) -> bool:
        """Ask before losing unsent messages in any window. Returns True if closing is fine."""
        widgets = [self._compose_widget] + [win._compose_widget for win in self._message_windows if win.isVisible()]
        widgets = [widget for widget in widgets if widget]
        if all(widget.confirm_discard() for widget in widgets) and self._finish_sending():
            return True
        for widget in widgets:
            widget.keep_open()
        return False

    def _finish_sending(self) -> bool:
        """Send what is in the outbox before closing. Returns False if it should stay open."""
        if not self._outbox.is_busy:
            return True
        self._statusbar.showMessage("Sending your message before closing...")
        self._finishing = True
        try:
            result = self._outbox.finish()
        finally:
            self._finishing = False
        if result is None:
            button = QMessageBox.StandardButton
            return QMessageBox.question(self, "Close", "A message is still being sent. Close anyway?",
                                        button.Yes | button.No, button.No) == button.Yes
        return result

    def closeEvent(self, event):
        """Handle window close."""
        if self._finishing or not self._confirm_close():
            event.ignore()
            return

        self._mailto_listener.stop()
        self.assistant_access.stop()

        # Save blocklist data to server before closing
        self.blocklist_manager.save_all()
        self.blocklist_manager.stop_periodic_sync()

        # Capture actual zoom from WebEngineView before closing
        if HAS_WEBENGINE and isinstance(self._preview_body, QWebEngineView):
            actual_zoom = int(self._preview_body.zoomFactor() * 100)
            if actual_zoom != self._preview_zoom:
                self._preview_zoom = actual_zoom
                self.db.set_setting("preview_zoom", str(self._preview_zoom))
        # Save geometry
        self._save_geometry()

        # Hide window and release input
        self.hide()
        self.releaseKeyboard()
        self.releaseMouse()

        self._popups.close()
        self.sync_manager.wait_for_drafts(10)
        self._opened_files.delete()

        # Stop change listeners and signal threads to stop
        for account_id in self.connected_accounts:
            self.sync_manager.stop_change_listener(account_id)
        self.sync_manager._shutdown = True
        self.kerio_pool.close_all()

        # Accept and let Qt clean up properly (may help XWayland)
        event.accept()
        QApplication.instance().quit()


def main():
    """Main entry point."""
    set_up_log()
    log.info("Mailbench %s started", __version__)
    app = QApplication(sys.argv)
    app.setApplicationName("Mailbench")
    app.setApplicationVersion(__version__)
    app.setOrganizationName("Mailbench")
    request = request_from_args(sys.argv[1:])
    if request and send_to_running(request):
        log.info("The link or files are opened by the Mailbench that is already running")
        return
    app_icon.set_up(app)

    # Enable high DPI scaling
    # app.setStyle("Fusion")  # Disabled - was breaking menu hover on some systems

    window = MailbenchWindow()
    window.show()
    threading.Thread(target=launcher.update_icon, daemon=True).start()
    window.listen_for_mailto()
    window.assistant_access.apply_setting()
    window.offer_default = True
    if request:
        window.open_request(**request)

    sys.exit(app.exec())


if __name__ == "__main__":
    main()
