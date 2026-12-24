"""Desktop popups for new mail."""

import logging
import sys
from datetime import datetime, timedelta, timezone
from typing import Callable, Optional

from PySide6.QtWidgets import QApplication, QSystemTrayIcon

from mailbench.desktop_popups import DesktopPopups
from mailbench.icons import get_icon

log = logging.getLogger(__name__)

_OTHER_TYPES = ("FContact", "FCalendar", "FTask", "FNote")
_NO_NEW_MAIL = ("sent", "drafts", "trash", "junk", "outbox", "quarantine")
SETTING = "popups"  # off, inbox or all


def _parse_date(text: str) -> Optional[datetime]:
    """Parse a date like 20260131T235900-0600."""
    try:
        return datetime.strptime(text, "%Y%m%dT%H%M%S%z")
    except (TypeError, ValueError):
        return None


class NewMailPopups:
    """Notices new mail in the folders of an account and shows a popup for it."""

    def __init__(self, window, sync_manager, get_setting: Callable, is_blocked: Callable, open_message: Callable):
        self._window = window
        self._sync_manager = sync_manager
        self._get_setting = get_setting
        self._is_blocked = is_blocked
        self._open_message = open_message  # Gets account_id, folder_id, item_id
        self._counts: dict = {}  # (account_id, folder_id) -> (unread, all)
        self._known: set = set()  # Messages that had a popup
        self._since = datetime.now(timezone.utc)
        self._on = False
        self._desktop: Optional[DesktopPopups] = None
        self._tray: Optional[QSystemTrayIcon] = None  # Used where the above isn't possible
        self._clicked = None  # What a click on the last popup opens
        self.apply_setting()

    @property
    def mode(self) -> str:
        return self._get_setting(SETTING, "off")

    def apply_setting(self):
        """Start or stop, depending on the setting."""
        if self.mode == "off":
            self.close()
        elif not self._on:
            self._on = True
            self._since = datetime.now(timezone.utc)  # Not for what came while they were off
            self._connect()

    def _connect(self):
        """Get ready to show popups."""
        if self._desktop or self._tray:
            return
        if sys.platform.startswith("linux"):
            try:
                self._desktop = DesktopPopups(self._window)
                self._desktop.clicked.connect(self._on_clicked)
                return
            except Exception as e:
                log.warning("No notification service: %s", e)
        self._tray = QSystemTrayIcon(get_icon("module_mail"), self._window)
        self._tray.setToolTip("Mailbench")
        self._tray.messageClicked.connect(lambda: self._on_clicked(self._clicked))
        self._tray.activated.connect(lambda reason: self._raise_window())
        self._tray.show()

    def close(self):
        self._on = False
        if self._desktop:
            self._desktop.close()
            self._desktop.deleteLater()
            self._desktop = None
        if self._tray:
            self._tray.hide()
            self._tray.deleteLater()
            self._tray = None

    def check(self, account_id: int, folders: list):
        """Look for new mail, given the server's current list of folders."""
        for folder in folders:
            unread, total = folder.get("messageUnread"), folder.get("messageCount")
            kind = self._sync_manager.get_folder_type(folder)
            if unread is None or folder.get("type") in _OTHER_TYPES or kind in _NO_NEW_MAIL:
                continue
            key = (account_id, folder["id"])
            before = self._counts.get(key)
            self._counts[key] = (unread, total)
            if before in (None, (unread, total)) or not unread:
                continue
            if self.mode == "all" or (self.mode == "inbox" and kind == "inbox"):
                self._sync_manager.fetch_newest(
                    account_id, folder["id"],
                    lambda success, error, messages=None, folder=folder, kind=kind:
                        self._on_messages(account_id, folder, kind, messages or []))

    def _on_messages(self, account_id: int, folder: dict, kind: str, messages: list):
        if self.mode == "off":
            return
        new = []
        for message in messages:
            received = _parse_date(message["date_received"])
            # Not the ID, which changes when a message is moved
            key = (message["sender_email"], message["subject"], message["date_received"])
            # Some tolerance, as the clocks may differ
            if (message["is_read"] or key in self._known or not received
                    or received < self._since - timedelta(minutes=2) or self._is_blocked(message["sender_email"])):
                continue
            self._known.add(key)
            new.append(message)
        if not new or self._window.is_showing_folder(account_id, folder["id"]):
            return
        target = (account_id, folder["id"], new[0]["item_id"])  # The newest one
        place = "" if kind == "inbox" else f" in {folder.get('name', '')}"
        if len(new) == 1:
            sender = new[0]["sender_name"] or new[0]["sender_email"] or "Unknown"
            self.show(f"{sender}{place}", new[0]["subject"] or "(No Subject)", target)
        else:
            senders = list(dict.fromkeys(m["sender_name"] or m["sender_email"] for m in new))
            self.show(f"{len(new)} new messages{place}", ", ".join(senders[:4]), target)

    def show(self, title: str, text: str, target=None) -> bool:
        """Show a popup. A click opens the target message. Returns False if the desktop doesn't support it."""
        self._connect()  # For a test before turning them on
        if self._desktop:
            try:
                self._desktop.show(title, text, target)
                return True
            except Exception as e:  # Like after the desktop was restarted, so connect again next time
                log.warning("Popup not shown: %s", e)
                self._desktop.close()
                self._desktop.deleteLater()
                self._desktop = None
                return False
        self._clicked = target
        supported = QSystemTrayIcon.isSystemTrayAvailable() and QSystemTrayIcon.supportsMessages()
        if supported:
            self._tray.showMessage(title, text, get_icon("module_mail"), 8000)
        else:
            log.warning("The desktop doesn't support popups")
            QApplication.alert(self._window)
        return supported

    def _raise_window(self):
        if self._window.isMinimized():
            self._window.showNormal()
        self._window.show()
        self._window.raise_()
        self._window.activateWindow()

    def _on_clicked(self, target):
        self._raise_window()
        if target:
            self._open_message(*target)
