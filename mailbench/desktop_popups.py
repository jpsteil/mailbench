"""Popups from the notification service of Linux desktops, which also work without a system tray."""

import html
import logging
import threading

from PySide6.QtCore import QObject, Signal

log = logging.getLogger(__name__)

_NAME = "org.freedesktop.Notifications"
_PATH = "/org/freedesktop/Notifications"
_TIMEOUT = 2


class DesktopPopups(QObject):
    """Shows popups and tells when one is clicked. Raises an exception if there is no such service."""

    clicked = Signal(object)  # The target given to show()

    def __init__(self, parent=None):
        super().__init__(parent)
        from jeepney import DBusAddress, HeaderFields, MatchRule, message_bus, new_method_call
        from jeepney.io.threading import DBusRouter, open_dbus_connection

        self._new_call = new_method_call
        self._address = DBusAddress(_PATH, bus_name=_NAME, interface=_NAME)
        self._member = HeaderFields.member
        self._targets = {}  # Popup ID -> target
        self._closed = False
        self._connection = open_dbus_connection("SESSION")
        self._router = DBusRouter(self._connection)
        try:
            rule = MatchRule(type="signal", interface=_NAME, path=_PATH)
            self._call(message_bus.AddMatch(rule))
            self._call(new_method_call(self._address, "GetServerInformation"))
            self._filter = self._router.filter(rule, bufsize=50)
            self._signals = self._filter.__enter__()
        except Exception:
            self.close()
            raise
        threading.Thread(target=self._listen, daemon=True).start()

    def _call(self, message) -> tuple:
        from jeepney.wrappers import unwrap_msg
        return unwrap_msg(self._router.send_and_get_reply(message, timeout=_TIMEOUT))

    def show(self, title: str, text: str, target=None):
        """Show a popup. Raises an exception if it fails."""
        # The text can have formatting, and comes from an email
        arguments = ("Mailbench", 0, "mail-unread", title, html.escape(text, quote=False), ["default", "Open"],
                     {"desktop-entry": ("s", "mailbench"), "category": ("s", "email.arrived")}, -1)
        popup_id, = self._call(self._new_call(self._address, "Notify", "susssasa{sv}i", arguments))
        self._targets[popup_id] = target

    def _listen(self):
        while True:
            message = self._signals.get()
            if message is None or self._closed:
                return
            try:
                name = message.header.fields.get(self._member)
                if name == "ActionInvoked" and message.body[0] in self._targets:
                    self.clicked.emit(self._targets[message.body[0]])
                elif name == "NotificationClosed":
                    self._targets.pop(message.body[0], None)
            except RuntimeError:  # The program is closing
                return

    def close(self):
        if self._closed:
            return
        self._closed = True
        if hasattr(self, "_signals"):
            self._signals.put(None)
        try:
            self._router.close()
            self._connection.close()
        except Exception as e:
            log.info("Closing the popup connection: %s", e)
