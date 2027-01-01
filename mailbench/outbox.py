"""Holds a sent message for a few seconds, so that sending it can be undone."""

import time
from typing import Callable, Optional

from PySide6.QtCore import QEventLoop, QObject, QTimer

DEFAULT_SECONDS = 5


class Outbox(QObject):
    """Sends messages after a delay.

    A message is a dict with the arguments of SyncManager.send_message(), and "editor" with what the
    editor needs to continue writing it. reopen(message, error) shows it again when it is taken back,
    or with the error when it could not be sent. message["editor"]["maybe_sent"] tells if it may have
    been sent anyway.
    """

    def __init__(self, parent: QObject, sync_manager, get_setting: Callable, bar, reopen: Callable, on_status: Callable):
        super().__init__(parent)
        self._sync_manager = sync_manager
        self._get_setting = get_setting
        self._bar = bar
        self._reopen = reopen
        self._on_status = on_status
        self._held: Optional[dict] = None
        self._sending: list[dict] = []
        self._failed = False
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self.send_held)

    def get_seconds(self) -> int:
        """Get how long messages are held. 0 if they are sent right away."""
        try:
            return max(0, min(60, int(self._get_setting("undo_send_seconds", str(DEFAULT_SECONDS)))))
        except ValueError:
            return DEFAULT_SECONDS

    @property
    def is_busy(self) -> bool:
        return bool(self._held or self._sending)

    def add(self, message: dict):
        """Send a message soon. One that is still held goes out now."""
        self.send_held()
        self._held = message
        seconds = self.get_seconds()
        self._timer.start(seconds * 1000)
        self._on_status("Sending...")
        self._bar.offer("Sending your message...", self.undo, seconds)

    def undo(self):
        """Take back the message that is held."""
        message, self._held = self._held, None
        self._timer.stop()
        if message:
            self._on_status("Not sent")
            self._reopen(message, None)

    def send_held(self):
        """Send the message that is held, if any."""
        message, self._held = self._held, None
        self._timer.stop()
        if not message:
            return
        self._bar.hide()
        self._sending.append(message)

        def on_sent(success, error):
            self._sending = [m for m in self._sending if m is not message]
            if success:
                self._on_status("Message sent")
            else:
                self._failed = True
                self._on_status("Message not sent" if success is False else "The message may have been sent")
                message["editor"]["maybe_sent"] = success is None
                self._reopen(message, error)

        self._sync_manager.send_message(
            callback=on_sent, **{key: value for key, value in message.items() if key != "editor"})

    def finish(self, timeout: float = 60) -> Optional[bool]:
        """Send everything before the program ends. Returns whether it worked, or None if it takes too long."""
        self._failed = False
        self.send_held()
        end = time.monotonic() + timeout
        while self._sending and time.monotonic() < end:
            loop = QEventLoop()
            QTimer.singleShot(50, loop.quit)
            loop.exec()
        return None if self._sending else not self._failed
