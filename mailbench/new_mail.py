"""Counts the mail that arrived since the user last looked at the inbox."""

from typing import Optional

from mailbench.calendar_data import parse_datetime


def _received(message: dict) -> float:
    try:
        return parse_datetime(message.get("date_received"))[0].timestamp()
    except ValueError:
        return 0.0


class NewMailTracker:
    """Compares the inbox's newest messages with those that were there at the last look."""

    def __init__(self):
        self.count = 0
        self._messages: list[dict] = []
        self._seen_ids: set[str] = set()
        self._seen_until: Optional[float] = None  # None until the inbox was loaded once

    def update(self, messages: list[dict], is_visible: bool):
        """Process the newest messages of the inbox."""
        self._messages = messages
        if is_visible or self._seen_until is None:
            self.mark_seen()
            return
        # The date keeps out older messages, which move up when newer ones are deleted
        self.count = sum(1 for m in messages if not m.get("is_read") and m["item_id"] not in self._seen_ids
                         and _received(m) >= self._seen_until)

    def mark_seen(self):
        """Remember that the user looked at the inbox."""
        self.count = 0
        if self._messages or self._seen_until is None:
            self._seen_ids = {m["item_id"] for m in self._messages}
            self._seen_until = max([self._seen_until or 0.0, *map(_received, self._messages)])
