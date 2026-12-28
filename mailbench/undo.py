"""Collects the messages of one move or deletion, so that it can be undone."""

from typing import Callable


class MoveBatch:
    """Counts the answers for messages that are being moved. Calls on_done(new_ids) after the last one."""

    def __init__(self, count: int, on_done: Callable):
        self._left = count
        self._on_done = on_done
        self._new_ids: list[str] = []

    def add(self, new_id: str):
        """Remember a moved message by the ID it has now."""
        self._new_ids.append(new_id)

    def finish_one(self):
        """Count a message that was moved, or could not be."""
        self._left -= 1
        if self._left == 0:
            self._on_done(self._new_ids)
