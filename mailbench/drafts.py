"""Keeping an unfinished email in the Drafts folder of the server."""

import logging
import threading
from typing import Callable, Optional

log = logging.getLogger(__name__)


class Draft:
    """The saved copy of one message that is being written.

    Each save makes a new copy and then removes the previous one, so there is always one on the
    server. Works in the background, and also after the compose widget is gone.
    """

    def __init__(self, sync_manager, account_id: int, item_id: Optional[str] = None):
        self.account_id = account_id
        self.finished = False  # Sent or discarded
        self._manager = sync_manager
        self._lock = threading.Lock()  # One change at a time
        self._copies = [item_id] if item_id else []  # The last one is the current one
        self._broken = False

    def save(self, callback: Callable, **message):
        """Save the message. Takes the parts of a message like send_message(). Calls callback(success, error)."""
        def do_save():
            with self._lock:
                if self.finished:
                    return
                if self._broken:
                    raise RuntimeError("The server doesn't support it")
                item_id = self._manager.create_draft(self.account_id, **message)
                if not item_id:  # Couldn't be removed later, so don't fill the folder with copies
                    self._broken = True
                    raise RuntimeError("The server didn't say where the draft is")
                self._copies.append(item_id)
                self._remove(self._copies[:-1])

        self._manager.run_draft_job(do_save, callback)

    def discard(self):
        """Remove the saved copy. Nothing is saved after this."""
        self.finished = True
        self._manager.run_draft_job(self.finish)

    def finish(self):
        """Remove the saved copy right away, waiting for a save that is still running."""
        self.finished = True
        with self._lock:
            self._remove(list(self._copies))

    def _remove(self, item_ids: list):
        if not item_ids:
            return
        try:
            self._manager.remove_drafts(self.account_id, item_ids)
            self._copies = [item_id for item_id in self._copies if item_id not in item_ids]
        except Exception as e:  # Tried again after the next save
            log.warning("Old draft not removed: %s", e)
