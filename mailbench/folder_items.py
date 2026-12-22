"""Tasks and notes: conversion to and from the Kerio API, and loading and changing them."""

from __future__ import annotations

import json
from dataclasses import dataclass
from datetime import date, datetime, time
from typing import Callable, Optional

from mailbench.calendar_data import format_datetime, parse_datetime

COMPLETED = "tsCompleted"
NOTE_COLORS = {"White": "#ffffff", "Yellow": "#fff4b0", "Pink": "#ffd9e6", "Green": "#d5f2d0",
               "Blue": "#d3e6ff"}
PRIORITY_ORDER = {"High": 0, "Normal": 1, "Low": 2}


@dataclass
class Task:
    """A task, with times in the local time zone."""
    id: str
    folder_id: str
    summary: str = ""
    description: str = ""
    status: str = "tsNotStarted"
    done: int = 0  # Percent
    priority: str = "Normal"
    start: Optional[datetime] = None
    due: Optional[datetime] = None
    completed: Optional[datetime] = None
    remind_at: Optional[datetime] = None
    repeats: bool = False
    is_private: bool = False
    is_cancelled: bool = False
    access: str = "EAccessCreator"

    @property
    def is_completed(self) -> bool:
        return self.status == COMPLETED

    @property
    def is_overdue(self) -> bool:
        return not self.is_completed and self.due is not None and self.due.date() < date.today()

    def sort_key(self) -> tuple:
        """Open tasks first, by due date and priority. Completed ones by when that was."""
        if self.is_completed:
            finished = self.completed.timestamp() if self.completed else 0
            return 1, -finished, 0, self.summary.lower()
        due = self.due.date() if self.due else date.max
        return 0, due.toordinal(), PRIORITY_ORDER.get(self.priority, 1), self.summary.lower()


@dataclass
class Note:
    """A note, with times in the local time zone."""
    id: str
    folder_id: str
    text: str = ""
    color: str = "White"
    modified: Optional[datetime] = None

    @property
    def title(self) -> str:
        """The first line that isn't empty, shortened."""
        line = next((line.strip() for line in self.text.splitlines() if line.strip()), "(Empty)")
        return line if len(line) <= 60 else line[:59] + "…"


def _parse_moment(text: Optional[str]) -> Optional[datetime]:
    """Parse an optional date into local time."""
    try:
        return parse_datetime(text)[0] if text else None
    except ValueError:
        return None


def _parse_day(text: Optional[str]) -> Optional[datetime]:
    """Parse an optional date that usually stands for a whole day.

    Those are written as midnight, and mustn't shift to another day between time zones.
    """
    try:
        local, written = parse_datetime(text) if text else (None, None)
    except ValueError:
        return None
    return written if written and written.time() == time(0) else local


def parse_task(raw: dict) -> Task:
    """Convert a Task from the API."""
    start, due = _parse_day(raw.get("start")), _parse_day(raw.get("due"))
    remind_at = None
    reminder = raw.get("reminder") or {}
    if reminder.get("isSet"):
        if reminder.get("type") == "ReminderAbsolute":
            remind_at = _parse_moment(reminder.get("date"))
        elif start or due:
            remind_at = datetime.fromtimestamp(
                (start or due).timestamp() - 60 * (reminder.get("minutesBeforeStart") or 0))
    return Task(
        id=raw.get("id", ""),
        folder_id=raw.get("folderId", ""),
        summary=raw.get("summary") or "",
        description=raw.get("description") or "",
        status=raw.get("status") or "tsNotStarted",
        done=raw.get("done") or 0,
        priority=raw.get("priority") or "Normal",
        start=start,
        due=due,
        completed=_parse_moment(raw.get("end")),
        remind_at=remind_at,
        repeats=bool((raw.get("rule") or {}).get("isSet")),
        is_private=bool(raw.get("isPrivate")),
        is_cancelled=bool(raw.get("isCancelled")),
        access=raw.get("access") or "EAccessCreator",
    )


def task_to_kerio(values: dict) -> dict:
    """Convert task fields to the API's names. Only the fields present are included."""
    names = {"folder_id": "folderId", "summary": "summary", "description": "description",
             "status": "status", "done": "done", "priority": "priority", "is_private": "isPrivate"}
    result = {names[key]: value for key, value in values.items() if key in names}
    for key in ("start", "due"):
        if key in values:
            result[key] = format_datetime(values[key]) if values[key] else ""
    if "remind_at" in values:
        moment = values["remind_at"]
        result["reminder"] = {"isSet": False} if not moment else {
            "isSet": True, "type": "ReminderAbsolute", "date": format_datetime(moment)}
    if result.get("status") == COMPLETED:
        result.pop("done", None)  # Always 100 then
    return result


def parse_note(raw: dict) -> Note:
    """Convert a Note from the API."""
    return Note(
        id=raw.get("id", ""),
        folder_id=raw.get("folderId", ""),
        text=(raw.get("text") or "").replace("\r\n", "\n"),
        color=raw.get("color") or "White",
        modified=_parse_moment(raw.get("modifyDate") or raw.get("createDate")),
    )


class FolderItemsManager:
    """Loads and changes the items of one kind on the Kerio server.

    Callbacks get (success, error) or (success, error, result).
    """

    INTERFACE = ""  # Of the API, like "Tasks"
    FOLDER_TYPE = ""

    def __init__(self, db, sync_manager):
        self.db = db
        self.sync_manager = sync_manager
        self.account_id: Optional[int] = None
        self.folders: list[dict] = []
        self._hidden: set[str] = set()
        self._load_token = 0

    def parse(self, raw: dict):
        raise NotImplementedError

    def to_kerio(self, values: dict) -> dict:
        raise NotImplementedError

    # ==================== Folders ====================

    def _hidden_key(self) -> str:
        return f"{self.INTERFACE.lower()}_hidden_{self.account_id}"

    def initialize(self, account_id: int, callback: Callable):
        """Load the folders of an account."""
        self.account_id = account_id
        self.folders = []
        self._load_token += 1  # Drop items still being loaded
        self._hidden = set(json.loads(self.db.get_setting(self._hidden_key(), "[]")))

        def on_folders(success, error, folders):
            if self.account_id != account_id:
                return
            if success:
                self.folders = folders
            callback(success, error)

        self.sync_manager.fetch_item_folders(account_id, self.FOLDER_TYPE, on_folders)

    def get_folder(self, folder_id: str) -> Optional[dict]:
        return next((f for f in self.folders if f["folder_id"] == folder_id), None)

    def writable_folders(self) -> list[dict]:
        """Get the folders items can be added to, the default one first."""
        return [f for f in self.folders if not f["read_only"]]

    def is_visible(self, folder_id: str) -> bool:
        return folder_id not in self._hidden

    def set_visible(self, folder_id: str, visible: bool):
        """Show or hide a folder, also next time."""
        (self._hidden.discard if visible else self._hidden.add)(folder_id)
        self.db.set_setting(self._hidden_key(), json.dumps(sorted(self._hidden)))

    def can_change_folder(self, folder: dict) -> bool:
        """Check if the user may rename or delete a folder. Kerio needs the default one."""
        return folder["is_own"] and not folder["is_default"] and not folder["read_only"]

    def is_name_taken(self, name: str, ignore_id: Optional[str] = None) -> bool:
        """Check if one of the user's own folders has this name."""
        return any(f["is_own"] and f["name"].lower() == name.lower() and f["folder_id"] != ignore_id
                   for f in self.folders)

    def create_folder(self, name: str, callback: Callable):
        """Create a folder next to the default one."""
        parent_id = next((f["parent_id"] for f in self.folders if f["is_default"]), "")
        self.sync_manager.create_item_folder(self.account_id, name, self.FOLDER_TYPE, parent_id, callback)

    def rename_folder(self, folder_id: str, name: str, callback: Callable):
        self.sync_manager.rename_item_folder(self.account_id, folder_id, name, callback)

    def delete_folder(self, folder_id: str, callback: Callable):
        """Delete a folder and the items in it."""
        self.sync_manager.delete_item_folder(self.account_id, folder_id, callback)

    def can_change(self, item) -> bool:
        """Check if the user may change or delete an item."""
        folder = self.get_folder(item.folder_id)
        return bool(folder) and not folder["read_only"]

    def can_edit(self, item) -> bool:
        """Check if the user may change an item's details."""
        return self.can_change(item)

    # ==================== Items ====================

    def load_items(self, callback: Callable):
        """Load the items of the visible folders. Only the latest call gets an answer."""
        self._load_token += 1
        token = self._load_token
        folder_ids = [f["folder_id"] for f in self.folders if self.is_visible(f["folder_id"])]
        if not folder_ids:
            callback(True, None, [])
            return

        def on_items(success, error, items):
            if token == self._load_token:
                callback(success, error, [self.parse(raw) for raw in items or []])

        self.sync_manager.fetch_items(self.account_id, self.INTERFACE, folder_ids, on_items)

    def load_details(self, item, callback: Callable):
        """Load the current version of an item with everything the server knows about it."""
        def on_item(success, error, raw):
            callback(success, error, self.parse(raw) if success else None)

        self.sync_manager.fetch_item(self.account_id, self.INTERFACE, item.id, on_item)

    def create(self, values: dict, callback: Callable):
        """Create an item from form values, leaving out empty ones."""
        data = {k: v for k, v in self.to_kerio(values).items() if v != ""}
        self.sync_manager.create_item(self.account_id, self.INTERFACE, data, callback)

    def update(self, item, changes: dict, callback: Callable):
        """Send the changed values of an item."""
        self.sync_manager.update_item(
            self.account_id, self.INTERFACE, {"id": item.id, **self.to_kerio(changes)}, callback)

    def delete(self, item, callback: Callable):
        self.sync_manager.delete_item(self.account_id, self.INTERFACE, item.id, callback)


class TaskManager(FolderItemsManager):
    INTERFACE = "Tasks"
    FOLDER_TYPE = "FTask"

    def parse(self, raw: dict) -> Task:
        return parse_task(raw)

    def to_kerio(self, values: dict) -> dict:
        return task_to_kerio(values)

    def can_change(self, item: Task) -> bool:
        return super().can_change(item) and item.access != "EAccessReadOnly"

    def can_edit(self, item: Task) -> bool:
        return self.can_change(item) and item.access == "EAccessCreator"

    def set_completed(self, task: Task, completed: bool, callback: Callable):
        """Tick off a task, or reopen it."""
        changes = {"status": COMPLETED} if completed else {"status": "tsNotStarted", "done": 0}
        self.update(task, changes, callback)


class NoteManager(FolderItemsManager):
    INTERFACE = "Notes"
    FOLDER_TYPE = "FNote"

    def parse(self, raw: dict) -> Note:
        return parse_note(raw)

    def to_kerio(self, values: dict) -> dict:
        names = {"folder_id": "folderId", "text": "text", "color": "color"}
        return {names[key]: value for key, value in values.items()}
