"""Calendar manager: the calendars of an account and changes to their events."""

import json
from datetime import date, datetime, time
from typing import Callable, Optional

from mailbench.calendar_data import (
    DAY, SCOPE_ALL, CalendarEvent, all_day_end_offset, parse_datetime, parse_event, to_kerio
)


class CalendarManager:
    """Loads and changes calendar events on the Kerio server.

    Callbacks get (success, error) or (success, error, result).
    """

    def __init__(self, db, sync_manager):
        self.db = db
        self.sync_manager = sync_manager
        self.account_id: Optional[int] = None
        self.calendars: list[dict] = []
        self.resources: list[dict] = []  # Rooms and equipment
        self._hidden: set[str] = set()
        self._load_token = 0
        self._end_offset = DAY

    def initialize(self, account_id: int, callback: Callable):
        """Load the calendars of an account."""
        self.account_id = account_id
        self.calendars = []
        self.resources = []
        self._load_token += 1  # Drop events still being loaded
        self._end_offset = DAY
        self._hidden = set(json.loads(self.db.get_setting(f"calendar_hidden_{account_id}", "[]")))

        def on_calendars(success, error, calendars):
            if self.account_id != account_id:
                return
            if success:
                self.calendars = calendars
            callback(success, error)

        self.sync_manager.fetch_calendars(account_id, on_calendars)

    def load_resources(self, callback: Callable):
        """Load the rooms and equipment that can be booked."""
        account_id = self.account_id

        def on_resources(success, error, resources):
            if self.account_id != account_id:
                return
            if success:
                self.resources = resources
            callback(success, error)

        self.sync_manager.fetch_resources(account_id, on_resources)

    def load_busy_times(self, address: str, start: datetime, end: datetime, callback: Callable):
        """Load when a room or equipment is taken within a time range, as (start, end) pairs."""
        def on_intervals(success, error, intervals):
            times = []
            for interval in intervals or []:
                busy_start = max(start, parse_datetime(interval["start"])[0])
                busy_end = min(end, parse_datetime(interval["end"])[0])
                if interval.get("status") != "Free" and busy_start < busy_end:
                    times.append((busy_start, busy_end))
            callback(success, error, sorted(times))

        self.sync_manager.fetch_busy_times(self.account_id, address, start, end, on_intervals)

    # ==================== Calendars ====================

    def get_calendar(self, folder_id: str) -> Optional[dict]:
        """Get a calendar by its ID."""
        return next((c for c in self.calendars if c["folder_id"] == folder_id), None)

    def writable_calendars(self) -> list[dict]:
        """Get the calendars events can be added to."""
        return [c for c in self.calendars if not c["read_only"]]

    def is_visible(self, folder_id: str) -> bool:
        return folder_id not in self._hidden

    def set_visible(self, folder_id: str, visible: bool):
        """Show or hide a calendar, also next time."""
        (self._hidden.discard if visible else self._hidden.add)(folder_id)
        self.db.set_setting(f"calendar_hidden_{self.account_id}", json.dumps(sorted(self._hidden)))

    def can_edit(self, event: CalendarEvent) -> bool:
        """Check if the user may change the event's details."""
        return self.can_delete(event) and event.access == "EAccessCreator"

    def can_delete(self, event: CalendarEvent) -> bool:
        """Check if the user may remove the event from the calendar."""
        calendar = self.get_calendar(event.folder_id)
        return bool(calendar) and not calendar["read_only"] and event.access != "EAccessReadOnly"

    def can_respond(self, event: CalendarEvent) -> bool:
        """Check if this is an invitation the user can answer."""
        return self.can_delete(event) and event.access == "EAccessInvitee" and not event.is_cancelled

    # ==================== Events ====================

    def load_events(self, start: date, end: date, callback: Callable):
        """Load the events of the visible calendars from start up to, not including, end.

        Only the latest call gets an answer.
        """
        self._load_token += 1
        token = self._load_token
        folder_ids = [c["folder_id"] for c in self.calendars if self.is_visible(c["folder_id"])]
        if not folder_ids:
            callback(True, None, [])
            return

        def on_events(success, error, occurrences):
            if token != self._load_token:
                return
            events = []
            if success:
                self._learn_end_offset(occurrences)
                events = [parse_event(raw, self._end_offset) for raw in occurrences]
                events = [e for e in events if e.overlaps(start, end)]
            callback(success, error, events)

        self.sync_manager.fetch_occurrences(
            self.account_id, folder_ids,
            # Wider than needed, in case the server leaves out events that began before
            # the range or end after it. The rest is dropped above.
            datetime.combine(start, time(0)) - 14 * DAY,
            datetime.combine(end, time(0)) + 14 * DAY,
            on_events)

    def _learn_end_offset(self, occurrences: list):
        for raw in occurrences:
            offset = all_day_end_offset(raw)
            if offset is not None:
                self._end_offset = offset
                return

    def load_details(self, event: CalendarEvent, callback: Callable):
        """Load an event including its recurrence and reminder, which lists don't have."""
        def on_occurrence(success, error, raw):
            callback(success, error, parse_event(raw, self._end_offset) if success else None)

        self.sync_manager.fetch_occurrence(self.account_id, event.id, on_occurrence)

    def create_event(self, values: dict, callback: Callable):
        """Create an event from form values."""
        self.sync_manager.create_event(
            self.account_id, to_kerio(values, self._end_offset), callback)

    def update_event(self, event: CalendarEvent, changes: dict, scope: str, callback: Callable):
        """Send the changed values of an event."""
        data = to_kerio(changes, self._end_offset)
        if event.is_recurrent:
            self.sync_manager.update_occurrence(
                self.account_id, {"id": event.id, "modification": scope, **data}, callback)
        else:
            self.sync_manager.update_event(
                self.account_id, {"id": event.event_id, **data}, callback)

    def delete_event(self, event: CalendarEvent, scope: str, callback: Callable):
        """Delete an event, or part of a series."""
        self.sync_manager.delete_occurrence(
            self.account_id, event.id, scope if event.is_recurrent else SCOPE_ALL, callback)

    def respond(self, event: CalendarEvent, status: str, callback: Callable):
        """Answer an invitation (PartAccepted, PartTentative or PartDeclined)."""
        self.sync_manager.respond_to_event(
            self.account_id, event.event_id or event.id, status, callback)
