"""Calendar events: conversion to and from the Kerio API, and layout helpers."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta, timezone
from typing import Optional

DAY = timedelta(days=1)

# Which events of a series a change applies to (Kerio's ModificationType)
SCOPE_THIS = "modifyThis"
SCOPE_FOLLOWING = "modifyAllFollowing"
SCOPE_ALL = "modifyAll"

FREQUENCIES = {"Daily": "day", "Weekly": "week", "Monthly": "month", "Yearly": "year"}


@dataclass
class CalendarEvent:
    """One occurrence of an event, with times in the local time zone.

    All-day events start at midnight and end at midnight after their last day.
    """
    id: str
    event_id: str
    folder_id: str
    start: datetime
    end: datetime
    summary: str = ""
    location: str = ""
    description: str = ""
    all_day: bool = False
    free_busy: str = "Busy"
    is_private: bool = False
    is_recurrent: bool = False
    is_cancelled: bool = False
    access: str = "EAccessCreator"
    attendees: list = field(default_factory=list)
    rule: Optional[dict] = None  # Only set when a single event is fetched
    reminder: Optional[dict] = None  # Same

    @property
    def first_day(self) -> date:
        return self.start.date()

    @property
    def last_day(self) -> date:
        if self.end <= self.start:
            return self.first_day
        return (self.end - timedelta(microseconds=1)).date()

    def overlaps(self, start: date, end: date) -> bool:
        """Check if any part falls on the days from start up to, not including, end."""
        return self.first_day < end and self.last_day >= start

    def time_text(self) -> str:
        """Describe when the event takes place."""
        if self.all_day:
            if self.first_day == self.last_day:
                return f"{self.first_day:%a, %b} {self.first_day.day}, all day"
            return (f"{self.first_day:%a, %b} {self.first_day.day} – "
                    f"{self.last_day:%a, %b} {self.last_day.day}, all day")
        text = f"{self.start:%a, %b} {self.start.day}, {format_time(self.start)}"
        if self.end.date() != self.start.date():
            return f"{text} – {self.end:%a, %b} {self.end.day}, {format_time(self.end)}"
        return f"{text} – {format_time(self.end)}"


def format_time(value: datetime) -> str:
    """Format like '9:30 AM'."""
    return value.strftime("%I:%M %p").lstrip("0")


# ==================== Kerio API ====================

def parse_datetime(text: str) -> tuple[datetime, datetime]:
    """Parse a date like '20240115T093000+0100' or '20240115T083000Z'.

    Returns the time in the local time zone, and the time as written.
    """
    match = re.fullmatch(r"(\d{8})(?:T(\d{6}))?(Z|[+-]\d{4})?", text or "")
    if not match:
        raise ValueError(f"Unknown date format: {text!r}")
    day, clock, zone = match.groups()
    written = datetime.strptime(day + (clock or "000000"), "%Y%m%d%H%M%S")
    if not zone:
        return written, written
    aware = datetime.strptime(written.strftime("%Y%m%d%H%M%S") + zone.replace("Z", "+0000"),
                              "%Y%m%d%H%M%S%z")
    return aware.astimezone().replace(tzinfo=None), written


def format_datetime(value: datetime, utc: bool = False) -> str:
    """Format a local time for the API, including the UTC offset on that date."""
    if utc:
        return value.astimezone(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    return value.astimezone().strftime("%Y%m%dT%H%M%S%z")


def all_day_end_offset(raw: dict) -> Optional[timedelta]:
    """See how the server writes the end of all-day events, from a one-day event.

    The API documentation doesn't say if it is the start of the last day, its last
    second or the next midnight. Returns None if this event doesn't tell.
    """
    if not raw.get("isAllDay"):
        return None
    duration = parse_datetime(raw["end"])[1] - parse_datetime(raw["start"])[1]
    return duration if timedelta(0) <= duration <= DAY else None


def parse_event(raw: dict, end_offset: timedelta = DAY) -> CalendarEvent:
    """Convert an Occurrence from the API. See all_day_end_offset for end_offset."""
    start, start_written = parse_datetime(raw.get("start"))
    end, end_written = parse_datetime(raw.get("end") or raw.get("start"))
    all_day = bool(raw.get("isAllDay"))

    if all_day:
        # Days don't shift between time zones, so use them as written, unless it's
        # a midnight converted to UTC
        if start_written.time() != time(0):
            start_written, end_written = start, end
        start = datetime.combine(start_written.date(), time(0))
        last_day = end_written.date()
        if end_written.time() == time(0) and end_offset:
            last_day -= DAY
        end = datetime.combine(max(last_day, start.date()), time(0)) + DAY

    return CalendarEvent(
        id=raw.get("id", ""),
        event_id=raw.get("eventId", ""),
        folder_id=raw.get("folderId", ""),
        start=start,
        end=max(start, end),
        summary=raw.get("summary") or "",
        location=raw.get("location") or "",
        description=raw.get("description") or "",
        all_day=all_day,
        free_busy=raw.get("freeBusy") or "Busy",
        is_private=bool(raw.get("isPrivate")),
        is_recurrent=bool(raw.get("isRecurrent")),
        is_cancelled=bool(raw.get("isCancelled")),
        access=raw.get("access") or "EAccessCreator",
        attendees=raw.get("attendees") or [],
        rule=raw.get("rule"),
        reminder=raw.get("reminder"),
    )


def to_kerio(values: dict, end_offset: timedelta = DAY) -> dict:
    """Convert event fields to the API's names. Only the fields present are included."""
    names = {"folder_id": "folderId", "summary": "summary", "location": "location",
             "description": "description", "free_busy": "freeBusy", "is_private": "isPrivate",
             "attendees": "attendees", "rule": "rule", "reminder": "reminder"}
    result = {names[key]: value for key, value in values.items() if key in names}
    if "start" in values:
        end = values["end"]
        if values["all_day"]:
            end = end - DAY + end_offset
        result.update(isAllDay=values["all_day"], start=format_datetime(values["start"]),
                      end=format_datetime(end))
    return result


# ==================== Recurrence ====================

def make_rule(frequency: Optional[str], interval: int = 1, until: Optional[date] = None) -> dict:
    """Build a RecurrenceRule repeating on the start's weekday or date. No frequency means never."""
    if not frequency:
        return {"isSet": False}
    end_by = {"type": "ByRecurrenceNever"}
    if until:
        end_by = {"type": "ByRecurrenceDate",
                  "date": format_datetime(datetime.combine(until, time(23, 59, 59)))}
    return {
        "isSet": True,
        "frequency": frequency,
        "endBy": end_by,
        "preciseBy": {"byDay": [], "byMonthDay": [], "byMonth": [], "byPosition": [],
                      "byInterval": interval},
    }


def read_rule(rule: Optional[dict]) -> tuple[Optional[str], int, Optional[date]]:
    """Get (frequency, interval, until) from a RecurrenceRule."""
    if not rule or not rule.get("isSet"):
        return None, 1, None
    end_by = rule.get("endBy") or {}
    until = None
    if end_by.get("type") == "ByRecurrenceDate" and end_by.get("date"):
        until = parse_datetime(end_by["date"])[0].date()
    return rule.get("frequency"), max(1, (rule.get("preciseBy") or {}).get("byInterval") or 1), until


def is_custom_rule(rule: Optional[dict]) -> bool:
    """Check for patterns make_rule can't build, like several weekdays or 'second Tuesday'."""
    if not rule or not rule.get("isSet"):
        return False
    by = rule.get("preciseBy") or {}
    return bool(by.get("byPosition")) or any(
        len(by.get(key) or []) > 1 for key in ("byDay", "byMonthDay", "byMonth"))


# ==================== Layout ====================

def assign_lanes(events: list[CalendarEvent], start: date, days: int) -> list[tuple]:
    """Place events in rows below each other for a span of days.

    Returns (event, lane, first column, last column) for each event in the span.
    """
    end = start + days * DAY
    visible = [e for e in events if e.overlaps(start, end)]
    visible.sort(key=lambda e: (max(e.first_day, start), -(e.last_day - e.first_day).days,
                                not e.all_day, e.start, e.summary))
    lane_ends: list[int] = []  # Last used column of each lane
    result = []
    for event in visible:
        first = max(0, (event.first_day - start).days)
        last = min(days - 1, (event.last_day - start).days)
        lane = next((i for i, used in enumerate(lane_ends) if used < first), len(lane_ends))
        if lane == len(lane_ends):
            lane_ends.append(last)
        else:
            lane_ends[lane] = last
        result.append((event, lane, first, last))
    return result


def assign_columns(spans: list[tuple[float, float]]) -> list[tuple[int, int]]:
    """Place overlapping (start, end) spans side by side.

    Returns (column, number of columns) for each span, in the same order.
    """
    result: list = [None] * len(spans)
    group: list[tuple[int, int]] = []  # (index, column) of spans that overlap in a chain
    column_ends: list[float] = []

    def finish_group():
        for index, column in group:
            result[index] = (column, len(column_ends))
        group.clear()
        column_ends.clear()

    for index in sorted(range(len(spans)), key=lambda i: (spans[i][0], -spans[i][1])):
        start, end = spans[index]
        if column_ends and start >= max(column_ends):
            finish_group()
        column = next((i for i, used in enumerate(column_ends) if used <= start), len(column_ends))
        if column == len(column_ends):
            column_ends.append(end)
        else:
            column_ends[column] = end
        group.append((index, column))
    finish_group()
    return result
