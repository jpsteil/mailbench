"""The rules of the search box above the message list: which messages match, and what the tags say."""

import json
from dataclasses import dataclass
from datetime import date, timedelta
from typing import Optional

TEXT_FIELDS = {"any": "all", "from": "From", "to": "To", "subject": "Subject"}  # And their names in the suggestions
FILTERS = {"unread": "Unread", "flagged": "Flagged", "attachments": "Has attachments"}
PERIODS = {"today": "Today", "yesterday": "Yesterday", "week": "Last 7 days", "month": "This month",
           "last_month": "Last month"}


def custom_period(first: date, last: date) -> str:
    """Get the value of a 'date' facet for a range of days, in any order."""
    return f"{min(first, last).isoformat()}..{max(first, last).isoformat()}"


def period_days(value: str, today: date) -> Optional[tuple[date, date]]:
    """Get the first and last day of a period, or None if it isn't valid."""
    month = today.replace(day=1)
    if value == "today":
        return today, date.max  # Like the headings, as clocks can differ
    if value == "yesterday":
        return today - timedelta(days=1), today - timedelta(days=1)
    if value == "week":
        return today - timedelta(days=6), date.max
    if value == "month":
        return month, date.max
    if value == "last_month":
        last = month - timedelta(days=1)
        return last.replace(day=1), last
    try:
        first, last = map(date.fromisoformat, value.split(".."))
    except ValueError:
        return None
    return first, last


@dataclass(frozen=True)
class Facet:
    """One condition: a text in a field, one of FILTERS, or a 'date' period."""
    kind: str
    value: str = ""

    def is_valid(self) -> bool:
        """Check one that was saved."""
        if self.kind in TEXT_FIELDS:
            return bool(self.value.strip())
        if self.kind == "date":
            return self.value in PERIODS or period_days(self.value, date.today()) is not None
        return self.kind in FILTERS

    def text(self) -> str:
        """Get the value for a tag."""
        if self.kind != "date":
            return self.value
        if self.value in PERIODS:
            return PERIODS[self.value]
        first, last = period_days(self.value, date.today())
        return " - ".join(f"{day:%b} {day.day}, {day.year}" for day in dict.fromkeys((first, last)))


def tags(facets: list[Facet]) -> list[tuple[str, list[Facet]]]:
    """Get the text of each tag and the facets it stands for. Values of the same field share a tag."""
    groups: dict = {}
    for facet in facets:
        # Texts for any field all have to match, so these stay apart
        groups.setdefault(facet if facet.kind == "any" else facet.kind, []).append(facet)
    result = []
    for group in groups.values():
        kind = group[0].kind
        values = " or ".join(facet.text() for facet in group)
        if kind in FILTERS:
            text = FILTERS[kind]
        elif kind in ("any", "date"):
            text = values
        else:
            text = f"{TEXT_FIELDS[kind]}: {values}"
        result.append((text, group))
    return result


class MessageSearch:
    """Picks messages by facets, and by the text that is still being typed.

    Different fields all have to match, but one of several values for the same field is enough.
    """

    def __init__(self, facets: tuple | list = (), text: str = ""):
        self._any = [facet.value.lower().strip() for facet in facets if facet.kind == "any"]
        if text.strip():
            self._any.append(text.lower().strip())
        self._texts = {kind: values for kind in ("from", "to", "subject")
                       if (values := [facet.value.lower().strip() for facet in facets if facet.kind == kind])}
        self._filters = {facet.kind for facet in facets if facet.kind in FILTERS}
        self._periods = [facet.value for facet in facets if facet.kind == "date"]

    def is_active(self) -> bool:
        return bool(self._any or self._texts or self._filters or self._periods)

    def matches(self, msg) -> bool:
        """Check a message of the list."""
        if ("unread" in self._filters and msg.is_read or "flagged" in self._filters and not msg.is_flagged
                or "attachments" in self._filters and not msg.has_attachments):
            return False
        if self._periods:
            today = date.today()
            days = [period_days(period, today) for period in self._periods]
            if not msg.day or not any(first <= msg.day <= last for first, last in filter(None, days)):
                return False
        if not (self._any or self._texts):
            return True
        # Line breaks keep a text from matching the end of one part and the start of the next
        fields = {"from": f"{msg.sender_display}\n{msg.sender_email}".lower(), "to": msg.recipients.lower(),
                  "subject": msg.subject.lower()}
        if not all(any(value in fields[kind] for value in values) for kind, values in self._texts.items()):
            return False
        everything = "\n".join(fields.values())
        return all(value in everything for value in self._any)


# ==================== Favorites ====================

def load_favorites(text: str) -> dict[str, list[Facet]]:
    """Read the saved searches from the settings. Leaves out what isn't valid."""
    try:
        saved = json.loads(text or "{}")
        favorites = {str(name): [Facet(str(kind), str(value)) for kind, value in facets]
                     for name, facets in saved.items()}
    except (ValueError, TypeError, AttributeError):
        return {}
    favorites = {name: [facet for facet in facets if facet.is_valid()] for name, facets in favorites.items()}
    return {name: facets for name, facets in favorites.items() if facets}


def dump_favorites(favorites: dict[str, list[Facet]]) -> str:
    """Convert the saved searches for the settings."""
    return json.dumps({name: [[facet.kind, facet.value] for facet in facets] for name, facets in favorites.items()})
