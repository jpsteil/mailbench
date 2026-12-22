"""Dialog to view, create and edit a calendar event."""

from datetime import datetime, time, timedelta
from typing import Callable, Optional

from PySide6.QtCore import QDate, Qt, QTime, QTimer, Signal
from PySide6.QtWidgets import (
    QCheckBox, QComboBox, QCompleter, QDateEdit, QDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit,
    QMessageBox, QPlainTextEdit, QPushButton, QSpinBox, QTimeEdit, QVBoxLayout, QWidget
)

from mailbench.addresses import format_address, is_valid_address, parse_email_address, split_addresses
from mailbench.calendar_data import (
    DAY, FREQUENCIES, SCOPE_ALL, SCOPE_FOLLOWING, SCOPE_THIS, CalendarEvent, is_custom_rule,
    format_time, make_rule, read_rule
)
from mailbench.views.compose import AddressLineEdit

REMINDERS = [("None", None), ("At start", 0), ("5 minutes before", 5), ("10 minutes before", 10),
             ("15 minutes before", 15), ("30 minutes before", 30), ("1 hour before", 60),
             ("2 hours before", 120), ("1 day before", 1440), ("2 days before", 2880)]
SHOW_AS = [("Busy", "Busy"), ("Tentative", "Tentative"), ("Free", "Free"),
           ("Out of office", "OutOfOffice"), ("Not available", "NotAvailable")]
RESPONSES = {"PartNotResponded": "no answer yet", "PartAccepted": "accepted",
             "PartDeclined": "declined", "PartDelegated": "delegated", "PartTentative": "tentative"}


# Shown elsewhere in the form
NOT_GUESTS = ("RoleOrganizer", "RoleRoom", "RoleEquipment")


def ask_scope(parent, title: str, question: str, allow_this: bool = True) -> Optional[str]:
    """Ask which events of a series a change is for. Returns None if cancelled."""
    box = QMessageBox(QMessageBox.Icon.Question, title, question, parent=parent)
    buttons = {}
    if allow_this:
        buttons[box.addButton("This Event", QMessageBox.ButtonRole.AcceptRole)] = SCOPE_THIS
    buttons[box.addButton("This and Following", QMessageBox.ButtonRole.AcceptRole)] = SCOPE_FOLLOWING
    buttons[box.addButton("All Events", QMessageBox.ButtonRole.AcceptRole)] = SCOPE_ALL
    box.addButton(QMessageBox.StandardButton.Cancel)
    box.exec()
    return next((scope for button, scope in buttons.items() if button is box.clickedButton()), None)


class EventDialog(QDialog):
    """Event form. Stays open until the caller reports that saving worked."""

    saveRequested = Signal(dict, str)  # changed values, scope
    deleteRequested = Signal()
    responseRequested = Signal(str)  # PartStatus

    def __init__(self, parent, calendars: list[dict], event: Optional[CalendarEvent] = None,
                 start: Optional[datetime] = None, end: Optional[datetime] = None,
                 all_day: bool = False, address_book: Optional[list] = None, resources: Optional[list[dict]] = None,
                 load_busy_times: Optional[Callable] = None,
                 can_edit: bool = True, can_delete: bool = False, can_respond: bool = False):
        super().__init__(parent)
        self._event = event
        self._resources = resources or []
        self._load_busy_times = load_busy_times
        self._room_key: Optional[tuple] = None  # (address, start, end) the busy times are for
        self._room_busy: Optional[list] = None  # None until known
        self._room_failed = False
        self._save_after_check = False
        self._can_edit = can_edit
        self._busy = False
        self.setWindowTitle((event.summary or "Event") if event else "New Event")
        self.setMinimumWidth(640)

        self._create_form(calendars, address_book or [])
        self._create_buttons(can_delete, can_respond)
        if event:
            self._fill(event)
        else:
            self._set_times(start, end, all_day)
        self._update_enabled()
        self._initial = self._get_values()

        # Wait until the user stops typing before asking the server
        self._room_timer = QTimer(self)
        self._room_timer.setSingleShot(True)
        self._room_timer.setInterval(400)
        self._room_timer.timeout.connect(self._check_room)
        self.finished.connect(self._stop_room_check)
        for signal in (self._location_combo.editTextChanged, self._all_day_check.toggled,
                       self._start_date.dateChanged, self._start_time.timeChanged,
                       self._end_date.dateChanged, self._end_time.timeChanged,
                       self._repeat_combo.currentIndexChanged):
            signal.connect(self._update_room_status)

    # ==================== Form ====================

    def _create_form(self, calendars: list[dict], address_book: list):
        layout = QVBoxLayout(self)
        self._form = QWidget()
        form = QFormLayout(self._form)
        form.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(self._form, 1)

        self._summary_edit = QLineEdit()
        form.addRow("Title:", self._summary_edit)
        # Suggests the server's rooms and equipment, but allows any other place
        self._location_combo = QComboBox()
        self._location_combo.setEditable(True)
        self._location_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        for index, resource in enumerate(self._resources):
            self._location_combo.addItem(resource["name"])
            self._location_combo.setItemData(index, resource["description"], Qt.ItemDataRole.ToolTipRole)
        self._location_combo.setCurrentIndex(-1)
        self._location_combo.completer().setFilterMode(Qt.MatchFlag.MatchContains)
        self._location_combo.completer().setCompletionMode(QCompleter.CompletionMode.PopupCompletion)
        if self._resources:
            self._location_combo.lineEdit().setPlaceholderText("Choose a room or type a place")
        form.addRow("Location:", self._location_combo)
        self._room_label = QLabel()
        self._room_label.setTextFormat(Qt.TextFormat.PlainText)
        self._room_label.setWordWrap(True)
        self._room_label.hide()
        form.addRow("", self._room_label)

        self._calendar_combo = QComboBox()
        for calendar in calendars:
            self._calendar_combo.addItem(calendar["name"], calendar["folder_id"])
        form.addRow("Calendar:", self._calendar_combo)

        self._all_day_check = QCheckBox("All day")
        self._all_day_check.toggled.connect(self._update_enabled)
        form.addRow("", self._all_day_check)

        self._start_date, self._start_time = QDateEdit(), QTimeEdit()
        self._end_date, self._end_time = QDateEdit(), QTimeEdit()
        for label, date_edit, time_edit in (("Starts:", self._start_date, self._start_time),
                                            ("Ends:", self._end_date, self._end_time)):
            date_edit.setCalendarPopup(True)
            date_edit.setDisplayFormat("ddd, MMM d, yyyy")
            time_edit.setDisplayFormat("h:mm AP")
            form.addRow(label, self._row(date_edit, time_edit))
        self._last_start = None
        self._start_date.dateChanged.connect(self._move_end)
        self._start_time.timeChanged.connect(self._move_end)

        self._repeat_combo = QComboBox()
        self._repeat_combo.addItem("Never", None)
        for frequency in FREQUENCIES:
            self._repeat_combo.addItem(frequency, frequency)
        self._repeat_combo.currentIndexChanged.connect(self._update_enabled)
        self._interval_label = QLabel("every")
        self._interval_spin = QSpinBox()
        self._interval_spin.setRange(1, 99)
        self._interval_spin.valueChanged.connect(self._update_enabled)
        self._interval_unit = QLabel()
        self._until_check = QCheckBox("until")
        self._until_check.toggled.connect(self._update_enabled)
        self._until_date = QDateEdit(QDate.currentDate().addMonths(3))
        self._until_date.setCalendarPopup(True)
        self._until_date.setDisplayFormat("MMM d, yyyy")
        self._until_date.setMinimumWidth(self._until_date.fontMetrics().horizontalAdvance("Mmm 00, 0000") + 50)
        form.addRow("Repeats:", self._row(self._repeat_combo, self._interval_label, self._interval_spin,
                                          self._interval_unit, self._until_check, self._until_date))
        self._custom_label = QLabel("This event has a custom repeat pattern. Changing it here replaces it.")
        self._custom_label.setStyleSheet("color: #856404;")
        self._custom_label.hide()
        form.addRow("", self._custom_label)

        self._reminder_combo = QComboBox()
        for text, minutes in REMINDERS:
            self._reminder_combo.addItem(text, minutes)
        self._reminder_combo.setCurrentIndex(self._reminder_combo.findData(15))
        form.addRow("Reminder:", self._reminder_combo)

        self._show_as_combo = QComboBox()
        for text, status in SHOW_AS:
            self._show_as_combo.addItem(text, status)
        self._private_check = QCheckBox("Private")
        form.addRow("Show as:", self._row(self._show_as_combo, self._private_check))

        self._guests_edit = AddressLineEdit()
        self._guests_edit.set_address_book(address_book)
        self._guests_edit.setPlaceholderText("Email addresses, separated by commas")
        form.addRow("Guests:", self._guests_edit)
        self._guests_label = QLabel()
        self._guests_label.setTextFormat(Qt.TextFormat.PlainText)
        self._guests_label.setWordWrap(True)
        self._guests_label.setStyleSheet("color: gray;")
        self._guests_label.hide()
        form.addRow("", self._guests_label)

        # Plain text, so descriptions written by others can't load or run anything
        self._description_edit = QPlainTextEdit()
        self._description_edit.setTabChangesFocus(True)
        self._description_edit.setMinimumHeight(90)
        form.addRow("Notes:", self._description_edit)

    @staticmethod
    def _row(*widgets) -> QWidget:
        row = QWidget()
        layout = QHBoxLayout(row)
        layout.setContentsMargins(0, 0, 0, 0)
        for widget in widgets:
            layout.addWidget(widget)
        layout.addStretch()
        return row

    def _create_buttons(self, can_delete: bool, can_respond: bool):
        row = QHBoxLayout()
        self.layout().addLayout(row)
        self._action_buttons = []

        def add(text, handler):
            button = QPushButton(text)
            button.setAutoDefault(False)
            button.clicked.connect(handler)
            row.addWidget(button)
            self._action_buttons.append(button)
            return button

        if can_respond:
            for text, status in (("Accept", "PartAccepted"), ("Tentative", "PartTentative"),
                                 ("Decline", "PartDeclined")):
                add(text, lambda _=False, status=status: self.responseRequested.emit(status))
        if can_delete:
            add("Delete", lambda: self.deleteRequested.emit())
        self._status_label = QLabel()
        self._status_label.setStyleSheet("color: gray;")
        row.addWidget(self._status_label, 1)
        close_button = QPushButton("Cancel" if self._can_edit else "Close")
        close_button.setAutoDefault(False)
        close_button.clicked.connect(self.reject)
        row.addWidget(close_button)
        if self._can_edit:
            add("Save", self._save).setDefault(True)

    def _fill(self, event: CalendarEvent):
        self._summary_edit.setText(event.summary)
        self._location_combo.setEditText(event.location)
        self._description_edit.setPlainText(event.description)
        self._calendar_combo.setCurrentIndex(self._calendar_combo.findData(event.folder_id))
        self._set_times(event.start, event.end, event.all_day)
        self._select(self._show_as_combo, event.free_busy, event.free_busy)
        self._private_check.setChecked(event.is_private)

        frequency, interval, until = read_rule(event.rule)
        self._select(self._repeat_combo, frequency, frequency)
        self._interval_spin.setValue(interval)
        self._until_check.setChecked(until is not None)
        if until:
            self._until_date.setDate(QDate(until.year, until.month, until.day))
        self._custom_label.setVisible(is_custom_rule(event.rule))

        reminder = event.reminder or {}
        minutes = reminder.get("minutesBeforeStart", 0) if reminder.get("isSet") else None
        if minutes is not None and reminder.get("type") == "ReminderAbsolute":
            self._select(self._reminder_combo, "absolute", "At a set time")
        else:
            self._select(self._reminder_combo, minutes, f"{minutes} minutes before")

        guests = [a for a in event.attendees if a.get("role") not in NOT_GUESTS]
        self._guests_edit.setText(", ".join(
            format_address(a.get("displayName", ""), a.get("emailAddress", "")) for a in guests))
        lines = []
        for attendee in event.attendees:
            name = attendee.get("displayName") or attendee.get("emailAddress", "")
            if attendee.get("role") == "RoleOrganizer":
                lines.insert(0, f"Organizer: {name}")
            else:
                lines.append(f"{name}: {RESPONSES.get(attendee.get('partStatus'), 'no answer yet')}")
        if event.is_cancelled:
            lines.insert(0, "The organizer cancelled this event.")
        self._guests_label.setText("\n".join(lines))
        self._guests_label.setVisible(bool(lines))

    @staticmethod
    def _select(combo: QComboBox, value, text: str):
        """Select a value, adding it if the form doesn't normally offer it."""
        index = combo.findData(value)
        if index < 0:
            combo.addItem(str(text), value)
            index = combo.count() - 1
        combo.setCurrentIndex(index)

    def _set_times(self, start: datetime, end: datetime, all_day: bool):
        if all_day:
            end -= DAY  # The form shows the last day
            # Suggest working hours in case the user unchecks all day
            start, end = (datetime.combine(start.date(), time(9)), datetime.combine(end.date(), time(10)))
        self._last_start = None  # Don't move the end along
        self._start_date.setDate(QDate(start.year, start.month, start.day))
        self._start_time.setTime(QTime(start.hour, start.minute, start.second))
        self._end_date.setDate(QDate(end.year, end.month, end.day))
        self._end_time.setTime(QTime(end.hour, end.minute, end.second))
        self._all_day_check.setChecked(all_day)
        self._last_start = start

    @staticmethod
    def _read_datetime(date_edit: QDateEdit, time_edit: QTimeEdit) -> datetime:
        return datetime.combine(date_edit.date().toPython(), time_edit.time().toPython())

    def _move_end(self):
        """Keep the duration when the start changes."""
        if self._last_start is None:
            return
        start = self._read_datetime(self._start_date, self._start_time)
        end = self._read_datetime(self._end_date, self._end_time) + (start - self._last_start)
        self._last_start = start
        self._end_date.setDate(QDate(end.year, end.month, end.day))
        self._end_time.setTime(QTime(end.hour, end.minute, end.second))

    def _update_enabled(self):
        all_day = self._all_day_check.isChecked()
        self._start_time.setVisible(not all_day)
        self._end_time.setVisible(not all_day)

        frequency = self._repeat_combo.currentData()
        for widget in (self._interval_label, self._interval_spin, self._interval_unit, self._until_check,
                       self._until_date):
            widget.setVisible(frequency is not None)
        self._until_date.setEnabled(self._until_check.isChecked())
        unit = FREQUENCIES.get(frequency, "")
        self._interval_unit.setText(unit if self._interval_spin.value() == 1 else f"{unit}s")

        self._form.setEnabled(self._can_edit and not self._busy)
        # Events can't be moved to another calendar here
        self._calendar_combo.setEnabled(self._event is None)

    # ==================== Room availability ====================

    def _get_room_key(self) -> Optional[tuple]:
        """Get the (address, start, end) to check, if a room is about to be booked."""
        values = self._get_values()
        resource = self._get_resource(values["location"])
        start, end, _ = values["times"]
        unchanged = self._event and all(values[key] == self._initial[key] for key in ("location", "times"))
        if not (self._can_edit and self._load_busy_times and resource) or start >= end or unchanged:
            return None
        return resource["address"], start, end

    def _update_room_status(self, *_):
        """Check the room again if it or the time changed, and show the result."""
        key = self._get_room_key()
        if key != self._room_key:
            self._room_key = key
            self._room_busy = None
            self._room_failed = False
            self._room_timer.stop()
            if key:
                self._room_timer.start()
        self._show_room_status("Couldn't check if it is free" if self._room_failed
                               else "Checking if it is free...")

    def _show_room_status(self, unknown_text: str):
        self._room_label.setVisible(self._room_key is not None)
        color = "gray"
        if self._room_busy is None:
            text = unknown_text
        elif self._room_busy:
            text = self._describe_busy()
            color = "#c5221f"
        else:
            text = "Free at this time"
            color = "#188038"
        if self._room_busy is not None and self._repeat_combo.currentData():
            text += " (other dates of the series aren't checked)"
        self._room_label.setText(text)
        self._room_label.setStyleSheet(f"color: {color};")

    def _describe_busy(self) -> str:
        """Describe when the room is taken, like 'Busy 9:00 AM – 10:00 AM'."""
        _, start, end = self._room_key
        one_day = end - start <= DAY and (end - timedelta(microseconds=1)).date() == start.date()

        def describe(moment):
            return format_time(moment) if one_day else f"{moment:%b} {moment.day} {format_time(moment)}"

        times = [f"{describe(busy_start)} – {describe(busy_end)}" for busy_start, busy_end in self._room_busy]
        more = f" and {len(times) - 3} more" if len(times) > 3 else ""
        return "Busy " + ", ".join(times[:3]) + more

    def _check_room(self):
        key = self._room_key

        def on_times(success, _error, times):
            if key != self._room_key:
                return  # The room or time changed meanwhile, or the form was closed
            self._room_failed = not success
            if success:
                own = self._get_own_booking()
                self._room_busy = [t for t in times if t != own]
            self._show_room_status("Couldn't check if it is free")
            if self._save_after_check:
                self._save_after_check = False
                self.set_busy()
                self._save(room_checked=not success)

        self._load_busy_times(*key, on_times)

    def _get_own_booking(self) -> Optional[tuple]:
        """Get the part of the checked time that this event itself already booked."""
        previous = self._event and self._get_resource(self._initial["location"])
        address, start, end = self._room_key
        if not previous or previous["address"] != address:
            return None
        return max(start, self._event.start), min(end, self._event.end)

    def _stop_room_check(self):
        self._room_timer.stop()
        self._room_key = None

    def _confirm_room(self) -> bool:
        """Check that the room is free or the user wants it anyway, before saving."""
        if not self._room_key:
            return True
        if self._room_busy is None:
            # Not known yet, so save once it is
            self._save_after_check = True
            self.set_busy("Checking the room...")
            if self._room_timer.isActive():
                self._room_timer.stop()
                self._check_room()
            elif self._room_failed:
                self._check_room()
            return False
        if not self._room_busy:
            return True
        answer = QMessageBox.warning(
            self, "Room Is Busy",
            f"{self._location_combo.currentText().strip()} is already taken:\n\n{self._describe_busy()}"
            "\n\nSave the event anyway?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No)
        return answer == QMessageBox.StandardButton.Yes

    # ==================== Saving ====================

    def _get_resource(self, location: str) -> Optional[dict]:
        """Get the room or equipment with a name."""
        return next((r for r in self._resources if r["name"].lower() == location.lower()), None)

    def _get_values(self) -> dict:
        """Read the form."""
        all_day = self._all_day_check.isChecked()
        start = self._read_datetime(self._start_date, self._start_time)
        end = self._read_datetime(self._end_date, self._end_time)
        if all_day:
            start = datetime.combine(start.date(), time(0))
            end = datetime.combine(end.date(), time(0)) + DAY
        return {
            "folder_id": self._calendar_combo.currentData(),
            "summary": self._summary_edit.text().strip(),
            "location": self._location_combo.currentText().strip(),
            "description": self._description_edit.toPlainText(),
            "times": (start, end, all_day),
            "repeat": (self._repeat_combo.currentData(), self._interval_spin.value(),
                       self._until_date.date().toPython() if self._until_check.isChecked() else None),
            "reminder": self._reminder_combo.currentData(),
            "free_busy": self._show_as_combo.currentData(),
            "is_private": self._private_check.isChecked(),
            "guests": split_addresses(self._guests_edit.text()),
        }

    def _find_problem(self, values: dict) -> Optional[str]:
        start, end, all_day = values["times"]
        frequency, _, until = values["repeat"]
        invalid = [guest for guest in values["guests"] if not is_valid_address(guest)]
        if not values["summary"]:
            return "Please enter a title."
        if end < start or (all_day and end == start):
            return "The event ends before it starts."
        if frequency and until and until < start.date():
            return "The event stops repeating before it starts."
        if invalid:
            return "These guests are not complete email addresses:\n\n" + "\n".join(invalid)
        return None

    def _get_attendees(self, guests: list[str], location: str) -> list[dict]:
        """Build the attendee list, keeping the data of those already invited.

        Kerio books a room or equipment by inviting it.
        """
        existing = self._event.attendees if self._event else []
        by_email = {a.get("emailAddress", "").lower(): a for a in existing}
        attendees = [a for a in existing if a.get("role") in NOT_GUESTS]
        if location != self._initial["location"]:
            # Release the previous room, and book the new one
            previous = self._get_resource(self._initial["location"])
            if previous:
                attendees = [a for a in attendees
                             if a.get("emailAddress", "").lower() != previous["address"].lower()]
        seen = {a.get("emailAddress", "").lower() for a in attendees}
        resource = self._get_resource(location)
        if resource and location != self._initial["location"] and resource["address"].lower() not in seen:
            seen.add(resource["address"].lower())
            attendees.append({"displayName": resource["name"], "emailAddress": resource["address"],
                              "role": "RoleRoom" if resource["is_room"] else "RoleEquipment"})
        for guest in guests:
            name, email = parse_email_address(guest)
            if email.lower() not in seen:
                seen.add(email.lower())
                attendees.append(by_email.get(email.lower()) or {
                    "displayName": name, "emailAddress": email, "role": "RoleRequiredAttendee"})
        return attendees

    def _save(self, *_, room_checked: bool = False):
        values = self._get_values()
        problem = self._find_problem(values)
        if problem:
            QMessageBox.warning(self, "Event", problem)
            return

        changes = {key: value for key, value in values.items()
                   if not self._event or value != self._initial[key]}
        if not changes:
            self.accept()
            return
        if not room_checked and not self._confirm_room():
            return
        scope = SCOPE_ALL
        if self._event and self._event.is_recurrent:
            scope = ask_scope(self, "Save Event", "This event repeats. Which events do you want to change?",
                              allow_this="repeat" not in changes)
            if not scope:
                return

        if "times" in changes:
            changes["start"], changes["end"], changes["all_day"] = changes.pop("times")
        if "repeat" in changes:
            changes["rule"] = make_rule(*changes.pop("repeat"))
        if "reminder" in changes:
            minutes = changes["reminder"]
            changes["reminder"] = {"isSet": False} if minutes is None else {
                "isSet": True, "type": "ReminderRelative", "minutesBeforeStart": minutes}
        attendees = self._get_attendees(values["guests"], values["location"])
        if "guests" in changes or attendees != (self._event.attendees if self._event else []):
            changes.pop("guests", None)
            changes["attendees"] = attendees
        self.saveRequested.emit(changes, scope)

    def set_busy(self, text: str = ""):
        """Block the form while the server works, or unblock it without a text."""
        self._busy = bool(text)
        self._status_label.setText(text)
        for button in self._action_buttons:
            button.setEnabled(not self._busy)
        self._update_enabled()

    def reject(self):
        """Close, asking first if there are changes to lose."""
        if self._busy:
            return
        if self._can_edit and self._get_values() != self._initial:
            answer = QMessageBox.question(
                self, "Discard Changes", "Discard your changes to this event?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No)
            if answer != QMessageBox.StandardButton.Yes:
                return
        super().reject()
