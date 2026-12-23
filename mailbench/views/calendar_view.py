"""The calendar module: calendar list, navigation, and month, week, day and agenda views."""

from datetime import date, datetime, time, timedelta
from typing import Optional

from PySide6.QtCore import QDate, QLocale, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QIcon, QPixmap, QTextCharFormat
from PySide6.QtWidgets import (
    QAbstractItemView, QButtonGroup, QCalendarWidget, QHBoxLayout, QHeaderView, QLabel, QListWidget,
    QListWidgetItem, QMenu, QMessageBox, QPushButton, QStackedWidget, QTreeWidget, QTreeWidgetItem,
    QToolButton, QVBoxLayout, QWidget
)

from mailbench import theme
from mailbench.calendar_data import DAY, SCOPE_ALL, CalendarEvent, format_time
from mailbench.icons import set_icon
from mailbench.views.calendar_grids import MonthView, TimeGridView
from mailbench.views.event_dialog import EventDialog, ask_scope

PALETTE = ["#1a73e8", "#188038", "#c5221f", "#9334e6", "#e37400", "#007b83", "#b80672", "#5f6368"]
MODES = ["day", "week", "month", "agenda"]
AGENDA_DAYS = 30


def start_of_week(day: date) -> date:
    """Get the first day of a week, by the user's locale."""
    first = QLocale().firstDayOfWeek().value  # Monday is 1
    return day - ((day.isoweekday() - first) % 7) * DAY


def add_months(day: date, months: int) -> date:
    """Get the first day of the month that many months away."""
    index = day.year * 12 + day.month - 1 + months
    return date(index // 12, index % 12 + 1, 1)


class CalendarView(QWidget):
    """Shows the events of a CalendarManager and lets the user change them."""

    statusMessage = Signal(str)

    def __init__(self, manager, parent=None):
        super().__init__(parent)
        self._manager = manager
        self._events: list[CalendarEvent] = []
        self._selected: Optional[CalendarEvent] = None
        self._address_book: list[dict] = []
        self._day = date.today()
        self._today = self._day
        saved = manager.db.get_setting("calendar_view", "month")
        self._mode = saved if saved in MODES else "month"
        self._ready = False
        self._dialog: Optional[EventDialog] = None
        self._setup_ui()

        # The server can report many changes at once
        self._refresh_timer = QTimer(self)
        self._refresh_timer.setSingleShot(True)
        self._refresh_timer.setInterval(1000)
        self._refresh_timer.timeout.connect(self.refresh)

        self._minute_timer = QTimer(self)
        self._minute_timer.timeout.connect(self._on_minute)
        self._minute_timer.start(60000)
        self._minutes = 0

        self._show_mode()

    # ==================== UI ====================

    def _setup_ui(self):
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        side = theme.make_panel(QWidget(), "sidePanel")
        side.setFixedWidth(260)
        side_layout = self.side_layout = QVBoxLayout(side)
        side_layout.setContentsMargins(10, 10, 10, 10)
        self._new_btn = theme.make_primary(QPushButton("+ New Event"))
        self._new_btn.clicked.connect(self.new_event)
        side_layout.addWidget(self._new_btn)

        self._mini = QCalendarWidget()
        self._mini.setVerticalHeaderFormat(QCalendarWidget.VerticalHeaderFormat.NoVerticalHeader)
        self._mini.setHorizontalHeaderFormat(QCalendarWidget.HorizontalHeaderFormat.SingleLetterDayNames)
        self._mini.setFirstDayOfWeek(QLocale().firstDayOfWeek())
        self._mini.clicked.connect(lambda day: self.go_to(day.toPython()))
        for name in ("previous", "next"):
            button = self._mini.findChild(QToolButton, f"qt_calendar_{name[:4]}month")
            if button:
                set_icon(button, name, "TEXT")
        side_layout.addWidget(self._mini)

        calendars_label = QLabel("Calendars")
        calendars_label.setObjectName("sectionLabel")
        side_layout.addWidget(calendars_label)
        self._calendar_list = QListWidget()
        self._calendar_list.setFrameShape(QListWidget.Shape.NoFrame)
        self._calendar_list.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self._calendar_list.itemChanged.connect(self._on_calendar_toggled)
        side_layout.addWidget(self._calendar_list, 1)
        layout.addWidget(side)

        main = theme.make_panel(QWidget(), "contentPanel")
        main_layout = QVBoxLayout(main)
        main_layout.setContentsMargins(14, 10, 14, 6)
        layout.addWidget(main, 1)
        bar = QHBoxLayout()
        main_layout.addLayout(bar)
        for text, tooltip, handler in (("Today", "Go to today", lambda: self.go_to(date.today())),
                                       ("‹", "Earlier", lambda: self._step(-1)),
                                       ("›", "Later", lambda: self._step(1))):
            button = QPushButton(text)
            button.setToolTip(tooltip)
            if len(text) == 1:
                theme.make_compact(button).setFixedWidth(32)
            button.clicked.connect(handler)
            bar.addWidget(button)
        self._title = QLabel()
        self._title.setStyleSheet("font-size: 15pt; font-weight: 600; padding-left: 8px;")
        bar.addWidget(self._title, 1)
        refresh = QPushButton("Refresh")
        refresh.clicked.connect(self.reload_calendars)
        bar.addWidget(refresh)
        self._mode_buttons = QButtonGroup(self)
        for index, mode in enumerate(MODES):
            button = QPushButton(mode.capitalize())
            button.setCheckable(True)
            button.setChecked(mode == self._mode)
            self._mode_buttons.addButton(button, index)
            bar.addWidget(button)
        self._mode_buttons.idClicked.connect(lambda index: self.set_mode(MODES[index]))

        self._stack = QStackedWidget()
        self._month_view = MonthView()
        self._grid_view = TimeGridView()
        self._agenda = QTreeWidget()
        self._agenda.setHeaderLabels(["Date", "Time", "Event", "Location"])
        self._agenda.setRootIsDecorated(False)
        self._agenda.header().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        self._agenda.itemActivated.connect(
            lambda item, _: self.open_event(item.data(0, Qt.ItemDataRole.UserRole)))
        self._agenda.currentItemChanged.connect(
            lambda item, _: self._select(item.data(0, Qt.ItemDataRole.UserRole) if item else None))
        for widget in (self._month_view, self._grid_view, self._agenda):
            self._stack.addWidget(widget)
        main_layout.addWidget(self._stack, 1)

        for canvas in (self._month_view, self._grid_view.header, self._grid_view.hours):
            canvas.eventSelected.connect(self._select)
            canvas.eventOpened.connect(self.open_event)
            canvas.createRequested.connect(self._create_at)
            canvas.dayOpened.connect(self._open_day)
            canvas.deleteRequested.connect(self.delete_selected)
            canvas.menuRequested.connect(self._show_menu)

    def update_colors(self):
        """Use the current colors where the style sheet can't."""
        weekend = QTextCharFormat()
        weekend.setForeground(QColor(theme.DANGER))
        for day in Qt.DayOfWeek:
            if day not in QLocale().weekdays():
                self._mini.setWeekdayTextFormat(day, weekend)

    def set_address_book(self, address_book: list[dict]):
        """Set the addresses suggested for guests."""
        self._address_book = address_book

    def color_of(self, event: CalendarEvent) -> QColor:
        """Get the color of the event's calendar."""
        for index, calendar in enumerate(self._manager.calendars):
            if calendar["folder_id"] == event.folder_id:
                return self._calendar_color(calendar, index)
        return QColor(PALETTE[0])

    @staticmethod
    def _calendar_color(calendar: dict, index: int) -> QColor:
        color = QColor(calendar["color"]) if calendar["color"] else QColor()
        return color if color.isValid() else QColor(PALETTE[index % len(PALETTE)])

    # ==================== Loading ====================

    def load_account(self, account_id: int):
        """Show the calendars of an account."""
        self._ready = False
        self._set_events([])
        self._calendar_list.clear()
        self.statusMessage.emit("Loading calendars...")
        self._manager.initialize(account_id, self._on_calendars)

    def reload_calendars(self):
        """Reload the calendars and events."""
        if self._manager.account_id is not None:
            self.load_account(self._manager.account_id)

    def _on_calendars(self, success: bool, error: Optional[str]):
        if not success:
            self.statusMessage.emit(f"Failed to load calendars: {error}")
            return
        self._ready = True
        self._calendar_list.blockSignals(True)
        for index, calendar in enumerate(self._manager.calendars):
            pixmap = QPixmap(12, 12)
            pixmap.fill(self._calendar_color(calendar, index))
            item = QListWidgetItem(QIcon(pixmap), calendar["name"])
            item.setData(Qt.ItemDataRole.UserRole, calendar["folder_id"])
            item.setToolTip("Read only" if calendar["read_only"] else "")
            item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsUserCheckable)
            visible = self._manager.is_visible(calendar["folder_id"])
            item.setCheckState(Qt.CheckState.Checked if visible else Qt.CheckState.Unchecked)
            self._calendar_list.addItem(item)
        self._calendar_list.blockSignals(False)
        self.refresh()

        def on_resources(success, error):
            if not success:
                self.statusMessage.emit(f"Failed to load rooms: {error}")

        self._manager.load_resources(on_resources)

    def _on_calendar_toggled(self, item: QListWidgetItem):
        self._manager.set_visible(item.data(Qt.ItemDataRole.UserRole),
                                  item.checkState() == Qt.CheckState.Checked)
        self.refresh()

    def schedule_refresh(self):
        """Refresh soon, for changes reported by the server."""
        self._refresh_timer.start()

    def refresh(self):
        """Load the events of the shown days."""
        if not self._ready:
            return
        start, end = self.shown_range()

        def on_events(success, error, events):
            if not success:
                self.statusMessage.emit(f"Failed to load events: {error}")
                return
            self._set_events(events)
            self.statusMessage.emit(f"{len(events)} event{'s' if len(events) != 1 else ''}")

        self._manager.load_events(start, end, on_events)

    def _on_minute(self):
        """Follow the date, and check for changes every 5 minutes."""
        if date.today() != self._today:
            was_today = self._day == self._today
            self._today = date.today()
            if was_today:
                self.go_to(self._today)
        self._minutes += 1
        if self._minutes % 5 == 0 and self.isVisible():
            self.refresh()

    def _set_events(self, events: list[CalendarEvent]):
        self._events = events
        if self._selected:
            self._select(next((e for e in events if e.id == self._selected.id), None))
        self._month_view.set_events(events, self.color_of)
        self._grid_view.set_events(events, self.color_of)

        self._agenda.blockSignals(True)
        self._agenda.clear()
        first = self.shown_range()[0]
        for event in sorted(events, key=lambda e: (max(e.first_day, first), not e.all_day, e.start)):
            times = "All day" if event.all_day else f"{format_time(event.start)} – {format_time(event.end)}"
            if event.last_day != event.first_day:
                last = event.last_day
                times = f"{'All day' if event.all_day else format_time(event.start)}, until {last:%b} {last.day}"
            day = event.first_day
            item = QTreeWidgetItem([f"{day:%a, %b} {day.day}", times, event.summary or "(No title)",
                                    event.location])
            pixmap = QPixmap(12, 12)
            pixmap.fill(self.color_of(event))
            item.setIcon(2, QIcon(pixmap))
            item.setData(0, Qt.ItemDataRole.UserRole, event)
            self._agenda.addTopLevelItem(item)
            if self._selected and event.id == self._selected.id:
                self._agenda.setCurrentItem(item)
        self._agenda.blockSignals(False)

    # ==================== Navigation ====================

    def shown_range(self) -> tuple[date, date]:
        """Get the shown days, from the first up to, not including, the second."""
        if self._mode == "day":
            return self._day, self._day + DAY
        if self._mode == "week":
            first = start_of_week(self._day)
            return first, first + 7 * DAY
        if self._mode == "month":
            first = start_of_week(self._day.replace(day=1))
            return first, first + MonthView.WEEKS * 7 * DAY
        return self._day, self._day + AGENDA_DAYS * DAY

    def set_mode(self, mode: str):
        """Switch between day, week, month and agenda."""
        self._mode = mode
        self._mode_buttons.button(MODES.index(mode)).setChecked(True)
        self._manager.db.set_setting("calendar_view", mode)
        self._show_mode()
        self.refresh()

    def go_to(self, day: date):
        """Show the period with a day."""
        self._day = day
        self._show_mode()
        self.refresh()

    def _open_day(self, day: date):
        self._day = day
        self.set_mode("day")

    def _step(self, direction: int):
        if self._mode == "month":
            self.go_to(add_months(self._day, direction))
        else:
            days = {"day": 1, "week": 7, "agenda": AGENDA_DAYS}[self._mode]
            self.go_to(self._day + direction * days * DAY)

    def _show_mode(self):
        """Update the views for the current mode and day."""
        first, end = self.shown_range()
        last = end - DAY
        if self._mode == "month":
            title = f"{self._day:%B %Y}"
            self._month_view.set_month(first, self._day.month)
        elif self._mode == "day":
            title = f"{first:%A, %B} {first.day}, {first.year}"
        else:
            title = f"{first:%b} {first.day} – {last:%b} {last.day}, {last.year}"
        if self._mode in ("day", "week"):
            self._grid_view.set_days(first, (end - first).days)
        self._title.setText(title)
        self._stack.setCurrentWidget({"month": self._month_view, "agenda": self._agenda}.get(
            self._mode, self._grid_view))
        self._mini.setSelectedDate(QDate(self._day.year, self._day.month, self._day.day))
        # Show what is known already; the rest follows when it's loaded
        self._set_events([e for e in self._events if e.overlaps(first, end)])

    # ==================== Changing events ====================

    def _select(self, event: Optional[CalendarEvent]):
        self._selected = event
        self._month_view.set_selected(event.id if event else None)
        self._grid_view.set_selected(event.id if event else None)

    def new_event(self):
        """Create an event on the shown day, at the next whole hour."""
        now = datetime.now()
        shown_first, shown_end = self.shown_range()
        day = now.date() if shown_first <= now.date() < shown_end and self._mode != "day" else self._day
        start = datetime.combine(day, time(min(now.hour + 1, 23)))
        self._create_at(start, start + timedelta(hours=1), False)

    def _create_at(self, start: datetime, end: datetime, all_day: bool):
        calendars = self._manager.writable_calendars()
        if not self._ready or not calendars:
            self.statusMessage.emit("There is no calendar to add events to")
            return
        dialog = EventDialog(self, calendars, start=start, end=end, all_day=all_day,
                             address_book=self._address_book, resources=self._manager.resources,
                             load_busy_times=self._manager.load_busy_times)
        dialog.saveRequested.connect(lambda values, _: self._run(
            dialog, "Saving...", "Event created",
            lambda done: self._manager.create_event(values, done)))
        self._show_dialog(dialog)

    def open_event(self, event: CalendarEvent):
        """Load an event's details and show them."""
        def on_details(success, error, details):
            if not success:
                self.statusMessage.emit(f"Failed to open event: {error}")
                return
            if self._dialog:
                return  # Another one was opened meanwhile
            manager = self._manager
            dialog = EventDialog(
                self, [c for c in [manager.get_calendar(details.folder_id)] if c], details,
                address_book=self._address_book, resources=manager.resources,
                load_busy_times=manager.load_busy_times, can_edit=manager.can_edit(details),
                can_delete=manager.can_delete(details), can_respond=manager.can_respond(details))
            dialog.saveRequested.connect(lambda changes, scope: self._run(
                dialog, "Saving...", "Event saved",
                lambda done: manager.update_event(details, changes, scope, done)))
            dialog.responseRequested.connect(lambda status: self._run(
                dialog, "Sending answer...", "Answer sent",
                lambda done: manager.respond(details, status, done)))
            dialog.deleteRequested.connect(lambda: self._delete(details, dialog))
            self._show_dialog(dialog)

        self._manager.load_details(event, on_details)

    def _show_dialog(self, dialog: EventDialog):
        self._dialog = dialog

        def on_finished(_):
            self._dialog = None
            dialog.deleteLater()

        dialog.finished.connect(on_finished)
        dialog.open()

    def _run(self, dialog: Optional[EventDialog], busy_text: str, done_text: str, action):
        """Run a change, and close the dialog only once the server accepted it."""
        if dialog:
            dialog.set_busy(busy_text)
        self.statusMessage.emit(busy_text)

        def on_done(success, error):
            if dialog:
                dialog.set_busy()
            if not success:
                self.statusMessage.emit("The calendar was not changed")
                QMessageBox.warning(dialog or self, "Calendar", f"The server reported an error:\n\n{error}")
                return
            if dialog:
                dialog.accept()
            self.refresh()
            self.statusMessage.emit(done_text)

        action(on_done)

    def delete_selected(self):
        """Delete the selected event, after asking."""
        if self._selected and self._manager.can_delete(self._selected):
            self._delete(self._selected)

    def _delete(self, event: CalendarEvent, dialog: Optional[EventDialog] = None):
        name = event.summary or "this event"
        scope = SCOPE_ALL
        if event.is_recurrent:
            scope = ask_scope(dialog or self, "Delete Event",
                              f"“{name}” repeats. Which events do you want to delete?")
            if not scope:
                return
        else:
            answer = QMessageBox.question(
                dialog or self, "Delete Event", f"Delete “{name}”?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No)
            if answer != QMessageBox.StandardButton.Yes:
                return
        self._run(dialog, "Deleting...", "Event deleted",
                  lambda done: self._manager.delete_event(event, scope, done))

    def _show_menu(self, event: CalendarEvent, position):
        menu = QMenu(self)
        menu.addAction("Open", lambda: self.open_event(event))
        if self._manager.can_delete(event):
            menu.addAction("Delete", lambda: self._delete(event))
        menu.exec(position)

    def keyPressEvent(self, key):
        if key.key() == Qt.Key.Key_Delete and self._agenda.hasFocus():
            self.delete_selected()
        else:
            super().keyPressEvent(key)
