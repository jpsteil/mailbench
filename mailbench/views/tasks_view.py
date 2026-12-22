"""The tasks module: task list and form."""

from datetime import date, datetime, time, timedelta
from typing import Optional

from PySide6.QtCore import QDate, QDateTime, Qt, QTime
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QButtonGroup, QCheckBox, QComboBox, QDateEdit, QDateTimeEdit, QFormLayout, QHBoxLayout, QHeaderView,
    QLabel, QLineEdit, QMenu, QPlainTextEdit, QPushButton, QSpinBox, QTreeWidget, QTreeWidgetItem,
    QVBoxLayout, QWidget
)

from mailbench.calendar_data import format_time
from mailbench.folder_items import COMPLETED, Task
from mailbench.views.items_view import ItemDialog, ItemsView

STATUSES = [("Not started", "tsNotStarted"), ("In progress", "tsInProgress"), ("Waiting", "tsWaiting"),
            ("Deferred", "tsDeferred"), ("Completed", COMPLETED)]
PRIORITIES = ["High", "Normal", "Low"]
FILTERS = [("To Do", "open"), ("Completed", "completed"), ("All", "all")]


def format_day(day: date) -> str:
    """Format like 'Today' or 'Mon, Jan 5', with the year if it's another one."""
    days = (day - date.today()).days
    if days in (-1, 0, 1):
        return {-1: "Yesterday", 0: "Today", 1: "Tomorrow"}[days]
    text = f"{day:%a, %b} {day.day}"
    return text if day.year == date.today().year else f"{text}, {day.year}"


class OptionalDate(QWidget):
    """A date that can be switched off, with or without a time."""

    def __init__(self, default: datetime, with_time: bool = False):
        super().__init__()
        self._with_time = with_time
        self._time = time(0)  # Kept when only the day is shown
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        self.check = QCheckBox()
        self.edit = QDateTimeEdit() if with_time else QDateEdit()
        self.edit.setCalendarPopup(True)
        self.edit.setDisplayFormat("ddd, MMM d, yyyy" + ("  h:mm AP" if with_time else ""))
        self.check.toggled.connect(self.edit.setEnabled)
        layout.addWidget(self.check)
        layout.addWidget(self.edit)
        layout.addStretch()
        self._show(default)
        self.edit.setEnabled(False)

    def _show(self, value: datetime):
        day = QDate(value.year, value.month, value.day)
        if self._with_time:
            self.edit.setDateTime(QDateTime(day, QTime(value.hour, value.minute, value.second)))
        else:
            self.edit.setDate(day)
            self._time = value.time()

    def set_value(self, value: Optional[datetime]):
        if value:
            self._show(value)
        self.check.setChecked(value is not None)

    def value(self) -> Optional[datetime]:
        if not self.check.isChecked():
            return None
        clock = self.edit.time().toPython() if self._with_time else self._time
        return datetime.combine(self.edit.date().toPython(), clock)


class TaskDialog(ItemDialog):
    NOUN = "task"

    def _create_form(self):
        self.setWindowTitle((self._item.summary or "Task") if self._item else "New Task")
        self.setMinimumWidth(560)
        form = QFormLayout(self._form)
        form.setContentsMargins(0, 0, 0, 0)
        self._summary_edit = QLineEdit()
        form.addRow("Title:", self._summary_edit)
        form.addRow("List:", self._folder_combo)

        today = datetime.combine(date.today(), time(0))
        self._start_date = OptionalDate(today)
        self._due_date = OptionalDate(today)
        self._reminder = OptionalDate(today + timedelta(days=1, hours=9), with_time=True)
        form.addRow("Starts:", self._start_date)
        form.addRow("Due:", self._due_date)
        form.addRow("Reminder:", self._reminder)

        self._status_combo = QComboBox()
        for text, status in STATUSES:
            self._status_combo.addItem(text, status)
        self._done_spin = QSpinBox()
        self._done_spin.setRange(0, 100)
        self._done_spin.setSingleStep(10)
        self._done_spin.setSuffix("% done")
        self._status_combo.currentIndexChanged.connect(self._on_status_changed)
        status_row = QHBoxLayout()
        status_row.addWidget(self._status_combo)
        status_row.addWidget(self._done_spin)
        status_row.addStretch()
        form.addRow("Status:", status_row)

        self._priority_combo = QComboBox()
        self._priority_combo.addItems(PRIORITIES)
        self._priority_combo.setCurrentText("Normal")
        self._private_check = QCheckBox("Private")
        priority_row = QHBoxLayout()
        priority_row.addWidget(self._priority_combo)
        priority_row.addWidget(self._private_check)
        priority_row.addStretch()
        form.addRow("Priority:", priority_row)

        self._info_label = QLabel()
        self._info_label.setTextFormat(Qt.TextFormat.PlainText)
        self._info_label.setStyleSheet("color: gray;")
        self._info_label.hide()
        form.addRow("", self._info_label)

        # Plain text, so descriptions written by others can't load or run anything
        self._description_edit = QPlainTextEdit()
        self._description_edit.setTabChangesFocus(True)
        self._description_edit.setMinimumHeight(90)
        form.addRow("Notes:", self._description_edit)

    def _on_status_changed(self):
        completed = self._status_combo.currentData() == COMPLETED
        self._done_spin.setEnabled(not completed)
        if completed:
            self._done_spin.setValue(100)
        elif self._done_spin.value() == 100:
            self._done_spin.setValue(0)

    def _fill(self, task: Task):
        self._summary_edit.setText(task.summary)
        self._description_edit.setPlainText(task.description)
        self._folder_combo.setCurrentIndex(self._folder_combo.findData(task.folder_id))
        self._start_date.set_value(task.start)
        self._due_date.set_value(task.due)
        self._reminder.set_value(task.remind_at)
        self._status_combo.setCurrentIndex(max(0, self._status_combo.findData(task.status)))
        if not task.is_completed:
            self._done_spin.setValue(task.done)
        self._priority_combo.setCurrentText(task.priority)
        self._private_check.setChecked(task.is_private)
        lines = []
        if task.is_cancelled:
            lines.append("The organizer cancelled this task.")
        if task.repeats:
            lines.append("This task repeats. The repeat pattern can't be changed here.")
        if task.is_completed and task.completed:
            lines.append(f"Completed {format_day(task.completed.date())}, {format_time(task.completed)}")
        self._info_label.setText("\n".join(lines))
        self._info_label.setVisible(bool(lines))

    def _get_values(self) -> dict:
        return {
            "folder_id": self._folder_combo.currentData(),
            "summary": self._summary_edit.text().strip(),
            "description": self._description_edit.toPlainText(),
            "start": self._start_date.value(),
            "due": self._due_date.value(),
            "remind_at": self._reminder.value(),
            "status": self._status_combo.currentData(),
            "done": self._done_spin.value(),
            "priority": self._priority_combo.currentText(),
            "is_private": self._private_check.isChecked(),
        }

    def _find_problem(self, values: dict) -> Optional[str]:
        if not values["summary"]:
            return "Please enter a title."
        if values["start"] and values["due"] and values["due"].date() < values["start"].date():
            return "The task is due before it starts."
        return None


class TasksView(ItemsView):
    NOUN = "task"
    FOLDER_NOUN = "list"
    FOLDERS_LABEL = "Task lists"
    DIALOG = TaskDialog

    def _create_main(self, layout: QVBoxLayout):
        saved = self._manager.db.get_setting("tasks_filter", "open")
        self._filter = saved if saved in [key for _, key in FILTERS] else "open"
        bar = QHBoxLayout()
        layout.addLayout(bar)
        self._quick_edit = QLineEdit()
        self._quick_edit.setPlaceholderText("Add a task and press Enter")
        self._quick_edit.returnPressed.connect(self._quick_add)
        bar.addWidget(self._quick_edit, 1)
        refresh = QPushButton("Refresh")
        refresh.clicked.connect(self.reload)
        bar.addWidget(refresh)
        self._filter_buttons = QButtonGroup(self)
        for index, (text, key) in enumerate(FILTERS):
            button = QPushButton(text)
            button.setCheckable(True)
            button.setChecked(key == self._filter)
            self._filter_buttons.addButton(button, index)
            bar.addWidget(button)
        self._filter_buttons.idClicked.connect(lambda index: self.set_filter(FILTERS[index][1]))

        self._tree = QTreeWidget()
        self._tree.setHeaderLabels(["Task", "Due", "Priority", "Status", "List"])
        self._tree.setRootIsDecorated(False)
        self._tree.setAlternatingRowColors(True)
        self._tree.header().setStretchLastSection(False)
        self._tree.header().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        self._tree.header().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self._tree.itemChanged.connect(self._on_ticked)
        self._tree.itemActivated.connect(lambda row, _: self.open_item(row.data(0, Qt.ItemDataRole.UserRole)))
        self._tree.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._tree.customContextMenuRequested.connect(self._show_menu)
        self._add_delete_shortcut(self._tree)
        layout.addWidget(self._tree, 1)

    def set_filter(self, key: str):
        """Show open, completed or all tasks."""
        self._filter = key
        self._manager.db.set_setting("tasks_filter", key)
        self._show_items()

    def _title_of(self, task: Task) -> str:
        return task.summary or "(No title)"

    def _selected_item(self) -> Optional[Task]:
        row = self._tree.currentItem()
        return row.data(0, Qt.ItemDataRole.UserRole) if row else None

    def _show_items(self):
        selected = self._selected_item()
        shown = [t for t in self._items if self._filter == "all" or t.is_completed == (self._filter == "completed")]
        self._tree.blockSignals(True)
        self._tree.clear()
        statuses = {status: text for text, status in STATUSES}
        for task in sorted(shown, key=Task.sort_key):
            folder = self._manager.get_folder(task.folder_id)
            status = statuses.get(task.status, "")
            if task.done and not task.is_completed:
                status += f" ({task.done}%)"
            row = QTreeWidgetItem([
                self._title_of(task), format_day(task.due.date()) if task.due else "",
                task.priority if task.priority != "Normal" else "", status, folder["name"] if folder else ""])
            row.setData(0, Qt.ItemDataRole.UserRole, task)
            row.setToolTip(0, task.description[:500])
            row.setCheckState(0, Qt.CheckState.Checked if task.is_completed else Qt.CheckState.Unchecked)
            if not self._manager.can_change(task):
                row.setFlags(row.flags() & ~Qt.ItemFlag.ItemIsUserCheckable)
            if task.is_completed:
                font = row.font(0)
                font.setStrikeOut(True)
                row.setFont(0, font)
                for column in range(5):
                    row.setForeground(column, QColor("gray"))
            elif task.is_overdue:
                row.setForeground(1, QColor("#c5221f"))
            if task.priority == "High" and not task.is_completed:
                row.setForeground(2, QColor("#c5221f"))
            self._tree.addTopLevelItem(row)
            if selected and task.id == selected.id:
                self._tree.setCurrentItem(row)
        self._tree.setColumnHidden(4, len(self._manager.folders) < 2)
        self._tree.blockSignals(False)
        if self._ready:
            self._report_count(len(shown), len(self._items))

    def _on_ticked(self, row: QTreeWidgetItem, column: int):
        task = row.data(0, Qt.ItemDataRole.UserRole)
        completed = row.checkState(0) == Qt.CheckState.Checked
        if column == 0 and completed != task.is_completed:
            self._set_completed(task, completed)

    def _set_completed(self, task: Task, completed: bool):
        self._run("Saving...", "Task completed" if completed else "Task reopened",
                  lambda done: self._manager.set_completed(task, completed, done))

    def _quick_add(self):
        """Create a task with just a title."""
        summary = self._quick_edit.text().strip()
        folders = self._manager.writable_folders()
        if not summary:
            return
        if not self._ready or not folders:
            self.statusMessage.emit("There is no folder to add tasks to")
            return

        def create(done):
            def on_done(success, error):
                self._quick_edit.setEnabled(True)
                if success:
                    self._quick_edit.clear()
                self._quick_edit.setFocus()
                done(success, error)

            self._manager.create({"folder_id": folders[0]["folder_id"], "summary": summary}, on_done)

        self._quick_edit.setEnabled(False)
        self._run("Saving...", "Task created", create)

    def _show_menu(self, position):
        row = self._tree.itemAt(position)
        if not row:
            return
        task = row.data(0, Qt.ItemDataRole.UserRole)
        menu = QMenu(self)
        menu.addAction("Open", lambda: self.open_item(task))
        if self._manager.can_change(task):
            menu.addAction("Reopen" if task.is_completed else "Mark as Completed",
                           lambda: self._set_completed(task, not task.is_completed))
            menu.addAction("Delete", lambda: self._delete(task))
        menu.exec(self._tree.viewport().mapToGlobal(position))
