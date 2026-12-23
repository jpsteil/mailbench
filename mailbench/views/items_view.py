"""Shared parts of the tasks and notes modules: folder list, loading, changing, and the form."""

from typing import Optional

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView, QComboBox, QDialog, QHBoxLayout, QInputDialog, QLabel, QLineEdit, QListWidget,
    QListWidgetItem, QMenu, QMessageBox, QPlainTextEdit, QPushButton, QVBoxLayout, QWidget
)

from mailbench import theme


class ItemDialog(QDialog):
    """Form for one item. Stays open until the caller reports that saving worked."""

    NOUN = ""

    saveRequested = Signal(dict)  # changed values
    deleteRequested = Signal()

    def __init__(self, parent, folders: list[dict], item=None, can_edit: bool = True, can_delete: bool = False):
        super().__init__(parent)
        self._item = item
        self._can_edit = can_edit
        self._busy = False
        layout = QVBoxLayout(self)
        self._form = QWidget()
        layout.addWidget(self._form, 1)
        self._folder_combo = QComboBox()
        for folder in folders:
            self._folder_combo.addItem(folder["name"], folder["folder_id"])
        self._folder_combo.setEnabled(item is None)  # Items can't be moved here
        self._create_form()
        self._create_buttons(can_delete)
        if item:
            self._fill(item)
        if not can_edit:
            self._make_read_only()
        self._initial = self._get_values()

    def _make_read_only(self):
        """Block the fields, but let long texts be scrolled and copied."""
        for widget in self._form.findChildren(QWidget, options=Qt.FindChildOption.FindDirectChildrenOnly):
            if isinstance(widget, QPlainTextEdit):
                widget.setReadOnly(True)
            elif not isinstance(widget, QLabel):
                widget.setEnabled(False)

    def _create_form(self):
        """Add the fields to self._form, including self._folder_combo."""
        raise NotImplementedError

    def _fill(self, item):
        raise NotImplementedError

    def _get_values(self) -> dict:
        raise NotImplementedError

    def _find_problem(self, values: dict) -> Optional[str]:
        raise NotImplementedError

    def _create_buttons(self, can_delete: bool):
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

        if can_delete:
            add("Delete", lambda: self.deleteRequested.emit())
        self._status_label = QLabel()
        theme.set_role(self._status_label, "muted")
        row.addWidget(self._status_label, 1)
        close_button = QPushButton("Cancel" if self._can_edit else "Close")
        close_button.setAutoDefault(False)
        close_button.clicked.connect(self.reject)
        row.addWidget(close_button)
        if self._can_edit:
            add("Save", self._save).setDefault(True)

    def _save(self):
        values = self._get_values()
        problem = self._find_problem(values)
        if problem:
            QMessageBox.warning(self, self.NOUN.capitalize(), problem)
            return
        changes = {key: value for key, value in values.items()
                   if not self._item or value != self._initial[key]}
        if changes:
            self.saveRequested.emit(changes)
        else:
            self.accept()

    def set_busy(self, text: str = ""):
        """Block the form while the server works, or unblock it without a text."""
        self._busy = bool(text)
        self._status_label.setText(text)
        for button in self._action_buttons:
            button.setEnabled(not self._busy)
        self._form.setEnabled(not self._busy)

    def reject(self):
        """Close, asking first if there are changes to lose."""
        if self._busy:
            return
        if self._can_edit and self._get_values() != self._initial:
            answer = QMessageBox.question(
                self, "Discard Changes", f"Discard your changes to this {self.NOUN}?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No)
            if answer != QMessageBox.StandardButton.Yes:
                return
        super().reject()


class ItemsView(QWidget):
    """Shows the items of a FolderItemsManager and lets the user change them."""

    NOUN = ""
    FOLDER_NOUN = ""  # What the user calls a folder, like "list"
    FOLDERS_LABEL = ""
    DIALOG: type = ItemDialog

    statusMessage = Signal(str)

    def __init__(self, manager, parent=None):
        super().__init__(parent)
        self._manager = manager
        self._items: list = []
        self._ready = False
        self._dialog: Optional[ItemDialog] = None

        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)
        side = theme.make_panel(QWidget(), "sidePanel")
        side.setFixedWidth(250)
        side_layout = self.side_layout = QVBoxLayout(side)
        side_layout.setContentsMargins(10, 10, 10, 10)
        self._new_btn = theme.make_primary(QPushButton(f"+ New {self.NOUN.capitalize()}"))
        self._new_btn.clicked.connect(self.new_item)
        side_layout.addWidget(self._new_btn)
        folders_label = QLabel(self.FOLDERS_LABEL)
        folders_label.setObjectName("sectionLabel")
        side_layout.addWidget(folders_label)
        self._folder_list = QListWidget()
        self._folder_list.setFrameShape(QListWidget.Shape.NoFrame)
        self._folder_list.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self._folder_list.itemChanged.connect(self._on_folder_toggled)
        self._folder_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._folder_list.customContextMenuRequested.connect(self._show_folder_menu)
        side_layout.addWidget(self._folder_list, 1)
        self._new_folder_btn = QPushButton(f"+ New {self.FOLDER_NOUN.capitalize()}")
        self._new_folder_btn.clicked.connect(self.new_folder)
        side_layout.addWidget(self._new_folder_btn)
        layout.addWidget(side)
        main = theme.make_panel(QWidget(), "contentPanel")
        main_layout = QVBoxLayout(main)
        main_layout.setContentsMargins(14, 10, 14, 6)
        layout.addWidget(main, 1)
        self._create_main(main_layout)

        # The server can report many changes at once
        self._refresh_timer = QTimer(self)
        self._refresh_timer.setSingleShot(True)
        self._refresh_timer.setInterval(1000)
        self._refresh_timer.timeout.connect(self.refresh)
        # Also check every 5 minutes
        self._poll_timer = QTimer(self)
        self._poll_timer.timeout.connect(lambda: self.isVisible() and self.refresh())
        self._poll_timer.start(300000)

    def _create_main(self, layout: QVBoxLayout):
        """Add the widgets that show the items."""
        raise NotImplementedError

    def _show_items(self):
        """Show self._items, and report how many there are."""
        raise NotImplementedError

    def update_colors(self):
        """Show the items in the current colors."""
        self._show_items()

    def _selected_item(self):
        raise NotImplementedError

    def _title_of(self, item) -> str:
        raise NotImplementedError

    def _add_delete_shortcut(self, widget: QWidget):
        shortcut = QShortcut(QKeySequence(Qt.Key.Key_Delete), widget)
        shortcut.setContext(Qt.ShortcutContext.WidgetShortcut)
        shortcut.activated.connect(self.delete_selected)

    def _report_count(self, shown: int, total: int):
        count = f"{shown} of {total}" if shown != total else str(total)
        self.statusMessage.emit(f"{count} {self.NOUN}{'s' if total != 1 else ''}")

    # ==================== Loading ====================

    def load_account(self, account_id: int):
        """Show the items of an account."""
        self._ready = False
        self._items = []
        self._show_items()
        self._folder_list.clear()
        self.statusMessage.emit(f"Loading {self.NOUN}s...")
        self._manager.initialize(account_id, self._on_folders)

    def reload(self):
        """Reload the folders and items."""
        if self._manager.account_id is not None:
            self.load_account(self._manager.account_id)

    def _on_folders(self, success: bool, error: Optional[str]):
        if not success:
            self.statusMessage.emit(f"Failed to load {self.NOUN}s: {error}")
            return
        self._ready = True
        self._folder_list.blockSignals(True)
        for folder in self._manager.folders:
            item = QListWidgetItem(folder["name"])
            item.setData(Qt.ItemDataRole.UserRole, folder["folder_id"])
            tooltip = folder["name"] + (" (read only)" if folder["read_only"] else "")
            if self._manager.can_change_folder(folder):
                tooltip += "\nRight-click to rename or delete"
            item.setToolTip(tooltip)
            item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsUserCheckable)
            visible = self._manager.is_visible(folder["folder_id"])
            item.setCheckState(Qt.CheckState.Checked if visible else Qt.CheckState.Unchecked)
            self._folder_list.addItem(item)
        self._folder_list.blockSignals(False)
        self.refresh()

    def _on_folder_toggled(self, item: QListWidgetItem):
        self._manager.set_visible(item.data(Qt.ItemDataRole.UserRole),
                                  item.checkState() == Qt.CheckState.Checked)
        self.refresh()

    def schedule_refresh(self):
        """Refresh soon, for changes reported by the server."""
        self._refresh_timer.start()

    def refresh(self):
        """Load the items again."""
        if not self._ready:
            return

        def on_items(success, error, items):
            if not success:
                self.statusMessage.emit(f"Failed to load {self.NOUN}s: {error}")
                return
            self._items = items
            self._show_items()

        self._manager.load_items(on_items)

    # ==================== Changing folders ====================

    def _ask_folder_name(self, title: str, name: str = "", folder_id: Optional[str] = None) -> Optional[str]:
        """Ask for a folder name until it's usable. Returns None if cancelled or unchanged."""
        old_name = name
        while True:
            name, accepted = QInputDialog.getText(self, title, "Name:", QLineEdit.EchoMode.Normal, name)
            name = name.strip()
            if not accepted or (name and name == old_name):
                return None
            if name and not self._manager.is_name_taken(name, folder_id):
                return name
            QMessageBox.warning(self, title, f"There already is a {self.FOLDER_NOUN} named “{name}”."
                                if name else "Please enter a name.")

    def new_folder(self):
        """Create a folder, after asking for its name."""
        if not self._ready:
            self.statusMessage.emit(f"The {self.NOUN}s aren't loaded yet")
            return
        name = self._ask_folder_name(f"New {self.FOLDER_NOUN.capitalize()}")
        if name:
            self._change_folder(lambda done: self._manager.create_folder(name, done))

    def _rename_folder(self, folder: dict):
        name = self._ask_folder_name(f"Rename {self.FOLDER_NOUN.capitalize()}", folder["name"],
                                     folder["folder_id"])
        if name:
            self._change_folder(lambda done: self._manager.rename_folder(folder["folder_id"], name, done))

    def _delete_folder(self, folder: dict):
        answer = QMessageBox.warning(
            self, f"Delete {self.FOLDER_NOUN.capitalize()}",
            f"Delete “{folder['name']}” and all {self.NOUN}s in it?\n\nThis can't be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No)
        if answer == QMessageBox.StandardButton.Yes:
            self._change_folder(lambda done: self._manager.delete_folder(folder["folder_id"], done))

    def _change_folder(self, action):
        """Run a change to a folder, and show the server's folders afterwards."""
        account_id = self._manager.account_id
        self._new_folder_btn.setEnabled(False)

        def on_done(success, error):
            self._new_folder_btn.setEnabled(True)
            if self._manager.account_id == account_id:
                self.reload()
            if not success:
                QMessageBox.warning(self, self.FOLDER_NOUN.capitalize(),
                                    f"The server reported an error:\n\n{error}")

        action(on_done)

    def _show_folder_menu(self, position):
        item = self._folder_list.itemAt(position)
        folder = self._manager.get_folder(item.data(Qt.ItemDataRole.UserRole)) if item else None
        menu = QMenu(self)
        if folder:
            can_change = self._manager.can_change_folder(folder)
            menu.addAction("Rename...", lambda: self._rename_folder(folder)).setEnabled(can_change)
            menu.addAction("Delete...", lambda: self._delete_folder(folder)).setEnabled(can_change)
            menu.addSeparator()
        menu.addAction(f"New {self.FOLDER_NOUN.capitalize()}...", self.new_folder)
        menu.exec(self._folder_list.viewport().mapToGlobal(position))

    # ==================== Changing items ====================

    def new_item(self):
        """Show an empty form."""
        folders = self._manager.writable_folders()
        if not self._ready or not folders:
            self.statusMessage.emit(f"There is no folder to add {self.NOUN}s to")
            return
        if self._dialog:
            return
        dialog = self.DIALOG(self, folders)
        dialog.saveRequested.connect(lambda values: self._run(
            "Saving...", f"{self.NOUN.capitalize()} created",
            lambda done: self._manager.create(values, done), dialog))
        self._show_dialog(dialog)

    def open_item(self, item):
        """Load an item's current version and show it."""
        def on_details(success, error, details):
            if not success:
                self.statusMessage.emit(f"Failed to open {self.NOUN}: {error}")
                return
            if self._dialog:
                return  # Another one was opened meanwhile
            manager = self._manager
            folder = manager.get_folder(details.folder_id)
            dialog = self.DIALOG(self, [folder] if folder else [], details,
                                 can_edit=manager.can_edit(details), can_delete=manager.can_change(details))
            dialog.saveRequested.connect(lambda changes: self._run(
                "Saving...", f"{self.NOUN.capitalize()} saved",
                lambda done: manager.update(details, changes, done), dialog))
            dialog.deleteRequested.connect(lambda: self._delete(details, dialog))
            self._show_dialog(dialog)

        self._manager.load_details(item, on_details)

    def _show_dialog(self, dialog: ItemDialog):
        self._dialog = dialog

        def on_finished(_):
            self._dialog = None
            dialog.deleteLater()

        dialog.finished.connect(on_finished)
        dialog.open()

    def _run(self, busy_text: str, done_text: str, action, dialog: Optional[ItemDialog] = None):
        """Run a change, and close the form only once the server accepted it."""
        if dialog:
            dialog.set_busy(busy_text)
        self.statusMessage.emit(busy_text)

        def on_done(success, error):
            if dialog:
                dialog.set_busy()
            if success:
                if dialog:
                    dialog.accept()
                self.statusMessage.emit(done_text)
            self.refresh()  # Also after an error, to show what the server has
            if not success:
                self.statusMessage.emit(f"The {self.NOUN} was not changed")
                QMessageBox.warning(dialog or self, self.NOUN.capitalize(),
                                    f"The server reported an error:\n\n{error}")

        action(on_done)

    def delete_selected(self):
        """Delete the selected item, after asking."""
        item = self._selected_item()
        if item and self._manager.can_change(item):
            self._delete(item)

    def _delete(self, item, dialog: Optional[ItemDialog] = None):
        answer = QMessageBox.question(
            dialog or self, f"Delete {self.NOUN.capitalize()}", f"Delete “{self._title_of(item)}”?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No)
        if answer == QMessageBox.StandardButton.Yes:
            self._run("Deleting...", f"{self.NOUN.capitalize()} deleted",
                      lambda done: self._manager.delete(item, done), dialog)
