"""Folder panel using QTreeView with clean styling."""

from typing import Optional
from PySide6.QtCore import QPersistentModelIndex, Qt, QTimer, Signal
from PySide6.QtGui import QStandardItem, QStandardItemModel
from PySide6.QtWidgets import QApplication, QVBoxLayout, QWidget

from mailbench.icons import get_folder_icon
from mailbench.views.widgets import COUNT_ROLE, ICON_ROLE, SideTree


# Dragged messages, as item IDs separated by commas
MESSAGE_MIME_TYPE = "application/x-mailbench-message"


class FolderTree(SideTree):
    """Tree view that accepts messages dropped on folders."""

    messagesDropped = Signal(list, int, str)  # item_ids, account_id, folder_id

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self._drop_index = QPersistentModelIndex()  # Folder under the dragged messages
        self.open_folder: Optional[tuple] = None  # (account_id, folder_id) of the messages shown

        # Open a closed group when staying over it
        self._hover_index = QPersistentModelIndex()
        self._expand_timer = QTimer(self)
        self._expand_timer.setSingleShot(True)
        self._expand_timer.setInterval(600)
        self._expand_timer.timeout.connect(self._expand_hovered)

    def _folder_at(self, event) -> tuple:
        """Get (index, account_id, folder_id) of the folder messages can be dropped on."""
        index = self.indexAt(event.position().toPoint())
        data = index.data(Qt.ItemDataRole.UserRole) if index.isValid() else None
        # The open folder is where the messages are already. It isn't always the
        # current index, as a right click changes that too.
        if not data or data[0] != "folder" or (data[1], data[2]) == self.open_folder:
            return None, None, None
        return index, data[1], data[2]

    def _set_drop_index(self, index):
        self._drop_index = QPersistentModelIndex(index) if index else QPersistentModelIndex()
        self.viewport().update()

    def _expand_hovered(self):
        if self._hover_index.isValid():
            self.expand(self.model().index(self._hover_index.row(), 0, self._hover_index.parent()))

    def _end_drag(self):
        self._expand_timer.stop()
        self._hover_index = QPersistentModelIndex()
        self._set_drop_index(None)

    def dragEnterEvent(self, event):
        if event.mimeData().hasFormat(MESSAGE_MIME_TYPE):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        super().dragMoveEvent(event)  # Scrolls near the edges
        if not event.mimeData().hasFormat(MESSAGE_MIME_TYPE):
            event.ignore()
            return

        hovered = self.indexAt(event.position().toPoint())
        if self._hover_index != hovered:
            self._hover_index = QPersistentModelIndex(hovered)
            self._expand_timer.start()

        index, _, _ = self._folder_at(event)
        self._set_drop_index(index)
        if index:
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragLeaveEvent(self, event):
        super().dragLeaveEvent(event)
        self._end_drag()

    def dropEvent(self, event):
        self.stopAutoScroll()
        index, account_id, folder_id = self._folder_at(event)
        self._end_drag()
        item_ids = [i for i in event.mimeData().data(MESSAGE_MIME_TYPE).data().decode().split(",") if i]
        if index and item_ids:
            event.acceptProposedAction()
            self.messagesDropped.emit(item_ids, account_id, folder_id)
        else:
            event.ignore()

    def is_marked(self, index) -> bool:
        return self._drop_index.isValid() and self._drop_index == index


class FolderPanel(QWidget):
    """The mail folders of an account."""

    folderSelected = Signal(int, str, str)
    messagesDropped = Signal(list, int, str)  # item_ids, account_id, folder_id
    contextMenuRequested = Signal(object, int, str, str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._current_account_id: Optional[int] = None
        self._folder_items: dict[str, QStandardItem] = {}
        self._folders_group: Optional[QStandardItem] = None
        self._account_item: Optional[QStandardItem] = None

        self._setup_ui()

    def _setup_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)

        self._model = QStandardItemModel()
        self._tree = FolderTree()
        self._tree.messagesDropped.connect(self.messagesDropped)
        self._tree.setModel(self._model)
        self._tree.clicked.connect(self._on_clicked)
        self._tree.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._tree.customContextMenuRequested.connect(self._on_context_menu)

        layout.addWidget(self._tree)

    def set_account(self, account_id: int, name: str, email: str = "", connected: bool = False):
        self._current_account_id = account_id

        # Create account header item
        display = email if connected else f"{email} (not connected)"
        if self._account_item:
            self._account_item.setText(display)
        else:
            self._account_item = QStandardItem(display)
            self._account_item.setData(("account", account_id), Qt.ItemDataRole.UserRole)
            self._account_item.setSelectable(False)
            self._model.invisibleRootItem().appendRow(self._account_item)
            # Expand by default
            self._tree.expand(self._model.indexFromItem(self._account_item))

    def add_folder(self, account_id: int, folder_id: str, name: str,
                   unread_count: int = 0, is_base_folder: bool = True):
        key = f"{account_id}:{folder_id}"

        # Update existing
        if key in self._folder_items:
            item = self._folder_items[key]
            item.setText(name)
            item.setData(unread_count, COUNT_ROLE)
            return

        # Determine parent - all folders go under account item
        if is_base_folder:
            # Base folders go directly under account
            parent = self._account_item if self._account_item else self._model.invisibleRootItem()
        else:
            # Other folders go under "Folders" group
            if not self._folders_group:
                self._folders_group = QStandardItem("Folders")
                self._folders_group.setData(("section",), Qt.ItemDataRole.UserRole)
                self._folders_group.setSelectable(False)
                group_parent = self._account_item if self._account_item else self._model.invisibleRootItem()
                group_parent.appendRow(self._folders_group)
            parent = self._folders_group

        item = QStandardItem(name)
        item.setData(unread_count, COUNT_ROLE)
        item.setData(("folder", account_id, folder_id, name), Qt.ItemDataRole.UserRole)
        item.setData(get_folder_icon(name) if is_base_folder else "folder", ICON_ROLE)
        parent.appendRow(item)
        self._folder_items[key] = item

    def clear_folders(self, account_id: int = None):
        # Clear folder items but preserve account item
        self._folder_items.clear()
        self._folders_group = None

        if self._account_item:
            # Remove all children of account item (the folders)
            self._account_item.removeRows(0, self._account_item.rowCount())
        else:
            # No account item, just clear the model
            self._model.clear()

    def clear_all(self):
        """Clear everything including account item."""
        self._model.clear()
        self._folder_items.clear()
        self._folders_group = None
        self._account_item = None

    def select_folder(self, account_id: int, folder_id: str):
        key = f"{account_id}:{folder_id}"
        if key in self._folder_items:
            item = self._folder_items[key]
            index = self._model.indexFromItem(item)
            self._tree.setCurrentIndex(index)
            self._tree.open_folder = (account_id, folder_id)

    def has_folder(self, account_id: int, folder_id: str) -> bool:
        return f"{account_id}:{folder_id}" in self._folder_items

    def update_unread_count(self, account_id: int, folder_id: str, count: int):
        key = f"{account_id}:{folder_id}"
        if key in self._folder_items:
            self._folder_items[key].setData(count, COUNT_ROLE)

    def _on_clicked(self, index):
        item = self._model.itemFromIndex(index)
        if item:
            data = item.data(Qt.ItemDataRole.UserRole)
            if data and data[0] == "folder":
                self._tree.open_folder = (data[1], data[2])
                self.folderSelected.emit(data[1], data[2], data[3])

    def _on_context_menu(self, position):
        index = self._tree.indexAt(position)
        if index.isValid():
            item = self._model.itemFromIndex(index)
            if item:
                data = item.data(Qt.ItemDataRole.UserRole)
                if data and data[0] == "folder":
                    self.contextMenuRequested.emit(
                        self._tree.mapToGlobal(position),
                        data[1], data[2], data[3]
                    )
                elif self._current_account_id is not None:  # The account or the "Folders" group
                    self.contextMenuRequested.emit(self._tree.mapToGlobal(position), self._current_account_id, "", "")

    def set_folders_expanded(self, expanded: bool):
        if self._folders_group:
            index = self._model.indexFromItem(self._folders_group)
            if expanded:
                self._tree.expand(index)
            else:
                self._tree.collapse(index)

    def is_folders_expanded(self) -> bool:
        if self._folders_group:
            index = self._model.indexFromItem(self._folders_group)
            return self._tree.isExpanded(index)
        return True

    def set_account_expanded(self, expanded: bool):
        """Expand or collapse the account section."""
        if self._account_item:
            index = self._model.indexFromItem(self._account_item)
            if expanded:
                self._tree.expand(index)
            else:
                self._tree.collapse(index)

    def is_account_expanded(self) -> bool:
        """Check if account section is expanded."""
        if self._account_item:
            index = self._model.indexFromItem(self._account_item)
            return self._tree.isExpanded(index)
        return True

    def update_font(self):
        """Update font to match application font."""
        self._tree.setFont(QApplication.font())
