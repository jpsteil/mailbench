"""Contacts panel with folder tree and contact list."""

import json
from typing import Optional

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QListView,
    QLineEdit, QPushButton, QFrame, QAbstractItemView, QLabel, QMenu
)
from PySide6.QtGui import QStandardItemModel, QStandardItem
from PySide6.QtWidgets import QApplication

from mailbench import theme
from mailbench.models.contact_model import ContactListModel, ContactDelegate
from mailbench.views.widgets import ICON_ROLE, SideTree, style_search


class ContactsPanel(QWidget):
    """Main contacts panel with folders and contact list."""

    folderSelected = Signal(int, str, str)  # account_id, folder_id, folder_name
    contactSelected = Signal(int, str)  # account_id, item_id
    contactDoubleClicked = Signal(int, str)  # account_id, item_id
    newContactRequested = Signal()
    newMessageToContact = Signal(str, str)  # email, name

    def __init__(self, parent=None):
        super().__init__(parent)
        self._current_account_id: Optional[int] = None
        self._current_folder_id: Optional[str] = None
        self._folder_items: dict[str, QStandardItem] = {}
        self._user_domain: str = ""
        self._setup_ui()

    def get_user_domain(self) -> str:
        """Get the user's email domain for filtering."""
        return self._user_domain

    def _setup_ui(self):
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        # Left pane - Folder tree
        side = theme.make_panel(QWidget(), "sidePanel")
        side.setFixedWidth(230)
        side_layout = self.side_layout = QVBoxLayout(side)
        side_layout.setContentsMargins(6, 10, 0, 6)
        side_layout.setSpacing(8)
        new_btn = theme.make_primary(QPushButton("+ New Contact"))
        new_btn.clicked.connect(self.newContactRequested.emit)
        new_row = QHBoxLayout()
        new_row.setContentsMargins(4, 0, 10, 0)
        new_row.addWidget(new_btn)
        side_layout.addLayout(new_row)
        self._folder_model = QStandardItemModel()
        self._folder_tree = SideTree()
        self._folder_tree.setModel(self._folder_model)
        self._folder_tree.clicked.connect(self._on_folder_clicked)
        side_layout.addWidget(self._folder_tree, 1)
        layout.addWidget(side)

        # Right pane - Search + Contact list
        right_widget = theme.make_panel(QWidget(), "contentPanel")
        right_layout = QVBoxLayout(right_widget)
        right_layout.setContentsMargins(0, 10, 0, 0)
        right_layout.setSpacing(8)

        # Search box
        self._search_entry = QLineEdit()
        self._search_entry.textChanged.connect(self._on_search_changed)
        style_search(self._search_entry, "Search contacts")
        search_row = QHBoxLayout()
        search_row.setContentsMargins(10, 0, 10, 0)
        search_row.addWidget(self._search_entry)
        right_layout.addLayout(search_row)

        # Contact list
        self._contact_model = ContactListModel()
        self._contact_delegate = ContactDelegate()
        self._contact_list = QListView()
        self._contact_list.setModel(self._contact_model)
        self._contact_list.setItemDelegate(self._contact_delegate)
        self._contact_list.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self._contact_list.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self._contact_list.setMouseTracking(True)
        self._contact_list.setFrameShape(QFrame.Shape.NoFrame)
        self._contact_list.clicked.connect(self._on_contact_clicked)
        self._contact_list.doubleClicked.connect(self._on_contact_double_clicked)
        self._contact_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._contact_list.customContextMenuRequested.connect(self._show_contact_context_menu)
        right_layout.addWidget(self._contact_list, 1)

        # Empty state label (hidden by default)
        self._empty_label = QLabel("No contacts")
        self._empty_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        theme.set_role(self._empty_label, "muted")
        self._empty_label.hide()
        right_layout.addWidget(self._empty_label)

        layout.addWidget(right_widget, 1)

    def set_account(self, account_id: int, email: str = ""):
        """Set the current account and display header."""
        self._current_account_id = account_id
        self._user_domain = email.split('@')[1] if '@' in email else ""

        # Create account header in folder tree
        self._folder_model.clear()
        self._folder_items.clear()

        account_item = QStandardItem(email or "Contacts")
        account_item.setData(("account", account_id), Qt.ItemDataRole.UserRole)
        account_item.setSelectable(False)
        self._folder_model.invisibleRootItem().appendRow(account_item)
        self._folder_tree.expand(self._folder_model.indexFromItem(account_item))

        # Add "All Contacts" virtual folder
        all_item = QStandardItem("All Contacts")
        all_item.setData(("folder", account_id, "__all__", "All Contacts"), Qt.ItemDataRole.UserRole)
        all_item.setData("contact", ICON_ROLE)
        account_item.appendRow(all_item)
        self._folder_items["__all__"] = all_item

        # Add "Global Address List" virtual folder (server users)
        gal_item = QStandardItem("Global Address List")
        gal_item.setData(("folder", account_id, "__company__", "Global Address List"), Qt.ItemDataRole.UserRole)
        gal_item.setData("people", ICON_ROLE)
        account_item.appendRow(gal_item)
        self._folder_items["__company__"] = gal_item

    def add_folder(self, folder_id: str, name: str, is_default: bool = False):
        """Add a contact folder to the tree."""
        if not self._current_account_id:
            return

        key = folder_id
        if key in self._folder_items:
            # Update existing
            self._folder_items[key].setText(name)
            return

        # Find account item
        account_item = self._folder_model.item(0)
        if not account_item:
            return

        item = QStandardItem(name)
        item.setData(("folder", self._current_account_id, folder_id, name), Qt.ItemDataRole.UserRole)
        item.setData("folder", ICON_ROLE)
        account_item.appendRow(item)
        self._folder_items[key] = item

        # Auto-select default folder
        if is_default:
            self._folder_tree.setCurrentIndex(self._folder_model.indexFromItem(item))

    def clear_folders(self):
        """Clear all folders."""
        self._folder_model.clear()
        self._folder_items.clear()
        self._current_folder_id = None

    def set_contacts(self, contacts: list):
        """Set the contact list data."""
        self._contact_model.set_contacts(contacts)

        # Show/hide empty label
        if contacts:
            self._empty_label.hide()
            self._contact_list.show()
        else:
            self._contact_list.hide()
            self._empty_label.show()

    def clear_contacts(self):
        """Clear the contact list."""
        self._contact_model.clear()
        self._contact_list.hide()
        self._empty_label.show()

    def select_contact(self, item_id: str):
        """Select a contact by item_id."""
        index = self._contact_model.find_index(item_id)
        if index.isValid():
            self._contact_list.setCurrentIndex(index)

    def _on_folder_clicked(self, index):
        """Handle folder selection."""
        item = self._folder_model.itemFromIndex(index)
        if item:
            data = item.data(Qt.ItemDataRole.UserRole)
            if data and data[0] == "folder":
                self._current_folder_id = data[2]
                self.folderSelected.emit(data[1], data[2], data[3])

    def _on_contact_clicked(self, index):
        """Handle contact selection."""
        if not index.isValid():
            return
        contact = self._contact_model.get_contact(index.row())
        if contact and self._current_account_id:
            self.contactSelected.emit(self._current_account_id, contact.get("item_id", ""))

    def _on_contact_double_clicked(self, index):
        """Handle contact double-click (edit)."""
        if not index.isValid():
            return
        contact = self._contact_model.get_contact(index.row())
        if contact and self._current_account_id:
            self.contactDoubleClicked.emit(self._current_account_id, contact.get("item_id", ""))

    def _on_search_changed(self, text: str):
        """Handle search text changes."""
        self._contact_model.set_filter(text)

    def get_selected_contact(self) -> Optional[dict]:
        """Get the currently selected contact data."""
        index = self._contact_list.currentIndex()
        if index.isValid():
            return self._contact_model.get_contact(index.row())
        return None

    def current_folder_id(self) -> Optional[str]:
        """Get the currently selected folder ID."""
        return self._current_folder_id

    def update_font(self):
        """Update font to match application font."""
        self._folder_tree.setFont(QApplication.font())
        self._contact_list.setFont(QApplication.font())

    def _show_contact_context_menu(self, pos):
        """Show context menu for contact list."""
        index = self._contact_list.indexAt(pos)
        if not index.isValid():
            return

        contact = self._contact_model.get_contact(index.row())
        if not contact:
            return

        # Get primary email
        emails = contact.get("email_addresses", [])
        if isinstance(emails, str):
            try:
                emails = json.loads(emails)
            except (json.JSONDecodeError, TypeError):
                emails = []

        menu = QMenu(self)

        # New Message action (only if contact has email)
        if emails:
            first_email = emails[0]
            email = first_email.get("address", "") if isinstance(first_email, dict) else str(first_email)

            name = contact.get("common_name", "")
            if not name:
                first = contact.get("first_name", "") or ""
                last = contact.get("last_name", "") or ""
                name = f"{first} {last}".strip()

            new_msg_action = menu.addAction("New Message")
            new_msg_action.triggered.connect(lambda: self.newMessageToContact.emit(email, name))

        if menu.actions():
            menu.exec(self._contact_list.mapToGlobal(pos))
