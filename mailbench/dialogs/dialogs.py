"""Qt dialogs for account management and settings."""

import os
import sys
from PySide6.QtWidgets import (
    QApplication, QDialog, QVBoxLayout, QHBoxLayout, QGridLayout, QLabel, QLineEdit,
    QPushButton, QListWidget, QGroupBox, QCheckBox, QSpinBox, QFileDialog,
    QMessageBox, QDialogButtonBox, QComboBox, QInputDialog
)
from PySide6.QtCore import Qt

from mailbench import assistant_access, spelling
from mailbench.kerio_client import KerioConfig, KerioSession
from mailbench.outbox import DEFAULT_SECONDS
from mailbench.theme import DARK_THEMES
from mailbench.version import __version__


class AccountDialog(QDialog):
    """Account management dialog."""

    def __init__(self, parent, db, kerio_pool, app=None, edit_account_id=None):
        super().__init__(parent)
        self.db = db
        self.kerio_pool = kerio_pool
        self.app = app
        self.edit_account_id = edit_account_id
        self._current_account_id = None
        self._accounts = []

        self.setWindowTitle("Manage Accounts" if not edit_account_id else "Edit Account")
        self.setMinimumSize(800, 400)
        self.setWindowModality(Qt.WindowModality.WindowModal)

        self._create_ui()
        self._load_accounts()

    def _create_ui(self):
        main_layout = QVBoxLayout(self)

        # Content layout (horizontal)
        content_layout = QHBoxLayout()
        main_layout.addLayout(content_layout, 1)

        # Left: Account list
        left_group = QGroupBox("Accounts")
        left_layout = QVBoxLayout(left_group)

        self.account_list = QListWidget()
        self.account_list.itemSelectionChanged.connect(self._on_account_select)
        left_layout.addWidget(self.account_list)

        btn_layout = QHBoxLayout()
        new_btn = QPushButton("New")
        new_btn.clicked.connect(self._new_account)
        delete_btn = QPushButton("Delete")
        delete_btn.clicked.connect(self._delete_account)
        btn_layout.addWidget(new_btn)
        btn_layout.addWidget(delete_btn)
        left_layout.addLayout(btn_layout)

        content_layout.addWidget(left_group)

        # Right: Account details
        right_group = QGroupBox("Account Details")
        right_layout = QGridLayout(right_group)

        row = 0
        right_layout.addWidget(QLabel("Account Name:"), row, 0)
        self.name_edit = QLineEdit()
        right_layout.addWidget(self.name_edit, row, 1)
        row += 1

        right_layout.addWidget(QLabel("Email Address:"), row, 0)
        self.email_edit = QLineEdit()
        right_layout.addWidget(self.email_edit, row, 1)
        row += 1

        right_layout.addWidget(QLabel("Server:"), row, 0)
        self.server_edit = QLineEdit()
        self.server_edit.setPlaceholderText("e.g., mail.company.com")
        right_layout.addWidget(self.server_edit, row, 1)
        row += 1

        hint = QLabel("Kerio Connect server address")
        hint.setStyleSheet("color: gray; font-size: 10px;")
        right_layout.addWidget(hint, row, 1)
        row += 1

        right_layout.addWidget(QLabel("Username:"), row, 0)
        self.username_edit = QLineEdit()
        right_layout.addWidget(self.username_edit, row, 1)
        row += 1

        right_layout.addWidget(QLabel("Password:"), row, 0)
        self.password_edit = QLineEdit()
        self.password_edit.setEchoMode(QLineEdit.EchoMode.Password)
        right_layout.addWidget(self.password_edit, row, 1)
        row += 1

        self.default_check = QCheckBox("Default account for sending")
        right_layout.addWidget(self.default_check, row, 0, 1, 2)
        row += 1

        # Buttons
        btn_layout2 = QHBoxLayout()
        test_btn = QPushButton("Test Connection")
        test_btn.clicked.connect(self._test_connection)
        save_btn = QPushButton("Save")
        save_btn.clicked.connect(self._save_account)
        btn_layout2.addWidget(test_btn)
        btn_layout2.addWidget(save_btn)
        btn_layout2.addStretch()
        right_layout.addLayout(btn_layout2, row, 0, 1, 2)
        row += 1

        # Status
        self.status_label = QLabel("")
        right_layout.addWidget(self.status_label, row, 0, 1, 2)

        right_layout.setRowStretch(row + 1, 1)
        content_layout.addWidget(right_group, 1)

        # Bottom close button (right-aligned)
        button_layout = QHBoxLayout()
        button_layout.addStretch()
        close_btn = QPushButton("Close")
        close_btn.clicked.connect(self.accept)
        button_layout.addWidget(close_btn)
        main_layout.addLayout(button_layout)

    def _load_accounts(self):
        """Load accounts into list."""
        self.account_list.clear()
        self._accounts = self.db.get_accounts()

        for acc in self._accounts:
            display = acc['name']
            if acc.get('is_default'):
                display = f"{display} (default)"
            self.account_list.addItem(display)

        if self._accounts:
            self.account_list.setCurrentRow(0)

    def _on_account_select(self):
        """Handle account selection."""
        row = self.account_list.currentRow()
        if row < 0 or row >= len(self._accounts):
            return

        try:
            acc = self.db.get_account(self._accounts[row]['id'])
        except Exception as e:
            self.status_label.setText(f"Error loading account: {e}")
            self.status_label.setStyleSheet("color: red;")
            return

        if acc:
            self.name_edit.setText(acc['name'])
            self.email_edit.setText(acc['email'])
            self.server_edit.setText(acc['server'])
            self.username_edit.setText(acc['username'])
            self.password_edit.setText(acc['password'] or '')
            self.default_check.setChecked(bool(acc.get('is_default')))
            self._current_account_id = acc['id']
        else:
            self._current_account_id = None

    def _new_account(self):
        """Clear form for new account."""
        self.account_list.clearSelection()
        self.name_edit.clear()
        self.email_edit.clear()
        self.server_edit.clear()
        self.username_edit.clear()
        self.password_edit.clear()
        self.default_check.setChecked(False)
        self._current_account_id = None
        self.name_edit.setFocus()

    def _delete_account(self):
        """Delete selected account."""
        row = self.account_list.currentRow()
        if row < 0 or row >= len(self._accounts):
            return

        acc = self._accounts[row]
        result = QMessageBox.question(
            self, "Delete Account",
            f"Delete account '{acc['name']}'?\n\nThis will remove all cached messages."
        )
        if result == QMessageBox.StandardButton.Yes:
            self.db.delete_account(acc['id'])
            self._load_accounts()
            self._new_account()
            self.status_label.setText("Account deleted")

    def _validate(self):
        """Validate form fields."""
        if not self.name_edit.text().strip():
            QMessageBox.warning(self, "Validation Error", "Account name is required")
            return False
        if not self.email_edit.text().strip():
            QMessageBox.warning(self, "Validation Error", "Email address is required")
            return False
        if not self.server_edit.text().strip():
            QMessageBox.warning(self, "Validation Error", "Server is required")
            return False
        if not self.username_edit.text().strip():
            QMessageBox.warning(self, "Validation Error", "Username is required")
            return False
        if not self.password_edit.text():
            QMessageBox.warning(self, "Validation Error", "Password is required")
            return False
        return True

    def _test_connection(self):
        """Test connection settings."""
        if not self._validate():
            return

        self.status_label.setText("Testing connection...")
        self.status_label.setStyleSheet("")

        config = KerioConfig(
            email=self.email_edit.text().strip(),
            username=self.username_edit.text().strip(),
            password=self.password_edit.text(),
            server=self.server_edit.text().strip()
        )

        try:
            session = KerioSession(config)
            session.login()
            user_info = session.whoami()
            session.logout()
            self.status_label.setText(f"Connected as {user_info.get('userName', 'user')}")
            self.status_label.setStyleSheet("color: green;")
        except Exception as e:
            self.status_label.setText(f"Failed: {str(e)}")
            self.status_label.setStyleSheet("color: red;")

    def _save_account(self):
        """Save the account."""
        if not self._validate():
            return

        name = self.name_edit.text().strip()
        email = self.email_edit.text().strip()
        server = self.server_edit.text().strip()
        username = self.username_edit.text().strip()
        password = self.password_edit.text()
        is_default = self.default_check.isChecked()

        # Check for duplicate
        existing = self.db.get_account_by_name(name)
        if existing and existing['id'] != self._current_account_id:
            QMessageBox.warning(self, "Error", f"An account named '{name}' already exists")
            return

        try:
            self.db.save_account(
                name=name,
                email=email,
                server=server,
                username=username,
                password=password,
                is_default=is_default,
                account_id=self._current_account_id
            )
        except Exception as e:
            self.status_label.setText(f"Error: {e}")
            self.status_label.setStyleSheet("color: red;")
            return

        self._load_accounts()
        self.status_label.setText("Account saved")
        self.status_label.setStyleSheet("color: green;")

        # Notify app to refresh
        if self.app and hasattr(self.app, '_load_accounts'):
            self.app._load_accounts()


class SettingsDialog(QDialog):
    """Settings dialog."""

    def __init__(self, parent, db, app):
        super().__init__(parent)
        self.db = db
        self.app = app

        self.setWindowTitle("Settings")
        self.setMinimumWidth(620)
        self.setWindowModality(Qt.WindowModality.WindowModal)

        self._create_ui()

    def _get_default_downloads_dir(self) -> str:
        """Get the OS-appropriate default downloads directory."""
        import platform
        system = platform.system()

        if system == "Windows":
            # Try to get Windows Downloads folder
            try:
                import winreg
                sub_key = r"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders"
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, sub_key) as key:
                    downloads = winreg.QueryValueEx(key, "{374DE290-123F-4565-9164-39C4925E467B}")[0]
                    if os.path.isdir(downloads):
                        return downloads
            except Exception:
                pass
            # Fallback for Windows
            return os.path.join(os.path.expanduser("~"), "Downloads")

        elif system == "Darwin":
            # macOS
            return os.path.join(os.path.expanduser("~"), "Downloads")

        else:
            # Linux/Unix - check XDG user dirs
            try:
                import subprocess
                result = subprocess.run(
                    ["xdg-user-dir", "DOWNLOAD"],
                    capture_output=True, text=True, timeout=2
                )
                if result.returncode == 0 and result.stdout.strip():
                    path = result.stdout.strip()
                    if os.path.isdir(path):
                        return path
            except Exception:
                pass
            # Fallback for Linux
            return os.path.join(os.path.expanduser("~"), "Downloads")

    def _create_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 16, 20, 16)
        form = QGridLayout()
        form.setColumnStretch(1, 1)
        form.setHorizontalSpacing(14)
        form.setVerticalSpacing(8)
        layout.addLayout(form)

        def add_section(title):
            label = QLabel(title)
            label.setStyleSheet("font-weight: 600; font-size: 13pt;")
            row = form.rowCount()
            if row > 1:
                form.setRowMinimumHeight(row, 10)
                row += 1
            form.addWidget(label, row, 0, 1, 2)

        def add_row(name, *widgets, stretch=False):
            row = form.rowCount()
            if name:
                form.addWidget(QLabel(name), row, 0)
            line = QHBoxLayout()
            line.setSpacing(8)
            for widget in widgets:
                line.addWidget(widget, 1 if stretch and widget is widgets[0] else 0)
            if not stretch:
                line.addStretch()
            form.addLayout(line, row, 1)

        def add_button(text, handler):
            button = QPushButton(text)
            button.setAutoDefault(False)
            button.clicked.connect(lambda: handler())
            return button

        add_section("Appearance")
        self.theme_combo = QComboBox()
        self.theme_combo.addItems(["System", "Light", *DARK_THEMES])
        self.theme_combo.setCurrentIndex(max(0, self.theme_combo.findText(self.db.get_setting("theme", "System"))))
        add_row("Theme", self.theme_combo)
        self.font_spin = QSpinBox()
        self.font_spin.setRange(6, 24)
        self.font_spin.setValue(getattr(self.app, 'font_size', 12))
        add_row("Font size", self.font_spin)

        add_section("Notifications")
        self.popups_combo = QComboBox()
        for text, value in (("Off", "off"), ("For the inbox", "inbox"), ("For all folders", "all")):
            self.popups_combo.addItem(text, value)
        self.popups_combo.setCurrentIndex(max(0, self.popups_combo.findData(self.db.get_setting("popups", "off"))))
        add_row("Desktop popups for new mail", self.popups_combo, add_button("Test", self._test_popup))

        add_section("Writing")
        self.autosave_check = QCheckBox("Save automatically while writing")
        self.autosave_check.setChecked(self.db.get_setting("autosave_drafts", "1") == "1")
        add_row("Drafts", self.autosave_check)
        self.spelling_check = QCheckBox("Underline mistakes")
        self.spelling_check.setChecked(self.db.get_setting("spell_check", "1") == "1")
        self._own_words = None  # Only set if the user changed them
        add_row("Spelling", self.spelling_check, add_button("My Words...", self._edit_words))
        self.undo_send_combo = QComboBox()
        for text, value in (("Off", "0"), ("5 seconds", "5"), ("10 seconds", "10"), ("20 seconds", "20"),
                            ("30 seconds", "30")):
            self.undo_send_combo.addItem(text, value)
        self.undo_send_combo.setCurrentIndex(max(0, self.undo_send_combo.findData(
            self.db.get_setting("undo_send_seconds", str(DEFAULT_SECONDS)))))
        add_row("Time to undo sending", self.undo_send_combo)

        add_section("Files")
        self.save_dir_edit = QLineEdit(self.db.get_setting("default_save_directory", "")
                                       or self._get_default_downloads_dir())
        add_row("Downloads folder", self.save_dir_edit, add_button("Browse...", self._browse_save_dir), stretch=True)

        add_section("AI assistants")
        self.assistant_check = QCheckBox("While Mailbench is open")
        self.assistant_check.setChecked(self.app.assistant_access.is_on)
        copy_button = add_button("Copy Setup Command", self._copy_assistant_command)
        copy_button.setEnabled(self.assistant_check.isChecked())
        self.assistant_check.toggled.connect(copy_button.setEnabled)
        add_row("Let them read my email", self.assistant_check)
        add_row("Connect Claude Code", copy_button)
        note = QLabel("They can also save drafts, but not send or delete.\n"
                      "What they read goes to the company behind them.")
        if not assistant_access.is_available():
            self.assistant_check.setEnabled(False)
            copy_button.setEnabled(False)
            note.setText("This needs Python 3.11 or newer.")
        form.addWidget(note, form.rowCount(), 1)

        add_section("Desktop")
        add_row("App launcher", add_button("Install", self._install_launcher),
                add_button("Remove", self._remove_launcher))
        from mailbench.launcher import can_be_default
        if can_be_default():
            add_row("Default mail app", add_button("Use Mailbench", self._make_default))

        add_section("Updates")
        add_row(f"Version {__version__}", add_button("Check for Updates",
                                                     lambda: self.app.check_for_updates_now(self)))

        layout.addStretch()
        layout.addSpacing(12)

        # Buttons
        btn_box = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel
        )
        btn_box.accepted.connect(self._save)
        btn_box.rejected.connect(self.reject)
        layout.addWidget(btn_box)

    def _edit_words(self):
        """Let the user change the words they added to the dictionary."""
        words = spelling.get_words(self.db) if self._own_words is None else self._own_words
        text, ok = QInputDialog.getMultiLineText(
            self, "My Words", "Words that are spelled correctly, one on each line:", "\n".join(words))
        if ok:
            self._own_words = text.split()

    def _copy_assistant_command(self):
        """Copy the command that connects Claude Code."""
        try:
            QApplication.clipboard().setText(self.app.assistant_access.setup_command())
        except OSError as e:
            QMessageBox.warning(self, "AI Assistants", f"The key for assistants can't be saved: {e}")
            return
        QMessageBox.information(
            self, "AI Assistants", "The command is copied. Save the settings, then run it once in a terminal to connect "
            "Claude Code.\n\nIt has a private key for your email in it, so don't share it.")

    def _test_popup(self):
        """Show a popup, to check that the desktop allows them."""
        if not self.app._popups.show("Mailbench", "Popups for new mail look like this."):
            QMessageBox.warning(self, "Popups", "This desktop doesn't support popups from Mailbench.")

    def _browse_save_dir(self):
        """Browse for save directory."""
        initial = self.save_dir_edit.text()
        if not os.path.isdir(initial):
            initial = os.path.expanduser("~")
        new_dir = QFileDialog.getExistingDirectory(self, "Select Default Save Directory", initial)
        if new_dir:
            self.save_dir_edit.setText(new_dir)

    def _save(self):
        """Save settings."""
        save_dir = self.save_dir_edit.text().strip()
        if not os.path.isdir(save_dir):
            QMessageBox.warning(self, "Settings", "The downloads folder doesn't exist.")
            return

        font_size = self.font_spin.value()
        self.db.set_setting("font_size", str(font_size))
        if hasattr(self.app, 'font_size'):
            self.app.font_size = font_size
            if hasattr(self.app, '_apply_font_size'):
                self.app._apply_font_size()

        # Save theme
        theme = self.theme_combo.currentText()
        self.db.set_setting("theme", theme)
        if hasattr(self.app, '_apply_theme_setting'):
            self.app._apply_theme_setting(theme)

        self.db.set_setting("default_save_directory", save_dir)
        self.db.set_setting("autosave_drafts", "1" if self.autosave_check.isChecked() else "0")
        self.db.set_setting("popups", self.popups_combo.currentData())
        self.db.set_setting("undo_send_seconds", self.undo_send_combo.currentData())
        self.db.set_setting("spell_check", "1" if self.spelling_check.isChecked() else "0")
        if self._own_words is None:
            spelling.apply(self.db)
        else:
            spelling.set_words(self.db, self._own_words)

        self.db.set_setting(assistant_access.SETTING, "1" if self.assistant_check.isChecked() else "0")
        problem = self.app.assistant_access.apply_setting()
        if problem:
            QMessageBox.warning(self, "AI Assistants", problem)

        self.accept()

    def _install_launcher(self):
        """Install desktop launcher."""
        from mailbench.launcher import create_launcher, uses_desktop
        if create_launcher():
            text = "Desktop launcher installed"
            if sys.platform == "win32":
                text = ("Mailbench is on the desktop now. Drop files on it to email them." if uses_desktop() else
                        "Mailbench is in the Start menu now. To email files, right-click them and choose "
                        "Send to > Mailbench.")
            elif sys.platform == "darwin":
                text += (". To email files, right-click them in the Finder and choose "
                         "Quick Actions > Email with Mailbench.")
            QMessageBox.information(self, "Success", text)
        else:
            QMessageBox.warning(self, "Error", "Failed to install launcher. Help > Show Log File has the reason.")

    def _make_default(self):
        """Open email links in Mailbench."""
        from mailbench.launcher import make_default
        if make_default():
            QMessageBox.information(self, "Success", "Mailbench is the default mail app now.")
        else:
            QMessageBox.warning(self, "Error", "Mailbench couldn't be made the default mail app. "
                                               "Help > Show Log File has the reason.")

    def _remove_launcher(self):
        """Remove desktop launcher."""
        from mailbench.launcher import remove_launcher
        if remove_launcher():
            QMessageBox.information(self, "Success", "Desktop launcher removed")
        else:
            QMessageBox.warning(self, "Error", "No launcher found to remove")
