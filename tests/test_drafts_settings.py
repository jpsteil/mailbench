"""Tests for drafts, settings, popups, the log file and opened attachments. Everything stays offline."""

import logging
import os
import shutil
import stat
import tempfile
import threading
import time
import unittest
from datetime import datetime, timedelta, timezone
from pathlib import Path
from unittest import mock

from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import QApplication, QDialog, QMessageBox, QPushButton, QSystemTrayIcon

from mailbench import app as app_module
from mailbench import log as log_module
from mailbench import theme
from mailbench.dialogs.dialogs import SettingsDialog
from mailbench.kerio_client import KerioError
from mailbench.opened_files import OpenedFiles
from mailbench.version import __version__
from tests.test_review_fixes import (  # noqa: F401
    CANCEL, DISCARD, NO, YES, WindowTestCase, answers, spin, tearDownModule, wait, warnings
)

SAVE = QMessageBox.StandardButton.Save
# The windows in the tests have this turned off
AUTOMATIC_CHECK = app_module.MailbenchWindow._check_for_updates


class DraftTests(WindowTestCase):
    def setUp(self):
        super().setUp()
        self.account_id = self.window._current_account_id
        self.window.connected_accounts.add(self.account_id)
        self.window.db.save_folder(self.account_id, "d", "Drafts", folder_type="drafts")
        self.mails = {}  # What is on the server
        self.sent = []
        self.error = None
        self.delay = 0
        self.number = 0
        self.session = mock.Mock(call=self.call)
        self.session.config.server = "mail.x"
        self.session.config.email = "me@x.com"
        self.session.config.display_name = ""
        self.session.upload_attachment = lambda name, content, *args: (f"up-{name}", None)
        self.session.download_attachment = lambda url, name: b"file"
        self.window.kerio_pool._sessions[self.account_id] = self.session

    def call(self, method, params=None, timeout=30):
        if method == "Mails.create":
            time.sleep(self.delay)
            if self.error:
                raise self.error
            mail = params["mails"][0]
            if any("@" not in r["address"] for r in mail["to"]):
                return {"errors": [{"message": "Invalid address"}]}
            if mail.get("send"):
                self.sent.append(mail)
                return {"result": [{"id": "sent"}]}
            self.number += 1
            self.mails[f"m{self.number}"] = mail
            return {"result": [{"inputIndex": 0, "id": f"m{self.number}"}]}
        if method == "Mails.remove":
            for item_id in params["ids"]:
                self.mails.pop(item_id, None)
        return {}

    def compose(self, **kwargs):
        self.window._show_compose(**kwargs)
        widget = self.window._compose_widget
        wait(lambda: widget.body_edit._ready)
        spin(0.1)
        return widget

    def autosave(self, widget):
        number = self.number
        widget._autosave()
        wait(lambda: self.number > number and not widget._saving)

    def test_autosave_keeps_one_copy(self):
        widget = self.compose()
        widget._autosave()
        spin(0.3)
        self.assertEqual(self.mails, {})  # Nothing was written yet
        widget.subject_edit.setText("Plan")
        self.type_text(widget, "first")
        self.autosave(widget)
        self.assertIn("Saved ", widget._draft_label.text())
        self.type_text(widget, "second")
        self.autosave(widget)
        (item_id, mail), = self.mails.items()
        self.assertEqual((item_id, mail["subject"], mail["folderId"]), ("m2", "Plan", "d"))
        self.assertNotIn("send", mail)
        self.assertIn("second", mail["displayableParts"][0]["content"])
        widget._autosave()
        spin(0.3)
        self.assertEqual(self.number, 2)  # Nothing changed
        widget._closing = True

    def test_half_typed_address(self):
        widget = self.compose()
        widget.to_edit.setText("ann@x.com, bo")
        self.autosave(widget)
        self.assertEqual([r["address"] for r in self.mails["m1"]["to"]], ["ann@x.com"])
        widget._closing = True

    def test_can_be_turned_off(self):
        self.window.db.set_setting("autosave_drafts", "0")
        widget = self.compose()
        widget.subject_edit.setText("x")
        widget._autosave()
        spin(0.3)
        self.assertEqual(self.mails, {})
        widget._closing = True

    def test_sending_removes_it(self):
        widget = self.compose()
        widget.to_edit.setText("ann@x.com")
        self.delay = 0.3
        widget._autosave()
        wait(lambda: widget._saving)
        widget._send()  # While it is being saved
        wait(lambda: self.window._compose_widget is None)
        self.assertEqual(len(self.sent), 1)
        self.assertEqual(self.mails, {})

    def test_failed_sending_keeps_it(self):
        widget = self.compose()
        widget.to_edit.setText("ann@x.com")
        self.autosave(widget)
        self.error = KerioError("Quota reached")
        with warnings() as shown:
            widget._send()
            wait(lambda: shown)
        self.assertEqual(list(self.mails), ["m1"])
        widget._closing = True

    def test_closing(self):
        widget = self.compose()
        widget.subject_edit.setText("one")
        with answers(CANCEL):
            self.assertFalse(widget.confirm_discard())
        with answers(SAVE):
            widget._discard()
        self.assertIsNone(self.window._compose_widget)
        self.assertEqual([m["subject"] for m in self.mails.values()], ["one"])

        widget = self.compose()
        widget.subject_edit.setText("two")
        self.autosave(widget)
        with answers(DISCARD):
            widget._discard()
        wait(lambda: len(self.mails) == 1)
        self.assertEqual([m["subject"] for m in self.mails.values()], ["one"])

    def test_stays_open_if_it_can_not_be_saved(self):
        widget = self.compose()
        widget.subject_edit.setText("one")
        self.error = KerioError("Quota reached")
        with answers(SAVE), warnings() as shown:
            self.assertFalse(widget.confirm_discard())
        self.assertIn("Quota reached", shown[0])
        self.assertTrue(widget.isEnabled())
        self.assertFalse(widget._closing)
        widget._closing = True

    def test_no_copies_without_an_id(self):
        widget = self.compose()
        with mock.patch.object(self.window.sync_manager, "create_draft", return_value=None) as create:
            for subject in ("a", "b", "c"):
                widget.subject_edit.setText(subject)
                widget._autosave()
                wait(lambda: widget._saving)
                wait(lambda: not widget._saving)
        self.assertEqual(create.call_count, 1)
        self.assertIn("Draft not saved", widget._draft_label.text())
        widget._closing = True

    def test_continue_a_draft(self):
        self.mails["old"] = {}
        window = self.window
        window._load_messages(self.account_id, "d")
        window._display_messages([{"item_id": "old", "subject": "Plan", "sender_email": "me@x.com"}])
        data = {"item_id": "old", "body": "<p>Hello</p>", "body_type": "html", "to": "ann@x.com", "cc": "",
                "bcc": "boss@x.com", "attachments": [{"name": "a.pdf", "url": "/a", "size": 4}]}
        with mock.patch.object(window.sync_manager, "fetch_message_body",
                               lambda account_id, item_id, callback: callback(True, data)):
            window._on_message_double_clicked(window._message_model.index(0))
        widget = window._compose_widget
        wait(lambda: widget.body_edit._ready and widget._attachments[0]["content"])
        spin(0.2)
        self.assertEqual(widget.subject_edit.text(), "Plan")
        self.assertFalse(widget.bcc_edit.isHidden())
        self.assertFalse(widget._has_changes())
        self.type_text(widget, "More")
        self.autosave(widget)
        (item_id, mail), = self.mails.items()
        self.assertEqual(item_id, "m1")
        self.assertEqual(mail["bcc"], [{"address": "boss@x.com"}])
        self.assertEqual([a["name"] for a in mail["attachments"]], ["a.pdf"])
        self.assertIn("Hello", mail["displayableParts"][0]["content"])
        widget._send()
        wait(lambda: self.sent)
        self.assertEqual(self.sent[0]["bcc"], [{"address": "boss@x.com"}])
        wait(lambda: not self.mails)


class SettingsTests(WindowTestCase):
    def test_saved_and_applied(self):
        folder = tempfile.mkdtemp()
        self.addCleanup(os.rmdir, folder)
        dialog = SettingsDialog(self.window, self.window.db, self.window)
        self.assertEqual(dialog.popups_combo.currentData(), "off")
        self.assertTrue(dialog.autosave_check.isChecked())
        dialog.popups_combo.setCurrentIndex(dialog.popups_combo.findData("all"))
        dialog.autosave_check.setChecked(False)
        dialog.save_dir_edit.setText("/does/not/exist")
        with warnings() as shown:
            dialog._save()
        self.assertEqual(len(shown), 1)
        self.assertEqual(dialog.result(), 0)
        dialog.save_dir_edit.setText(folder)
        dialog._save()
        self.assertEqual(dialog.result(), QDialog.DialogCode.Accepted)
        again = SettingsDialog(self.window, self.window.db, self.window)
        self.assertEqual((again.popups_combo.currentData(), again.autosave_check.isChecked(),
                          again.save_dir_edit.text()), ("all", False, folder))

    def test_access_for_assistants(self):
        access = self.window.assistant_access
        self.assertFalse(access.is_on)
        applied = []
        with mock.patch.object(access, "apply_setting", lambda: applied.append(access.is_on) or ""), \
                mock.patch("mailbench.assistant_access.is_available", return_value=True), \
                mock.patch.object(QMessageBox, "information"):
            for on in (True, False):
                dialog = SettingsDialog(self.window, self.window.db, self.window)
                self.addCleanup(dialog.deleteLater)
                self.assertEqual(dialog.assistant_check.isChecked(), not on)
                button = next(b for b in dialog.findChildren(QPushButton) if b.text() == "Copy Setup Command")
                dialog.assistant_check.setChecked(on)
                self.assertEqual(button.isEnabled(), on)
                button.click()
                dialog.save_dir_edit.setText("/")
                dialog._save()
        self.assertEqual(applied, [True, False])
        self.assertIn(access.get_key(), QApplication.clipboard().text())

    def test_menus_are_readable_on_windows(self):
        """Windows gives menus its own text color, so they must not depend on it."""
        window = self.window
        self.addCleanup(QApplication.styleHints().unsetColorScheme)
        self.addCleanup(window._apply_theme_setting, "Light")
        menu_bar = window.menuBar()
        menu = menu_bar.actions()[0].menu()
        with mock.patch("sys.platform", "win32"):
            for setting, text in (("Dark", "#000000"), ("Light", "#ffffff"), ("Dark", "#000000")):
                window._apply_theme_setting(setting)
                self.assertEqual(theme.is_dark(), setting == "Dark")
                for widget in (menu_bar, menu):
                    palette = widget.palette()
                    for role in (QPalette.ColorRole.WindowText, QPalette.ColorRole.ButtonText, QPalette.ColorRole.Text):
                        palette.setColor(role, QColor(text))
                    widget.setPalette(palette)
                    widget.ensurePolished()
                    image = widget.grab().toImage()
                    colors = [image.pixelColor(x, y).lightness()
                              for x in range(image.width()) for y in range(image.height())]
                    background = max(set(colors), key=colors.count)
                    strongest = max(colors) if setting == "Dark" else min(colors)
                    self.assertGreater(abs(strongest - background), 150, (setting, widget))


class UpdateTests(WindowTestCase):
    def check(self, latest, reply=NO):
        """Click the button in the settings, and get the dialogs shown."""
        shown = []
        dialog = SettingsDialog(self.window, self.window.db, self.window)
        dialog.show()
        self.addCleanup(dialog.deleteLater)
        button = next(b for b in dialog.findChildren(QPushButton) if b.text() == "Check for Updates")
        with mock.patch("mailbench.version.get_pypi_version", lambda: latest), \
                mock.patch.object(QMessageBox, "information", lambda parent, title, text: shown.append(text)), \
                mock.patch.object(self.window, "_run_upgrade") as upgrade, \
                warnings() as failed, answers(reply) as asked:
            button.click()
            wait(lambda: shown or failed or asked)
        dialog.hide()
        self.assertFalse(self.window._checking_updates)
        return shown, failed, asked, upgrade.call_count

    def test_up_to_date(self):
        shown, failed, asked, upgrades = self.check(__version__)
        self.assertIn(__version__, shown[0])
        self.assertEqual((failed, asked, upgrades), ([], [], 0))
        self.assertIsNone(self.window._update_btn)

    def test_offline(self):
        shown, failed, asked, _ = self.check(None)
        self.assertEqual((shown, len(failed), asked), ([], 1, []))

    def test_new_version(self):
        _, _, asked, upgrades = self.check("99.0.0")
        self.assertIn("99.0.0", asked[0])
        self.assertEqual(upgrades, 0)
        self.assertIn("99.0.0", self.window._update_btn.text())
        self.assertEqual(self.check("99.0.1", YES)[3], 1)
        self.assertIn("99.0.1", self.window._update_btn.text())
        self.window._upgrade_result = (True, "")
        self.assertIn("Restart", self.check("99.0.1")[0][0])

    def check_by_itself(self, latest):
        """Run the check that happens every hour, with an answer that takes a while."""
        answer = threading.Event()
        answered = []

        def get_version():
            answer.wait(5)
            return latest

        with mock.patch("mailbench.version.get_pypi_version", get_version), \
                mock.patch.object(self.window, "after", lambda ms, callback: answered.append(callback)):
            AUTOMATIC_CHECK(self.window)
            spin(0.05)
            self.assertEqual(answered, [])
            answer.set()
            wait(lambda: answered)
        answered[0]()
        return self.window._update_btn.text() if self.window._update_btn else None

    def test_automatic_check(self):
        self.assertIsNone(self.check_by_itself(__version__))
        self.assertIsNone(self.check_by_itself(None))
        self.assertIn("99.0.0", self.check_by_itself("99.0.0"))
        self.assertIn("99.0.1", self.check_by_itself("99.0.1"))  # Still checks after finding one
        self.assertIn("99.0.1", self.check_by_itself(None))

    def test_automatic_check_leaves_an_upgrade_alone(self):
        self.check_by_itself("99.0.0")
        button = self.window._update_btn
        button.setText("Upgrading...")
        button.setEnabled(False)
        self.assertEqual(self.check_by_itself("99.0.1"), "Upgrading...")
        button.setEnabled(True)
        self.window._upgrade_result = (False, "")  # A failed one can be tried again
        self.assertIn("99.0.1", self.check_by_itself("99.0.1"))
        self.window._upgrade_result = (True, "")
        self.assertIn("99.0.1", self.check_by_itself("99.0.2"))


class PopupTests(WindowTestCase):
    def setUp(self):
        super().setUp()
        self.account_id = self.window._current_account_id
        self.popups = self.window._popups
        self.shown = []
        self.messages = {}
        for patcher in (
            mock.patch("mailbench.new_mail.DesktopPopups", side_effect=OSError("not here")),
            mock.patch.object(QSystemTrayIcon, "isSystemTrayAvailable", lambda: True),
            mock.patch.object(QSystemTrayIcon, "supportsMessages", lambda: True),
            mock.patch.object(QSystemTrayIcon, "showMessage", lambda tray, title, text, *args:
                              self.shown.append((title, text))),
            mock.patch.object(self.window.sync_manager, "fetch_newest", lambda account_id, folder_id, callback:
                              callback(True, None, self.messages[folder_id])),
        ):
            patcher.start()
            self.addCleanup(patcher.stop)

    def turn_on(self, mode):
        self.window.db.set_setting("popups", mode)
        self.popups.apply_setting()

    def mail(self, subject, minutes_ago=0, read=False, sender="ann@x.com"):
        received = datetime.now(timezone(timedelta(hours=-6))) - timedelta(minutes=minutes_ago)
        return {"item_id": subject, "subject": subject, "sender_name": "Ann", "sender_email": sender,
                "is_read": read, "date_received": f"{received:%Y%m%dT%H%M%S%z}"}

    def check(self, **counts):
        names = {"inbox": "INBOX", "odoo": "Helpdesk - Odoo", "junk": "Junk E-mail"}
        self.popups.check(self.account_id, [
            {"id": key, "name": names[key], "type": "FMail", "messageUnread": unread, "messageCount": total}
            for key, (unread, total) in counts.items()])

    def test_all_folders(self):
        self.turn_on("all")
        self.messages = {"odoo": [self.mail("old", 60), self.mail("seen", read=True)], "junk": [self.mail("spam")]}
        self.check(odoo=(1, 5), junk=(0, 0))
        self.assertEqual(self.shown, [])  # Not for what was there before
        self.messages["odoo"].insert(0, self.mail("Date range"))
        self.check(odoo=(2, 6), junk=(1, 1))
        self.assertEqual(self.shown, [("Ann in Helpdesk - Odoo", "Date range")])
        self.check(odoo=(3, 6), junk=(1, 1))  # Marked as unread
        self.assertEqual(len(self.shown), 1)
        # One was read while another arrived
        self.messages["odoo"].insert(0, self.mail("Next"))
        self.check(odoo=(3, 7), junk=(1, 1))
        self.assertEqual(self.shown[1:], [("Ann in Helpdesk - Odoo", "Next")])

    def test_inbox_only_and_off(self):
        self.messages = {"inbox": [self.mail("a"), self.mail("b")], "odoo": [self.mail("c")]}
        self.check(inbox=(0, 0), odoo=(0, 0))
        self.check(inbox=(2, 2), odoo=(1, 1))
        self.assertEqual(self.shown, [])
        self.turn_on("inbox")
        self.check(inbox=(3, 3), odoo=(2, 2))
        self.assertEqual(self.shown, [("2 new messages", "Ann")])
        self.turn_on("off")
        self.assertIsNone(self.popups._tray)

    def test_blocked_senders(self):
        self.turn_on("all")
        self.messages = {"inbox": [self.mail("a", sender="bad@x.com")]}
        self.check(inbox=(0, 0))
        with mock.patch.object(self.window.blocklist_manager, "is_blocked", return_value=(True, "email")):
            self.check(inbox=(1, 1))
        self.assertEqual(self.shown, [])

    def click_popup(self, *subjects):
        """Get mail in the Odoo folder, newest first, and click on its popup."""
        self.turn_on("all")
        self.messages = {"odoo": [self.mail(subject) for subject in subjects]}
        self.check(odoo=(0, 0))
        self.check(odoo=(len(subjects), len(subjects)))
        self.assertEqual(len(self.shown), 1)
        self.popups._tray.messageClicked.emit()

    def go_online(self):
        """Let the window load and sync folders. Returns the calls, to answer them."""
        self.window.connected_accounts.add(self.account_id)
        manager = self.window.sync_manager
        calls = mock.Mock()
        for name in ("load_messages", "sync_messages", "fetch_message_body"):
            patcher = mock.patch.object(manager, name, getattr(calls, name))
            patcher.start()
            self.addCleanup(patcher.stop)
        return calls

    def selected(self):
        message = self.window._message_list.currentIndex().data()
        self.assertEqual(message.item_id if message else None, self.window._current_message_id)
        return self.window._current_message_id

    def test_click_opens_the_message_in_another_folder(self):
        calls = self.go_online()
        self.click_popup("new")
        account_id, folder_id, on_page, on_done = calls.load_messages.call_args.args
        self.assertEqual((account_id, folder_id), (self.account_id, "odoo"))
        # An even newer one arrived before the click
        on_page([self.mail("newer"), self.mail("new"), self.mail("old", 60)], 3)
        on_done(True, None)
        self.assertEqual(self.selected(), "new")
        # Without showing, and so marking as read, another one first
        self.assertEqual([call.args[1] for call in calls.fetch_message_body.call_args_list], ["new"])

    def test_click_opens_the_newest_of_several(self):
        calls = self.go_online()
        self.click_popup("second", "first")
        calls.load_messages.call_args.args[2]([self.mail("second"), self.mail("first")], 2)
        self.assertEqual(self.selected(), "second")

    def test_click_with_the_folder_open(self):
        calls = self.go_online()
        self.window._current_folder_id = "odoo"
        self.window._display_messages([self.mail("old", 60), self.mail("older", 90)])
        self.window._search_box.edit.setText("old")
        self.click_popup("new")
        calls.load_messages.assert_not_called()
        self.assertEqual(self.window._current_message_id, "old")  # It isn't in the list yet
        calls.sync_messages.call_args.kwargs["callback"](
            True, None, [self.mail("new"), self.mail("old", 60), self.mail("older", 90)], 3)
        self.assertEqual(self.selected(), "new")
        self.assertEqual(self.window._search_box.edit.text(), "")  # It would hide the message

    def test_late_message_does_not_take_over(self):
        calls = self.go_online()
        self.window._current_folder_id = "odoo"
        self.window._display_messages([self.mail("old", 60), self.mail("older", 90)])
        self.click_popup("new")
        self.window._message_list.setCurrentIndex(self.window._message_model.index(1))
        calls.sync_messages.call_args.kwargs["callback"](
            True, None, [self.mail("new"), self.mail("old", 60), self.mail("older", 90)], 3)
        self.assertEqual(self.selected(), "older")

    def test_click_while_writing_keeps_the_message(self):
        calls = self.go_online()
        self.window._show_compose()
        widget = self.window._compose_widget
        self.window._on_module_selected("contacts")
        self.click_popup("new")
        calls.load_messages.assert_not_called()
        self.assertEqual((self.window._current_module, self.window._current_folder_id), ("mail", "f"))
        self.assertIs(self.window._preview_stack.currentWidget(), widget)
        widget._closing = True

    def test_click_while_writing_in_another_window(self):
        calls = self.go_online()
        window = app_module.MessageWindow(self.window, self.mail("a"), {}, False, self.account_id)
        self.window._message_windows.append(window)
        window.show()
        window._show_compose()
        with mock.patch.object(window, "activateWindow") as activate:
            self.click_popup("new")
        activate.assert_called_once()
        calls.load_messages.assert_not_called()
        window._compose_widget._closing = True

    def test_click_while_only_reading_in_another_window(self):
        calls = self.go_online()
        window = app_module.MessageWindow(self.window, self.mail("a"), {}, False, self.account_id)
        self.window._message_windows.append(window)
        window.show()
        self.click_popup("new")
        calls.load_messages.assert_called_once()

    def test_failed_popup_reconnects(self):
        broken, working = mock.Mock(), mock.Mock()
        broken.show.side_effect = OSError("closed")
        with mock.patch("mailbench.new_mail.DesktopPopups", side_effect=[broken, working]), \
                mock.patch("mailbench.new_mail.sys.platform", "linux"):
            self.turn_on("all")
            self.assertFalse(self.popups.show("a", "b"))
            self.assertTrue(self.popups.show("a", "b"))
        broken.close.assert_called_once()
        working.show.assert_called_once_with("a", "b", None)


class LogTests(unittest.TestCase):
    def test_log_file(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        path = Path(folder.name) / "logs" / "mailbench.log"
        logger = logging.getLogger("mailbench")
        with mock.patch("sys.excepthook"), mock.patch("threading.excepthook"):
            log_module.set_up(path)
        handler = logger.handlers[-1]
        self.addCleanup(handler.close)
        self.addCleanup(logger.removeHandler, handler)
        for _ in range(3):
            logger.warning("Failed: %s", "https://mail.x/a?version=1&sid=SECRET&b=2 {'token': 'SECRET', \"password\": \"SECRET\"}")
        text = path.read_text()
        self.assertEqual(text.count("Failed:"), 1)
        self.assertNotIn("SECRET", text)
        self.assertIn("&b=2", text)
        if os.name != "nt":
            self.assertEqual(stat.S_IMODE(path.stat().st_mode), 0o600)


class OpenedFileTests(WindowTestCase):
    def test_deleted_unless_saved_by_the_user(self):
        files = OpenedFiles()
        path = files.add("../../ev:il.pdf", b"x")
        self.assertEqual(os.path.basename(path), "_.._ev_il.pdf")
        self.assertFalse(os.stat(path).st_mode & 0o222)
        long = files.add("ä" * 400 + ".pdf", b"x")
        self.assertTrue(long.endswith(".pdf"))
        self.assertLessEqual(len(os.path.basename(long).encode()), 100)
        changed = files.add("b.txt", b"x")
        os.chmod(changed, 0o600)
        folder = files._folder
        files.delete()
        self.assertFalse(os.path.exists(path) or os.path.exists(long))
        self.assertTrue(os.path.exists(changed))
        os.remove(changed)
        shutil.rmtree(folder)

    def test_web_pages_get_a_warning(self):
        for name in ("Invoice.HTML", "a.htm", "logo.svg", "a.html ."):
            self.assertTrue(self.window._get_attachment_warning(name)[0], name)
        self.assertFalse(self.window._get_attachment_warning("a.pdf")[0])

    def test_old_texts_are_removed(self):
        db = self.window.db
        account_id = self.window._current_account_id
        db.save_message(account_id, "f", "A", subject="Kept", body="TOPSECRETBODY" * 50, body_preview="TOPSECRETBODY")
        db.remove_stored_bodies()
        self.assertEqual(db.get_message_by_item_id("A")["subject"], "Kept")
        self.assertNotIn(b"TOPSECRETBODY", Path(db.db_path).read_bytes())


if __name__ == "__main__":
    unittest.main()
