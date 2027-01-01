"""Offline tests: temporary database, no keyring, no mail server.

Run with: venv/bin/python -m unittest discover -s tests -t . -v
"""

import contextlib
import gc
import http.server
import os
import tempfile
import threading
import time
import unittest
from unittest import mock

_tmp = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)  # Windows can't delete files in use
os.environ["XDG_CONFIG_HOME"] = _tmp.name
os.environ["QT_QPA_PLATFORM"] = "offscreen"
os.environ["QTWEBENGINE_DICTIONARIES_PATH"] = os.path.join(_tmp.name, "dictionaries")
os.environ.setdefault("QTWEBENGINE_CHROMIUM_FLAGS", "--disable-gpu")

from PySide6.QtCore import QEvent, Qt
from PySide6.QtGui import QDragEnterEvent, QDragMoveEvent, QDropEvent
from PySide6.QtWidgets import QApplication, QMessageBox

from mailbench import app as app_module
from mailbench.addresses import format_address, is_valid_address, parse_email_address, split_addresses
from mailbench.database import Database
from mailbench.html_safety import sanitize_html
from mailbench.kerio_client import KerioConnectionPool, SyncManager
from mailbench.views.compose import ComposeWidget
from mailbench.views.widgets import COUNT_ROLE

qapp = QApplication.instance() or QApplication([])
YES, NO = QMessageBox.StandardButton.Yes, QMessageBox.StandardButton.No
CANCEL, DISCARD = QMessageBox.StandardButton.Cancel, QMessageBox.StandardButton.Discard


def wait(condition, timeout=10):
    end = time.time() + timeout
    while not condition():
        if time.time() > end:
            raise AssertionError("Timed out")
        qapp.processEvents()
        time.sleep(0.005)


@contextlib.contextmanager
def answers(*replies):
    """Answer question dialogs with the replies in turn. Yields the list of questions asked.

    Not a Mock, as those keep the widgets passed to them, which crashes PySide later.
    """
    asked = []

    def question(parent, title, text, *args):
        asked.append(text)
        return replies[min(len(asked), len(replies)) - 1]

    with mock.patch.object(QMessageBox, "question", question):
        yield asked


@contextlib.contextmanager
def warnings():
    """Collect the texts of warning dialogs."""
    shown = []
    with mock.patch.object(QMessageBox, "warning", lambda parent, title, text, *args: shown.append(text)):
        yield shown


def destroy(widget):
    """Delete a widget right away, as browser pages must be gone before Qt exits."""
    widget.deleteLater()
    qapp.sendPostedEvents(None, QEvent.Type.DeferredDelete)


def tearDownModule():
    for widget in qapp.topLevelWidgets():
        destroy(widget)
    gc.collect()


def spin(seconds):
    end = time.time() + seconds
    wait(lambda: time.time() > end, seconds + 5)


class AddressTests(unittest.TestCase):
    def test_names_with_commas_survive(self):
        text = ", ".join([format_address("Smith, John", "js@x.com"), format_address("Ann", "ann@x.com")])
        self.assertEqual([parse_email_address(a) for a in split_addresses(text)],
                         [("Smith, John", "js@x.com"), ("Ann", "ann@x.com")])

    def test_quotes_and_separators(self):
        name = 'A "B"; \\C'
        self.assertEqual(parse_email_address(format_address(name, "a@x.com")), (name, "a@x.com"))
        self.assertEqual(split_addresses("a@x.com; b@x.com,,"), ["a@x.com", "b@x.com"])

    def test_unquoted_comma_is_rejected_not_guessed(self):
        self.assertEqual([is_valid_address(a) for a in split_addresses("Smith, John <js@x.com>")], [False, True])


class SanitizeTests(unittest.TestCase):
    def test_removes_active_content(self):
        for html in ('<img src="x" onerror="a(\'b\')">', '<img/onerror=a()>', '<svg/onload=a()>',
                     '<script>a()</script >', '<p>x</p><script>a()', '<style>body{}'):
            cleaned = sanitize_html(html).lower()
            for bad in ("onerror", "onload", "<script", "<style", "a("):
                self.assertNotIn(bad, cleaned, html)


class WindowTestCase(unittest.TestCase):
    def setUp(self):
        path = os.path.join(tempfile.mkdtemp(dir=_tmp.name), "test.db")
        for patcher in (
            mock.patch.object(app_module, "Database", lambda: Database(path)),
            mock.patch.object(Database, "_get_password", return_value=""),
            mock.patch.object(Database, "_set_password"),
            # A plain function, as Qt crashes when connecting signals to a Mock
            mock.patch.object(app_module.MailbenchWindow, "_check_for_updates", lambda self: None),
            mock.patch.object(app_module.MailbenchWindow, "_load_accounts", lambda self: None),  # Stay offline
        ):
            patcher.start()
            self.addCleanup(patcher.stop)
        self.window = app_module.MailbenchWindow()
        self.window._refresh_timer.stop()
        self.window.db.set_setting("undo_send_seconds", "0")
        self.window.db.save_account("Me", "me@x.com", "server", "me", "")
        self.window._current_account_id = self.window.db.get_accounts()[0]["id"]
        self.window._current_folder_id = "f"
        self.addCleanup(self.destroy_windows)

    def destroy_windows(self):
        # Let pending timers run first, as PySide crashed later on when this was left out
        spin(0.1)
        for window in self.window._message_windows + [self.window]:
            destroy(window)
        self.window.sync_manager.shutdown()
        self.window = None

    def compose(self, **kwargs):
        widget = ComposeWidget(self.window, self.window.db, self.window.sync_manager,
                               self.window._current_account_id, **kwargs)
        wait(lambda: widget.body_edit._ready)
        spin(0.1)
        self.addCleanup(destroy, widget)
        return widget

    def type_text(self, widget, text="hello"):
        widget.body_edit._run_js(
            f'document.getElementById("editor").focus(); document.execCommand("insertText", false, "{text}")')
        spin(0.2)


class ComposeTests(WindowTestCase):
    def reply(self, body, **kwargs):
        return {"from_name": "Smith, John", "from_email": "js@x.com", "subject": "Hi", "date": "",
                "to": '"Me, Myself" <me@x.com>, "Doe, Ann" <ann@x.com>', "cc": "bob@x.com, ann@x.com",
                "body": body, "body_type": "html", **kwargs}

    def test_quoted_mail_cannot_run_scripts_or_track(self):
        hits = []

        class Handler(http.server.BaseHTTPRequestHandler):
            def do_GET(self):
                hits.append(self.path)
                self.send_response(200)
                self.end_headers()

            def log_message(self, *args):
                pass

        server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        threading.Thread(target=server.serve_forever, daemon=True).start()
        self.addCleanup(server.server_close)
        self.addCleanup(server.shutdown)
        url = f"http://127.0.0.1:{server.server_port}"
        body = (f'<p>quoted</p><img src="{url}/pixel"><script>fetch("{url}/script")</script>'
                f'<img src="data:x" onerror="fetch(\'{url}/handler\')">')

        # Also with sanitizing off, as the editor itself must not run scripts
        for sanitize in (sanitize_html, lambda html: html):
            for kind in ("reply_to", "forward"):
                with mock.patch("mailbench.views.compose.sanitize_html", sanitize):
                    widget = self.compose(**{kind: self.reply(body)})
                widget.show()
                spin(1)
                self.assertEqual(hits, [])
                html = widget.body_edit.toHtmlSync()
                self.assertIn("quoted", html)
                self.assertIn("/pixel", html)  # Still sent to the recipient

        widget = self.compose(reply_to=self.reply(body, allow_remote_images=True))
        widget.show()
        wait(lambda: hits)
        spin(0.5)
        self.assertEqual(set(hits), {"/pixel"})

    def test_editor_still_works(self):
        widget = self.compose()
        self.type_text(widget, "abc")
        widget.body_edit._run_js('document.execCommand("selectAll")')
        widget._toggle_bold()
        spin(0.2)
        self.assertRegex(widget._style_body(widget.body_edit.toHtmlSync()), r"<b>abc</b>|font-weight: bold")

    def test_reply_all_recipients(self):
        widget = self.compose(reply_to=self.reply("x", reply_all=True))
        self.assertEqual(widget.to_edit.text(), '"Smith, John" <js@x.com>')
        self.assertEqual(widget.cc_edit.text(), '"Doe, Ann" <ann@x.com>, bob@x.com')

    def test_sends_once_and_can_retry(self):
        widget = self.compose(reply_to=self.reply("x"))
        sent = []
        with mock.patch.object(self.window.sync_manager, "send_message", lambda **kw: sent.append(kw)), \
                warnings() as shown:
            widget._send()
            widget._send()
            self.assertEqual(len(sent), 1)
            self.assertFalse(widget._send_btn.isEnabled())
            self.assertEqual(sent[0]["to"], ['"Smith, John" <js@x.com>'])

            sent[0]["callback"](False, "server error")
            self.assertEqual(shown, ["Failed to send: server error"])
            self.assertTrue(widget._send_btn.isEnabled())
            widget._send()
            self.assertEqual(len(sent), 2)

            widget._set_sending(False)
            widget.to_edit.setText("Smith, John <js@x.com>")
            widget._send()
            self.assertEqual(len(sent), 2)

    def test_asks_before_sending_twice(self):
        widget = self.compose(reply_to=self.reply("x"))
        sent = []
        with mock.patch.object(self.window.sync_manager, "send_message", lambda **kw: sent.append(kw)), \
                warnings() as shown:
            widget._send()
            sent[0]["callback"](None, "Read timed out")
            self.assertIn("It may have been", shown[0])
            with answers(NO) as asked:
                widget._send()
            self.assertEqual((len(asked), len(sent)), (1, 1))
            self.assertTrue(widget._send_btn.isEnabled())
            with answers(YES):
                widget._send()
            self.assertEqual(len(sent), 2)

    def test_draft_survives_new_message_and_close(self):
        self.window._show_compose()
        draft = self.window._compose_widget
        wait(lambda: draft.body_edit._ready)
        spin(0.1)
        with answers(CANCEL) as asked:
            self.assertFalse(draft._has_changes())
            self.type_text(draft)
            self.window._new_message()
            self.assertIs(self.window._compose_widget, draft)
            self.assertFalse(self.window.close())
            self.assertEqual(len(asked), 2)
            self.assertFalse(draft._closing)
        with answers(DISCARD):
            self.window._new_message()
            self.assertIsNot(self.window._compose_widget, draft)

    def test_cancelled_close_leaves_drafts_usable(self):
        self.window._show_compose()
        first = self.window._compose_widget
        first.subject_edit.setText("one")
        message_window = app_module.MessageWindow(self.window, {"item_id": "A", "subject": "A"}, {"body": ""})
        self.window._message_windows.append(message_window)
        message_window.show()
        message_window._show_compose()
        message_window._compose_widget.subject_edit.setText("two")
        with answers(DISCARD, CANCEL):
            self.assertFalse(self.window._confirm_close())
        self.assertFalse(first._closing)
        with answers(CANCEL):
            self.assertFalse(message_window.close())


class MessageTests(WindowTestCase):
    def setUp(self):
        super().setUp()
        self.fetches = []
        self.window.sync_manager.fetch_message_body = \
            lambda account_id, item_id, callback=None: self.fetches.append((item_id, callback))
        self.window._append_messages([
            {"item_id": i, "sender_email": f"{i}@x.com", "subject": s}
            for i, s in (("A", "apple"), ("B", "banana"), ("C", "apple pie"))])
        self.model = self.window._message_model

    def answer(self, index):
        item_id, callback = self.fetches[index]
        callback(True, {"item_id": item_id, "body": f"body {item_id}", "body_type": "text",
                        "to": "", "cc": "", "attachments": []}, None)

    def test_reply_never_uses_another_message(self):
        with mock.patch.object(self.window, "_show_compose") as show:
            self.window._on_message_clicked(self.model.index(0))
            self.answer(0)
            self.window._on_message_clicked(self.model.index(1))
            for action in (self.window._reply, self.window._reply_all, self.window._forward):
                action()
            show.assert_not_called()

            self.answer(1)
            self.answer(0)  # Late response for the previous message
            self.assertEqual(self.window._pending_read_item_id, "B")
            self.window._reply()
            reply = show.call_args.kwargs["reply_to"]
            self.assertEqual((reply["from_email"], reply["body"]), ("B@x.com", "body B"))

    def test_double_click_waits_for_the_right_body(self):
        self.window._on_message_clicked(self.model.index(0))
        self.answer(0)
        self.window._on_message_clicked(self.model.index(1))
        self.window._on_message_double_clicked(self.model.index(1))
        self.assertEqual(self.window._message_windows, [])
        self.answer(-1)
        self.assertEqual(self.window._message_windows[0].full_data["body"], "body B")

    def test_failed_body_shows_reason(self):
        self.window._on_message_clicked(self.model.index(0))
        with mock.patch.object(self.window._preview_body, "setHtml") as set_html:
            self.fetches[0][1](False, "Timed <out>", None)
        self.assertIn("Timed &lt;out&gt;", set_html.call_args.args[0])

    def test_filtered_count(self):
        status = self.window._statusbar.currentMessage
        self.window._search_box.edit.setText("apple")
        self.assertEqual(status(), "2 of 3 messages")
        self.window._on_message_moved(True, None, "A")
        self.assertEqual(status(), "1 of 2 messages")
        self.window._search_box.edit.clear()
        self.assertEqual(status(), "2 messages")


class ConnectTests(WindowTestCase):
    def test_failed_connection_shows_reason(self):
        with warnings() as shown, mock.patch.object(
                self.window.kerio_pool, "connect", side_effect=Exception("Invalid user name or password.")):
            self.window._connect_account(self.window._current_account_id)
            wait(lambda: shown)
        self.assertEqual(shown, ["Invalid user name or password."])
        self.assertEqual(self.window._statusbar.currentMessage(), "Connection failed: Invalid user name or password.")
        self.assertEqual(self.window.connected_accounts, set())


class DragTests(WindowTestCase):
    def setUp(self):
        super().setUp()
        self.account_id = self.window._current_account_id
        self.calls = []
        self.answer = {}
        session = mock.Mock(call=lambda method, params=None: self.calls.append((method, params)) or self.answer)
        self.window.kerio_pool._sessions[self.account_id] = session
        self.window._append_messages([{"item_id": i, "sender_email": "a@x.com", "subject": i} for i in "ABC"])
        self.panel = self.window._folder_panel
        self.panel.set_account(self.account_id, "me", "me@x.com")
        for folder_id, name, is_base in (("f", "Deleted Items", True), ("inbox", "INBOX", True),
                                         ("work", "Work", False)):
            self.panel.add_folder(self.account_id, folder_id, name, is_base_folder=is_base)
        self.panel.set_account_expanded(True)
        self.panel.select_folder(self.account_id, "f")
        self.window.show()
        spin(0.1)
        self.tree = self.panel._tree

    def drag(self, target, rows=(0,), drop=True):
        """Drag messages over a folder or item as Qt does. Returns if it was accepted."""
        item = self.panel._folder_items.get(f"{self.account_id}:{target}") if isinstance(target, str) else target
        position = self.tree.visualRect(self.panel._model.indexFromItem(item)).center()
        model = self.window._message_model
        self.mime = model.mimeData([model.index(row) for row in rows])
        arguments = (Qt.DropAction.MoveAction, self.mime, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
        qapp.sendEvent(self.tree.viewport(), QDragEnterEvent(position, *arguments))
        move = QDragMoveEvent(position, *arguments)
        qapp.sendEvent(self.tree.viewport(), move)
        if drop and move.isAccepted():
            qapp.sendEvent(self.tree.viewport(), QDropEvent(position, *arguments))
        return move.isAccepted()

    def moved(self):
        return sorted((params["ids"][0], params["folder"]) for method, params in self.calls if method == "Mails.move")

    def test_dropping_messages_moves_them(self):
        self.assertTrue(self.drag("inbox", rows=(0, 2)))
        wait(lambda: self.window._message_model.total_count() == 1)
        self.assertEqual(self.moved(), [("A", "inbox"), ("C", "inbox")])
        self.assertEqual(self.window._statusbar.currentMessage(), "1 messages")
        self.assertFalse(self.tree._drop_index.isValid())

    def test_only_other_folders_accept_messages(self):
        for target in ("f", self.panel._account_item, self.panel._folders_group):
            self.assertFalse(self.drag(target))
        self.assertEqual(self.moved(), [])

    def test_right_clicked_folder_accepts_messages(self):
        inbox = self.panel._folder_items[f"{self.account_id}:inbox"]
        self.tree.setCurrentIndex(self.panel._model.indexFromItem(inbox))  # As a right click does
        self.assertFalse(self.drag("f"))
        self.assertTrue(self.drag("inbox"))
        wait(self.moved)
        self.assertEqual(self.moved(), [("A", "inbox")])

    def test_closed_group_opens_while_dragging(self):
        self.panel.set_folders_expanded(False)
        self.drag(self.panel._folders_group, drop=False)
        wait(self.panel.is_folders_expanded)
        self.assertTrue(self.drag("work"))
        wait(self.moved)
        self.assertEqual(self.moved(), [("A", "work")])

    def test_failed_move_keeps_the_message(self):
        self.answer = {"errors": [{"message": "Access denied"}]}
        self.drag("inbox")
        wait(lambda: "Access denied" in self.window._statusbar.currentMessage())
        self.assertEqual(self.window._message_model.total_count(), 3)


class UnreadBadgeTests(WindowTestCase):
    def setUp(self):
        super().setUp()
        self.account_id = self.window._current_account_id
        self.window.connected_accounts.add(self.account_id)
        self.inbox = [self.mail("b"), self.mail("a", seen=True)]
        self.tells_unread = True
        self.work_unread = 7
        self.window.kerio_pool._sessions[self.account_id] = mock.Mock(call=self.call)
        for folder_id, name in (("in", "INBOX"), ("work", "Work")):
            self.window.db.save_folder(self.account_id, folder_id, name,
                                       folder_type="inbox" if folder_id == "in" else "custom")
        self.button = self.window._module_switcher._buttons["mail"]

    def mail(self, item_id, seen=False, sender="a@x.com"):
        return {"id": item_id, "receiveDate": "20260105T0900+0000", "isSeen": seen, "from": {"address": sender}}

    def call(self, method, params=None):
        if method == "Folders.get":
            inbox = {"id": "in", "name": "INBOX"}
            if self.tells_unread:
                inbox["messageUnread"] = sum(not m["isSeen"] for m in self.inbox)
            return {"list": [{"id": "work", "name": "Work", "messageUnread": self.work_unread}, inbox]}
        if method == "Mails.set":
            for change in params["mails"]:
                next(m for m in self.inbox if m["id"] == change["id"])["isSeen"] = change["isSeen"]
        if method != "Mails.get":
            return {}
        found = self.inbox if params["folderIds"] == ["in"] else []
        return {"list": [dict(m) for m in found[:params["query"]["limit"]]], "totalItems": len(found)}

    def open_folder(self, folder_id):
        self.window._load_messages(self.account_id, folder_id)
        wait(lambda: not self.window._messages_loading)

    def expect(self, badge):
        wait(lambda: self.button._badge == badge)
        self.assertEqual(self.button._badge, badge)

    def test_new_mail_while_the_inbox_is_open(self):
        self.open_folder("in")
        self.expect("1")
        self.inbox.insert(0, self.mail("new"))
        self.window._auto_check_mail()
        self.expect("2")
        self.assertEqual(self.button.toolTip(), "Mail (2 unread)")
        self.button.grab()

    def test_new_message_text_follows_reading(self):
        status = self.window.statusBar()
        self.open_folder("in")
        wait(lambda: not self.window._messages_loading)
        self.window._full_check_mail()
        spin(0.3)
        for number in ("1", "2", "3"):
            self.inbox.insert(0, self.mail(f"new{number}"))
        self.window._auto_check_mail()
        wait(lambda: status.currentMessage() == "3 new messages")
        # Read here
        self.window._pending_read_item_id = "new1"
        self.window._mark_current_as_read()
        self.assertEqual(status.currentMessage(), "2 new messages")
        # Read in another program
        next(m for m in self.inbox if m["id"] == "new2")["isSeen"] = True
        self.window._auto_check_mail()
        wait(lambda: status.currentMessage() == "1 new message")
        # Other texts stay
        status.showMessage("Saved: a.pdf")
        next(m for m in self.inbox if m["id"] == "new3")["isSeen"] = True
        self.window._auto_check_mail()
        wait(lambda: not self.window._new_ids)
        self.assertEqual(status.currentMessage(), "Saved: a.pdf")
        # Deleted
        self.inbox.insert(0, self.mail("new4"))
        self.window._auto_check_mail()
        wait(lambda: status.currentMessage() == "1 new message")
        self.inbox.pop(0)
        self.window._full_check_mail()
        wait(lambda: status.currentMessage().endswith(" messages"))

    def test_reading_updates_it(self):
        self.open_folder("in")
        self.expect("1")
        self.window._pending_read_item_id = "b"
        self.window._mark_current_as_read()
        self.expect("")
        self.assertEqual(self.button.toolTip(), "Mail")
        self.window._message_list.setCurrentIndex(self.window._message_model.index(0))
        self.window._mark_messages(is_read=False)
        self.expect("1")

    def test_other_folders_and_modules(self):
        self.open_folder("work")
        self.expect("1")
        self.window._module_switcher._buttons["tasks"].click()
        self.inbox.insert(0, self.mail("new"))
        self.window._auto_check_mail()
        self.expect("2")
        self.button.click()
        self.assertEqual(self.button._badge, "2")

    def test_new_mail_in_another_folder(self):
        def shown(folder_id):
            return self.window._folder_panel._folder_items[f"{self.account_id}:{folder_id}"].data(COUNT_ROLE)

        self.open_folder("in")
        self.work_unread = 0
        self.window._load_folders(self.account_id)
        wait(lambda: self.window._folder_panel._folder_items and shown("work") == 0)
        self.assertEqual((shown("in"), shown("work")), (1, 0))
        self.work_unread = 1
        self.window._auto_check_mail()
        wait(lambda: shown("work") == 1)
        self.assertEqual((shown("in"), shown("work")), (1, 1))
        self.assertEqual(self.button._badge, "1")  # Only counts the inbox
        # Loading the folders again keeps it
        items = self.window._folder_panel._folder_items
        before = items[f"{self.account_id}:work"]
        self.window._load_folders(self.account_id)
        wait(lambda: items.get(f"{self.account_id}:work") and items[f"{self.account_id}:work"] is not before)
        self.assertEqual(shown("work"), 1)

    def test_old_unread_messages_count(self):
        self.inbox = [self.mail(str(i), seen=i < 150) for i in range(153)]
        self.open_folder("work")
        self.expect("3")

    def test_server_without_unread_counts(self):
        self.tells_unread = False
        self.inbox = [self.mail(str(i)) for i in range(100)]
        self.open_folder("work")
        self.expect("99+")

    def test_blocked_senders_do_not_count(self):
        self.window._junk_folder_id = "junk"
        self.inbox.insert(0, self.mail("spam", sender="spam@bad.com"))
        with mock.patch.object(self.window.blocklist_manager, "is_blocked",
                               lambda sender: (sender == "spam@bad.com", "email")):
            self.open_folder("work")
            self.expect("1")

    def test_late_answers_are_ignored(self):
        answers = []
        with mock.patch.object(self.window.sync_manager, "count_unread", lambda *args: answers.append(args[-1])):
            self.window._update_unread_badge()
            self.window._update_unread_badge()
        answers[1](True, None, 2)
        answers[0](True, None, 5)
        self.assertEqual(self.button._badge, "2")


class ContactTests(WindowTestCase):
    CONTACT = {"item_id": "c1", "common_name": "Ann Doe", "first_name": "Ann", "last_name": "Doe",
               "nickname": "Annie", "title": "Dr", "company": "X", "notes": "important",
               "website": "x.com", "birthday": "19800131T000000+0000",
               "email_addresses": [{"address": "ann@x.com", "type": "EmailOther"}],
               "phone_numbers": [{"number": "1", "type": "TypeMobile"}]}

    def edit(self, change):
        saves = []
        self.window._contact_detail.saveRequested.disconnect()
        self.window._contact_detail.saveRequested.connect(saves.append)
        self.window.contacts_manager.sync_contacts = lambda folder, cb: cb(True, None, [dict(self.CONTACT)])
        self.window._load_contacts_folder("f")
        panel, detail = self.window._contacts_panel, self.window._contact_detail
        panel._contact_list.setCurrentIndex(panel._contact_model.index(0))
        detail.set_contact(panel.get_selected_contact())
        detail._enter_edit_mode()
        change(detail)
        detail._save_contact()
        return saves

    def test_only_changes_are_saved(self):
        self.assertEqual(self.edit(lambda d: None), [])
        self.assertEqual(self.edit(lambda d: d._company_edit.setText("Y")), [{"company": "Y", "item_id": "c1"}])
        self.assertEqual(self.edit(lambda d: d._birthday_edit.setText("1981-02-03")),
                         [{"birthday": "19810203T000000+0000", "item_id": "c1"}])
        self.assertEqual(self.edit(lambda d: d._notes_edit.clear()), [{"notes": "", "item_id": "c1"}])
        with warnings():
            self.assertEqual(self.edit(lambda d: d._birthday_edit.setText("3 Feb")), [])

    def test_types_are_kept(self):
        saves = self.edit(lambda d: d._phone_editor._widgets[-1][0].setText("2"))
        self.assertEqual(saves[0]["phone_numbers"],
                         [{"number": "1", "type": "TypeMobile"}, {"number": "2", "type": "work"}])
        self.assertNotIn("email_addresses", saves[0])

    def test_request_and_local_copy(self):
        class Session:
            calls = []
            result = {}

            def call(self, method, params=None):
                self.calls.append((method, params))
                return self.result

        pool = KerioConnectionPool()
        pool._sessions[1] = session = Session()
        manager = SyncManager(pool, None)
        self.addCleanup(manager.shutdown)
        results = []
        manager.update_contact(1, "c1", {"company": "Y"}, lambda *a: results.append(a))
        wait(lambda: results)
        self.assertEqual(session.calls, [("Contacts.set", {"contacts": [{"id": "c1", "companyName": "Y"}]})])

        session.result = {"errors": [{"message": "Read only"}]}
        manager.update_contact(1, "c1", {"company": "Z"}, lambda *a: results.append(a))
        wait(lambda: len(results) == 2)
        self.assertEqual(results, [(True, None), (False, "Read only")])

        contacts = self.window.contacts_manager
        contacts._account_id = self.window._current_account_id
        self.window.db.save_contact(contacts._account_id, "f", "c1", common_name="Ann", notes="important")
        self.window.sync_manager.update_contact = lambda a, i, changes, cb: cb(True, None)
        contacts.update_contact("c1", {"company": "Y", "email_addresses": []})
        saved = contacts.get_contact("c1")
        self.assertEqual((saved["company"], saved["notes"], saved["email_addresses"]), ("Y", "important", "[]"))


if __name__ == "__main__":
    unittest.main()
