"""Offline tests of BCC, saving all attachments, printing, mail folders, undo and the spell check."""

import copy
import os
import tempfile
import unittest
from unittest import mock

from tests.test_review_fixes import (  # noqa: F401 (sets up Qt first)
    CANCEL, NO, YES, WindowTestCase, _tmp, answers, qapp, spin, tearDownModule, wait
)
from PySide6.QtCore import QPoint, Qt
from PySide6.QtPrintSupport import QPrinter
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QFileDialog, QInputDialog, QMessageBox

from mailbench import printing, spelling
from mailbench.bdic import make_bdic, read_words
from mailbench.kerio_client import KerioError, SyncManager
from mailbench.opened_files import new_path

FOLDERS = [
    {"id": "in", "name": "INBOX", "type": "FMail", "subType": "FSubInbox", "parentId": "root"},
    {"id": "del", "name": "Deleted Items", "type": "FMail", "subType": "FSubDeletedItems", "parentId": "root"},
    {"id": "work", "name": "Work", "type": "FMail", "subType": "FSubNone", "parentId": "root"},
    {"id": "talks", "name": "Presentations", "type": "FMail", "subType": "FSubNone", "parentId": "root"},
    {"id": "sub", "name": "Old", "type": "FMail", "subType": "FSubNone", "parentId": "talks"},
]


class FakeServer:
    """Keeps mails in folders. A mail gets a new ID when it moves, like on the real server."""

    def __init__(self):
        self.calls = []
        self.folders = copy.deepcopy(FOLDERS)
        self.mails = {"A": "in", "B": "in", "C": "in", "W1": "work", "W2": "work"}
        self.stuck = False  # Whether moving does nothing
        self.config = mock.Mock(email="me@x.com", display_name="", server="server")

    def sent(self, method):
        return [params for name, params in self.calls if name == method]

    def call(self, method, params=None, timeout=30):
        self.calls.append((method, copy.deepcopy(params)))
        if method == "Folders.get":
            return {"list": copy.deepcopy(self.folders)}
        if method == "Folders.create":
            self.folders.append({"id": "new", "subType": "FSubNone", **params["folders"][0]})
        elif method == "Folders.set":
            for change in params["folders"]:
                next(f for f in self.folders if f["id"] == change["id"]).update(change)
        elif method == "Folders.removeByType":
            assert not [m for m, folder in self.mails.items() if folder in params["ids"]], "Mails would be lost"
            self.folders = [f for f in self.folders if f["id"] not in params["ids"]]
        elif method == "Mails.get":
            mails = [{"id": m, "subject": m, "from": {"address": "a@x.com"}, "receiveDate": "20260105T0900+0000"}
                     for m, folder in self.mails.items() if folder in params["folderIds"]]
            return {"list": mails, "totalItems": len(mails)}
        elif method == "Mails.move":
            result = []
            for i, mail in enumerate(params["ids"]):
                if mail not in self.mails:
                    return {"errors": [{"message": "Not found"}]}
                if not self.stuck:
                    del self.mails[mail]
                    self.mails[mail + "'"] = params["folder"]
                result.append({"inputIndex": i, "id": mail + "'"})
            return {"errors": [], "result": result}
        return {}


class ServerTestCase(WindowTestCase):
    def setUp(self):
        super().setUp()
        self.server = FakeServer()
        self.account_id = self.window._current_account_id
        self.window.kerio_pool._sessions[self.account_id] = self.server
        self.window.connected_accounts.add(self.account_id)
        self.window._current_folder_id = None
        self.window._folder_panel.set_account(self.account_id, "me", "me@x.com", True)
        with mock.patch.object(SyncManager, "fetch_message_body"):
            self.window._load_folders(self.account_id)
            self.wait_for_ids("A", "B", "C")
        patcher = mock.patch.object(SyncManager, "fetch_message_body")
        patcher.start()
        self.addCleanup(patcher.stop)
        self.window.show()
        spin(0.1)

    def shown(self):
        model = self.window._message_model
        return sorted(model.get_message_at(row).item_id for row in range(model.rowCount()))

    def wait_for_ids(self, *ids):
        wait(lambda: self.shown() == sorted(ids))

    def select(self, *ids):
        model, view = self.window._message_model, self.window._message_list
        view.clearSelection()
        for row in range(model.rowCount()):
            if model.get_message_at(row).item_id in ids:
                view.selectionModel().select(model.index(row), view.selectionModel().SelectionFlag.Select)

    def names(self):
        return [item.text() for item in self.window._folder_panel._folder_items.values()]


class UndoTests(ServerTestCase):
    def bar(self):
        return self.window._undo_bar

    def test_undo_deleting(self):
        self.select("B")
        self.window._delete_messages()
        wait(lambda: self.bar().isVisible())
        self.assertEqual(self.bar().label.text(), "Message deleted")
        self.assertEqual(self.server.mails["B'"], "del")
        self.wait_for_ids("A", "C")
        self.bar().button.click()
        self.assertFalse(self.bar().isVisible())
        self.wait_for_ids("A", "B''", "C")
        self.assertEqual(self.server.mails["B''"], "in")
        self.assertEqual(self.window._current_message_id, "B''")
        self.window._undo_move()  # Only once
        self.assertEqual(self.window._statusbar.currentMessage(), "Nothing to undo")

    def test_undo_moving_several_with_the_keyboard(self):
        self.select("A", "C")
        self.window._move_to_folder("work")
        wait(lambda: self.bar().isVisible())
        self.assertEqual(self.bar().label.text(), "2 messages moved to Work")
        self.bar().hide()  # The shortcut works longer than the button
        self.window.activateWindow()
        self.window._message_list.setFocus()
        spin(0.1)
        QTest.keyClick(self.window._message_list, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
        self.wait_for_ids("A''", "B", "C''")

    def test_undo_a_failed_move(self):
        self.select("A")
        self.window._delete_messages()
        wait(lambda: self.bar().isVisible())
        del self.server.mails["A'"]  # Removed by another program
        self.window._undo_move()
        wait(lambda: "Failed" in self.window._statusbar.currentMessage())
        self.assertEqual(self.window._statusbar.currentMessage(), "Moved back 0 messages. Failed: Kerio Error -1: Not found")

    def test_nothing_to_undo_when_the_move_failed(self):
        del self.server.mails["A"]
        self.select("A")
        self.window._move_to_folder("work")
        wait(lambda: "Move failed" in self.window._statusbar.currentMessage())
        self.assertFalse(self.bar().isVisible())
        self.assertIsNone(self.window._last_move)


class DeleteTests(ServerTestCase):
    def delete(self, *ids):
        self.select(*ids)
        warnings = []
        with answers(YES), mock.patch.object(QMessageBox, "warning", lambda *args: warnings.append(args[2])):
            self.window._delete_messages()
            wait(lambda: self.window._statusbar.currentMessage().endswith("not deleted") or warnings
                 or "Delete failed" in self.window._statusbar.currentMessage()
                 or not set(ids) & set(self.shown()))
            spin(0.1)
        return warnings

    def test_trash_is_found_during_a_sync(self):
        self.window.db.clear_folders(self.account_id)
        self.delete("B")
        self.assertEqual(self.server.mails["B'"], "del")
        self.assertEqual(self.server.sent("Mails.remove"), [])

    def test_nothing_is_lost_without_a_trash_folder(self):
        self.server.folders = [f for f in self.server.folders if f["id"] != "del"]
        self.window.db.clear_folders(self.account_id)
        self.delete("B")
        self.assertIn("nothing was deleted", self.window._statusbar.currentMessage())
        self.assertEqual(self.shown(), ["A", "B", "C"])
        self.assertEqual(self.server.mails["B"], "in")
        self.assertEqual(self.server.sent("Mails.remove"), [])

    def test_refused_permanent_delete_is_reported(self):
        results = []
        with mock.patch.object(self.server, "call", return_value={"errors": [{"message": "Access denied"}]}):
            self.window.sync_manager.delete_message(self.account_id, "A", hard_delete=True,
                                                    callback=lambda *args: results.append(args))
            wait(lambda: results)
        self.assertEqual(results, [(False, "Kerio Error -1: Access denied")])

    def test_failures_of_several_are_reported(self):
        del self.server.mails["B"]  # Removed by another program
        warning, = self.delete("A", "B", "C")
        self.assertEqual(warning, "1 of 3 messages could not be deleted:\n\nKerio Error -1: Not found")
        self.assertEqual(self.shown(), ["B"])
        self.assertTrue(self.window._undo_bar.isVisible())  # For the others

    def test_failure_of_one_is_reported(self):
        del self.server.mails["B"]
        self.assertEqual(self.delete("B"), [])
        self.assertEqual(self.window._statusbar.currentMessage(), "Delete failed: Kerio Error -1: Not found")


class FolderTests(ServerTestCase):
    def menu(self, folder_id="", name=""):
        menu = self.window._create_folder_menu(self.account_id, folder_id, name)
        self.addCleanup(menu.deleteLater)
        return [action.text() for action in menu.actions() if action.text()]

    def type_names(self, *names):
        names = list(names)
        return mock.patch.object(QInputDialog, "getText", lambda *args, **kwargs: (names.pop(0), True))

    def test_menus(self):
        self.assertEqual(self.menu(), ["New Folder..."])
        self.assertEqual(self.menu("in", "INBOX"), ["New Folder..."])
        self.assertEqual(self.menu("del", "Deleted Items"), ["New Folder...", "Empty Trash"])
        self.assertEqual(self.menu("work", "Work"), ["New Folder...", "Rename...", "Delete..."])
        self.assertEqual(self.menu("talks", "Presentations"), ["New Folder...", "Rename...", "Delete..."])
        self.assertEqual(self.names(), ["INBOX", "Deleted Items", "Old", "Presentations", "Work"])

    def test_menu_opens_beside_the_folders(self):
        panel, asked = self.window._folder_panel, []
        panel.contextMenuRequested.disconnect()
        panel.contextMenuRequested.connect(lambda *args: asked.append(args[1:]))
        for item in (panel._folders_group, panel._account_item, panel._folder_items[f"{self.account_id}:work"]):
            panel._on_context_menu(panel._tree.visualRect(panel._model.indexFromItem(item)).center())
        self.assertEqual(asked, [(self.account_id, "", ""), (self.account_id, "", ""),
                                 (self.account_id, "work", "Work")])

    def test_create_and_rename(self):
        warnings = []
        with self.type_names("work", "Drafts", "Archive", " Plans "), \
                mock.patch.object(QMessageBox, "warning", lambda *args: warnings.append(args[2])):
            self.window._new_folder(self.account_id)
        self.assertEqual(len(warnings), 3, warnings)
        wait(lambda: "Plans" in self.names())
        self.assertEqual(self.server.sent("Folders.create"),
                         [{"folders": [{"name": "Plans", "type": "FMail", "parentId": "root"}]}])
        with self.type_names("Meeting notes"):
            self.window._rename_folder(self.account_id, "work", "Work")
        wait(lambda: "Meeting notes" in self.names())
        self.assertEqual(self.server.sent("Folders.set"), [{"folders": [{"id": "work", "name": "Meeting notes"}]}])

    def test_delete_keeps_the_messages_in_the_trash(self):
        self.window._open_folder(self.account_id, "work")
        self.wait_for_ids("W1", "W2")
        with answers(NO):
            self.window._delete_folder(self.account_id, "work", "Work")
        self.assertEqual(self.server.sent("Folders.removeByType"), [])
        with answers(YES) as asked:
            self.window._delete_folder(self.account_id, "work", "Work")
        self.assertIn("move to Deleted Items", asked[0])
        wait(lambda: "Work" not in self.names())
        self.assertEqual({self.server.mails["W1'"], self.server.mails["W2'"]}, {"del"})
        self.wait_for_ids("A", "B", "C")  # Shows the inbox instead
        self.assertEqual(self.window._current_folder_id, "in")

    def test_deleting_never_loses_messages(self):
        errors = []

        def delete(folder_id):
            self.window.sync_manager.delete_mail_folder(self.account_id, folder_id, "del",
                                                        lambda success, error: errors.append((success, error)))
        delete("talks")
        wait(lambda: len(errors) == 1)
        self.assertIn("other folders in it", errors[0][1])
        self.server.stuck = True
        delete("work")
        wait(lambda: len(errors) == 2)
        self.assertIn("could not be moved", errors[1][1])
        self.assertEqual(self.server.sent("Folders.removeByType"), [])

    def test_folder_types(self):
        kind = self.window.sync_manager.get_folder_type
        self.assertEqual([kind(f) for f in FOLDERS], ["inbox", "trash", "custom", "custom", "custom"])
        self.assertEqual(kind({"name": "Gesendet", "subType": "FSubSentItems"}), "sent")
        self.assertEqual(kind({"name": "Trash", "subType": "FSubNone"}), "trash")
        self.assertEqual(kind({"name": "Sent Items"}), "sent")  # Servers that don't tell


class OutboxTests(ServerTestCase):
    def setUp(self):
        super().setUp()
        self.window.db.set_setting("undo_send_seconds", "30")
        self.sent, self.answers = [], []

        def send(callback=None, **message):
            self.sent.append(message)
            self.answers.append(callback)

        patcher = mock.patch.object(self.window.sync_manager, "send_message", send)
        patcher.start()
        self.addCleanup(patcher.stop)

    def write(self, subject="Hello"):
        self.window._show_compose()
        widget = self.window._compose_widget
        wait(lambda: widget.body_edit._ready)
        widget.to_edit.setText("Ann <ann@x.com>")
        widget._add_bcc()
        self.assertFalse(widget.bcc_edit.isHidden())
        self.assertTrue(widget._bcc_btn.isHidden())
        widget.bcc_edit.setText("boss@x.com")
        widget.subject_edit.setText(subject)
        widget._attachments = [{"name": "a.txt", "content": b"abc"}]
        widget._update_attachments_display()
        self.type_text(widget, "The text")
        return widget

    def test_undo_brings_everything_back(self):
        self.write()._send()
        self.assertIsNone(self.window._compose_widget)
        bar = self.window._outbox._bar
        self.assertTrue(bar.isVisible())
        self.assertEqual(self.sent, [])
        bar.button.click()
        widget = self.window._compose_widget
        wait(lambda: widget.body_edit._ready)
        spin(0.2)
        self.assertEqual((widget.to_edit.text(), widget.bcc_edit.text(), widget.subject_edit.text()),
                         ("Ann <ann@x.com>", "boss@x.com", "Hello"))
        self.assertEqual(widget._attachments, [{"name": "a.txt", "content": b"abc"}])
        self.assertIn("The text", widget.body_edit.toHtmlSync())
        self.assertTrue(widget._has_changes())
        self.assertFalse(self.window._outbox.is_busy)
        widget._send()
        self.window._outbox.send_held()
        self.assertEqual(len(self.sent), 1)
        self.assertEqual((self.sent[0]["to"], self.sent[0]["bcc"]), (["Ann <ann@x.com>"], ["boss@x.com"]))
        self.assertIn("The text", self.sent[0]["body"])
        self.assertFalse(bar.isVisible())
        self.answers[0](True, None)
        self.assertEqual(self.window._statusbar.currentMessage(), "Message sent")

    def test_sends_after_the_time_and_before_the_next(self):
        self.write("One")._send()
        self.write("Two")._send()
        self.assertEqual([m["subject"] for m in self.sent], ["One"])
        self.window._outbox._timer.start(10)
        wait(lambda: len(self.sent) == 2)
        self.window._outbox.undo()  # Too late
        self.assertIsNone(self.window._compose_widget)
        self.assertNotIn("editor", self.sent[1])

    def test_failed_message_comes_back(self):
        self.write("One")._send()
        self.window._outbox.send_held()
        other = self.write("Two")
        warnings = []
        with mock.patch.object(QMessageBox, "warning", lambda *args: warnings.append(args[2])):
            self.answers[0](False, "Quota reached")
        self.assertEqual(warnings, ["Failed to send: Quota reached"])
        self.assertIs(self.window._compose_widget, other)  # Not replaced
        window, = self.window._message_windows
        self.assertEqual(window._compose_widget.subject_edit.text(), "One")
        with answers(CANCEL) as asked:
            window.close()
        self.assertEqual((len(asked), window.isVisible()), (1, True))

    def test_message_that_may_have_been_sent(self):
        self.write("One")._send()
        self.window._outbox.send_held()
        warnings = []
        with mock.patch.object(QMessageBox, "warning", lambda *args: warnings.append(args[2])):
            self.answers[0](None, "Read timed out")
        self.assertIn("It may have been", warnings[0])
        widget = self.window._compose_widget
        wait(lambda: widget.body_edit._ready)
        with answers(NO) as asked:
            widget._send()
        self.assertIn("may have been sent already", asked[0])
        self.assertFalse(self.window._outbox.is_busy)
        with answers(YES):
            widget._send()
        self.window._outbox.send_held()
        self.assertEqual(len(self.sent), 2)
        with mock.patch.object(QMessageBox, "warning"):
            self.answers[1](False, "Quota reached")  # Certain this time
        widget = self.window._compose_widget
        wait(lambda: widget.body_edit._ready)
        with answers(NO) as asked:
            widget._send()
        self.assertEqual(asked, [])
        self.assertTrue(self.window._outbox.is_busy)

    def test_closing_sends_first(self):
        self.write()._send()
        window = self.window
        with mock.patch.object(QMessageBox, "warning"):
            failing = mock.patch.object(window.sync_manager, "send_message",
                                        lambda callback, **message: window.after(0, lambda: callback(False, "No")))
            with failing:
                self.assertFalse(window._confirm_close())
        self.assertEqual(window._compose_widget.subject_edit.text(), "Hello")
        wait(lambda: window._compose_widget.body_edit._ready)
        window._compose_widget._send()
        with mock.patch.object(window.sync_manager, "send_message",
                               lambda callback, **message: window.after(0, lambda: callback(True, None))):
            self.assertTrue(window._confirm_close())
        self.assertFalse(window._outbox.is_busy)


class SaveAllTests(ServerTestCase):
    def save(self, names, download, folder=None):
        self.folder = folder or tempfile.mkdtemp(dir=_tmp.name)
        self.server.download_attachment = download
        files = [{"name": name, "url": f"/{i}", "size": 3} for i, name in enumerate(names)]
        self.warnings = []
        with mock.patch.object(QFileDialog, "getExistingDirectory", lambda *args: self.folder), \
                mock.patch.object(QMessageBox, "warning", lambda *args: self.warnings.append(args[2])):
            self.window._show_attachments(files)
            self.window._preview_header.attachments.save_all_button.click()
            wait(lambda: "Saved" in self.window._statusbar.currentMessage())

    def read(self):
        result = {}
        for name in os.listdir(self.folder):
            with open(os.path.join(self.folder, name), "rb") as f:
                result[name] = f.read()
        return result

    def test_saves_all_without_replacing_files(self):
        folder = tempfile.mkdtemp(dir=_tmp.name)
        with open(os.path.join(folder, "a.txt"), "wb") as f:
            f.write(b"mine")
        self.save(["a.txt", "a.txt", "../b.pdf"], lambda url, name: url.encode(), folder)
        self.assertEqual(self.read(), {"a.txt": b"mine", "a (2).txt": b"/0", "a (3).txt": b"/1", "_b.pdf": b"/2"})
        self.assertEqual(self.warnings, [])

    def test_tells_what_failed(self):
        def download(url, name):
            if name == "bad.txt":
                raise KerioError("Gone")
            return b"x"
        self.save(["good.txt", "bad.txt"], download)
        self.assertEqual(self.read(), {"good.txt": b"x"})
        self.assertIn("bad.txt: Kerio Error -1: Gone", self.warnings[0])

    def test_button_only_for_several_files(self):
        area = self.window._preview_header.attachments
        self.window._show_attachments([{"name": "a.txt"}])
        self.assertTrue(area.save_all_button.isHidden())
        self.window._show_attachments([{"name": "a.txt"}, {"name": "b.txt"}])
        self.assertFalse(area.save_all_button.isHidden())

    def test_new_path(self):
        self.assertTrue(new_path("/nowhere", "..").endswith("attachment"))
        self.assertLessEqual(len(os.path.basename(new_path("/nowhere", "é" * 300 + ".pdf")).encode()), 200)


class PrintTests(WindowTestCase):
    MESSAGE = {"subject": "Plans <b>", "sender_name": "Ann", "sender_email": "ann@x.com",
               "date_received": "20260105T0900+0000"}

    def test_document(self):
        body = ('<html><body class="x"><p>New</p><script>bad()</script><img src="https://x.com/i.png">'
                '<blockquote type="cite">Quoted</blockquote></body></html>')
        details = {"to": "Bob <bob@x.com>", "body": body, "body_type": "html", "attachments": [{"name": "a&b.pdf"}]}
        page = printing.document(self.MESSAGE, details, False)
        for text in ("Plans &lt;b&gt;", "Ann &lt;ann@x.com&gt;", "Bob &lt;bob@x.com&gt;", "a&amp;b.pdf", "Quoted"):
            self.assertIn(text, page)
        for text in ("<script", "https://x.com/i.png", "<details", "<b>CC</b>"):
            self.assertNotIn(text, page)
        self.assertLess(page.index('class="mailbench-header"'), page.index("<p>New"))
        self.assertIn("https://x.com/i.png", printing.document(self.MESSAGE, details, True))
        self.assertIn("1 &lt; 2", printing.document(self.MESSAGE, {"body": "1 < 2", "body_type": "text"}, False))

    def test_file_names(self):
        self.assertEqual(printing.pdf_name("Re: a/b\\c?  d."), "Re a b c d.pdf")
        self.assertEqual(printing.pdf_name(""), "Email.pdf")

    def test_pdf_and_printer(self):
        page = printing.document(self.MESSAGE, {"body": "Hello", "body_type": "text"}, False)
        folder = tempfile.mkdtemp(dir=_tmp.name)
        printer = QPrinter()
        printing.prepare(printer)
        printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
        printer.setOutputFileName(os.path.join(folder, "printer.pdf"))
        for name, target in (("file.pdf", os.path.join(folder, "file.pdf")), ("printer.pdf", printer)):
            with self.subTest(name):
                done = []
                printing.PrintJob(self.window, page, target, done.append)
                wait(lambda: done, 30)
                self.assertEqual(done, [True])
                with open(os.path.join(folder, name), "rb") as f:
                    self.assertEqual(f.read(5), b"%PDF-")

    def test_wide_email_fits_the_page(self):
        body = '<table width="1500"><tr><td style="white-space: nowrap">' + "wide " * 200 + "</td></tr></table>"
        page = printing.document(self.MESSAGE, {"body": body, "body_type": "html"}, False)
        done, zoom = [], []
        job = printing.PrintJob(self.window, page, os.path.join(_tmp.name, "wide.pdf"), done.append)
        original = job._print

        def look(*_):
            view, job._print = job._view, original
            view.page().runJavaScript("document.body.style.zoom", 1, lambda value: (zoom.append(value), original()))

        job._print = look
        wait(lambda: done, 30)
        self.assertEqual((done, zoom), ([True], ["0.4"]))

    def test_failure_is_reported(self):
        done = []
        printing.PrintJob(self.window, "<p>x</p>", os.path.join(_tmp.name, "missing", "x.pdf"), done.append)
        wait(lambda: done, 30)
        self.assertEqual(done, [False])


class SpellingTests(WindowTestCase):
    def right_click(self, widget, word, add=False):
        """Type a word at the top and right-click on it. Returns the word if it's misspelled, and the menu."""
        editor = widget.body_edit
        editor._run_js('document.getElementById("editor").innerHTML = ""')
        editor.setFocus()
        spin(0.1)
        QTest.keyClicks(editor.focusProxy(), word + " is ")
        spin(0.4)
        QTest.mouseClick(editor.focusProxy(), Qt.MouseButton.RightButton, pos=QPoint(18, 16))
        wait(QApplication.activePopupWidget)
        menu = QApplication.activePopupWidget()
        texts, actions = [action.text() for action in menu.actions()], menu.actions()
        misspelled = editor.lastContextMenuRequest().misspelledWord()
        if add:
            next(action for action in actions if action.text().startswith("Add")).trigger()
        menu.close()
        spin(0.1)
        return misspelled, texts

    def test_corrections_and_own_words(self):
        self.window.show()
        widget = self.compose()
        widget.resize(700, 500)
        widget.show()
        widget.raise_()
        spin(0.3)
        self.right_click(widget, "warmup")  # Checking the first word takes longer
        for word in ("walked", "websites", "unhappy"):
            self.assertEqual(self.right_click(widget, word)[0], "", word)
        word, texts = self.right_click(widget, "recieve")
        self.assertEqual(word, "recieve")
        self.assertEqual(texts[0], "receive")
        self.assertIn("Add “recieve” to Dictionary", texts)
        self.assertEqual(texts[texts.index("Add “recieve” to Dictionary") + 1], "")

        self.assertEqual(self.right_click(widget, "Mailbenchy", add=True)[0], "Mailbenchy")
        self.assertEqual(spelling.get_words(self.window.db), ["Mailbenchy"])
        spin(0.5)
        self.assertEqual(self.right_click(widget, "Mailbenchy")[0], "")
        self.assertEqual(self.right_click(widget, "recieve")[0], "recieve")

        self.window.db.set_setting("spell_check", "0")
        spelling.apply(self.window.db)
        spin(0.3)
        self.assertEqual(self.right_click(widget, "recieve")[0], "")

    def test_dictionary_file(self):
        words = {**read_words("2\nbake/D\nbaker\nbake/G\nécole/S\n"), **{chr(97 + i) + "x": "" for i in range(20)}}
        self.assertEqual(words["bake"], "DG")
        content = make_bdic(words, "SFX D Y 1\nSFX D 0 d e # comment\nREP 1\nREP a b_c\nTRY abc\n")
        self.assertEqual(content[:4], b"BDic")
        self.assertIn(b"AF DG\0", content)
        self.assertIn(b"a\0b c\0", content)
        with self.assertRaises(ValueError):
            make_bdic({})


if __name__ == "__main__":
    unittest.main()
