"""Offline tests of showing the headers of an email."""

import unittest
from unittest import mock

from tests.test_review_fixes import WindowTestCase, qapp, spin, tearDownModule, wait  # noqa: F401 (sets up Qt first)
from PySide6.QtCore import QPoint, Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QMenu

import requests

from mailbench import app as app_module
from mailbench.app import MessageWindow
from mailbench.dialogs.headers_dialog import HeadersDialog
from mailbench.kerio_client import KerioConfig, KerioError, KerioSession, source_path

ITEM = "keriostorage://mail/x.com/me/folder-1/42"
HEADERS = "Return-Path: <a@x.com>\r\nReceived: from a\r\n\tby b\r\nSubject: H\u00e9llo"


class Response:
    def __init__(self, chunks, status=200, content_type="text/plain"):
        self.chunks, self.status, self.read, self.closed = chunks, status, 0, False
        self.headers = {"Content-Type": content_type}

    def __enter__(self):
        return self

    def __exit__(self, *args):
        self.closed = True

    def raise_for_status(self):
        if self.status >= 400:
            raise requests.exceptions.HTTPError(f"{self.status} Error")

    def iter_content(self, size):
        for chunk in self.chunks:
            self.read += 1
            yield chunk


class ReadHeadersTests(unittest.TestCase):
    def setUp(self):
        self.session = KerioSession(KerioConfig("me@x.com", "me", "pw", "mail.x"))
        self.session.token = "T"

    def get(self, *responses):
        self.session.session = mock.Mock()
        self.session.session.get.side_effect = responses
        return self.session.get_message_headers(ITEM)

    def test_address(self):
        self.assertEqual(source_path(ITEM),
                         "/webmail/api/download/source/mail/x.com/me/folder-1/42?target-user=me%40x.com")
        self.assertTrue(source_path("keriostorage://mail/x.com/.public/f/1").endswith("?target-user=%23public%40x.com"))
        for item_id in ("A", "", "keriostorage://mail/x.com/me", "https://evil.com/mail/x/y/z"):
            with self.assertRaises(KerioError):
                source_path(item_id)

    def test_reads_only_the_headers(self):
        raw = HEADERS.encode()
        # The empty line can be split between chunks
        for chunks in ([raw + b"\r\n\r\nBody", b"more"], [raw + b"\r\n\r", b"\nBody", b"more"],
                       [raw.replace(b"\r\n", b"\n") + b"\n\nBody\r\n\r\n", b"more"]):
            response = Response(chunks)
            self.assertEqual(self.get(response), HEADERS.replace("\r\n", "\n"))
            self.assertEqual(response.read, len(chunks) - 1)
            self.assertTrue(response.closed)
        self.assertEqual(self.get(Response([raw])), HEADERS.replace("\r\n", "\n"))  # Without a body
        self.assertEqual(self.get(Response(["Subject: H\u00e9".encode("latin-1") + b"\r\n\r\n"])), "Subject: H\u00e9")

    def test_logs_in_again(self):
        for refused in (Response([], 401), Response([b"<html>"], content_type="text/html")):
            with mock.patch.object(self.session, "_renew", return_value=True) as renew:
                self.assertEqual(self.get(refused, Response([b"A: b\r\n\r\n"])), "A: b")
            renew.assert_called_once_with("T")
        with mock.patch.object(self.session, "_renew", return_value=False), \
                self.assertRaises(requests.exceptions.HTTPError):
            self.get(Response([], 404))


class ShowHeadersTests(WindowTestCase):
    def setUp(self):
        super().setUp()
        self.window._messages_by_id = {i: {"item_id": i, "subject": f"About {i}", "sender_email": "a@x.com",
                                           "date_received": "20260131T091500"} for i in "AB"}
        self.window._message_model.add_messages(list(self.window._messages_by_id.values()))
        self.window.resize(1200, 700)
        self.window.show()
        spin(0.1)
        body = mock.patch.object(self.window.sync_manager, "fetch_message_body")
        body.start()
        self.addCleanup(body.stop)
        patcher = mock.patch.object(self.window.sync_manager, "fetch_message_headers")
        self.fetch = patcher.start()
        self.addCleanup(patcher.stop)

    def click_menu(self, *rows):
        """Right-click selected messages. Returns the menu's texts, after choosing Show Headers if it's there."""
        view = self.window._message_list
        view.clearSelection()
        for row in rows:
            view.selectionModel().select(self.window._message_model.index(row), view.selectionModel().SelectionFlag.Select)
        texts = []

        def choose(menu, *args):
            texts.extend(action.text() for action in menu.actions())
            for action in menu.actions():
                if action.text() == "Show Headers":
                    action.trigger()

        with mock.patch.object(QMenu, "exec_", choose):
            self.window._show_context_menu(QPoint(5, 5))
        return texts

    def test_menu(self):
        self.assertIn("Show Headers", self.click_menu(0))
        self.assertEqual(self.fetch.call_args.args[:2], (self.window._current_account_id, "A"))
        self.fetch.reset_mock()
        self.assertNotIn("Show Headers", self.click_menu(0, 1))
        self.fetch.assert_not_called()

    def test_icon_and_window(self):
        window = self.window
        self.assertFalse(window._headers_action.isEnabled())
        window._on_message_clicked(window._message_model.index(0))
        spin(0.1)
        header = window._preview_header
        button = header.headers_button
        self.assertEqual(button.toolButtonStyle(), Qt.ToolButtonStyle.ToolButtonIconOnly)
        self.assertLess(header.width() - button.geometry().right(), 5)  # Far right
        self.assertEqual(button.geometry().center().y() // 4, header.buttons.geometry().center().y() // 4)
        QTest.mouseClick(button, Qt.MouseButton.LeftButton)
        self.assertEqual(self.fetch.call_args.args[:2], (window._current_account_id, "A"))

        dialog = window.findChild(HeadersDialog)
        self.assertEqual(dialog.windowTitle(), "Headers - About A")
        self.assertFalse(dialog.copy_button.isEnabled())
        answer = self.fetch.call_args.args[2]
        answer(True, "Subject: <b>Hi</b>\nTo: me", None)
        self.assertEqual(dialog.text.toPlainText(), "Subject: <b>Hi</b>\nTo: me")
        dialog.copy_button.click()
        self.assertEqual(QApplication.clipboard().text(), "Subject: <b>Hi</b>\nTo: me")

        dialog.close()
        spin(0.1)
        self.assertIsNone(window.findChild(HeadersDialog))
        answer(True, "late", None)  # Must not crash

    def test_failure(self):
        self.window.show_headers(1, "A", "", self.window)
        dialog = self.window.findChild(HeadersDialog)
        self.fetch.call_args.args[2](False, "Account not connected", None)
        self.assertIn("Account not connected", dialog.text.placeholderText())
        self.assertFalse(dialog.copy_button.isEnabled())

    def test_opened_email(self):
        opened = MessageWindow(self.window, {"item_id": "B", "subject": "About B"}, {"body": "Hi"}, False, 7)
        self.window._message_windows.append(opened)
        opened.show()
        opened._header.headers_button.click()
        self.assertEqual(self.fetch.call_args.args[:2], (7, "B"))
        self.assertIsNotNone(opened.findChild(HeadersDialog))


if __name__ == "__main__":
    unittest.main()
