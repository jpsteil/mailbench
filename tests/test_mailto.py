"""Tests for mailto links and being the default mail app. Everything stays offline and in temporary folders."""

import json
import os
import subprocess
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest import mock
from urllib.parse import quote

from PySide6.QtNetwork import QLocalSocket
from PySide6.QtWidgets import QApplication

from mailbench import launcher, mailto
from mailbench.mailto import MailtoListener, needs_confirmation, parse_mailto, request_from_args, send_to_running
from tests.test_review_fixes import (  # noqa: F401
    CANCEL, NO, YES, WindowTestCase, answers, spin, tearDownModule, wait, warnings
)


class ParseTests(unittest.TestCase):
    def test_fields(self):
        self.assertEqual(
            parse_mailto("MAILTO:a+b@x.com,c@x.com?Subject=Q%26A%20caf%C3%A9&cc=d@x.com&bcc=e@x.com&to=f@x.com"
                         "&body=1%2B1%0D%0Atwo"),
            {"to": "a+b@x.com,c@x.com, f@x.com", "cc": "d@x.com", "bcc": "e@x.com",
             "subject": "Q&A café", "body": "1+1\ntwo", "files": []})

    def test_empty(self):
        fields = parse_mailto("mailto:")
        self.assertEqual(fields.pop("files"), [])
        self.assertEqual(set(fields.values()), {""})

    def test_no_extra_headers(self):
        fields = parse_mailto("mailto:a@x.com%0D%0ABcc:evil@x.com?x=y&subject=a%0Ab")
        self.assertEqual(set(fields), {"to", "cc", "bcc", "subject", "body", "files"})
        self.assertNotIn("\n", fields["to"])
        self.assertEqual(fields["subject"], "a b")

    @unittest.skipIf(sys.platform == "win32", "Only used on Linux")
    def test_files_from_file_managers(self):
        """The formats of nautilus-sendto and xdg-desktop-portal-gtk, which doesn't encode anything."""
        with tempfile.TemporaryDirectory() as folder:
            files = [os.path.join(folder, name) for name in ("a b & c#d 100%25 é+x,y?.txt", "it's \"q\".txt", "z.md")]
            for path in files:
                Path(path).touch()
            sendto = "mailto:?" + "&".join(f"attach=file://{quote(path, safe='/+')}" for path in files)
            portal = "mailto:?subject=&body=" + "".join(f"&attachment={path}" for path in files)
            for url in (sendto, portal):
                fields = parse_mailto(url)
                self.assertEqual(fields["files"], files, url)
                self.assertFalse(needs_confirmation(fields))

    def test_links_with_files_need_confirmation(self):
        for link in ("mailto:a@x.com?{}", "mailto:?to=a@x.com&{}", "mailto:?subject=x&{}", "mailto:?{}&body=x",
                     "mailto:?{}&bcc=a@x.com"):
            fields = parse_mailto(link.format("attach=" + Path(__file__).resolve().as_uri()))
            self.assertEqual(len(fields["files"]), 1, link)
            self.assertTrue(needs_confirmation(fields), link)

    def test_no_files_from_other_computers(self):
        for value in ("file://evil/share/x", "//evil/share/x", "%5C%5Cevil%5Cshare", "relative.txt", "file:////evil/x"):
            for name in ("attach", "attachment"):
                self.assertEqual(parse_mailto(f"mailto:?{name}={value}")["files"], [], value)

    def test_command_line(self):
        self.assertIsNone(request_from_args([]))
        self.assertIsNone(request_from_args(["--unknown", "/does/not/exist"]))
        self.assertEqual(request_from_args([os.path.relpath(__file__), "mailto:a@x.com"]),
                         {"url": "mailto:a@x.com", "files": [os.path.abspath(__file__)]})


class SocketTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.name = os.path.join(folder.name, "test.socket")
        if sys.platform == "win32":  # Not a file there
            self.name = f"mailbench-test-{os.path.basename(folder.name)}"
        for patcher in (mock.patch.object(mailto, "_socket_name", lambda: self.name),
                        mock.patch.dict(os.environ, {"XDG_ACTIVATION_TOKEN": ""})):
            patcher.start()
            self.addCleanup(patcher.stop)
        self.requests = []

    def listen(self):
        listener = MailtoListener(lambda url, files: self.requests.append((url, files)))
        self.addCleanup(listener.stop)
        return listener, listener.start()

    def send(self, url, files=()):
        """Send it from another process, like a second Mailbench does."""
        code = ("import json, sys; from mailbench import mailto; mailto._socket_name = lambda: sys.argv[1]; "
                "sys.exit(0 if mailto.send_to_running(json.loads(sys.argv[2])) else 1)")
        process = subprocess.Popen([sys.executable, "-c", code, self.name,
                                    json.dumps({"url": url, "files": files})])
        wait(lambda: process.poll() is not None)
        return process.returncode == 0

    def test_send(self):
        self.assertFalse(send_to_running({"url": "mailto:a@x.com", "files": []}))
        listener, started = self.listen()
        self.assertTrue(started)
        if sys.platform != "win32":
            self.assertEqual(os.stat(self.name).st_mode & 0o077, 0)
        self.assertTrue(self.send("mailto:a@x.com"))
        self.assertTrue(self.send("file:///etc/passwd"))
        self.assertTrue(self.send("", ["/a b", "/ü"]))
        self.assertEqual(self.requests, [("mailto:a@x.com", []), ("", ["/a b", "/ü"])])
        self.assertFalse(self.listen()[1])
        listener.stop()
        self.assertTrue(self.listen()[1])

    @unittest.skipIf(sys.platform == "win32", "Windows removes them itself")
    def test_leftover_socket(self):
        Path(self.name).touch()
        self.assertTrue(self.listen()[1])

    def test_garbage_is_ignored(self):
        self.listen()
        for data in (b"nonsense\n", b"[]\n", b"{}\n", b"\xff\n", b'{"url": "", "files": 5}\n'):
            socket = QLocalSocket()
            socket.connectToServer(self.name)
            self.assertTrue(socket.waitForConnected(1000))
            socket.write(data)
            socket.flush()
            wait(lambda: socket.state() == QLocalSocket.LocalSocketState.UnconnectedState)
        self.assertEqual(self.requests, [])


class OpenTests(WindowTestCase):
    def setUp(self):
        super().setUp()
        self.account_id = self.window._current_account_id

    def connect(self, signature=""):
        self.window.connected_accounts.add(self.account_id)
        with mock.patch.object(self.window.sync_manager, "fetch_signature",
                               lambda account_id, callback: callback(True, None, signature)):
            self.window._load_signature(self.account_id)

    def body(self):
        widget = self.window._compose_widget
        wait(lambda: widget.body_edit._ready)
        spin(0.2)
        return widget.body_edit.toHtmlSync()

    def test_waits_for_the_connection(self):
        self.window._current_account_id = None
        self.window.open_request("mailto:a@x.com?subject=Hi&bcc=b@x.com&body=%3Cb%3Ex%3C/b%3E%0Atwo", [])
        self.assertIsNone(self.window._compose_widget)
        self.assertIn("once an account is connected", self.window._statusbar.currentMessage())
        self.connect("Greetings, Me")
        widget = self.window._compose_widget
        self.assertEqual(widget.account_id, self.account_id)
        self.assertEqual((widget.to_edit.text(), widget.subject_edit.text(), widget.bcc_edit.text()),
                         ("a@x.com", "Hi", "b@x.com"))
        self.assertFalse(widget.bcc_edit.isHidden())
        body = self.body()
        self.assertIn("&lt;b&gt;x&lt;/b&gt;<br>two", body)
        self.assertLess(body.index("two"), body.index("Greetings, Me"))
        self.assertFalse(widget._has_changes())

    def test_while_running(self):
        self.connect()
        self.window._module_switcher.set_module("contacts")
        self.window._current_module = "contacts"
        self.window.open_request("mailto:a@x.com", [])
        self.assertEqual(self.window._current_module, "mail")
        self.assertEqual(self.window._compose_widget.to_edit.text(), "a@x.com")
        self.assertIsNone(self.window._pending_request)


class AttachTests(OpenTests):
    test_waits_for_the_connection = test_while_running = None

    def setUp(self):
        super().setUp()
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = os.path.join(folder.name, "a b.txt")
        Path(self.path).write_bytes(b"content")
        self.link = "attach=" + Path(self.path).as_uri()

    def attached(self):
        return [(file["name"], file["content"]) for file in self.window._compose_widget._attachments]

    def test_files(self):
        self.window.open_request("", [self.path])
        self.assertIsNone(self.window._compose_widget)
        self.connect()
        self.assertEqual(self.attached(), [("a b.txt", b"content")])
        self.body()
        self.assertFalse(self.window._compose_widget._has_changes())

    def test_file_manager_link(self):
        self.connect()
        with answers() as asked:
            self.window.open_request("mailto:?" + self.link, [])
        self.assertEqual((asked, len(self.attached())), ([], 1))

    def test_website_link_asks(self):
        for answer, count in ((NO, 0), (YES, 1)):
            self.window._compose_widget = None
            self.connect()
            with answers(answer) as asked:
                self.window.open_request("mailto:a@x.com?" + self.link, [])
            self.assertIn("a b.txt", asked[0])
            self.assertEqual(len(self.attached()), count)
            self.assertEqual(self.window._compose_widget.to_edit.text(), "a@x.com")
            self.window._on_compose_done()

    def test_unreadable(self):
        self.connect()
        with warnings() as shown:
            self.window.open_request("", [os.path.dirname(self.path), self.path + "x", self.path])
        self.assertEqual((len(shown), len(self.attached())), (2, 1))

    def test_other_message_is_kept(self):
        self.connect()
        self.window._show_compose()
        widget = self.window._compose_widget
        widget.subject_edit.setText("Keep me")
        with answers(CANCEL):
            self.window.open_request("", [self.path])
        self.assertIs(self.window._compose_widget, widget)
        self.assertEqual(self.attached(), [])


class OfferTests(WindowTestCase):
    def setUp(self):
        super().setUp()
        self.is_default = False
        self.made_default = []
        for patcher in (mock.patch.object(launcher, "can_be_default", lambda: True),
                        mock.patch.object(launcher, "is_default", lambda: self.is_default),
                        mock.patch.object(launcher, "make_default", lambda: self.made_default.append(1) or True)):
            patcher.start()
            self.addCleanup(patcher.stop)

    def offer(self):
        """Offer it like at a start. Returns the popup, if any."""
        self.window.offer_default = True
        self.window._offer_to_be_default()
        return QApplication.activeModalWidget()

    def answer(self, text):
        box = self.offer()
        next(button for button in box.buttons() if button.text() == text).click()
        spin(0.05)
        self.assertIsNone(QApplication.activeModalWidget())

    def test_yes(self):
        self.answer("Use Mailbench")
        self.assertEqual(self.made_default, [1])

    def test_later(self):
        self.answer("Ask Me Later")
        self.assertIsNone(self.offer())
        self.window.db.set_setting("ask_default_after", date.today().isoformat())
        self.offer().reject()  # Like Escape or closing it
        spin(0.05)
        self.assertIsNone(self.offer())
        self.assertNotEqual(self.window.db.get_setting("ask_default_after"), "never")
        self.assertEqual(self.made_default, [])

    def test_never(self):
        self.answer("Don't Ask Again")
        self.assertEqual(self.window.db.get_setting("ask_default_after"), "never")
        self.assertIsNone(self.offer())
        self.assertEqual(self.made_default, [])

    def test_not_asked(self):
        self.window._offer_to_be_default()  # Not started by the user
        self.assertIsNone(QApplication.activeModalWidget())
        self.is_default = True
        self.assertIsNone(self.offer())
        self.is_default = False
        self.window._show_compose()
        self.assertIsNone(self.offer())


class DefaultAppTests(unittest.TestCase):
    def make_default(self, result):
        with tempfile.TemporaryDirectory() as home, mock.patch.dict(os.environ, {"HOME": home, "USERPROFILE": home}), \
                mock.patch("platform.system", lambda: "Linux"), mock.patch("builtins.print"), \
                mock.patch.object(launcher.shutil, "which", lambda name: "/usr/bin/mailbench"), \
                mock.patch.object(launcher, "_run_quietly", return_value=result) as run:
            success = launcher.make_default()
            content = (Path(home) / ".local/share/applications/mailbench.desktop").read_text()
        return success, content, [call.args for call in run.call_args_list]

    def test_make_default(self):
        success, content, commands = self.make_default("mailbench.desktop")
        self.assertTrue(success)
        self.assertIn("Exec=/usr/bin/mailbench %u\n", content)
        self.assertIn("MimeType=x-scheme-handler/mailto;\n", content)
        self.assertIn(("xdg-mime", "default", "mailbench.desktop", "x-scheme-handler/mailto"), commands)

    def test_failure(self):
        self.assertFalse(self.make_default("")[0])

    def test_not_on_other_systems(self):
        with mock.patch("platform.system", lambda: "Windows"), mock.patch("builtins.print"), \
                mock.patch.object(launcher, "_run_quietly") as run:
            self.assertFalse(launcher.make_default())
        run.assert_not_called()


if __name__ == "__main__":
    unittest.main()
