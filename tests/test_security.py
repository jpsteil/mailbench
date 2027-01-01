"""Tests for sessions, what sent emails contain, remote images, and closed windows. Everything stays offline."""

import gc
import http.server
import json
import threading
import time
import unittest
from unittest import mock

import requests
import shiboken6
from PySide6.QtWebEngineWidgets import QWebEngineView

from mailbench import app as app_module
from mailbench.html_safety import clean_for_quote, link_addresses, name_papers, sanitize_html
from mailbench.kerio_client import (
    KerioConfig, KerioConnectionPool, KerioError, KerioSession, SyncManager, image_name, may_have_arrived
)
from tests.test_review_fixes import WindowTestCase, destroy, qapp, spin, tearDownModule, wait  # noqa: F401

IMAGE = "https://mail.x/webmail/api/download/attachment/x.com/me/1/logo?version=2&sid=SECRET"


class FakeServer:
    """Answers the requests of a KerioSession."""

    def __init__(self):
        self.password = "pw"
        self.tokens = []  # Of all logins
        self.valid = None  # Token of the current session
        self.calls = []  # method, params
        self.uploads = []

    def answer(self, status, data=None, content=b"", content_type="application/json"):
        response = requests.Response()
        response.status_code = status
        response._content = json.dumps(data).encode() if data is not None else content
        response.headers["Content-Type"] = content_type
        return response

    def post(self, url, json=None, headers=None, timeout=None, data=None):
        if data is not None:
            self.uploads.append(data)
            return self.answer(200, {"result": {"fileUpload": {"id": f"up{len(self.uploads)}"}}})
        method = json["method"]
        self.calls.append((method, json.get("params")))
        if method == "Session.login":
            if json["params"]["password"] != self.password:
                return self.answer(200, {"error": {"code": 1000, "message": "Wrong password"}})
            self.valid = f"token{len(self.tokens) + 1}"
            self.tokens.append(self.valid)
            return self.answer(200, {"result": {"token": self.valid}})
        if json.get("token") != self.valid:
            return self.answer(500, {"error": {"code": -32001, "message": "Session expired"}})
        if method == "Denied":
            return self.answer(500, {"error": {"code": -32001, "message": "Permission denied"}})
        return self.answer(200, {"result": {"method": method}})

    def get(self, url, headers=None, timeout=None):
        if "sid=" in url and "sid=SECRET" not in url:
            return self.answer(403)
        return self.answer(200, content=b"PNG", content_type="image/png")

    def session(self, server="mail.x"):
        session = KerioSession(KerioConfig("me@x.com", "me", "pw", server))
        session.session = mock.Mock(post=self.post, get=self.get)
        return session

    def count(self, method):
        return sum(1 for name, _ in self.calls if name == method)


class SessionTests(unittest.TestCase):
    def setUp(self):
        self.server = FakeServer()
        self.session = self.server.session()
        self.session.login()
        self.session._login_time -= 60

    def test_logs_in_again(self):
        self.server.valid = None
        self.assertEqual(self.session.call("Mails.get"), {"method": "Mails.get"})
        self.assertEqual(self.server.tokens, ["token1", "token2"])

    def test_threads_log_in_once(self):
        self.server.valid = None
        results = []
        threads = [threading.Thread(target=lambda: results.append(self.session.call("Mails.get"))) for _ in range(8)]
        for thread in threads:
            thread.start()
        for thread in threads:
            thread.join(5)
        self.assertEqual(len(results), 8)
        self.assertEqual(self.server.count("Session.login"), 2)

    def test_changed_password_is_not_tried_over_and_over(self):
        self.server.valid = None
        self.server.password = "new"
        for _ in range(5):
            with self.assertRaisesRegex(KerioError, "logging in again failed: Wrong password"):
                self.session.call("Mails.get")
        self.assertEqual(self.server.count("Session.login"), 2)
        self.session._retry_login_at = 0
        self.server.password = "pw"
        self.assertEqual(self.session.call("Mails.get"), {"method": "Mails.get"})

    def test_other_refusals_do_not_loop(self):
        with self.assertRaisesRegex(KerioError, "Permission denied"):
            self.session.call("Denied")
        self.assertEqual(self.server.count("Denied"), 2)
        with self.assertRaisesRegex(KerioError, "Permission denied"):
            self.session.call("Denied")
        self.assertEqual(self.server.count("Session.login"), 2)

    def test_logout(self):
        pool = KerioConnectionPool()
        pool._sessions[1] = self.session
        pool.close_all()
        self.assertEqual(self.server.count("Session.logout"), 1)
        with self.assertRaises(KerioError):
            self.session.call("Mails.get")
        self.assertEqual(self.server.count("Session.login"), 1)

    def test_changed_account_gets_a_new_session(self):
        pool = KerioConnectionPool()
        pool._sessions[1] = self.session
        config = self.session.config
        same = KerioConfig(config.email, config.username, config.password, config.server)
        self.assertIs(pool.connect(1, same), self.session)
        with mock.patch.object(KerioSession, "login", return_value=True):
            self.assertIsNot(pool.connect(1, KerioConfig("me@x.com", "me", "other", "mail.x")), self.session)
        self.assertTrue(self.session.closed)


class SentMailTests(unittest.TestCase):
    def send(self, body, get=None):
        server = FakeServer()
        session = server.session()
        session.login()
        if get:
            session.session.get = get
        pool = KerioConnectionPool()
        pool._sessions[1] = session
        manager = SyncManager(pool, mock.Mock())
        results = []
        manager.send_message(1, ["a@y.com"], "s", body, callback=lambda *args: results.append(args))
        manager.executor.shutdown()
        mails = [params["mails"][0] for method, params in server.calls if method == "Mails.create"]
        return results[0], mails[0] if mails else None, server

    def test_unclear_if_sent(self):
        draft = mock.Mock()

        def send(error):
            session = FakeServer().session()
            session.token = "t"
            session.session.post = mock.Mock(side_effect=error) if isinstance(error, Exception) else \
                mock.Mock(return_value=error)
            pool = KerioConnectionPool()
            pool._sessions[1] = session
            manager = SyncManager(pool, mock.Mock())
            results = []
            manager.send_message(1, ["a@y.com"], "s", "x", callback=lambda *args: results.append(args), draft=draft)
            manager.executor.shutdown()
            self.assertEqual(session.session.post.call_count, 1)  # Never repeated by itself
            return results[0][0]

        def answer(status, content=b"<html>"):
            response = requests.Response()
            response.status_code, response._content = status, content
            return response

        errors = requests.exceptions
        for error in (errors.ReadTimeout("slow"), errors.ConnectionError("Connection aborted"),
                      answer(504), answer(200)):
            self.assertIsNone(send(error), error)
        for error in (errors.ConnectTimeout("slow"), errors.SSLError("bad"), answer(403),
                      answer(200, b'{"error": {"message": "Quota reached", "code": 1}}')):
            self.assertIs(send(error), False, error)
        draft.finish.assert_not_called()

    def test_offline_is_certain(self):
        with self.assertRaises(requests.exceptions.ConnectionError) as caught:
            requests.post("http://127.0.0.1:1/", timeout=5)  # Nothing listens there
        self.assertFalse(may_have_arrived(caught.exception))

    def test_images_are_included_without_the_session_id(self):
        escaped = IMAGE.replace("&", "&amp;")
        body = (f'<img src="{escaped}"><img src="{escaped}"><td background="{escaped}2">'
                f'<p style="background: url(&quot;{escaped}3&quot;)">See {escaped}</p>'
                '<img src="https://other.com/a.png?sid=1">')
        result, mail, server = self.send(body.replace("SECRET2", "SECRET").replace("SECRET3", "SECRET"))
        self.assertEqual(result, (True, None))
        content = mail["displayableParts"][0]["content"]
        self.assertNotIn("SECRET", json.dumps(mail))
        self.assertIn("https://other.com/a.png?sid=1", content)
        part, = mail["attachments"]
        self.assertEqual((part["id"], part["contentType"]), ("up1", "image/png"))
        self.assertEqual(content.count(f'cid:{part["contentId"]}'), 4)
        self.assertIn(b"PNG", server.uploads[0])
        self.assertIn(b'filename="logo.png"', server.uploads[0])
        self.assertEqual(mail["attachments"][0]["name"], "logo.png")

    def test_image_from_an_older_session(self):
        result, mail, _ = self.send(f'<img src="{IMAGE.replace("SECRET", "OLD")}">')
        self.assertTrue(result[0])
        self.assertNotIn("OLD", json.dumps(mail))

    def test_nothing_is_sent_without_an_image(self):
        def get(*args, **kwargs):
            raise requests.exceptions.ConnectionError("offline")

        result, mail, _ = self.send(f'<img src="{IMAGE}">', get)
        self.assertFalse(result[0])
        self.assertIn("could not be included", result[1])
        self.assertIsNone(mail)


class QuotedCommentTests(WindowTestCase):
    def test_only_hidden_parts_are_removed(self):
        for source, expected in (
            ('a<!--[if gte vml 1]><v:shape><v:imagedata src="x"/></v:shape><![endif]--><![if !vml]><img src="y"><![endif]>b',
             'a<img src="y">b'),
            ("<!--[if !mso]><!--><p>Seen</p><!--<![endif]-->", "<p>Seen</p>"),
            ("a<!-->b<!--->c<!-- x --!>d<!-- never closed", "abcd"),
            ('<img alt="<!--"><p title=\'-->\'>Text</p>', '<img alt="<!--"><p title=\'-->\'>Text</p>'),
            ("<style><!-- p {} </style><p>Text</p>", "<p>Text</p>"),
            ("1 < 2 &lt;!-- <p>Text</p>", "1 < 2 &lt;!-- <p>Text</p>"),
            ("<scr<!-- -->ipt>alert(1)</scr<!-- -->ipt>", ""),
            ("", ""),
        ):
            self.assertEqual(clean_for_quote(source), expected)

    def test_hidden_images_are_not_sent(self):
        """Outlook emails have the logo of a signature twice, and one of them is only for Outlook."""
        address = "https://mail.x/webmail/api/download/attachment/x.com/me/1/0-%d/image00%d.png?version=1&amp;sid=SECRET"
        shot, spare, logo = (address % (n, n) for n in (1, 2, 3))
        original = {"from_name": "A", "from_email": "a@x.com", "subject": "s", "date": "", "to": "", "body_type": "html",
                    "allow_remote_images": False, "attachments": [], "reply_all": False,
                    "body": f'<html><body><p>Hi</p><img src="{shot}"><p><!--[if gte vml 1]><v:shape id="a">'
                            f'<v:imagedata src="{spare}" o:title=""/></v:shape><![endif]--><![if !vml]>'
                            f'<img src="{logo}"><![endif]>Ann</p></body></html>'}
        for kind in ("reply_to", "forward"):
            widget = self.compose(**{kind: original})
            server = FakeServer()
            session = server.session()
            session.login()
            mail = self.window.sync_manager._build_mail(session, ["a@x.com"], None, None, "s",
                                                        widget.body_edit.toHtmlSync(), None)
            self.assertEqual([part["name"] for part in mail["attachments"]], ["image001.png", "image003.png"], kind)
            content = mail["displayableParts"][0]["content"]
            self.assertIn("Ann", content)
            self.assertEqual(content.count("cid:"), 2)


class AddressTests(unittest.TestCase):
    def test_addresses_become_links(self):
        for text, address, before, after in (
            ("https://youtu.be/7c_I?is=9__Wd", "https://youtu.be/7c_I?is=9__Wd", "", ""),
            ("<p>See https://x.com/?a=1&amp;b=2.</p>", "https://x.com/?a=1&amp;b=2", "<p>See ", ".</p>"),
            ("(Link:http://x.com/a_(b)), ok", "http://x.com/a_(b)", "(Link:", "), ok"),
            ("&lt;https://x.com&gt; a &lt; b", "https://x.com", "&lt;", "&gt; a &lt; b"),
            ("<a name=x>https://x.com</a>", "https://x.com", "<a name=x>", "</a>"),
        ):
            with self.subTest(text):
                self.assertEqual(link_addresses(text), f'{before}<a href="{address}">{address}</a>{after}')
        self.assertEqual(link_addresses("www.x.com!"), '<a href="https://www.x.com">www.x.com</a>!')

    def test_everything_else_stays(self):
        for html in ('<a href="https://x.com">https://x.com <b>www.y.com</b></a>', "<title>https://x.com</title>",
                     '<img src="https://x.com/a.png" alt="https://x.com">', "<!-- https://x.com -->", "https:// x",
                     "me@www.x.com", '<img alt="https://x.com\' x', "<a title=don't href=q><b>https://x.com</b></a>",
                     "a &nbsp; &copy; b"):
            with self.subTest(html):
                self.assertEqual(link_addresses(html), html)

    def test_long_text_is_quick(self):
        start = time.monotonic()
        link_addresses("https://x" + ")" * 100000 + '<a "' * 50000)
        self.assertLess(time.monotonic() - start, 2)


class LinkClickTests(WindowTestCase):
    def test_plain_address_opens(self):
        self.window.show()
        for body_type in ("text", "html"):
            with self.subTest(body_type), mock.patch.object(app_module, "show_link_warning", return_value=False) as asked:
                self.window._preview_body.setHtml(
                    app_module.display_text("https://x.com/a", "S") if body_type == "text"
                    else app_module.display_html("<div>https://x.com/a</div>", "S", False)[0])
                view = self.window._preview_body
                clicked = []

                def click():
                    view.page().runJavaScript(
                        "(() => { const a = document.querySelector('a'); if (a) a.click(); return !!a; })()",
                        1, clicked.append)
                    spin(0.2)
                    return asked.called

                wait(click)
                self.assertEqual(asked.call_args.args[0], "https://x.com/a")


class PaperTests(unittest.TestCase):
    def test_light_backgrounds_get_names(self):
        for style, expected in (
            ("background:#fff", "background:var(--paper-0, #fff)"),
            ("color:red;BACKGROUND-COLOR: White ;margin:0", "color:red;BACKGROUND-COLOR: var(--paper-0, White) ;margin:0"),
            ("background: none repeat 0 0 rgb(244, 244, 244)", "background: none repeat 0 0 var(--paper-1, rgb(244, 244, 244))"),
            ("background:#e0e0e0", "background:var(--paper-4, #e0e0e0)"),
        ):
            with self.subTest(style):
                self.assertEqual(name_papers(f'<p style="{style}">x</p>'), (f'<p style="{expected}">x</p>', ""))

    def test_everything_else_stays(self):
        for html in ('<p style="background:#fff4b0">', '<p style="background:#ccc">', '<p style="color:#fff">',
                     '<p style="background:url(white.png)">', '<p style="background:#ffffff80">',
                     '<p style="background:rgb(999)">', "<p>background:#fff</p>", '<p style="background:navajowhite">',
                     '<td bgcolor="#fff4b0">', '<td bgcolor="red">'):
            with self.subTest(html):
                self.assertEqual(name_papers(html), (html, ""))

    def test_old_attributes_get_rules(self):
        html = '<td bgcolor="#FFFFFF"><td bgcolor=ffffff><td bgcolor="#FFFFFF"><td bgcolor="white}</style><script>">'
        shown, rules = name_papers(html)
        self.assertEqual(shown, html)
        self.assertEqual(rules, '[bgcolor="#FFFFFF" i] { background-color: var(--paper-0, #FFFFFF); } '
                                '[bgcolor="ffffff" i] { background-color: var(--paper-0, #ffffff); } '
                                '[bgcolor="white" i] { background-color: var(--paper-0, #ffffff); }')

    def test_broken_emails_are_quick(self):
        for part in ('<p style="background:', "<p style='background:#fff", " bgcolor=", "background:" * 5, ' style="background:#fff" '):
            start = time.monotonic()
            name_papers(part * 20000)
            self.assertLess(time.monotonic() - start, 3, part)


class ImageNameTests(unittest.TestCase):
    def test_names(self):
        path = "/webmail/api/download/attachment/x.com/me/1/0-4/"
        used = set()
        for name, content_type, expected in (
            ("image002.png?version=1&sid=S", "image/png", "image002.png"),
            ("image002.png?version=2", "image/png", "image002 (2).png"),  # Another one, from an older quote
            ("IMAGE002.PNG", "image/png", "IMAGE002 (3).PNG"),
            ("Our%20logo%20%C3%A9.jpg", "image/jpeg", "Our logo \u00e9.jpg"),
            ("logo", "image/png", "logo.png"),
            ("Logo%20v1.2%20final", "image/gif", "Logo v1.2 final.gif"),
            ("", "image/png", "image.png"),
            ("..%2F..%2Fa%0D%0Ab.png", "image/png", "_.._a__b.png"),
            ("thing", "application/octet-stream", "thing"),
        ):
            self.assertEqual(image_name(path + name, content_type, used), expected)


class RemoteImageTests(WindowTestCase):
    EMAILS = ('<img src="%s">', '<img alt="a>b" src="%s">', '<img/src="%s">', '<body background="%s">x',
              '<!DOCTYPE html><html lang="en"><head></head><body><img alt=">" src="%s"></body></html>',
              '<ul style="list-style-image:url(%s)"><li>x</ul>', '<picture><source srcset="%s"><img></picture>',
              '<svg><image href="%s" width="9" height="9"/></svg>')

    def setUp(self):
        super().setUp()
        self.fetched = fetched = []

        class Handler(http.server.BaseHTTPRequestHandler):
            def do_GET(self):
                fetched.append(self.path)
                self.send_error(404)

            def log_message(self, *args):
                pass

        server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        threading.Thread(target=server.serve_forever, daemon=True).start()
        self.addCleanup(server.server_close)
        self.addCleanup(server.shutdown)
        self.address = f"http://127.0.0.1:{server.server_port}/"

    def show(self, body):
        window = self.window
        window._current_message_id = "m"
        window._current_sender_email = "a@x.com"
        window._on_body_fetched("m", True, {"item_id": "m", "body": body, "body_type": "html"})

    def test_blocked_until_allowed(self):
        self.window.show()
        for number, email in enumerate(self.EMAILS):
            with self.subTest(email):
                self.window._images_banner.hide()
                self.show(email % f"{self.address}{number}")
                wait(lambda: not self.window._images_banner.isHidden())
                spin(0.1)
                self.assertEqual(self.fetched, [])
                self.window._load_images_once()
                wait(lambda: f"/{number}" in self.fetched)
                self.assertTrue(self.window._images_banner.isHidden())
                self.fetched.clear()

    def test_no_banner_without_remote_images(self):
        self.window.show()
        self.show('<p>Hi</p><img src="data:image/gif;base64,R0lGODlhAQABAAAAACw="><a href="https://x.com">x</a>')
        spin(0.4)
        self.assertTrue(self.window._images_banner.isHidden())

    def test_pieces_do_not_make_a_new_tag(self):
        for html in ('<scr<script></script>ipt>a()</script>', '<ifra<iframe>me src="http://x">',
                     "<met" * 60 + "<meta>" + 'a http-equiv="refresh">' * 60):
            cleaned = sanitize_html(html).lower()
            for bad in ("<script", "<iframe", "<meta"):
                self.assertNotIn(bad, cleaned)


class WindowMemoryTests(WindowTestCase):
    def test_closed_windows_are_freed(self):
        self.window.show()
        for i in range(3):
            window = app_module.MessageWindow(self.window, {"subject": "s"}, {"body": "Hi", "body_type": "html"})
            self.window._message_windows.append(window)
            window.show()
            view = window.findChild(QWebEngineView)
            if i:
                window._reply()
                spin(0.2)
            spin(0.1)
            window.close()
            wait(lambda: not shiboken6.isValid(window) and not shiboken6.isValid(view))
        self.assertEqual(self.window._message_windows, [])

    def test_stays_open_while_writing(self):
        window = app_module.MessageWindow(self.window, {"subject": "s"}, {})
        self.window._message_windows.append(window)
        window.show()
        with mock.patch.object(window, "confirm_close", return_value=False):
            window.close()
            spin(0.1)
        self.assertTrue(shiboken6.isValid(window) and window.isVisible())
        self.assertEqual(self.window._message_windows, [window])


class FailedSyncTests(WindowTestCase):
    def test_says_so_until_it_works_again(self):
        window = self.window
        window.connected_accounts.add(window._current_account_id)
        with mock.patch.object(window.sync_manager, "sync_messages") as sync:
            window._refresh_messages()
            sync.call_args.kwargs["callback"](False, "The login expired")
            self.assertIn("The login expired", window._statusbar.currentMessage())
            window._refresh_messages()
            sync.call_args.kwargs["callback"](True, None, [], 0)
        self.assertNotIn("The login expired", window._statusbar.currentMessage())


if __name__ == "__main__":
    unittest.main()
