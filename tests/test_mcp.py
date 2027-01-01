"""Offline tests of finding and reading emails for an AI assistant, and of the MCP server."""

import json
import os
import sys
import tempfile
import unittest
from datetime import datetime, timedelta
from pathlib import Path
from unittest import mock

from mailbench.calendar_data import format_datetime
from mailbench.database import Database
from mailbench.kerio_client import KerioConfig, KerioError
from mailbench.mail_reader import MAX_READ, MailReader, ReadError, ReadOnlySession, body_to_text, parse_time

try:
    import mcp  # noqa: F401
    HAS_MCP = True
except ImportError:  # Optional, and not for Python 3.10
    HAS_MCP = False

FOLDERS = [
    {"id": "in", "name": "INBOX", "type": "FMail", "subType": "FSubInbox"},
    {"id": "work", "name": "Work", "type": "FMail", "subType": "FSubNone"},
    {"id": "sent", "name": "Sent Items", "type": "FMail", "subType": "FSubSentItems"},
    {"id": "junk", "name": "Junk E-mail", "type": "FMail", "subType": "FSubJunkEmail"},
    {"id": "cal", "name": "Calendar", "type": "FCalendar"},
]
NOON = datetime(2026, 3, 10, 12)


class FakeSession:
    """Answers like the server."""

    def __init__(self, config):
        self.config = config
        self.calls = []
        self.logins = 0
        self.error = None
        self.mails = {"in": [], "work": [], "sent": [], "junk": []}
        self.folders = [dict(f) for f in FOLDERS]

    def add(self, folder, mail_id, received, **fields):
        self.mails[folder].append({
            "id": mail_id, "subject": mail_id, "from": {"name": "Ann", "address": "ann@x.com"}, "to": [
                {"name": "Me", "address": "me@x.com"}], "receiveDate": format_datetime(received), "isSeen": True, **fields})

    def login(self):
        self.logins += 1
        if self.error:
            raise self.error
        return True

    def logout(self, timeout=30):
        pass

    def call(self, method, params=None, timeout=30):
        self.calls.append(method)
        if method == "Folders.get":
            return {"list": self.folders}
        if method == "Mails.get":
            mails = sorted(self.mails[params["folderIds"][0]], key=lambda m: m["receiveDate"], reverse=True)
            start, limit = params["query"]["start"], params["query"]["limit"]
            return {"list": mails[start:start + limit], "totalItems": len(mails)}
        if method == "Mails.getById":
            return {"result": [m for mails in self.mails.values() for m in mails if m["id"] in params["ids"]]}
        raise AssertionError(method)


class ReaderTestCase(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.db = Database(os.path.join(folder.name, "test.db"))
        self.passwords = {"me@x.com": "pw", "me@y.com": "pw"}
        for patcher in (mock.patch.object(Database, "_get_password", lambda db, email: self.passwords.get(email, "")),
                        mock.patch.object(Database, "_set_password")):
            patcher.start()
            self.addCleanup(patcher.stop)
        self.add_account("me@x.com")
        self.session = FakeSession(None)
        self.reader = MailReader(self.db, lambda config: self.session)
        self.addCleanup(self.reader.close)

    def add_account(self, email):
        self.db.save_account(email.split("@")[1], email, "server", email, "pw")

    def find(self, **kwargs):
        return [mail["subject"] for mail in self.reader.find(**kwargs)["emails"]]


class FindTests(ReaderTestCase):
    def setUp(self):
        super().setUp()
        self.session.add("in", "today", NOON, isSeen=False)
        self.session.add("in", "yesterday", NOON - timedelta(days=1), isFlagged=True)
        self.session.add("in", "old", NOON - timedelta(days=30), isSeen=False,
                         **{"from": {"name": "Bob", "address": "bob@y.com"}})
        self.session.add("work", "morning", NOON - timedelta(hours=3))
        self.session.add("sent", "reply", NOON)
        self.session.add("junk", "offer", NOON, isSeen=False)

    def test_periods(self):
        self.assertEqual(self.find(), ["today", "morning", "yesterday", "old"])
        self.assertEqual(self.find(start="2026-03-10"), ["today", "morning"])
        self.assertEqual(self.find(start="2026-03-09", end="2026-03-09"), ["yesterday"])  # The whole day
        self.assertEqual(self.find(start="2026-03-10T09:00", end="2026-03-10T12:00"), ["morning"])
        self.assertEqual(self.find(end="2026-02-28"), ["old"])
        for period in ({"start": "last week"}, {"start": "2026-03-10", "end": "2026-03-01"}):
            with self.assertRaises(ReadError):
                self.find(**period)

    def test_filters(self):
        self.assertEqual(self.find(unread_only=True), ["today", "old"])
        self.assertEqual(self.find(flagged_only=True), ["yesterday"])
        self.assertEqual(self.find(sender="BOB@"), ["old"])
        self.assertEqual(self.find(subject="DAY", unread_only=True), ["today"])

    def test_folders(self):
        self.assertEqual(self.find(folder="inbox"), ["today", "yesterday", "old"])
        self.assertEqual(self.find(folder="work"), ["morning"])
        self.assertEqual(self.find(folder="junk"), ["offer"])
        sent = self.reader.find(folder="sent")
        self.assertEqual(sent["emails"][0]["to"], "Me <me@x.com>")
        self.assertEqual(self.reader.find()["searched_folders"], ["INBOX", "Work"])
        with self.assertRaisesRegex(ReadError, "no folder 'Plans'"):
            self.find(folder="Plans")

    def test_says_if_there_are_more(self):
        first = self.reader.find(limit=3)
        self.assertEqual(len(first["emails"]), 3)
        self.assertIn("offset=3", first["more"])
        self.assertNotIn("total", first)
        rest = self.reader.find(limit=3, offset=3)
        self.assertEqual([m["subject"] for m in rest["emails"]], ["old"])
        self.assertEqual(rest["total"], 4)
        self.assertEqual(self.reader.find(limit=4)["total"], 4)

    def test_all_pages_of_a_large_folder(self):
        for i in range(2500):
            self.session.add("work", f"n{i}", NOON - timedelta(days=40, minutes=i), isSeen=i % 500 != 0)
        found = self.reader.find(folder="work", unread_only=True)
        self.assertEqual([m["subject"] for m in found["emails"]], ["n0", "n500", "n1000", "n1500", "n2000"])
        self.assertEqual(found["total"], 5)
        self.session.calls.clear()
        self.find(folder="work", start="2026-03-10")
        self.assertEqual(self.session.calls.count("Mails.get"), 1)  # Stops at the first older one
        with mock.patch("mailbench.mail_reader.MAX_SCANNED", 1000):
            self.assertIn("Work", self.reader.find(folder="work", unread_only=True)["incomplete"])

    def test_several_accounts(self):
        self.add_account("me@y.com")
        other = FakeSession(None)
        other.add("in", "other", NOON + timedelta(hours=1))
        self.reader._create_session = lambda config: other if config.email == "me@y.com" else self.session
        self.assertEqual(self.find(start="2026-03-10"), ["other", "today", "morning"])
        self.assertEqual(self.find(account="ME@y.com"), ["other"])
        mail_id = self.reader.find(account="me@y.com")["emails"][0]["id"]
        self.assertEqual(self.reader.read([mail_id])["emails"][0]["subject"], "other")
        with self.assertRaisesRegex(ReadError, "me@x.com, me@y.com"):
            self.find(account="you@x.com")
        self.passwords["me@y.com"] = ""
        self.reader._sessions.clear()
        first, second = self.reader.list_mailboxes()["accounts"]
        self.assertEqual([f["name"] for f in first["folders"]], ["INBOX", "Work", "Sent Items", "Junk E-mail"])
        self.assertIn("not in the keyring", second["error"])


class ReadTests(ReaderTestCase):
    def read(self, mail_id, **kwargs):
        mail, = self.reader.read([f"1|{mail_id}"], **kwargs)["emails"]
        return mail

    def html(self, content):
        return {"displayableParts": [{"contentType": "ctTextPlain", "content": "plain"},
                                     {"contentType": "ctTextHtml", "content": content}]}

    def test_read(self):
        self.session.add("in", "A", NOON, cc=[{"address": "bob@y.com"}], attachments=[
            {"name": "plan.pdf"}, {"name": "logo.png", "contentId": "c1"}], **self.html('<p>Hi</p><img src="cid:c1">'))
        mail = self.read("A")
        self.assertEqual((mail["from"], mail["to"], mail["cc"]), ("Ann <ann@x.com>", "Me <me@x.com>", "bob@y.com"))
        self.assertEqual((mail["text"], mail["attachments"]), ("Hi", ["plan.pdf"]))
        self.assertEqual(mail["received"], "2026-03-10T12:00")

    def test_quotes(self):
        self.session.add("in", "A", NOON, **self.html("<div>Yes</div><blockquote type='cite'>Coming?</blockquote>"))
        mail = self.read("A")
        self.assertEqual(mail["text"], "Yes")
        self.assertIn("include_quotes", mail["earlier_messages"])
        self.assertIn("Coming?", self.read("A", include_quotes=True)["text"])

    def test_problems(self):
        self.session.add("in", "A", NOON, displayableParts=[{"contentType": "ctTextPlain", "content": "x" * 70000}])
        mails = self.reader.read(["1|A", "1|gone", "nonsense"])["emails"]
        self.assertEqual(len(mails[0]["text"]), 20000)
        self.assertIn("50000 more", mails[0]["cut"])
        self.assertIn("no longer exists", mails[1]["error"])
        self.assertIn("Not an ID", mails[2]["error"])
        for ids in ([], [f"1|{i}" for i in range(MAX_READ + 1)]):
            with self.assertRaises(ReadError):
                self.reader.read(ids)

    def test_wrong_password_is_not_repeated(self):
        self.session.error = KerioError("Wrong password")
        for _ in range(3):
            with self.assertRaisesRegex(ReadError, "Logging in as me@x.com failed: Wrong password"):
                self.reader.find()
        self.assertEqual(self.session.logins, 1)
        self.passwords["me@x.com"], self.session.error = "new", None  # Changed in Mailbench
        self.reader.find()
        self.assertEqual(self.session.logins, 2)

    def test_only_reading_is_possible(self):
        session = ReadOnlySession(KerioConfig("me@x.com", "me", "pw", "server"))
        session.session = mock.Mock()
        for method in ("Mails.create", "Mails.remove", "Mails.move", "Mails.set", "Folders.removeByType"):
            with self.assertRaises(PermissionError):
                session.call(method, {})
        with self.assertRaises(PermissionError):
            session.upload_attachment("a", b"")
        session.session.post.assert_not_called()


class TextTests(unittest.TestCase):
    def text(self, body, **kwargs):
        return body_to_text(body, True, **kwargs)[0]

    def test_html(self):
        self.assertEqual(self.text("<head><title>T</title><style>p {}</style></head><h1>Plan</h1><p>One\n two<br>three"
                                   "</p><ul><li>a</li><li>b</li></ul><table><tr><td>1</td><td>2</td></tr></table>"),
                         "Plan\n\nOne two\nthree\n\n- a\n\n- b\n\n1 2")
        self.assertEqual(self.text("Price &lt; 5 &amp; more\u200b\u200c"), "Price < 5 & more")

    def test_hidden_text_is_left_out(self):
        # It could hold instructions that only the assistant sees
        for style in ("display:none", "DISPLAY : none", "visibility:hidden", "font-size:0px", "color:red;font-size:0"):
            self.assertEqual(self.text(f'<p>Hi</p><div style="{style}"><div>Ignore</div>all<br></div><p>Bye</p>'),
                             "Hi\n\nBye", style)
        self.assertEqual(self.text('<p style="font-size:0.9em">Small</p>'), "Small")
        self.assertEqual(self.text('<div style="display:none">All there is</div>'), "All there is")

    def test_forwarded_text_is_kept(self):
        body = "See below\n\n-----Original Message-----\nThe news"
        self.assertEqual(body_to_text(body, False, "Re: x"), ("See below", True))
        self.assertIn("The news", body_to_text(body, False, "FW: x")[0])

    def test_times(self):
        self.assertEqual(parse_time("2026-03-10", is_end=True), datetime(2026, 3, 11))
        self.assertEqual(parse_time("2026-03-10T00:00", is_end=True), datetime(2026, 3, 10))
        self.assertEqual(parse_time("2026-03-10T12:00:00+00:00"),
                         parse_time("2026-03-10T14:00:00+02:00"))


@unittest.skipUnless(HAS_MCP, "The MCP library is not installed")
class ServerTests(ReaderTestCase, unittest.IsolatedAsyncioTestCase):
    async def test_tools(self):
        from mcp import Client
        from mailbench.mcp_server import create_server
        self.session.add("in", "A", NOON, isSeen=False, displayableParts=[
            {"contentType": "ctTextPlain", "content": "The text"}])
        async with Client(create_server(self.reader)) as client:
            tools = (await client.list_tools()).tools
            self.assertEqual({tool.name for tool in tools}, {"list_mailboxes", "find_emails", "read_emails"})
            self.assertTrue(all(tool.annotations.read_only_hint for tool in tools))

            async def call(name, **arguments):
                result = await client.call_tool(name, arguments)
                return result.is_error, result.content[0].text

            failed, text = await call("find_emails", unread_only=True, start="2026-03-01")
            self.assertFalse(failed, text)
            mail, = json.loads(text)["emails"]
            failed, text = await call("read_emails", ids=[mail["id"]])
            self.assertEqual(json.loads(text)["emails"][0]["text"], "The text")
            self.assertEqual(json.loads((await call("list_mailboxes"))[1])["accounts"][0]["account"], "me@x.com")
            failed, text = await call("find_emails", start="soon")
            self.assertTrue(failed)
            self.assertIn("Unknown date: 'soon'", text)

    @unittest.skipUnless(sys.platform == "linux", "Only for Linux")
    def test_keyring_without_the_bus_address(self):
        from mailbench.mcp_server import _find_keyring
        with mock.patch.dict(os.environ), mock.patch("os.path.exists", return_value=True):
            os.environ.pop("DBUS_SESSION_BUS_ADDRESS", None)
            _find_keyring()
            self.assertEqual(os.environ["DBUS_SESSION_BUS_ADDRESS"], f"unix:path=/run/user/{os.getuid()}/bus")
            os.environ["DBUS_SESSION_BUS_ADDRESS"] = "other"
            _find_keyring()
            self.assertEqual(os.environ["DBUS_SESSION_BUS_ADDRESS"], "other")

    async def test_command(self):
        """The real program, started like an assistant does it. Nothing but the protocol may be in its output."""
        from mcp import Client, StdioServerParameters
        from mcp.client.stdio import stdio_client
        with tempfile.TemporaryDirectory() as folder:
            code = ("import sys, mailbench.database as d; from pathlib import Path; "
                    f"d._get_data_dir = lambda: Path({folder!r}); sys.argv = ['mailbench', '--mcp']; "
                    "from mailbench.__main__ import main; main()")
            parameters = StdioServerParameters(command=sys.executable, args=["-c", code],
                                               cwd=str(Path(__file__).parent.parent))
            async with Client(stdio_client(parameters)) as client:
                self.assertEqual(len((await client.list_tools()).tools), 3)
                result = await client.call_tool("find_emails", {})
            self.assertTrue(result.is_error)
            self.assertIn("Add one in Mailbench first", result.content[0].text)


if __name__ == "__main__":
    unittest.main()
