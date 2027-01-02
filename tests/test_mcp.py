"""Offline tests of finding and reading emails for an AI assistant, and of the MCP server."""

import json
import os
import socket
import sys
import tempfile
import time
import unittest
import zipfile
from datetime import datetime, timedelta
from io import BytesIO
from pathlib import Path
from unittest import mock

import requests

from mailbench.assistant_access import SETTING, AssistantAccess
from mailbench.attachment_text import AttachmentError, read_attachment
from mailbench.calendar_data import format_datetime
from mailbench.database import Database
from mailbench.kerio_client import KerioConfig, KerioError
from mailbench.mail_reader import MAX_READ, GuardedSession, MailReader, ReadError, parse_time
from mailbench.mail_store import MailStore, base_subject, search_query
from mailbench.mail_text import body_to_text, message_body

try:
    import mcp  # noqa: F401
    HAS_MCP = True
except ImportError:  # Optional, and not for Python 3.10
    HAS_MCP = False

FOLDERS = [  # Like the answer for an administrator. The ones without emails in FakeSession can't be opened.
    {"id": "root", "name": "~me@x.com", "type": "FRoot", "subType": "FSubNone", "placeType": "FPlaceMailbox"},
    {"id": "archives", "name": "#archive", "type": "FRoot", "subType": "FSubNone", "placeType": "FPlaceArchive"},
    {"id": "archive", "name": "2015-Sep-18", "type": "FMail", "subType": "FSubNone", "placeType": "FPlaceArchive"},
    {"id": "in", "name": "INBOX", "type": "FMail", "subType": "FSubInbox"},
    {"id": "work", "name": "Work", "type": "FMail", "subType": "FSubNone"},
    {"id": "sent", "name": "Sent Items", "type": "FMail", "subType": "FSubSentItems"},
    {"id": "drafts", "name": "Drafts", "type": "FMail", "subType": "FSubDrafts"},
    {"id": "junk", "name": "Junk E-mail", "type": "FMail", "subType": "FSubJunkEmail"},
    {"id": "cal", "name": "Calendar", "type": "FCalendar"},
]
NOON = datetime(2026, 3, 10, 12)


class FakeSession:
    """Answers like the server."""

    def __init__(self, config):
        self.config = config or KerioConfig("me@x.com", "me", "pw", "server")
        self.calls = []
        self.logins = 0
        self.error = None
        self.offline = False
        self.created, self.files = [], {}
        self.mails = {"in": [], "work": [], "sent": [], "junk": [], "drafts": []}
        self.folders = [dict(f) for f in FOLDERS]

    def add(self, folder, mail_id, received, **fields):
        self.mails[folder].append({
            "id": mail_id, "folderId": folder, "watermark": 1, "subject": mail_id, "from": {"name": "Ann", "address": "ann@x.com"}, "to": [
                {"name": "Me", "address": "me@x.com"}], "receiveDate": format_datetime(received), "isSeen": True, **fields})

    def login(self):
        self.logins += 1
        if self.error:
            raise self.error
        return True

    def logout(self, timeout=30):
        pass

    def get_signature(self):
        return "Me\nQ & A"

    def download_attachment(self, url, name):
        return self.files[url]

    def call(self, method, params=None, timeout=30):
        self.calls.append(method)
        if self.offline:
            raise requests.exceptions.ConnectionError
        if method == "Mails.create":
            self.created += params["mails"]
            return {"result": [{"id": "new"}]}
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
        folder = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)  # Windows can't delete files in use
        self.addCleanup(folder.cleanup)
        self.db = Database(os.path.join(folder.name, "test.db"))
        self.passwords = {"me@x.com": "pw", "me@y.com": "pw"}
        for patcher in (mock.patch.object(Database, "_get_password", lambda db, email: self.passwords.get(email, "")),
                        mock.patch.object(Database, "_set_password")):
            patcher.start()
            self.addCleanup(patcher.stop)
        patcher = mock.patch("mailbench.mail_reader._FRESH_SECONDS", -1)  # Always look for changes
        patcher.start()
        self.addCleanup(patcher.stop)
        self.add_account("me@x.com")
        self.session = FakeSession(None)
        self.store = MailStore(os.path.join(folder.name, "mail.db"))
        self.reader = MailReader(self.db, self.store, lambda config: self.session)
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
        self.assertEqual(self.find(), ["reply", "today", "morning", "yesterday", "old"])
        self.assertEqual(self.find(start="2026-03-10"), ["reply", "today", "morning"])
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
        self.assertEqual(self.reader.find()["searched_folders"], ["INBOX", "Work", "Sent Items"])
        with self.assertRaisesRegex(ReadError, "no folder 'Plans'"):
            self.find(folder="Plans")

    def test_says_if_there_are_more(self):
        first = self.reader.find(limit=3)
        self.assertEqual((len(first["emails"]), first["total"]), (3, 5))
        self.assertIn("offset=3", first["more"])
        rest = self.reader.find(limit=3, offset=3)
        self.assertEqual([m["subject"] for m in rest["emails"]], ["yesterday", "old"])
        self.assertNotIn("more", rest)
        self.assertNotIn("more", self.reader.find(limit=5))

    def test_all_pages_of_a_large_folder(self):
        for i in range(2500):
            self.session.add("work", f"n{i}", NOON - timedelta(days=40, minutes=i), isSeen=i % 500 != 0)
        found = self.reader.find(folder="work", unread_only=True)
        self.assertEqual([m["subject"] for m in found["emails"]], ["n0", "n500", "n1000", "n1500", "n2000"])
        self.assertEqual(self.reader.find(folder="work")["total"], 2501)

    def test_recipient(self):
        self.session.add("sent", "to Bob", NOON, to=[{"name": "Bob", "address": "bob@y.com"}])
        self.assertEqual(self.find(recipient="BOB"), ["to Bob"])

    def test_text(self):
        def body(text):
            return {"displayableParts": [{"contentType": "ctTextHtml", "content": text}]}

        self.session.add("in", "A", NOON, **body("<p>The red <b>truck</b> needs new invoices</p>"))
        self.session.add("sent", "B", NOON - timedelta(hours=1), **body("<p>A truck that is red, für Zürich</p>"))
        self.session.add("in", "C", NOON, attachments=[{"name": "truck-list.pdf"}], **body("See there"))
        self.assertEqual(self.find(text="truck", folder="inbox", sender="ann"), ["C", "A"])
        self.assertEqual(self.find(text="RED truck"), ["A", "B"])
        self.assertEqual(self.find(text='"red truck"'), ["A"])
        self.assertEqual(self.find(text="invoice"), ["A"])
        self.assertEqual(self.find(text="zurich"), ["B"])
        self.assertIn("truck needs", self.reader.find(text="invoices")["emails"][0]["excerpt"])
        self.assertEqual(self.find(text='truck" OR NEAR( - *'), [])  # Not a query language
        with self.assertRaises(ReadError):
            self.find(text="--")

    def test_several_accounts(self):
        self.add_account("me@y.com")
        other = FakeSession(None)
        other.add("in", "other", NOON + timedelta(hours=1))
        self.reader._create_session = lambda config: other if config.email == "me@y.com" else self.session
        self.assertEqual(self.find(start="2026-03-10"), ["other", "reply", "today", "morning"])
        self.assertEqual(self.find(account="ME@y.com"), ["other"])
        mail_id = self.reader.find(account="me@y.com")["emails"][0]["id"]
        self.assertEqual(self.reader.read([mail_id])["emails"][0]["subject"], "other")
        with self.assertRaisesRegex(ReadError, "me@x.com, me@y.com"):
            self.find(account="you@x.com")
        self.passwords["me@y.com"] = ""
        self.reader._sessions.clear()
        first, second = self.reader.list_mailboxes()["accounts"]
        self.assertEqual([f["name"] for f in first["folders"]], ["INBOX", "Work", "Sent Items", "Drafts", "Junk E-mail"])
        self.assertIn("not in the keyring", second["error"])


class ReadTests(ReaderTestCase):
    def read(self, mail_id, **kwargs):
        self.reader.find()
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
        self.reader.find()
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

    def test_only_reading_and_drafts_are_possible(self):
        session = GuardedSession(KerioConfig("me@x.com", "me", "pw", "server"))
        session.session = mock.Mock()
        for mail in ({"send": True, "folderId": "d"}, {"folderId": "d"}, {"send": False}):  # Only drafts
            with self.assertRaises(PermissionError):
                session.call("Mails.create", {"mails": [{"send": False, "folderId": "d"}, mail]})
        for method in ( "Mails.remove", "Mails.move", "Mails.set", "Folders.removeByType"):
            with self.assertRaises(PermissionError):
                session.call(method, {})
        with self.assertRaises(PermissionError):
            session.upload_attachment("a", b"")
        session.session.post.assert_not_called()


class StoreTests(ReaderTestCase):
    """The local copy follows the server."""

    def test_changes(self):
        self.session.add("in", "A", NOON, isSeen=False)
        self.session.add("in", "B", NOON - timedelta(hours=1))
        self.assertEqual(self.find(), ["A", "B"])
        self.session.calls.clear()
        self.assertEqual(self.find(unread_only=True), ["A"])
        self.assertNotIn("Mails.getById", self.session.calls)  # Not copied again
        self.session.mails["in"][0].update(isSeen=True, isFlagged=True)
        del self.session.mails["in"][1]
        self.session.add("in", "C", NOON)
        self.assertEqual(self.find(unread_only=True), [])
        self.assertEqual(self.find(flagged_only=True), ["A"])
        self.assertEqual(sorted(self.find()), ["A", "C"])
        self.assertEqual(self.find(text="B"), [])

    def test_changed_draft(self):
        self.session.add("drafts", "A", NOON)
        self.assertEqual(self.find(folder="drafts"), ["A"])
        self.session.mails["drafts"][0].update(subject="New", watermark=2)
        self.assertEqual(self.find(folder="drafts"), ["New"])
        self.assertEqual(self.find(folder="drafts", text="new"), ["New"])

    def test_large_mailbox_takes_several_calls(self):
        for i in range(120):
            self.session.add("in", f"n{i}", NOON - timedelta(minutes=i))
        times = iter([0, 99, 0, 0, 0, 0])
        sync = self.store.sync
        with mock.patch.object(self.store, "sync", lambda *args: sync(*args[:3], 50, lambda: next(times))):
            first = self.reader.find()
            self.assertEqual((first["total"], first["emails"][0]["subject"]), (50, "n0"))
            self.assertIn("70 older emails", first["incomplete"])
            second = self.reader.find()
        self.assertEqual(second["total"], 120)
        self.assertNotIn("incomplete", second)

    def test_offline(self):
        self.session.offline = True
        with self.assertRaises(requests.exceptions.ConnectionError):  # Nothing copied yet
            self.reader.find()
        self.session.offline = False
        self.session.add("in", "A", NOON)
        self.find()
        self.session.offline = True
        found = self.reader.find()
        self.assertEqual(found["emails"][0]["subject"], "A")
        self.assertIn("could not be reached", found["incomplete"])

    def test_one_bad_email_does_not_stop_the_others(self):
        self.session.add("in", "A", NOON)
        self.session.add("in", "bad", NOON)
        call = self.session.call

        def fail(method, params=None, timeout=30):
            if method == "Mails.getById" and "bad" in params["ids"]:
                self.session.calls.append("bad")
                raise KerioError("Broken")
            return call(method, params, timeout)
        self.session.call = fail
        self.assertEqual(self.find(), ["A"])
        self.session.calls.clear()
        self.assertEqual(self.find(), ["A"])
        self.assertNotIn("bad", self.session.calls)

    def test_removed_account(self):
        self.session.add("in", "A", NOON)
        self.find()
        self.store.keep_accounts(["other"])
        self.assertEqual(self.store._rows("SELECT * FROM mails"), [])
        self.assertEqual(self.store._rows("SELECT * FROM mail_search WHERE mail_search MATCH 'A'"), [])

    def test_file(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder, "mail.db")
            store = MailStore(path)
            other = MailStore(path)  # Another assistant
            store.sync(self.session, "me", [], 0)
            self.assertIsNotNone(other.last_sync("me"))
            if os.name == "posix":
                self.assertEqual({f.stat().st_mode & 0o777 for f in Path(folder).iterdir()}, {0o600})
            store.close()
            other.close()
            path.write_bytes(b"damaged" * 1000)
            store = MailStore(path)
            self.assertIsNone(store.last_sync("me"))
            store.close()

    def test_helpers(self):
        self.assertEqual(base_subject("RE: Fwd:  Re[2]: The  Plan"), "the plan")
        self.assertEqual(search_query('a "b c" - d-e'), '"a"* "b c"* "d-e"*')
        plain, page = ({"contentType": kind, "content": kind} for kind in ("ctTextPlain", "ctTextHtml"))
        self.assertEqual(message_body([plain]), ("ctTextPlain", False))
        self.assertEqual(message_body([page, plain, page, plain])[0].count("ctTextHtml"), 2)
        self.assertEqual(message_body([plain, page, plain])[0].count("ctTextPlain"), 1)


class ConversationTests(ReaderTestCase):
    def add(self, folder, subject, hours, message_id, answers="", **fields):
        self.session.add(folder, message_id, NOON + timedelta(hours=hours), subject=subject, headers=[
            {"type": "mhMessageID", "value": message_id}, {"type": "mhInReplayTo", "value": answers}], **fields)

    def conversation(self, mail_id):
        self.reader.find()
        return [mail["id"][2:] for mail in self.reader.read_conversation(f"1|{mail_id}")["emails"]]

    def test_across_folders(self):
        self.add("in", "Plan", 0, "a")
        self.add("sent", "Re: Plan", 1, "b", "a")
        self.add("work", "Another subject", 2, "c", "b")
        self.add("in", "Plan", 3, "other")
        for mail_id in "abc":
            self.assertEqual(self.conversation(mail_id), ["a", "b", "c"])
        self.assertEqual(self.conversation("other"), ["other"])

    def test_deleted_original(self):
        self.add("in", "Re: Plan", 1, "b", "gone")
        self.add("in", "Re: Plan", 2, "c", "gone")
        self.assertEqual(self.conversation("b"), ["b", "c"])

    def test_without_the_header(self):
        bob = {"from": {"address": "me@x.com"}, "to": [{"address": "bob@y.com"}]}
        self.add("in", "Plan", 0, "a")
        self.add("in", "Plan", 1, "b")
        self.add("sent", "Re: Plan", 2, "c", **{**bob, "to": [{"address": "ann@x.com"}]})
        self.add("sent", "Re: Plan", 3, "d", **bob)  # Somebody else
        self.assertEqual(self.conversation("c"), ["b", "c"])
        self.assertEqual(self.conversation("b"), ["b", "c"])
        self.assertEqual(self.conversation("d"), ["d"])


class DraftTests(ReaderTestCase):
    def save(self, mail_id="A", text="Yes", **kwargs):
        self.reader.find()
        return self.reader.save_reply(f"1|{mail_id}", text, **kwargs)

    def test_reply(self):
        self.session.add("in", "A", NOON, to=[{"address": "me@x.com"}, {"address": "bob@y.com"}],
                         cc=[{"name": "Carl, B", "address": "carl@y.com"}, {"address": "ANN@x.com"}],
                         displayableParts=[{"contentType": "ctTextPlain", "content": "1 < 2"}])
        result = self.save(text="Line 1\n<Line 2>")
        draft, = self.session.created
        self.assertIs(draft["send"], False)
        self.assertEqual((draft["folderId"], draft["subject"], result["saved_in"]), ("drafts", "Re: A", "Drafts"))
        self.assertEqual(draft["to"], [{"name": "Ann", "address": "ann@x.com"}])
        self.assertNotIn("cc", draft)
        body = draft["displayableParts"][0]["content"]
        self.assertIn("Line 1<br>\n&lt;Line 2&gt;", body)
        self.assertLess(body.index("Q &amp; A"), body.index("1 &lt; 2"))
        self.save(reply_all=True)
        self.assertEqual(self.session.created[1]["cc"], [{"address": "bob@y.com"},
                                                         {"name": "Carl, B", "address": "carl@y.com"}])

    def test_addresses(self):
        self.session.add("in", "A", NOON, replyTo=[{"address": "desk@x.com"}])
        self.session.add("sent", "B", NOON, **{"from": {"address": "me@x.com"}, "to": [{"address": "bob@y.com"}]})
        self.assertEqual(self.save()["to"], "desk@x.com")
        self.assertEqual(self.save("B")["to"], "bob@y.com")

    def test_problems(self):
        self.session.add("in", "A", NOON)
        with self.assertRaisesRegex(ReadError, "no text"):
            self.save(text=" ")
        self.session.folders = [f for f in self.session.folders if f["id"] != "drafts"]
        with self.assertRaisesRegex(ReadError, "no Drafts"):
            self.save()
        self.assertEqual(self.session.created, [])


def text_pdf(text):
    """Make a PDF file with a line of text. Qt would need a font for that, and finds none in the tests on Windows."""
    line = f"BT /F1 24 Tf 72 700 Td ({text}) Tj ET"
    parts = ["<</Type/Catalog/Pages 2 0 R>>", "<</Type/Pages/Kids[3 0 R]/Count 1>>",
             "<</Type/Page/Parent 2 0 R/MediaBox[0 0 612 792]/Contents 4 0 R/Resources<</Font<</F1 5 0 R>>>>>>",
             f"<</Length {len(line)}>>stream\n{line}\nendstream",
             "<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>"]
    content, places = "%PDF-1.4\n", []
    for i, part in enumerate(parts, 1):
        places.append(len(content))
        content += f"{i} 0 obj{part}endobj\n"
    table = "".join(f"{place:010} 00000 n \n" for place in places)
    return (f"{content}xref\n0 {len(parts) + 1}\n0000000000 65535 f \n{table}trailer<</Size {len(parts) + 1}"
            f"/Root 1 0 R>>\nstartxref\n{len(content)}\n%%EOF").encode()


class AttachmentTests(ReaderTestCase):
    def office(self, **files):
        buffer = BytesIO()
        with zipfile.ZipFile(buffer, "w") as archive:
            for name, content in files.items():
                archive.writestr(name.replace("__", "/") + ".xml", f'<r xmlns:w="w">{content}</r>')
        return buffer.getvalue()

    def test_read_and_find_later(self):
        self.session.add("in", "A", NOON, attachments=[{"name": "a.txt", "url": "1"}, {"name": "a.txt", "url": "2"}])
        self.session.files = {"1": b"first", "2": "Gr\u00fc\u00dfe ".encode() * 20000}
        self.assertEqual(self.find(text="first"), [])
        self.assertEqual(self.reader.read_file("1|A", "a.txt")[0]["text"], "first")
        self.assertEqual(self.find(text="first"), ["A"])
        result = self.reader.read_file("1|A", "a (2).txt")[0]
        self.assertIn("start=60000", result["more"])
        self.session.files.clear()  # The text was kept
        self.assertNotIn("more", self.reader.read_file("1|A", "a (2).txt", 60000)[0])
        with self.assertRaisesRegex(ReadError, "These exist: a.txt, a \\(2\\).txt"):
            self.reader.read_file("1|A", "b.txt")

    def test_word_and_powerpoint(self):
        paragraph = "<w:p><w:r><w:t>{}</w:t></w:r></w:p>"
        cells = "".join(f"<w:tc>{paragraph.format(i)}</w:tc>" for i in (1, 2))
        content = self.office(word__document=paragraph.format("Hi") + f"<w:tbl><w:tr>{cells}</w:tr></w:tbl>")
        self.assertEqual(read_attachment("a.docx", content)["text"], "Hi\n1 | 2")
        content = self.office(ppt__slides__slide10=paragraph.format("End"), ppt__slides__slide2=paragraph.format("Go"))
        self.assertEqual(read_attachment("a.pptx", content)["text"], "[Slide 1]\nGo\n\n[Slide 2]\nEnd")

    def test_excel(self):
        try:
            from openpyxl import Workbook
        except ImportError:
            self.skipTest("openpyxl is not installed")
        book, buffer = Workbook(), BytesIO()
        book.active.append(["Day", "Tons"])
        book.active.append([datetime(2026, 3, 1), 4.5])
        book.save(buffer)
        self.assertEqual(read_attachment("a.xlsx", buffer.getvalue())["text"],
                         "[Sheet Sheet]\nDay\tTons\n2026-03-01 00:00:00\t4.5")

    def test_pdf_and_pictures(self):
        from PySide6.QtCore import QBuffer, QIODevice
        from PySide6.QtGui import QGuiApplication, QImage, QPainter, QPdfWriter
        app = QGuiApplication.instance() or QGuiApplication(sys.argv[:1])  # noqa: F841

        def pdf(draw):
            buffer = QBuffer()
            buffer.open(QIODevice.OpenModeFlag.WriteOnly)
            writer = QPdfWriter(buffer)
            painter = QPainter(writer)
            draw(painter)
            painter.end()
            return bytes(buffer.data())

        picture = QImage(3000, 1000, QImage.Format.Format_ARGB32)
        picture.fill(0)
        self.assertIn("Invoice number 12345", read_attachment("a.pdf", text_pdf("Invoice number 12345 for hay"))["text"])
        scan = read_attachment("scan.pdf", pdf(lambda p: p.drawImage(0, 0, picture)))
        self.assertEqual((scan["pages"], len(scan["pictures"])), (1, 1))
        buffer = QBuffer()
        buffer.open(QIODevice.OpenModeFlag.WriteOnly)
        picture.save(buffer, "PNG")
        small = QImage.fromData(read_attachment("a.png", bytes(buffer.data()))["pictures"][0])
        self.assertEqual((small.width(), small.height()), (1500, 500))
        self.assertGreater(small.pixelColor(5, 5).lightness(), 250)  # Transparent is white

    def test_bad_files(self):
        for name, content, message in (("a.pdf", b"%PDF-nonsense", "damaged"), ("a.docx", b"no", "could not be read"),
                                       ("a.exe", b"MZ", "can't be read"), ("a.png", b"", "not a picture")):
            with self.assertRaisesRegex(AttachmentError, message):
                read_attachment(name, content)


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
            self.assertEqual({tool.name for tool in tools}, {
                "list_mailboxes", "find_emails", "read_emails", "read_conversation", "read_attachment",
                "save_reply_draft"})
            self.assertEqual([tool.name for tool in tools if not tool.annotations.read_only_hint],
                             ["save_reply_draft"])

            async def call(name, **arguments):
                result = await client.call_tool(name, arguments)
                return result.is_error, result.content[0].text

            failed, text = await call("find_emails", unread_only=True, start="2026-03-01")
            self.assertFalse(failed, text)
            mail, = json.loads(text)["emails"]
            failed, text = await call("read_emails", ids=[mail["id"]])
            self.assertEqual(json.loads(text)["emails"][0]["text"], "The text")
            self.assertEqual(json.loads((await call("list_mailboxes"))[1])["accounts"][0]["account"], "me@x.com")
            self.assertEqual(len(json.loads((await call("read_conversation", id=mail["id"]))[1])["emails"]), 1)
            failed, text = await call("save_reply_draft", id=mail["id"], text="Fine")
            self.assertFalse(failed, text)
            with mock.patch.object(self.reader, "read_file", return_value=({"name": "a.png"}, [b"jpeg"])):
                result = await client.call_tool("read_attachment", {"id": mail["id"], "name": "a.png"})
            self.assertEqual([c.type for c in result.content], ["text", "image"])
            failed, text = await call("find_emails", start="soon")
            self.assertTrue(failed)
            self.assertIn("Unknown date: 'soon'", text)


@unittest.skipUnless(HAS_MCP, "Needs the MCP library")
class AccessTests(ReaderTestCase, unittest.IsolatedAsyncioTestCase):
    """The server as part of the app."""

    def setUp(self):
        super().setUp()
        with socket.socket() as free:
            free.bind(("127.0.0.1", 0))
            port = free.getsockname()[1]
        self.access = AssistantAccess(self.db, port, lambda: self.reader)
        self.url = f"http://127.0.0.1:{port}/mcp"
        self.addCleanup(self.access.stop)

    def turn(self, on):
        self.db.set_setting(SETTING, "1" if on else "0")
        return self.access.apply_setting()

    def post(self, **headers):
        return requests.post(self.url, json={"jsonrpc": "2.0", "id": 1, "method": "ping"}, timeout=10, headers={
            "Accept": "application/json, text/event-stream", **headers})

    def key(self):
        return {"Authorization": f"Bearer {self.access.get_key()}"}

    async def ask(self):
        import httpx2
        from mcp import Client
        from mcp.client.streamable_http import streamable_http_client
        async with httpx2.AsyncClient(headers=self.key(), timeout=10) as http:
            async with Client(streamable_http_client(self.url, http_client=http)) as client:
                result = await client.call_tool("list_mailboxes", {})
        return json.loads(result.content[0].text)["accounts"][0]["account"]

    def test_off_by_default(self):
        self.assertEqual(self.access.apply_setting(), "")
        self.assertFalse(self.access.is_running)
        with self.assertRaises(requests.exceptions.ConnectionError):
            self.post(**self.key())

    async def test_only_while_open(self):
        self.assertEqual(self.turn(True), "")
        self.assertEqual(await self.ask(), "me@x.com")
        started = time.monotonic()
        self.access.stop()  # Like when the window is closed
        self.assertLess(time.monotonic() - started, 4)
        with self.assertRaises(requests.exceptions.ConnectionError):
            self.post(**self.key())

    async def test_turned_off_and_on(self):
        self.turn(True)
        self.assertEqual(await self.ask(), "me@x.com")
        self.turn(False)
        self.assertFalse(self.access.is_running)
        self.reader = MailReader(self.db, MailStore(Path(self.db.db_path).with_name("again.db")), FakeSession)
        self.assertEqual(self.turn(True), "")
        self.assertEqual(await self.ask(), "me@x.com")

    def test_key(self):
        self.turn(True)
        self.assertEqual(self.post().status_code, 401)
        self.assertEqual(self.post(Authorization="Bearer wrong").status_code, 401)
        self.assertNotEqual(self.post(**self.key()).status_code, 401)
        # A web page that pretends to be this computer
        self.assertIn(self.post(**self.key(), Host="evil.com").status_code, (403, 421))
        path = Path(self.db.db_path).with_name("assistant.key")
        self.assertEqual(path.read_text(), self.access.get_key())
        if sys.platform != "win32":
            self.assertEqual(path.stat().st_mode & 0o777, 0o600)
        self.assertIn(self.access.get_key(), self.access.setup_command())
        self.assertIn(self.url, self.access.setup_command())

    def test_address_in_use(self):
        self.turn(True)
        other = AssistantAccess(self.db, self.access.port, lambda: self.reader)
        self.assertIn("open twice", other.apply_setting())
        self.assertFalse(other.is_running)

    def test_stopped_reader(self):
        self.reader.list_mailboxes()
        self.reader.stop()
        session = GuardedSession(KerioConfig(email="me@x.com", username="me", password="p", server="s"))
        session.stopped = True
        with self.assertRaises(requests.exceptions.ConnectionError):
            session._post("Mails.get", {}, None)


if __name__ == "__main__":
    unittest.main()
