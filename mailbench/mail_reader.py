"""Reading emails for an AI assistant: finding them, and getting their text. Nothing here can change a mailbox."""

import re
import threading
import time
from datetime import datetime, timedelta
from html.parser import HTMLParser
from typing import Optional

from mailbench.addresses import format_address
from mailbench.calendar_data import parse_datetime
from mailbench.kerio_client import KerioConfig, KerioError, KerioSession, SyncManager
from mailbench.quoted_text import find_text_quote, fold_quotes

# Searched only if asked for
SPECIAL_FOLDERS = ("sent", "drafts", "trash", "junk", "outbox", "quarantine")
MAX_RESULTS = 200
MAX_READ = 20
MAX_SCANNED = 20_000  # Per folder
MAX_TEXT = 60_000  # Of all emails that are read at once
_RETRY_LOGIN_SECONDS = 300


class ReadError(Exception):
    """Something that the assistant can be told."""


class ReadOnlySession(KerioSession):
    """A session that refuses everything that could change the mailbox, whatever it is asked to do."""

    ALLOWED = frozenset(("Session.login", "Session.logout", "Session.whoAmI", "Folders.get", "Mails.get",
                         "Mails.getById"))

    def _post(self, method, params, token, timeout=30):
        if method not in self.ALLOWED:
            raise PermissionError(f"{method} is not allowed, as this connection can only read")
        return super()._post(method, params, token, timeout)

    def upload_attachment(self, *args, **kwargs):
        raise PermissionError("This connection can only read")


class _TextExtractor(HTMLParser):
    """Gets the text of an email that a person would see."""

    _BLOCKS = {"p", "div", "br", "tr", "li", "table", "ul", "ol", "blockquote", "hr", "pre",
               "h1", "h2", "h3", "h4", "h5", "h6"}
    _SKIPPED = {"head", "style", "script", "title"}
    _VOID = {"area", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track", "wbr"}
    _HIDDEN = re.compile(r"display\s*:\s*none|visibility\s*:\s*hidden|font-size\s*:\s*0(?![.\d]*[1-9])", re.IGNORECASE)

    def __init__(self, keep_hidden: bool):
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self.has_quote = False
        self._keep_hidden = keep_hidden
        self._skipping = ""  # The tag whose end is awaited
        self._depth = 0

    def handle_starttag(self, tag, attrs):
        if self._skipping:
            self._depth += tag == self._skipping
            return
        values = {name: value or "" for name, value in attrs}
        is_quote = tag == "details" and values.get("class") == "mailbench-quote"
        is_hidden = not self._keep_hidden and ("hidden" in values or self._HIDDEN.search(values.get("style", "")))
        if tag not in self._VOID and (is_quote or is_hidden or tag in self._SKIPPED):
            self.has_quote |= is_quote
            self._skipping, self._depth = tag, 1
            return
        if tag in self._BLOCKS:
            self.parts.append("\n")
        elif tag in ("td", "th"):
            self.parts.append(" ")
        if tag == "li":
            self.parts.append("- ")

    def handle_endtag(self, tag):
        if self._skipping:
            self._depth -= tag == self._skipping
            if not self._depth:
                self._skipping = ""
        elif tag in self._BLOCKS:
            self.parts.append("\n")

    def handle_data(self, data):
        if not self._skipping:
            self.parts.append(re.sub(r"\s+", " ", data))


def _tidy(text: str) -> str:
    # Invisible characters fill up the previews of newsletters
    text = re.sub(r"[\u00ad\u034f\u061c\u200b-\u200f\u2060-\u2064\ufeff\U000e0000-\U000e007f]", "", text)
    text = re.sub(r"[^\S\n]+", " ", text)
    return re.sub(r"\n{3,}", "\n\n", re.sub(r" ?\n ?", "\n", text)).strip()


def body_to_text(body: str, is_html: bool, subject: str = "", with_quotes: bool = False) -> tuple[str, bool]:
    """Get the readable text of an email. Returns (text, whether earlier messages below it were left out)."""
    if not is_html:
        start = None
        if not with_quotes and not re.match(r"\s*(fwd?|wg|tr)\s*:", subject, re.IGNORECASE):
            start = find_text_quote(body.splitlines(keepends=True))
        return _tidy(body if start is None else body[:start]), start is not None
    source = body if with_quotes else fold_quotes(body, subject)
    for keep_hidden in (False, True):  # Rather show too much than nothing
        extractor = _TextExtractor(keep_hidden)
        extractor.feed(source)
        extractor.close()
        text = _tidy("".join(extractor.parts))
        if text:
            break
    return text, extractor.has_quote


def parse_time(text: str, is_end: bool = False) -> datetime:
    """Parse a day or a time in the local time zone. As an end, a day counts as a whole."""
    try:
        value = datetime.fromisoformat(text.strip())
    except ValueError:
        raise ReadError(f"Unknown date: {text!r}. Write it like 2026-03-31 or 2026-03-31T14:30.") from None
    if value.tzinfo:
        value = value.astimezone().replace(tzinfo=None)
    elif is_end and re.fullmatch(r"[\d-]+|\d{4}-?W\S+", text.strip()):
        value += timedelta(days=1)
    return value


def _local_time(text: str) -> Optional[datetime]:
    try:
        return parse_datetime(text)[0]
    except ValueError:
        return None


class MailReader:
    """Finds and reads the emails of the accounts that are set up in Mailbench."""

    def __init__(self, db, create_session=ReadOnlySession):
        self.db = db
        self._create_session = create_session
        self._helper = SyncManager(None, db)  # For reading the answers of the server
        self._sessions: dict = {}  # account ID -> (login data, session)
        self._failed: dict = {}  # account ID -> (login data, time, error)
        self._lock = threading.RLock()

    def close(self):
        with self._lock:
            for _, session in self._sessions.values():
                session.logout(3)
            self._sessions.clear()
        self._helper.executor.shutdown(wait=False)

    def _accounts(self, name: Optional[str] = None) -> list[dict]:
        accounts = self.db.get_accounts()
        if not accounts:
            raise ReadError("No account is set up yet. Add one in Mailbench first.")
        if name:
            wanted = name.strip().lower()
            found = [a for a in accounts if wanted in (a["name"].lower(), a["email"].lower())]
            if not found:
                raise ReadError(f"There is no account {name!r}. These exist: "
                                + ", ".join(a["email"] for a in accounts))
            return found
        return accounts

    def _session(self, account_id: int):
        account = self.db.get_account(account_id)
        if not account:
            raise ReadError("This account no longer exists")
        login = tuple(account[key] for key in ("server", "email", "username", "password"))
        known = self._sessions.get(account_id)
        if known and known[0] == login:
            return known[1]
        if not account["password"]:
            raise ReadError(f"The password of {account['email']} is not in the keyring. "
                            "Enter it in Mailbench under Accounts.")
        failed = self._failed.get(account_id)
        # Trying a wrong password over and over could lock the account
        if failed and failed[0] == login and time.monotonic() - failed[1] < _RETRY_LOGIN_SECONDS:
            raise ReadError(failed[2])
        session = self._create_session(KerioConfig(
            email=account["email"], username=account["username"], password=account["password"],
            server=account["server"]))
        try:
            if not session.login():
                raise KerioError("no session")
        except KerioError as e:
            error = f"Logging in as {account['email']} failed: {e.message}"
            self._failed[account_id] = (login, time.monotonic(), error)
            raise ReadError(error) from e
        self._failed.pop(account_id, None)
        self._sessions[account_id] = (login, session)
        return session

    def _folders(self, session) -> list[dict]:
        """Get the mail folders, with their kind."""
        return [{"id": f["id"], "name": f.get("name", ""), "kind": self._helper.get_folder_type(f),
                 "unread": f.get("messageUnread"), "total": f.get("messageCount")}
                for f in session.call("Folders.get").get("list") or []
                if f.get("id") and f.get("type") not in ("FContact", "FCalendar", "FTask", "FNote")]

    def list_mailboxes(self) -> dict:
        """Get the accounts and their folders."""
        with self._lock:
            result = []
            for account in self._accounts():
                entry = {"account": account["email"]}
                try:
                    entry["folders"] = [
                        {key: folder[key] for key in ("name", "kind", "unread", "total") if folder[key] is not None}
                        for folder in self._folders(self._session(account["id"]))]
                except ReadError as e:  # The others may work
                    entry["error"] = str(e)
                result.append(entry)
            return {"now": f"{datetime.now():%A %Y-%m-%dT%H:%M}", "accounts": result}

    def find(self, start: Optional[str] = None, end: Optional[str] = None, unread_only: bool = False,
             flagged_only: bool = False, sender: Optional[str] = None, subject: Optional[str] = None,
             folder: Optional[str] = None, account: Optional[str] = None, limit: int = 100, offset: int = 0) -> dict:
        """Find emails, newest first."""
        first = parse_time(start) if start else None
        last = parse_time(end, is_end=True) if end else None
        if first and last and first >= last:
            raise ReadError("The start must be before the end")
        limit, offset = max(1, min(limit, MAX_RESULTS)), max(0, offset)
        wanted = (folder or "").strip().lower()
        sender, subject = (sender or "").strip().lower(), (subject or "").strip().lower()

        def matches(mail, received):
            return ((not first or received and received >= first) and (not last or received and received < last)
                    and not (unread_only and mail["is_read"]) and not (flagged_only and not mail["is_flagged"])
                    and sender in f"{mail['sender_name']} <{mail['sender_email']}>".lower()
                    and subject in mail["subject"].lower())

        found, searched, incomplete, more = [], [], [], False
        with self._lock:
            for entry in self._accounts(account):
                session = self._session(entry["id"])
                for place in self._folders(session):
                    if wanted not in (place["name"].lower(), place["kind"]) if wanted \
                            else place["kind"] in SPECIAL_FOLDERS:
                        continue
                    searched.append(place["name"] if len(self._accounts()) == 1
                                    else f"{entry['email']}: {place['name']}")
                    if unread_only and place["unread"] == 0:
                        continue
                    mails, has_more, is_cut = self._scan(session, place, first, matches, offset + limit)
                    found += [(received, entry, place, mail) for received, mail in mails]
                    more |= has_more
                    if is_cut:
                        incomplete.append(place["name"])
        if wanted and not searched:
            raise ReadError(f"There is no folder {folder!r}. Use list_mailboxes to see them.")
        found.sort(key=lambda item: item[0] or datetime.min, reverse=True)
        page = found[offset:offset + limit]
        more |= len(found) > offset + limit
        result = {"now": f"{datetime.now():%A %Y-%m-%dT%H:%M}", "searched_folders": searched,
                  "emails": [self._describe(*item) for item in page]}
        if more:
            result["more"] = f"There are more. Continue with offset={offset + limit}."
        else:
            result["total"] = len(found)
        if incomplete:
            result["incomplete"] = (f"Only the newest {MAX_SCANNED} emails were searched in: {', '.join(incomplete)}. "
                                    "Older ones can be missing.")
        return result

    def _scan(self, session, place: dict, first: Optional[datetime], matches, enough: int) -> tuple[list, bool, bool]:
        """Go through a folder from the newest email. Returns (emails found, whether there are more, whether it gave up).

        The dates are compared here, as not every server version can search by them.
        """
        found, seen, unread, position = [], set(), 0, 0
        size = self._helper.FIRST_PAGE_SIZE
        while True:
            page, total = self._helper._query_message_list(session, place["id"], position, size)
            new = [mail for mail in page if mail["item_id"] not in seen]
            for mail in new:
                seen.add(mail["item_id"])
                unread += not mail["is_read"]
                received = _local_time(mail["date_received"])
                if first and received and received < first:
                    return found, False, False
                if matches(mail, received):
                    if len(found) == enough:
                        return found, True, False
                    found.append((received, mail))
            position += len(page)
            if not new or (position >= total if total else len(page) < size):
                return found, False, False
            if len(seen) >= MAX_SCANNED:
                return found, False, True
            position = max(0, position - self._helper.PAGE_OVERLAP)
            size = self._helper.PAGE_SIZE

    @staticmethod
    def _describe(received, account, place, mail) -> dict:
        result = {
            "id": f"{account['id']}|{mail['item_id']}",
            "received": f"{received:%Y-%m-%dT%H:%M}" if received else mail["date_received"],
            "from": format_address(mail["sender_name"], mail["sender_email"]),
            "subject": mail["subject"],
            "folder": place["name"],
        }
        if place["kind"] in ("sent", "drafts", "outbox"):
            others = mail["to_count"] - 1
            result["to"] = (format_address(mail["to_name"], mail["to_email"]) if mail["to_email"] else mail["to_name"]) \
                + (f" and {others} more" if others > 0 else "")
        for key, name in (("is_flagged", "flagged"), ("is_answered", "answered"), ("has_attachments", "attachments")):
            if mail[key]:
                result[name] = True
        if not mail["is_read"]:
            result["unread"] = True
        return result

    def read(self, ids: list[str], include_quotes: bool = False) -> dict:
        """Get the text of some emails. They stay unread."""
        ids = list(dict.fromkeys(ids))
        if not ids or len(ids) > MAX_READ:
            raise ReadError(f"Give 1 to {MAX_READ} IDs at a time")
        room = MAX_TEXT // len(ids)
        with self._lock:
            return {"emails": [self._read_one(mail_id, room, include_quotes) for mail_id in ids]}

    def _read_one(self, mail_id: str, room: int, include_quotes: bool) -> dict:
        account_id, _, item_id = mail_id.partition("|")
        if not account_id.isdecimal() or not item_id:
            return {"id": mail_id, "error": "Not an ID from find_emails"}
        try:
            session = self._session(int(account_id))
            found = session.call("Mails.getById", {"ids": [item_id]}).get("result")
        except (KerioError, ReadError) as e:
            return {"id": mail_id, "error": getattr(e, "message", str(e))}
        if not isinstance(found, list) or not found:
            return {"id": mail_id, "error": "It no longer exists, or was moved to another folder"}
        mail = found[0]

        def people(key):
            value = mail.get(key) or []
            return ", ".join(format_address(p.get("name", ""), p.get("address", "")) if p.get("address")
                             else p.get("name", "") for p in (value if isinstance(value, list) else [value]))

        parts = {part.get("contentType"): part.get("content") or "" for part in
                 reversed(mail.get("displayableParts") or [])}  # The first one of each type counts
        is_html = bool(parts.get("ctTextHtml"))
        subject = mail.get("subject") or ""
        text, has_quotes = body_to_text(parts.get("ctTextHtml") or parts.get("ctTextPlain") or "", is_html, subject,
                                        include_quotes)
        received = _local_time(mail.get("receiveDate", ""))
        result = {"id": mail_id, "from": people("from"), "to": people("to"), "subject": subject}
        if received:
            result["received"] = f"{received:%Y-%m-%dT%H:%M}"
        if people("cc"):
            result["cc"] = people("cc")
        names = [a.get("name") or "attachment" for a in mail.get("attachments") or []
                 if not (a.get("contentId") and f"cid:{a['contentId']}" in parts.get("ctTextHtml", ""))]
        if names:
            result["attachments"] = names
        result["text"] = text[:room]
        if len(text) > room:
            result["cut"] = f"{len(text) - room} more characters. Read fewer emails at once to get more."
        if has_quotes:
            result["earlier_messages"] = "Left out. Use include_quotes to get them."
        return result
