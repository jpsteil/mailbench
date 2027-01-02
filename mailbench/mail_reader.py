"""Emails for an AI assistant: finding them, getting their text, and saving replies as drafts.

Nothing here can send, delete or change an email.
"""

import html
import json
import logging
import re
import threading
import time
from datetime import datetime, timedelta
from typing import Optional

import requests

from mailbench.addresses import format_address, is_valid_address
from mailbench.attachment_text import AttachmentError, read_attachment
from mailbench.kerio_client import (KerioConfig, KerioError, KerioSession, MessageError, SyncManager,
                                    embedded_image_pattern)
from mailbench.mail_store import MailStore, list_files, mail_body, search_query
from mailbench.mail_text import body_to_text, message_body

log = logging.getLogger(__name__)

# Searched only if asked for
SPECIAL_FOLDERS = ("drafts", "trash", "junk", "outbox", "quarantine")
MAX_RESULTS = 200
MAX_READ = 20
MAX_CONVERSATION = 40
MAX_TEXT = 60_000  # Of all emails that are read at once
SYNC_SECONDS = 40  # A large mailbox is copied in several steps, as assistants don't wait for long
_FRESH_SECONDS = 15
_RETRY_LOGIN_SECONDS = 300


class ReadError(Exception):
    """Something that the assistant can be told."""


class GuardedSession(KerioSession):
    """A session that can only read, and save drafts. It refuses everything else, whatever it is asked to do."""

    ALLOWED = frozenset(("Session.login", "Session.logout", "Session.whoAmI", "Folders.get", "Mails.get",
                         "Mails.getById"))

    stopped = False

    def _post(self, method, params, token, timeout=30):
        if self.stopped and method != "Session.logout":
            raise requests.exceptions.ConnectionError("Mailbench is closing")
        if method == "Mails.create":
            if not params["mails"] or not all(mail.get("send") is False and mail.get("folderId")
                                              for mail in params["mails"]):
                raise PermissionError("This connection can't send emails")
        elif method not in self.ALLOWED:
            raise PermissionError(f"{method} is not allowed, as this connection can only read and save drafts")
        return super()._post(method, params, token, timeout)

    def upload_attachment(self, *args, **kwargs):
        raise PermissionError("This connection can't upload files")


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


def _format_time(timestamp: Optional[float]) -> str:
    return f"{datetime.fromtimestamp(timestamp):%Y-%m-%dT%H:%M}" if timestamp is not None else ""


class MailReader:
    """Finds and reads the emails of the accounts that are set up in Mailbench, in a local copy of them.

    The copy is brought up to date before each answer. If the server can't be reached, it's used as it is.
    """

    def __init__(self, db, store: MailStore, create_session=GuardedSession):
        self.db = db
        self.store = store
        self._create_session = create_session
        self._helper = SyncManager(None, db)  # For the data of the server
        self._sessions: dict = {}  # account ID -> (login data, session)
        self._failed: dict = {}  # account ID -> (login data, time, error)
        self._synced: dict = {}  # account -> (time, notes)
        self._lock = threading.RLock()
        self._stopped = False

    def stop(self):
        """Give up what another thread is just doing, so that it can be closed soon."""
        self._stopped = True
        for _, session in list(self._sessions.values()):
            session.stopped = True

    def close(self):
        with self._lock:
            for _, session in self._sessions.values():
                session.logout(3)
            self._sessions.clear()
            self.store.close()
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
        if self._stopped:
            raise ReadError("Mailbench is closing")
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
        """Get the mail folders, with their kind.

        The mailbox itself is in the list too, but can't be opened. Administrators also get the archive of the server,
        which can have everyone's emails, so that is left out.
        """
        return [{"id": f["id"], "name": f.get("name", ""), "kind": self._helper.get_folder_type(f),
                 "unread": f.get("messageUnread"), "total": f.get("messageCount")}
                for f in session.call("Folders.get").get("list") or []
                if f.get("id") and f.get("type", "FMail") == "FMail" and f.get("placeType") != "FPlaceArchive"]

    @staticmethod
    def _key(account: dict) -> str:
        """Identify the mailbox, as the numbers of accounts can be used again."""
        return f"{account['email'].lower()}|{account['server'].lower()}"

    def _sync(self, accounts: list[dict]) -> list[str]:
        """Bring the local copy up to date. Returns what the assistant should know about it."""
        self.store.keep_accounts([self._key(account) for account in self.db.get_accounts()])
        notes = []
        deadline = time.monotonic() + SYNC_SECONDS
        for account in accounts:
            key = self._key(account)
            last, note = self._synced.get(key, (None, ""))
            if last is None or time.monotonic() - last > _FRESH_SECONDS:
                try:
                    session = self._session(account["id"])
                    missing = self.store.sync(session, key, self._folders(session), deadline)
                    note = (f"{account['email']}: {missing} older emails are not in the local copy yet, so they are "
                            "missing here. It continues with each call.") if missing else ""
                    last = None if missing else time.monotonic()
                except requests.exceptions.RequestException as e:
                    copied = self.store.last_sync(key)
                    if copied is None:
                        raise
                    note = (f"{account['email']}: the mail server could not be reached ({type(e).__name__}). "
                            f"This is from the local copy of {_format_time(copied)}.")
                    last = time.monotonic()  # Don't wait for it every time
                self._synced[key] = last, note
            if note:
                notes.append(note)
        return notes

    @staticmethod
    def _answer(notes: list[str], **content) -> dict:
        result = {"now": f"{datetime.now():%A %Y-%m-%dT%H:%M}", **content}
        if notes:
            result["incomplete"] = " ".join(notes)
        return result

    def list_mailboxes(self) -> dict:
        """Get the accounts and their folders."""
        with self._lock:
            result, notes = [], []
            for account in self._accounts():
                entry = {"account": account["email"]}
                try:
                    notes += self._sync([account])
                    entry["folders"] = [
                        {key: folder[key] for key in ("name", "kind", "unread", "total") if folder[key] is not None}
                        for folder in self.store.folders(self._key(account))]
                except ReadError as e:  # The others may work
                    entry["error"] = str(e)
                result.append(entry)
            return self._answer(notes, accounts=result)

    def find(self, start: Optional[str] = None, end: Optional[str] = None, unread_only: bool = False,
             flagged_only: bool = False, sender: Optional[str] = None, recipient: Optional[str] = None,
             subject: Optional[str] = None, text: Optional[str] = None, folder: Optional[str] = None,
             account: Optional[str] = None, limit: int = 100, offset: int = 0) -> dict:
        """Find emails, newest first."""
        first = parse_time(start) if start else None
        last = parse_time(end, is_end=True) if end else None
        if first and last and first >= last:
            raise ReadError("The start must be before the end")
        if text and not search_query(text):
            raise ReadError("The text to search for must have letters or digits")
        limit, offset = max(1, min(limit, MAX_RESULTS)), max(0, offset)
        wanted = (folder or "").strip().lower()
        with self._lock:
            accounts = {self._key(a): a for a in self._accounts(account)}
            notes = self._sync(list(accounts.values()))
            places = {(key, place["folder_id"]): place for key in accounts for place in self.store.folders(key)
                      if (wanted in (place["name"].lower(), place["kind"]) if wanted
                          else place["kind"] not in SPECIAL_FOLDERS)}
            if wanted and not places:
                raise ReadError(f"There is no folder {folder!r}. Use list_mailboxes to see them.")
            found, total = self.store.find(
                list(places), first and first.timestamp(), last and last.timestamp(), unread_only, flagged_only,
                *((value or "").strip() for value in (sender, recipient, subject, text)), limit, offset
            ) if places else ([], 0)
        result = self._answer(notes, searched_folders=[
            place["name"] if len(accounts) == 1 else f"{accounts[key]['email']}: {place['name']}"
            for (key, _), place in places.items()], total=total, emails=[
                self._describe(accounts[row["account"]], places[row["account"], row["folder_id"]], row)
                for row in found])
        if total > offset + limit:
            result["more"] = f"There are more. Continue with offset={offset + limit}."
        return result

    @staticmethod
    def _describe(account: dict, place, row) -> dict:
        result = {"id": f"{account['id']}|{row['item_id']}", "received": _format_time(row["received"]),
                  "from": row["sender"], "subject": row["subject"], "folder": place["name"]}
        if place["kind"] in ("sent", "drafts", "outbox"):
            result["to"] = row["recipients"][:300]
        for key, name in (("is_flagged", "flagged"), ("is_answered", "answered")):
            if row[key]:
                result[name] = True
        if row["files"] != "[]":
            result["attachments"] = True
        if not row["is_read"]:
            result["unread"] = True
        if row["excerpt"]:
            result["excerpt"] = " ".join(row["excerpt"].split())
        return result

    def _look_up(self, mail_id: str):
        """Get (account, row in the local copy) for an ID."""
        account_id, _, item_id = mail_id.partition("|")
        if not account_id.isdecimal() or not item_id:
            raise ReadError("Not an ID from find_emails")
        account = self.db.get_account(int(account_id))
        if not account:
            raise ReadError("This account no longer exists")
        row = self.store.get(self._key(account), item_id)
        if not row:
            raise ReadError("It no longer exists, or was moved to another folder")
        return account, row

    def read(self, ids: list[str], include_quotes: bool = False) -> dict:
        """Get the text of some emails. They stay unread."""
        ids = list(dict.fromkeys(ids))
        if not ids or len(ids) > MAX_READ:
            raise ReadError(f"Give 1 to {MAX_READ} IDs at a time")
        result = []
        with self._lock:
            for mail_id in ids:
                try:
                    account, row = self._look_up(mail_id)
                    result.append(self._read_one(account, row, MAX_TEXT // len(ids), include_quotes))
                except ReadError as e:
                    result.append({"id": mail_id, "error": str(e)})
        return {"emails": result}

    def read_conversation(self, mail_id: str) -> dict:
        """Get the texts of all emails that belong together, oldest first."""
        with self._lock:
            account, row = self._look_up(mail_id)
            notes = self._sync([account])
            rows = self.store.conversation(row, account["email"])
            folders = {place["folder_id"]: place["name"] for place in self.store.folders(row["account"])}
            shown = rows[-MAX_CONVERSATION:]
            emails = [{**self._read_one(account, r, MAX_TEXT // len(shown), False),
                       "folder": folders.get(r["folder_id"], "")} for r in shown]
        result = self._answer(notes, emails=emails)
        if len(rows) > len(shown):
            result["left_out"] = f"The {len(rows) - len(shown)} oldest emails"
        return result

    @staticmethod
    def _read_one(account: dict, row, room: int, include_quotes: bool) -> dict:
        text, has_quotes = body_to_text(mail_body(row), bool(row["is_html"]), row["subject"], include_quotes)
        result = {"id": f"{account['id']}|{row['item_id']}", "from": row["sender"], "to": row["recipients"],
                  "subject": row["subject"], "received": _format_time(row["received"])}
        if row["cc"]:
            result["cc"] = row["cc"]
        if row["files"] != "[]":
            result["attachments"] = json.loads(row["files"])
        result["text"] = text[:room]
        if len(text) > room:
            result["cut"] = f"{len(text) - room} more characters. Read fewer emails at once to get more."
        if has_quotes:
            result["earlier_messages"] = "Left out. Use read_conversation, or include_quotes, to get them."
        return result

    def _get_mail(self, account: dict, row) -> tuple[KerioSession, dict]:
        """Get an email from the server, for what isn't in the local copy."""
        session = self._session(account["id"])
        found = session.call("Mails.getById", {"ids": [row["item_id"]]}).get("result")
        if not found:
            raise ReadError("It no longer exists, or was moved to another folder")
        return session, found[0]

    def read_file(self, mail_id: str, name: str, start: int = 0) -> tuple[dict, list[bytes]]:
        """Get the text of an attachment, or pictures of it as JPEG."""
        with self._lock:
            account, row = self._look_up(mail_id)
            names = json.loads(row["files"])
            if name not in names:
                raise ReadError(f"There is no attachment {name!r}. " + (
                    f"These exist: {', '.join(names)}" if names else "This email has none."))
            text = self.store.file_text(row["id"], name)
            if text is None:
                session, mail = self._get_mail(account, row)
                file = next((f for f in list_files(mail, message_body(mail.get("displayableParts"))[0])
                             if f["name"] == name), None)
                if not file or not file.get("url"):
                    raise ReadError("The server doesn't have this attachment any more")
                try:
                    content = read_attachment(name, session.download_attachment(file["url"], name))
                except AttachmentError as e:
                    raise ReadError(str(e)) from e
                if "pictures" in content:
                    result = {"name": name}
                    if content["pages"] > len(content["pictures"]):
                        result["left_out"] = (f"Only the first {len(content['pictures'])} of {content['pages']} pages "
                                              "are shown")
                    return result, content["pictures"]
                text = content["text"]
                self.store.save_file_text(row, name, text)
        start = max(0, start)
        result = {"name": name, "text": text[start:start + MAX_TEXT] or "(no text)"}
        if len(text) > start + MAX_TEXT:
            result["more"] = f"{len(text) - start - MAX_TEXT} more characters. Continue with start={start + MAX_TEXT}."
        return result, []

    def save_reply(self, mail_id: str, text: str, reply_all: bool = False) -> dict:
        """Save a reply in the Drafts folder, for the user to check and send.

        It can only go to the people in the email itself, so that no other email can have it sent elsewhere.
        """
        if not text.strip():
            raise ReadError("The reply has no text")
        with self._lock:
            account, row = self._look_up(mail_id)
            session, mail = self._get_mail(account, row)
            folder = next((f for f in self._folders(session) if f["kind"] == "drafts"), None)
            if not folder:
                raise ReadError("There is no Drafts folder")
            own = account["email"].lower()

            def people(key):
                value = mail.get(key) or []
                return [p for p in (value if isinstance(value, list) else [value])
                        if isinstance(p, dict) and is_valid_address(p.get("address") or "")]

            to = people("replyTo") or people("from")
            if all(p["address"].lower() == own for p in people("from")):  # Following up on one's own email
                to = people("to")
            if not to:
                raise ReadError("This email has no address to reply to")
            seen = {own} | {p["address"].lower() for p in to}
            cc = []
            for person in people("to") + people("cc") if reply_all else []:
                if person["address"].lower() not in seen:
                    seen.add(person["address"].lower())
                    cc.append(person)
            to, cc = ([format_address(p.get("name") or "", p["address"]) for p in group] for group in (to, cc))
            subject = mail.get("subject") or ""
            if not subject.lower().startswith("re:"):
                subject = f"Re: {subject}"
            draft = self._helper._build_mail(session, to, cc, None, subject,
                                             self._reply_body(session, row, text), None)
            # As in SyncManager.create_draft()
            draft.update(send=False, isSeen=True, isMDNSent=True, folderId=folder["id"])
            try:
                self._helper._create_mail(session, draft)
            except MessageError as e:
                raise ReadError(f"The draft could not be saved: {e}") from e
            except requests.exceptions.RequestException as e:
                raise ReadError("The server didn't answer, so the draft may or may not be in the Drafts folder "
                                f"({type(e).__name__})") from e
            self._synced.pop(self._key(account), None)
        result = {"saved_in": folder["name"], "to": ", ".join(to), "subject": subject,
                  "note": "It was not sent. The user can check, change and send it in Mailbench or webmail."}
        if cc:
            result["cc"] = ", ".join(cc)
        return result

    @staticmethod
    def _reply_body(session, row, text: str) -> str:
        """Build the HTML of a reply like the one of the compose window."""
        def to_html(value):
            return html.escape(value).replace("\n", "<br>\n")

        signature = session.get_signature()
        if signature and "<" not in signature:
            signature = to_html(signature)
        # Pictures on the server would have to be uploaded again
        pattern = embedded_image_pattern(session.config.server)
        signature = re.sub(r"<img\b[^>]*>", lambda m: "" if pattern.search(m.group()) else m.group(), signature or "",
                           flags=re.IGNORECASE)
        original = body_to_text(mail_body(row), bool(row["is_html"]), row["subject"], with_quotes=True)[0]
        when = f"On {datetime.fromtimestamp(row['received']):%B %d, %Y at %I:%M %p}, " if row["received"] else ""
        return f"""<html><body>
<p>{to_html(text.strip())}</p>
{f'<p><br></p>{signature}' if signature else ''}
<p style="color: #666;">{when}{html.escape(row['sender'])} wrote:</p>
<table border="0" cellspacing="0" cellpadding="0">
<tr>
<td style="background-color: #ccc; width: 3px;"></td>
<td style="padding-left: 10px;">{to_html(original)}</td>
</tr>
</table>
</body></html>"""
