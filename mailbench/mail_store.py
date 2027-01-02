"""A local copy of the emails on the server, for searching them and for reading them offline.

The server stays the master: this only follows it, and can be deleted at any time to be filled again. It holds
the emails themselves, so only the user may read the file.
"""

import json
import logging
import os
import re
import sqlite3
import threading
import time
import zlib
from datetime import datetime
from pathlib import Path
from typing import Callable, Optional

from mailbench.addresses import format_address
from mailbench.calendar_data import parse_datetime
from mailbench.kerio_client import KerioError
from mailbench.mail_text import body_to_text, message_body

log = logging.getLogger(__name__)

_VERSION = 1  # Of the tables. The copy is made again if it changes.
_TABLES = """
CREATE TABLE folders (
    account TEXT NOT NULL, folder_id TEXT NOT NULL, name TEXT NOT NULL, kind TEXT NOT NULL,
    unread INTEGER, total INTEGER, PRIMARY KEY (account, folder_id));
CREATE TABLE mails (
    id INTEGER PRIMARY KEY, account TEXT NOT NULL, item_id TEXT NOT NULL, folder_id TEXT NOT NULL, watermark INTEGER,
    received REAL, sender TEXT NOT NULL, recipients TEXT NOT NULL, cc TEXT NOT NULL, addresses TEXT NOT NULL,
    subject TEXT NOT NULL, base_subject TEXT NOT NULL, message_id TEXT NOT NULL, in_reply_to TEXT NOT NULL,
    is_read INTEGER NOT NULL, is_flagged INTEGER NOT NULL, is_answered INTEGER NOT NULL,
    body BLOB NOT NULL, is_html INTEGER NOT NULL, files TEXT NOT NULL, UNIQUE (account, item_id));
CREATE INDEX mails_received ON mails (received);
CREATE INDEX mails_folder ON mails (account, folder_id);
CREATE INDEX mails_subject ON mails (account, base_subject);
CREATE INDEX mails_message_id ON mails (account, message_id);
CREATE INDEX mails_reply ON mails (account, in_reply_to);
CREATE TABLE file_texts (mail INTEGER NOT NULL, name TEXT NOT NULL, text TEXT NOT NULL, PRIMARY KEY (mail, name));
CREATE TABLE synced (account TEXT PRIMARY KEY, time REAL NOT NULL);
CREATE VIRTUAL TABLE mail_search USING fts5(subject, people, text, files, tokenize="unicode61 remove_diacritics 2");
"""
_REPLY_PREFIX = re.compile(r"\s*(?:re|aw|sv|antw|fwd?|wg|tr)\s*(?:\[\d+\])?\s*:\s*", re.IGNORECASE)
_LIST_PAGE = 1000
_FETCH_SIZE = 50
_GUESS_DAYS = 30


def base_subject(subject: str) -> str:
    """Get a subject without "Re:" and the like, for comparing."""
    while match := _REPLY_PREFIX.match(subject):
        subject = subject[match.end():]
    return " ".join(subject.split()).casefold()


def list_files(mail: dict, body: str) -> list[dict]:
    """Get the attachments of an email from the server, leaving out the images shown in its text.

    Each is the server's data with a name that no other one has.
    """
    result, names = [], set()
    for file in mail.get("attachments") or []:
        if file.get("contentId") and f"cid:{file['contentId']}" in body:
            continue
        name = original = file.get("name") or "attachment"
        number = 2
        while name in names:
            stem, suffix = os.path.splitext(original)
            name = f"{stem} ({number}){suffix}"
            number += 1
        names.add(name)
        result.append({**file, "name": name})
    return result


def search_query(text: str) -> str:
    """Convert what was typed for the full-text search. All words must occur, and "quoted words" in that order."""
    terms = [term.strip('"') for term in re.findall(r'"[^"]+"|[^\s"]+', text)]
    return " ".join(f'"{term}"*' for term in terms if re.search(r"\w", term))


class MailStore:
    """The file with the local copy. Can be used from several threads and programs."""

    def __init__(self, path: Path | str):
        self._path = str(path)
        self._lock = threading.RLock()
        self._unreadable: set = set()  # (account, item ID) of emails that the server failed to give
        try:
            self._open()
        except sqlite3.OperationalError:  # Like a full disk, which a new file wouldn't solve
            raise
        except sqlite3.DatabaseError as e:
            log.warning("The local copy of the emails is damaged, and is made again: %s", e)
            self._db.close()
            for suffix in ("", "-wal", "-shm"):
                Path(self._path + suffix).unlink(missing_ok=True)
            self._open()

    def _open(self):
        if self._path != ":memory:":
            os.close(os.open(self._path, os.O_CREAT | os.O_RDWR, 0o600))
            os.chmod(self._path, 0o600)
        self._db = sqlite3.connect(self._path, timeout=30, check_same_thread=False, isolation_level=None)
        self._db.row_factory = sqlite3.Row
        self._db.create_function("contains", 2, lambda text, part: part in text.casefold(), deterministic=True)
        self._db.execute("PRAGMA journal_mode = WAL")
        self._db.execute("PRAGMA synchronous = NORMAL")
        self._db.execute("PRAGMA secure_delete = ON")  # Deleted emails should be gone here too
        with self._change():  # Another program could be doing the same
            if self._db.execute("PRAGMA user_version").fetchone()[0] != _VERSION:
                for table in ("mail_search", "folders", "mails", "file_texts", "synced"):
                    self._db.execute(f"DROP TABLE IF EXISTS {table}")
                for statement in _TABLES.split(";\n"):
                    self._db.execute(statement)
                self._db.execute(f"PRAGMA user_version = {_VERSION}")

    def close(self):
        with self._lock:
            self._db.close()

    def _change(self):
        return _Transaction(self._db, self._lock)

    def _rows(self, sql: str, values=()) -> list[sqlite3.Row]:
        with self._lock:
            return self._db.execute(sql, values).fetchall()

    # ==================== Following the server ====================

    def sync(self, session, account: str, folders: list[dict], deadline: float,
             now: Callable[[], float] = time.monotonic) -> int:
        """Make the copy the same as the server, newest emails first.

        Stops when the deadline has passed, and continues the next time. Returns how many emails are still missing.
        """
        with self._change():
            self._db.execute("DELETE FROM folders WHERE account = ?", (account,))
            self._db.executemany("INSERT INTO folders VALUES (?, ?, ?, ?, ?, ?)", [
                (account, f["id"], f["name"], f["kind"], f["unread"], f["total"]) for f in folders])
        known = {row["item_id"]: row for row in self._rows(
            "SELECT id, item_id, folder_id, watermark, is_read, is_flagged, is_answered FROM mails WHERE account = ?",
            (account,))}
        present, flags, wanted = set(), [], []
        for folder in folders:
            for mail in self._list(session, folder["id"]):
                item_id = mail["id"]
                present.add(item_id)
                old = known.get(item_id)
                values = tuple(int(bool(mail.get(key))) for key in ("isSeen", "isFlagged", "isAnswered"))
                # Only drafts change their text
                if not old or folder["kind"] == "drafts" and old["watermark"] != mail.get("watermark"):
                    if (account, item_id) not in self._unreadable:
                        wanted.append((_timestamp(mail.get("receiveDate")) or 0, item_id))
                elif (old["is_read"], old["is_flagged"], old["is_answered"], old["folder_id"]) != (
                        *values, folder["id"]):
                    flags.append((*values, folder["id"], old["id"]))
        with self._change():
            self._delete([row["id"] for item_id, row in known.items() if item_id not in present])
            self._db.executemany("UPDATE mails SET is_read = ?, is_flagged = ?, is_answered = ?, folder_id = ? "
                                 "WHERE id = ?", flags)
        wanted = [item_id for _, item_id in sorted(wanted, reverse=True)]
        while wanted and now() < deadline:
            self._save(account, self._fetch(session, account, wanted[:_FETCH_SIZE]))
            del wanted[:_FETCH_SIZE]
        with self._change():
            self._db.execute("INSERT OR REPLACE INTO synced VALUES (?, ?)", (account, time.time()))
        return len(wanted)

    @staticmethod
    def _list(session, folder_id: str) -> list[dict]:
        """Get the IDs and marks of everything in a folder."""
        found: dict = {}
        position = 0
        while True:
            result = session.call("Mails.get", {"folderIds": [folder_id], "query": {
                "fields": ["id", "watermark", "receiveDate", "isSeen", "isFlagged", "isAnswered"],
                "start": position, "limit": _LIST_PAGE,
                "orderBy": [{"columnName": "receiveDate", "direction": "Desc", "caseSensitive": False}]}})
            page = [mail for mail in result.get("list") or [] if mail.get("id")]
            is_new = any(mail["id"] not in found for mail in page)
            found.update((mail["id"], mail) for mail in page)
            position += len(page)
            if not is_new or position >= result.get("totalItems", 0):
                return list(found.values())
            position -= 20  # Emails can be deleted in the meantime, which moves up the others

    def _fetch(self, session, account: str, item_ids: list[str]) -> list[dict]:
        """Get whole emails. One that the server can't give doesn't keep the others from being copied."""
        try:
            found = session.call("Mails.getById", {"ids": item_ids}).get("result") or []
        except KerioError as e:
            if len(item_ids) > 1:
                return [mail for item_id in item_ids for mail in self._fetch(session, account, [item_id])]
            log.warning("An email could not be copied: %s", e.message)
            found = []
        found = [mail for mail in found if isinstance(mail, dict) and mail.get("id")]
        self._unreadable |= {(account, item_id) for item_id in set(item_ids) - {mail["id"] for mail in found}}
        return found

    def _save(self, account: str, mails: list[dict]):
        rows = [self._convert(account, mail) for mail in mails]
        with self._change():
            for row, text in rows:
                old = self._db.execute("SELECT id FROM mails WHERE account = ? AND item_id = ?",
                                       (account, row["item_id"])).fetchone()
                if old:
                    self._delete([old["id"]])
                new_id = self._db.execute(
                    f"INSERT INTO mails ({', '.join(row)}) VALUES ({', '.join('?' * len(row))})",
                    tuple(row.values())).lastrowid
                self._db.execute("INSERT INTO mail_search (rowid, subject, people, text, files) VALUES (?, ?, ?, ?, ?)", (
                    new_id, row["subject"], "\n".join((row["sender"], row["recipients"], row["cc"])), text,
                    "\n".join(json.loads(row["files"]))))

    @staticmethod
    def _convert(account: str, mail: dict) -> tuple[dict, str]:
        """Get the row for an email from the server, and its text for searching."""
        body, is_html = message_body(mail.get("displayableParts"))
        subject = mail.get("subject") or ""
        people = {key: [p for p in (value if isinstance(value, list) else [value]) if isinstance(p, dict)]
                  for key in ("from", "to", "cc", "bcc") for value in [mail.get(key) or []]}
        names = {key: ", ".join(format_address(p.get("name") or "", p["address"]) if p.get("address")
                                else p.get("name") or "" for p in people[key]) for key in people}
        # The server spells it like this
        headers = {h.get("type"): (h.get("value") or "").strip() for h in mail.get("headers") or []}
        return {
            "account": account, "item_id": mail["id"], "folder_id": mail.get("folderId") or "",
            "watermark": mail.get("watermark"), "received": _timestamp(mail.get("receiveDate")),
            "sender": names["from"], "recipients": ", ".join(filter(None, (names["to"], names["bcc"]))),
            "cc": names["cc"],
            "addresses": "\n".join(sorted({(p.get("address") or "").lower() for p in sum(people.values(), [])} - {""})),
            "subject": subject, "base_subject": base_subject(subject), "message_id": headers.get("mhMessageID", ""),
            "in_reply_to": headers.get("mhInReplayTo") or headers.get("mhInReplyTo", ""),
            "is_read": int(bool(mail.get("isSeen"))), "is_flagged": int(bool(mail.get("isFlagged"))),
            "is_answered": int(bool(mail.get("isAnswered"))),
            "body": zlib.compress(body.encode("utf-8", "replace")), "is_html": int(is_html),
            "files": json.dumps([file["name"] for file in list_files(mail, body)]),
        }, body_to_text(body, is_html, subject, with_quotes=True)[0]

    def _delete(self, ids: list[int]):
        for table, column in (("mail_search", "rowid"), ("file_texts", "mail"), ("mails", "id")):
            self._db.executemany(f"DELETE FROM {table} WHERE {column} = ?", [(i,) for i in ids])

    def keep_accounts(self, accounts: list[str]):
        """Remove the emails of accounts that are no longer set up."""
        for row in self._rows("SELECT DISTINCT account FROM folders UNION SELECT DISTINCT account FROM mails"):
            if row["account"] not in accounts:
                with self._change():
                    self._delete([r["id"] for r in self._db.execute("SELECT id FROM mails WHERE account = ?", tuple(row))])
                    for table in ("folders", "synced"):
                        self._db.execute(f"DELETE FROM {table} WHERE account = ?", tuple(row))

    def last_sync(self, account: str) -> Optional[float]:
        rows = self._rows("SELECT time FROM synced WHERE account = ?", (account,))
        return rows[0]["time"] if rows else None

    # ==================== Looking things up ====================

    def folders(self, account: str) -> list[sqlite3.Row]:
        return self._rows("SELECT * FROM folders WHERE account = ? ORDER BY rowid", (account,))

    def find(self, places: list[tuple[str, str]], start: Optional[float], end: Optional[float], unread: bool,
             flagged: bool, sender: str, recipient: str, subject: str, text: str, limit: int, offset: int
             ) -> tuple[list[sqlite3.Row], int]:
        """Find emails in some (account, folder ID), newest first. Returns (those of the page, number of all)."""
        conditions, values = ["(m.account, m.folder_id) IN (VALUES " + ", ".join(["(?, ?)"] * len(places)) + ")"], []
        for place in places:
            values += place
        source, extra = "mails m", "'' AS excerpt"
        if text:
            source += " JOIN mail_search ON mail_search.rowid = m.id"
            extra = "snippet(mail_search, -1, '', '', ' ... ', 24) AS excerpt"
            conditions.append("mail_search MATCH ?")
            values.append(search_query(text))
        for condition, value in (("m.received >= ?", start), ("m.received < ?", end)):
            if value is not None:
                conditions.append(condition)
                values.append(value)
        if unread:
            conditions.append("NOT m.is_read")
        if flagged:
            conditions.append("m.is_flagged")
        for column, part in (("m.sender", sender), ("m.recipients || ', ' || m.cc", recipient), ("m.subject", subject)):
            if part:
                conditions.append(f"contains({column}, ?)")
                values.append(part.casefold())
        where = f"FROM {source} WHERE {' AND '.join(conditions)}"
        with self._lock:
            total = self._db.execute(f"SELECT COUNT(*) {where}", values).fetchone()[0]
            return self._db.execute(f"SELECT m.*, {extra} {where} ORDER BY m.received DESC, m.id DESC LIMIT ? OFFSET ?",
                                    (*values, limit, offset)).fetchall(), total

    def get(self, account: str, item_id: str) -> Optional[sqlite3.Row]:
        rows = self._rows("SELECT * FROM mails WHERE account = ? AND item_id = ?", (account, item_id))
        return rows[0] if rows else None

    def conversation(self, mail: sqlite3.Row, own_address: str) -> list[sqlite3.Row]:
        """Get the emails that belong together, from all folders, oldest first.

        They name the one they answer. Some programs leave that out, and then it's the last earlier one with the same
        subject and one of the same people.
        """
        account, own_address = mail["account"], own_address.lower()
        found = {mail["id"]: mail}
        new = [mail]
        while new:
            ids = {row[key] for row in new for key in ("message_id", "in_reply_to")} - {""}
            related = [row for key in ids for row in self._rows(
                "SELECT * FROM mails WHERE account = ? AND (message_id = ? OR in_reply_to = ?)", (account, key, key))]
            for subject in {row["base_subject"] for row in new} - {""}:
                same = self._rows("SELECT * FROM mails WHERE account = ? AND base_subject = ? ORDER BY received",
                                  (account, subject))
                known_ids = {row["message_id"] for row in same}
                for i, row in enumerate(same):
                    if not _REPLY_PREFIX.match(row["subject"]) or row["in_reply_to"] in known_ids - {""}:
                        continue
                    people = set(row["addresses"].split("\n")) - {own_address, ""}
                    parent = next((
                        other for other in reversed(same[:i]) if people & set(other["addresses"].split("\n"))
                        and (row["received"] or 0) - (other["received"] or 0) < _GUESS_DAYS * 86400), None)
                    if parent and (row["id"] in found) != (parent["id"] in found):
                        related += [row, parent]
            new = [row for row in {row["id"]: row for row in related}.values() if row["id"] not in found]
            found.update((row["id"], row) for row in new)
        result, seen = [], set()
        for row in sorted(found.values(), key=lambda r: (r["received"] or 0, r["id"])):
            if not row["message_id"] or row["message_id"] not in seen:  # One to yourself is in two folders
                result.append(row)
            seen.add(row["message_id"])
        return result

    def file_text(self, mail_id: int, name: str) -> Optional[str]:
        rows = self._rows("SELECT text FROM file_texts WHERE mail = ? AND name = ?", (mail_id, name))
        return rows[0]["text"] if rows else None

    def save_file_text(self, mail: sqlite3.Row, name: str, text: str):
        """Keep the text of an attachment, so that it's found too."""
        with self._change():
            if not self._db.execute("SELECT 1 FROM mails WHERE id = ?", (mail["id"],)).fetchone():
                return
            self._db.execute("INSERT OR REPLACE INTO file_texts VALUES (?, ?, ?)", (mail["id"], name, text))
            texts = [r["text"] for r in self._db.execute("SELECT text FROM file_texts WHERE mail = ?", (mail["id"],))]
            self._db.execute("UPDATE mail_search SET files = ? WHERE rowid = ?",
                             ("\n".join(json.loads(mail["files"]) + texts), mail["id"]))


def mail_body(row: sqlite3.Row) -> str:
    return zlib.decompress(row["body"]).decode("utf-8")


def _timestamp(text: Optional[str]) -> Optional[float]:
    try:
        return parse_datetime(text or "")[0].timestamp()
    except (ValueError, OverflowError, OSError):
        return None


class _Transaction:
    def __init__(self, db: sqlite3.Connection, lock: threading.RLock):
        self._db, self._lock = db, lock

    def __enter__(self):
        self._lock.acquire()
        try:
            self._db.execute("BEGIN IMMEDIATE")
        except BaseException:
            self._lock.release()
            raise

    def __exit__(self, kind, *_):
        try:
            self._db.execute("ROLLBACK" if kind else "COMMIT")
        finally:
            self._lock.release()
