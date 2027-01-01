"""Kerio Connect JSON-RPC API client."""

from __future__ import annotations

import html
import json
import logging
import os
import threading
import time
import uuid
from concurrent.futures import ThreadPoolExecutor
from concurrent.futures import wait as wait_for_futures
from dataclasses import dataclass
from datetime import datetime
from typing import Any, Callable, Dict, List, Optional
from urllib.parse import quote, unquote, urljoin
import re
import requests
from urllib3.exceptions import NewConnectionError

from mailbench.addresses import format_address, is_valid_address, parse_email_address
from mailbench.calendar_data import format_datetime


log = logging.getLogger(__name__)


def clean_error_message(msg: str) -> str:
    """Clean up Kerio error messages with unfilled placeholders.

    Kerio sometimes returns error messages with %1, %2, etc. placeholders
    that aren't filled in. This function removes them for readability.
    """
    # Handle specific known error patterns for better readability
    if "Attachment with ID" in msg and "%1" in msg:
        return "Attachment reference expired. Please re-attach the file and try again."

    # Remove unfilled placeholders like %1, %2, etc.
    cleaned = re.sub(r'%\d+', '', msg)
    # Clean up extra whitespace and punctuation artifacts
    cleaned = re.sub(r'\s+', ' ', cleaned)
    cleaned = re.sub(r'\s+([.,;:])', r'\1', cleaned)
    cleaned = re.sub(r'([.,;:])\s*\1', r'\1', cleaned)  # Remove duplicate punctuation
    return cleaned.strip()


def remove_session_id(url: str) -> str:
    """Remove the session ID from the address of a file on the server."""
    return re.sub(r'(?<=[?&;])sid=[^&#]*(?:&amp;|&)?', '', url).rstrip('?&')


def source_path(item_id: str) -> str:
    """Get the address of the original text of an email, without the server. Kerio's own client uses it too."""
    match = re.match(r'keriostorage://(mail/([^/]+)/([^/]+)/.+)', item_id)
    if not match:
        raise KerioError("This message has no headers on the server")
    path, domain, user = match.groups()
    if user == ".public":
        user = "#public"
    return f"/webmail/api/download/source/{path}?target-user={quote(f'{user}@{domain}', safe='')}"


_IMAGE_EXTENSIONS = {"image/png": ".png", "image/jpeg": ".jpg", "image/jpg": ".jpg", "image/gif": ".gif",
                     "image/bmp": ".bmp", "image/webp": ".webp", "image/svg+xml": ".svg", "image/tiff": ".tif",
                     "image/x-icon": ".ico", "image/vnd.microsoft.icon": ".ico"}


def image_name(url: str, content_type: str, used: set) -> str:
    """Get a file name for a quoted image from its address, and add it to the used ones.

    It needs an extension, as some programs list the image as a file, and could not open it otherwise.
    """
    name = unquote(url.split("?")[0].rsplit("/", 1)[-1])
    name = re.sub(r'[\x00-\x1f\x7f<>:"/\\|?*]', "_", name).strip(" .") or "image"
    base, extension = os.path.splitext(name)
    if not re.fullmatch(r'\.[A-Za-z0-9]{2,5}', extension):  # Like the end of "Logo v1.2 final"
        base, extension = name, _IMAGE_EXTENSIONS.get(content_type, "")
    name, number = base + extension, 1
    while name.lower() in used:
        number += 1
        name = f"{base} ({number}){extension}"
    used.add(name.lower())
    return name


def embedded_image_pattern(server: str) -> re.Pattern:
    """Get a pattern for the images in an HTML body that are attachments on the server.

    The groups are what comes before the address, and the address without the server.
    """
    return re.compile(
        r'((?:\b(?:src|background)\s*=\s*["\']?|\burl\(\s*(?:["\']|&quot;|&#39;)?)\s*)'
        rf'https://{re.escape(server)}(/webmail/api/download/(?:(?!&quot;|&#39;)[^\s"\'<>)])*)', re.IGNORECASE)


@dataclass
class KerioConfig:
    """Configuration for a Kerio Connect connection."""
    email: str
    username: str
    password: str
    server: str  # e.g., "mail.company.com"
    display_name: str = ""  # User's full name for From field


class KerioSession:
    """Manages a single Kerio Connect JSON-RPC session."""

    _FRESH_SECONDS = 10  # A session can't have expired this soon
    _RETRY_LOGIN_SECONDS = 300
    _MAX_HEADERS_SIZE = 1_000_000

    def __init__(self, config: KerioConfig):
        self.config = config
        self.base_url = f"https://{config.server}/webmail/api/jsonrpc/"
        self.token: Optional[str] = None
        self.session = requests.Session()
        self.session.verify = True  # SSL verification
        self._request_id = 0
        self._lock = threading.Lock()
        self._login_lock = threading.RLock()  # Again from login(), which makes calls
        self._login_time = 0.0
        self._login_error = ""  # Why logging in again was refused
        self._retry_login_at = 0.0
        self.closed = False  # Logged out for good

    def _next_id(self) -> int:
        with self._lock:
            self._request_id += 1
            return self._request_id

    def call(self, method: str, params: Optional[Dict] = None, timeout: float = 30) -> Dict:
        """Make a JSON-RPC call. Logs in again if the session expired."""
        token = self.token
        try:
            return self._post(method, params, token, timeout)
        except KerioError as e:
            # The server refuses such calls before doing anything, so they can be repeated
            if e.code != KerioError.SESSION_EXPIRED or not token or self.closed or not self._renew(token):
                raise
        return self._post(method, params, self.token, timeout)

    def _renew(self, old_token: str) -> bool:
        """Log in again, unless another thread just did. Returns False if the session wasn't the problem."""
        with self._login_lock:
            if self.token != old_token:
                return True
            now = time.monotonic()
            if now - self._login_time < self._FRESH_SECONDS:
                return False
            if now >= self._retry_login_at:
                self.session.cookies.clear()
                try:
                    if self.login():
                        log.info("Logged in again")
                        return True
                    self._login_error = "no session"
                except KerioError as e:
                    self._login_error = e.message
                log.warning("Logging in again failed: %s", self._login_error)
                # Trying a changed password over and over could lock the account
                self._retry_login_at = now + self._RETRY_LOGIN_SECONDS
            raise KerioError(f"The login expired, and logging in again failed: {self._login_error}")

    def _post(self, method: str, params: Optional[Dict], token: Optional[str], timeout: float = 30) -> Dict:
        """Send a JSON-RPC request."""
        request_id = self._next_id()

        payload = {
            "jsonrpc": "2.0",
            "id": request_id,
            "method": method,
        }
        if params:
            payload["params"] = params
        if token:
            payload["token"] = token

        headers = {
            "Accept": "application/json-rpc",
            "Content-Type": "application/json-rpc; charset=UTF-8",
        }
        if token:
            headers["X-Token"] = token

        response = self.session.post(
            self.base_url,
            json=payload,
            headers=headers,
            timeout=timeout
        )
        try:
            result = response.json()
        except ValueError:
            result = None
        if not isinstance(result, dict) or "error" not in result:  # An expired session has both
            response.raise_for_status()
        if result is None:
            raise UnreadableAnswerError("The server's answer could not be read")
        if "error" in result:
            error = result["error"]
            raise KerioError(clean_error_message(error.get("message", "Unknown error")), error.get("code", -1))

        return result.get("result", {})

    def login(self) -> bool:
        """Authenticate with the Kerio server."""
        params = {
            "userName": self.config.username,
            "password": self.config.password,
            "application": {
                "name": "Mailbench",
                "vendor": "Mailbench",
                "version": "1.0"
            }
        }

        token = self._post("Session.login", params, None).get("token")
        if token:
            self.token = token
            self._login_time = time.monotonic()
            # Fetch user's display name
            try:
                user_info = self.whoami()
                user_details = user_info.get("userDetails", {})
                self.config.display_name = user_details.get("fullName", "")
            except Exception:
                pass
        return bool(token)

    def logout(self, timeout: float = 30):
        """End the session for good."""
        self.closed = True
        if self.token:
            try:
                self._post("Session.logout", None, self.token, timeout)
            except Exception:
                pass
            self.token = None

    def whoami(self) -> Dict:
        """Get current user info."""
        return self.call("Session.whoAmI")

    def get_signature(self) -> str:
        """Get user's email signature from webmail settings."""
        import re
        try:
            # Signature is in the dynamically generated defaults JS file
            url = f"https://{self.config.server}/webmail/generatedDefaults.js"
            headers = {"X-Token": self.token} if self.token else {}
            resp = self.session.get(url, headers=headers, timeout=10)

            if resp.status_code != 200:
                return ""

            # Extract mailSignature field
            match = re.search(r'mailSignature:\s*("(?:[^"\\]|\\.)*")', resp.text)
            if match:
                # Use json.loads to decode the escaped string
                return json.loads(match.group(1))
            return ""
        except Exception:
            return ""

    def download_attachment(self, url: str, filename: str) -> bytes:
        """Download an attachment of a received email. Raises an exception if that fails."""
        return self.download_file(url, filename)[0]

    def download_file(self, url: str, filename: str) -> tuple[bytes, str]:
        """Download an attachment. Returns (content, content type), or raises an exception."""
        try:
            return self._download(url, filename)
        except (KerioError, requests.exceptions.HTTPError):
            current = remove_session_id(url)  # It may be from before logging in again
            if current == url:
                raise
            return self._download(current, filename)

    def get_message_headers(self, item_id: str) -> str:
        """Get all headers of an email as they came. Raises an exception if that fails."""
        path = source_path(item_id)
        token = self.token
        try:
            return self._read_headers(path)
        except (KerioError, requests.exceptions.HTTPError):
            # Maybe the session expired
            if not token or self.closed or not self._renew(token):
                raise
        return self._read_headers(path)

    def _read_headers(self, path: str) -> str:
        """Read an email up to the empty line after its headers, as the rest can be large."""
        with self.session.get(f"https://{self.config.server}{path}",
                              headers={"X-Token": self.token} if self.token else {}, timeout=30,
                              stream=True) as response:
            response.raise_for_status()
            if not response.headers.get("Content-Type", "").lower().startswith("text/plain"):
                raise KerioError("The server did not send the message")
            content = b""
            for chunk in response.iter_content(16384):
                content += chunk
                end = re.search(rb'\r?\n\r?\n', content)
                if end:
                    content = content[:end.start()]
                    break
                if len(content) > self._MAX_HEADERS_SIZE:
                    break
        try:
            text = content.decode("utf-8")
        except UnicodeDecodeError:
            text = content.decode("latin-1")
        return text.replace("\r\n", "\n").strip("\n")

    def _download(self, url: str, filename: str) -> tuple[bytes, str]:
        response = self.session.get(f"https://{self.config.server}{url}",
                                    headers={"X-Token": self.token} if self.token else {}, timeout=60)
        response.raise_for_status()
        content_type = response.headers.get("Content-Type", "").split(";")[0].strip().lower()
        is_page = content_type == "text/html"
        if is_page and not filename.lower().endswith((".html", ".htm")):
            raise KerioError("The server sent a web page instead of the file")
        return response.content, content_type

    def upload_attachment(self, filename: str, content: bytes, content_type: str = None) -> tuple[Optional[str], Optional[str]]:
        """Upload an attachment file and return the attachment ID.

        Kerio requires attachments to be uploaded first, then referenced by ID
        when creating the mail.

        Args:
            filename: Name of the file
            content: File content as bytes
            content_type: MIME type (defaults to application/octet-stream)

        Returns:
            Tuple of (attachment_id, error_message). On success, error is None.
        """
        if not content_type:
            content_type = "application/octet-stream"
        for character in '\r\n"':  # Would break the headers
            filename = filename.replace(character, "_")

        upload_url = f"https://{self.config.server}/webmail/api/jsonrpc/attachment-upload/"

        headers = {}
        if self.token:
            headers["X-Token"] = self.token

        # Build multipart body manually with proper headers
        boundary = f"----WebKitFormBoundary{uuid.uuid4().hex[:16]}"

        body = []
        body.append(f'--{boundary}'.encode())
        body.append(f'Content-Disposition: form-data; name="file"; filename="{filename}"'.encode())
        body.append(f'Content-Description: {filename}'.encode())
        body.append(f'Content-Type: {content_type}'.encode())
        body.append(b'')
        body.append(content)
        body.append(f'--{boundary}--'.encode())

        multipart_body = b'\r\n'.join(body)
        headers["Content-Type"] = f"multipart/form-data; boundary={boundary}"
        try:
            filename.encode("latin-1")
            headers["Content-Description"] = filename
        except UnicodeEncodeError:  # Like a long dash, which can't be sent as a plain header
            headers["Content-Description"] = filename.encode("utf-8")

        try:
            response = self.session.post(
                upload_url,
                data=multipart_body,
                headers=headers,
                timeout=60  # Longer timeout for file uploads
            )
            response.raise_for_status()

            result = response.json()

            # Check for error in response
            if "error" in result:
                error = result["error"]
                return None, error.get("message", str(error))

            # The upload response format is: {result: {fileUpload: {id: "...", ...}}}
            res = result.get("result", {})
            if isinstance(res, dict):
                file_upload = res.get("fileUpload", {})
                if isinstance(file_upload, dict) and "id" in file_upload:
                    return str(file_upload["id"]), None

            # Fallback: look for ID in other locations
            if isinstance(res, dict):
                for key in ["id", "attachmentId", "fileId", "uploadId"]:
                    if key in res and res[key]:
                        return str(res[key]), None

            # Return full response for debugging
            return None, f"Could not find attachment ID in response: {result}"
        except requests.exceptions.HTTPError as e:
            return None, f"HTTP {e.response.status_code}: {e.response.text[:200] if e.response.text else str(e)}"
        except Exception as e:
            return None, str(e)



_SPECIAL_FOLDERS = {"FSubInbox": "inbox", "FSubSentItems": "sent", "FSubDrafts": "drafts",
                    "FSubDeletedItems": "trash", "FSubJunkEmail": "junk"}
_STANDARD_NAMES = {"inbox", "sent", "sent items", "sent mail", "sent messages", "drafts", "deleted items",
                   "deleted messages", "trash", "junk", "junk e-mail", "junk email", "spam", "outbox", "quarantine"}


class KerioError(Exception):
    """Kerio API error."""
    SESSION_EXPIRED = -32001

    def __init__(self, message: str, code: int = -1):
        self.message = message
        self.code = code
        super().__init__(f"Kerio Error {code}: {message}")


class UnreadableAnswerError(KerioError):
    """The server answered, but not in a way that tells what it did."""


class MessageError(Exception):
    """A message that could not be sent or saved."""


def may_have_arrived(error: Exception) -> bool:
    """Check if the server may have done what it was asked, although the call failed."""
    if isinstance(error, UnreadableAnswerError):
        return True
    if isinstance(error, requests.exceptions.HTTPError):  # From 500, it can be a proxy that gave up waiting
        return error.response is None or error.response.status_code >= 500
    if isinstance(error, (requests.exceptions.ConnectTimeout, requests.exceptions.SSLError,
                          requests.exceptions.ProxyError)):
        return False
    if isinstance(error, requests.exceptions.ConnectionError):
        # Without a connection, nothing was sent. Otherwise it broke at some point.
        reason = getattr(error.args[0], "reason", None) if error.args else None
        return not isinstance(reason, NewConnectionError)
    return isinstance(error, requests.exceptions.RequestException)


class KerioConnectionPool:
    """Manages Kerio sessions for multiple accounts."""

    def __init__(self):
        self._sessions: Dict[int, KerioSession] = {}
        self._lock = threading.Lock()

    def connect(self, account_id: int, config: KerioConfig) -> KerioSession:
        """Create or return existing session."""
        def login_data(c):
            return c.server, c.email, c.username, c.password

        with self._lock:
            old = self._sessions.get(account_id)
            if old and login_data(old.config) == login_data(config):
                return old

            session = KerioSession(config)
            session.login()
            self._sessions[account_id] = session
        if old:  # The account was changed
            old.logout()
        return session

    def get_session(self, account_id: int) -> Optional[KerioSession]:
        """Get existing session."""
        return self._sessions.get(account_id)

    def disconnect(self, account_id: int):
        """Disconnect and remove session."""
        with self._lock:
            session = self._sessions.pop(account_id, None)
            if session:
                session.logout()

    def disconnect_all(self):
        """Disconnect all sessions."""
        with self._lock:
            for session in self._sessions.values():
                try:
                    session.logout()
                except Exception:
                    pass
            self._sessions.clear()

    def close_all(self):
        """Log out and close all sessions, without waiting long for the servers."""
        with self._lock:
            threads = [threading.Thread(target=session.logout, args=(3,), daemon=True)
                       for session in self._sessions.values()]
            for thread in threads:
                thread.start()
            deadline = time.monotonic() + 3
            for thread in threads:
                thread.join(max(0, deadline - time.monotonic()))
            for session in self._sessions.values():
                try:
                    session.session.close()  # Close requests.Session
                except Exception:
                    pass
            self._sessions.clear()


class SyncManager:
    """Manages sync operations with background execution."""

    def __init__(self, pool: KerioConnectionPool, db, root=None):
        self.pool = pool
        self.db = db
        self.root = root
        self.executor = ThreadPoolExecutor(max_workers=4)
        self._sync_in_progress: Dict[tuple, bool] = {}  # (account_id, folder_id) -> syncing
        self._message_load_token = 0  # Bumped to cancel the running folder load
        self._shutdown = False
        self._change_listeners: Dict[int, bool] = {}  # account_id -> listening
        self._sync_keys: Dict[int, Dict] = {}  # account_id -> syncKey
        self._draft_jobs: List = []
        self._time_range_forms: Dict[int, tuple] = {}  # account_id -> what its server accepts

    def _ui_callback(self, callback: Callable, *args, **kwargs):
        """Execute callback on UI thread if root is available."""
        if args and args[0] is False:  # The caller failed
            log.warning("Failed: %s", args[1] if len(args) > 1 else "", stacklevel=2)
        if self._shutdown:
            return
        if self.root and callback:
            self.root.after(0, lambda: callback(*args, **kwargs))
        elif callback:
            callback(*args, **kwargs)

    def sync_folders(self, account_id: int, callback: Optional[Callable] = None):
        """Sync folder list for an account in background."""
        def do_sync():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected")
                    return

                # Get folders
                result = session.call("Folders.get")
                folders = result.get("list", [])

                # Clear existing folders
                self.db.clear_folders(account_id)

                # Save folders to DB
                for folder in folders:
                    # These have their own modules, and can't hold messages
                    if folder.get("type") in ("FContact", "FCalendar", "FTask", "FNote"):
                        continue
                    folder_type = self.get_folder_type(folder)
                    self.db.save_folder(
                        account_id=account_id,
                        folder_id=folder.get("id", ""),
                        name=folder.get("name", ""),
                        parent_id=folder.get("parentId"),
                        folder_type=folder_type,
                        unread_count=folder.get("messageUnread") or 0,
                        total_count=folder.get("messageCount", 0)
                    )

                self.db.update_last_sync(account_id)
                self._ui_callback(callback, True, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e))

        self.executor.submit(do_sync)

    def get_folder_type(self, folder: Dict) -> str:
        """Determine folder type from Kerio folder data."""
        special = _SPECIAL_FOLDERS.get(folder.get("subType"))
        if special:
            return special
        # The server says that it's an ordinary one, so "Presentations" isn't for sent messages
        if folder.get("subType") == "FSubNone" and folder.get("name", "").lower() not in _STANDARD_NAMES:
            return "custom"
        # Kerio provides a 'type' or we can infer from name
        folder_type = folder.get("type", "").lower()
        name_lower = folder.get("name", "").lower()

        if folder_type == "inbox" or name_lower == "inbox":
            return "inbox"
        elif folder_type == "sent" or "sent" in name_lower:
            return "sent"
        elif folder_type == "drafts" or "draft" in name_lower:
            return "drafts"
        elif folder_type == "trash" or "deleted" in name_lower or "trash" in name_lower:
            return "trash"
        elif folder_type == "junk" or "junk" in name_lower or "spam" in name_lower:
            return "junk"
        elif folder_type == "outbox" or "outbox" in name_lower:
            return "outbox"
        elif name_lower == "quarantine":
            return "quarantine"
        return "custom"

    # Only the fields needed for list display (47x faster than whole messages!)
    MESSAGE_LIST_FIELDS = ["id", "subject", "from", "to", "receiveDate", "isSeen",
                           "hasAttachment", "isFlagged", "isAnswered", "isForwarded"]
    FIRST_PAGE_SIZE = 100
    PAGE_SIZE = 1000
    # Pages overlap so messages deleted on the server mid-load don't cause gaps
    PAGE_OVERLAP = 20

    def _query_message_list(self, session, folder_id: str, start: int, limit: int) -> tuple[List[Dict], int]:
        """Fetch one slice of a folder's message list, newest first.

        Returns (messages_data, total_items).
        """
        result = session.call("Mails.get", {
            "folderIds": [folder_id],
            "query": {
                "fields": self.MESSAGE_LIST_FIELDS,
                "start": start,
                "limit": limit,
                "orderBy": [{"columnName": "receiveDate", "direction": "Desc", "caseSensitive": False}]
            }
        })
        messages = result.get("list", [])
        return self._parse_message_list(messages), result.get("totalItems", 0)

    @staticmethod
    def _parse_message_list(messages: List[Dict]) -> List[Dict]:
        """Convert Kerio list entries to the dicts used by the UI."""
        messages_data = []
        for msg in messages:
            item_id = msg.get("id", "")
            if not item_id:
                continue

            # Parse sender
            sender = msg.get("from", {})
            sender_name = sender.get("name", "")
            sender_email = sender.get("address", "")

            # Parse recipients for sent/drafts folder display
            to_list = msg.get("to", [])
            if to_list:
                # Get first recipient for display
                first_to = to_list[0] if isinstance(to_list, list) else {}
                to_name = first_to.get("name", "") if isinstance(first_to, dict) else ""
                to_email = first_to.get("address", "") if isinstance(first_to, dict) else str(first_to)
                to_count = len(to_list) if isinstance(to_list, list) else 1
                to_all = "\n".join(f"{to.get('name', '')}\n{to.get('address', '')}" for to in to_list
                                   if isinstance(to, dict))
            else:
                to_name = ""
                to_email = ""
                to_count = 0
                to_all = ""

            # Check for attachments - Kerio may use different field names
            has_attachments = (msg.get("hasAttachment", False) or
                              msg.get("hasAttachments", False) or
                              bool(msg.get("attachments", [])))

            messages_data.append({
                "item_id": item_id,
                "subject": msg.get("subject", ""),
                "sender_name": sender_name,
                "sender_email": sender_email,
                "to_name": to_name,
                "to_email": to_email,
                "to_count": to_count,
                "to_all": to_all,  # For searching
                "date_received": msg.get("receiveDate", ""),
                "is_read": msg.get("isSeen", False),
                "has_attachments": has_attachments,
                "is_flagged": msg.get("isFlagged", False),
                "is_answered": msg.get("isAnswered", False),
                "is_forwarded": msg.get("isForwarded", False)
            })
        return messages_data

    @property
    def message_load_token(self) -> int:
        """Identifies the current folder load; changes when a new one starts."""
        return self._message_load_token

    def cancel_message_load(self):
        """Cancel the running folder load. Its remaining callbacks are not called."""
        self._message_load_token += 1

    def load_messages(self, account_id: int, folder_id: str,
                      on_page: Callable, on_done: Callable):
        """Load a folder's message list page by page in background, newest first.

        Calls on_page(messages_data, total_items) as each page arrives, then
        on_done(success, error). Cancels any earlier load. Call from the UI thread.
        """
        self.cancel_message_load()
        token = self._message_load_token

        def notify(callback, *args):
            # Check again on the UI thread, as the user may have switched folders
            def run():
                if token == self._message_load_token:
                    callback(*args)
            self._ui_callback(run)

        def do_load():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    notify(on_done, False, "Account not connected")
                    return

                seen = set()
                start = 0
                limit = self.FIRST_PAGE_SIZE
                while token == self._message_load_token and not self._shutdown:
                    page, total_items = self._query_message_list(session, folder_id, start, limit)
                    new_messages = [m for m in page if m["item_id"] not in seen]
                    seen.update(m["item_id"] for m in new_messages)
                    if new_messages:
                        notify(on_page, new_messages, total_items)

                    end = start + len(page)
                    if not new_messages or (end >= total_items if total_items else len(page) < limit):
                        notify(on_done, True, None)
                        return
                    start = max(0, end - self.PAGE_OVERLAP)
                    limit = self.PAGE_SIZE

            except Exception as e:
                notify(on_done, False, str(e))

        self.executor.submit(do_load)

    def sync_messages(self, account_id: int, folder_id: str, limit: int = -1,
                      callback: Optional[Callable] = None) -> bool:
        """Fetch the newest messages of a folder in background (-1 for all).

        Calls callback(success, error, messages_data, total_items). Returns False
        without fetching if this folder is already being synced.
        """
        key = (account_id, folder_id)
        if self._sync_in_progress.get(key):
            return False

        self._sync_in_progress[key] = True

        def do_sync():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._sync_in_progress[key] = False
                    self._ui_callback(callback, False, "Account not connected", None, 0)
                    return

                messages_data, total_items = self._query_message_list(session, folder_id, 0, limit)
                self._sync_in_progress[key] = False
                self._ui_callback(callback, True, None, messages_data, total_items)

            except Exception as e:
                self._sync_in_progress[key] = False
                self._ui_callback(callback, False, str(e), None, 0)

        self.executor.submit(do_sync)
        return True

    def fetch_message_body(self, account_id: int, item_id: str,
                           callback: Optional[Callable] = None):
        """Fetch full message body on demand."""
        def do_fetch():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", None)
                    return

                # Fetch full message by ID
                result = session.call("Mails.getById", {"ids": [item_id]})
                # Kerio returns {result: [messages]} for getById
                messages = result.get("result", []) if isinstance(result.get("result"), list) else []
                if not messages:
                    # Try direct list in case API changed
                    messages = result.get("list", []) if isinstance(result.get("list"), list) else []
                if not messages and isinstance(result, list):
                    messages = result

                if not messages:
                    self._ui_callback(callback, False, "Message not found", None)
                    return

                msg = messages[0]

                # Get body from displayableParts
                # Kerio returns parts with contentType: ctTextHtml or ctTextPlain
                body = ""
                body_type = "text"
                parts = msg.get("displayableParts", [])

                # Prefer HTML, fall back to plain text
                for part in parts:
                    content_type = part.get("contentType", "")
                    if content_type == "ctTextHtml":
                        body = part.get("content", "")
                        body_type = "html"
                        break
                    elif content_type == "ctTextPlain" and not body:
                        body = part.get("content", "")

                # Handle inline attachments (images with contentId)
                # Replace cid: references with actual URLs
                attachments = msg.get("attachments", [])
                # Some programs give every file a contentId, so check which ones the body really shows
                inline_ids = {att["contentId"] for att in attachments
                              if att.get("contentId") and f'cid:{att["contentId"]}' in (body or "")}
                session = self.pool.get_session(account_id)
                if session and attachments and body:
                    base_url = f"https://{session.config.server}"
                    for att in attachments:
                        content_id = att.get("contentId", "")
                        att_url = att.get("url", "")
                        if content_id and att_url:
                            # Replace cid:contentId with full URL
                            full_url = base_url + att_url
                            body = body.replace(f'cid:{content_id}', full_url)

                # Get recipients (to, cc)
                to_list = msg.get("to", [])
                cc_list = msg.get("cc", [])

                # Format recipients as "Name <email>" strings for reply support
                def format_recipient(r):
                    return format_address(r.get('name', ''), r.get('address', '')) if r.get('address') else r.get('name', '')

                to_str = ", ".join(format_recipient(r) for r in to_list)
                cc_str = ", ".join(format_recipient(r) for r in cc_list)

                # Get non-inline attachments for display
                display_attachments = []
                for att in attachments:
                    # Skip inline attachments (they're shown in HTML body)
                    if att.get("contentId") in inline_ids:
                        continue
                    display_attachments.append({
                        "id": att.get("id", ""),
                        "name": att.get("name", "attachment"),
                        "size": att.get("size", 0),
                        "url": att.get("url", ""),
                        "contentType": att.get("contentType", "")
                    })

                # Return as dict with all message data
                msg_data = {
                    "item_id": item_id,
                    "body": body,
                    "body_type": body_type,
                    "to": to_str,
                    "cc": cc_str,
                    "bcc": ", ".join(format_recipient(r) for r in msg.get("bcc") or []),
                    "attachments": display_attachments
                }

                self._ui_callback(callback, True, msg_data, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e), None)

        self.executor.submit(do_fetch)

    def fetch_message_headers(self, account_id: int, item_id: str, callback: Callable):
        """Get all headers of an email. Calls callback(success, headers, error)."""
        def do_fetch():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    raise KerioError("Account not connected")
                headers = session.get_message_headers(item_id)
            except Exception as e:
                self._ui_callback(callback, False, str(e) or type(e).__name__, None)
            else:
                self._ui_callback(callback, True, headers, None)

        self.executor.submit(do_fetch)

    def fetch_attachments(self, account_id: int, files: List[dict], on_file: Callable, on_done: Callable,
                          should_stop: Callable):
        """Download attachments one after another, to leave the other workers for the rest.

        Calls on_file(index, content, error) for each one, and on_done() at the end.
        """
        def do_fetch():
            for i, file in enumerate(files):
                if self._shutdown or should_stop():
                    return
                content = error = None
                try:
                    session = self.pool.get_session(account_id)
                    if not session:
                        raise KerioError("Account not connected")
                    content = session.download_attachment(file.get("url", ""), file.get("name", ""))
                except Exception as e:
                    error = str(e) or type(e).__name__
                self._ui_callback(on_file, i, content, error)
            self._ui_callback(on_done)

        self.executor.submit(do_fetch)

    def fetch_message_raw(self, account_id: int, item_id: str,
                          callback: Optional[Callable] = None):
        """Fetch raw message content (RFC822 format) for attachment."""
        def do_fetch():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, None)
                    return

                # Use Mails.getRaw to get RFC822 content
                result = session.call("Mails.getRaw", {"ids": [item_id]})
                messages = result.get("result", [])
                if messages and len(messages) > 0:
                    raw_content = messages[0].get("raw", "")
                    self._ui_callback(callback, True, raw_content)
                else:
                    self._ui_callback(callback, False, None)

            except Exception as e:
                # If getRaw doesn't work, try building a simple .eml from message data
                try:
                    result = session.call("Mails.getById", {"ids": [item_id]})
                    messages = result.get("result", [])
                    if messages:
                        msg = messages[0]
                        # Build basic .eml content
                        from_addr = msg.get("from", {}).get("address", "")
                        to_list = ", ".join(r.get("address", "") for r in msg.get("to", []))
                        subject = msg.get("subject", "")
                        body = ""
                        for part in msg.get("displayableParts", []):
                            if part.get("contentType") == "ctTextPlain":
                                body = part.get("content", "")
                                break
                            elif part.get("contentType") == "ctTextHtml":
                                body = part.get("content", "")

                        eml = f"From: {from_addr}\r\n"
                        eml += f"To: {to_list}\r\n"
                        eml += f"Subject: {subject}\r\n"
                        eml += "MIME-Version: 1.0\r\n"
                        eml += "Content-Type: text/plain; charset=utf-8\r\n"
                        eml += "\r\n"
                        eml += body
                        self._ui_callback(callback, True, eml)
                    else:
                        self._ui_callback(callback, False, None)
                except Exception:
                    self._ui_callback(callback, False, None)

        self.executor.submit(do_fetch)

    def count_unread(self, account_id: int, folder_id: str, is_blocked: Optional[Callable], callback: Callable):
        """Count the unread messages in a folder, without those from blocked senders among the newest.

        is_blocked gets a sender's address. None counts all senders.
        The callback also gets the server's unread counts of all folders by folder ID, and the folders.
        """
        def do_count():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected")
                    return

                folders = session.call("Folders.get").get("list", [])
                counts = {f["id"]: f["messageUnread"] for f in folders if f.get("messageUnread") is not None}
                count = counts.get(folder_id)
                if count is None or (count and is_blocked):
                    newest, _ = self._query_message_list(session, folder_id, 0, self.FIRST_PAGE_SIZE)
                    unread = [m for m in newest if not m["is_read"]]
                    if count is None:  # The server doesn't tell
                        count = len(unread)
                    if is_blocked:
                        count -= sum(1 for m in unread if is_blocked(m["sender_email"]))
                count = counts[folder_id] = max(0, count)
                self._ui_callback(callback, True, None, count, counts, folders)
            except Exception as e:
                self._ui_callback(callback, False, str(e))

        self.executor.submit(do_count)

    def fetch_newest(self, account_id: int, folder_id: str, callback: Callable):
        """Get the newest messages of a folder. Calls callback(success, error, messages)."""
        def do_fetch():
            try:
                messages, _ = self._query_message_list(self._get_connected_session(account_id), folder_id, 0, 20)
                self._ui_callback(callback, True, None, messages)
            except Exception as e:
                self._ui_callback(callback, False, str(e))

        self.executor.submit(do_fetch)

    def mark_as_read(self, account_id: int, item_id: str, is_read: bool = True,
                     callback: Optional[Callable] = None):
        """Mark a message as read/unread on the server.

        Security: This only updates the 'isSeen' flag on the server.
        It does NOT send a read receipt (MDN) to the sender, even if the
        original message requested one. This protects user privacy.
        """
        def do_mark():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected")
                    return

                # Update message seen status (Kerio uses isSeen, not flags.seen)
                result = session.call("Mails.set", {
                    "mails": [{
                        "id": item_id,
                        "isSeen": is_read
                    }]
                })

                # Update cache
                cached = self.db.get_message_by_item_id(item_id)
                if cached:
                    self.db.update_message_read(cached["id"], is_read)

                self._ui_callback(callback, True, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e))

        self.executor.submit(do_mark)

    def set_flag(self, account_id: int, item_id: str, is_flagged: bool = True,
                 callback: Optional[Callable] = None):
        """Set or clear the flag on a message."""
        def do_set_flag():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected")
                    return

                # Update message flag status
                result = session.call("Mails.set", {
                    "mails": [{
                        "id": item_id,
                        "isFlagged": is_flagged
                    }]
                })

                self._ui_callback(callback, True, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e))

        self.executor.submit(do_set_flag)

    def _move_mail(self, session, item_id: str, folder_id: str, on_new_id: Optional[Callable] = None):
        """Move a message. Calls on_new_id with the ID it has in the other folder, if the server tells."""
        result = self._check_errors(session.call("Mails.move", {"ids": [item_id], "folder": folder_id}) or {})
        moved = result.get("result") or []
        new_id = moved[0].get("id") if moved and isinstance(moved[0], dict) else None
        if new_id and on_new_id:
            self._ui_callback(on_new_id, new_id)

    def _find_trash(self, session, account_id: int) -> str:
        """Get the ID of the trash folder. Raises an exception if there is none."""
        for folder in self.db.get_folders(account_id):
            if folder.get("folder_type") == "trash":
                return folder["folder_id"]
        # The table is empty during a sync, so ask the server
        for folder in session.call("Folders.get").get("list") or []:
            if (folder.get("type") not in ("FContact", "FCalendar", "FTask", "FNote") and folder.get("id")
                    and self.get_folder_type(folder) == "trash"):
                return folder["id"]
        raise MessageError("There is no folder for deleted messages on the server, so nothing was deleted")

    def delete_message(self, account_id: int, item_id: str, hard_delete: bool = False,
                       callback: Optional[Callable] = None, on_new_id: Optional[Callable] = None):
        """Delete a message. If hard_delete=True, permanently delete; otherwise move to trash.

        Without a trash folder it fails, as nothing may be deleted permanently without asking.
        If it was moved, on_new_id gets its new ID before the callback runs.
        """
        def do_delete():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected")
                    return

                if hard_delete:
                    # Permanently delete
                    self._check_errors(session.call("Mails.remove", {"ids": [item_id]}) or {})
                else:
                    self._move_mail(session, item_id, self._find_trash(session, account_id), on_new_id)

                # Remove from cache
                cached = self.db.get_message_by_item_id(item_id)
                if cached:
                    self.db.delete_message(cached["id"])

                self._ui_callback(callback, True, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e))

        self.executor.submit(do_delete)

    def move_message(self, account_id: int, item_id: str, target_folder_id: str,
                     callback: Optional[Callable] = None, on_new_id: Optional[Callable] = None):
        """Move a message to a different folder. on_new_id gets its new ID before the callback runs."""
        def do_move():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected")
                    return

                # Move message to target folder
                self._move_mail(session, item_id, target_folder_id, on_new_id)

                self._ui_callback(callback, True, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e))

        self.executor.submit(do_move)

    def empty_trash(self, account_id: int, folder_id: str,
                    callback: Optional[Callable] = None):
        """Permanently delete all messages in a trash folder."""
        def do_empty():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", 0)
                    return

                # Get all message IDs in the folder
                query = {
                    "fields": ["id"],
                    "start": 0,
                    "limit": 10000  # Large limit to get all messages
                }
                result = session.call("Mails.get", {
                    "folderIds": [folder_id],
                    "query": query
                })

                messages = result.get("list", [])
                if not messages:
                    self._ui_callback(callback, True, None, 0)
                    return

                # Extract IDs and permanently delete
                ids = [msg.get("id") for msg in messages if msg.get("id")]
                if ids:
                    session.call("Mails.remove", {"ids": ids})

                # Clear local cache for this folder
                self.db.clear_messages(account_id, folder_id)

                self._ui_callback(callback, True, None, len(ids))

            except Exception as e:
                self._ui_callback(callback, False, str(e), 0)

        self.executor.submit(do_empty)

    SEND_TIMEOUT = 120  # Giving up early leaves it unclear whether a message was sent

    def send_message(self, account_id: int, to: List[str], subject: str, body: str,
                     cc: List[str] = None, bcc: List[str] = None,
                     attachments: List[dict] = None,
                     original_id: str = None, is_reply: bool = False, is_forward: bool = False,
                     callback: Optional[Callable] = None, draft=None):
        """Send a new email with optional attachments. Removes its Draft once it is sent.

        Calls callback(success, error). success is None if the message may have been sent, as the
        connection broke before the server answered. It must not be sent again without asking.

        Security: This function intentionally does NOT request read receipts
        (Disposition-Notification-To header) to protect recipient privacy.
        """
        def do_send():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected")
                    return

                mail = self._build_mail(session, to, cc, bcc, subject, body, attachments)
                mail["send"] = True  # Actually send the email, not just save as draft
                try:
                    self._create_mail(session, mail, self.SEND_TIMEOUT)
                except Exception as e:
                    if not may_have_arrived(e):
                        raise
                    log.warning("No answer after sending: %s", e)
                    self._ui_callback(callback, None, str(e))
                    return
                if draft:
                    draft.finish()

                # Mark original message as answered/forwarded
                if original_id and (is_reply or is_forward):
                    try:
                        update_data = {"id": original_id}
                        if is_reply:
                            update_data["isAnswered"] = True
                        if is_forward:
                            update_data["isForwarded"] = True
                        session.call("Mails.set", {"mails": [update_data]})
                    except Exception:
                        pass  # Don't fail the send if marking fails

                self._ui_callback(callback, True, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e))

        self.executor.submit(do_send)

    def _build_mail(self, session: KerioSession, to: List[str], cc: Optional[List[str]], bcc: Optional[List[str]],
                    subject: str, body: str, attachments: Optional[List[dict]]) -> dict:
        """Create the data of a new message, after uploading its files. Raises an exception if one fails."""
        def build_recipients(addresses):
            result = []
            for address in addresses or []:
                name, email = parse_email_address(address)
                result.append({"name": name, "address": email} if name else {"address": email})
            return result

        from_field = {"address": session.config.email}
        if session.config.display_name:
            from_field["name"] = session.config.display_name

        parts = []
        try:
            body = self._embed_images(session, body, parts)
        except Exception as e:
            raise MessageError("An image in the message could not be included. "
                               f"Try again, or delete the image.\n{e}") from e

        for att in attachments or []:
            content = att.get('content', b'')
            if isinstance(content, str):
                content = content.encode('utf-8')
            name = att.get('name', 'attachment')
            # Files must be uploaded first, to get an ID
            att_id, error = session.upload_attachment(name, content)
            if not att_id:
                raise MessageError(f"Failed to upload attachment: {name}\n{error or 'Unknown error'}")
            parts.append({"id": att_id, "name": name, "contentType": "application/octet-stream"})

        mail = {
            "from": from_field,
            "to": build_recipients(to),
            "subject": subject,
            "displayableParts": [{"contentType": "ctTextHtml", "content": body}],
        }
        for key, value in (("cc", build_recipients(cc)), ("bcc", build_recipients(bcc)), ("attachments", parts)):
            if value:
                mail[key] = value
        return mail

    def _create_mail(self, session: KerioSession, mail: dict, timeout: float = 30) -> Optional[str]:
        """Send or save a message. Returns its ID if the server tells, or raises an exception."""
        result = session.call("Mails.create", {"mails": [mail]}, timeout=timeout) or {}
        errors = result.get("errors", [])
        if errors:
            raise MessageError("; ".join(clean_error_message(e.get("message", str(e))) for e in errors))
        created = result.get("result") or []
        return created[0].get("id") if created and isinstance(created[0], dict) else None

    def _get_connected_session(self, account_id: int) -> KerioSession:
        session = self.pool.get_session(account_id)
        if not session:
            raise MessageError("Account not connected")
        return session

    def run_draft_job(self, job: Callable, callback: Optional[Callable] = None):
        """Do something with a draft in background. Calls callback(success, error)."""
        def run():
            try:
                job()
                self._ui_callback(callback, True, None)
            except Exception as e:
                self._ui_callback(callback, False, str(e))

        self._draft_jobs = [f for f in self._draft_jobs if not f.done()] + [self.executor.submit(run)]

    def wait_for_drafts(self, timeout: float):
        """Wait until drafts are saved and removed, before the program ends."""
        wait_for_futures(self._draft_jobs, timeout)

    def create_draft(self, account_id: int, to: List[str], cc: List[str], bcc: List[str], subject: str, body: str,
                     attachments: List[dict]) -> Optional[str]:
        """Save an unfinished message in the Drafts folder, and return its ID. Blocks."""
        session = self._get_connected_session(account_id)
        mail = self._build_mail(session, to, cc, bcc, subject, body, attachments)
        # Not counted as unread, and other programs must not send a read receipt for it
        mail.update(isSeen=True, isMDNSent=True)
        folder = next((f for f in self.db.get_folders(account_id) if f["folder_type"] == "drafts"), None)
        if folder:  # Otherwise the server knows
            mail["folderId"] = folder["folder_id"]
        try:
            return self._create_mail(session, mail)
        except (KerioError, MessageError):
            # Maybe because of a half-typed address
            valid = {key: [r for r in mail.get(key, []) if is_valid_address(r["address"])] for key in ("to", "cc", "bcc")}
            if all(valid[key] == mail.get(key, []) for key in valid):
                raise
            return self._create_mail(session, {**mail, **valid})

    def remove_drafts(self, account_id: int, item_ids: List[str]):
        """Permanently remove saved copies of a message. Blocks."""
        self._get_connected_session(account_id).call("Mails.remove", {"ids": item_ids})

    def _embed_images(self, session: KerioSession, body: str, parts: List[dict]) -> str:
        """Put quoted images into the message, instead of links to them on the server.

        Security: those links contain the ID of the user's session. Returns the new body, and adds
        the images to parts. Raises an exception if one can't be included.
        """
        content_ids = {}
        names = set()

        def embed(match):
            url = html.unescape(match.group(2))
            if url not in content_ids:
                content, content_type = session.download_file(url, "")
                if not content_type.startswith("image/"):
                    content_type = "application/octet-stream"
                name = image_name(url, content_type, names)
                image_id, error = session.upload_attachment(name, content, content_type)
                if not image_id:
                    raise KerioError(error or "Upload failed")
                content_ids[url] = f"{uuid.uuid4().hex}@mailbench"
                parts.append({"id": image_id, "name": name, "contentType": content_type,
                              "contentId": content_ids[url]})
            return f"{match.group(1)}cid:{content_ids[url]}"

        server = session.config.server
        body = embedded_image_pattern(server).sub(embed, body)
        # Links to files on the server, in case there are others
        return re.sub(rf'https?://{re.escape(server)}/[^\s"\'<>]*', lambda m: remove_session_id(m.group(0)), body,
                      flags=re.IGNORECASE)

    def start_change_listener(self, account_id: int, callback: Optional[Callable] = None):
        """Start listening for mailbox changes using long-polling.

        Callback is called with (account_id, changes_list) when changes occur.
        """
        if self._change_listeners.get(account_id):
            return  # Already listening

        self._change_listeners[account_id] = True

        def do_listen():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    return

                # Get initial sync key
                result = session.call("Changes.getSyncKey")
                sync_key = result.get("syncKey")
                self._sync_keys[account_id] = sync_key

                while self._change_listeners.get(account_id) and not self._shutdown:
                    try:
                        session = self.pool.get_session(account_id) or session  # Changes with the account
                        if sync_key is None:
                            sync_key = session.call("Changes.getSyncKey").get("syncKey")
                        # Long-poll for changes (30 second timeout for efficiency)
                        result = session.call("Changes.get", {
                            "lastSyncKey": sync_key,
                            "timeout": 30
                        })

                        changes = result.get("list", [])
                        sync_key = result.get("syncKey")
                        self._sync_keys[account_id] = sync_key

                        if changes and callback:
                            self._ui_callback(callback, account_id, changes)

                    except Exception as e:
                        if not isinstance(e, requests.exceptions.Timeout):  # Normal when nothing changes
                            log.warning("Change listener: %s", e)
                        if isinstance(e, KerioError):
                            sync_key = None  # It may belong to an expired session
                        if not self._shutdown:
                            # Brief pause before retry on error
                            time.sleep(1)

            except Exception:
                pass
            finally:
                self._change_listeners[account_id] = False

        self.executor.submit(do_listen)

    def stop_change_listener(self, account_id: int):
        """Stop listening for changes."""
        self._change_listeners[account_id] = False

    def fetch_contacts(self, account_id: int, callback: Optional[Callable] = None):
        """Fetch contacts from Kerio address book."""
        def do_fetch():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", [])
                    return

                contacts = []
                seen_emails = set()  # Avoid duplicates

                # First, get all contact folders
                try:
                    folders_result = session.call("Folders.get")
                    contact_folder_ids = []
                    for f in folders_result.get("list", []):
                        if f.get("type", "").lower() == "fcontact":
                            contact_folder_ids.append(f.get("id"))
                except Exception:
                    contact_folder_ids = []

                # Fetch contacts from each contact folder
                for folder_id in contact_folder_ids:
                    try:
                        # Use minimal query - don't specify fields
                        result = session.call("Contacts.get", {
                            "folderIds": [folder_id],
                            "query": {
                                "start": 0,
                                "limit": 500
                            }
                        })

                        for contact in result.get("list", []):
                            # Build name from available fields
                            name = contact.get("commonName", "")
                            if not name:
                                first = contact.get("firstName", "")
                                last = contact.get("surName", "")
                                name = f"{first} {last}".strip()

                            # Get all email addresses
                            for email_obj in contact.get("emailAddresses", []):
                                email = email_obj.get("address", "") if isinstance(email_obj, dict) else str(email_obj)
                                if email and email.lower() not in seen_emails:
                                    seen_emails.add(email.lower())
                                    contacts.append({
                                        "name": name,
                                        "email": email,
                                        "type": "contact"
                                    })
                    except Exception:
                        pass

                self._ui_callback(callback, True, None, contacts)

            except Exception as e:
                self._ui_callback(callback, False, str(e), [])

        self.executor.submit(do_fetch)

    def fetch_users(self, account_id: int, callback: Optional[Callable] = None):
        """Fetch internal mail users by extracting from sent messages."""
        def do_fetch():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", [])
                    return

                users = []
                seen_emails = set()

                # Get the email domain from the account
                account_email = session.config.email
                domain = account_email.split("@")[1] if "@" in account_email else ""

                # Find the Sent folder
                try:
                    folders_result = session.call("Folders.get")
                    sent_folder_id = None
                    for f in folders_result.get("list", []):
                        ftype = f.get("type", "").lower()
                        fname = f.get("name", "").lower()
                        if ftype == "fsent" or "sent" in fname:
                            sent_folder_id = f.get("id")
                            break
                except Exception:
                    sent_folder_id = None

                # Extract recipients from sent messages
                if sent_folder_id and domain:
                    try:
                        result = session.call("Mails.get", {
                            "folderIds": [sent_folder_id],
                            "query": {
                                "fields": ["id", "to", "cc"],
                                "start": 0,
                                "limit": 200,
                                "orderBy": [{"columnName": "receiveDate", "direction": "Desc"}]
                            }
                        })

                        for msg in result.get("list", []):
                            for recipient_list in [msg.get("to", []), msg.get("cc", [])]:
                                for r in recipient_list:
                                    email = r.get("address", "")
                                    name = r.get("name", "")
                                    # Only include users from the same domain (internal users)
                                    if email and email.lower().endswith("@" + domain.lower()):
                                        if email.lower() not in seen_emails:
                                            seen_emails.add(email.lower())
                                            users.append({
                                                "name": name,
                                                "email": email,
                                                "type": "user"
                                            })
                    except Exception:
                        pass

                self._ui_callback(callback, True, None, users)

            except Exception as e:
                self._ui_callback(callback, False, str(e), [])

        self.executor.submit(do_fetch)

    def fetch_company_addresses(self, account_id: int, callback: Callable):
        """Fetch the addresses in the server's Global Address List, which has the coworkers and groups.

        Principals.get lists the groups too, but without their addresses.
        """
        def work(session):
            folder_ids = [f["id"] for f in session.call("Folders.getPublic").get("list") or []
                          if f.get("subType") == "FSubGalContacts"]
            if not folder_ids:
                return []
            result = session.call("Contacts.get", {"folderIds": folder_ids, "query": {"start": 0, "limit": -1}})
            return [{"name": contact.get("commonName") or "", "email": address["address"], "type": "company"}
                    for contact in result.get("list") or []
                    for address in contact.get("emailAddresses") or [] if address.get("address")]

        self._run_call(account_id, callback, work, has_result=True)

    def fetch_signature(self, account_id: int, callback: Optional[Callable] = None):
        """Fetch user's email signature."""
        def do_fetch():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Not connected", "")
                    return

                signature = session.get_signature()
                self._ui_callback(callback, True, None, signature)

            except Exception as e:
                self._ui_callback(callback, False, str(e), "")

        self.executor.submit(do_fetch)

    def shutdown(self):
        """Shutdown the executor."""
        self._shutdown = True
        # Stop all change listeners
        for account_id in list(self._change_listeners.keys()):
            self._change_listeners[account_id] = False
        self.executor.shutdown(wait=False, cancel_futures=True)

    # ==================== Folder Management ====================

    def create_folder(self, account_id: int, name: str, parent_id: str = None,
                      callback: Optional[Callable] = None):
        """Create a new mail folder."""
        def do_create():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", None)
                    return

                folder_data = {
                    "name": name,
                    "type": "fmail"  # Mail folder type
                }
                if parent_id:
                    folder_data["parentId"] = parent_id

                result = session.call("Folders.create", {"folders": [folder_data]})

                # Get created folder ID
                created = result.get("result", [])
                if created and len(created) > 0:
                    folder_id = created[0].get("id", "")
                    self._ui_callback(callback, True, None, folder_id)
                else:
                    self._ui_callback(callback, True, None, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e), None)

        self.executor.submit(do_create)

    def get_junk_folder(self, account_id: int,
                        callback: Optional[Callable] = None):
        """Get the Junk/Spam folder ID for blocked messages."""
        def do_get():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", None)
                    return

                result = session.call("Folders.get")
                folders = result.get("list", [])

                # Look for junk/spam folder
                for folder in folders:
                    name = folder.get("name", "").lower()
                    folder_type = folder.get("type", "").lower()
                    if folder_type == "fjunk" or self.get_folder_type(folder) == "junk":
                        self._ui_callback(callback, True, None, folder.get("id"))
                        return

                self._ui_callback(callback, False, "Junk folder not found", None)

            except Exception as e:
                self._ui_callback(callback, False, str(e), None)

        self.executor.submit(do_get)

    # ==================== Notes API ====================

    def get_notes_folder_id(self, account_id: int, callback: Optional[Callable] = None):
        """Find the Notes folder ID for an account."""
        def do_fetch():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", None)
                    return

                result = session.call("Folders.get")
                folders = result.get("list", [])

                # Look for notes folder (type "fnotes" or name "Notes")
                for folder in folders:
                    folder_type = folder.get("type", "").lower()
                    folder_name = folder.get("name", "").lower()
                    if folder_type == "fnotes" or folder_name == "notes":
                        self._ui_callback(callback, True, None, folder.get("id"))
                        return

                self._ui_callback(callback, False, "Notes folder not found", None)

            except Exception as e:
                self._ui_callback(callback, False, str(e), None)

        self.executor.submit(do_fetch)

    def fetch_notes(self, account_id: int, folder_id: str,
                    callback: Optional[Callable] = None):
        """Fetch all notes from a notes folder."""
        def do_fetch():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", [])
                    return

                result = session.call("Notes.get", {
                    "folderIds": [folder_id],
                    "query": {
                        "start": 0,
                        "limit": 500
                    }
                })

                notes = result.get("list", [])
                # Extract relevant fields
                notes_data = []
                for note in notes:
                    text = note.get("text", "")
                    # Subject is first line of text
                    lines = text.split("\n", 1)
                    subject = lines[0] if lines else ""
                    body = lines[1].lstrip("\n") if len(lines) > 1 else ""
                    notes_data.append({
                        "id": note.get("id", ""),
                        "subject": subject,
                        "body": body,
                    })

                self._ui_callback(callback, True, None, notes_data)

            except Exception as e:
                self._ui_callback(callback, False, str(e), [])

        self.executor.submit(do_fetch)

    def create_note(self, account_id: int, folder_id: str, subject: str, text: str,
                    callback: Optional[Callable] = None):
        """Create a new note.

        Note: Kerio Notes use 'text' field, not 'body'. The subject is stored
        as the first line of text. API-created notes may crash Kerio's web UI
        when opened, but work fine via API.
        """
        def do_create():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", None)
                    return

                # Store subject as first line, then the content
                full_text = f"{subject}\n\n{text}"
                result = session.call("Notes.create", {
                    "notes": [{
                        "folderId": folder_id,
                        "text": full_text
                    }]
                })

                # Get created note ID
                created = result.get("result", [])
                if created and len(created) > 0:
                    note_id = created[0].get("id", "")
                    self._ui_callback(callback, True, None, note_id)
                else:
                    self._ui_callback(callback, True, None, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e), None)

        self.executor.submit(do_create)

    def update_note(self, account_id: int, note_id: str, subject: str, text: str,
                    callback: Optional[Callable] = None):
        """Update an existing note."""
        def do_update():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected")
                    return

                # Store subject as first line, then the content
                full_text = f"{subject}\n\n{text}"
                session.call("Notes.set", {
                    "notes": [{
                        "id": note_id,
                        "text": full_text
                    }]
                })

                self._ui_callback(callback, True, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e))

        self.executor.submit(do_update)

    def delete_note(self, account_id: int, note_id: str,
                    callback: Optional[Callable] = None):
        """Delete a note."""
        def do_delete():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected")
                    return

                session.call("Notes.remove", {"ids": [note_id]})
                self._ui_callback(callback, True, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e))

        self.executor.submit(do_delete)

    def find_note_by_subject(self, account_id: int, folder_id: str, subject: str,
                              callback: Optional[Callable] = None):
        """Find a note by its subject (exact match)."""
        def do_find():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", None)
                    return

                result = session.call("Notes.get", {
                    "folderIds": [folder_id],
                    "query": {
                        "start": 0,
                        "limit": 500
                    }
                })

                notes = result.get("list", [])
                for note in notes:
                    text = note.get("text", "")
                    # Subject is first line of text
                    lines = text.split("\n", 1)
                    note_subject = lines[0] if lines else ""
                    body = lines[1].lstrip("\n") if len(lines) > 1 else ""

                    if note_subject == subject:
                        self._ui_callback(callback, True, None, {
                            "id": note.get("id", ""),
                            "subject": note_subject,
                            "body": body
                        })
                        return

                # Not found
                self._ui_callback(callback, True, None, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e), None)

        self.executor.submit(do_find)

    # ==================== Calendar API ====================

    def _run_call(self, account_id: int, callback: Optional[Callable], work: Callable,
                  has_result: bool = False):
        """Run work(session) in the background.

        The callback gets (success, error), plus the result if has_result is set.
        """
        def do_work():
            result = None
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    raise RuntimeError("Account not connected")
                result = work(session)
                outcome = (True, None)
            except KerioError as e:
                outcome = (False, e.message)
            except Exception as e:
                outcome = (False, str(e))
            self._ui_callback(callback, *outcome, *([result] if has_result else []))

        self.executor.submit(do_work)

    @staticmethod
    def _check_errors(result: dict) -> dict:
        """Raise the errors a call reports for single items."""
        messages = []
        for error in result.get("errors") or []:
            detail = error.get("errorMessage") or error
            message = str(detail.get("message") or error)
            for i, value in enumerate(detail.get("positionalParameters") or [], 1):
                message = message.replace(f"%{i}", str(value))
            messages.append(clean_error_message(message))
        if messages:
            raise KerioError("; ".join(messages))
        return result

    def fetch_calendars(self, account_id: int, callback: Callable):
        """Fetch the user's calendars, and the shared and public ones they subscribed to."""
        self.fetch_item_folders(account_id, "FCalendar", callback)

    def fetch_item_folders(self, account_id: int, folder_type: str, callback: Callable):
        """Fetch the user's folders of a type, and the shared and public ones they subscribed to."""
        def work(session):
            folders = list(session.call("Folders.get").get("list", []))
            # Not every server has shared folders, so those may fail
            try:
                for mailbox in session.call("Folders.getSubscribed").get("list", []):
                    subscribed = set(mailbox.get("subscribedFolderIds") or [])
                    folders += [f for f in mailbox.get("folders") or [] if f.get("id") in subscribed]
            except Exception as e:
                log.info(f"Shared folders not loaded: {e}")

            found = {}
            for folder in folders:
                if folder.get("type") != folder_type or folder.get("access") == "FAccessListingOnly":
                    continue
                own = folder.get("placeType", "FPlaceMailbox") == "FPlaceMailbox"
                name = folder.get("name", "")
                if not own and folder.get("ownerName"):
                    name = f"{folder['ownerName']} – {name}"
                found.setdefault(folder.get("id", ""), {
                    "folder_id": folder.get("id", ""),
                    "name": name,
                    "color": folder.get("color", ""),
                    "is_default": own and folder.get("subType") == "FSubDefault",
                    "read_only": folder.get("access") == "FAccessReadOnly",
                    "is_own": own,
                    "parent_id": folder.get("parentId", ""),
                })
            return sorted(found.values(), key=lambda f: not f["is_default"])

        self._run_call(account_id, callback, work, has_result=True)

    def fetch_resources(self, account_id: int, callback: Callable):
        """Fetch the rooms and equipment the user can book, rooms first."""
        def work(session):
            result = session.call("Contacts.getResources", {"query": {"start": 0, "limit": 1000}})
            resources = [{"name": r.get("name") or r.get("address", ""), "address": r.get("address", ""),
                          "description": r.get("description", ""), "is_room": r.get("type") == "ResourceRoom"}
                         for r in result.get("list", [])]
            return sorted(resources, key=lambda r: (not r["is_room"], r["name"].lower()))

        self._run_call(account_id, callback, work, has_result=True)

    def fetch_busy_times(self, account_id: int, address: str, start: datetime, end: datetime,
                         callback: Callable):
        """Fetch when a user or resource is busy in a time range (local times)."""
        def work(session):
            result = session.call("FreeBusy.get", {
                "userAddresses": [address],
                "start": format_datetime(start),
                "end": format_datetime(end),
            })
            # One list of intervals per address
            return [interval for intervals in result.get("list", []) for interval in intervals]

        self._run_call(account_id, callback, work, has_result=True)

    # Ways to write the time range of Occurrences.get: (start comparator, end comparator,
    # in UTC). The documentation only says that both fields are mandatory, and servers
    # reject what they don't expect, so they are tried in this order.
    TIME_RANGE_FORMS = [
        (start, end, utc)
        for utc in (False, True)
        for start, end in (("GreaterEq", "LessThan"), ("GreaterEq", "LessEq"),
                           ("GreaterThan", "LessThan"), ("LessThan", "GreaterThan"))
    ]

    def fetch_occurrences(self, account_id: int, folder_ids: List[str], start: datetime, end: datetime,
                          callback: Callable):
        """Fetch the occurrences of all events in a time range (local times)."""
        def fetch(session, form):
            start_comparator, end_comparator, utc = form
            # The overlap form compares each field with the other end of the range
            overlap = start_comparator == "LessThan"
            start_value, end_value = (end, start) if overlap else (start, end)
            occurrences = []
            while True:
                result = session.call("Occurrences.get", {
                    "folderIds": folder_ids,
                    "query": {
                        "conditions": [
                            {"fieldName": "start", "comparator": start_comparator,
                             "value": format_datetime(start_value, utc)},
                            {"fieldName": "end", "comparator": end_comparator,
                             "value": format_datetime(end_value, utc)},
                        ],
                        "combining": "And",
                        "start": len(occurrences),
                        "limit": 500,
                        "orderBy": [{"columnName": "start", "direction": "Asc", "caseSensitive": False}],
                    }
                })
                page = result.get("list", [])
                occurrences += page
                if not page or len(occurrences) >= result.get("totalItems", 0):
                    return occurrences

        def work(session):
            known = self._time_range_forms.get(account_id)
            forms = [known] if known else self.TIME_RANGE_FORMS
            for form in forms:
                try:
                    occurrences = fetch(session, form)
                except KerioError as e:
                    if "start and end time" not in e.message or form == forms[-1]:
                        raise
                    continue
                if not known:
                    self._time_range_forms[account_id] = form
                    log.info(f"Calendar time range accepted as {form}")
                return occurrences

        self._run_call(account_id, callback, work, has_result=True)

    def fetch_occurrence(self, account_id: int, occurrence_id: str, callback: Callable):
        """Fetch one occurrence with all its details."""
        def work(session):
            result = self._check_errors(session.call("Occurrences.getById", {"ids": [occurrence_id]}))
            if not result.get("result"):
                raise KerioError("The event no longer exists")
            return result["result"][0]

        self._run_call(account_id, callback, work, has_result=True)

    def create_event(self, account_id: int, event: dict, callback: Callable):
        """Create an event."""
        self._run_call(account_id, callback, lambda session: self._check_errors(
            session.call("Events.create", {"events": [event]})))

    def update_event(self, account_id: int, event: dict, callback: Callable):
        """Update the given fields of an event that doesn't repeat."""
        self._run_call(account_id, callback, lambda session: self._check_errors(
            session.call("Events.set", {"events": [event]})))

    def update_occurrence(self, account_id: int, occurrence: dict, callback: Callable):
        """Update the given fields of a repeating event, as set by its 'modification'."""
        self._run_call(account_id, callback, lambda session: self._check_errors(
            session.call("Occurrences.set", {"occurrences": [occurrence]})))

    def delete_occurrence(self, account_id: int, occurrence_id: str, modification: str,
                          callback: Callable):
        """Delete an occurrence, or more of its series, as set by modification."""
        self._run_call(account_id, callback, lambda session: self._check_errors(
            session.call("Occurrences.remove", {
                "occurrences": [{"id": occurrence_id, "modification": modification}]})))

    def respond_to_event(self, account_id: int, event_id: str, status: str, callback: Callable):
        """Answer an invitation. The server tells the organizer."""
        self._run_call(account_id, callback, lambda session: session.call(
            "Occurrences.setPartStatus", {"id": event_id, "response": {"status": status, "message": ""}}))

    # ==================== Tasks and Notes API ====================

    def create_item_folder(self, account_id: int, name: str, folder_type: str, parent_id: str,
                           callback: Callable):
        """Create a folder for tasks or notes."""
        folder = {"name": name, "type": folder_type}
        if parent_id:
            folder["parentId"] = parent_id
        self._run_call(account_id, callback, lambda session: self._check_errors(
            session.call("Folders.create", {"folders": [folder]})))

    def rename_item_folder(self, account_id: int, folder_id: str, name: str, callback: Callable):
        self._run_call(account_id, callback, lambda session: self._check_errors(
            session.call("Folders.set", {"folders": [{"id": folder_id, "name": name}]})))

    def delete_item_folder(self, account_id: int, folder_id: str, callback: Callable):
        """Delete a folder of tasks or notes with its items, but not its subfolders."""
        self._run_call(account_id, callback, lambda session: self._check_errors(
            session.call("Folders.removeByType", {"ids": [folder_id]})))

    def delete_mail_folder(self, account_id: int, folder_id: str, trash_id: str, callback: Callable):
        """Delete a mail folder, after moving its messages to the trash.

        The server would delete the messages and subfolders with it, so it must be empty.
        """
        def work(session):
            if any(f.get("parentId") == folder_id for f in session.call("Folders.get").get("list", [])):
                raise KerioError("It has other folders in it. Delete those first.")
            previous = None
            while True:
                result = session.call("Mails.get", {
                    "folderIds": [folder_id], "query": {"fields": ["id"], "start": 0, "limit": 500}})
                ids = [mail["id"] for mail in result.get("list") or []]
                if not ids:
                    if result.get("totalItems"):
                        raise KerioError("Its messages could not be read")
                    break
                if ids == previous:
                    raise KerioError("Its messages could not be moved to the trash")
                self._check_errors(session.call("Mails.move", {"ids": ids, "folder": trash_id}))
                previous = ids
            self._check_errors(session.call("Folders.removeByType", {"ids": [folder_id]}))
            self.db.clear_messages(account_id, folder_id)

        self._run_call(account_id, callback, work)

    # interface is "Tasks" or "Notes", which have the same methods

    def fetch_items(self, account_id: int, interface: str, folder_ids: List[str], callback: Callable):
        """Fetch all items of some folders."""
        def work(session):
            items = []
            while True:
                result = session.call(f"{interface}.get", {
                    "folderIds": folder_ids, "query": {"start": len(items), "limit": 500}})
                page = result.get("list", [])
                items += page
                if not page or len(items) >= result.get("totalItems", 0):
                    return items

        self._run_call(account_id, callback, work, has_result=True)

    def fetch_item(self, account_id: int, interface: str, item_id: str, callback: Callable):
        """Fetch one item with all its details."""
        def work(session):
            result = self._check_errors(session.call(f"{interface}.getById", {"ids": [item_id]}))
            if not result.get("result"):
                raise KerioError("It no longer exists")
            return result["result"][0]

        self._run_call(account_id, callback, work, has_result=True)

    def create_item(self, account_id: int, interface: str, item: dict, callback: Callable):
        self._run_call(account_id, callback, lambda session: self._check_errors(
            session.call(f"{interface}.create", {interface.lower(): [item]})))

    def update_item(self, account_id: int, interface: str, item: dict, callback: Callable):
        """Update the given fields of an item."""
        self._run_call(account_id, callback, lambda session: self._check_errors(
            session.call(f"{interface}.set", {interface.lower(): [item]})))

    def delete_item(self, account_id: int, interface: str, item_id: str, callback: Callable):
        self._run_call(account_id, callback, lambda session: self._check_errors(
            session.call(f"{interface}.remove", {"ids": [item_id]})))

    # ==================== Contacts API ====================

    def sync_contact_folders(self, account_id: int, callback: Optional[Callable] = None):
        """Sync contact folders from Kerio."""
        def do_sync():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", [])
                    return

                result = session.call("Folders.get")
                folders = result.get("list", [])

                contact_folders = []
                for folder in folders:
                    folder_type = folder.get("type", "").lower()
                    if folder_type == "fcontact":
                        contact_folders.append({
                            "folder_id": folder.get("id", ""),
                            "name": folder.get("name", ""),
                            "parent_id": folder.get("parentId"),
                            "is_default": folder.get("isDefault", False)
                        })

                self._ui_callback(callback, True, None, contact_folders)

            except Exception as e:
                self._ui_callback(callback, False, str(e), [])

        self.executor.submit(do_sync)

    def fetch_contacts_full(self, account_id: int, folder_id: str,
                            callback: Optional[Callable] = None):
        """Fetch all contacts from a contact folder with full details."""
        def do_fetch():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", [])
                    return

                result = session.call("Contacts.get", {
                    "folderIds": [folder_id],
                    "query": {
                        "start": 0,
                        "limit": 1000
                    }
                })

                contacts = result.get("list", [])
                contacts_data = []

                for contact in contacts:
                    # Build name from available fields
                    common_name = contact.get("commonName", "")
                    if not common_name:
                        first = contact.get("firstName", "")
                        last = contact.get("surName", "")
                        common_name = f"{first} {last}".strip()

                    # Extract email addresses
                    emails = []
                    for email_obj in contact.get("emailAddresses", []):
                        if isinstance(email_obj, dict):
                            emails.append({
                                "address": email_obj.get("address", ""),
                                "type": email_obj.get("type", "work")
                            })
                        else:
                            emails.append({"address": str(email_obj), "type": "work"})

                    # Extract phone numbers
                    phones = []
                    for phone_obj in contact.get("phoneNumbers", []):
                        if isinstance(phone_obj, dict):
                            phones.append({
                                "number": phone_obj.get("number", ""),
                                "type": phone_obj.get("type", "work")
                            })
                        else:
                            phones.append({"number": str(phone_obj), "type": "work"})

                    # Extract addresses
                    home_addr = contact.get("homeAddress", {})
                    work_addr = contact.get("businessAddress", {})

                    contacts_data.append({
                        "item_id": contact.get("id", ""),
                        "folder_id": folder_id,
                        "common_name": common_name,
                        "first_name": contact.get("firstName", ""),
                        "last_name": contact.get("surName", ""),
                        "nickname": contact.get("nickName", ""),
                        "title": contact.get("titleBefore", ""),
                        "company": contact.get("companyName", ""),
                        "job_title": contact.get("jobTitle", ""),
                        "department": contact.get("department", ""),
                        "email_addresses": emails,
                        "phone_numbers": phones,
                        "home_address": home_addr if home_addr else None,
                        "work_address": work_addr if work_addr else None,
                        "website": contact.get("webPage", ""),
                        "birthday": contact.get("birthDay", ""),
                        "anniversary": contact.get("anniversary", ""),
                        "notes": contact.get("note", ""),
                        "photo_url": contact.get("photoUrl", "")
                    })

                self._ui_callback(callback, True, None, contacts_data)

            except Exception as e:
                self._ui_callback(callback, False, str(e), [])

        self.executor.submit(do_fetch)

    def create_contact(self, account_id: int, folder_id: str, contact_data: dict,
                       callback: Optional[Callable] = None):
        """Create a new contact in the specified folder."""
        def do_create():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", None)
                    return

                # Build contact structure for Kerio API
                contact = {
                    "folderId": folder_id,
                    "commonName": contact_data.get("common_name", ""),
                    "firstName": contact_data.get("first_name", ""),
                    "surName": contact_data.get("last_name", ""),
                    "nickName": contact_data.get("nickname", ""),
                    "titleBefore": contact_data.get("title", ""),
                    "companyName": contact_data.get("company", ""),
                    "jobTitle": contact_data.get("job_title", ""),
                    "department": contact_data.get("department", ""),
                    "webPage": contact_data.get("website", ""),
                    "note": contact_data.get("notes", "")
                }

                if contact_data.get("birthday"):
                    contact["birthDay"] = contact_data["birthday"]

                # Add email addresses (Kerio uses TypeWork, TypeHome, TypeOther)
                if contact_data.get("email_addresses"):
                    contact["emailAddresses"] = [
                        {"address": e.get("address", ""), "type": "TypeWork"}
                        for e in contact_data["email_addresses"] if e.get("address")
                    ]

                # Add phone numbers (just the number, let Kerio handle the type)
                if contact_data.get("phone_numbers"):
                    contact["phoneNumbers"] = [
                        {"number": p.get("number", "")}
                        for p in contact_data["phone_numbers"] if p.get("number")
                    ]

                # Add addresses
                if contact_data.get("home_address"):
                    contact["homeAddress"] = contact_data["home_address"]
                if contact_data.get("work_address"):
                    contact["businessAddress"] = contact_data["work_address"]

                result = session.call("Contacts.create", {"contacts": [contact]})

                # Get created contact ID
                created = result.get("result", [])
                if created and len(created) > 0:
                    contact_id = created[0].get("id", "")
                    self._ui_callback(callback, True, None, contact_id)
                else:
                    self._ui_callback(callback, True, None, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e), None)

        self.executor.submit(do_create)

    # Contact fields and their names in the Kerio API
    CONTACT_FIELDS = {
        "common_name": "commonName",
        "first_name": "firstName",
        "last_name": "surName",
        "nickname": "nickName",
        "title": "titleBefore",
        "company": "companyName",
        "job_title": "jobTitle",
        "department": "department",
        "website": "webPage",
        "birthday": "birthDay",
        "notes": "note",
    }

    def update_contact(self, account_id: int, contact_id: str, changes: dict,
                       callback: Optional[Callable] = None):
        """Update an existing contact.

        Only the fields present in changes are sent, so the rest stay as they are.
        """
        def do_update():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected")
                    return

                contact = {"id": contact_id}
                for field, kerio_field in self.CONTACT_FIELDS.items():
                    if field in changes:
                        contact[kerio_field] = changes[field]

                if "email_addresses" in changes:
                    # Keep the types that came from the server
                    contact["emailAddresses"] = [
                        {"address": e["address"],
                         "type": e["type"] if e.get("type", "work") != "work" else "TypeWork"}
                        for e in changes["email_addresses"] if e.get("address")
                    ]
                if "phone_numbers" in changes:
                    # Without a type, Kerio picks one
                    contact["phoneNumbers"] = [
                        {"number": p["number"], "type": p["type"]}
                        if p.get("type", "work") != "work" else {"number": p["number"]}
                        for p in changes["phone_numbers"] if p.get("number")
                    ]

                result = session.call("Contacts.set", {"contacts": [contact]})
                errors = result.get("errors", [])
                if errors:
                    error_msgs = [clean_error_message(e.get("message", str(e))) for e in errors]
                    self._ui_callback(callback, False, "; ".join(error_msgs))
                    return
                self._ui_callback(callback, True, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e))

        self.executor.submit(do_update)

    def delete_contact(self, account_id: int, contact_id: str,
                       callback: Optional[Callable] = None):
        """Delete a contact."""
        def do_delete():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected")
                    return

                session.call("Contacts.remove", {"ids": [contact_id]})
                self._ui_callback(callback, True, None)

            except Exception as e:
                self._ui_callback(callback, False, str(e))

        self.executor.submit(do_delete)

    def fetch_contact_groups(self, account_id: int, folder_id: str,
                             callback: Optional[Callable] = None):
        """Fetch contact groups/distribution lists from a folder."""
        def do_fetch():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", [])
                    return

                # Note: Kerio may use ContactGroups or DistributionLists
                # Try ContactGroups first
                try:
                    result = session.call("ContactGroups.get", {
                        "folderIds": [folder_id],
                        "query": {"start": 0, "limit": 500}
                    })
                    groups = result.get("list", [])
                except Exception:
                    # Try DistributionLists as fallback
                    try:
                        result = session.call("DistributionLists.get", {
                            "folderIds": [folder_id],
                            "query": {"start": 0, "limit": 500}
                        })
                        groups = result.get("list", [])
                    except Exception:
                        groups = []

                groups_data = []
                for group in groups:
                    groups_data.append({
                        "item_id": group.get("id", ""),
                        "folder_id": folder_id,
                        "name": group.get("name", group.get("commonName", "")),
                        "members": group.get("members", [])
                    })

                self._ui_callback(callback, True, None, groups_data)

            except Exception as e:
                self._ui_callback(callback, False, str(e), [])

        self.executor.submit(do_fetch)

    def fetch_server_users(self, account_id: int,
                           callback: Optional[Callable] = None):
        """Fetch users from the server's Global Address List (GAL)."""
        def do_fetch():
            try:
                session = self.pool.get_session(account_id)
                if not session:
                    self._ui_callback(callback, False, "Account not connected", [])
                    return

                users = []

                # Get GAL contacts from public folders
                # First, find the GAL folder using Folders.getPublic
                try:
                    public_result = session.call("Folders.getPublic")
                    gal_folder_id = None

                    for f in public_result.get("list", []):
                        ftype = f.get("type", "")
                        subtype = f.get("subType", "")
                        fname = f.get("name", "").lower()
                        log.info(f"[GAL] Public folder: {f.get('name')} type={ftype} subtype={subtype}")

                        # Look for GAL contacts folder (subtype FSubGalContacts or type fContact)
                        if subtype == "FSubGalContacts" or (ftype == "FContact" and "gal" in fname):
                            gal_folder_id = f.get("id")
                            log.info(f"[GAL] Found GAL folder: {f.get('name')} id={gal_folder_id}")
                            break
                        # Also check for general public contacts folder
                        if ftype == "FContact" and not gal_folder_id:
                            gal_folder_id = f.get("id")
                            log.info(f"[GAL] Found public contacts folder: {f.get('name')} id={gal_folder_id}")

                    if gal_folder_id:
                        # Fetch contacts from the GAL folder
                        contacts_result = session.call("Contacts.get", {
                            "folderIds": [gal_folder_id],
                            "query": {
                                "start": 0,
                                "limit": 1000
                            }
                        })
                        users = contacts_result.get("list", [])
                        log.info(f"[GAL] Fetched {len(users)} contacts from GAL folder")
                    else:
                        log.info("[GAL] No GAL folder found in public folders")

                except Exception as e:
                    log.info(f"[GAL] Error fetching GAL: {e}")

                contacts_data = []
                for user in users:
                    # Handle different field names from GAL vs Users API
                    email = ""
                    if user.get("emailAddresses"):
                        emails = user.get("emailAddresses", [])
                        if emails:
                            first = emails[0]
                            email = first.get("address", "") if isinstance(first, dict) else str(first)
                    elif user.get("emailAddress"):
                        email = user.get("emailAddress", "")

                    phone = ""
                    if user.get("phoneNumbers"):
                        phones = user.get("phoneNumbers", [])
                        if phones:
                            first = phones[0]
                            phone = first.get("number", "") if isinstance(first, dict) else str(first)

                    contacts_data.append({
                        "item_id": user.get("id", ""),
                        "folder_id": "__gal__",
                        "common_name": user.get("commonName", user.get("fullName", "")),
                        "first_name": user.get("firstName", ""),
                        "last_name": user.get("lastName", ""),
                        "email_addresses": [{"address": email, "type": "work"}] if email else [],
                        "phone_numbers": [{"number": phone, "type": "work"}] if phone else [],
                        "company": user.get("company", ""),
                        "job_title": user.get("jobTitle", user.get("title", "")),
                        "department": user.get("department", ""),
                        "is_gal": True  # Mark as GAL entry (read-only)
                    })

                self._ui_callback(callback, True, None, contacts_data)

            except Exception as e:
                self._ui_callback(callback, False, str(e), [])

        self.executor.submit(do_fetch)
