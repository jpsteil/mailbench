"""Lets AI assistants on this computer read the email while Mailbench is open, if the user has turned it on.

The server runs inside the app, so nothing can read the email this way once Mailbench is closed.
"""

import hmac
import importlib.util
import logging
import os
import secrets
import socket
import sys
import threading
from pathlib import Path
from typing import Callable, Optional

log = logging.getLogger(__name__)

HOST = "127.0.0.1"  # Can't be reached from other computers
PORT = 47612  # Always the same, as the assistants keep the address
SETTING = "assistant_access"
_STOP_SECONDS = 5


def is_available() -> bool:
    """Whether the needed library is there. It doesn't exist for Python 3.10."""
    return all(importlib.util.find_spec(name) for name in ("mcp", "uvicorn"))


def require_key(app, key: str):
    """Only let requests with the key through to an ASGI app. Other users and web pages don't know it."""
    expected = f"Bearer {key}".encode()

    async def check(scope, receive, send):
        if scope["type"] == "http":
            given = dict(scope["headers"]).get(b"authorization", b"")
            if not hmac.compare_digest(given, expected):
                await send({"type": "http.response.start", "status": 401,
                            "headers": [(b"content-type", b"text/plain")]})
                await send({"type": "http.response.body", "body": b"The key is missing or wrong"})
                return
        elif scope["type"] != "lifespan":
            return
        await app(scope, receive, send)

    return check


class AssistantAccess:
    """Runs the MCP server in a thread of the app, while it's turned on in the settings."""

    def __init__(self, db, port: int = PORT, create_reader: Optional[Callable] = None):
        self.db = db
        self.port = port
        self._create_reader = create_reader or self._default_reader
        self._thread: Optional[threading.Thread] = None
        self._stop = threading.Event()
        self._server = None
        self._reader = None

    def _default_reader(self):
        from mailbench.mail_reader import MailReader
        from mailbench.mail_store import MailStore
        return MailReader(self.db, MailStore(Path(self.db.db_path).with_name("mail.db")))

    @property
    def is_on(self) -> bool:
        return self.db.get_setting(SETTING, "0") == "1"

    @property
    def is_running(self) -> bool:
        return bool(self._thread and self._thread.is_alive())

    def apply_setting(self) -> str:
        """Start or stop the server, as the settings say. Returns what went wrong, if anything."""
        if not self.is_on:
            self.stop()
            return ""
        if self.is_running:
            return ""
        if not is_available():
            return "AI assistants need Mailbench to run with Python 3.11 or newer, and its MCP library."
        try:
            key = self.get_key()
            listener = self._listen()
        except OSError as e:
            log.warning("No access for assistants: %s", e)
            return f"AI assistants can't connect to Mailbench: {e.strerror or e}. Is it open twice?"
        self._stop = threading.Event()
        self._thread = threading.Thread(target=self._run, args=(listener, key, self._stop), daemon=True,
                                        name="assistant-access")
        self._thread.start()
        return ""

    def stop(self):
        """Stop the server. What it's just doing is given up."""
        thread, self._thread = self._thread, None
        if not thread:
            return
        self._stop.set()
        if self._reader:
            self._reader.stop()
        if self._server:
            self._server.should_exit = True
        thread.join(_STOP_SECONDS)
        self._reader = self._server = None

    def get_key(self) -> str:
        """Get the key that assistants have to send. It's made on first use, in a file only the user can read."""
        path = Path(self.db.db_path).with_name("assistant.key")
        try:
            key = path.read_text(encoding="ascii").strip()
            if key:
                return key
        except FileNotFoundError:
            pass
        key = secrets.token_urlsafe(32)
        with open(path, "w", encoding="ascii", opener=lambda name, flags: os.open(name, flags, 0o600)) as file:
            file.write(key)
        return key

    def setup_command(self) -> str:
        """Get the command that connects Claude Code."""
        return (f"claude mcp add --scope user --transport http mailbench http://{HOST}:{self.port}/mcp "
                f'--header "Authorization: Bearer {self.get_key()}"')

    def _listen(self) -> socket.socket:
        listener = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        try:
            if sys.platform != "win32":  # There it would allow two programs at the same address
                listener.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            listener.bind((HOST, self.port))
            listener.listen()
        except OSError:
            listener.close()
            raise
        return listener

    def _run(self, listener, key, stop):
        reader = None
        try:
            import uvicorn  # Takes a moment, so not in the thread of the window
            from mailbench.mcp_server import create_server
            reader = self._create_reader()
            # Without sessions, assistants can go on after Mailbench was restarted
            app = create_server(reader).streamable_http_app(stateless_http=True, json_response=True, host=HOST)
            server = uvicorn.Server(uvicorn.Config(require_key(app, key), log_config=None, access_log=False,
                                                   timeout_graceful_shutdown=1))
            self._reader, self._server = reader, server
            if not stop.is_set():
                log.info("AI assistants can connect")
                server.run(sockets=[listener])
        except Exception:
            log.exception("The access for assistants stopped")
        finally:
            listener.close()
            if reader:
                reader.close()
            log.info("AI assistants can't connect any more")
