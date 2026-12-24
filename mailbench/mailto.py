"""Opening mailto: links and emailing files from other programs."""

import json
import logging
import os
import re
import sys
from typing import Callable, Optional
from urllib.parse import unquote

from PySide6.QtCore import QObject, QStandardPaths, QUrl
from PySide6.QtNetwork import QLocalServer, QLocalSocket

log = logging.getLogger(__name__)

_MAX_REQUEST = 1_000_000
_TIMEOUT_MS = 3000


def is_mailto(text: str) -> bool:
    return text[:7].lower() == "mailto:"


def parse_mailto(url: str) -> dict:
    """Get the to, cc, bcc, subject, body and files of a mailto: link. Everything else in it is ignored.

    File managers on Linux use links to email files, but a website can do that too. So don't attach
    the files without asking if needs_confirmation() is true.
    """
    url, files = _split_portal_files(url)
    address, _, query = url[7:].partition("#")[0].partition("?")
    fields = {"to": [unquote(address)], "cc": [], "bcc": [], "subject": [], "body": []}
    for part in query.split("&"):
        name, _, value = part.partition("=")
        if unquote(name).lower() == "attach":
            files.append(_local_path(value))
            continue
        # A plus sign is a plus sign here, unlike in web forms
        fields.get(unquote(name).lower(), []).append(unquote(value))

    result = {}
    for name, values in fields.items():
        if name == "body":
            result[name] = "\n".join(values).replace("\r\n", "\n").replace("\r", "\n")
        else:
            separator = " " if name == "subject" else ", "
            # On one line, so nothing can add headers
            result[name] = separator.join(filter(None, (" ".join(value.split()) for value in values)))
    result["files"] = [path for path in files if path]
    return result


def _split_portal_files(url: str) -> tuple[str, list]:
    """Split off the files that xdg-desktop-portal-gtk adds at the end, without encoding them.

    Their names can have any character, like & and #, so each one lasts until the next file.
    """
    url, *files = re.split(r"[?&]attachment=(?=/)", url)
    return url, [path if os.path.exists(path) else unquote(path) for path in files if not path.startswith("//")]


def _local_path(value: str) -> str:
    """Get the path of a file: URL or an encoded path. Returns nothing for files on another computer."""
    value = value.strip('"')
    path = QUrl(value).toLocalFile() if value[:5].lower() == "file:" else unquote(value)
    return path if os.path.isabs(path) and not path.startswith(("//", "\\\\")) else ""


def needs_confirmation(fields: dict) -> bool:
    """Check if a link with files could be from a website. File managers leave everything else empty."""
    return bool(fields["files"]) and any(value for name, value in fields.items() if name != "files")


def request_from_args(args: list) -> Optional[dict]:
    """Get the link or the files to email from the command line, if any."""
    url = next((arg for arg in args if is_mailto(arg)), "")
    files = [os.path.abspath(arg) for arg in args if not is_mailto(arg) and os.path.exists(arg)]
    return {"url": url, "files": files} if url or files else None


def _socket_name() -> str:
    folder = QStandardPaths.writableLocation(QStandardPaths.StandardLocation.RuntimeLocation)
    if sys.platform.startswith("linux") and folder:
        return os.path.join(folder, "mailbench.socket")
    return f"mailbench-{os.environ.get('USERNAME') or os.environ.get('USER') or 'user'}"


def send_to_running(request: dict) -> bool:
    """Let the Mailbench that is already running open the link or files. Returns False if there is none."""
    socket = QLocalSocket()
    socket.connectToServer(_socket_name())
    if not socket.waitForConnected(_TIMEOUT_MS):
        return False
    # The token allows the other process to bring its window to the front on Wayland
    request = {**request, "token": os.environ.get("XDG_ACTIVATION_TOKEN", "")}
    socket.write(json.dumps(request).encode() + b"\n")
    return socket.waitForReadyRead(_TIMEOUT_MS) and bytes(socket.readAll()).startswith(b"ok")


class MailtoListener(QObject):
    """Receives the links and files that send_to_running() sends."""

    def __init__(self, on_request: Callable[[str, list], None], parent: Optional[QObject] = None):
        super().__init__(parent)
        self._on_request = on_request
        self._sockets = []  # That didn't send their request yet
        self._server = QLocalServer(self)
        self._server.setSocketOptions(QLocalServer.SocketOption.UserAccessOption)
        self._server.newConnection.connect(self._on_connection)

    def start(self) -> bool:
        """Start listening, unless another Mailbench already does."""
        name = _socket_name()
        socket = QLocalSocket()
        socket.connectToServer(name)
        if socket.waitForConnected(_TIMEOUT_MS):
            return False
        QLocalServer.removeServer(name)  # Left over from a crash
        if not self._server.listen(name):
            log.warning("Not listening for mailto links: %s", self._server.errorString())
            return False
        return True

    def stop(self):
        self._server.close()

    def _on_connection(self):
        while socket := self._server.nextPendingConnection():
            # The server deletes the socket in the end. Doing it here, with a slot that holds the
            # socket, damaged the memory and crashed PySide later on.
            self._sockets.append(socket)
            socket.readyRead.connect(self._on_ready)
            socket.disconnected.connect(self._on_ready)
        self._on_ready()

    def _on_ready(self):
        for socket in list(self._sockets):
            if socket in self._sockets:  # Opening a link can lead to other events
                self._on_data(socket)

    def _on_data(self, socket: QLocalSocket):
        if not socket.canReadLine():
            if socket.state() != QLocalSocket.LocalSocketState.ConnectedState:
                self._sockets.remove(socket)
            elif socket.bytesAvailable() > _MAX_REQUEST:
                self._sockets.remove(socket)
                socket.abort()
            return
        self._sockets.remove(socket)
        try:
            request = json.loads(bytes(socket.readLine()))
            url, token = str(request["url"]), str(request.get("token") or "")
            files = [str(path) for path in request.get("files") or []]
        except (ValueError, TypeError, KeyError, AttributeError):
            socket.abort()
            return
        socket.write(b"ok\n")
        socket.flush()
        if not is_mailto(url):
            url = ""
        if not url and not files:
            return
        if token:
            os.environ["XDG_ACTIVATION_TOKEN"] = token  # Qt uses it when activating the window
        self._on_request(url, files)
