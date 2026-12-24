"""Opening mailto: links from other programs."""

import json
import logging
import os
import sys
from typing import Callable, Optional
from urllib.parse import unquote

from PySide6.QtCore import QObject, QStandardPaths
from PySide6.QtNetwork import QLocalServer, QLocalSocket

log = logging.getLogger(__name__)

_MAX_REQUEST = 1_000_000
_TIMEOUT_MS = 3000


def is_mailto(text: str) -> bool:
    return text[:7].lower() == "mailto:"


def parse_mailto(url: str) -> dict:
    """Get the to, cc, bcc, subject and body of a mailto: link.

    Everything else in it is ignored. In particular, a link must not be able to attach files.
    """
    address, _, query = url[7:].partition("#")[0].partition("?")
    fields = {"to": [unquote(address)], "cc": [], "bcc": [], "subject": [], "body": []}
    for part in query.split("&"):
        name, _, value = part.partition("=")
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
    return result


def _socket_name() -> str:
    folder = QStandardPaths.writableLocation(QStandardPaths.StandardLocation.RuntimeLocation)
    if sys.platform.startswith("linux") and folder:
        return os.path.join(folder, "mailbench.socket")
    return f"mailbench-{os.environ.get('USERNAME') or os.environ.get('USER') or 'user'}"


def send_to_running(url: str) -> bool:
    """Let the Mailbench that is already running open the link. Returns False if there is none."""
    socket = QLocalSocket()
    socket.connectToServer(_socket_name())
    if not socket.waitForConnected(_TIMEOUT_MS):
        return False
    # The token allows the other process to bring its window to the front on Wayland
    request = {"url": url, "token": os.environ.get("XDG_ACTIVATION_TOKEN", "")}
    socket.write(json.dumps(request).encode() + b"\n")
    return socket.waitForReadyRead(_TIMEOUT_MS) and bytes(socket.readAll()).startswith(b"ok")


class MailtoListener(QObject):
    """Receives the links that send_to_running() sends."""

    def __init__(self, on_url: Callable[[str], None], parent: Optional[QObject] = None):
        super().__init__(parent)
        self._on_url = on_url
        self._sockets = []  # That didn't send their link yet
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
        except (ValueError, TypeError, KeyError, AttributeError):
            socket.abort()
            return
        socket.write(b"ok\n")
        socket.flush()
        if not is_mailto(url):
            return
        if token:
            os.environ["XDG_ACTIVATION_TOKEN"] = token  # Qt uses it when activating the window
        self._on_url(url)
