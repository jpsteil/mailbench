"""The log file, for finding out what went wrong. Never contains passwords, session IDs or email texts."""

import logging
import os
import re
import sys
import threading
import time
from logging.handlers import RotatingFileHandler
from pathlib import Path

_SECRETS = re.compile(r"""(\b(?:sid|token|password|X-Token)\b["']?\s*[=:]\s*["']?)[^\s&"'<>,}]+""", re.IGNORECASE)
_REPEAT_SECONDS = 600


def get_log_path() -> Path:
    """Get the location of the log file."""
    home = Path.home()
    if sys.platform == "win32":
        folder = Path(os.environ.get("LOCALAPPDATA", home)) / "mailbench"
    elif sys.platform == "darwin":
        folder = home / "Library" / "Logs" / "Mailbench"
    else:
        folder = Path(os.environ.get("XDG_STATE_HOME") or home / ".local" / "state") / "mailbench"
    return folder / "mailbench.log"


class _Formatter(logging.Formatter):
    def format(self, record):
        return _SECRETS.sub(r"\1***", super().format(record))


class _RepeatFilter(logging.Filter):
    """Leaves out repeated messages, like those of every mail check while offline."""

    def __init__(self):
        super().__init__()
        self._seen = {}

    def filter(self, record):
        now = time.monotonic()
        self._seen = {key: at for key, at in self._seen.items() if now - at < _REPEAT_SECONDS}
        key = (record.pathname, record.lineno, record.getMessage())
        if key in self._seen:
            return False
        self._seen[key] = now
        return True


class _PrivateFileHandler(RotatingFileHandler):
    """Only the user can read the files."""

    def _open(self):
        return open(self.baseFilename, self.mode, encoding=self.encoding,
                    opener=lambda path, flags: os.open(path, flags, 0o600))


def set_up(path: Path = None):
    """Start logging to the file, including errors that nothing handles."""
    path = path or get_log_path()
    logger = logging.getLogger("mailbench")
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        handler = _PrivateFileHandler(path, maxBytes=1_000_000, backupCount=2, encoding="utf-8")
    except OSError as e:
        print(f"No log file: {e}", file=sys.stderr)
        return
    handler.setFormatter(_Formatter("%(asctime)s %(levelname)s %(module)s.%(funcName)s:%(lineno)d %(message)s"))
    handler.addFilter(_RepeatFilter())
    logger.addHandler(handler)
    logger.setLevel(logging.INFO)

    show = sys.excepthook

    def on_error(kind, error, trace):
        if not issubclass(kind, KeyboardInterrupt):
            logger.error("Unexpected error", exc_info=(kind, error, trace))
        show(kind, error, trace)

    sys.excepthook = on_error
    show_in_thread = threading.excepthook

    def on_thread_error(args):
        logger.error("Unexpected error in a thread", exc_info=(args.exc_type, args.exc_value, args.exc_traceback))
        show_in_thread(args)

    threading.excepthook = on_thread_error
