"""Received attachments that were opened. They are deleted when Mailbench closes."""

import logging
import os
import re
import shutil
import stat
import tempfile
import time
from pathlib import Path

log = logging.getLogger(__name__)

_PREFIX = "mailbench-files-"
_OLD_SECONDS = 24 * 3600


def safe_name(name: str) -> str:
    """Make a file name from the name an email gives, without parts that have a meaning in paths."""
    return re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", name).strip(" .") or "attachment"


def new_path(folder: str, name: str) -> str:
    """Get a path for a file that doesn't exist yet, like "report (2).pdf"."""
    stem, extension = os.path.splitext(safe_name(name))
    while len((stem + extension).encode()) > 200 and stem:
        stem = stem[:-1]
    path, number = os.path.join(folder, stem + extension[:50]), 1
    while os.path.lexists(path):
        number += 1
        path = os.path.join(folder, f"{stem} ({number}){extension[:50]}")
    return path


class OpenedFiles:
    """A private temporary folder for attachments opened in other programs."""

    def __init__(self):
        self._folder = None

    def add(self, name: str, content: bytes) -> str:
        """Write a file and return its path.

        It's read-only, so programs ask for another place when the user wants to save changes,
        instead of losing them later.
        """
        if not self._folder:
            self._folder = tempfile.mkdtemp(prefix=_PREFIX)
        name = safe_name(name)
        stem, extension = os.path.splitext(name)
        # Windows allows 260 characters for the whole path
        while len((stem + extension).encode()) > 100 and stem:
            stem = stem[:-1]
        path = os.path.join(tempfile.mkdtemp(dir=self._folder), stem + extension[:20])
        with open(path, "wb") as f:
            f.write(content)
        os.chmod(path, stat.S_IRUSR)
        return path

    def delete(self):
        """Delete the files of this session, and those left behind when the program crashed."""
        folders = [self._folder] if self._folder else []
        self._folder = None
        for folder in Path(tempfile.gettempdir()).glob(f"{_PREFIX}*"):
            try:
                if time.time() - folder.stat().st_mtime > _OLD_SECONDS:
                    folders.append(str(folder))
            except OSError:
                pass
        for folder in folders:
            _delete_folder(folder)


def _delete_folder(folder: str):
    changed = False
    for directory, _, names in os.walk(folder):
        for name in names:
            path = os.path.join(directory, name)
            try:
                if os.stat(path).st_mode & stat.S_IWUSR:  # Saved here by the user after all
                    changed = True
                    continue
                os.chmod(path, stat.S_IRUSR | stat.S_IWUSR)  # Windows needs this
                os.remove(path)
            except OSError as e:
                log.warning("Opened file not deleted: %s", type(e).__name__)
                changed = True
    if not changed:
        shutil.rmtree(folder, ignore_errors=True)
