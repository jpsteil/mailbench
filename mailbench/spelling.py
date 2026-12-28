"""Spell check while writing: the dictionary that comes with Mailbench, and the user's own words.

It all happens on this computer. Qt WebEngine underlines the words, and reads its dictionaries from
a folder that must be known before the first browser view is created.
"""

import hashlib
import json
import logging
import os
from pathlib import Path

from PySide6.QtCore import QStandardPaths

from mailbench.bdic import make_bdic

log = logging.getLogger(__name__)

LANGUAGE = "en-US"
_SOURCE = Path(__file__).parent / "resources" / "dictionaries" / f"{LANGUAGE}.bdic"
_FOLDER_VARIABLE = "QTWEBENGINE_DICTIONARIES_PATH"


def _get_folder() -> Path:
    if _FOLDER_VARIABLE not in os.environ:
        cache = QStandardPaths.writableLocation(QStandardPaths.StandardLocation.GenericCacheLocation)
        os.environ[_FOLDER_VARIABLE] = str(Path(cache) / "mailbench" / "dictionaries")
    return Path(os.environ[_FOLDER_VARIABLE])


def _write(path: Path, content: bytes):
    if path.exists() and path.read_bytes() == content:
        return
    temporary = path.with_name(f"{path.name}.{os.getpid()}")
    temporary.write_bytes(content)
    try:
        os.replace(temporary, path)
    except OSError:  # Windows, while another Mailbench uses the previous version
        temporary.unlink()
        if not path.exists():
            raise


def get_words(db) -> list[str]:
    """Get the words the user added."""
    try:
        words = json.loads(db.get_setting("dictionary_words", "[]"))
    except ValueError:
        words = []
    return [word for word in words if isinstance(word, str)] if isinstance(words, list) else []


def set_words(db, words: list[str]):
    """Replace the words the user added."""
    words = {word.strip() for word in words}
    db.set_setting("dictionary_words", json.dumps(
        sorted((w for w in words if w and len(w) <= 60 and "\0" not in w), key=str.lower)))
    apply(db)


def add_word(db, word: str):
    set_words(db, get_words(db) + [word])


def apply(db):
    """Check spelling as set in the settings. The first call must come before the first browser view."""
    try:
        from PySide6.QtWebEngineCore import QWebEngineProfile
    except ImportError:
        return
    languages = []
    try:
        folder = _get_folder()
        if db.get_setting("spell_check", "1") == "1":
            folder.mkdir(parents=True, exist_ok=True)
            _write(folder / f"{LANGUAGE}.bdic", _SOURCE.read_bytes())
            languages = [LANGUAGE]
            words = get_words(db)
            own = None
            if words:
                # Another name for each version, as the browser engine keeps files open
                own = f"personal-{hashlib.sha256(json.dumps(words).encode()).hexdigest()[:12]}"
                _write(folder / f"{own}.bdic", make_bdic(dict.fromkeys(words, "")))
                languages.append(own)
            for path in folder.glob("personal-*.bdic"):
                if path.stem != own:
                    try:
                        path.unlink()
                    except OSError:
                        pass  # Still open. Deleted next time.
    except (OSError, ValueError) as e:
        log.warning("Spell check doesn't work: %s", e)
        languages = languages[:1]
    profile = QWebEngineProfile.defaultProfile()
    profile.setSpellCheckLanguages(languages)
    profile.setSpellCheckEnabled(bool(languages))
