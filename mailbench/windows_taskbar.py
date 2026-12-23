"""Mailbench's own icon in the Windows taskbar, which otherwise shows it as a part of Python."""

import ctypes
import logging
import uuid
from pathlib import Path

log = logging.getLogger(__name__)

APP_ID = "Mailbench.Mailbench"  # The program and its shortcut need the same one
ICON_PATH = Path(__file__).parent / "resources" / "mailbench.ico"

_VT_LPWSTR = 31
_GPS_READWRITE = 2


class _Guid(ctypes.Structure):
    _fields_ = [("data", ctypes.c_ubyte * 16)]

    def __init__(self, text: str):
        super().__init__((ctypes.c_ubyte * 16)(*uuid.UUID(text).bytes_le))


class _PropertyKey(ctypes.Structure):
    _fields_ = [("format", _Guid), ("id", ctypes.c_uint32)]


class _PropertyValue(ctypes.Structure):
    _fields_ = [("type", ctypes.c_uint16), ("reserved", ctypes.c_uint16 * 3),
                ("text", ctypes.c_wchar_p), ("padding", ctypes.c_void_p)]


def set_up(app):
    """Give all windows the icon, and their own place in the taskbar. Call it before showing any."""
    from PySide6.QtGui import QIcon

    app.setWindowIcon(QIcon(str(ICON_PATH)))
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(ctypes.c_wchar_p(APP_ID))
    except (AttributeError, OSError) as e:
        log.warning("Taskbar identity not set: %s", e)


def mark_shortcut(path: Path):
    """Tell Windows that a shortcut belongs to the program, so it stays one button when pinned to the taskbar."""
    try:
        _set_app_id(str(path))
    except (AttributeError, OSError) as e:  # The shortcut works without it
        log.warning("Taskbar identity of the shortcut not set: %s", e)


def _set_app_id(path: str):
    ole32 = ctypes.OleDLL("ole32")
    shell32 = ctypes.OleDLL("shell32")  # Raises OSError when a call fails
    try:
        ole32.CoInitialize(None)
        initialized = True
    except OSError:  # Already done in another way, which is fine
        initialized = False
    try:
        store = ctypes.c_void_p()
        shell32.SHGetPropertyStoreFromParsingName(
            ctypes.c_wchar_p(path), None, _GPS_READWRITE,
            ctypes.byref(_Guid("886d8eeb-8cf2-4446-8d02-cdba1dbdcf99")), ctypes.byref(store))  # IPropertyStore
        methods = ctypes.cast(store, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents

        def call(index, *types):
            return ctypes.WINFUNCTYPE(ctypes.HRESULT, ctypes.c_void_p, *types)(methods[index])

        try:
            key = _PropertyKey(_Guid("9f4c2855-9f79-4b39-a8d0-e1d42de1d5f3"), 5)  # System.AppUserModel.ID
            value = _PropertyValue(type=_VT_LPWSTR, text=APP_ID)
            call(6, ctypes.c_void_p, ctypes.c_void_p)(store, ctypes.addressof(key), ctypes.addressof(value))  # SetValue
            call(7)(store)  # Commit
        finally:
            ctypes.WINFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)(methods[2])(store)  # Release
    finally:
        if initialized:
            ole32.CoUninitialize()
