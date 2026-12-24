"""Mailbench's own icon for its windows. tools/make_icon.py makes the files."""

import sys
from pathlib import Path

RESOURCES = Path(__file__).parent / "resources"
LINUX_SIZES = (16, 24, 32, 48, 64, 128, 256, 512)
DESKTOP_ID = "mailbench"  # The name of the .desktop file and the icon on Linux


def set_up(app):
    """Give all windows the icon. Call it before showing any."""
    from PySide6.QtGui import QIcon

    if sys.platform == "win32":
        from mailbench import windows_taskbar
        windows_taskbar.set_up(app)
    elif sys.platform == "darwin":
        app.setWindowIcon(QIcon(str(RESOURCES / "mailbench.icns")))
    else:
        icon = QIcon()
        for size in LINUX_SIZES:
            icon.addFile(str(RESOURCES / f"mailbench-{size}.png"))
        app.setWindowIcon(icon)
        # Wayland takes the icon from the .desktop file that has this name instead
        app.setDesktopFileName(DESKTOP_ID)
