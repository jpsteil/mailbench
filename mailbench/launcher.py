"""Desktop launcher creation for Mailbench."""

import filecmp
import logging
import os
import platform
import plistlib
import re
import shlex
import shutil
import subprocess
import sys
from pathlib import Path

from mailbench import app_icon, windows_taskbar

log = logging.getLogger(__name__)

_MAILTO_TYPE = "x-scheme-handler/mailto"


def get_executable_path():
    """Get the path to the mailbench executable."""
    return shutil.which("mailbench") or sys.executable


def _linux_icons() -> dict:
    """Get where each file of the icon goes on Linux."""
    folder = Path.home() / ".local" / "share" / "icons" / "hicolor"
    return {app_icon.RESOURCES / f"mailbench-{size}.png": folder / f"{size}x{size}" / "apps" / "mailbench.png"
            for size in app_icon.LINUX_SIZES}


def install_icon_linux():
    """Install the icon to the standard Linux icon location."""
    for source, target in _linux_icons().items():
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(source, target)
    if shutil.which("gtk-update-icon-cache"):
        _run_quietly("gtk-update-icon-cache", "-f", "-t", str(target.parents[2]))


def create_linux_launcher():
    """Create a .desktop file for Linux."""
    desktop_dir = os.path.expanduser("~/.local/share/applications")
    os.makedirs(desktop_dir, exist_ok=True)

    desktop_file = os.path.join(desktop_dir, "mailbench.desktop")

    exec_path = shutil.which("mailbench")
    if not exec_path:
        exec_path = f"{sys.executable} -m mailbench"

    install_icon_linux()

    content = f"""[Desktop Entry]
Name=Mailbench
Comment=Python Email Client for Kerio Connect
Exec={exec_path} %u
Icon=mailbench
Type=Application
Categories=Network;Email;
Terminal=false
MimeType=x-scheme-handler/mailto;
StartupNotify=true
StartupWMClass=mailbench
"""

    with open(desktop_file, "w") as f:
        f.write(content)

    os.chmod(desktop_file, 0o755)
    _run_quietly("update-desktop-database", desktop_dir)

    print(f"Created Linux desktop launcher: {desktop_file}")
    print("You may need to log out and back in for it to appear in your application menu.")
    return True


def _run_quietly(*command) -> str:
    """Run a command of the desktop. Returns its output, or nothing if it failed."""
    try:
        result = subprocess.run(command, stdin=subprocess.DEVNULL, capture_output=True, text=True, timeout=10)
    except (OSError, subprocess.SubprocessError) as e:
        log.warning("%s: %s", command[0], e)
        return ""
    if result.returncode:
        log.warning("%s: %s", command[0], result.stderr.strip())
        return ""
    return result.stdout.strip()


def can_be_default() -> bool:
    """Check if Mailbench can become the default mail app on this OS."""
    return platform.system() == "Linux" and shutil.which("xdg-mime") is not None


def is_default() -> bool:
    """Check if mailto links open in Mailbench."""
    return _run_quietly("xdg-mime", "query", "default", _MAILTO_TYPE) == "mailbench.desktop"


def make_default() -> bool:
    """Open mailto links in Mailbench from now on. Also creates the launcher, as the desktop needs it."""
    if not can_be_default():
        print("Mailbench can only be made the default mail app on Linux.")
        return False
    create_linux_launcher()
    _run_quietly("xdg-mime", "default", "mailbench.desktop", _MAILTO_TYPE)
    if not is_default():
        print("Failed to make Mailbench the default mail app.")
        return False
    print("Mailbench is the default mail app now.")
    return True


def create_macos_launcher():
    """Create an application launcher for macOS."""
    app_base = os.path.expanduser("~/Applications/Mailbench.app/Contents")
    app_dir = os.path.join(app_base, "MacOS")
    resources_dir = os.path.join(app_base, "Resources")
    os.makedirs(app_dir, exist_ok=True)
    os.makedirs(resources_dir, exist_ok=True)

    exec_path = shutil.which("mailbench")
    if not exec_path:
        exec_path = f"{sys.executable} -m mailbench"

    launcher_script = os.path.join(app_dir, "Mailbench")
    content = f"""#!/bin/bash
exec {exec_path}
"""

    with open(launcher_script, "w") as f:
        f.write(content)
    os.chmod(launcher_script, 0o755)

    shutil.copyfile(app_icon.RESOURCES / "mailbench.icns", os.path.join(resources_dir, "mailbench.icns"))

    plist_file = os.path.join(app_base, "Info.plist")
    plist_content = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleExecutable</key>
    <string>Mailbench</string>
    <key>CFBundleIdentifier</key>
    <string>com.mailbench.app</string>
    <key>CFBundleName</key>
    <string>Mailbench</string>
    <key>CFBundleVersion</key>
    <string>1.0</string>
    <key>CFBundlePackageType</key>
    <string>APPL</string>
    <key>CFBundleIconFile</key>
    <string>mailbench.icns</string>
</dict>
</plist>
"""

    with open(plist_file, "w") as f:
        f.write(plist_content)

    create_quick_action()
    print(f"Created macOS application: ~/Applications/Mailbench.app")
    print("You can drag it to your Dock or find it in ~/Applications.")
    return True


def _quick_action_path() -> Path:
    return Path.home() / "Library" / "Services" / "Email with Mailbench.workflow"


def create_quick_action():
    """Add 'Email with Mailbench' to the menu of files in the Finder on macOS, like Automator does."""
    mailbench = shutil.which("mailbench")
    command = shlex.quote(mailbench) if mailbench else f"{shlex.quote(sys.executable)} -m mailbench"
    strings = {"Container": "List", "Optional": True, "Types": ["com.apple.cocoa.string"]}
    action = {
        "AMAccepts": strings,
        "AMActionVersion": "2.0.3",
        "AMApplication": ["Automator"],
        "AMParameterProperties": {name: {} for name in (
            "COMMAND_STRING", "CheckedForUserDefaultShell", "inputMethod", "shell", "source")},
        "AMProvides": {"Container": "List", "Types": ["com.apple.cocoa.string"]},
        "ActionBundlePath": "/System/Library/Automator/Run Shell Script.action",
        "ActionName": "Run Shell Script",
        "ActionParameters": {
            # In the background, as the menu waits for the command
            "COMMAND_STRING": f'{command} "$@" >/dev/null 2>&1 &',
            "CheckedForUserDefaultShell": True,
            "inputMethod": 1,  # The files are arguments
            "shell": "/bin/bash",
            "source": "",
        },
        "BundleIdentifier": "com.apple.RunShellScript",
        "CFBundleVersion": "2.0.3",
        "CanShowSelectedItemsWhenRun": False,
        "CanShowWhenRun": True,
        "Category": ["AMCategoryUtilities"],
        "Class Name": "RunShellScriptAction",
        "InputUUID": "6F0B6A53-1F0E-4C57-9E0B-0D6E1B8B7A01",
        "OutputUUID": "6F0B6A53-1F0E-4C57-9E0B-0D6E1B8B7A02",
        "UUID": "6F0B6A53-1F0E-4C57-9E0B-0D6E1B8B7A03",
        "UnlocalizedApplications": ["Automator"],
    }
    workflow = {
        "AMApplicationBuild": "521",
        "AMApplicationVersion": "2.10",
        "AMDocumentVersion": "2",
        "actions": [{"action": action, "isViewVisible": 1}],
        "connectors": {},
        "workflowMetaData": {
            "serviceApplicationBundleID": "com.apple.finder",
            "serviceInputTypeIdentifier": "com.apple.Automator.fileSystemObject",
            "serviceOutputTypeIdentifier": "com.apple.Automator.nothing",
            "serviceProcessesInput": 0,
            "workflowTypeIdentifier": "com.apple.Automator.servicesMenu",
        },
    }
    info = {"NSServices": [{
        "NSMenuItem": {"default": "Email with Mailbench"},
        "NSMessage": "runWorkflowAsService",
        "NSRequiredContext": {"NSApplicationIdentifier": "com.apple.finder"},
        "NSSendFileTypes": ["public.item"],
    }]}
    contents = _quick_action_path() / "Contents"
    contents.mkdir(parents=True, exist_ok=True)
    for name, data in (("Info.plist", info), ("document.wflow", workflow)):
        with open(contents / name, "wb") as f:
            plistlib.dump(data, f)
    print("Right-click files in the Finder and choose Quick Actions > Email with Mailbench to email them.")


# The values come from environment variables, so no character in a path needs escaping
_SHORTCUT_SCRIPT = """
$ErrorActionPreference = 'Stop'
$shortcut = (New-Object -ComObject WScript.Shell).CreateShortcut($env:MAILBENCH_SHORTCUT)
$shortcut.TargetPath = $env:MAILBENCH_TARGET
$shortcut.Arguments = '-m mailbench'
$shortcut.WorkingDirectory = $env:MAILBENCH_FOLDER
$shortcut.IconLocation = $env:MAILBENCH_ICON + ',0'
$shortcut.Description = 'Email client for Kerio Connect'
$shortcut.WindowStyle = 1
$shortcut.Save()
"""


def _windows_folder(name: str) -> Path:
    """Get the user's 'Programs' (Start menu), 'Desktop' or 'SendTo' folder, which can be in an unusual place."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            r"SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders") as key:
            folder = Path(winreg.QueryValueEx(key, name)[0])
            if folder.is_dir():
                return folder
    except (ImportError, OSError):
        pass
    if name == "Desktop":
        return Path.home() / "Desktop"
    if name == "SendTo":
        return Path(os.environ.get("APPDATA", "")) / "Microsoft" / "Windows" / "SendTo"
    return Path(os.environ.get("APPDATA", "")) / "Microsoft" / "Windows" / "Start Menu" / "Programs"


def uses_desktop() -> bool:
    """Check if the shortcut goes on the desktop, as Windows hides what Python from its Store adds to the Start menu."""
    return "windowsapps" in sys.base_prefix.lower()


def create_windows_launcher():
    """Create a shortcut in the Start menu or on the desktop, and one in the Send to menu of files."""
    shortcut = _windows_folder("Desktop" if uses_desktop() else "Programs") / "Mailbench.lnk"
    error = _create_shortcut(shortcut)
    if error is not None:
        log.warning("Shortcut not created: %s", error or "It's missing")
        print(f"Failed to create the shortcut: {error}")
        return False

    windows_taskbar.mark_shortcut(shortcut)
    _remove_files(*_old_windows_launchers())
    print(f"Created shortcut: {shortcut}")
    if uses_desktop():  # The Send to menu would be hidden as well
        print("Drop files on it to email them.")
        return True
    error = _create_shortcut(_windows_folder("SendTo") / "Mailbench.lnk")
    if error is not None:
        log.warning("Send to shortcut not created: %s", error or "It's missing")
    else:
        print("Right-click files and choose Send to > Mailbench to email them.")
    return True


def _create_shortcut(shortcut: Path):
    """Create a shortcut to Mailbench. Windows adds the files that are dropped on it. Returns the error, if any."""
    # pythonw doesn't open a console window
    python = Path(sys.executable).with_name("pythonw.exe")
    if not python.exists():
        python = Path(sys.executable)
    package = Path(__file__).resolve().parent
    installed = package.parent.name.lower() == "site-packages"

    environment = {
        **os.environ,
        "MAILBENCH_SHORTCUT": str(shortcut),
        "MAILBENCH_TARGET": str(python),
        "MAILBENCH_FOLDER": str(Path.home() if installed else package.parent),
        "MAILBENCH_ICON": str(windows_taskbar.ICON_PATH),
    }
    powershell = (Path(os.environ.get("SystemRoot", r"C:\Windows"))
                  / "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe")
    try:
        result = subprocess.run(
            [str(powershell), "-NoProfile", "-NonInteractive", "-Command", _SHORTCUT_SCRIPT],
            env=environment, stdin=subprocess.DEVNULL, capture_output=True, text=True, errors="replace", timeout=60,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return result.stderr.strip() if result.returncode or not shortcut.exists() else None
    except (OSError, subprocess.SubprocessError) as e:
        return str(e)


def _old_windows_launchers() -> list:
    """Get the files that earlier versions created."""
    return [_windows_folder("Programs") / "Mailbench.bat", _windows_folder("Desktop") / "Mailbench.bat"]


def _remove_files(*paths) -> bool:
    """Remove the files that exist. Returns whether there were any."""
    removed = False
    for path in paths:
        if path.exists():
            path.unlink()
            print(f"Removed: {path}")
            removed = True
    return removed


def update_icon():
    """Give the launcher the icon of this version, if there is a launcher. Windows shortcuts use the installed file."""
    try:
        if platform.system() == "Linux":
            _update_linux_icon()
        elif platform.system() == "Darwin":
            _update_macos_icon()
    except (OSError, ValueError) as e:  # It still works with the old one
        log.warning("Icon of the launcher not updated: %s", e)


def _is_current(source: Path, target: Path) -> bool:
    return target.is_file() and filecmp.cmp(source, target, shallow=False)


def _update_linux_icon():
    desktop_file = Path.home() / ".local" / "share" / "applications" / "mailbench.desktop"
    if not desktop_file.is_file():
        return
    text = desktop_file.read_text(encoding="utf-8")
    # Earlier versions used these. Keep an icon that the user chose
    new_text = re.sub(r"^Icon=(internet-mail|/.*/mailbench/resources/mailbench\.png)$", "Icon=mailbench", text,
                      count=1, flags=re.MULTILINE)
    if not re.search(r"^Icon=mailbench$", new_text, re.MULTILINE):
        return
    if not all(_is_current(source, target) for source, target in _linux_icons().items()):
        install_icon_linux()
        log.info("Icon of the launcher updated")
    if new_text != text:
        desktop_file.write_text(new_text, encoding="utf-8")
        log.info("Launcher uses Mailbench's own icon now")


def _update_macos_icon():
    bundle = Path.home() / "Applications" / "Mailbench.app"
    info_file = bundle / "Contents" / "Info.plist"
    if not info_file.is_file():
        return
    info = plistlib.loads(info_file.read_bytes())
    source, target = app_icon.RESOURCES / "mailbench.icns", bundle / "Contents" / "Resources" / "mailbench.icns"
    if info.get("CFBundleIconFile") == target.name and _is_current(source, target):
        return
    target.parent.mkdir(exist_ok=True)
    shutil.copyfile(source, target)
    info["CFBundleIconFile"] = target.name
    info_file.write_bytes(plistlib.dumps(info))
    os.utime(bundle)  # The Finder looks at it again
    log.info("Icon of the launcher updated")


def create_launcher():
    """Create a desktop launcher appropriate for the current OS."""
    system = platform.system().lower()

    print(f"Detected OS: {platform.system()}")

    if system == "linux":
        return create_linux_launcher()
    elif system == "darwin":
        return create_macos_launcher()
    elif system == "windows":
        return create_windows_launcher()
    else:
        print(f"Unsupported operating system: {system}")
        return False


def remove_launcher():
    """Remove the desktop launcher for the current OS."""
    system = platform.system().lower()

    if system == "linux":
        removed = False
        desktop_file = os.path.expanduser("~/.local/share/applications/mailbench.desktop")
        if os.path.exists(desktop_file):
            os.remove(desktop_file)
            print(f"Removed: {desktop_file}")
            removed = True

        if _remove_files(*_linux_icons().values()):
            removed = True

        if not removed:
            print("No Linux launcher found.")
            return False
        return True

    elif system == "darwin":
        if _quick_action_path().exists():
            shutil.rmtree(_quick_action_path())
            print(f"Removed: {_quick_action_path()}")
        app_dir = os.path.expanduser("~/Applications/Mailbench.app")
        if os.path.exists(app_dir):
            shutil.rmtree(app_dir)
            print(f"Removed: {app_dir}")
            return True
        else:
            print("No macOS launcher found.")
            return False

    elif system == "windows":
        return _remove_files(_windows_folder("Programs") / "Mailbench.lnk", _windows_folder("Desktop") / "Mailbench.lnk",
                             _windows_folder("SendTo") / "Mailbench.lnk", *_old_windows_launchers())

    else:
        print(f"Unsupported operating system: {system}")
        return False
