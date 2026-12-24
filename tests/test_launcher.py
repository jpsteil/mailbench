"""Tests for the shortcuts on Windows and the Quick Action on macOS. Nothing outside of a temporary folder is changed."""

import ctypes
import os
import plistlib
import subprocess
import sys
import tempfile
import time
import unittest
from pathlib import Path
from unittest import mock

from PySide6.QtGui import QGuiApplication, QIcon
from PySide6.QtWidgets import QApplication

from mailbench import app_icon, launcher, windows_taskbar

qapp = QApplication.instance() or QApplication([])


class WindowsShortcutTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.marked = []
        self.folder = Path(folder.name) / "Jörg O'Neil & Co"
        for name in ("Programs", "Desktop", "SendTo", "Scripts"):
            (self.folder / name).mkdir(parents=True)
        for name in ("python.exe", "pythonw.exe"):
            (self.folder / "Scripts" / name).touch()
        for patcher in (
            mock.patch.object(launcher, "_windows_folder", lambda name: self.folder / name),
            mock.patch("platform.system", lambda: "Windows"),
            mock.patch("builtins.print"),
            mock.patch.object(windows_taskbar, "_set_app_id", lambda path: self.marked.append(path)),
        ):
            patcher.start()
            self.addCleanup(patcher.stop)

    def create(self, error=""):
        self.calls = []

        def run(command, env, **kwargs):
            self.calls.append((command, env))
            if not error:
                Path(env["MAILBENCH_SHORTCUT"]).touch()
            return subprocess.CompletedProcess(command, 1 if error else 0, "", error)

        with mock.patch.object(launcher.subprocess, "run", run), \
                mock.patch.object(sys, "executable", str(self.folder / "Scripts" / "python.exe")):
            return launcher.create_launcher()

    def test_create_and_remove(self):
        old = self.folder / "Programs" / "Mailbench.bat"
        old.touch()
        self.assertTrue(self.create())
        (command, env), (_, send_to) = self.calls
        self.assertEqual(send_to["MAILBENCH_SHORTCUT"], str(self.folder / "SendTo" / "Mailbench.lnk"))
        self.assertEqual(env["MAILBENCH_TARGET"], str(self.folder / "Scripts" / "pythonw.exe"))
        self.assertTrue(Path(env["MAILBENCH_ICON"]).is_file())
        self.assertNotIn("Neil", " ".join(command))
        self.assertFalse(old.exists())
        self.assertEqual(self.marked, [str(self.folder / "Programs" / "Mailbench.lnk")])
        self.assertTrue(launcher.remove_launcher())
        self.assertFalse((self.folder / "Programs" / "Mailbench.lnk").exists())
        self.assertFalse((self.folder / "SendTo" / "Mailbench.lnk").exists())
        self.assertFalse(launcher.remove_launcher())

    def test_failure_is_logged(self):
        with self.assertLogs("mailbench.launcher", "WARNING") as logs:
            self.assertFalse(self.create("Access denied"))
        self.assertIn("Access denied", logs.output[0])

    def test_python_from_the_store(self):
        with mock.patch.object(sys, "base_prefix", r"C:\Program Files\WindowsApps\PythonSoftwareFoundation"):
            self.assertTrue(self.create())
        self.assertTrue((self.folder / "Desktop" / "Mailbench.lnk").exists())
        self.assertFalse((self.folder / "SendTo" / "Mailbench.lnk").exists())


class TaskbarTests(unittest.TestCase):
    def test_icon_and_identity(self):
        app = mock.Mock()
        with mock.patch.object(windows_taskbar.ctypes, "windll", create=True) as windll:
            windows_taskbar.set_up(app)
        icon = app.setWindowIcon.call_args.args[0]
        self.assertEqual({size.width() for size in icon.availableSizes()}, {16, 24, 32, 48, 64, 256})
        self.assertFalse(icon.pixmap(32).isNull())
        windll.shell32.SetCurrentProcessExplicitAppUserModelID.assert_called_once()

    def test_failure_is_harmless(self):
        with mock.patch.object(windows_taskbar, "_set_app_id", side_effect=OSError("no")), \
                self.assertLogs("mailbench.windows_taskbar", "WARNING"):
            windows_taskbar.mark_shortcut(Path("x.lnk"))

    def test_sizes_match_windows(self):
        self.assertEqual(ctypes.sizeof(windows_taskbar._PropertyKey), 20)
        self.assertEqual(ctypes.sizeof(windows_taskbar._PropertyValue), 8 + 2 * ctypes.sizeof(ctypes.c_void_p))


class IconTests(unittest.TestCase):
    def test_files(self):
        names = [f"mailbench-{size}.png" for size in app_icon.LINUX_SIZES]
        for name, size in [("mailbench.ico", 256), *zip(names, app_icon.LINUX_SIZES)]:
            image = QIcon(str(app_icon.RESOURCES / name)).pixmap(size).toImage()
            self.assertEqual(image.width(), size, name)
            self.assertEqual(image.pixelColor(0, 0).alpha(), 0, name)
            envelope = image.pixelColor(size * 2 // 5, size // 2)
            self.assertGreater(envelope.red(), envelope.blue() + 100, name)
        self.assertEqual((app_icon.RESOURCES / "mailbench.icns").read_bytes()[:4], b"icns")

    def test_linux_launcher(self):
        with tempfile.TemporaryDirectory() as home, mock.patch("platform.system", lambda: "Linux"), \
                mock.patch.dict(os.environ, {"HOME": home, "USERPROFILE": home}), mock.patch("builtins.print"), \
                mock.patch.object(launcher, "_run_quietly"):
            self.assertTrue(launcher.create_launcher())
            share = Path(home) / ".local" / "share"
            self.assertIn("\nIcon=mailbench\n", (share / "applications" / "mailbench.desktop").read_text())
            self.assertEqual({path.parent.parent.name for path in (share / "icons").rglob("mailbench.png")},
                             {f"{size}x{size}" for size in app_icon.LINUX_SIZES})
            self.assertTrue(launcher.remove_launcher())
            self.assertEqual(list(share.rglob("mailbench.*")), [])

    def start_with(self, system, home):
        for patcher in (mock.patch("platform.system", lambda: system), mock.patch("builtins.print"),
                        mock.patch.dict(os.environ, {"HOME": str(home), "USERPROFILE": str(home)}),
                        mock.patch.object(launcher, "_run_quietly")):
            patcher.start()
            self.addCleanup(patcher.stop)

    def temporary_home(self) -> Path:
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        return Path(folder.name)

    def test_update_on_linux(self):
        home = self.temporary_home()
        self.start_with("Linux", home)
        desktop_file = home / ".local" / "share" / "applications" / "mailbench.desktop"
        icons = home / ".local" / "share" / "icons"
        desktop_file.parent.mkdir(parents=True)
        for old in ("internet-mail", "/venv/site-packages/mailbench/resources/mailbench.png"):
            desktop_file.write_text(f"[Desktop Entry]\nExec=/my/own/command %u\nIcon={old}\nName=Post\n")
            launcher.update_icon()
            self.assertEqual(desktop_file.read_text(),
                             "[Desktop Entry]\nExec=/my/own/command %u\nIcon=mailbench\nName=Post\n")
        icon = icons / "hicolor" / "64x64" / "apps" / "mailbench.png"
        new = (app_icon.RESOURCES / "mailbench-64.png").read_bytes()
        self.assertEqual(icon.read_bytes(), new)

        icon.write_bytes(b"The icon of an earlier version")
        launcher.update_icon()
        self.assertEqual(icon.read_bytes(), new)
        with mock.patch.object(launcher, "install_icon_linux") as install:
            launcher.update_icon()
            install.assert_not_called()

    def test_update_keeps_a_chosen_icon(self):
        home = self.temporary_home()
        self.start_with("Linux", home)
        desktop_file = home / ".local" / "share" / "applications" / "mailbench.desktop"
        desktop_file.parent.mkdir(parents=True)
        desktop_file.write_text("[Desktop Entry]\nIcon=/home/me/cat.png\n")
        launcher.update_icon()
        self.assertIn("Icon=/home/me/cat.png", desktop_file.read_text())
        self.assertFalse((home / ".local" / "share" / "icons").exists())

    def test_update_on_macos(self):
        home = self.temporary_home()
        self.start_with("Darwin", home)
        launcher.create_launcher()
        contents = home / "Applications" / "Mailbench.app" / "Contents"
        info = plistlib.loads((contents / "Info.plist").read_bytes())
        # As earlier versions left it
        (contents / "Info.plist").write_bytes(plistlib.dumps({**info, "CFBundleIconFile": "mailbench.png"}))
        (contents / "Resources" / "mailbench.icns").unlink()
        launcher.update_icon()
        self.assertEqual(plistlib.loads((contents / "Info.plist").read_bytes()), info)
        self.assertEqual((contents / "Resources" / "mailbench.icns").read_bytes(),
                         (app_icon.RESOURCES / "mailbench.icns").read_bytes())

    def test_update_without_a_launcher(self):
        for system in ("Linux", "Darwin", "Windows"):
            home = self.temporary_home()
            self.start_with(system, home)
            launcher.update_icon()
            self.assertEqual(list(home.iterdir()), [], system)

    @unittest.skipIf(sys.platform in ("win32", "darwin"), "Needs Linux")
    def test_window_belongs_to_the_launcher(self):
        self.addCleanup(QGuiApplication.setDesktopFileName, QGuiApplication.desktopFileName())
        self.addCleanup(qapp.setWindowIcon, QIcon())
        app_icon.set_up(qapp)
        self.assertEqual(QGuiApplication.desktopFileName(), "mailbench")
        self.assertFalse(qapp.windowIcon().isNull())


class QuickActionTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory(prefix="O'Neil & Co ")
        self.addCleanup(folder.cleanup)
        self.home = Path(folder.name)
        self.mailbench = self.home / "mailbench"
        for patcher in (mock.patch.dict(os.environ, {"HOME": folder.name, "USERPROFILE": folder.name}),
                        mock.patch("platform.system", lambda: "Darwin"), mock.patch("builtins.print"),
                        mock.patch.object(launcher.shutil, "which", lambda name: str(self.mailbench))):
            patcher.start()
            self.addCleanup(patcher.stop)
        self.workflow = self.home / "Library" / "Services" / "Email with Mailbench.workflow"

    def test_create_and_remove(self):
        self.assertTrue(launcher.create_launcher())
        info = plistlib.loads((self.workflow / "Contents" / "Info.plist").read_bytes())
        self.assertEqual(info["NSServices"][0]["NSMenuItem"]["default"], "Email with Mailbench")
        bundle = self.home / "Applications" / "Mailbench.app" / "Contents"
        icon = plistlib.loads((bundle / "Info.plist").read_bytes())["CFBundleIconFile"]
        self.assertTrue((bundle / "Resources" / icon).is_file())
        self.assertTrue(launcher.remove_launcher())
        self.assertFalse(self.workflow.exists())

    @unittest.skipUnless(sys.platform == "darwin", "Needs macOS")
    def test_run(self):
        """Let Automator run it, with a script instead of Mailbench that writes down the files."""
        log = self.home / "log"
        self.mailbench.write_text('#!/bin/bash\nprintf "%s\\n" "$@" > "$(dirname "$0")/log"\n')
        self.mailbench.chmod(0o755)
        launcher.create_launcher()
        file = self.home / "a & b's.txt"
        file.touch()
        result = subprocess.run(["automator", "-i", str(file), str(self.workflow)],
                                capture_output=True, text=True, timeout=60)
        for _ in range(50):
            if log.exists() and log.read_text():
                break
            time.sleep(0.1)
        self.assertTrue(log.exists(), result)
        self.assertEqual(log.read_text(), f"{file}\n")


@unittest.skipUnless(sys.platform == "win32", "Needs Windows")
class RealShortcutTests(unittest.TestCase):
    def test_real_shortcut(self):
        with tempfile.TemporaryDirectory(prefix="O'Neil & Co ") as folder, \
                mock.patch.object(launcher, "_windows_folder", lambda name: Path(folder)):
            self.assertTrue(launcher.create_launcher())
            shortcut = Path(folder) / "Mailbench.lnk"
            windows_taskbar._set_app_id(str(shortcut))
            content = shortcut.read_bytes()
            self.assertTrue((Path(folder) / "Mailbench.lnk").exists())
            for text in (windows_taskbar.APP_ID, "-m mailbench", "mailbench.ico"):
                self.assertIn(text.encode("utf-16-le"), content)

    def test_real_identity(self):
        windows_taskbar.set_up(qapp)
        self.addCleanup(qapp.setWindowIcon, QIcon())
        app_id = ctypes.c_wchar_p()
        ctypes.OleDLL("shell32").GetCurrentProcessExplicitAppUserModelID(ctypes.byref(app_id))
        self.assertEqual(app_id.value, windows_taskbar.APP_ID)


if __name__ == "__main__":
    unittest.main()
