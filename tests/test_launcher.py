"""Tests for the shortcut on Windows. Nothing outside of a temporary folder is changed."""

import ctypes
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication

from mailbench import launcher, windows_taskbar

qapp = QApplication.instance() or QApplication([])


class WindowsShortcutTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.marked = []
        self.folder = Path(folder.name) / "Jörg O'Neil & Co"
        for name in ("Programs", "Desktop", "Scripts"):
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
        (command, env), = self.calls
        self.assertEqual(env["MAILBENCH_TARGET"], str(self.folder / "Scripts" / "pythonw.exe"))
        self.assertTrue(Path(env["MAILBENCH_ICON"]).is_file())
        self.assertNotIn("Neil", " ".join(command))
        self.assertFalse(old.exists())
        self.assertEqual(self.marked, [str(self.folder / "Programs" / "Mailbench.lnk")])
        self.assertTrue(launcher.remove_launcher())
        self.assertFalse((self.folder / "Programs" / "Mailbench.lnk").exists())
        self.assertFalse(launcher.remove_launcher())

    def test_failure_is_logged(self):
        with self.assertLogs("mailbench.launcher", "WARNING") as logs:
            self.assertFalse(self.create("Access denied"))
        self.assertIn("Access denied", logs.output[0])

    def test_python_from_the_store(self):
        with mock.patch.object(sys, "base_prefix", r"C:\Program Files\WindowsApps\PythonSoftwareFoundation"):
            self.assertTrue(self.create())
        self.assertTrue((self.folder / "Desktop" / "Mailbench.lnk").exists())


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


@unittest.skipUnless(sys.platform == "win32", "Needs Windows")
class RealShortcutTests(unittest.TestCase):
    def test_real_shortcut(self):
        with tempfile.TemporaryDirectory(prefix="O'Neil & Co ") as folder, \
                mock.patch.object(launcher, "_windows_folder", lambda name: Path(folder)):
            self.assertTrue(launcher.create_launcher())
            shortcut = Path(folder) / "Mailbench.lnk"
            windows_taskbar._set_app_id(str(shortcut))
            content = shortcut.read_bytes()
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
