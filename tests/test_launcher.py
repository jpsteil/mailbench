"""Tests for the shortcut on Windows. Nothing outside of a temporary folder is changed."""

import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from mailbench import launcher


class WindowsShortcutTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name) / "Jörg O'Neil & Co"
        for name in ("Programs", "Desktop", "Scripts"):
            (self.folder / name).mkdir(parents=True)
        for name in ("python.exe", "pythonw.exe"):
            (self.folder / "Scripts" / name).touch()
        for patcher in (
            mock.patch.object(launcher, "_windows_folder", lambda name: self.folder / name),
            mock.patch("platform.system", lambda: "Windows"),
            mock.patch("builtins.print"),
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


@unittest.skipUnless(sys.platform == "win32", "Needs Windows")
class RealShortcutTests(unittest.TestCase):
    def test_real_shortcut(self):
        with tempfile.TemporaryDirectory(prefix="O'Neil & Co ") as folder, \
                mock.patch.object(launcher, "_windows_folder", lambda name: Path(folder)):
            self.assertTrue(launcher.create_launcher())
            self.assertGreater((Path(folder) / "Mailbench.lnk").stat().st_size, 100)


if __name__ == "__main__":
    unittest.main()
