"""Offline tests of tasks and notes, with a stand-in for the Kerio server."""

import copy
import unittest
from datetime import date, datetime, time, timedelta
from unittest import mock

from tests.test_review_fixes import (  # noqa: F401 (tearDownModule is used by unittest)
    NO, YES, WindowTestCase, answers, spin, tearDownModule, wait, warnings
)

from PySide6.QtCore import QDate, Qt
from PySide6.QtTest import QTest

from mailbench.calendar_data import format_datetime
from mailbench.folder_items import parse_task, task_to_kerio
from mailbench.views import items_view

DAY = timedelta(days=1)
TODAY = datetime.combine(date.today(), time(0))


class FakeServer:
    """Keeps items like the documented API, and rejects unknown fields."""

    FIELDS = {
        "Tasks": {"id", "folderId", "summary", "description", "status", "start", "due", "done", "priority",
                  "reminder", "isPrivate"},
        "Notes": {"id", "folderId", "text", "color"},
    }

    def __init__(self):
        self.calls = []
        self.items = {"Tasks": [], "Notes": []}
        self.error = None
        self.folders = [
            {"id": f"{prefix}{number}", "name": name, "type": kind, "access": "FAccessAdmin",
             "placeType": "FPlaceMailbox", "subType": sub, "parentId": "root"}
            for prefix, kind, title in (("t", "FTask", "Tasks"), ("n", "FNote", "Notes"))
            for number, name, sub in ((2, "Home", "FSubNone"), (1, title, "FSubDefault"))]
        self.shared = [{"subscribedFolderIds": ["ann"], "folders": [
            {"id": "ann", "name": "Tasks", "type": "FTask", "access": "FAccessReadOnly",
             "placeType": "FPlacePeople", "ownerName": "Ann"}]}]

    def call(self, method, params=None):
        self.calls.append((method, copy.deepcopy(params)))
        interface, name = method.split(".")
        if interface == "Folders":
            return self.change_folders(name, **(params or {}))
        return getattr(self, name)(interface, **params)

    def change_folders(self, action, folders=(), ids=()):
        if action == "get":
            return {"list": copy.deepcopy(self.folders)}
        if action == "getSubscribed":
            return {"list": self.shared}
        if self.error:
            return {"errors": [{"message": self.error}]}
        for folder in folders:
            if action == "create":
                self.folders.append({"id": f"new{len(self.folders)}", "access": "FAccessAdmin",
                                     "placeType": "FPlaceMailbox", "subType": "FSubNone", **folder})
            else:
                next(f for f in self.folders if f["id"] == folder["id"]).update(folder)
        self.folders = [f for f in self.folders if f["id"] not in ids]
        return {"errors": [], "result": []}

    def sent(self, method):
        return [params for name, params in self.calls if name == method]

    def get(self, interface, folderIds, query):
        found = [i for i in self.items[interface] if i["folderId"] in folderIds]
        return {"list": found[query["start"]:query["start"] + query["limit"]], "totalItems": len(found)}

    def getById(self, interface, ids):
        return {"errors": [], "result": [i for i in self.items[interface] if i["id"] in ids]}

    def _change(self, interface, action, items=()):
        if self.error:
            return {"errors": [{"message": self.error}]}
        for item in items:
            assert set(item) <= self.FIELDS[interface], item
        action()
        return {"errors": [], "result": []}

    def create(self, interface, **params):
        new = params[interface.lower()]
        return self._change(interface, lambda: self.items[interface].extend(
            {"id": f"new{len(self.items[interface])}", **item} for item in new), new)

    def set(self, interface, **params):
        def action():
            for change in params[interface.lower()]:
                next(i for i in self.items[interface] if i["id"] == change["id"]).update(change)
        return self._change(interface, action, params[interface.lower()])

    def remove(self, interface, ids):
        def action():
            self.items[interface] = [i for i in self.items[interface] if i["id"] not in ids]
        return self._change(interface, action)


class ItemsTestCase(WindowTestCase):
    MODULE = ""

    def setUp(self):
        super().setUp()
        self.server = FakeServer()
        self.account_id = self.window._current_account_id
        self.window.kerio_pool._sessions[self.account_id] = self.server
        self.window.connected_accounts.add(self.account_id)
        self.view = self.window._item_views[self.MODULE]

    def open_module(self, *items):
        self.server.items[self.MODULE.capitalize()] = list(items)
        self.window._module_switcher._buttons[self.MODULE].click()
        wait(lambda: self.view._ready and len(self.view._items) == len(items)
             and self.server.sent(f"{self.MODULE.capitalize()}.get"))
        self.window.show()
        spin(0.1)

    def open_dialog(self, item):
        self.view.open_item(item)
        wait(lambda: self.view._dialog)
        return self.view._dialog

    def save(self, dialog):
        dialog._save()
        wait(lambda: self.view._dialog is None)
        spin(0.1)

    def status(self):
        return self.window._statusbar.currentMessage()


def raw_task(task_id, **values):
    return {"id": task_id, "folderId": "t1", "summary": task_id, "status": "tsNotStarted", "done": 0,
            "priority": "Normal", "access": "EAccessCreator", "start": "", "due": "", **values}


class TaskTests(ItemsTestCase):
    MODULE = "tasks"

    def rows(self):
        tree = self.view._tree
        return [tree.topLevelItem(i).text(0) for i in range(tree.topLevelItemCount())]

    def test_dates(self):
        # Whole days stay on their day, whatever time zone they're written in
        for text in ("20260105T000000Z", "20260105T000000+0900", "20260105"):
            self.assertEqual(parse_task({"due": text}).due, datetime(2026, 1, 5))
        for text in ("", None, "00000000T000000Z"):
            self.assertIsNone(parse_task({"due": text}).due)
        moment = datetime(2026, 1, 5, 17, 30)
        self.assertEqual(parse_task({"due": format_datetime(moment)}).due, moment)
        relative = {"isSet": True, "type": "ReminderRelative", "minutesBeforeStart": 30}
        self.assertEqual(parse_task({"start": format_datetime(moment), "reminder": relative}).remind_at,
                         datetime(2026, 1, 5, 17))
        self.assertEqual(task_to_kerio({"due": None, "remind_at": None}), {"due": "", "reminder": {"isSet": False}})

    def test_shows_open_tasks_by_due_date(self):
        self.open_module(
            raw_task("someday"), raw_task("urgent", priority="High"),
            raw_task("later", due=format_datetime(TODAY + 5 * DAY)),
            raw_task("late", due=format_datetime(TODAY - DAY), folderId="ann"),
            raw_task("finished", status="tsCompleted", done=100, end=format_datetime(TODAY)))
        self.assertEqual(self.rows(), ["late", "later", "urgent", "someday"])
        self.assertEqual(self.status(), "4 of 5 tasks")
        self.assertFalse(any(shortcut.isEnabled() for shortcut in self.window._mail_shortcuts))
        late = self.view._tree.topLevelItem(0)
        self.assertEqual((late.text(1), late.text(4)), ("Yesterday", "Ann – Tasks"))
        self.assertFalse(late.flags() & Qt.ItemFlag.ItemIsUserCheckable)

        self.view._filter_buttons.button(1).click()
        self.assertEqual(self.rows(), ["finished"])
        self.view._filter_buttons.button(2).click()
        self.assertEqual(len(self.rows()), 5)
        self.assertEqual([f["folder_id"] for f in self.view._manager.folders], ["t1", "t2", "ann"])
        self.view._folder_list.item(2).setCheckState(Qt.CheckState.Unchecked)
        wait(lambda: "late" not in self.rows())

    def test_loads_more_than_one_page(self):
        self.open_module(*(raw_task(str(i)) for i in range(501)))
        self.assertEqual(len(self.rows()), 501)

    def test_quick_add_and_tick_off(self):
        self.open_module()
        QTest.keyClicks(self.view._quick_edit, "Buy milk")
        QTest.keyClick(self.view._quick_edit, Qt.Key.Key_Return)
        wait(lambda: self.rows() == ["Buy milk"])
        self.assertEqual(self.server.sent("Tasks.create"), [{"tasks": [{"folderId": "t1", "summary": "Buy milk"}]}])
        self.assertEqual(self.view._quick_edit.text(), "")

        self.view._tree.topLevelItem(0).setCheckState(0, Qt.CheckState.Checked)
        wait(lambda: self.rows() == [])
        self.view.set_filter("completed")
        self.view._tree.topLevelItem(0).setCheckState(0, Qt.CheckState.Unchecked)
        wait(lambda: self.rows() == [])
        self.assertEqual([c["tasks"][0] for c in self.server.sent("Tasks.set")], [
            {"id": "new0", "status": "tsCompleted"}, {"id": "new0", "status": "tsNotStarted", "done": 0}])

    def test_failed_change_is_reported_and_undone(self):
        self.open_module(raw_task("A"))
        self.server.error = "Access denied"
        with warnings() as shown:
            self.view._tree.topLevelItem(0).setCheckState(0, Qt.CheckState.Checked)
            wait(lambda: shown)
            wait(lambda: self.view._tree.topLevelItem(0).checkState(0) == Qt.CheckState.Unchecked)
            self.view._quick_edit.setText("Keep me")
            self.view._quick_add()
            wait(lambda: len(shown) == 2)
            self.assertEqual(self.view._quick_edit.text(), "Keep me")
            self.view.new_item()
            dialog = self.view._dialog
            dialog._summary_edit.setText("New")
            dialog._save()
            wait(lambda: len(shown) == 3)
        self.assertIs(self.view._dialog, dialog)
        self.assertTrue(dialog._form.isEnabled())

    def test_create_with_form(self):
        self.open_module()
        self.view.new_item()
        dialog = self.view._dialog
        with warnings() as shown:
            dialog._save()
            dialog._summary_edit.setText("Report")
            dialog._start_date.set_value(TODAY + DAY)
            dialog._due_date.set_value(TODAY)
            dialog._save()
            self.assertEqual(len(shown), 2)
        dialog._start_date.set_value(None)
        dialog._reminder.set_value(TODAY + timedelta(hours=9))
        dialog._folder_combo.setCurrentIndex(1)
        self.save(dialog)
        self.assertEqual(self.server.sent("Tasks.create")[0]["tasks"], [{
            "folderId": "t2", "summary": "Report", "due": format_datetime(TODAY), "status": "tsNotStarted",
            "done": 0, "priority": "Normal", "isPrivate": False,
            "reminder": {"isSet": True, "type": "ReminderAbsolute",
                         "date": format_datetime(TODAY + timedelta(hours=9))}}])

    def test_edit_sends_only_changes(self):
        due = TODAY + timedelta(hours=17)
        self.open_module(raw_task("A", due=format_datetime(due), done=40, status="tsInProgress",
                                  rule={"isSet": True}, description="Text"))
        task = self.view._items[0]
        dialog = self.open_dialog(task)
        self.assertIn("repeats", dialog._info_label.text())
        self.save(dialog)
        self.assertEqual(self.server.sent("Tasks.set"), [])

        dialog = self.open_dialog(task)
        tomorrow = date.today() + DAY
        dialog._due_date.edit.setDate(QDate(tomorrow.year, tomorrow.month, tomorrow.day))
        self.save(dialog)
        dialog = self.open_dialog(task)
        dialog._status_combo.setCurrentIndex(4)
        dialog._due_date.check.setChecked(False)
        self.save(dialog)
        self.assertEqual([c["tasks"][0] for c in self.server.sent("Tasks.set")], [
            {"id": "A", "due": format_datetime(due + DAY)}, {"id": "A", "due": "", "status": "tsCompleted"}])

    def test_delete_and_discard_ask_first(self):
        self.open_module(raw_task("A"), raw_task("B", folderId="ann"))
        for name, sent in (("B", []), ("A", [{"ids": ["A"]}])):
            row = self.view._tree.topLevelItem(self.rows().index(name))
            self.view._tree.setCurrentItem(row)
            with answers(NO):
                self.view.delete_selected()
            spin(0.05)
            self.assertEqual(self.server.sent("Tasks.remove"), [])
            with answers(YES):
                self.view.delete_selected()
            wait(lambda: len(self.server.sent("Tasks.remove")) == len(sent))
        wait(lambda: self.rows() == ["B"])

        dialog = self.open_dialog(self.view._items[0])
        self.assertFalse(dialog._summary_edit.isEnabled())
        self.assertTrue(dialog._description_edit.isEnabled() and dialog._description_edit.isReadOnly())
        dialog.reject()
        self.view.new_item()
        self.view._dialog._summary_edit.setText("X")
        with answers(NO):
            self.view._dialog.reject()
        self.assertIsNotNone(self.view._dialog)
        with answers(YES):
            self.view._dialog.reject()
        self.assertIsNone(self.view._dialog)

    def test_changes_reported_by_the_server(self):
        self.open_module()
        self.view._refresh_timer.setInterval(10)
        self.server.items["Tasks"].append(raw_task("A"))
        self.window._on_mailbox_changes(self.account_id, [{"itemType": "itTask"}])
        wait(lambda: self.rows() == ["A"])


class FolderTests(ItemsTestCase):
    MODULE = "tasks"

    def names(self):
        folders = self.view._folder_list
        return [folders.item(i).text() for i in range(folders.count())]

    def type_names(self, *names):
        """Answer the name question with these names in turn, then cancel."""
        replies = [(name, True) for name in names] + [("", False)]
        return mock.patch.object(items_view.QInputDialog, "getText", lambda *args: replies.pop(0))

    def folder(self, name):
        return next(f for f in self.view._manager.folders if f["name"] == name)

    def test_create_rename_and_delete(self):
        self.open_module(raw_task("A", folderId="t2"))
        with warnings() as shown, self.type_names("  ", "HOME", " Work "):
            self.view._new_folder_btn.click()
        self.assertEqual(len(shown), 2)
        wait(lambda: self.names() == ["Tasks", "Home", "Work", "Ann – Tasks"])
        self.assertEqual(self.server.sent("Folders.create"),
                         [{"folders": [{"name": "Work", "type": "FTask", "parentId": "root"}]}])
        self.view.new_item()
        self.assertGreaterEqual(self.view._dialog._folder_combo.findText("Work"), 0)
        self.view._dialog.reject()

        with self.type_names("Projects"):
            self.view._rename_folder(self.folder("Work"))
        wait(lambda: "Projects" in self.names())
        # Only the case changes, so its own name doesn't count as taken
        with self.type_names("PROJECTS"):
            self.view._rename_folder(self.folder("Projects"))
        wait(lambda: "PROJECTS" in self.names())

        with mock.patch.object(items_view.QMessageBox, "warning", lambda *args: NO):
            self.view._delete_folder(self.folder("Home"))
        self.assertEqual(self.server.sent("Folders.removeByType"), [])
        with mock.patch.object(items_view.QMessageBox, "warning", lambda *args: YES):
            self.view._delete_folder(self.folder("Home"))
        wait(lambda: self.names() == ["Tasks", "PROJECTS", "Ann – Tasks"])
        self.assertEqual(self.server.sent("Folders.removeByType"), [{"ids": ["t2"]}])

    def test_default_and_shared_lists_are_protected(self):
        self.open_module()
        can_change = self.view._manager.can_change_folder
        self.assertEqual([can_change(f) for f in self.view._manager.folders], [False, True, False])

    def test_server_errors_are_shown(self):
        self.open_module()
        self.server.error = "Quota exceeded"
        with warnings() as shown, self.type_names("Work"):
            self.view.new_folder()
            wait(lambda: shown)
        self.assertIn("Quota exceeded", shown[0])
        self.assertTrue(self.view._new_folder_btn.isEnabled())

    def test_note_folders_have_their_own_type(self):
        self.view = self.window._item_views["notes"]
        self.MODULE = "notes"
        self.open_module()
        with self.type_names("Ideas"):
            self.view.new_folder()
        wait(lambda: self.names() == ["Notes", "Home", "Ideas"])
        self.assertEqual(self.server.sent("Folders.create")[0]["folders"][0]["type"], "FNote")

    def test_lists_are_not_mail_folders(self):
        self.server.folders += [{"id": "m", "name": "Projects", "type": "FMail"},
                                {"id": "r", "name": "Root", "type": "FRoot"}]
        done = []
        self.window.sync_manager.sync_folders(self.account_id, lambda *args: done.append(args))
        wait(lambda: done)
        self.assertEqual({f["name"] for f in self.window.db.get_folders(self.account_id)}, {"Projects", "Root"})


def raw_note(note_id, days_ago=0, **values):
    return {"id": note_id, "folderId": "n1", "text": note_id, "color": "Yellow",
            "modifyDate": format_datetime(TODAY - days_ago * DAY), **values}


class NoteTests(ItemsTestCase):
    MODULE = "notes"

    def cards(self):
        return [self.view._cards.item(i).text() for i in range(self.view._cards.count())]

    def test_shows_and_searches_notes(self):
        self.open_module(raw_note("Old", 3), raw_note("\r\n  Shopping\r\nMilk and bread", 1, color="Blue"),
                         raw_note("x" * 80), raw_note("", 4, color="", modifyDate=""))
        self.assertEqual(self.cards(), ["x" * 59 + "…", "Shopping", "Old", "(Empty)"])
        self.view._search_edit.setText("bread MILK")
        self.assertEqual(self.cards(), ["Shopping"])
        self.assertEqual(self.status(), "1 of 4 notes")
        self.view.grab()

    def test_create_edit_and_delete(self):
        self.open_module()
        self.view.new_item()
        dialog = self.view._dialog
        with warnings() as shown:
            dialog._save()
            self.assertEqual(shown, ["Please enter some text."])
        dialog._text_edit.setPlainText("One\nTwo")
        self.save(dialog)
        wait(lambda: self.cards() == ["One"])
        self.assertEqual(self.server.sent("Notes.create"),
                         [{"notes": [{"folderId": "n1", "text": "One\nTwo", "color": "Yellow"}]}])

        dialog = self.open_dialog(self.view._items[0])
        self.assertEqual(dialog._text_edit.toPlainText(), "One\nTwo")
        dialog._color_combo.setCurrentIndex(dialog._color_combo.findData("Pink"))
        self.save(dialog)
        self.assertEqual(self.server.sent("Notes.set"), [{"notes": [{"id": "new0", "color": "Pink"}]}])

        dialog = self.open_dialog(self.view._items[0])
        with answers(YES) as asked:
            dialog.deleteRequested.emit()
            wait(lambda: self.view._dialog is None)
        self.assertEqual(asked, ["Delete “One”?"])
        wait(lambda: self.cards() == [])

    def test_line_endings_are_not_a_change(self):
        self.open_module(raw_note("One\r\nTwo"))
        self.save(self.open_dialog(self.view._items[0]))
        self.assertEqual(self.server.sent("Notes.set"), [])

    def test_changes_reported_by_the_server(self):
        self.open_module()
        self.view._refresh_timer.setInterval(10)
        self.server.items["Notes"].append(raw_note("A"))
        self.window._on_mailbox_changes(self.account_id, [{"itemType": "itTask"}, {"itemType": "itNote"}])
        wait(lambda: self.cards() == ["A"])


if __name__ == "__main__":
    unittest.main()
