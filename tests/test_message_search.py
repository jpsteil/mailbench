"""Tests for the search box above the message list. Everything stays offline."""

import unittest
from datetime import date, timedelta
from unittest import mock

from PySide6.QtCore import QEvent, QPoint, Qt
from PySide6.QtGui import QKeyEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QMessageBox, QToolButton

from mailbench.app import MessageData
from mailbench.kerio_client import SyncManager
from mailbench.message_search import (
    Facet, MessageSearch, custom_period, dump_favorites, load_favorites, period_days, tags
)
from mailbench.views import search_box
from tests.test_review_fixes import WindowTestCase, qapp, spin, tearDownModule  # noqa: F401


def mail(item_id, sender="Tracy Hill", subject="Merge", days=0, **values) -> dict:
    day = date.today() - timedelta(days=days)
    return {"item_id": item_id, "sender_name": sender, "sender_email": sender.split()[0].lower() + "@x.com",
            "subject": subject, "to_name": "Joe", "to_email": "joe@x.com", "to_count": 1,
            "date_received": f"{day:%Y%m%d}T120000-0600", "is_read": True, **values}


MAILS = [
    mail("A", is_read=False),
    mail("B", "Carl Boyd", "Letter", has_attachments=True),
    mail("C", "Carl Boyd", "Merge the letters", 1, is_flagged=True, is_read=False),
    mail("D", "Ann Lee", "From Tracy", 40, to_all="Joe\njoe@x.com\nBob Smith\nbob@y.com", to_count=2),
]


class RuleTests(unittest.TestCase):
    def find(self, *facets, text=""):
        search = MessageSearch([Facet(*facet) for facet in facets], text)
        return "".join(data["item_id"] for data in MAILS if search.matches(MessageData(data)))

    def test_fields(self):
        for facets, expected in (
            ((), "ABCD"),
            ((("from", "tracy"),), "A"),
            ((("from", "TRACY@x"),), "A"),
            ((("subject", "tracy"),), "D"),
            ((("any", "tracy"),), "AD"),
            ((("to", "bob"),), "D"),  # Not only the first recipient
            ((("from", "tracy"), ("from", "carl")), "ABC"),  # One of them
            ((("from", "tracy"), ("from", "carl"), ("subject", "merge")), "AC"),  # Both fields
            ((("any", "carl"), ("any", "merge")), "C"),
            ((("unread",),), "AC"),
            ((("unread",), ("flagged",)), "C"),
            ((("attachments",),), "B"),
            ((("date", "today"),), "AB"),
            ((("date", "yesterday"),), "C"),
            ((("date", "week"),), "ABC"),
            ((("date", "today"), ("date", "yesterday")), "ABC"),
            ((("date", custom_period(date.today() - timedelta(days=30), date.today() - timedelta(days=50))),), "D"),
        ):
            with self.subTest(facets):
                self.assertEqual(self.find(*facets), expected)
        self.assertEqual(self.find(("from", "carl"), text=" LETTERS "), "C")
        self.assertEqual(self.find(text="hill tracy"), "")  # Not across two parts

    def test_periods(self):
        today = date(2026, 1, 3)
        self.assertEqual(period_days("last_month", today), (date(2025, 12, 1), date(2025, 12, 31)))
        self.assertEqual(period_days("month", today)[0], date(2026, 1, 1))
        self.assertEqual(period_days("week", today)[0], date(2025, 12, 28))
        self.assertEqual(period_days("2026-01-01..2026-01-02", today), (date(2026, 1, 1), date(2026, 1, 2)))
        for value in ("", "x", "2026-01-01", "2026-01-01..2026-99-02", "1..2..3"):
            self.assertIsNone(period_days(value, today), value)

    def test_message_without_a_date(self):
        message = MessageData({"item_id": "X"})
        self.assertFalse(MessageSearch([Facet("date", "today")]).matches(message))
        self.assertTrue(MessageSearch(text="subject").matches(message))

    def test_tags(self):
        facets = [Facet("from", "tracy"), Facet("any", "a"), Facet("unread"), Facet("from", "carl"), Facet("any", "b"),
                  Facet("date", "week"), Facet("date", "2026-12-01..2026-12-03"), Facet("date", "2026-12-05..2026-12-05")]
        self.assertEqual([text for text, _ in tags(facets)],
                         ["From: tracy or carl", "a", "Unread", "b",
                          "Last 7 days or Dec 1, 2026 - Dec 3, 2026 or Dec 5, 2026"])

    def test_favorites(self):
        favorites = {"Mine & more": [Facet("from", "ä"), Facet("unread")]}
        self.assertEqual(load_favorites(dump_favorites(favorites)), favorites)
        for broken in ("", "{", "[]", "5", "null", '{"a": 1}', '{"a": [["from"]]}', '{"a": [["x", "y"]]}',
                       '{"a": [["date", "z"], ["from", " "]]}'):
            self.assertEqual(load_favorites(broken), {}, broken)

    def test_all_recipients_come_from_the_server(self):
        message, = SyncManager._parse_message_list([
            {"id": "1", "to": [{"name": "Joe", "address": "joe@x.com"}, {"address": "bob@y.com"}]}])
        self.assertIn("bob@y.com", MessageData(message).recipients)


class SearchBoxTests(WindowTestCase):
    def setUp(self):
        super().setUp()
        self.window.resize(1200, 700)
        self.window.show()
        self.box = self.window._search_box
        self.model = self.window._message_model
        patcher = mock.patch.object(self.window.sync_manager, "fetch_message_body")
        patcher.start()
        self.addCleanup(patcher.stop)
        self.window._append_messages(MAILS)
        self.window.activateWindow()
        self.box.edit.setFocus()
        spin(0.1)

    def shown(self):
        return "".join(self.model.get_message_at(row).item_id for row in range(self.model.rowCount()))

    def suggested(self):
        items = self.box.suggestions
        return [items.item(row).text() for row in range(items.count())] if items.isVisible() else []

    def tags(self):
        return [tag.text for tag in self.box._tags]

    def press(self, *keys):
        for key in keys:
            QTest.keyClick(self.box.edit, key)

    def type(self, text):
        QTest.keyClicks(self.box.edit, text)

    def choose(self, *path):
        """Click on something in the menu."""
        menu = self.box.create_menu()
        for name in path[:-1]:
            menu = next(action.menu() for action in menu.actions() if action.text() == name)
        next(action for action in menu.actions() if action.text() == path[-1]).trigger()

    def test_typing_and_picking(self):
        self.type("tracy")
        self.assertEqual(self.shown(), "AD")  # Already before picking
        self.assertEqual(self.suggested(), ["Search all for: tracy", "Search From for: tracy", "Search To for: tracy",
                                            "Search Subject for: tracy"])
        self.press(Qt.Key.Key_Down, Qt.Key.Key_Return)
        self.assertEqual((self.shown(), self.tags(), self.box.edit.text()), ("A", ["From: tracy"], ""))
        self.assertEqual(self.suggested(), [])
        self.assertEqual(self.window._statusbar.currentMessage(), "1 of 4 messages")
        self.type("carl")
        self.press(Qt.Key.Key_Down, Qt.Key.Key_Enter)
        self.assertEqual((self.shown(), self.tags()), ("ABC", ["From: tracy or carl"]))
        self.type("merge")
        self.press(Qt.Key.Key_Return)
        self.assertEqual((self.shown(), self.tags()), ("AC", ["From: tracy or carl", "merge"]))
        self.press(Qt.Key.Key_Backspace)
        self.assertEqual(self.shown(), "ABC")
        self.press(Qt.Key.Key_Backspace)
        self.assertEqual((self.shown(), self.tags()), ("ABCD", []))
        self.press(Qt.Key.Key_Backspace)  # Nothing left

    def test_one_change_at_a_time(self):
        self.type("tra")
        changes = []
        self.box.changed.connect(changes.append)
        self.press(Qt.Key.Key_Return)
        self.assertEqual(len(changes), 1)
        spin(0.4)
        self.assertFalse(any(button.isVisible() and button.property("opacity") for button in
                             self.box.edit.findChildren(QToolButton)))  # The one that clears the text
        self.window._clear_search()
        self.window._clear_search()
        self.assertEqual(len(changes), 2)

    def test_click_on_suggestion_and_tag(self):
        self.type("letter")
        items = self.box.suggestions
        QTest.mouseClick(items.viewport(), Qt.MouseButton.LeftButton, pos=items.visualItemRect(items.item(3)).center())
        self.assertEqual((self.shown(), self.tags()), ("BC", ["Subject: letter"]))
        self.assertTrue(self.box.edit.hasFocus())
        QTest.mouseClick(self.box._tags[0].remove_button, Qt.MouseButton.LeftButton)
        spin(0.05)
        self.assertEqual((self.shown(), self.tags()), ("ABCD", []))

    def test_down_reaches_the_messages(self):
        self.type("tracy")
        self.press(*[Qt.Key.Key_Down] * 3)
        self.assertTrue(self.box.edit.hasFocus())
        self.press(Qt.Key.Key_Up, Qt.Key.Key_Down, Qt.Key.Key_Down)
        self.assertTrue(self.window._message_list.hasFocus())
        self.assertEqual(self.suggested(), [])
        self.assertEqual(self.window._current_message_id, "A")

    def test_escape(self):
        self.choose("Unread")
        self.type("tracy")
        event = QKeyEvent(QEvent.Type.ShortcutOverride, Qt.Key.Key_Escape, Qt.KeyboardModifier.NoModifier)
        event.ignore()
        QApplication.sendEvent(self.box.edit, event)
        self.assertTrue(event.isAccepted())  # The window's Escape waits
        self.press(Qt.Key.Key_Escape)
        self.assertEqual((self.suggested(), self.shown(), self.box.edit.text()), ([], "A", "tracy"))
        self.press(Qt.Key.Key_Escape)
        self.assertEqual((self.tags(), self.shown(), self.box.edit.text()), ([], "ABCD", ""))

    def test_suggested_filters(self):
        self.type("unr")
        self.assertIn("Filter: Unread", self.suggested())
        self.press(*[Qt.Key.Key_Down] * 4, Qt.Key.Key_Return)
        self.assertEqual((self.shown(), self.tags()), ("AC", ["Unread"]))
        self.type("yest")
        self.assertIn("Date: Yesterday", self.suggested())

    def test_menu(self):
        self.choose("Unread")
        self.choose("Date", "Today")
        self.assertEqual((self.shown(), self.tags()), ("A", ["Unread", "Today"]))
        self.choose("Unread")
        self.assertEqual((self.shown(), self.tags()), ("AB", ["Today"]))
        with mock.patch.object(search_box.PeriodDialog, "exec", return_value=1), \
                mock.patch.object(search_box.PeriodDialog, "value", return_value="2020-01-01..2020-01-02"):
            self.choose("Date", "Custom Range...")
        self.assertEqual(self.tags(), ["Today or Jan 1, 2020 - Jan 2, 2020"])
        self.choose("Date", "Jan 1, 2020 - Jan 2, 2020")
        self.assertEqual(self.tags(), ["Today"])

    def test_period_dialog(self):
        dialog = search_box.PeriodDialog(self.window)
        first, last = dialog.value().split("..")
        self.assertEqual(last, date.today().isoformat())
        self.assertLess(first, last)
        dialog.deleteLater()

    def test_favorites(self):
        self.choose("Unread")
        self.type("carl")
        with mock.patch.object(search_box.QInputDialog, "getText", return_value=("Carl & co", True)):
            self.choose("Save Current Search...")
        self.window._clear_search()
        self.assertEqual(self.shown(), "ABCD")
        self.choose("★ Carl && co")
        self.assertEqual((self.shown(), self.tags()), ("C", ["Unread", "carl"]))
        saved = self.window.db.get_setting("search_favorites")
        self.assertEqual(list(search_box.SearchBox("", saved)._favorites), ["Carl & co"])
        with mock.patch.object(search_box.QInputDialog, "getText", return_value=("Carl & co", True)), \
                mock.patch.object(search_box.QMessageBox, "question", return_value=QMessageBox.StandardButton.No) as ask:
            self.choose("Date", "Today")
            self.choose("Save Current Search...")
        ask.assert_called_once()
        self.assertEqual(self.window.db.get_setting("search_favorites"), saved)
        self.choose("Remove Favorite", "Carl && co")
        self.assertEqual(self.window.db.get_setting("search_favorites"), "{}")

    def test_read_message_stays(self):
        self.choose("Unread")
        self.model.update_message("A", is_read=True)
        messages = [{**data, "is_read": data["item_id"] != "C"} for data in MAILS]
        self.model.sync_incrementally([mail("N", is_read=False), mail("O")] + messages)
        self.assertEqual(self.shown(), "NAC")
        self.model.remove_message("C")
        self.assertEqual(self.shown(), "NA")
        self.choose("Date", "Today")
        self.assertEqual(self.shown(), "N")

    def test_other_folder_starts_without_search(self):
        self.choose("Unread")
        self.type("x")
        self.window._load_messages(self.window._current_account_id, "g")
        self.assertEqual((self.tags(), self.box.edit.text(), self.model.is_filtered()), ([], "", False))

    def test_tags_wrap(self):
        line = self.box.height()
        for facet in (Facet("from", "a long name of someone"), Facet("subject", "another long text"), Facet("unread")):
            self.box.add(facet)
        self.box.add(Facet("to", "someone with a very, very long name " * 5))
        spin(0.05)
        self.assertGreater(self.box.height(), 2 * line)
        areas = [tag.geometry() for tag in self.box._tags] + [self.box.edit.geometry()]
        for i, area in enumerate(areas):
            self.assertLess(area.right(), self.box.menu_button.x() + 1)
            self.assertLess(area.bottom(), self.box.height())
            self.assertFalse(any(area.intersects(other) for other in areas[i + 1:]))
        self.window._clear_search()
        self.assertEqual(self.box.height(), line)

    def test_suggestions_are_on_top(self):
        self.type("tracy")
        spin(0.05)
        items = self.box.suggestions
        self.assertGreaterEqual(items.mapToGlobal(QPoint(0, 0)).y(), self.box.mapToGlobal(QPoint(0, self.box.height())).y())
        self.assertFalse(items.verticalScrollBar().isVisible())
        middle = items.mapTo(self.window, items.rect().center())
        self.assertIs(self.window.childAt(middle), items.viewport())
        self.window._message_list.setFocus()
        self.assertEqual(self.suggested(), [])


if __name__ == "__main__":
    unittest.main()
