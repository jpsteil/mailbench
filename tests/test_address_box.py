"""Tests for the tags of email addresses. Everything stays offline."""

import unittest

from PySide6.QtCore import QEvent, QPoint, Qt
from PySide6.QtGui import QFocusEvent, QKeyEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QLineEdit, QVBoxLayout, QWidget

from mailbench import theme
from mailbench.addresses import format_address
from mailbench.views.compose import AddressBox
from tests.test_review_fixes import destroy, qapp, spin, tearDownModule  # noqa: F401

SMITH = '"Smith, Bob" <bob@x.com>'


class AddressBoxTests(unittest.TestCase):
    def setUp(self):
        self.window = QWidget()
        self.addCleanup(destroy, self.window)
        self.window.setStyleSheet(theme.stylesheet())
        self.box, self.other = AddressBox(), QLineEdit()
        layout = QVBoxLayout(self.window)
        layout.addWidget(self.box)
        layout.addWidget(self.other)
        layout.addStretch()
        self.window.resize(600, 400)
        self.window.show()
        self.window.activateWindow()
        self.box.setFocus()
        spin(0.1)

    def tags(self):
        return [tag.text for tag in self.box._tags]

    def state(self):
        return self.tags(), self.box.edit.text()

    def type(self, text):
        QTest.keyClicks(self.box.edit, text)

    def test_set_text(self):
        self.box.setText(f"Ann Lee <ann@x.com>, {SMITH}; c@x.com, half")
        self.assertEqual(self.state(), (["Ann Lee", "Smith, Bob", "c@x.com"], "half, "))
        self.assertEqual(self.box.text(), f"Ann Lee <ann@x.com>, {SMITH}, c@x.com, half")
        self.assertEqual(self.box._tags[1].toolTip(), SMITH)
        self.box.setText("Smith, John <js@x.com>")  # Without quotes. Sending complains about the rest
        self.assertEqual(self.state(), (["John"], "Smith, "))
        self.box.clear()
        self.assertEqual((self.state(), self.box.text()), (([], ""), ""))

    def test_outlook_quotes(self):
        self.box.setText("'Ann Lee' <ann@x.com>, \"'Smith, Bob'\" <bob@x.com>, Pat O'Neil <pat@x.com>")
        self.assertEqual(self.tags(), ["Ann Lee", "Smith, Bob", "Pat O'Neil"])
        self.assertEqual(self.box.text(), f"Ann Lee <ann@x.com>, {SMITH}, Pat O'Neil <pat@x.com>")
        self.assertEqual(format_address("'Ann Lee'", "ann@x.com"), "Ann Lee <ann@x.com>")
        self.box.set_address_book([{"name": "'Zoe Lee'", "email": "zoe@x.com"}, {"name": "Abe", "email": "abe@x.com"}])
        self.assertEqual(self.box.edit._addresses, ["Abe <abe@x.com>", "Zoe Lee <zoe@x.com>"])

    def test_typing(self):
        self.type("a@x.com")
        self.assertEqual(self.state(), ([], "a@x.com"))  # Could go on
        self.type(";")
        self.assertEqual(self.state(), (["a@x.com"], ""))
        self.type("b@x.com")
        QTest.keyClick(self.box.edit, Qt.Key.Key_Return)
        self.assertEqual(self.state(), (["a@x.com", "b@x.com"], ""))
        self.type('"Smith, Bob" <bob@x.com>,')
        self.assertEqual(self.tags()[-1], "Smith, Bob")
        self.type("A@X.com,")  # Already there
        self.assertEqual(self.state(), (["a@x.com", "b@x.com", "Smith, Bob"], ""))
        self.type("nobody,")
        self.type("d@x.com")
        self.assertEqual(self.box.edit.text(), "nobody,d@x.com")
        self.other.setFocus()  # Also finishes it
        self.assertEqual(self.state(), (["a@x.com", "b@x.com", "Smith, Bob", "d@x.com"], "nobody, "))

    def test_suggestions_are_below_the_whole_box(self):
        self.assertTrue(self.box.property("active"))
        self.box.set_address_book([{"name": "Ann Lee", "email": "ann@x.com", "type": "user"}])
        self.box.setText("a@x.com, b@x.com")
        self.type("ann")
        popup = self.box.edit._completer.popup()
        self.assertTrue(popup.isVisible())
        corner = self.box.mapToGlobal(QPoint(0, self.box.height()))
        self.assertAlmostEqual(popup.mapToGlobal(QPoint(0, 0)).x(), corner.x(), delta=3)
        self.assertAlmostEqual(popup.mapToGlobal(QPoint(0, 0)).y(), corner.y(), delta=5)
        self.assertAlmostEqual(popup.width(), self.box.width(), delta=3)
        popup.hide()
        self.other.setFocus()
        self.assertFalse(self.box.property("active"))

    def test_paste(self):
        QApplication.clipboard().setText("a@x.com, Ann <ann@x.com>; bo")
        self.box.edit.paste()
        self.assertEqual(self.state(), (["a@x.com", "Ann"], "bo"))
        self.type("b@x.com,")
        self.assertEqual(self.tags()[-1], "bob@x.com")

    def test_leaving_for_a_menu_or_window_changes_nothing(self):
        self.type("a@x.co")
        for reason in (Qt.FocusReason.PopupFocusReason, Qt.FocusReason.ActiveWindowFocusReason):
            QApplication.sendEvent(self.box.edit, QFocusEvent(QEvent.Type.FocusOut, reason))
            self.assertEqual(self.state(), ([], "a@x.co"))

    def test_removing(self):
        self.box.setText("a@x.com, b@x.com, c@x.com")
        QTest.mouseClick(self.box._tags[0].remove_button, Qt.MouseButton.LeftButton)
        self.assertEqual(self.box.text(), "b@x.com, c@x.com")
        self.assertTrue(self.box.edit.hasFocus())
        self.type("x")
        QTest.keyClick(self.box.edit, Qt.Key.Key_Backspace)
        repeated = QKeyEvent(QEvent.Type.KeyPress, Qt.Key.Key_Backspace, Qt.KeyboardModifier.NoModifier, "\b", True)
        QApplication.sendEvent(self.box.edit, repeated)  # Still held down
        self.assertEqual(self.box.text(), "b@x.com, c@x.com")
        QTest.keyClick(self.box.edit, Qt.Key.Key_Backspace)
        self.assertEqual(self.box.text(), "b@x.com")
        QTest.keyClick(self.box.edit, Qt.Key.Key_Backspace)
        QTest.keyClick(self.box.edit, Qt.Key.Key_Backspace)
        self.assertEqual(self.box.text(), "")

    def test_editing(self):
        self.box.setText(f"a@x.com, {SMITH}")
        self.type("c@x.com")
        QTest.mouseDClick(self.box._tags[1], Qt.MouseButton.LeftButton)
        self.assertEqual(self.state(), (["a@x.com", "c@x.com"], SMITH))
        self.assertTrue(self.box.edit.hasFocus())
        self.other.setFocus()
        self.assertEqual(self.tags(), ["a@x.com", "c@x.com", "Smith, Bob"])

    def test_menu(self):
        self.box.setText(f"a@x.com, {SMITH}")
        actions = {action.text(): action for action in self.box.create_menu(SMITH).actions()}
        actions["Copy Address"].trigger()
        self.assertEqual(QApplication.clipboard().text(), SMITH)
        actions["Remove"].trigger()
        self.assertEqual(self.box.text(), "a@x.com")

    def test_many_addresses_scroll(self):
        line = self.box.height()
        self.other.setFocus()
        self.box.setText(", ".join(f"Person Number {i} <p{i}@x.com>" for i in range(60)))
        spin(0.05)
        self.assertEqual(self.box.height(), 4 * line)
        self.assertEqual(self.box._scroll_bar.value(), 0)
        self.box.setFocus()
        spin(0.05)
        self.assertTrue(self.box.rect().contains(self.box.edit.geometry()))
        for tag in self.box._tags:
            self.assertLess(tag.geometry().right(), self.box._scroll_bar.x() + 1)
        self.box.setText("a@x.com")
        self.assertEqual(self.box.height(), line)
        self.assertFalse(self.box._scroll_bar.isVisible())


if __name__ == "__main__":
    unittest.main()
