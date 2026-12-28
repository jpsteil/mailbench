"""Offline tests of the message list, the header above an email, and folded quotes."""

from datetime import date, timedelta
import threading
from unittest import mock
import unittest

from tests.test_review_fixes import WindowTestCase, qapp, spin, tearDownModule, wait  # noqa: F401 (sets up Qt first)
from PySide6.QtCore import QEvent, QPoint, Qt
from PySide6.QtGui import QColor
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QFrame, QLabel, QMenu, QWidget

from mailbench import app as app_module
from mailbench import theme
from mailbench.app import MessageListModel, day_heading, display_html
from mailbench.dialogs.dialogs import SettingsDialog
from mailbench.kerio_client import KerioError, SyncManager
from mailbench.message_search import MessageSearch
from mailbench.quoted_text import fold_quotes, text_to_html
from mailbench.views.contact_detail import MultiValueEditor
from mailbench.views.widgets import COUNT_ROLE, ICON_ROLE

TODAY = date.today()


def raw_message(item_id, days_ago=0, **values):
    day = TODAY - timedelta(days=days_ago)
    return {"item_id": item_id, "sender_name": f"{item_id} Sender", "sender_email": f"{item_id}@x.com",
            "subject": f"About {item_id}", "date_received": f"{day:%Y%m%d}T091500", **values}


class QuoteTests(unittest.TestCase):
    def assert_folds(self, source, visible, hidden, **kwargs):
        result = fold_quotes(source, **kwargs)
        before, _, rest = result.partition("<details")
        self.assertTrue(rest, "Not folded: " + result)
        inside, _, after = rest.partition("</details>")
        self.assertIn(visible, before)
        self.assertNotIn(hidden, before)
        self.assertIn(hidden, inside)
        self.assertNotIn(hidden, after)
        # Nothing may get lost
        plain = result.replace(result[len(before):result.index("</summary>") + 10], "").replace("</details>", "")
        self.assertEqual(plain, source)

    def test_folds_quotes_of_common_programs(self):
        self.assert_folds('<div>Yes</div><div class="gmail_quote"><div>On Monday Ann wrote:</div>'
                          '<blockquote class="gmail_quote">Old</blockquote></div>', "Yes", "Old")
        self.assert_folds('<html><body>Yes<br><blockquote type="cite"><p>Old</blockquote></body></html>', "Yes", "Old")
        # Outlook puts just the headers in the marked element, two levels deep
        self.assert_folds(
            "<html><head><title>x</title></head><body><!--[if mso]><table><tr><td>a<![endif]-->"
            '<div class="WordSection1"><p>Yes</p><div><div style="border:none;border-top:solid #E1E1E1 1.0pt;'
            'padding:3.0pt 0in 0in 0in"><p><b>From:</b> Ann</p></div></div><p>Old</p></div></body></html>', "Yes", "Old")
        self.assert_folds('<div>Yes</div><div id="appendonsend"></div><hr><div id="divRplyFwdMsg">From: Ann</div>'
                          "<div>Old</div>", "Yes", "Old")
        # What Mailbench itself sends
        self.assert_folds('<p>Yes</p><p>On Monday, Ann wrote:</p><table>\n<tr>\n<td style="background-color: #ccc; '
                          'width: 3px;"></td>\n<td>Old</td>\n</tr>\n</table>', "Yes", "Old")

    def test_leaves_other_emails_alone(self):
        quote = '<blockquote type="cite">Old</blockquote>'
        for source, subject in (
            ("<p>Just text</p>", ""),
            (quote, ""),  # Nothing above it
            (f"<title>Hello</title>{quote}", ""),
            (f"<p>Hi</p>{quote}<p>My answer</p>", ""),
            (f"<p>Look</p>{quote}", "FW: News"),
            ('<p>Look</p><div class="gmail_quote">---------- Forwarded message ---------<br>News</div>', ""),
            ("<p>Unclosed <b><div></i></p></table>", ""),
        ):
            self.assertEqual(fold_quotes(source, subject), source)

    def test_folds_text(self):
        result = text_to_html("Yes <b>\n\nOn Monday, Ann wrote:\n> Old\n>\n> Older\n")
        self.assertTrue(result.startswith("Yes &lt;b&gt;<br><br><details"), result)
        self.assertIn("On Monday", result.partition("<details")[2])
        for text in ("Yes\n> Old\nMy answer", "> Old", "No quotes"):
            self.assertNotIn("<details", text_to_html(text))

    def test_display_blocks_images_in_folded_quotes(self):
        body = '<p>Yes</p><blockquote type="cite">Old<img src="https://x.com/a.png"></blockquote>'
        shown, blocked = display_html(body, "", allow_images=False)
        self.assertTrue(blocked)
        self.assertNotIn("x.com", shown)
        self.assertIn("<details", shown)
        self.assertFalse(display_html(body, "", allow_images=True)[1])


class HeaderTests(unittest.TestCase):
    def test_initials(self):
        self.assertEqual([theme.initials(name) for name in
                          ("Ann Lee", "Lee, Ann", "ann@x.com", '"Ann" (Sales)', "", "🎉 Party")],
                         ["AL", "AL", "A", "AS", "", "P"])

    def test_day_headings(self):
        today = date(2026, 3, 10)
        days = [date(2026, 3, 11), today, date(2026, 3, 9), date(2026, 3, 4), date(2026, 3, 3), date(2025, 3, 3), None]
        self.assertEqual([day_heading(day, today) for day in days],
                         ["Today", "Today", "Yesterday", "Last 7 days", "March", "March 2025", ""])


class MailViewTests(WindowTestCase):
    def setUp(self):
        super().setUp()
        self.window.resize(1200, 700)
        self.window.show()
        self.model = self.window._message_model
        self.list = self.window._message_list
        self.model.add_messages([raw_message("A"), raw_message("B"), raw_message("C", 1), raw_message("D", 400)])
        self.window._messages_by_id = {m: raw_message(m) for m in "ABCD"}
        patcher = mock.patch.object(self.window.sync_manager, "fetch_message_body")
        self.fetch = patcher.start()
        self.addCleanup(patcher.stop)
        spin(0.1)

    def headings(self):
        return [self.model.index(row).data(MessageListModel.HEADING_ROLE) for row in range(self.model.rowCount())]

    def heights(self):
        return [self.list.visualRect(self.model.index(row)).height() for row in range(self.model.rowCount())]

    def test_headings_follow_changes(self):
        old = date.today() - timedelta(days=400)
        self.assertEqual(self.headings(), ["Today", "", "Yesterday", f"{old:%B %Y}"])
        first, plain = self.heights()[:2]
        self.assertGreater(first, plain)
        self.model.sync_incrementally([raw_message(m, d) for m, d in (("N", 0), ("A", 0), ("B", 0), ("C", 1), ("D", 400))])
        spin(0.05)
        self.assertEqual(self.headings()[:3], ["Today", "", ""])
        self.assertEqual(self.heights()[:3], [first, plain, plain])
        self.model.set_search(MessageSearch(text="about c"))
        self.assertEqual(self.headings(), ["Yesterday"])

    def test_heading_is_not_part_of_the_message(self):
        rect = self.list.visualRect(self.model.index(2))
        self.assertFalse(self.list.indexAt(rect.topLeft() + QPoint(30, 3)).isValid())
        QTest.mouseClick(self.list.viewport(), Qt.MouseButton.LeftButton, pos=rect.topLeft() + QPoint(30, 3))
        self.fetch.assert_not_called()
        QTest.mouseClick(self.list.viewport(), Qt.MouseButton.LeftButton, pos=rect.bottomLeft() + QPoint(80, -20))
        self.assertEqual(self.fetch.call_args.args[1], "C")

    def test_unread_messages_are_marked(self):
        def colors(row):  # In front of the circle, and behind the text
            area = self.window._message_delegate.message_rect(self.list.visualRect(self.model.index(row)), self.model.index(row))
            image = self.list.viewport().grab().toImage()
            scale = image.devicePixelRatio()
            return [image.pixelColor(int(x * scale), int(area.center().y() * scale)).name()
                    for x in (area.left() + 8, area.right() - 9)]

        self.model.update_message("A", is_read=False)
        self.model.update_message("B", is_read=True)
        spin(0.05)
        self.assertEqual(colors(0), [theme.ACCENT_TEXT, theme.MARKED])
        self.assertEqual(colors(1), [theme.SURFACE, theme.SURFACE])
        self.model.update_message("A", is_read=True)
        spin(0.05)
        self.assertEqual(colors(0), [theme.SURFACE, theme.SURFACE])

    def test_flag_click(self):
        with mock.patch.object(self.window.sync_manager, "set_flag") as set_flag:
            for row in (0, 1):  # With and without a heading
                delegate = self.window._message_delegate
                index = self.model.index(row)
                spot = delegate._flag_rect(delegate.message_rect(self.list.visualRect(index), index)).center()
                QTest.mouseClick(self.list.viewport(), Qt.MouseButton.LeftButton, pos=spot)
                self.assertEqual(set_flag.call_args.args[1:], ("AB"[row], True))
            rect = self.list.visualRect(self.model.index(3))
            QTest.mouseClick(self.list.viewport(), Qt.MouseButton.LeftButton, pos=rect.center())
            self.assertEqual(set_flag.call_count, 2)

    def test_header_shows_the_message(self):
        header = self.window._preview_header
        self.assertTrue(header.isHidden())
        self.assertFalse(self.window._delete_action.isEnabled())
        self.window._on_message_clicked(self.model.index(0))
        self.assertFalse(header.isHidden())
        self.assertEqual((header.subject.text(), header.sender.text(), header.address.text()),
                         ("About A", "A Sender", "A@x.com"))
        self.assertIn("9:15 AM", header.date.text())
        self.window._on_body_fetched("A", True, {"item_id": "A", "body": "Hi", "to": "me@x.com, b@x.com", "cc": ""})
        self.assertFalse(header.recipients.isHidden())
        self.assertEqual(header.recipients.label.text(), "To: me@x.com, b@x.com")
        self.window._load_messages(self.window._current_account_id, "other")
        self.assertTrue(header.isHidden())

    def test_header_has_room_for_a_long_subject(self):
        header = self.window._preview_header
        self.model.add_messages([raw_message("L", 500, subject="A long subject " * 15)])
        self.window._on_message_clicked(self.model.index(4))
        self.window._on_body_fetched("L", True, {"item_id": "L", "body": "Hi", "to": "me@x.com, " * 9, "cc": "b@x.com"})
        spin(0.1)
        for label in (header.subject, header.recipients.label):
            self.assertGreaterEqual(label.height(), label.heightForWidth(label.width()))
        self.assertGreaterEqual(header.recipients.height(), header.recipients.label.height())
        self.assertGreater(self.window._preview_body.height(), 200)

    def test_many_recipients_scroll(self):
        header = self.window._preview_header
        self.window._on_message_clicked(self.model.index(0))
        self.window._on_body_fetched("A", True, {"item_id": "A", "body": "Hi", "cc": "",
                                                 "to": ", ".join(f"person{i}@x.com" for i in range(300))})
        spin(0.1)
        self.assertLess(header.recipients.height(), 200)
        self.assertGreater(header.recipients.verticalScrollBar().maximum(), 0)
        self.assertGreater(self.window._preview_body.height(), 200)

    def show_attachments(self, count):
        self.window._on_message_clicked(self.model.index(0))
        self.window._on_body_fetched("A", True, {
            "item_id": "A", "body": "Hi", "to": "me@x.com", "cc": "",
            "attachments": [{"name": f"Future Price Analysis - Warehouse {i}.xlsx", "size": 48000} for i in range(count)]})
        spin(0.1)
        return self.window._preview_header.attachments.grid

    def test_many_attachments_stay_readable(self):
        grid = self.show_attachments(34)
        cards = grid.widget().findChildren(QFrame, "attachCard")
        self.assertEqual(len(cards), 34)
        self.assertEqual(self.window._preview_header.attachments.count.text(), "34 attachments")
        for card in cards:
            self.assertGreaterEqual(card.width(), card.minimumSizeHint().width())
            self.assertGreaterEqual(card.height(), card.sizeHint().height())
            self.assertLessEqual(card.geometry().right(), grid.viewport().width())
        self.assertEqual(len({card.pos().toTuple() for card in cards}), 34)
        self.assertGreater(grid.verticalScrollBar().maximum(), 0)
        self.assertGreater(self.window._preview_body.height(), 200)

    def test_attachments_are_replaced(self):
        self.show_attachments(34)
        grid = self.show_attachments(1)
        # The old ones are hidden until Qt deletes them
        self.assertEqual(sum(not card.isHidden() for card in grid.widget().findChildren(QFrame, "attachCard")), 1)
        self.assertEqual(grid.verticalScrollBar().maximum(), 0)
        self.assertTrue(self.window._preview_header.attachments.count.isHidden())
        self.assertTrue(self.show_attachments(0).parent().isHidden())

    def test_click_opens_attachment(self):
        grid = self.show_attachments(3)
        card = grid.widget().findChildren(QFrame, "attachCard")[1]
        left = Qt.MouseButton.LeftButton
        with mock.patch.object(self.window, "_open_attachment_direct") as open_file:
            QTest.mouseClick(card, left)
            self.assertEqual(open_file.call_count, 1)
            self.assertEqual(open_file.call_args.args[0]["name"], "Future Price Analysis - Warehouse 1.xlsx")
            QTest.mouseClick(card.findChildren(QLabel)[1], left)  # On its name
            self.assertEqual(open_file.call_count, 2)
            QTest.mouseClick(card, Qt.MouseButton.RightButton)
            QTest.mousePress(card, left)
            QTest.mouseRelease(card, left, pos=QPoint(-20, -20))
            self.assertEqual(open_file.call_count, 2)
            # What a real double-click sends
            QTest.mouseClick(card, left)
            QTest.mouseDClick(card, left)
            QTest.mouseRelease(card, left)
            self.assertEqual(open_file.call_count, 3)

    def test_message_window_shows_attachments(self):
        attachments = [{"name": f"Report {i}.pdf", "size": 48000, "url": f"/file/{i}"} for i in range(34)]
        account_id = self.window._current_account_id
        window = app_module.MessageWindow(self.window, raw_message("A"), {"body": "Hi", "attachments": attachments},
                                          account_id=account_id)
        self.window._message_windows.append(window)
        window.show()
        spin(0.1)
        self.assertEqual(window._header.attachments.count.text(), "34 attachments")
        self.assertGreater(window.body_text.height(), 150)
        self.window._current_account_id = None  # The window keeps using its own account
        actions = window._header.attachments.grid.widget().findChildren(QFrame, "attachCard")[3].findChild(QMenu).actions()
        session = mock.Mock()
        session.config.server = "server"
        with mock.patch.object(self.window.kerio_pool, "get_session", return_value=session) as get_session, \
                mock.patch.object(self.window, "_open_attachment") as open_file, \
                mock.patch.object(self.window, "_save_attachment") as save_file, \
                mock.patch.object(app_module.QFileDialog, "getSaveFileName", return_value=("/x/y.pdf", "")):
            for action in actions:
                action.trigger()
        get_session.assert_called_with(account_id)
        open_file.assert_called_once_with("https://server/file/3", "Report 3.pdf", session)
        save_file.assert_called_once_with("https://server/file/3", "/x/y.pdf", session)

    def test_message_window_shows_the_same_images(self):
        def shown_in_window(row):
            with mock.patch.object(app_module, "display_html", return_value=("Hi", False)) as display:
                self.window._on_message_double_clicked(self.model.index(row))
                if not display.called:
                    self.fetch.call_args.kwargs["callback"](True, body("ABCD"[row]), None)
            return display.call_args.args[2]

        def body(item_id):
            return {"item_id": item_id, "body": '<img src="https://x.com/a.png">', "body_type": "html", "to": "", "cc": ""}

        self.window._on_message_clicked(self.model.index(0))
        self.window._on_body_fetched("A", True, body("A"))
        self.assertFalse(shown_in_window(0))
        self.window._load_images_once()
        self.assertTrue(shown_in_window(0))
        self.assertFalse(shown_in_window(1))  # Loaded for the first message only
        with mock.patch.object(self.window.blocklist_manager, "is_trusted_sender", lambda email: email == "B@x.com"):
            self.assertTrue(shown_in_window(1))
            self.assertFalse(shown_in_window(2))

    def open_with_image(self):
        full_data = {"body": '<p>Hi</p><img src="https://x.invalid/a.png">', "body_type": "html", "to": "me@x.com"}
        window = app_module.MessageWindow(self.window, raw_message("A"), full_data,
                                          account_id=self.window._current_account_id)
        self.window._message_windows.append(window)
        window.show()
        return window

    def test_message_window_can_load_images(self):
        window = self.open_with_image()
        banner = window._images_banner
        self.assertFalse(banner.isHidden())
        with mock.patch.object(window, "_show_compose") as show:
            for action in (window._reply, window._reply_all, window._forward):
                action()
                self.assertFalse([*show.call_args.kwargs.values()][0]["allow_remote_images"])
            with mock.patch.object(window.body_text, "setHtml") as set_html, \
                    mock.patch.object(self.window.blocklist_manager, "add_trusted_sender") as trust:
                QTest.mouseClick(banner.load_button, Qt.MouseButton.LeftButton)
            self.assertIn("https://x.invalid/a.png", set_html.call_args.args[0])
            trust.assert_not_called()
            self.assertTrue(banner.isHidden())
            for action in (window._reply, window._reply_all, window._forward):
                action()
                self.assertTrue([*show.call_args.kwargs.values()][0]["allow_remote_images"])

    def test_message_window_can_trust_the_sender(self):
        window = self.open_with_image()
        self.assertIn("A@x.com", window._images_banner.trust_button.text())
        with mock.patch.object(self.window.blocklist_manager, "add_trusted_sender") as trust:
            QTest.mouseClick(window._images_banner.trust_button, Qt.MouseButton.LeftButton)
        trust.assert_called_once_with("A@x.com")
        self.assertTrue(window._images_banner.isHidden())
        window._reply()
        self.assertTrue(window._compose_widget._allow_remote_images)

    def test_compose_wraps_attachments(self):
        widget = self.compose(attachments=[{"name": f"Report {i}.pdf", "content": b"x"} for i in range(34)])
        widget.resize(800, 700)
        widget.show()
        widget._update_attachments_display()
        spin(0.1)
        grid = widget._attachments_area.grid
        self.assertGreater(widget.body_edit.height(), 150)
        self.assertLess(grid.height(), 250)
        bar = grid.verticalScrollBar()
        bar.setValue(bar.maximum() // 2)
        position = bar.value()
        self.assertGreater(position, 0)
        widget._remove_attachment(10)
        self.assertEqual(widget._attachments_area.count.text(), "33 attachments")
        self.assertNotIn("Report 10.pdf", [att["name"] for att in widget._attachments])
        self.assertEqual(bar.value(), position)
        for _ in range(33):
            widget._remove_attachment(0)
        self.assertTrue(widget._attachments_area.isHidden())

    def forward_files(self, download, in_window=False):
        """Forward an email with three files. download(url, name) stands in for the server."""
        files = [{"name": f"Report {i}.pdf", "size": 2048, "url": f"/file/{i}"} for i in range(3)]
        full_data = {"item_id": "A", "body": "Hi", "to": "me@x.com", "cc": "", "attachments": files}
        session = mock.Mock()
        session.download_attachment.side_effect = download
        patcher = mock.patch.object(self.window.kerio_pool, "get_session", return_value=session)
        patcher.start()
        self.addCleanup(patcher.stop)
        if in_window:
            window = app_module.MessageWindow(self.window, raw_message("A"), full_data,
                                              account_id=self.window._current_account_id)
            self.window._message_windows.append(window)
            window.show()
        else:
            window = self.window
            window._on_message_clicked(self.model.index(0))
            window._on_body_fetched("A", True, full_data)
        window._forward()
        widget = window._compose_widget
        wait(lambda: widget.body_edit._ready)
        widget.to_edit.setText("b@x.com")
        return widget

    def test_forward_brings_the_attachments(self):
        for in_window in (False, True):
            with self.subTest(in_window=in_window), \
                    mock.patch.object(self.window.sync_manager, "send_message") as send:
                widget = self.forward_files(lambda url, name: f"content of {url}".encode(), in_window)
                wait(lambda: all(att["content"] for att in widget._attachments))
                self.assertEqual(widget._attachments_area.count.text(), "3 attachments")
                widget._send()
                self.assertEqual([(att["name"], att["content"]) for att in send.call_args.kwargs["attachments"]],
                                 [(f"Report {i}.pdf", f"content of /file/{i}".encode()) for i in range(3)])
                widget._closing = True  # Don't ask about it afterwards

    def test_forward_is_not_sent_without_its_attachments(self):
        ready = threading.Event()
        self.addCleanup(ready.set)
        broken = {"/file/1"}

        def download(url, name):
            ready.wait(5)
            if url in broken:
                raise OSError("no connection")
            return b"x"

        widget = self.forward_files(download)
        with mock.patch.object(self.window.sync_manager, "send_message") as send, \
                mock.patch.object(app_module.QMessageBox, "warning") as warning:
            widget._send()
            self.assertIn("still being downloaded", warning.call_args.args[2])
            ready.set()
            wait(lambda: widget._attachments[2]["content"])
            spin(0.1)
            widget._send()
            self.assertIn("Report 1.pdf: no connection", warning.call_args.args[2])
            send.assert_not_called()
            broken.clear()
            cards = [c for c in widget._attachments_area.grid.widget().findChildren(QFrame, "attachCard") if not c.isHidden()]
            cards[1].findChild(QMenu).actions()[0].trigger()  # Try Again
            wait(lambda: widget._attachments[1]["content"])
            widget._send()
            self.assertEqual(len(send.call_args.kwargs["attachments"]), 3)
        widget._closing = True

    def test_closing_while_attachments_download(self):
        ready = threading.Event()
        self.addCleanup(ready.set)
        widget = self.forward_files(lambda url, name: ready.wait(5) and b"x")
        widget._closing = True
        self.window._on_compose_done()
        QApplication.sendPostedEvents(None, QEvent.Type.DeferredDelete)
        ready.set()
        spin(0.3)
        self.assertIsNone(self.window._compose_widget)

    def test_only_images_in_the_body_are_hidden_from_the_attachments(self):
        session = mock.Mock()
        session.config.server = "server"
        session.call.return_value = {"result": [{
            "displayableParts": [{"contentType": "ctTextHtml", "content": '<img src="cid:logo">'}],
            "attachments": [{"name": "logo.png", "contentId": "logo", "url": "/logo"},
                            {"name": "SOP.pdf", "contentId": "f_123", "url": "/sop"},
                            {"name": "plain.pdf", "url": "/plain"}]}]}
        manager = SyncManager(mock.Mock(**{"get_session.return_value": session}), mock.Mock())
        self.addCleanup(manager.shutdown)
        results = []
        manager.fetch_message_body(1, "A", callback=lambda *args: results.append(args))
        wait(lambda: results)
        self.assertTrue(results[0][0], results)
        self.assertEqual([att["name"] for att in results[0][1]["attachments"]], ["SOP.pdf", "plain.pdf"])
        self.assertIn("https://server/logo", results[0][1]["body"])

    def address_field(self):
        """Get a To field with suggestions, and a function that types into it like a keyboard."""
        self.window._show_compose()
        widget = self.window._compose_widget
        widget.set_address_book([{"name": name, "email": email, "type": "user"} for name, email in
                                 (("Ann Lee", "ann@x.com"), ("Ann Moe", "moe@x.com"), ("Smith, Bob", "bob@x.com"))])
        self.window.activateWindow()
        field = widget.to_edit.edit
        field.setFocus()
        spin(0.2)
        popup = field._completer.popup()

        def press(*keys):
            for key in keys:
                # An open popup gets the keys instead
                QTest.keyClick(popup if popup.isVisible() else field, key)

        return widget.to_edit, popup, press

    def test_enter_takes_the_top_address(self):
        field, popup, press = self.address_field()
        enter, down = Qt.Key.Key_Return, Qt.Key.Key_Down
        press(*"ann")
        self.assertTrue(popup.isVisible())
        self.assertEqual(popup.currentIndex().data(), "Ann Lee <ann@x.com>")
        press(enter)
        self.assertEqual(field.text(), "Ann Lee <ann@x.com>")
        self.assertFalse(popup.isVisible())
        press(*"bob", enter)
        self.assertEqual(field.text(), 'Ann Lee <ann@x.com>, "Smith, Bob" <bob@x.com>')
        press(*"ann", down, enter)
        self.assertTrue(field.text().endswith(", Ann Moe <moe@x.com>"), field.text())
        press(*"new@y.com", enter)  # Not in the address book
        self.assertTrue(field.text().endswith(", new@y.com"), field.text())
        before = field.text()
        press(enter)  # Nothing to finish
        self.assertEqual(field.text(), before)

        with mock.patch.object(self.window.sync_manager, "send_message") as send:
            wait(lambda: self.window._compose_widget.body_edit._ready)
            self.window._compose_widget._send()
        self.assertEqual(send.call_args.kwargs["to"], ["Ann Lee <ann@x.com>", '"Smith, Bob" <bob@x.com>',
                                                       "Ann Moe <moe@x.com>", "new@y.com"])
        self.window._compose_widget._closing = True

    def test_tab_takes_the_top_address(self):
        field, popup, press = self.address_field()
        cc = self.window._compose_widget.cc_edit.edit
        tab = Qt.Key.Key_Tab
        press(*"ann", tab)
        self.assertEqual(field.text(), "Ann Lee <ann@x.com>")
        self.assertFalse(popup.isVisible())
        self.assertIs(QApplication.focusWidget(), field.edit)
        press(*"ann", Qt.Key.Key_Down, tab)
        self.assertEqual(field.text(), "Ann Lee <ann@x.com>, Ann Moe <moe@x.com>")
        press(tab)  # Nothing to take, so on to the next field
        self.assertIs(QApplication.focusWidget(), cc)
        # Shift+Tab goes back and keeps what was typed
        for key in "ann":
            QTest.keyClick(cc._completer.popup() if cc._completer.popup().isVisible() else cc, key)
        self.assertTrue(cc._completer.popup().isVisible())
        QTest.keyClick(cc._completer.popup(), Qt.Key.Key_Backtab, Qt.KeyboardModifier.ShiftModifier)
        self.assertEqual(cc.text(), "ann")
        self.assertIs(QApplication.focusWidget(), field.edit)
        self.window._compose_widget._closing = True

    def test_other_ways_to_enter_addresses(self):
        field, popup, press = self.address_field()
        press(*"ann")
        QTest.mouseClick(popup.viewport(), Qt.MouseButton.LeftButton,
                         pos=popup.visualRect(popup.model().index(1, 0)).center())
        self.assertEqual(field.text(), "Ann Moe <moe@x.com>")
        # In front of a text that isn't an address
        field.setText("a@y.com, someone")
        field.edit.setCursorPosition(0)
        press(*"bob,")
        self.assertEqual(field.text(), "a@y.com, bob, someone")
        field.edit.setCursorPosition(3)
        press(Qt.Key.Key_Backspace, "b", Qt.Key.Key_Return)
        self.assertEqual(field.text(), 'a@y.com, "Smith, Bob" <bob@x.com>, someone')
        # Escape keeps what was typed, and then Tab leaves the field
        field.clear()
        press(*"ann", Qt.Key.Key_Escape)
        self.assertFalse(popup.isVisible())
        press(Qt.Key.Key_Tab)
        self.assertEqual(field.text(), "ann")
        self.assertIs(QApplication.focusWidget(), self.window._compose_widget.cc_edit.edit)
        press(*"zzz")
        self.assertFalse(popup.isVisible())
        self.window._compose_widget._closing = True

    def test_addresses_are_suggested_once(self):
        field, popup, press = self.address_field()
        field.set_address_book([
            {"name": "Derick K", "email": "Derick@x.com", "type": "contact"},
            {"name": "Derick Kling", "email": "derick@x.com", "type": "user"},
            {"name": "", "email": "kling@x.com", "type": "user"},
            {"name": "Eve Kling", "email": "kling@x.com ", "type": "recent"},
            {"name": "No Kling", "email": "", "type": "contact"},
        ])
        press(*"kling")
        model = popup.model()
        self.assertEqual([model.index(row, 0).data() for row in range(model.rowCount())],
                         ["Eve Kling <kling@x.com>", "Derick Kling <derick@x.com>"])
        self.window._compose_widget._closing = True

    def test_company_addresses_are_suggested(self):
        def contact(name, *addresses):
            return {"commonName": name, "emailAddresses": [{"address": address} for address in addresses]}

        def call(method, params=None):
            if method == "Folders.getPublic":
                return {"list": [{"id": "r", "name": "Resources", "type": "FContact", "subType": "FSubGalResources"},
                                 {"id": "g", "name": "Contacts", "type": "FContact", "subType": "FSubGalContacts"}]}
            if method == "Contacts.get":
                self.assertEqual(params["folderIds"], ["g"])
                return {"list": [contact("techstaff", "techstaff@x.com"), contact("Sales", "sales@x.com", "deals@x.com"),
                                 contact("No address")]}
            return {}

        account_id = self.window._current_account_id
        session = mock.Mock(call=call)
        session.config.email = "me@x.com"
        self.window.kerio_pool._sessions[account_id] = session
        self.window._load_address_book(account_id)
        wait(lambda: self.window._address_book)
        field, popup, press = self.address_field()
        self.window._compose_widget.set_address_book(self.window._address_book)
        press(*"techst", Qt.Key.Key_Return)
        self.assertEqual(field.text(), "techstaff <techstaff@x.com>")
        self.assertEqual([entry["email"] for entry in self.window._address_book],
                         ["techstaff@x.com", "sales@x.com", "deals@x.com"])
        self.window._compose_widget._closing = True

    def test_other_addresses_load_without_company_ones(self):
        def call(method, params=None):
            if method == "Folders.getPublic":
                raise KerioError("Method not found")
            if method == "Folders.get":
                return {"list": [{"id": "c", "name": "Contacts", "type": "FContact"}]}
            if method == "Contacts.get":
                return {"list": [{"commonName": "Ann", "emailAddresses": [{"address": "ann@x.com"}]}]}
            return {}

        account_id = self.window._current_account_id
        session = mock.Mock(call=call)
        session.config.email = "me@x.com"
        self.window.kerio_pool._sessions[account_id] = session
        with self.assertLogs("mailbench.app", "WARNING") as logs:
            self.window._load_address_book(account_id)
            wait(lambda: self.window._address_book and logs.output)
        self.assertEqual([entry["email"] for entry in self.window._address_book], ["ann@x.com"])

    def test_suggestions_close_with_the_window(self):
        field, popup, press = self.address_field()
        press(*"ann")
        self.assertTrue(popup.isVisible())
        width = self.window.width()
        self.window.resize(width + 20, self.window.height())  # Wide fonts can prevent a smaller size
        self.assertNotEqual(self.window.width(), width)
        spin(0.1)
        self.assertFalse(popup.isVisible())

        field.clear()
        press(*"ann")
        self.assertTrue(popup.isVisible())
        other = QWidget()
        self.addCleanup(other.deleteLater)
        other.show()
        other.activateWindow()
        wait(lambda: not popup.isVisible())
        self.window._compose_widget._closing = True

    def test_shift_tab_leaves_the_body(self):
        self.window._show_compose()
        widget = self.window._compose_widget
        wait(lambda: widget.body_edit._ready)
        widget._attachments = [{"name": "a.pdf", "content": b"x"}]
        widget._update_attachments_display()
        self.window.activateWindow()
        widget.body_edit.setFocus()
        spin(0.3)
        body = widget.body_edit.focusProxy() or widget.body_edit
        QTest.keyClick(body, Qt.Key.Key_Tab)  # Still types a tab
        spin(0.2)
        self.assertIn("\t", widget.body_edit._run_js_sync('document.getElementById("editor").textContent'))
        for field in (widget.subject_edit, widget.cc_edit.edit, widget.to_edit.edit):
            QTest.keyClick(QApplication.focusWidget(), Qt.Key.Key_Backtab, Qt.KeyboardModifier.ShiftModifier)
            spin(0.1)
            self.assertIs(QApplication.focusWidget(), field)

    def test_contact_fields_report_typing(self):
        editor = MultiValueEditor("email")
        self.addCleanup(editor.deleteLater)
        editor.set_edit_mode(True)
        changes = []
        editor.valueChanged.connect(lambda: changes.append(True))
        editor._widgets[0][0].setText("a@x.com")
        self.assertEqual(len(changes), 1)

    def test_mail_shortcuts_are_off_in_contacts(self):
        self.list.selectAll()
        self.window._on_module_selected("contacts")
        with mock.patch.object(self.window.sync_manager, "delete_message") as delete:
            QTest.keyClick(self.window, Qt.Key.Key_Delete)
            delete.assert_not_called()

    def test_module_icons_make_room(self):
        window, switcher = self.window, self.window._module_switcher
        strip = window.centralWidget().layout()
        window.resize(1300, 700)
        spin(0.1)
        for module in ("mail", "calendar", "contacts", "tasks", "notes", "mail"):
            switcher._buttons[module].click()
            spin(0.05)
            layout = window._side_layouts[module]
            self.assertEqual(layout.indexOf(switcher), layout.count() - 1, module)
            self.assertTrue(switcher.isVisible())
            side = layout.parentWidget()
            for button in switcher._buttons.values():
                area = button.rect().translated(button.mapTo(side, QPoint()))
                self.assertTrue(side.rect().contains(area), (module, area))
            self.assertEqual(window._content_stack.x(), 0)
        window.resize(1700, 700)
        spin(0.1)
        self.assertEqual(strip.indexOf(switcher), 0)
        self.assertTrue(switcher.isVisible())
        self.assertGreater(window._content_stack.x(), 40)
        self.assertGreater(switcher._buttons["notes"].y(), switcher._buttons["mail"].y())

    def test_folders_start_below_the_text_of_their_group(self):
        panel, tree = self.window._folder_panel, self.window._folder_panel._tree
        panel.set_account(1, "me", "me@x.com", connected=True)
        panel.add_folder(1, "in", "INBOX")
        panel.add_folder(1, "work", "Work", is_base_folder=False)
        panel.set_folders_expanded(True)
        spin(0.1)

        def left(item):
            """Get where the text or icon of a row starts, leaving out the arrow."""
            rect = tree.visualRect(panel._model.indexFromItem(item))
            image = tree.viewport().grab(rect.adjusted(-rect.left(), 0, 0, 0)).toImage()
            start = 0 if item.data(ICON_ROLE) else rect.left()
            background = image.pixelColor(image.width() - 3, 3).lightness()
            return next(x for x in range(start, image.width()) for y in range(5, image.height() - 5)
                        if abs(image.pixelColor(x, y).lightness() - background) > 60)

        account, group = panel._account_item, panel._folders_group
        self.assertAlmostEqual(left(panel._folder_items["1:in"]), left(account), delta=3)
        self.assertAlmostEqual(left(panel._folder_items["1:work"]), left(group), delta=3)
        self.assertGreater(left(group), left(account) + 5)

    def test_buttons_fit(self):
        self.window._on_message_clicked(self.model.index(0))
        row = self.window._preview_header.buttons
        for button in row._buttons:
            button.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        needed = row._layout.sizeHint().width()  # Depends on the font
        for width, style in ((needed + 50, Qt.ToolButtonStyle.ToolButtonTextBesideIcon),
                             (needed - 50, Qt.ToolButtonStyle.ToolButtonIconOnly),
                             (needed + 50, Qt.ToolButtonStyle.ToolButtonTextBesideIcon)):
            row.resize(width, row.height())
            self.assertEqual({button.toolButtonStyle() for button in row._buttons}, {style})

    def test_single_keys(self):
        window = self.window
        window._on_message_clicked(self.model.index(0))
        window._on_body_fetched("A", True, {"item_id": "A", "body": "Hi", "to": "", "cc": ""})
        window.activateWindow()
        with mock.patch.object(window, "_show_compose") as show:
            for widget in (self.list, window._preview_body):
                widget.setFocus()
                spin(0.1)
                show.reset_mock()
                for key in (Qt.Key.Key_R, Qt.Key.Key_A, Qt.Key.Key_F):
                    QTest.keyClick(QApplication.focusWidget(), key)
                self.assertEqual([sorted(call.kwargs) for call in show.call_args_list],
                                 [["reply_to"], ["reply_to"], ["forward"]])
                self.assertEqual([call.kwargs["reply_to"]["reply_all"] for call in show.call_args_list[:2]], [False, True])

    def test_keys_are_only_typed_in_text_fields(self):
        window = self.window
        window._on_message_clicked(self.model.index(0))
        window._on_body_fetched("A", True, {"item_id": "A", "body": "Hi", "to": "", "cc": ""})
        self.list.selectAll()
        window._show_compose()
        widget = window._compose_widget
        wait(lambda: widget.body_edit._ready)
        window.activateWindow()
        with mock.patch.object(window, "_show_compose") as show, \
                mock.patch.object(app_module.QMessageBox, "question") as question, \
                mock.patch.object(window.sync_manager, "delete_message") as delete:
            for field in (window._search_box.edit, widget.subject_edit, widget.to_edit.edit, widget.body_edit):
                field.setFocus()
                spin(0.2)
                target = QApplication.focusWidget()
                for key in "raf":
                    QTest.keyClick(target, key)
                    spin(0.05)
                QTest.keyClick(QApplication.focusWidget(), Qt.Key.Key_Delete)
                spin(0.1)
            show.assert_not_called()
            question.assert_not_called()
            delete.assert_not_called()
        self.assertEqual(widget.subject_edit.text(), "raf")
        self.assertIn("raf", widget.body_edit._run_js_sync('document.getElementById("editor").textContent'))
        widget._closing = True

    def test_keys_in_message_window(self):
        window = self.open_with_image()
        window.activateWindow()
        spin(0.2)
        focused = QApplication.focusWidget()
        self.assertTrue(focused is window.body_text or window.body_text.isAncestorOf(focused))
        with mock.patch.object(window, "_show_compose") as show, \
                mock.patch.object(self.window.sync_manager, "delete_message") as delete:
            for key in (Qt.Key.Key_R, Qt.Key.Key_A, Qt.Key.Key_F):
                QTest.keyClick(QApplication.focusWidget(), key)
            self.assertEqual([sorted(call.kwargs) for call in show.call_args_list],
                             [["reply_to"], ["reply_to"], ["forward"]])
            delete.assert_not_called()
            QTest.keyClick(QApplication.focusWidget(), Qt.Key.Key_Delete)
            self.assertEqual(delete.call_args.args[1], "A")
        self.assertFalse(window.isVisible())

    def test_dark_mode(self):
        self.addCleanup(theme.set_theme, "Light")
        window = self.window
        window._on_message_clicked(self.model.index(0))
        window._show_compose()
        window._on_message_double_clicked(self.model.index(0))
        on_body = self.fetch.call_args.kwargs["callback"]
        on_body(True, {"item_id": "A", "body": "Hi", "to": "", "cc": ""}, None)
        self.assertEqual(len(window._message_windows), 1)

        def lightness():
            """Get how light the background of each part is."""
            spin(0.3)
            parts = [window._folder_panel, self.list.viewport(), window._module_switcher,
                     window._compose_widget, window._message_windows[0]._message_widget]
            return [part.grab().toImage().pixelColor(part.width() // 2, part.height() - 2).lightness() for part in parts]

        self.assertGreater(min(lightness()), 200)
        icon = window._reply_action.icon().pixmap(20, 20).toImage()
        window._dark_mode_action.trigger()
        self.assertTrue(window._dark_mode_action.isChecked())
        self.assertLess(max(lightness()), 70)
        self.assertNotEqual(window._reply_action.icon().pixmap(20, 20).toImage(), icon)
        self.assertEqual(window.db.get_setting("theme"), "Dark")
        window._dark_mode_action.trigger()
        self.assertFalse(window._dark_mode_action.isChecked())
        self.assertGreater(min(lightness()), 200)
        self.assertEqual(window._reply_action.icon().pixmap(20, 20).toImage(), icon)

    def test_dark_mode_is_remembered(self):
        self.addCleanup(theme.set_theme, "Light")
        self.window.db.set_setting("theme", "Dark")
        with mock.patch.object(app_module, "Database", lambda: self.window.db):
            other = app_module.MailbenchWindow()
        other._refresh_timer.stop()
        self.window._message_windows.append(other)  # Gets destroyed afterwards
        self.addCleanup(other.sync_manager.shutdown)
        self.assertTrue(theme.is_dark())
        self.assertTrue(other._dark_mode_action.isChecked())

    def test_dark_mode_returns_to_the_chosen_theme(self):
        self.addCleanup(theme.set_theme, "Light")
        window = self.window
        dialog = SettingsDialog(window, window.db, window)
        self.addCleanup(dialog.deleteLater)
        self.assertEqual([dialog.theme_combo.itemText(i) for i in range(dialog.theme_combo.count())],
                         ["System", "Light", "Dark", "Slate", "Lagoon", "Forest", "Plum", "Mocha", "Graphite"])
        dialog.theme_combo.setCurrentText("Slate")
        dialog.save_dir_edit.setText("/")
        dialog._save()
        slate = theme.SURFACE
        self.assertEqual(QApplication.palette().base().color().name(), slate)
        self.assertTrue(window._dark_mode_action.isChecked())
        window._dark_mode_action.trigger()
        self.assertEqual((window.db.get_setting("theme"), theme.SURFACE), ("Light", "#ffffff"))
        window._dark_mode_action.trigger()
        self.assertEqual((window.db.get_setting("theme"), theme.SURFACE), ("Slate", slate))

    def test_theme_colors_are_readable(self):
        self.addCleanup(theme.set_theme, "Light")

        def luminance(color):
            parts = [part / 12.92 if part <= 0.04045 else ((part + 0.055) / 1.055) ** 2.4
                     for part in QColor(color).getRgbF()[:3]]
            return 0.2126 * parts[0] + 0.7152 * parts[1] + 0.0722 * parts[2]

        def contrast(first, second):
            low, high = sorted((luminance(first), luminance(second)))
            return (high + 0.05) / (low + 0.05)

        for name in theme.DARK_THEMES[1:]:
            theme.set_theme(name)
            self.assertTrue(theme.is_dark())
            for text, background, least in (
                (theme.TEXT, theme.SURFACE, 7), (theme.TEXT, theme.ACCENT_PALE, 4.5), (theme.TEXT, theme.SELECTION, 4.5),
                (theme.TEXT, theme.DROP, 4.5), (theme.MUTED, theme.PANEL, 4.5), (theme.MUTED, theme.ACCENT_PALE, 4),
                (theme.TEXT, theme.MARKED, 7), (theme.ACCENT_TEXT, theme.MARKED, 4.5),
                (theme.ACCENT_TEXT, theme.ACCENT_PALE, 4), (theme.DANGER, theme.DANGER_PALE, 4.5),
                (theme.BANNER_TEXT, theme.BANNER, 4.5), ("#ffffff", theme.ACCENT, 4.5),
                # The lines, which are hard to see in the usual dark colors
                (theme.LINE, theme.SURFACE, 1.9), (theme.LINE, theme.PANEL, 1.6), (theme.BORDER, theme.SURFACE, 2.9),
            ):
                with self.subTest(theme=name, text=text, background=background):
                    self.assertGreaterEqual(contrast(text, background), least)

    def test_light_backgrounds_in_emails_fit_the_theme(self):
        self.addCleanup(theme.set_theme, "Light")
        body = ('<table bgcolor="#F4F4F4" width="100%" height="200"><tr><td>'
                '<div style="background: white; height: 100px">Hi</div></td></tr></table>')
        window = app_module.MessageWindow(
            self.window, {"subject": "News"}, {"body": body, "body_type": "html"}, False, 1)
        self.window._message_windows.append(window)
        window.show()
        view = window.body_text

        def colors():
            image = view.grab().toImage()
            return [image.pixelColor(view.width() // 2, y) for y in (25, 110)]  # Outside and inside the white part

        def differs(color, other):
            return max(abs(a - b) for a, b in zip(color.getRgb(), QColor(other).getRgb()))

        wait(lambda: differs(colors()[0], "#f4f4f4") <= 3)  # Loaded
        for name, outside in (("Light", "#f4f4f4"), ("Slate", None), ("Graphite", None), ("Light", "#f4f4f4")):
            with self.subTest(theme=name):  # Changed while the email is open
                self.window._apply_theme_setting(name)
                wait(lambda: differs(colors()[1], theme.SURFACE) <= 3)
                outer, inner = colors()
                self.assertLessEqual(differs(inner, theme.SURFACE), 3)
                self.assertLess(outer.lightness(), inner.lightness())
                self.assertLessEqual(differs(outer, outside or theme.SURFACE), 3 if outside else 14)
        # Only the display changes, not what a reply quotes
        self.assertNotIn("--paper", window.full_data["body"])

    def test_folder_counts(self):
        panel = self.window._folder_panel
        panel.set_account(1, "me", "me@x.com", connected=True)
        panel.add_folder(1, "i", "INBOX", 3)
        item = panel._folder_items["1:i"]
        self.assertEqual((item.text(), item.data(COUNT_ROLE)), ("INBOX", 3))
        panel.update_unread_count(1, "i", 0)
        self.assertEqual((item.text(), item.data(COUNT_ROLE)), ("INBOX", 0))


if __name__ == "__main__":
    unittest.main()
