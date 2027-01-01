"""Qt Compose email widget for inline composition in preview pane."""

import json
import os
import re
import time
import html as html_module
from datetime import datetime
from typing import Optional

from PySide6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout, QGridLayout,
    QLabel, QLineEdit, QComboBox, QTextEdit, QPushButton,
    QFileDialog, QMessageBox, QSizePolicy, QFrame, QCompleter,
    QMenu, QToolButton, QApplication, QColorDialog, QInputDialog
)
from PySide6.QtCore import QEvent, QPoint, QRect, Qt, Signal, QEventLoop, QStringListModel, QTimer, QUrl
from PySide6.QtGui import (
    QFont, QTextCharFormat, QAction, QKeySequence, QShortcut, QTextCursor,
    QTextBlockFormat
)

from mailbench.addresses import (
    clean_name, format_address, is_valid_address, parse_email_address, separator_positions, split_addresses
)
from shiboken6 import isValid

from mailbench import spelling, theme
from mailbench.drafts import Draft
from mailbench.html_safety import clean_for_quote, sanitize_html
from mailbench.icons import set_icon
from mailbench.views.tag_box import Tag, TagBox
from mailbench.views.widgets import AttachmentArea, ElidedLabel, create_attachment_card, update_web_view

# Check for WebEngine availability
HAS_WEBENGINE = False
try:
    from PySide6.QtWebEngineWidgets import QWebEngineView
    from PySide6.QtWebEngineCore import QWebEnginePage, QWebEngineScript, QWebEngineSettings
    from PySide6.QtWebChannel import QWebChannel
    HAS_WEBENGINE = True
except ImportError:
    pass


class RichTextEdit(QTextEdit):
    """QTextEdit with guaranteed clipboard support."""

    def keyPressEvent(self, event):
        """Handle key press events, ensuring clipboard operations work."""
        # Check for Ctrl+V (paste)
        if event.key() == Qt.Key.Key_V and event.modifiers() == Qt.KeyboardModifier.ControlModifier:
            self._do_paste()
            event.accept()
            return
        # Check for Ctrl+C (copy)
        if event.key() == Qt.Key.Key_C and event.modifiers() == Qt.KeyboardModifier.ControlModifier:
            self.copy()
            event.accept()
            return
        # Check for Ctrl+X (cut)
        if event.key() == Qt.Key.Key_X and event.modifiers() == Qt.KeyboardModifier.ControlModifier:
            self.cut()
            event.accept()
            return
        # Check for Ctrl+A (select all)
        if event.key() == Qt.Key.Key_A and event.modifiers() == Qt.KeyboardModifier.ControlModifier:
            self.selectAll()
            event.accept()
            return
        super().keyPressEvent(event)

    def _do_paste(self):
        """Paste clipboard contents at cursor position."""
        clipboard = QApplication.clipboard()
        mime = clipboard.mimeData()

        # Try image first (for screenshots)
        if mime.hasImage():
            image = clipboard.image()
            if not image.isNull():
                # Convert image to base64 data URI
                from PySide6.QtCore import QBuffer, QByteArray
                buffer = QByteArray()
                qbuffer = QBuffer(buffer)
                qbuffer.open(QBuffer.OpenModeFlag.WriteOnly)
                image.save(qbuffer, "PNG")
                qbuffer.close()
                import base64
                b64_data = base64.b64encode(buffer.data()).decode('ascii')
                img_html = f'<img src="data:image/png;base64,{b64_data}"/>'
                self.insertHtml(img_html)
                return

        if mime.hasHtml():
            self.insertHtml(mime.html())
        elif mime.hasText():
            self.insertPlainText(mime.text())


if HAS_WEBENGINE:
    class EditorPage(QWebEnginePage):
        """Page that never navigates away from the editor."""

        def acceptNavigationRequest(self, url, nav_type, is_main_frame):
            return is_main_frame and nav_type == QWebEnginePage.NavigationType.NavigationTypeTyped

    class WebEngineEditor(QWebEngineView):
        """QWebEngineView-based rich text editor with contentEditable.

        Security: replies and forwards quote HTML written by other people, so page
        scripts are disabled. The editor's own scripts run in a separate world.
        """

        # Must be an int for runJavaScript
        _SCRIPT_WORLD = QWebEngineScript.ScriptWorldId.ApplicationWorld.value

        def __init__(self, parent=None, font_size=12, allow_remote_images=True, on_add_word=None):
            super().__init__(parent)
            self._on_add_word = on_add_word  # Gets a word for the user's dictionary
            self._font_size = font_size
            self._html_content = ""
            self._ready = False
            self._allow_remote_images = allow_remote_images

            page = EditorPage(self)
            self.setPage(page)

            # Enable settings needed for editing
            settings = self.settings()
            settings.setAttribute(QWebEngineSettings.WebAttribute.JavascriptEnabled, False)
            settings.setAttribute(QWebEngineSettings.WebAttribute.LocalContentCanAccessRemoteUrls, True)
            settings.setAttribute(QWebEngineSettings.WebAttribute.FocusOnNavigationEnabled, True)

            # Connect load finished to set ready flag
            self.loadFinished.connect(self._on_load_finished)

            # Load editable HTML template
            self._load_editor()

        def _load_editor(self):
            """Load the editable HTML template."""
            # Unless allowed, don't load images from the internet, as they can be trackers.
            # They stay in the message, so recipients still get them.
            image_sources = "data: https: http:" if self._allow_remote_images else "data:"
            html = f'''<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<meta http-equiv="Content-Security-Policy"
      content="default-src 'none'; style-src 'unsafe-inline'; img-src {image_sources}">
<style>
body {{
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif;
    font-size: {self._font_size}pt;
    margin: 8px;
    padding: 0;
    line-height: 1.2;
}}
p {{ margin: 0; padding: 0; }}
</style>
</head>
<body contenteditable="true" id="editor">
</body>
</html>'''
            super().setHtml(html)

        def _on_load_finished(self, ok):
            """Called when page finishes loading."""
            if not ok or self._ready:
                return
            self._ready = True
            self._run_js('''
                const editor = document.getElementById("editor");
                window.editorModified = false;
                editor.addEventListener("input", () => { window.editorModified = true; });
                document.addEventListener("keydown", (e) => {
                    if (e.key === "Tab") {
                        e.preventDefault();
                        if (!e.shiftKey) {  // Shift+Tab leaves the editor, see _setup_shortcuts
                            document.execCommand("insertText", false, "\\t");
                        }
                    }
                });
            ''')
            if self._html_content:
                # Set any pending content
                self._set_inner_html(self._html_content)
                self._html_content = ""
            if self.hasFocus():
                self.setFocus()

        def contextMenuEvent(self, event):
            self.make_context_menu().popup(event.globalPos())

        def make_context_menu(self) -> QMenu:
            """Create the menu for the last right click. It starts with corrections for a misspelled word."""
            menu = self.createStandardContextMenu()
            menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
            request = self.lastContextMenuRequest()
            word = request.misspelledWord() if request else ""
            if word and self._on_add_word:
                suggestions = request.spellCheckerSuggestions()
                actions = menu.actions()
                following = next((a for a in actions if a.text() not in suggestions), None)
                add = QAction(f"Add “{word}” to Dictionary", menu)
                add.triggered.connect(lambda: self._on_add_word(word))
                menu.insertAction(following, add)
                if not (following and following.isSeparator()):
                    menu.insertSeparator(following)
            return menu

        def _run_js(self, script, callback=None):
            """Run a script in the editor's own world, out of reach of the content."""
            if callback:
                self.page().runJavaScript(script, self._SCRIPT_WORLD, callback)
            else:
                self.page().runJavaScript(script, self._SCRIPT_WORLD)

        def _run_js_sync(self, script, timeout_ms=5000):
            """Run a script and wait for its result. Returns None if there is no answer."""
            loop = QEventLoop()
            result = [None]

            def on_result(value):
                result[0] = value
                loop.quit()

            timer = QTimer()
            timer.setSingleShot(True)
            timer.timeout.connect(loop.quit)
            timer.start(timeout_ms)
            self._run_js(script, on_result)
            loop.exec()
            return result[0]

        def isModified(self):
            """Check if the user edited the content since it was set."""
            # Without an answer, assume there is something to lose
            return self._ready and self._run_js_sync('window.editorModified') is not False

        def _set_inner_html(self, html):
            """Set the innerHTML of the editor body."""
            self._run_js(f'document.getElementById("editor").innerHTML = {json.dumps(html)};')

        def setHtml(self, html):
            """Set HTML content (compatible with QTextEdit API)."""
            # Extract body content if full HTML document
            body_match = re.search(r'<body[^>]*>(.*)</body>', html, re.IGNORECASE | re.DOTALL)
            if body_match:
                content = body_match.group(1)
            else:
                content = html

            if self._ready:
                self._set_inner_html(content)
            else:
                # Store for when ready
                self._html_content = content

        def toHtml(self, callback=None):
            """Get HTML content asynchronously.

            If callback is provided, calls callback(html) when ready.
            Otherwise returns cached content (may be stale).
            """
            if callback:
                def handle_result(html):
                    # Wrap in full HTML document
                    full_html = f'''<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
body {{
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif;
    font-size: {self._font_size}pt;
    line-height: 1.2;
}}
p {{ margin: 0; padding: 0; }}
</style>
</head>
<body>
{html}
</body>
</html>'''
                    callback(full_html)

                self._run_js(
                    'document.getElementById("editor").innerHTML',
                    handle_result
                )
            return self._html_content

        def toHtmlSync(self):
            """Get HTML content synchronously using event loop.

            Returns None if the editor hasn't loaded or doesn't answer.
            """
            html = self._run_js_sync('document.getElementById("editor").innerHTML') if self._ready else None
            if html is None:
                return None
            return f'''<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
body {{
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif;
    font-size: {self._font_size}pt;
    line-height: 1.2;
}}
p {{ margin: 0; padding: 0; }}
</style>
</head>
<body>
{html}
</body>
</html>'''

        def execCommand(self, command, value=None):
            """Execute a document.execCommand for formatting."""
            self._run_js(f'document.execCommand({json.dumps(command)}, false, {json.dumps(value)})')

        def toggleBold(self):
            """Toggle bold formatting."""
            self.execCommand("bold")

        def toggleItalic(self):
            """Toggle italic formatting."""
            self.execCommand("italic")

        def toggleUnderline(self):
            """Toggle underline formatting."""
            self.execCommand("underline")

        def insertBullet(self):
            """Insert unordered list."""
            self.execCommand("insertUnorderedList")

        def insertNumberedList(self):
            """Insert ordered list."""
            self.execCommand("insertOrderedList")

        def toggleStrikethrough(self):
            """Toggle strikethrough formatting."""
            self.execCommand("strikeThrough")

        def alignLeft(self):
            """Align text left."""
            self.execCommand("justifyLeft")

        def alignCenter(self):
            """Align text center."""
            self.execCommand("justifyCenter")

        def alignRight(self):
            """Align text right."""
            self.execCommand("justifyRight")

        def indent(self):
            """Indent text."""
            self.execCommand("indent")

        def outdent(self):
            """Outdent text."""
            self.execCommand("outdent")

        def setForeColor(self, color):
            """Set text color."""
            self.execCommand("foreColor", color)

        def setBackColor(self, color):
            """Set background/highlight color."""
            self.execCommand("hiliteColor", color)

        def insertLink(self, url):
            """Insert a hyperlink."""
            self.execCommand("createLink", url)

        def removeLink(self):
            """Remove hyperlink."""
            self.execCommand("unlink")

        def insertHorizontalRule(self):
            """Insert horizontal rule."""
            self.execCommand("insertHorizontalRule")

        def setFontSize(self, size):
            """Set font size."""
            self._font_size = size
            # fontSize command uses 1-7 scale, not pt
            # We'll use CSS instead
            self._run_js(
                f'document.getElementById("editor").style.fontSize = "{size}pt"'
            )

        def fontWeight(self):
            """Check if current selection is bold (for button state)."""
            # Return a placeholder - actual state checking is complex with WebEngine
            return QFont.Weight.Normal

        def fontItalic(self):
            """Check if current selection is italic."""
            return False

        def fontUnderline(self):
            """Check if current selection is underlined."""
            return False

        def setFocus(self):
            """Set focus to the editor."""
            super().setFocus()
            if self._ready:  # Otherwise done once loaded
                self._run_js('document.getElementById("editor").focus()')

        def clear(self):
            """Clear the editor content."""
            if self._ready:
                self._run_js('document.getElementById("editor").innerHTML = ""')
            self._html_content = ""

        def setFont(self, font):
            """Set the editor font (compatibility method)."""
            self._font_size = font.pointSize()
            if self._ready:
                self._run_js(
                    f'document.getElementById("editor").style.fontSize = "{self._font_size}pt"'
                )

        def textCursor(self):
            """Return a dummy cursor for compatibility."""
            return _DummyCursor()

        def setTextCursor(self, cursor):
            """Set cursor position (no-op for WebEngine)."""
            pass

        def cursorPositionChanged(self):
            """Dummy signal for compatibility."""
            pass

    class _DummyCursor:
        """Dummy cursor class for API compatibility."""
        def movePosition(self, *args, **kwargs):
            pass
        def setBlockFormat(self, *args, **kwargs):
            pass


class AddressLineEdit(QLineEdit):
    """The text field of an AddressBox, with autocomplete. Can hold several addresses until the box takes them.

    Enter or Tab takes the highlighted suggestion, at first the top one, and gets ready for the next address.
    """

    completed = Signal()  # An address was filled in
    erasedBack = Signal()  # Backspace was pressed without text

    def __init__(self, parent=None):
        super().__init__(parent)
        self._finishing = False  # An address is being filled in, so don't suggest anything for it
        self._addresses = []  # Display strings: "Name <email>" or "email"
        self._completer = QCompleter(self)
        self._completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        self._completer.setFilterMode(Qt.MatchFlag.MatchContains)
        self._completer.setWidget(self)
        self._completer.activated.connect(self._insert_completion)
        self._completer.popup().installEventFilter(self)
        self._leave_timer = QTimer(self)
        self._leave_timer.setSingleShot(True)
        self._leave_timer.setInterval(500)
        self._leave_timer.timeout.connect(self._close_if_left)
        # Don't use setCompleter - we manage it manually for multi-address support
        self.textChanged.connect(self._on_text_changed)

    def set_address_book(self, addresses):
        """Set the address book for autocompletion."""
        # Sort: users the user wrote to first, then the rest of the company, then contacts, then recent
        sorted_addrs = []
        for addr in addresses:
            addr_type = addr.get('type', '')
            if addr_type == 'user':
                priority = 0
            elif addr_type == 'company':
                priority = 1
            elif addr_type == 'contact':
                priority = 2
            else:
                priority = 3
            sorted_addrs.append((priority, addr))

        sorted_addrs.sort(key=lambda x: (x[0], clean_name(x[1].get('name') or '').lower()))

        # Someone can be both a user and a contact, so list each address once, with the first name found
        names = {}
        for _, addr in sorted_addrs:
            email = (addr.get('email') or '').strip()
            if not email:
                continue
            entry = names.setdefault(email.lower(), [email, ''])
            entry[1] = entry[1] or (addr.get('name') or '').strip()
        self._addresses = [format_address(name, email) for email, name in names.values()]

        self._completer.setModel(QStringListModel(self._addresses, self._completer))

    def _get_current_prefix(self):
        """Get the text before the current address being typed."""
        cursor_pos = self.cursorPosition()
        before = [p for p in separator_positions(self.text()) if p < cursor_pos]
        return self.text()[:before[-1]] + ', ' if before else ""

    def _get_current_address_text(self):
        """Get the address currently being typed (after the last separator)."""
        cursor_pos = self.cursorPosition()
        before = [p for p in separator_positions(self.text()) if p < cursor_pos]
        return self.text()[before[-1] + 1 if before else 0:cursor_pos].strip()

    def _on_text_changed(self, text):
        """Handle text changes to show completer for current address."""
        if self._finishing:
            return
        current_addr = self._get_current_address_text()
        if len(current_addr) >= 1:
            self._completer.setCompletionPrefix(current_addr)
            if self._completer.completionCount() > 0:
                # As wide as the whole box
                box = self.parentWidget()
                self._completer.complete(QRect(self.mapFrom(box, QPoint(0, 0)).x(), 0, box.width(), self.height()))
                self._release_grab()
                popup = self._completer.popup()
                popup.setCurrentIndex(popup.model().index(0, 0))
            else:
                self._completer.popup().hide()
        else:
            self._completer.popup().hide()

    def _release_grab(self):
        """Let the desktop have its keys, like Print Screen, while the suggestions are open.

        On X11 an open popup takes all keys and clicks. Qt sends it the ones for this window anyway.
        """
        handle = self._completer.popup().windowHandle()
        if handle and QApplication.platformName() == "xcb":
            handle.setKeyboardGrabEnabled(False)
            handle.setMouseGrabEnabled(False)
        # Clicks outside this window no longer close the suggestions, so watch for their effects
        self.window().installEventFilter(self)

    def _close_if_left(self):
        """Close the suggestions if another window still has the keys."""
        if QApplication.focusWindow() is not self.window().windowHandle():
            self._completer.popup().hide()

    def _insert_completion(self, text):
        """Put an address in place of the current one, and the cursor where the next one goes."""
        prefix = self._get_current_prefix()
        # Keep the addresses after the current one (in case user is editing in the middle)
        cursor_pos = self.cursorPosition()
        after = [p for p in separator_positions(self.text()) if p >= cursor_pos]
        rest = self.text()[after[0] + 1:].lstrip() if after else ""

        start = f"{prefix}{text}, "
        self._finishing = True
        self.setText(start + rest)
        self._finishing = False
        self.setCursorPosition(len(start))
        self._completer.popup().hide()
        self.completed.emit()

    def replace_text(self, text: str):
        """Change the text without suggesting anything for it."""
        self._finishing = True
        self.setText(text)
        self._finishing = False
        self._completer.popup().hide()

    def eventFilter(self, watched, event):
        """Close the suggestions when the window is left or moved, and on Escape.

        Escape would otherwise be a shortcut of the window.
        """
        popup = self._completer.popup()
        if watched is not popup:
            if event.type() == QEvent.Type.WindowDeactivate:
                self._leave_timer.start()
            elif event.type() in (QEvent.Type.Move, QEvent.Type.Resize):
                popup.hide()
            return False
        if event.type() == QEvent.Type.Close and QApplication.focusWindow() is None:
            # The desktop took the keys, maybe for a screenshot, which should still show the suggestions
            self._leave_timer.start()
            event.ignore()
            return True
        if event.type() == QEvent.Type.ShortcutOverride and event.key() == Qt.Key.Key_Escape:
            event.accept()
            return True
        return super().eventFilter(watched, event)

    def event(self, event):
        """Take the highlighted suggestion on Tab. Without any, or with Shift, it leaves the field as usual."""
        if event.type() == QEvent.Type.KeyPress and event.key() in (Qt.Key.Key_Tab, Qt.Key.Key_Backtab):
            popup = self._completer.popup()
            if (event.key() == Qt.Key.Key_Tab and not event.modifiers()
                    and popup.isVisible() and popup.currentIndex().isValid()):
                self._insert_completion(popup.currentIndex().data())
                event.accept()
                return True
            popup.hide()
        return super().event(event)

    def keyPressEvent(self, event):
        """Finish the current address on Enter. Keys also get here while the suggestions are open."""
        plain = not event.modifiers() & ~Qt.KeyboardModifier.KeypadModifier
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and plain:
            popup = self._completer.popup()
            address = self._get_current_address_text()
            if popup.isVisible() and popup.currentIndex().isValid():
                address = popup.currentIndex().data()
            elif self.cursorPosition() < len(self.text()) or not is_valid_address(address):
                address = ""
            if address:
                self._insert_completion(address)
                event.accept()
                return
        if event.key() == Qt.Key.Key_Backspace and not self.text():
            if not event.isAutoRepeat():  # Holding it only deletes the text
                self.erasedBack.emit()
            event.accept()
            return
        super().keyPressEvent(event)


class AddressBox(TagBox):
    """A field for email addresses, which become tags as soon as they are complete.

    What isn't a complete address stays as text, so nothing is lost and sending can tell about it.
    """

    SHORTEST = 20

    def __init__(self, parent=None):
        super().__init__(AddressLineEdit(), parent=parent)
        self._addresses: list[str] = []  # The ones with a tag
        self.edit.textEdited.connect(lambda: self._collect())
        self.edit.completed.connect(lambda: self._collect())
        self.edit.erasedBack.connect(lambda: self._addresses and self._remove(self._addresses[-1]))

    def set_address_book(self, addresses):
        """Set the address book for autocompletion."""
        self.edit.set_address_book(addresses)

    def text(self) -> str:
        """Get all addresses, separated by commas, and what is being typed."""
        return ", ".join(self._addresses + split_addresses(self.edit.text()))

    def setText(self, text: str):
        """Replace everything."""
        self._addresses = []
        self.edit.replace_text(text or "")
        self._collect(finish=True)
        self._show_addresses()

    def clear(self):
        """Remove everything."""
        self.setText("")

    def _collect(self, finish: bool = False):
        """Make tags of the addresses before the last separator, or of all."""
        text = self.edit.text()
        separators = separator_positions(text)
        if not separators and not finish:
            return
        end = len(text) if finish else separators[-1] + 1
        parts, rest = split_addresses(text[:end]), text[end:].lstrip()
        complete = [part for part in parts if is_valid_address(part)]
        if parts and not complete:
            return
        others = [part for part in parts if part not in complete]
        after_cursor = len(text) - self.edit.cursorPosition()
        # With a separator, so more can be typed after it
        text = "".join(f"{part}, " for part in others) + rest
        self.edit.replace_text(text)
        self.edit.setCursorPosition(max(0, len(text) - after_cursor))
        known = {parse_email_address(address)[1].lower() for address in self._addresses}
        for address in complete:
            email = parse_email_address(address)[1].lower()
            if email not in known:
                known.add(email)
                self._addresses.append(format_address(*parse_email_address(address)))
        self._show_addresses()

    def _show_addresses(self):
        tags = []
        for address in self._addresses:
            name, email = parse_email_address(address)
            tag = Tag(name or email, lambda address=address: self._remove(address), self,
                      tooltip=format_address(name, email))
            tag.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            tag.customContextMenuRequested.connect(
                lambda position, tag=tag, address=address: self._show_menu(address, tag.mapToGlobal(position)))
            tag.on_double_click = lambda address=address: self._edit_address(address)
            tags.append(tag)
        self.set_tags(tags)

    def _remove(self, address: str):
        self._addresses.remove(address)
        self._show_addresses()
        self.edit.setFocus()

    def _edit_address(self, address: str):
        """Turn a tag back into text."""
        self._collect(finish=True)  # What was being typed
        self._addresses.remove(address)
        self.edit.replace_text("".join(f"{part}, " for part in split_addresses(self.edit.text())) + address)
        self._show_addresses()
        self.edit.setFocus()

    def create_menu(self, address: str) -> QMenu:
        """Create the menu of a tag."""
        menu = QMenu(self)
        menu.addAction("Edit").triggered.connect(lambda: self._edit_address(address))
        menu.addAction("Copy Address").triggered.connect(lambda: QApplication.clipboard().setText(address))
        menu.addAction("Remove").triggered.connect(lambda: self._remove(address))
        return menu

    def _show_menu(self, address: str, position: QPoint):
        menu = self.create_menu(address)
        menu.aboutToHide.connect(menu.deleteLater)
        menu.popup(position)

    def eventFilter(self, watched, event):
        """Finish the typed address when going on to another field, but not to another window or a menu."""
        if (watched is self.edit and event.type() == QEvent.Type.FocusOut and event.reason() not in (
                Qt.FocusReason.PopupFocusReason, Qt.FocusReason.ActiveWindowFocusReason,
                Qt.FocusReason.MenuBarFocusReason)):
            self._collect(finish=True)
        return super().eventFilter(watched, event)


def show_send_error(parent, error: str, maybe_sent: bool):
    """Tell that a message was not sent, or that it is not known."""
    if maybe_sent:
        QMessageBox.warning(parent, "Not Sure If Sent",
                            "The mail server didn't confirm that your message was sent. It may have been.\n\n"
                            f"Look in the Sent folder before sending it again.\n\n{error}")
    else:
        QMessageBox.warning(parent, "Error", f"Failed to send: {error}")


class ComposeWidget(QWidget):
    """Inline compose email widget that replaces the preview pane."""

    message_sent = Signal()
    compose_cancelled = Signal()

    AUTOSAVE_MS = 30_000
    # Each save uploads the files again, so do it less often for big ones
    _LARGE_FILES = 5_000_000
    _LARGE_AUTOSAVE_SECONDS = 300

    def __init__(self, parent, db, sync_manager, account_id=None,
                 reply_to=None, forward=None, draft=None, attachments=None, signature=None,
                 font_size=12, zoom=100, default_attach_dir=None, prefill=None, outbox=None, restored=None):
        """Without an outbox, messages are sent right away. restored is a message that it gave back."""
        super().__init__(parent)
        self._outbox = outbox
        self.db = db
        self.sync_manager = sync_manager
        self.account_id = account_id
        self._attachments = attachments or []
        self._accounts = []
        self._compose_type = "New Message"
        self._signature = signature or ""
        self._font_size = font_size
        self._zoom = zoom / 100.0  # Convert percentage to factor
        self._default_attach_dir = default_attach_dir or ""

        self._sending = False
        self._maybe_sent = False  # The server didn't answer, so sending again needs a question
        self._sent = False
        self._closing = False  # Sent, or the user agreed to discard

        self._draft: Optional[Draft] = None  # The copy on the server
        self._saved_state = None  # What was saved last
        self._saving = False

        # Quoted content comes from someone else, so be careful with its images
        quoted = reply_to or forward or draft
        self._allow_remote_images = not quoted or quoted.get('allow_remote_images', False)
        if restored:
            self._allow_remote_images = restored['editor']['allow_remote_images']
            self._maybe_sent = restored['editor'].get('maybe_sent', False)

        self._create_ui()
        self._setup_shortcuts()
        self._apply_theme()

        if reply_to:
            self._setup_reply(reply_to)
        elif forward:
            self._setup_forward(forward)
            self._add_received_files(forward.get('attachments') or [])
        elif draft:
            self._setup_draft(draft)
        elif restored:
            self._setup_restored(restored)
        else:
            # New message - insert signature
            self._setup_new_message(prefill or {})

        # Store initial state for change detection
        if not self._use_webengine:
            self.body_edit.document().setModified(False)
        # What comes from the outbox is only here, so all of it counts as changed
        self._initial_state = None if restored else self._get_current_state()

        self._draft_timer = QTimer(self)
        self._draft_timer.setInterval(self.AUTOSAVE_MS)
        self._draft_timer.timeout.connect(self._autosave)
        self._draft_timer.start()
        self._last_save = 0.0

    def _create_ui(self):
        layout = QVBoxLayout(self)
        theme.make_panel(self, "contentPanel")
        layout.setContentsMargins(14, 12, 14, 10)
        layout.setSpacing(8)

        # Title bar with action buttons
        title_bar = QHBoxLayout()

        self._title_label = QLabel("New Message")
        self._title_label.setStyleSheet("font-weight: 600; font-size: 15pt;")
        title_bar.addWidget(self._title_label)
        self._draft_label = ElidedLabel()
        theme.set_role(self._draft_label, "muted")
        title_bar.addSpacing(10)
        title_bar.addWidget(self._draft_label)
        title_bar.addStretch()

        self._send_btn = theme.make_primary(QPushButton("Send"))
        self._send_btn.clicked.connect(self._send)
        title_bar.addWidget(self._send_btn)

        attach_btn = QPushButton("Attach")
        attach_btn.clicked.connect(self._attach)
        title_bar.addWidget(attach_btn)

        discard_btn = QPushButton("Discard")
        discard_btn.clicked.connect(self._discard)
        title_bar.addWidget(discard_btn)

        layout.addLayout(title_bar)

        # Header fields
        header = QGridLayout()
        header.setColumnStretch(1, 1)

        # From
        header.addWidget(QLabel("From:"), 0, 0)
        self.from_combo = QComboBox()
        self._accounts = self.db.get_accounts()
        for acc in self._accounts:
            self.from_combo.addItem(f"{acc['name']} <{acc['email']}>")

        # Select default or specified account
        for i, acc in enumerate(self._accounts):
            if acc.get('is_default') or (self.account_id and acc['id'] == self.account_id):
                self.from_combo.setCurrentIndex(i)
                break
        header.addWidget(self.from_combo, 0, 1)

        # To (with autocomplete)
        header.addWidget(QLabel("To:"), 1, 0)
        self.to_edit = AddressBox()
        self.to_edit.setPlaceholderText("recipient@example.com")
        header.addWidget(self.to_edit, 1, 1)

        # CC (with autocomplete)
        header.addWidget(QLabel("CC:"), 2, 0)
        self.cc_edit = AddressBox()
        cc_row = QHBoxLayout()
        cc_row.setSpacing(6)
        cc_row.addWidget(self.cc_edit, 1)
        self._bcc_btn = QPushButton("BCC")
        self._bcc_btn.setToolTip("Send copies that the other recipients don't see (Ctrl+Shift+B)")
        self._bcc_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)  # Tab goes from CC to the subject
        self._bcc_btn.clicked.connect(self._add_bcc)
        cc_row.addWidget(self._bcc_btn, 0, Qt.AlignmentFlag.AlignTop)
        header.addLayout(cc_row, 2, 1)

        # BCC, shown when it's needed
        self._bcc_label = QLabel("BCC:")
        header.addWidget(self._bcc_label, 3, 0)
        self.bcc_edit = AddressBox()
        header.addWidget(self.bcc_edit, 3, 1)
        self._bcc_label.hide()
        self.bcc_edit.hide()

        # Subject
        header.addWidget(QLabel("Subject:"), 4, 0)
        self.subject_edit = QLineEdit()
        header.addWidget(self.subject_edit, 4, 1)

        layout.addLayout(header)

        # Attachments area (hidden when empty)
        self._attachments_area = AttachmentArea()
        layout.addWidget(self._attachments_area)

        # Formatting toolbar
        format_bar = QHBoxLayout()
        format_bar.setSpacing(2)

        # Text style buttons
        self.bold_btn = QPushButton("B")
        self.bold_btn.setCheckable(True)
        theme.make_compact(self.bold_btn).setFixedWidth(30)
        self.bold_btn.setFont(QFont("", -1, QFont.Weight.Bold))
        self.bold_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.bold_btn.setToolTip("Bold (Ctrl+B)")
        self.bold_btn.clicked.connect(self._toggle_bold)
        format_bar.addWidget(self.bold_btn)

        self.italic_btn = QPushButton("I")
        self.italic_btn.setCheckable(True)
        theme.make_compact(self.italic_btn).setFixedWidth(30)
        font = self.italic_btn.font()
        font.setItalic(True)
        self.italic_btn.setFont(font)
        self.italic_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.italic_btn.setToolTip("Italic (Ctrl+I)")
        self.italic_btn.clicked.connect(self._toggle_italic)
        format_bar.addWidget(self.italic_btn)

        self.underline_btn = QPushButton("U")
        self.underline_btn.setCheckable(True)
        theme.make_compact(self.underline_btn).setFixedWidth(30)
        font = self.underline_btn.font()
        font.setUnderline(True)
        self.underline_btn.setFont(font)
        self.underline_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.underline_btn.setToolTip("Underline (Ctrl+U)")
        self.underline_btn.clicked.connect(self._toggle_underline)
        format_bar.addWidget(self.underline_btn)

        self.strike_btn = QPushButton("S")
        self.strike_btn.setCheckable(True)
        theme.make_compact(self.strike_btn).setFixedWidth(30)
        font = self.strike_btn.font()
        font.setStrikeOut(True)
        self.strike_btn.setFont(font)
        self.strike_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.strike_btn.setToolTip("Strikethrough")
        self.strike_btn.clicked.connect(self._toggle_strikethrough)
        format_bar.addWidget(self.strike_btn)

        # Separator
        format_bar.addSpacing(8)

        # Font size
        self.size_combo = QComboBox()
        self.size_combo.addItems(["10", "12", "14", "16", "18", "20", "24", "28"])
        self.size_combo.setCurrentText("12")
        self.size_combo.setFixedWidth(64)
        self.size_combo.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.size_combo.setToolTip("Font Size")
        self.size_combo.currentTextChanged.connect(self._change_font_size)
        format_bar.addWidget(self.size_combo)

        # Text and highlight color
        self._text_color_btn = QPushButton("A")
        theme.make_compact(self._text_color_btn).setFixedWidth(30)
        self._text_color_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self._text_color_btn.setToolTip("Text Color")
        self._text_color_btn.setStyleSheet("font-weight: bold;")
        theme.set_role(self._text_color_btn, "danger")
        self._text_color_btn.clicked.connect(self._pick_text_color)
        format_bar.addWidget(self._text_color_btn)

        self._highlight_btn = QPushButton("H")
        theme.make_compact(self._highlight_btn).setFixedWidth(30)
        self._highlight_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self._highlight_btn.setToolTip("Highlight Color")
        self._highlight_btn.setStyleSheet("QPushButton { background-color: #fdec8b; color: #202124; }")
        self._highlight_btn.clicked.connect(self._pick_highlight_color)
        format_bar.addWidget(self._highlight_btn)

        # Separator
        format_bar.addSpacing(8)

        # Lists
        bullet_btn = QPushButton()
        set_icon(bullet_btn, "bullets")
        theme.make_compact(bullet_btn).setFixedWidth(30)
        bullet_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        bullet_btn.setToolTip("Bullet List")
        bullet_btn.clicked.connect(self._insert_bullet)
        format_bar.addWidget(bullet_btn)

        numbered_btn = QPushButton()
        set_icon(numbered_btn, "numbers")
        theme.make_compact(numbered_btn).setFixedWidth(30)
        numbered_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        numbered_btn.setToolTip("Numbered List")
        numbered_btn.clicked.connect(self._insert_numbered_list)
        format_bar.addWidget(numbered_btn)

        # Indent/Outdent
        outdent_btn = QPushButton()
        set_icon(outdent_btn, "outdent")
        theme.make_compact(outdent_btn).setFixedWidth(30)
        outdent_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        outdent_btn.setToolTip("Decrease Indent")
        outdent_btn.clicked.connect(self._outdent)
        format_bar.addWidget(outdent_btn)

        indent_btn = QPushButton()
        set_icon(indent_btn, "indent")
        theme.make_compact(indent_btn).setFixedWidth(30)
        indent_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        indent_btn.setToolTip("Increase Indent (Tab)")
        indent_btn.clicked.connect(self._indent)
        format_bar.addWidget(indent_btn)

        # Separator
        format_bar.addSpacing(8)

        # Alignment
        align_left_btn = QPushButton()
        set_icon(align_left_btn, "align_left")
        theme.make_compact(align_left_btn).setFixedWidth(30)
        align_left_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        align_left_btn.setToolTip("Align Left")
        align_left_btn.clicked.connect(self._align_left)
        format_bar.addWidget(align_left_btn)

        align_center_btn = QPushButton()
        set_icon(align_center_btn, "align_center")
        theme.make_compact(align_center_btn).setFixedWidth(30)
        align_center_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        align_center_btn.setToolTip("Align Center")
        align_center_btn.clicked.connect(self._align_center)
        format_bar.addWidget(align_center_btn)

        align_right_btn = QPushButton()
        set_icon(align_right_btn, "align_right")
        theme.make_compact(align_right_btn).setFixedWidth(30)
        align_right_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        align_right_btn.setToolTip("Align Right")
        align_right_btn.clicked.connect(self._align_right)
        format_bar.addWidget(align_right_btn)

        # Separator
        format_bar.addSpacing(8)

        # Link and horizontal rule
        link_btn = QPushButton()
        set_icon(link_btn, "link")
        theme.make_compact(link_btn).setFixedWidth(30)
        link_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        link_btn.setToolTip("Insert Link")
        link_btn.clicked.connect(self._insert_link)
        format_bar.addWidget(link_btn)

        hr_btn = QPushButton("—")
        theme.make_compact(hr_btn).setFixedWidth(30)
        hr_btn.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        hr_btn.setToolTip("Horizontal Line")
        hr_btn.clicked.connect(self._insert_hr)
        format_bar.addWidget(hr_btn)

        for i in range(format_bar.count()):
            button = format_bar.itemAt(i).widget()
            if button:
                button.setAccessibleName(button.toolTip())
        format_bar.addStretch()
        layout.addLayout(format_bar)

        # Body editor - use WebEngine if available for proper HTML/image support
        # Use base font size for content, apply zoom separately for display only
        if HAS_WEBENGINE:
            self.body_edit = WebEngineEditor(
                font_size=self._font_size, allow_remote_images=self._allow_remote_images,
                on_add_word=lambda word: spelling.add_word(self.db, word)
            )
            self.body_edit.setZoomFactor(self._zoom)  # Zoom is display-only
            update_web_view(self.body_edit)
            self._use_webengine = True
        else:
            self.body_edit = RichTextEdit()
            body_font = QFont("Sans Serif")
            body_font.setPointSize(int(self._font_size * self._zoom))  # QTextEdit needs font scaling
            self.body_edit.setFont(body_font)
            self.body_edit.cursorPositionChanged.connect(self._update_format_buttons)
            self.body_edit.setTabStopDistance(40)
            self._set_default_paragraph_format()
            self._use_webengine = False

        layout.addWidget(self.body_edit, 1)

        self._update_attachments_display()

    def _set_default_paragraph_format(self):
        """Set default paragraph format with tighter spacing."""
        # Set default block format for new paragraphs
        block_fmt = QTextBlockFormat()
        block_fmt.setTopMargin(2)
        block_fmt.setBottomMargin(2)

        # Apply to current cursor position (affects new text)
        cursor = self.body_edit.textCursor()
        cursor.setBlockFormat(block_fmt)
        self.body_edit.setTextCursor(cursor)

    def _setup_shortcuts(self):
        """Setup keyboard shortcuts."""
        # Use WidgetWithChildrenShortcut context so child widgets still get their shortcuts
        context = Qt.ShortcutContext.WidgetWithChildrenShortcut

        # Ctrl+B for bold
        bold_shortcut = QAction(self)
        bold_shortcut.setShortcut(QKeySequence("Ctrl+B"))
        bold_shortcut.setShortcutContext(context)
        bold_shortcut.triggered.connect(self._toggle_bold)
        self.addAction(bold_shortcut)

        # Ctrl+I for italic
        italic_shortcut = QAction(self)
        italic_shortcut.setShortcut(QKeySequence("Ctrl+I"))
        italic_shortcut.setShortcutContext(context)
        italic_shortcut.triggered.connect(self._toggle_italic)
        self.addAction(italic_shortcut)

        # Ctrl+U for underline
        underline_shortcut = QAction(self)
        underline_shortcut.setShortcut(QKeySequence("Ctrl+U"))
        underline_shortcut.setShortcutContext(context)
        underline_shortcut.triggered.connect(self._toggle_underline)
        self.addAction(underline_shortcut)

        # Ctrl+Enter to send
        send_shortcut = QAction(self)
        send_shortcut.setShortcut(QKeySequence("Ctrl+Return"))
        send_shortcut.setShortcutContext(context)
        send_shortcut.triggered.connect(self._send)
        self.addAction(send_shortcut)

        # Ctrl+Shift+B for BCC
        bcc_shortcut = QAction(self)
        bcc_shortcut.setShortcut(QKeySequence("Ctrl+Shift+B"))
        bcc_shortcut.setShortcutContext(context)
        bcc_shortcut.triggered.connect(self._add_bcc)
        self.addAction(bcc_shortcut)

        # Escape to discard
        esc_shortcut = QAction(self)
        esc_shortcut.setShortcut(QKeySequence("Escape"))
        esc_shortcut.setShortcutContext(context)
        esc_shortcut.triggered.connect(self._discard)
        self.addAction(esc_shortcut)

        # Straight to the subject, past the attachments. Only in the body, as it works by itself elsewhere.
        back = QShortcut(QKeySequence("Shift+Tab"), self.body_edit)
        back.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        back.activated.connect(lambda: self.subject_edit.setFocus(Qt.FocusReason.BacktabFocusReason))

    def _show_bcc(self, bcc: str):
        """Fill in the BCC field, which is hidden without this."""
        self.bcc_edit.setText(bcc)
        self._bcc_label.show()
        self.bcc_edit.show()
        self._bcc_btn.hide()

    def _add_bcc(self):
        """Let the user type BCC recipients."""
        if self.bcc_edit.isHidden():
            self._show_bcc('')
        self.bcc_edit.setFocus()

    def _toggle_bold(self):
        """Toggle bold formatting."""
        if self._use_webengine:
            self.body_edit.toggleBold()
        else:
            fmt = QTextCharFormat()
            if self.body_edit.fontWeight() == QFont.Weight.Bold:
                fmt.setFontWeight(QFont.Weight.Normal)
            else:
                fmt.setFontWeight(QFont.Weight.Bold)
            self._merge_format(fmt)
            self._update_format_buttons()

    def _toggle_italic(self):
        """Toggle italic formatting."""
        if self._use_webengine:
            self.body_edit.toggleItalic()
        else:
            fmt = QTextCharFormat()
            fmt.setFontItalic(not self.body_edit.fontItalic())
            self._merge_format(fmt)
            self._update_format_buttons()

    def _toggle_underline(self):
        """Toggle underline formatting."""
        if self._use_webengine:
            self.body_edit.toggleUnderline()
        else:
            fmt = QTextCharFormat()
            fmt.setFontUnderline(not self.body_edit.fontUnderline())
            self._merge_format(fmt)
            self._update_format_buttons()

    def _change_font_size(self, size_str):
        """Change font size."""
        try:
            size = int(size_str)
            if self._use_webengine:
                self.body_edit.setFontSize(size)
            else:
                fmt = QTextCharFormat()
                fmt.setFontPointSize(size)
                self._merge_format(fmt)
        except ValueError:
            pass

    def _merge_format(self, fmt: QTextCharFormat):
        """Apply format to selection or current position."""
        cursor = self.body_edit.textCursor()
        if not cursor.hasSelection():
            cursor.select(QTextCursor.SelectionType.WordUnderCursor)
        cursor.mergeCharFormat(fmt)
        self.body_edit.mergeCurrentCharFormat(fmt)

    def _update_format_buttons(self):
        """Update button states based on current format."""
        self.bold_btn.setChecked(self.body_edit.fontWeight() == QFont.Weight.Bold)
        self.italic_btn.setChecked(self.body_edit.fontItalic())
        self.underline_btn.setChecked(self.body_edit.fontUnderline())

    def _insert_bullet(self):
        """Insert bullet point."""
        if self._use_webengine:
            self.body_edit.insertBullet()
        else:
            self.body_edit.insertPlainText("• ")

    def _insert_numbered_list(self):
        """Insert numbered list."""
        if self._use_webengine:
            self.body_edit.insertNumberedList()
        else:
            self.body_edit.insertPlainText("1. ")

    def _toggle_strikethrough(self):
        """Toggle strikethrough formatting."""
        if self._use_webengine:
            self.body_edit.toggleStrikethrough()
        else:
            fmt = QTextCharFormat()
            fmt.setFontStrikeOut(not self.body_edit.currentCharFormat().fontStrikeOut())
            self._merge_format(fmt)

    def _align_left(self):
        """Align text left."""
        if self._use_webengine:
            self.body_edit.alignLeft()
        else:
            self.body_edit.setAlignment(Qt.AlignmentFlag.AlignLeft)

    def _align_center(self):
        """Align text center."""
        if self._use_webengine:
            self.body_edit.alignCenter()
        else:
            self.body_edit.setAlignment(Qt.AlignmentFlag.AlignCenter)

    def _align_right(self):
        """Align text right."""
        if self._use_webengine:
            self.body_edit.alignRight()
        else:
            self.body_edit.setAlignment(Qt.AlignmentFlag.AlignRight)

    def _indent(self):
        """Indent text."""
        if self._use_webengine:
            self.body_edit.indent()

    def _outdent(self):
        """Outdent text."""
        if self._use_webengine:
            self.body_edit.outdent()

    def _pick_text_color(self):
        """Pick text color."""
        color = QColorDialog.getColor(parent=self)
        if color.isValid():
            if self._use_webengine:
                self.body_edit.setForeColor(color.name())
            else:
                fmt = QTextCharFormat()
                fmt.setForeground(color)
                self._merge_format(fmt)

    def _pick_highlight_color(self):
        """Pick highlight/background color."""
        color = QColorDialog.getColor(parent=self)
        if color.isValid():
            if self._use_webengine:
                self.body_edit.setBackColor(color.name())
            else:
                fmt = QTextCharFormat()
                fmt.setBackground(color)
                self._merge_format(fmt)

    def _insert_link(self):
        """Insert a hyperlink."""
        url, ok = QInputDialog.getText(self, "Insert Link", "URL:")
        if ok and url:
            if not url.startswith(('http://', 'https://', 'mailto:')):
                url = 'https://' + url
            if self._use_webengine:
                self.body_edit.insertLink(url)
            else:
                cursor = self.body_edit.textCursor()
                if cursor.hasSelection():
                    fmt = QTextCharFormat()
                    fmt.setAnchor(True)
                    fmt.setAnchorHref(url)
                    fmt.setForeground(Qt.GlobalColor.blue)
                    fmt.setFontUnderline(True)
                    cursor.mergeCharFormat(fmt)
                else:
                    self.body_edit.insertHtml(f'<a href="{url}">{url}</a>')

    def _insert_hr(self):
        """Insert horizontal rule."""
        if self._use_webengine:
            self.body_edit.insertHorizontalRule()
        else:
            self.body_edit.insertHtml('<hr>')

    def _paste(self):
        """Paste clipboard contents at cursor position."""
        # Get the currently focused widget
        focused = QApplication.focusWidget()
        if focused == self.body_edit:
            self.body_edit.paste()
        elif focused == self.subject_edit:
            self.subject_edit.paste()
        elif hasattr(focused, 'paste'):
            focused.paste()

    def _select_all(self):
        """Select all text in focused widget."""
        focused = QApplication.focusWidget()
        if hasattr(focused, 'selectAll'):
            focused.selectAll()

    def _attach(self):
        """Add attachments."""
        files, _ = QFileDialog.getOpenFileNames(
            self, "Select files to attach", self._default_attach_dir
        )
        self._read_files(files)

    def attach_files(self, files):
        """Attach the files that another program wants to email, without counting it as a change."""
        self._read_files(files)
        self._initial_state = self._get_current_state()

    def _read_files(self, files):
        for filepath in files:
            try:
                if not os.path.isfile(filepath):  # Reading a device could take forever
                    raise ValueError("It's a folder" if os.path.isdir(filepath) else "There is no such file")
                with open(filepath, 'rb') as f:
                    content = f.read()
                name = os.path.basename(filepath)
                self._attachments.append({'name': name, 'content': content, 'path': filepath})
            except Exception as e:
                QMessageBox.warning(self, "Error", f"Failed to read {filepath}: {e}")

        self._update_attachments_display()

    def _add_received_files(self, files: list):
        """Attach the files of a forwarded email. They have no content until they are downloaded."""
        added = [{'name': f.get('name') or 'attachment', 'url': f.get('url', ''), 'size': f.get('size', 0),
                  'content': None} for f in files]
        self._attachments = self._attachments + added
        self._download_files(added)

    def _download_files(self, files: list):
        """Download received files that are in the list of attachments."""
        if not files:
            return
        for att in files:
            att['error'] = None

        def on_file(index, content, error):
            files[index].update(content=content, error=error)

        def on_done():
            if isValid(self):
                self._update_attachments_display()

        self._update_attachments_display()
        self.sync_manager.fetch_attachments(self.account_id, files, on_file, on_done, lambda: not isValid(self))

    def _format_file_size(self, size_bytes: int) -> str:
        """Format file size in human-readable form."""
        if size_bytes < 1024:
            return f"{size_bytes} B"
        elif size_bytes < 1024 * 1024:
            return f"{size_bytes / 1024:.1f} KB"
        else:
            return f"{size_bytes / (1024 * 1024):.1f} MB"

    def _remove_attachment(self, index: int):
        """Remove an attachment by index."""
        if 0 <= index < len(self._attachments):
            del self._attachments[index]
            self._update_attachments_display()

    def _update_attachments_display(self):
        """Update attachments display with cards."""
        self._attachments_area.set_cards(
            [self._create_attachment_card(i, att) for i, att in enumerate(self._attachments)], keep_position=True)

    def _create_attachment_card(self, index: int, attachment: dict) -> QWidget:
        """Create a card widget for an attachment."""
        content = attachment.get('content', b'')
        remove = ("Remove", lambda: self._remove_attachment(index))
        if content is None:
            if attachment['error']:
                return create_attachment_card(attachment['name'], "Download failed",
                                              [("Try Again", lambda: self._download_files([attachment])), remove])
            return create_attachment_card(
                attachment['name'], f"{self._format_file_size(attachment['size'])}, downloading...", [remove])
        size = len(content) if isinstance(content, bytes) else len(content.encode('utf-8') if content else b'')
        return create_attachment_card(attachment.get('name', 'attachment'), self._format_file_size(size),
                                      [remove])

    def _html_to_plain_text(self, html_body):
        """Convert HTML to plain text, properly stripping style/script blocks."""
        if not html_body:
            return ""

        text = html_body

        # Remove style and script blocks entirely (including their content)
        text = re.sub(r'<style[^>]*>.*?</style>', '', text, flags=re.IGNORECASE | re.DOTALL)
        text = re.sub(r'<script[^>]*>.*?</script>', '', text, flags=re.IGNORECASE | re.DOTALL)
        text = re.sub(r'<head[^>]*>.*?</head>', '', text, flags=re.IGNORECASE | re.DOTALL)

        # Convert common block elements to newlines
        text = re.sub(r'<br\s*/?>', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'<p[^>]*>', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'</p>', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'<div[^>]*>', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'</div>', '', text, flags=re.IGNORECASE)
        text = re.sub(r'<tr[^>]*>', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'<li[^>]*>', '\n• ', text, flags=re.IGNORECASE)

        # Strip remaining tags
        text = re.sub(r'<[^>]+>', '', text)

        # Decode HTML entities
        text = html_module.unescape(text)

        # Clean up whitespace
        text = re.sub(r'\n{3,}', '\n\n', text)
        text = re.sub(r'[ \t]+', ' ', text)
        lines = [line.strip() for line in text.split('\n')]
        text = '\n'.join(lines).strip()

        return text

    def _get_signature_html(self):
        """Get signature formatted as HTML."""
        if not self._signature:
            return ""
        # Signature may be HTML or plain text
        sig = self._signature
        if '<' not in sig:
            # Plain text - escape and convert newlines
            sig = html_module.escape(sig).replace('\n', '<br>')
        # Return signature as-is - QTextEdit should handle <font> tags
        return f'<p><br></p>{sig}'

    def _setup_new_message(self, prefill):
        """Setup for new message with signature, and with the plain text parts of a mailto link."""
        self.to_edit.setText(prefill.get('to', ''))
        self.cc_edit.setText(prefill.get('cc', ''))
        if prefill.get('bcc'):
            self._show_bcc(prefill['bcc'])
        self.subject_edit.setText(prefill.get('subject', ''))

        text = prefill.get('body', '')
        if self._signature or text:
            text = html_module.escape(text).replace('\n', '<br>')
            html_content = f'''<html><body>
<p>{text or '<br>'}</p>
{self._get_signature_html()}
</body></html>'''
            self.body_edit.setHtml(html_content)

            # Move cursor to beginning
            cursor = self.body_edit.textCursor()
            cursor.movePosition(QTextCursor.MoveOperation.Start)
            self.body_edit.setTextCursor(cursor)

            # Apply default paragraph format for new text
            self._set_default_paragraph_format()

        self.to_edit.setFocus()

    def _setup_draft(self, draft):
        """Continue writing a saved message."""
        self._compose_type = "Draft"
        self._title_label.setText(self._compose_type)
        self._draft = Draft(self.sync_manager, self.account_id, draft['item_id'])
        self.to_edit.setText(draft.get('to', ''))
        self.cc_edit.setText(draft.get('cc', ''))
        if draft.get('bcc'):
            self._show_bcc(draft['bcc'])
        self.subject_edit.setText(draft.get('subject', ''))
        body = draft.get('body', '')
        if draft.get('body_type') == 'html':
            body = sanitize_html(body)
        else:
            body = html_module.escape(body).replace('\n', '<br>')
        self.body_edit.setHtml(body)
        self._add_received_files(draft.get('attachments') or [])

    def _setup_restored(self, message):
        """Continue writing a message that was not sent after all."""
        editor = message['editor']
        self._compose_type = editor['title']
        self._title_label.setText(self._compose_type)
        self._draft = message['draft']
        for i, account in enumerate(self._accounts):
            if account['id'] == message['account_id']:
                self.from_combo.setCurrentIndex(i)
        self.to_edit.setText(', '.join(message['to']))
        self.cc_edit.setText(', '.join(message['cc']))
        if message['bcc']:
            self._show_bcc(', '.join(message['bcc']))
        self.subject_edit.setText(message['subject'])
        self.body_edit.setHtml(editor['html'])
        self._attachments = list(message['attachments'])
        self._update_attachments_display()

    def _setup_reply(self, original_message):
        """Setup for reply."""
        reply_all = original_message.get('reply_all', False)
        self._compose_type = "Reply All" if reply_all else "Reply"
        self._title_label.setText(self._compose_type)

        from_name = original_message.get('from_name', '')
        from_email = original_message.get('from_email', '')

        # Set To field
        if from_email:
            self.to_edit.setText(format_address(from_name, from_email))

        # Reply All - add CC
        if reply_all:
            my_email = ''
            idx = self.from_combo.currentIndex()
            if 0 <= idx < len(self._accounts):
                my_email = self._accounts[idx].get('email', '').lower()

            cc_list = []
            seen = {my_email, from_email.lower()}
            for recipients in (original_message.get('to', ''), original_message.get('cc', '')):
                for addr in split_addresses(recipients):
                    email = parse_email_address(addr)[1].lower()
                    if email not in seen:
                        seen.add(email)
                        cc_list.append(addr)

            if cc_list:
                self.cc_edit.setText(', '.join(cc_list))

        # Subject
        subject = original_message.get('subject', '')
        if not subject.lower().startswith('re:'):
            subject = f"Re: {subject}"
        self.subject_edit.setText(subject)

        # Quote original with left border bar style
        orig_body = original_message.get('body', '')
        body_type = original_message.get('body_type', 'text')
        date = original_message.get('date', '')

        if date and len(date) >= 15:
            try:
                date_part = date[:8]
                time_part = date[9:15]
                dt = datetime.strptime(f"{date_part}{time_part}", "%Y%m%d%H%M%S")
                date = dt.strftime("%B %d, %Y at %I:%M %p")
            except Exception:
                pass

        sender_str = f"{html_module.escape(from_name)} &lt;{html_module.escape(from_email)}&gt;" if from_name else html_module.escape(from_email)
        quote_header = f"On {date}, {sender_str} wrote:" if date else f"{sender_str} wrote:"

        # Preserve HTML body or convert plain text to HTML
        if body_type == 'html':
            # Strip outer html/body tags but keep the content
            body_html = clean_for_quote(orig_body)
            # Remove doctype, html, head, body tags but keep content
            body_html = re.sub(r'<!DOCTYPE[^>]*>', '', body_html, flags=re.IGNORECASE)
            body_html = re.sub(r'<html[^>]*>', '', body_html, flags=re.IGNORECASE)
            body_html = re.sub(r'</html>', '', body_html, flags=re.IGNORECASE)
            body_html = re.sub(r'<head[^>]*>.*?</head>', '', body_html, flags=re.IGNORECASE | re.DOTALL)
            body_html = re.sub(r'<body[^>]*>', '', body_html, flags=re.IGNORECASE)
            body_html = re.sub(r'</body>', '', body_html, flags=re.IGNORECASE)
            # Remove remote images only for QTextEdit - WebEngine can load them
            if not self._use_webengine:
                body_html = re.sub(r'<img[^>]*src\s*=\s*["\']https?://[^"\']*["\'][^>]*>', '', body_html, flags=re.IGNORECASE)
            # Always remove about:blank images (blocked images)
            body_html = re.sub(r'<img[^>]*src\s*=\s*["\']about:blank["\'][^>]*>', '', body_html, flags=re.IGNORECASE)
            quoted_body = body_html.strip()
        else:
            # Convert plain text to HTML
            plain_body = self._html_to_plain_text(orig_body)
            quoted_body = html_module.escape(plain_body).replace('\n', '<br>')

        # Build HTML with table-based left border (QTextEdit doesn't support border-left CSS)
        # Signature goes between reply area and quoted text
        signature_html = self._get_signature_html()

        html_content = f'''<html><body>
<p><br></p>
{signature_html}
<p style="color: #666;">{quote_header}</p>
<table border="0" cellspacing="0" cellpadding="0">
<tr>
<td style="background-color: #ccc; width: 3px;"></td>
<td style="padding-left: 10px;">{quoted_body}</td>
</tr>
</table>
</body></html>'''

        self.body_edit.setHtml(html_content)

        # Move cursor to beginning and focus body
        cursor = self.body_edit.textCursor()
        cursor.movePosition(QTextCursor.MoveOperation.Start)
        self.body_edit.setTextCursor(cursor)

        # Apply default paragraph format for new text
        self._set_default_paragraph_format()

        # Use timer to ensure focus after widget is fully shown
        from PySide6.QtCore import QTimer
        QTimer.singleShot(50, self.body_edit.setFocus)

    def _setup_forward(self, original_message):
        """Setup for forward."""
        self._compose_type = "Forward"
        self._title_label.setText(self._compose_type)

        subject = original_message.get('subject', '')
        if not subject.lower().startswith('fwd:') and not subject.lower().startswith('fw:'):
            subject = f"Fwd: {subject}"
        self.subject_edit.setText(subject)

        # Build forwarded message body
        from_name = original_message.get('from_name', '')
        from_email = original_message.get('from_email', '')
        date = original_message.get('date', '')
        to = original_message.get('to', '')
        body = original_message.get('body', '')
        body_type = original_message.get('body_type', 'text')

        if date and len(date) >= 15:
            try:
                date_part = date[:8]
                time_part = date[9:15]
                dt = datetime.strptime(f"{date_part}{time_part}", "%Y%m%d%H%M%S")
                date = dt.strftime("%B %d, %Y at %I:%M %p")
            except Exception:
                pass

        # Escape for HTML
        sender_str = f"{html_module.escape(from_name)} &lt;{html_module.escape(from_email)}&gt;" if from_name else html_module.escape(from_email)
        escaped_subject = html_module.escape(original_message.get('subject', ''))
        escaped_to = html_module.escape(to)

        # Preserve HTML body or convert plain text to HTML
        if body_type == 'html':
            # Strip outer html/body tags but keep the content
            body_html = clean_for_quote(body)
            # Remove doctype, html, head, body tags but keep content
            body_html = re.sub(r'<!DOCTYPE[^>]*>', '', body_html, flags=re.IGNORECASE)
            body_html = re.sub(r'<html[^>]*>', '', body_html, flags=re.IGNORECASE)
            body_html = re.sub(r'</html>', '', body_html, flags=re.IGNORECASE)
            body_html = re.sub(r'<head[^>]*>.*?</head>', '', body_html, flags=re.IGNORECASE | re.DOTALL)
            body_html = re.sub(r'<body[^>]*>', '', body_html, flags=re.IGNORECASE)
            body_html = re.sub(r'</body>', '', body_html, flags=re.IGNORECASE)
            # Remove remote images only for QTextEdit - WebEngine can load them
            if not self._use_webengine:
                body_html = re.sub(r'<img[^>]*src\s*=\s*["\']https?://[^"\']*["\'][^>]*>', '', body_html, flags=re.IGNORECASE)
            # Always remove about:blank images (blocked images)
            body_html = re.sub(r'<img[^>]*src\s*=\s*["\']about:blank["\'][^>]*>', '', body_html, flags=re.IGNORECASE)
            forwarded_body = body_html.strip()
        else:
            # Convert plain text to HTML
            plain_body = self._html_to_plain_text(body)
            forwarded_body = html_module.escape(plain_body).replace('\n', '<br>')

        # Build HTML with table-based left border (QTextEdit doesn't support border-left CSS)
        # Signature goes between message area and forwarded content
        signature_html = self._get_signature_html()

        html_content = f'''<html><body>
<p><br></p>
{signature_html}
<p style="color: #666;">---------- Forwarded message ----------</p>
<table border="0" cellspacing="0" cellpadding="0">
<tr>
<td style="background-color: #ccc; width: 3px;"></td>
<td style="padding-left: 10px;">
<p style="color: #666; margin: 0;">
<b>From:</b> {sender_str}<br>
<b>Date:</b> {html_module.escape(date)}<br>
<b>Subject:</b> {escaped_subject}<br>
<b>To:</b> {escaped_to}
</p>
<div>{forwarded_body}</div>
</td>
</tr>
</table>
</body></html>'''

        self.body_edit.setHtml(html_content)

        cursor = self.body_edit.textCursor()
        cursor.movePosition(QTextCursor.MoveOperation.Start)
        self.body_edit.setTextCursor(cursor)

        # Apply default paragraph format for new text
        self._set_default_paragraph_format()

        self.to_edit.setFocus()

    def _style_body(self, html: str) -> str:
        """Prepare the HTML of the editor for other mail programs."""
        # Web-safe sans-serif font stack
        font_stack = "-apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif"

        # Normalize font-size in style blocks to standard email size
        # Remove user's editing font-size preference, let email clients use defaults
        # This removes font-size from CSS body style (e.g., "font-size: 16pt;")
        html = re.sub(
            r'(body\s*\{[^}]*?)font-size:\s*\d+(?:pt|px)[^;]*;',
            r'\1',
            html,
            flags=re.IGNORECASE
        )

        # Replace Qt's font-family declarations with web-safe fonts
        # Qt outputs things like: font-family:'Sans Serif'; or font-family:"Sans Serif";
        html = re.sub(
            r"font-family:['\"]?[^;'\"]+['\"]?;",
            f"font-family: {font_stack};",
            html
        )

        # Remove any inline font-size from body tag
        html = re.sub(
            r'(<body[^>]*style="[^"]*)font-size:\s*[^;]+;\s*',
            r'\1',
            html,
            flags=re.IGNORECASE
        )

        # Add inline style to body tag for clients that inherit from body
        if '<body' in html:
            if '<body style="' in html:
                html = html.replace('<body style="', f'<body style="font-family: {font_stack}; ')
            else:
                html = html.replace('<body', f'<body style="font-family: {font_stack};"', 1)

        # Add inline margin to p tags
        html = re.sub(
            r'<p([^>]*)style="([^"]*)"',
            r'<p\1style="margin: 0.3em 0; \2"',
            html
        )
        # Handle p tags without style attribute
        html = re.sub(
            r'<p(?![^>]*style=)([^>]*)>',
            r'<p style="margin: 0.3em 0;"\1>',
            html
        )

        # Convert tab characters to non-breaking spaces (4 spaces per tab)
        html = html.replace('\t', '&nbsp;&nbsp;&nbsp;&nbsp;')

        return html

    def _send(self):
        """Send the message."""
        if self._sending or self._closing:
            return

        to_list = split_addresses(self.to_edit.text())
        cc_list = split_addresses(self.cc_edit.text())
        bcc_list = split_addresses(self.bcc_edit.text())
        if not to_list:
            QMessageBox.warning(self, "Error", "To field is required")
            return

        invalid = [addr for addr in to_list + cc_list + bcc_list if not is_valid_address(addr)]
        if invalid:
            QMessageBox.warning(
                self, "Error",
                "These are not complete email addresses:\n\n" + "\n".join(invalid) +
                '\n\nNames containing a comma need quotes, like "Smith, John" <john@example.com>'
            )
            return

        from_idx = self.from_combo.currentIndex()
        if from_idx < 0 or from_idx >= len(self._accounts):
            QMessageBox.warning(self, "Error", "Please select a From account")
            return

        if not self._check_files():
            return

        if self._maybe_sent:
            button = QMessageBox.StandardButton
            if QMessageBox.question(
                self, "Send Again", "This message may have been sent already. Look in the Sent folder first.\n\n"
                "Send it again?", button.Yes | button.No, button.No
            ) != button.Yes:
                return
            self._maybe_sent = False

        # Set before reading the body, as that keeps processing clicks while waiting
        self._set_sending(True)

        subject = self.subject_edit.text().strip()
        html = self.body_edit.toHtmlSync() if self._use_webengine else self.body_edit.toHtml()
        if html is None:
            self._set_sending(False)
            QMessageBox.warning(self, "Error", "Could not read the message text. It was not sent, please try again.")
            return

        message = {
            'account_id': self._accounts[from_idx]['id'],
            'to': to_list,
            'subject': subject,
            'body': self._style_body(html),
            'cc': cc_list,
            'bcc': bcc_list,
            'attachments': self._attachments,
            'draft': self._draft,
        }
        if self._outbox and self._outbox.get_seconds():
            self._draft_timer.stop()
            self._sent = self._closing = True
            self._outbox.add({**message, 'editor': {
                'html': html, 'title': self._compose_type, 'allow_remote_images': self._allow_remote_images}})
            self.message_sent.emit()
            return
        self.sync_manager.send_message(callback=self._on_sent, **message)

    def _check_files(self) -> bool:
        """Check that all files are downloaded, as none must be left out without saying so."""
        missing = [att for att in self._attachments if att.get('content', b'') is None]
        if missing:
            failed = [f"{att['name']}: {att['error']}" for att in missing if att['error']]
            QMessageBox.warning(self, "Attachments", "These files could not be downloaded. Try again or remove them "
                                "with the menu on each one:\n\n" + "\n".join(failed) if failed else
                                "The attachments are still being downloaded, try again in a moment.")
        return not missing

    # ==================== Drafts ====================

    def _autosave(self):
        """Save a draft if something changed, without disturbing the user."""
        files = [att for att in self._attachments if att.get('content', b'') is not None]
        wait = self._LARGE_AUTOSAVE_SECONDS if sum(len(att['content']) for att in files) > self._LARGE_FILES else 0
        if self._sending or self._closing or self._saving or time.monotonic() - self._last_save < wait:
            return
        if self.db.get_setting("autosave_drafts", "1") != "1":
            return
        if any(att.get('content', b'') is None and not att['error'] for att in self._attachments):
            return  # Wait for the downloads, as the draft would replace the one that has the files

        def save(html, modified):
            if (isValid(self) and not (self._sending or self._closing or self._saving)
                    and (modified or self._get_current_state() != self._initial_state)):
                self._save_draft(html)

        if self._use_webengine:
            def on_html(html):
                if isValid(self):
                    self.body_edit._run_js('window.editorModified', lambda modified: save(html, modified is not False))

            if self.body_edit._ready:
                self.body_edit.toHtml(on_html)
        else:
            save(self.body_edit.toHtml(), self.body_edit.document().isModified())

    def _save_draft(self, html: str, on_done=None):
        """Save the message on the server in the background, unless it already is. Calls on_done(success, error)."""
        files = [att for att in self._attachments if att.get('content', b'') is not None]
        if len(files) < len(self._attachments) and self._draft and not self._saved_state:
            return  # The draft on the server has files that could not be downloaded
        index = self.from_combo.currentIndex()
        if not 0 <= index < len(self._accounts):
            if on_done:
                on_done(False, "Please select a From account")
            return
        state = (html, self._get_current_state(), [id(att['content']) for att in files])
        if state == self._saved_state:
            if on_done:
                on_done(True, None)
            return

        account_id = self._accounts[index]['id']
        if self._draft and self._draft.account_id != account_id:
            self._draft.discard()
            self._draft = None
        if not self._draft or self._draft.finished:
            self._draft = Draft(self.sync_manager, account_id)
        self._saving = True

        def on_saved(success, error):
            self._saving = False
            self._last_save = time.monotonic()
            if success:
                self._saved_state = state
            if isValid(self):
                now = datetime.now().strftime('%I:%M %p').lstrip('0')
                self._draft_label.setText(f"Saved {now}" if success else f"Draft not saved: {error}")
                self._draft_label.setToolTip(self._draft_label.text())
            if on_done:
                on_done(success, error)

        self._draft.save(on_saved, to=split_addresses(self.to_edit.text()), cc=split_addresses(self.cc_edit.text()),
                         bcc=split_addresses(self.bcc_edit.text()), subject=self.subject_edit.text().strip(),
                         body=html, attachments=files)

    def _save_and_wait(self) -> bool:
        """Save the draft before closing. Returns whether it worked, after telling the user if not."""
        if not self._check_files():
            return False
        html = self.body_edit.toHtmlSync() if self._use_webengine else self.body_edit.toHtml()
        result = []
        if html is not None:
            loop = QEventLoop()
            deadline = QTimer()
            deadline.setSingleShot(True)
            deadline.timeout.connect(loop.quit)
            deadline.start(60_000)
            self._draft_timer.stop()
            self.setEnabled(False)
            self._draft_label.setText("Saving...")

            def on_done(success, error):
                result.extend((success, error))
                loop.quit()

            self._save_draft(html, on_done)  # After one that is still running
            if not result:
                loop.exec()
            self.setEnabled(True)
            self._draft_timer.start()
        if result and result[0]:
            return True
        reason = result[1] if result else "No answer"
        QMessageBox.warning(self, "Draft", f"The message could not be saved, so it stays open.\n\n{reason}")
        return False

    def _set_sending(self, sending: bool):
        """Update the state so a message can't be sent twice."""
        self._sending = sending
        self._send_btn.setEnabled(not sending)
        self._title_label.setText("Sending..." if sending else self._compose_type)

    def _on_sent(self, success, message):
        """Handle send completion."""
        if self._closing:
            return  # Closed while sending

        self._set_sending(False)
        if success:
            self._sent = self._closing = True
            self.message_sent.emit()
        else:
            self._maybe_sent = success is None
            show_send_error(self, message, self._maybe_sent)

    def _get_current_state(self):
        """Get current state of all fields except the body, for change detection."""
        return {
            'to': self.to_edit.text(),
            'cc': self.cc_edit.text(),
            'bcc': self.bcc_edit.text(),
            'subject': self.subject_edit.text(),
            'from_idx': self.from_combo.currentIndex(),
            'attachments': len(self._attachments)
        }

    def _has_changes(self):
        """Check if any fields have changed from initial state."""
        if self._get_current_state() != self._initial_state:
            return True
        if self._use_webengine:
            return self.body_edit.isModified()
        return self.body_edit.document().isModified()

    def set_initial_recipient(self, address):
        """Fill in the To field without counting it as a change."""
        self.to_edit.setText(address)
        self._initial_state = self._get_current_state()

    def confirm_discard(self) -> bool:
        """Offer to keep an unsent message as a draft. Returns True if it can be closed."""
        button = QMessageBox.StandardButton
        if self._closing:
            return True
        if not self.isEnabled():
            return False  # Being saved after an earlier question
        if self._sending:
            result = QMessageBox.question(self, "Close", "This message is still being sent. Close it anyway?",
                                          button.Yes | button.No, button.No)
            if result != button.Yes:
                return False
        elif self._has_changes():
            question = "Save this message as a draft?"
            if self._draft:
                question += "\n\nDiscard deletes the draft that is already saved."
            result = QMessageBox.question(self, "Close", question,
                                          button.Save | button.Discard | button.Cancel, button.Save)
            if self._closing:
                return True  # Sent while the question was open
            if result == button.Save:
                if not self._save_and_wait():
                    return False
            elif result == button.Discard:
                if self._draft:
                    self._draft.discard()
                    self._draft = None
                    self._saved_state = None
            else:
                return False

        self._closing = True
        return True

    def keep_open(self):
        """Undo confirm_discard, when closing was cancelled elsewhere."""
        self._closing = self._sent

    def _discard(self):
        """Discard message."""
        if not self._closing and self.confirm_discard():
            self.compose_cancelled.emit()

    def focus_to_field(self):
        """Focus the To field."""
        self.to_edit.setFocus()

    def focus_first_empty(self):
        """Focus the first of To, Subject and body that isn't filled in."""
        if not self.to_edit.text():
            self.to_edit.setFocus()
        elif not self.subject_edit.text():
            self.subject_edit.setFocus()
        else:
            self.focus_body()

    def focus_body(self):
        """Focus the body editor."""
        self.body_edit.setFocus()

    def set_address_book(self, addresses):
        """Set the address book for To/CC autocomplete."""
        self.to_edit.set_address_book(addresses)
        self.cc_edit.set_address_book(addresses)
        self.bcc_edit.set_address_book(addresses)

    def set_zoom(self, zoom_factor):
        """Set zoom level for the compose body (display only, doesn't affect sent email)."""
        self._zoom = zoom_factor
        if self._use_webengine:
            # WebEngine has native zoom that doesn't affect content
            self.body_edit.setZoomFactor(zoom_factor)
        else:
            # QTextEdit doesn't have zoom, so we scale the font for display
            # Note: This affects the sent email for QTextEdit fallback
            font = QFont("Sans Serif")
            font.setPointSize(int(self._font_size * zoom_factor))
            self.body_edit.setFont(font)
            self.body_edit.viewport().update()

    def _apply_theme(self):
        """Apply dark/light theme - now using system defaults."""
        # Clear any stylesheet - use system theme
        self.setStyleSheet("")
