"""The search box above the message list, with tags, suggestions and a menu of filters."""

from typing import Callable

from PySide6.QtCore import QDate, QEvent, QPoint, QSize, Qt, Signal
from PySide6.QtWidgets import (
    QDateEdit, QDialog, QDialogButtonBox, QFormLayout, QInputDialog, QLabel, QLineEdit, QListWidget, QMenu,
    QMessageBox, QToolButton, QVBoxLayout
)

from mailbench.icons import set_icon
from mailbench.message_search import (
    FILTERS, PERIODS, TEXT_FIELDS, Facet, MessageSearch, custom_period, dump_favorites, load_favorites, tags
)
from mailbench.views.tag_box import Tag, TagBox


class _SearchEdit(QLineEdit):
    """The text field, which leaves some keys to its SearchBox."""

    def __init__(self):
        super().__init__()
        self._box: "SearchBox" = None  # Set by it

    def event(self, event):
        # The window's own Escape clears the whole search
        if (event.type() == QEvent.Type.ShortcutOverride and event.key() == Qt.Key.Key_Escape
                and self._box.suggestions.isVisible()):
            event.accept()
            return True
        return super().event(event)

    def keyPressEvent(self, event):
        if self._box.handle_key(event):
            event.accept()
        else:
            super().keyPressEvent(event)

    def focusOutEvent(self, event):
        super().focusOutEvent(event)
        self._box.suggestions.hide()


class PeriodDialog(QDialog):
    """Asks for the first and last day of a period."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Custom Range")
        layout = QVBoxLayout(self)
        form = QFormLayout()
        today = QDate.currentDate()
        self.first_edit, self.last_edit = QDateEdit(today.addMonths(-1)), QDateEdit(today)
        for label, edit in (("From:", self.first_edit), ("To:", self.last_edit)):
            edit.setCalendarPopup(True)
            edit.setDisplayFormat("ddd, MMM d, yyyy")
            edit.setMinimumWidth(edit.fontMetrics().horizontalAdvance("Www, Mmm 00, 0000") + 50)
            form.addRow(label, edit)
        layout.addLayout(form)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def value(self) -> str:
        """Get the value for a 'date' facet."""
        return custom_period(self.first_edit.date().toPython(), self.last_edit.date().toPython())


class SearchBox(TagBox):
    """A search field like Odoo's. Suggestions and filters become tags, and the text that is typed counts at once."""

    LEFT, RIGHT = 30, 32  # For the icon and the menu button

    changed = Signal(object)  # The new MessageSearch
    leftDown = Signal()  # Down was pressed below the last suggestion, or without suggestions

    def __init__(self, placeholder: str, favorites: str = "", on_favorites: Callable[[str], None] = lambda text: None,
                 parent=None):
        super().__init__(_SearchEdit(), placeholder, parent)
        self.setObjectName("searchBox")
        self._favorites = load_favorites(favorites)
        self._on_favorites = on_favorites
        self._facets: list[Facet] = []
        self._changing = False
        self._picks: list[Callable] = []  # What each suggestion does

        self._icon = QLabel(self)
        set_icon(self._icon, "search", size=16)
        self.edit._box = self
        self.edit.setAccessibleName(placeholder)
        self.edit.setClearButtonEnabled(True)
        self.edit.textChanged.connect(self._emit)
        self.edit.textEdited.connect(self._suggest)
        self.menu_button = QToolButton(self)
        self.menu_button.setProperty("flat", True)
        set_icon(self.menu_button, "more")
        self.menu_button.setIconSize(QSize(16, 16))
        self.menu_button.setAccessibleName("Filters and favorites")
        self.menu_button.setToolTip("Filters and favorites")
        self.menu_button.setCursor(Qt.CursorShape.PointingHandCursor)
        self.menu_button.clicked.connect(self._show_menu)

        # Not a popup window, as these take all keys and clicks on X11
        self.suggestions = QListWidget(self)
        self.suggestions.setObjectName("searchSuggestions")
        self.suggestions.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.suggestions.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.suggestions.setMouseTracking(True)
        self.suggestions.itemEntered.connect(self.suggestions.setCurrentItem)
        self.suggestions.itemClicked.connect(lambda item: self._pick(self.suggestions.row(item)))
        self.suggestions.hide()
        self._arrange()

    # ==================== The search ====================

    def search(self) -> MessageSearch:
        """Get the current search."""
        return MessageSearch(self._facets, self.edit.text())

    def facets(self) -> list[Facet]:
        """Get the conditions that have become tags."""
        return list(self._facets)

    def clear(self):
        """Remove the text and all tags."""
        self.suggestions.hide()
        if self._facets or self.edit.text():
            self._change([], clear_text=True)

    def add(self, facet: Facet):
        """Add a condition that was typed, so its text is done."""
        self._change(self._facets + [facet], clear_text=True)

    def toggle(self, facet: Facet):
        """Add or remove a condition of the menu."""
        others = [other for other in self._facets if other != facet]
        self._change(others if facet in self._facets else others + [facet])

    def _change(self, facets: list[Facet], clear_text: bool = False):
        self._facets = list(dict.fromkeys(facets))  # Without duplicates
        if clear_text:
            self._changing = True  # Tells about it once, below
            self.edit.clear()
            self._changing = False
        self.set_tags([Tag(text, lambda group=group: self._remove(group), self) for text, group in tags(self._facets)])
        self._emit()

    def _remove(self, group: list[Facet]):
        self._change([facet for facet in self._facets if facet not in group])
        self.edit.setFocus()

    def _emit(self, *_):
        if self._changing:
            return
        if not self.edit.text().strip():
            self.suggestions.hide()
        self.changed.emit(self.search())

    # ==================== Keys and suggestions ====================

    def handle_key(self, event) -> bool:
        """Handle a key press in the text field. Returns False for all others."""
        key = event.key()
        row, shown = self.suggestions.currentRow(), self.suggestions.isVisible()
        if key == Qt.Key.Key_Down:
            if shown and row < self.suggestions.count() - 1:
                self.suggestions.setCurrentRow(row + 1)
            else:
                self.leftDown.emit()
        elif key == Qt.Key.Key_Up and shown:
            self.suggestions.setCurrentRow(max(0, row - 1))
        elif key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            if shown:
                self._pick(row)
            elif self.edit.text().strip():
                self.add(Facet("any", self.edit.text().strip()))
        elif key == Qt.Key.Key_Escape and shown:
            self.suggestions.hide()
        elif key == Qt.Key.Key_Backspace and self._tags and not self.edit.text():
            if not event.isAutoRepeat():  # Holding it only deletes the text
                self._remove(tags(self._facets)[-1][1])
        else:
            return False
        return True

    def _suggest(self, text: str):
        """Offer what the typed text can be searched in, and the filters and favorites with such a name."""
        text = text.strip()
        self.suggestions.clear()
        if not text:
            self.suggestions.hide()
            return
        options = [(f"Search {name} for: {text}", lambda facet=Facet(kind, text): self.add(facet))
                   for kind, name in TEXT_FIELDS.items()]

        def is_named(name):
            return any(word.startswith(text.lower()) for word in name.lower().split()) or name.lower().startswith(text.lower())

        for kind, name in FILTERS.items():
            if is_named(name) and Facet(kind) not in self._facets:
                options.append((f"Filter: {name}", lambda facet=Facet(kind): self.add(facet)))
        for value, name in PERIODS.items():
            if is_named(name) and Facet("date", value) not in self._facets:
                options.append((f"Date: {name}", lambda facet=Facet("date", value): self.add(facet)))
        for name in self._favorites:
            if is_named(name):
                options.append((f"Favorite: {name}", lambda name=name: self.use_favorite(name)))
        self._picks = [pick for _, pick in options]
        self.suggestions.addItems([label for label, _ in options])
        self.suggestions.setCurrentRow(0)
        self._place_suggestions()
        self.suggestions.show()
        self.suggestions.raise_()

    def _pick(self, row: int):
        self.suggestions.hide()
        if 0 <= row < len(self._picks):
            self._picks[row]()

    def _place_suggestions(self):
        """Put the suggestions below the box, on top of the message list."""
        window = self.window()
        if self.suggestions.parentWidget() is not window:
            self.suggestions.setParent(window)
        corner = self.mapTo(window, QPoint(0, self.height() + 2))
        rows = self.suggestions.count()
        height = sum(self.suggestions.sizeHintForRow(row) for row in range(rows)) + 2 * self.suggestions.frameWidth() + 8
        self.suggestions.setGeometry(corner.x(), corner.y(), min(max(self.width(), 260), window.width() - corner.x()),
                                     min(height, window.height() - corner.y()))

    # ==================== Menu and favorites ====================

    def create_menu(self) -> QMenu:
        """Create the menu with filters, dates and favorites."""
        menu = QMenu(self)

        def add_toggle(target: QMenu, name: str, facet: Facet):
            action = target.addAction(name)
            action.setCheckable(True)
            action.setChecked(facet in self._facets)
            action.triggered.connect(lambda: self.toggle(facet))

        for kind, name in FILTERS.items():
            add_toggle(menu, name, Facet(kind))
        dates = menu.addMenu("Date")
        for value, name in PERIODS.items():
            add_toggle(dates, name, Facet("date", value))
        for facet in self._facets:
            if facet.kind == "date" and facet.value not in PERIODS:
                add_toggle(dates, facet.text(), facet)
        dates.addSeparator()
        dates.addAction("Custom Range...").triggered.connect(lambda: self._ask_period())

        menu.addSeparator()
        for name in self._favorites:
            menu.addAction("★ " + name.replace("&", "&&")).triggered.connect(lambda _=False, name=name: self.use_favorite(name))
        save = menu.addAction("Save Current Search...")
        save.setEnabled(self.search().is_active())
        save.triggered.connect(lambda: self._save_favorite())
        if self._favorites:
            remove = menu.addMenu("Remove Favorite")
            for name in self._favorites:
                remove.addAction(name.replace("&", "&&")).triggered.connect(
                    lambda _=False, name=name: self._remove_favorite(name))
        return menu

    def _show_menu(self):
        self.suggestions.hide()
        menu = self.create_menu()
        menu.aboutToHide.connect(menu.deleteLater)
        menu.popup(self.menu_button.mapToGlobal(QPoint(0, self.menu_button.height() + 2)))

    def _ask_period(self):
        dialog = PeriodDialog(self)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            facet = Facet("date", dialog.value())
            if facet not in self._facets:
                self.toggle(facet)
        dialog.deleteLater()

    def use_favorite(self, name: str):
        """Replace the search with a saved one."""
        self._change(self._favorites[name], clear_text=True)

    def _save_favorite(self):
        facets = list(self._facets)
        if self.edit.text().strip():
            facets.append(Facet("any", self.edit.text().strip()))
        suggestion = ", ".join(text for text, _ in tags(facets))
        name, accepted = QInputDialog.getText(self, "Save Search", "Name:", QLineEdit.EchoMode.Normal, suggestion)
        name = name.strip()
        if not accepted or not name:
            return
        if name in self._favorites and QMessageBox.question(
                self, "Save Search", f"Replace the saved search \"{name}\"?") != QMessageBox.StandardButton.Yes:
            return
        self._favorites[name] = facets
        self._on_favorites(dump_favorites(self._favorites))

    def _remove_favorite(self, name: str):
        del self._favorites[name]
        self._on_favorites(dump_favorites(self._favorites))

    # ==================== Layout ====================

    def _arrange(self):
        super()._arrange()
        if hasattr(self, "suggestions"):  # All parts are there
            line = self._line_height()
            self._icon.setGeometry(9, (line - 16) // 2, 16, 16)
            self.menu_button.setGeometry(self.width() - 29, 2, 27, line - 4)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if hasattr(self, "suggestions") and self.suggestions.isVisible():
            self._place_suggestions()

    def hideEvent(self, event):
        super().hideEvent(event)
        self.suggestions.hide()
