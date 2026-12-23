"""The notes module: colored note cards and form."""

from typing import Optional

from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPen, QPixmap, QTextOption
from PySide6.QtWidgets import (
    QAbstractItemView, QFormLayout, QHBoxLayout, QComboBox, QLineEdit, QListView, QListWidget,
    QListWidgetItem, QMenu, QPlainTextEdit, QPushButton, QStyle, QStyledItemDelegate, QVBoxLayout
)

from mailbench import theme
from mailbench.folder_items import NOTE_COLORS, Note
from mailbench.views.items_view import ItemDialog, ItemsView
from mailbench.views.tasks_view import format_day
from mailbench.views.widgets import style_search

CARD_SIZE = QSize(230, 170)


class NoteDelegate(QStyledItemDelegate):
    """Paints a note as a card."""

    def sizeHint(self, option, index):
        return CARD_SIZE

    def paint(self, painter: QPainter, option, index):
        note: Note = index.data(Qt.ItemDataRole.UserRole)
        card = QRectF(option.rect).adjusted(6, 6, -6, -6)
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        selected = bool(option.state & QStyle.StateFlag.State_Selected)
        painter.setPen(QPen(QColor(theme.ACCENT), 2) if selected else QPen(QColor(theme.LINE), 1))
        painter.setBrush(QColor(theme.note_color(note.color)))
        painter.drawRoundedRect(card, 8, 8)

        inner = card.adjusted(10, 8, -10, -8)
        line = painter.fontMetrics().height()
        painter.setPen(QColor(theme.TEXT))
        wrap = QTextOption()
        wrap.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
        # Only whole lines, above the date
        lines = int((inner.height() - line - 6) // line)
        area = QRectF(inner.left(), inner.top(), inner.width(), lines * line)
        painter.setClipRect(area)
        painter.drawText(area, note.text[:1000].strip() or "(Empty)", wrap)
        painter.setClipping(False)
        if note.modified:
            painter.setPen(QColor(theme.MUTED))
            painter.drawText(inner, Qt.AlignmentFlag.AlignBottom | Qt.AlignmentFlag.AlignLeft,
                             format_day(note.modified.date()))
        painter.restore()


class NoteDialog(ItemDialog):
    NOUN = "note"

    def _create_form(self):
        self.setWindowTitle(self._item.title if self._item else "New Note")
        self.resize(560, 440)
        form = QFormLayout(self._form)
        form.setContentsMargins(0, 0, 0, 0)
        # Plain text, so notes written by others can't load or run anything
        self._text_edit = QPlainTextEdit()
        form.addRow(self._text_edit)
        self._color_combo = QComboBox()
        for color in NOTE_COLORS:
            pixmap = QPixmap(14, 14)
            pixmap.fill(QColor(theme.note_color(color)))
            self._color_combo.addItem(QIcon(pixmap), color, color)
        self._color_combo.currentIndexChanged.connect(self._show_color)
        self._color_combo.setCurrentIndex(self._color_combo.findData("Yellow"))
        form.addRow("Color:", self._color_combo)
        form.addRow("Folder:", self._folder_combo)
        self._text_edit.setFocus()

    def _show_color(self):
        code = theme.note_color(self._color_combo.currentData())
        self._text_edit.setStyleSheet(f"QPlainTextEdit {{ background-color: {code}; }}")

    def _fill(self, note: Note):
        self._text_edit.setPlainText(note.text)
        self._color_combo.setCurrentIndex(max(0, self._color_combo.findData(note.color)))
        self._folder_combo.setCurrentIndex(self._folder_combo.findData(note.folder_id))

    def _get_values(self) -> dict:
        return {
            "folder_id": self._folder_combo.currentData(),
            "text": self._text_edit.toPlainText(),
            "color": self._color_combo.currentData(),
        }

    def _find_problem(self, values: dict) -> Optional[str]:
        return None if values["text"].strip() else "Please enter some text."


class NotesView(ItemsView):
    NOUN = "note"
    FOLDER_NOUN = "folder"
    FOLDERS_LABEL = "Note folders"
    DIALOG = NoteDialog

    def _create_main(self, layout: QVBoxLayout):
        bar = QHBoxLayout()
        layout.addLayout(bar)
        self._search_edit = QLineEdit()
        style_search(self._search_edit, "Search notes")
        self._search_edit.textChanged.connect(self._show_items)
        bar.addWidget(self._search_edit, 1)
        refresh = QPushButton("Refresh")
        refresh.clicked.connect(self.reload)
        bar.addWidget(refresh)

        self._cards = QListWidget()
        self._cards.setFrameShape(QListWidget.Shape.NoFrame)
        self._cards.setViewMode(QListView.ViewMode.IconMode)
        self._cards.setResizeMode(QListView.ResizeMode.Adjust)
        self._cards.setMovement(QListView.Movement.Static)
        self._cards.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self._cards.setUniformItemSizes(True)
        self._cards.setItemDelegate(NoteDelegate(self._cards))
        self._cards.itemActivated.connect(lambda card: self.open_item(card.data(Qt.ItemDataRole.UserRole)))
        self._cards.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._cards.customContextMenuRequested.connect(self._show_menu)
        self._add_delete_shortcut(self._cards)
        layout.addWidget(self._cards, 1)

    def _title_of(self, note: Note) -> str:
        return note.title

    def _selected_item(self) -> Optional[Note]:
        card = self._cards.currentItem()
        return card.data(Qt.ItemDataRole.UserRole) if card else None

    def _show_items(self):
        selected = self._selected_item()
        words = self._search_edit.text().lower().split()
        shown = [n for n in self._items if all(word in n.text.lower() for word in words)]
        shown.sort(key=lambda n: n.modified.timestamp() if n.modified else 0, reverse=True)
        self._cards.clear()
        for note in shown:
            card = QListWidgetItem(note.title)  # For typing to find it, and screen readers
            card.setData(Qt.ItemDataRole.UserRole, note)
            self._cards.addItem(card)
            if selected and note.id == selected.id:
                self._cards.setCurrentItem(card)
        if self._ready:
            self._report_count(len(shown), len(self._items))

    def _show_menu(self, position):
        card = self._cards.itemAt(position)
        if not card:
            return
        note = card.data(Qt.ItemDataRole.UserRole)
        menu = QMenu(self)
        menu.addAction("Open", lambda: self.open_item(note))
        if self._manager.can_change(note):
            menu.addAction("Delete", lambda: self._delete(note))
        menu.exec(self._cards.viewport().mapToGlobal(position))
