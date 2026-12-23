"""The colors, style sheet and painted parts shared by all modules."""
# set_dark() defines the color names, which the linter can't see
# ruff: noqa: F821

import sys
import zlib
from pathlib import Path

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QFont, QPainter, QPalette
from PySide6.QtWidgets import QPushButton, QWidget

from mailbench.folder_items import NOTE_COLORS

# name: (light, dark). Read them as theme.NAME when needed, as set_dark() changes them.
_COLORS = {
    "ACCENT": ("#1a66d6", "#2f72d6"),  # Behind white text
    "ACCENT_HOVER": ("#1552ad", "#4484e4"),
    "ACCENT_TEXT": ("#1552ad", "#8ab4f8"),
    "ACCENT_PALE": ("#dfeafc", "#2b4163"),  # Selected rows and buttons
    "SURFACE": ("#ffffff", "#1f2023"),  # Lists and content
    "PANEL": ("#f5f6f8", "#27282c"),  # Side panels, menu and status bar
    "BUTTON": ("#f0f1f4", "#36383e"),  # Boxes with a list or arrows
    "HOVER": ("#eceef2", "#32343a"),
    "LINE": ("#e3e5e9", "#3a3c42"),
    "FAINT_LINE": ("#f0f1f4", "#2b2d31"),
    "BORDER": ("#d2d6dc", "#4d5058"),  # Around fields and buttons
    "CHECK_BORDER": ("#8b9098", "#878c95"),
    "TEXT": ("#202124", "#e6e7ea"),
    "MUTED": ("#5f6368", "#a6aab2"),
    "DISABLED": ("#a0a4aa", "#6f737b"),
    "SELECTION": ("#cfe0fb", "#33598f"),  # Selected text
    "DANGER": ("#c5221f", "#f28b82"),
    "DANGER_PALE": ("#fbdcd9", "#5a2b28"),
    "SUCCESS": ("#188038", "#81c995"),
    "WARNING": ("#8a5300", "#f0b35a"),
    "FLAG": ("#e08a00", "#f0a93c"),
    "DROP": ("#b9d3fa", "#3d659f"),  # Folder under dragged messages
    "BANNER": ("#fdf4d6", "#40371f"),
    "BANNER_TEXT": ("#6b5200", "#ead9a6"),
    "BANNER_HOVER": ("#fbe9b0", "#584b29"),
    "SCROLL": ("#c6cad0", "#55585f"),
    "SCROLL_HOVER": ("#a3a8b0", "#73777f"),
    "OTHER_MONTH": ("#fafbfc", "#25262a"),
    "TODAY_FILL": ("#eff5fe", "#242c3a"),
}
_NOTES_DARK = {"White": "#303136", "Yellow": "#574c1e", "Pink": "#5a3040", "Green": "#2c4a2f", "Blue": "#28405f"}
_dark = False
_CHECK_MARK = (Path(__file__).parent / "resources" / "check.svg").as_posix()


def set_dark(dark: bool):
    """Switch between the light and dark colors. Windows need the new palette and style sheet after it."""
    global _dark
    _dark = dark
    globals().update({name: colors[dark] for name, colors in _COLORS.items()})


def is_dark() -> bool:
    """Check if the dark colors are in use."""
    return _dark


set_dark(False)


def note_color(name: str) -> str:
    """Get the color of a note's card."""
    colors = _NOTES_DARK if _dark else NOTE_COLORS
    return colors.get(name, colors["White"])


# Background and text of the circles with initials
AVATAR_COLORS = [
    ("#c3d8f8", "#1b4f9c"), ("#d8f0e3", "#1c6b45"), ("#fbe3d3", "#9a4a14"), ("#ebdff8", "#6a3aa0"),
    ("#fadce5", "#9c2f56"), ("#d3eef1", "#17636e"), ("#f6ecc8", "#7a5b00"), ("#e2e5ea", "#454c57"),
]


def palette() -> QPalette:
    """Get the application's palette."""
    result = QPalette()
    role = QPalette.ColorRole
    for name, color in (
        (role.Window, PANEL), (role.WindowText, TEXT), (role.Base, SURFACE), (role.AlternateBase, PANEL),
        (role.Text, TEXT), (role.Button, BUTTON), (role.ButtonText, TEXT), (role.BrightText, "#ffffff"),
        (role.Highlight, SELECTION), (role.HighlightedText, TEXT), (role.Link, ACCENT_TEXT),
        (role.PlaceholderText, "#80868b"), (role.ToolTipBase, SURFACE), (role.ToolTipText, TEXT),
    ):
        result.setColor(name, QColor(color))
    for name in (role.WindowText, role.Text, role.ButtonText):
        result.setColor(QPalette.ColorGroup.Disabled, name, QColor(DISABLED))
    return result


def _windows_menus() -> str:
    """Get the style of menus on Windows, which otherwise takes their text color from Windows' own theme."""
    if sys.platform != "win32":
        return ""
    return f"""
        QMenuBar {{ color: {TEXT}; }}
        QMenuBar::item {{ background: transparent; color: {TEXT}; padding: 4px 8px; border-radius: 4px; }}
        QMenuBar::item:selected, QMenuBar::item:pressed {{ background: {ACCENT_PALE}; }}
        QMenu {{ background: {SURFACE}; color: {TEXT}; border: 1px solid {BORDER}; padding: 4px; }}
        QMenu::item {{ background: transparent; color: {TEXT}; padding: 5px 24px 5px 30px; border-radius: 4px; }}
        QMenu::item:selected {{ background: {ACCENT_PALE}; }}
        QMenu::item:disabled {{ background: transparent; color: {DISABLED}; }}
        QMenu::separator {{ height: 1px; background: {LINE}; margin: 4px 6px; }}
        QMenu::icon {{ left: 8px; }}
        QMenu::indicator {{
            left: 8px; width: 12px; height: 12px; border: 1px solid {CHECK_BORDER}; border-radius: 4px;
        }}
        QMenu::indicator:checked {{ background: {ACCENT}; border-color: {ACCENT}; image: url("{_CHECK_MARK}"); }}
    """


def stylesheet() -> str:
    """Get the style sheet for a main window. Its dialogs inherit it."""
    return _windows_menus() + f"""
        #sidePanel {{ background: {PANEL}; }}
        #contentPanel {{ background: {SURFACE}; }}
        #sidePanel QListWidget {{ background: {PANEL}; }}
        #sectionLabel {{ color: {MUTED}; font-weight: 600; padding: 8px 4px 2px 4px; }}

        QLabel[role="muted"] {{ color: {MUTED}; }}
        QLabel[role="danger"], QPushButton[role="danger"] {{ color: {DANGER}; }}
        QLabel[role="success"] {{ color: {SUCCESS}; }}
        QLabel[role="warning"] {{ color: {WARNING}; }}

        ModuleSwitcher {{ background: {PANEL}; border-right: 1px solid {LINE}; }}
        ModuleSwitcher[horizontal="true"] {{ border-right: none; border-top: 1px solid {LINE}; }}
        ModuleButton {{ border: 1px solid transparent; border-radius: 8px; padding: 6px; }}
        ModuleButton:focus {{ border-color: {BORDER}; }}
        ModuleButton:hover {{ background: {LINE}; }}
        ModuleButton:checked {{ background: {ACCENT_PALE}; }}

        #attachCard {{ background: {PANEL}; border: 1px solid {BORDER}; border-radius: 8px; }}
        #attachCard:hover {{ background: {HOVER}; }}
        #attachCard QToolButton::menu-indicator {{ image: none; }}

        BlockDropZone {{
            background: {SURFACE}; color: {DANGER};
            border: 1px dashed {BORDER}; border-radius: 6px; padding: 6px;
        }}
        BlockDropZone[highlight="true"] {{ background: {DANGER_PALE}; border-color: {DANGER}; }}

        QPushButton {{
            background: {SURFACE}; color: {TEXT};
            border: 1px solid {BORDER}; border-radius: 6px; padding: 5px 12px;
        }}
        QPushButton:hover {{ background: {HOVER}; }}
        QPushButton:pressed {{ background: {LINE}; }}
        QPushButton:focus {{ border-color: {ACCENT}; }}
        QPushButton:checked {{ background: {ACCENT_PALE}; color: {ACCENT_TEXT}; border-color: {ACCENT_PALE}; }}
        QPushButton:disabled {{ background: {PANEL}; color: {DISABLED}; border-color: {LINE}; }}
        QPushButton[compact="true"] {{ padding: 5px 0px; }}
        QPushButton[primary="true"], QPushButton:default {{
            background: {ACCENT}; color: white; border-color: {ACCENT}; font-weight: 600;
        }}
        QPushButton[primary="true"]:hover, QPushButton:default:hover {{ background: {ACCENT_HOVER}; }}
        QPushButton[primary="true"]:focus, QPushButton:default:focus {{ border-color: {TEXT}; }}
        QPushButton[primary="true"]:disabled, QPushButton:default:disabled {{
            background: {LINE}; color: {DISABLED}; border-color: {LINE};
        }}

        QToolButton[flat="true"] {{
            background: transparent; color: {MUTED}; border: 1px solid transparent; border-radius: 6px; padding: 5px;
        }}
        QToolButton[labeled="true"] {{ color: {TEXT}; border-color: {BORDER}; padding: 4px 5px; }}
        QToolButton[flat="true"]:hover {{ background: {HOVER}; }}
        QToolButton[flat="true"]:pressed {{ background: {LINE}; }}
        QToolButton[flat="true"]:focus {{ border-color: {BORDER}; }}
        QToolButton[labeled="true"]:focus {{ border-color: {ACCENT}; }}

        #imagesBanner {{ background: {BANNER}; border-radius: 6px; }}
        #imagesBanner QLabel {{ color: {BANNER_TEXT}; }}
        #imagesBanner QPushButton {{
            background: none; border: none; color: {ACCENT_TEXT}; padding: 2px 4px; font-weight: 600;
        }}
        #imagesBanner QPushButton:hover {{ background: {BANNER_HOVER}; }}

        QLineEdit {{
            background: {SURFACE}; border: 1px solid {BORDER}; border-radius: 6px; padding: 5px 8px;
        }}
        QLineEdit:focus {{ border-color: {ACCENT}; }}
        QLineEdit:disabled {{ background: {PANEL}; }}
        QAbstractSpinBox QLineEdit, QComboBox QLineEdit {{
            background: transparent; border: none; border-radius: 0px; padding: 0px;
        }}
        QLineEdit[search="true"] {{ background: {PANEL}; border-color: {PANEL}; border-radius: 8px; }}
        QLineEdit[search="true"]:focus {{ background: {SURFACE}; border-color: {ACCENT}; }}
        QTextEdit, QPlainTextEdit {{ border: 1px solid {BORDER}; border-radius: 6px; padding: 3px; }}
        QTextEdit, QPlainTextEdit {{ background: {SURFACE}; }}
        QTextEdit:focus, QPlainTextEdit:focus {{ border-color: {ACCENT}; }}

        QTreeWidget, QListWidget {{ outline: 0; }}
        QTreeWidget {{ border: none; }}
        QTreeWidget::item {{ padding: 6px 4px; border-bottom: 1px solid {HOVER}; }}
        QTreeWidget::item:hover {{ background: {PANEL}; }}
        QTreeWidget::item:selected {{ background: {ACCENT_PALE}; color: {TEXT}; }}
        QCheckBox::indicator, QTreeWidget::indicator, QListWidget::indicator {{
            width: 14px; height: 14px; background: {SURFACE}; border: 1px solid {CHECK_BORDER}; border-radius: 4px;
        }}
        QCheckBox::indicator:hover, QTreeWidget::indicator:hover, QListWidget::indicator:hover,
        QCheckBox::indicator:focus {{ border-color: {ACCENT}; }}
        QCheckBox::indicator:checked, QTreeWidget::indicator:checked, QListWidget::indicator:checked {{
            background: {ACCENT}; border-color: {ACCENT}; image: url("{_CHECK_MARK}");
        }}
        QCheckBox::indicator:disabled {{ background: {PANEL}; border-color: {LINE}; }}
        QCheckBox::indicator:checked:disabled {{ background: {DISABLED}; }}
        #sidePanel QListWidget::item {{ padding: 4px 2px; border-radius: 6px; }}
        #sidePanel QListWidget::item:hover {{ background: {HOVER}; }}
        QHeaderView::section {{
            background: {SURFACE}; color: {MUTED}; border: none;
            border-bottom: 1px solid {LINE}; padding: 6px 4px;
        }}

        QSplitter::handle:horizontal {{ background: {SURFACE}; border-left: 1px solid {LINE}; }}
        QMenuBar {{ background: {PANEL}; }}
        QStatusBar {{ background: {PANEL}; color: {MUTED}; border-top: 1px solid {LINE}; }}
        QStatusBar::item {{ border: none; }}

        QScrollBar:vertical {{ background: transparent; width: 11px; margin: 0px; }}
        QScrollBar:horizontal {{ background: transparent; height: 11px; margin: 0px; }}
        QScrollBar::handle {{ background: {SCROLL}; border-radius: 3px; margin: 2px; }}
        QScrollBar::handle:hover {{ background: {SCROLL_HOVER}; }}
        QScrollBar::handle:vertical {{ min-height: 30px; }}
        QScrollBar::handle:horizontal {{ min-width: 30px; }}
        QScrollBar::add-line, QScrollBar::sub-line {{ width: 0px; height: 0px; }}
        QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
    """


# ==================== Widgets ====================

def make_primary(button: QPushButton) -> QPushButton:
    """Color the most important button of a view."""
    button.setProperty("primary", True)
    return button


def make_compact(button: QPushButton) -> QPushButton:
    """Leave out the space beside the text, for buttons with a fixed width."""
    button.setProperty("compact", True)
    return button


def set_property(widget: QWidget, name: str, value):
    """Change a property that the style sheet looks at."""
    widget.setProperty(name, value)
    widget.style().unpolish(widget)
    widget.style().polish(widget)


def set_role(widget: QWidget, role: str):
    """Color a label or button as 'muted', 'danger', 'success' or 'warning' text."""
    set_property(widget, "role", role)


def make_panel(widget: QWidget, name: str) -> QWidget:
    """Give a plain widget the background of a 'sidePanel' or 'contentPanel'."""
    widget.setObjectName(name)
    widget.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
    return widget


# ==================== Painting ====================

def scaled_font(font: QFont, change: int = 0, bold: bool = False) -> QFont:
    """Get a font some points larger or smaller."""
    result = QFont(font)
    result.setPointSize(max(7, font.pointSize() + change))
    result.setBold(bold)
    return result


def initials(name: str) -> str:
    """Get one or two letters for a name or address."""
    words = [word.lstrip("\"'([<") for word in name.split("@")[0].replace(",", " ").split()]
    words = [word for word in words if word[:1].isalnum()]
    if not words:
        return ""
    if len(words) == 1:
        return words[0][0].upper()
    if "," in name:  # 'Last, First'
        words = words[1:] + words[:1]
    return (words[0][0] + words[-1][0]).upper()


def draw_avatar(painter: QPainter, area: QRectF, name: str, key: str = ""):
    """Paint a circle with initials. The same key (or name) always gets the same color."""
    code = zlib.crc32((key or name).strip().lower().encode())
    background, text = AVATAR_COLORS[code % len(AVATAR_COLORS)][::-1 if _dark else 1]
    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor(background))
    painter.drawEllipse(area)
    font = QFont(painter.font())
    font.setPixelSize(max(8, int(area.height() * 0.38)))
    font.setWeight(QFont.Weight.DemiBold)
    painter.setFont(font)
    painter.setPen(QColor(text))
    painter.drawText(area, Qt.AlignmentFlag.AlignCenter, initials(name) or "?")
    painter.restore()


def draw_row(painter: QPainter, area: QRectF, selected: bool, hovered: bool):
    """Paint the rounded background of a selected or hovered row."""
    if selected or hovered:
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor(ACCENT_PALE if selected else HOVER))
        painter.drawRoundedRect(area, 7, 7)
