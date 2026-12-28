"""The colors, style sheet and painted parts shared by all modules."""
# set_theme() defines the color names, which the linter can't see
# ruff: noqa: F821

import sys
import zlib
from pathlib import Path

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QFont, QPainter, QPalette
from PySide6.QtWidgets import QPushButton, QWidget

from mailbench.folder_items import NOTE_COLORS

# name: (light, dark). Read them as theme.NAME when needed, as set_theme() changes them.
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
    "PLACEHOLDER": ("#80868b", "#80868b"),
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
    "MARKED": ("#f1f6fe", "#232b38"),  # Unread messages
    "NOTE": ("#ffffff", "#303136"),  # Card without a color
}
_NOTES_DARK = {"Yellow": "#574c1e", "Pink": "#5a3040", "Green": "#2c4a2f", "Blue": "#28405f"}
# Dark themes that aren't nearly black. The other colors are mixed from these, see _mixed_colors().
_MAIN_COLORS = ("SURFACE", "PANEL", "LINE", "BORDER", "ACCENT_PALE", "ACCENT", "ACCENT_TEXT", "TEXT", "MUTED")
_TINTED = {
    "Slate": ("#2b3444", "#364154", "#566479", "#74839b", "#345285", "#2f72d6", "#a3c5fb", "#e8edf5", "#b3bfd0"),
    "Lagoon": ("#1f3a40", "#29484f", "#47696f", "#648a91", "#1c5b62", "#14808a", "#7fd6de", "#e4f1f2", "#a9c4c8"),
    "Forest": ("#26382f", "#31463b", "#506a5b", "#6d8a79", "#2c5842", "#2d8255", "#8fdcb0", "#e8f0ea", "#b0c4b7"),
    "Plum": ("#352c42", "#423753", "#62547a", "#81719b", "#5b4684", "#8259c9", "#cdb4fa", "#eee9f5", "#c0b4d0"),
    "Mocha": ("#3a322c", "#483e37", "#6a5d53", "#8a7b6f", "#6b4d33", "#ab6028", "#f2bd8f", "#f3ece5", "#c9bbae"),
    "Graphite": ("#3a3d42", "#474b51", "#666b73", "#858b94", "#395680", "#2f72d6", "#adcbfa", "#f0f1f3", "#c1c5cb"),
}
DARK_THEMES = ("Dark", *_TINTED)
_dark = False
_CHECK_MARK = (Path(__file__).parent / "resources" / "check.svg").as_posix()


def _mix(first: str, second: str, share: float) -> str:
    """Get a color between two others, with this share of the second one."""
    pairs = zip(QColor(first).getRgb()[:3], QColor(second).getRgb()[:3])
    return QColor(*(round(a + (b - a) * share) for a, b in pairs)).name()


def _mixed_colors(theme: str) -> dict:
    """Get the colors of a tinted theme that differ from the dark ones."""
    c = dict(zip(_MAIN_COLORS, _TINTED[theme]))
    return {
        **c,
        "ACCENT_HOVER": _mix(c["ACCENT"], "#ffffff", 0.12),
        "BUTTON": _mix(c["PANEL"], c["LINE"], 0.35),
        "HOVER": _mix(c["PANEL"], c["LINE"], 0.35),
        "FAINT_LINE": _mix(c["SURFACE"], c["LINE"], 0.45),
        "CHECK_BORDER": _mix(c["BORDER"], c["TEXT"], 0.35),
        "DISABLED": _mix(c["SURFACE"], c["MUTED"], 0.55),
        "PLACEHOLDER": _mix(c["SURFACE"], c["MUTED"], 0.8),
        "SELECTION": _mix(c["ACCENT_PALE"], c["ACCENT"], 0.35),
        "DANGER": "#f9a49c",
        "DANGER_PALE": _mix(c["SURFACE"], "#b3261e", 0.45),
        "SUCCESS": "#93dba8",
        "DROP": _mix(c["ACCENT_PALE"], c["ACCENT"], 0.55),
        "BANNER": _mix(c["SURFACE"], "#8a6a10", 0.45),
        "BANNER_TEXT": "#f5e6b8",
        "BANNER_HOVER": _mix(c["SURFACE"], "#8a6a10", 0.7),
        "SCROLL": c["BORDER"],
        "SCROLL_HOVER": _mix(c["BORDER"], c["TEXT"], 0.35),
        "OTHER_MONTH": _mix(c["SURFACE"], c["PANEL"], 0.6),
        "TODAY_FILL": _mix(c["SURFACE"], c["ACCENT_PALE"], 0.5),
        "MARKED": _mix(c["SURFACE"], c["ACCENT_PALE"], 0.35),
        "NOTE": _mix(c["PANEL"], c["LINE"], 0.35),
    }


def set_theme(theme: str):
    """Switch to the colors of 'Light' or one of DARK_THEMES. Windows need the new palette and style sheet after it."""
    global _dark
    _dark = theme != "Light"
    colors = {name: pair[_dark] for name, pair in _COLORS.items()}
    if theme in _TINTED:
        colors.update(_mixed_colors(theme))
    globals().update(colors)


def is_dark() -> bool:
    """Check if the colors of a dark theme are in use."""
    return _dark


set_theme("Light")


def paper_colors(count: int) -> list[str]:
    """Get what an email's white background, and ever darker grays, need to be to fit the dark colors.

    The browser engine shows light backgrounds dark by turning their lightness around, but white nearly black. So
    this turns SURFACE around, and gets lighter for the grays, which then end up a little darker than SURFACE.
    """
    paper = _turn_lightness(SURFACE)
    return [_mix(paper, "#ffffff", 0.6 * step / max(1, count - 1)) for step in range(count)]


def _turn_lightness(color: str) -> str:
    """Make a dark color light, or the reverse, like the browser engine does: from L to 110 - L in CIELAB."""
    red, green, blue = (part / 12.92 if part <= 0.04045 else ((part + 0.055) / 1.055) ** 2.4
                        for part in QColor(color).getRgbF()[:3])
    x = (0.4124 * red + 0.3576 * green + 0.1805 * blue) / 0.9505
    y = 0.2126 * red + 0.7152 * green + 0.0722 * blue
    z = (0.0193 * red + 0.1192 * green + 0.9505 * blue) / 1.089
    fx, fy, fz = (part ** (1 / 3) if part > 0.008856 else 7.787 * part + 16 / 116 for part in (x, y, z))
    change = (110 - 2 * (116 * fy - 16)) / 116  # The same for all three keeps the color
    x, y, z = ((part + change) ** 3 if part + change > 0.2069 else (part + change - 16 / 116) / 7.787
               for part in (fx, fy, fz))
    x, z = x * 0.9505, z * 1.089
    linear = (3.2406 * x - 1.5372 * y - 0.4986 * z, -0.9689 * x + 1.8758 * y + 0.0415 * z,
              0.0557 * x - 0.2040 * y + 1.0570 * z)
    return QColor.fromRgbF(*(min(1.0, max(0.0, 12.92 * part if part <= 0.0031308 else 1.055 * part ** (1 / 2.4) - 0.055))
                             for part in linear)).name()


def note_color(name: str) -> str:
    """Get the color of a note's card."""
    return (_NOTES_DARK if _dark else NOTE_COLORS).get(name, NOTE)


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
        (role.PlaceholderText, PLACEHOLDER), (role.ToolTipBase, SURFACE), (role.ToolTipText, TEXT),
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
        TagBox {{ background: {SURFACE}; border: 1px solid {BORDER}; border-radius: 6px; }}
        TagBox[active="true"] {{ border-color: {ACCENT}; }}
        TagBox:disabled {{ background: {PANEL}; }}
        #searchBox {{ background: {PANEL}; border: 1px solid {PANEL}; border-radius: 8px; }}
        #searchBox[active="true"] {{ background: {SURFACE}; border-color: {ACCENT}; }}
        TagBox QLineEdit, TagBox QLineEdit:focus {{ background: transparent; border: none; border-radius: 0px; padding: 0px 2px; }}
        #undoBar {{ background: {SURFACE}; border: 1px solid {ACCENT}; border-radius: 8px; }}
        #tag {{ background: {ACCENT_PALE}; border-radius: 6px; }}
        #tag QLabel {{ color: {ACCENT_TEXT}; }}
        #tag QToolButton {{
            background: transparent; color: {ACCENT_TEXT}; border: none; border-radius: 4px; padding: 0px 4px;
        }}
        #tag QToolButton:hover {{ background: {SELECTION}; }}
        #searchSuggestions {{ background: {SURFACE}; border: 1px solid {BORDER}; border-radius: 6px; padding: 3px; }}
        #searchSuggestions::item {{ color: {TEXT}; padding: 5px 6px; border-radius: 4px; }}
        #searchSuggestions::item:selected {{ background: {ACCENT_PALE}; color: {TEXT}; }}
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


def draw_row(painter: QPainter, area: QRectF, selected: bool, hovered: bool, marked: bool = False):
    """Paint the rounded background of a selected or hovered row. A marked one has a color and a bar in front."""
    if not (selected or hovered or marked):
        return
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor(ACCENT_PALE if selected else HOVER if hovered else MARKED))
    painter.drawRoundedRect(area, 7, 7)
    if marked:
        painter.setBrush(QColor(ACCENT_TEXT))
        painter.drawRoundedRect(QRectF(area.left(), area.top() + 7, 4, area.height() - 14), 2, 2)
