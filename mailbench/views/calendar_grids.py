"""The painted calendar views: a month, and a day or week with hours."""

from datetime import date, datetime, time, timedelta
from typing import Callable, Optional

from PySide6.QtCore import QEvent, QPointF, QRectF, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QFont, QFontMetrics, QPainter, QPen
from PySide6.QtWidgets import QFrame, QScrollArea, QToolTip, QVBoxLayout, QWidget

from mailbench import theme
from mailbench.calendar_data import (
    DAY, CalendarEvent, assign_columns, assign_lanes, format_time
)

NOW = QColor("#d93025")


class EventCanvas(QWidget):
    """Base for widgets that paint events and let the user click them."""

    eventSelected = Signal(object)  # CalendarEvent or None
    eventOpened = Signal(object)  # CalendarEvent
    createRequested = Signal(object, object, bool)  # start, end, all day
    dayOpened = Signal(object)  # date
    deleteRequested = Signal()
    menuRequested = Signal(object, object)  # CalendarEvent, global position

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self._events: list[CalendarEvent] = []
        self._color_of: Callable[[CalendarEvent], QColor] = lambda event: QColor(theme.ACCENT)
        self._selected_id: Optional[str] = None
        self._hits: list[tuple[QRectF, CalendarEvent]] = []
        self._day_hits: list[tuple[QRectF, date]] = []

    def set_events(self, events: list[CalendarEvent], color_of: Callable):
        self._events = events
        self._color_of = color_of
        self.update()

    def set_selected(self, event_id: Optional[str]):
        self._selected_id = event_id
        self.update()

    def _slot_at(self, position: QPointF) -> Optional[tuple[datetime, datetime, bool]]:
        """Get (start, end, all day) for a new event at a position."""
        raise NotImplementedError

    def _event_at(self, position: QPointF) -> Optional[CalendarEvent]:
        return next((e for rect, e in reversed(self._hits) if rect.contains(position)), None)

    def _day_at(self, position: QPointF) -> Optional[date]:
        return next((day for rect, day in self._day_hits if rect.contains(position)), None)

    # ==================== Input ====================

    def mousePressEvent(self, mouse):
        event = self._event_at(mouse.position())
        self.eventSelected.emit(event)
        if event and mouse.button() == Qt.MouseButton.RightButton:
            self.menuRequested.emit(event, mouse.globalPosition().toPoint())
        elif not event and mouse.button() == Qt.MouseButton.LeftButton:
            day = self._day_at(mouse.position())
            if day:
                self.dayOpened.emit(day)

    def mouseDoubleClickEvent(self, mouse):
        if mouse.button() != Qt.MouseButton.LeftButton or self._day_at(mouse.position()):
            return
        event = self._event_at(mouse.position())
        if event:
            self.eventOpened.emit(event)
            return
        slot = self._slot_at(mouse.position())
        if slot:
            self.createRequested.emit(*slot)

    def keyPressEvent(self, key):
        selected = next((e for e in self._events if e.id == self._selected_id), None)
        if selected and key.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self.eventOpened.emit(selected)
        elif selected and key.key() == Qt.Key.Key_Delete:
            self.deleteRequested.emit()
        else:
            super().keyPressEvent(key)

    def event(self, event):
        if event.type() == QEvent.Type.ToolTip:
            hit = self._event_at(QPointF(event.pos()))
            if hit:
                lines = [hit.summary or "(No title)", hit.time_text()]
                if hit.location:
                    lines.append(hit.location)
                # Escaped, as tooltips show HTML and titles can come from others
                text = "<br>".join(line.replace("&", "&amp;").replace("<", "&lt;") for line in lines)
                QToolTip.showText(event.globalPos(), f"<qt>{text}</qt>", self)
            else:
                QToolTip.hideText()
            return True
        return super().event(event)

    # ==================== Painting ====================

    def _paint_event(self, painter: QPainter, rect: QRectF, event: CalendarEvent, text: str,
                     filled: bool = True, wrap: bool = False):
        """Paint an event as a colored block, or as a dot and text if not filled."""
        self._hits.append((rect, event))
        color = self._color_of(event)
        selected = event.id == self._selected_id
        text_rect = rect.adjusted(5, 1, -3, -1)
        tentative = event.free_busy in ("Free", "Tentative")

        if filled:
            light = tentative or event.is_cancelled
            painter.setPen(QPen(color.darker(160) if selected else color if light else QColor(theme.SURFACE),
                                2 if selected else 1))
            painter.setBrush(color.lighter(100) if not light else QColor(theme.SURFACE))
            painter.drawRoundedRect(rect.adjusted(0.5, 0.5, -0.5, -0.5), 3, 3)
            painter.setPen(QColor(theme.TEXT if light else "#222222" if color.lightnessF() > 0.62 else "white"))
        else:
            if selected:
                painter.setPen(Qt.PenStyle.NoPen)
                painter.setBrush(QColor(theme.ACCENT_PALE))
                painter.drawRoundedRect(rect, 3, 3)
            painter.setPen(QPen(color, 1.5))
            painter.setBrush(QColor(theme.SURFACE) if tentative else color)
            painter.drawEllipse(QPointF(rect.left() + 7, rect.center().y()), 3, 3)
            text_rect.setLeft(rect.left() + 14)
            painter.setPen(QColor(theme.TEXT))

        font = QFont(self.font())
        font.setStrikeOut(event.is_cancelled)
        painter.setFont(font)
        if wrap:
            painter.save()
            painter.setClipRect(text_rect, Qt.ClipOperation.IntersectClip)
            # Leave out the lines that don't fit completely, but always show the title
            flags = Qt.AlignmentFlag.AlignTop | Qt.TextFlag.TextWordWrap
            lines = text.split("\n")
            while len(lines) > 1 and painter.boundingRect(
                    text_rect, flags, "\n".join(lines)).height() > text_rect.height():
                lines.pop()
            painter.drawText(text_rect, flags, "\n".join(lines))
            painter.restore()
        else:
            elided = QFontMetrics(font).elidedText(
                text.replace("\n", " "), Qt.TextElideMode.ElideRight, int(text_rect.width()))
            painter.drawText(text_rect, Qt.AlignmentFlag.AlignVCenter, elided)
        painter.setFont(self.font())

    def _paint_day_number(self, painter: QPainter, rect: QRectF, text: str, today: bool, muted: bool):
        """Paint a clickable day, marked if it's today."""
        if today:
            width = QFontMetrics(self.font()).horizontalAdvance(text) + 14
            pill = QRectF(rect.center().x() - width / 2, rect.top() + 1, width, rect.height() - 2)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(theme.ACCENT))
            painter.drawRoundedRect(pill, pill.height() / 2, pill.height() / 2)
        painter.setPen(QColor("white") if today else QColor(theme.MUTED) if muted else QColor(theme.TEXT))
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, text)


class MonthView(EventCanvas):
    """Six weeks around a month."""

    WEEKS = 6

    def __init__(self, parent=None):
        super().__init__(parent)
        self._first = date.today()
        self._month = self._first.month
        self.setMinimumSize(420, 320)

    def set_month(self, first_shown: date, month: int):
        self._first = first_shown
        self._month = month
        self.update()

    def _geometry(self) -> tuple[float, float, float]:
        """Get (header height, column width, row height)."""
        header = QFontMetrics(self.font()).height() + 8
        return header, self.width() / 7, (self.height() - header) / self.WEEKS

    def _slot_at(self, position):
        header, column_width, row_height = self._geometry()
        if position.y() < header:
            return None
        week = min(self.WEEKS - 1, int((position.y() - header) / row_height))
        column = max(0, min(6, int(position.x() / column_width)))
        day = datetime.combine(self._first + (week * 7 + column) * DAY, time(0))
        return day, day + DAY, True

    def paintEvent(self, _):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.fillRect(self.rect(), QColor(theme.SURFACE))
        self._hits.clear()
        self._day_hits.clear()
        header, column_width, row_height = self._geometry()
        line = QFontMetrics(self.font()).height() + 4
        today = date.today()

        painter.setPen(QColor(theme.MUTED))
        for column in range(7):
            painter.drawText(QRectF(column * column_width, 0, column_width, header),
                             Qt.AlignmentFlag.AlignCenter, f"{self._first + column * DAY:%a}")

        for week in range(self.WEEKS):
            top = header + week * row_height
            week_start = self._first + week * 7 * DAY
            for column in range(7):
                day = week_start + column * DAY
                cell = QRectF(column * column_width, top, column_width, row_height)
                if day.month != self._month:
                    painter.fillRect(cell, QColor(theme.OTHER_MONTH))
                painter.setPen(QColor(theme.LINE))
                painter.drawLine(cell.topLeft(), cell.topRight())
                if column:
                    painter.drawLine(cell.topLeft(), cell.bottomLeft())
                number = QRectF(cell.left(), top + 1, column_width, line)
                self._day_hits.append((number, day))
                text = f"{day:%b} {day.day}" if day.day == 1 else str(day.day)
                self._paint_day_number(painter, number, text, day == today, day.month != self._month)

            # Events that don't fit are counted per day, which takes a row itself
            lanes = assign_lanes(self._events, week_start, 7)
            fitting = max(0, int((row_height - line - 4) / line))
            if any(lane >= fitting for _, lane, _, _ in lanes):
                fitting = max(0, fitting - 1)
            hidden = [0] * 7
            for event, lane, first, last in lanes:
                if lane >= fitting:
                    for column in range(first, last + 1):
                        hidden[column] += 1
                    continue
                rect = QRectF(first * column_width + 3, top + line + 3 + lane * line,
                              (last - first + 1) * column_width - 6, line - 2)
                block = event.all_day or event.first_day != event.last_day
                title = event.summary or "(No title)"
                if not event.all_day and event.first_day >= week_start:
                    title = f"{format_time(event.start)} {title}"
                self._paint_event(painter, rect, event, title, filled=block)
            for column, count in enumerate(hidden):
                if count:
                    rect = QRectF(column * column_width + 3, top + line + 3 + fitting * line,
                                  column_width - 6, line - 2)
                    self._day_hits.append((rect, week_start + column * DAY))
                    painter.setPen(QColor(theme.MUTED))
                    painter.drawText(rect.adjusted(5, 0, 0, 0), Qt.AlignmentFlag.AlignVCenter,
                                     f"+{count} more")


class _DayColumns(EventCanvas):
    """Shared by the header and the hours of the time grid."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._first = date.today()
        self._days = 7

    def set_days(self, first: date, days: int):
        self._first = first
        self._days = days
        self.updateGeometry()
        self.update()

    def gutter(self) -> float:
        return QFontMetrics(self.font()).horizontalAdvance("12:00 PM") + 12

    def _column_width(self) -> float:
        return (self.width() - self.gutter()) / self._days

    def _column_at(self, x: float) -> int:
        return max(0, min(self._days - 1, int((x - self.gutter()) / self._column_width())))


class DayHeader(_DayColumns):
    """Day names, and the events that take whole days."""

    MAX_LANES = 6

    def set_events(self, events, color_of):
        super().set_events([e for e in events if is_block(e)], color_of)
        lanes = 1 + max((lane for _, lane, _, _ in self._lanes()), default=0)
        line = QFontMetrics(self.font()).height() + 4
        self.setFixedHeight(int(line * (1 + min(lanes, self.MAX_LANES)) + 14))

    def _lanes(self):
        return assign_lanes(self._events, self._first, self._days)

    def _slot_at(self, position):
        if position.x() < self.gutter():
            return None
        day = datetime.combine(self._first + self._column_at(position.x()) * DAY, time(0))
        return day, day + DAY, True

    def paintEvent(self, _):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.fillRect(self.rect(), QColor(theme.SURFACE))
        self._hits.clear()
        self._day_hits.clear()
        gutter, column_width = self.gutter(), self._column_width()
        line = QFontMetrics(self.font()).height() + 4

        for column in range(self._days):
            day = self._first + column * DAY
            rect = QRectF(gutter + column * column_width, 2, column_width, line + 2)
            self._day_hits.append((rect, day))
            self._paint_day_number(painter, rect, f"{day:%a} {day.day}", day == date.today(), False)
        painter.setPen(QColor(theme.MUTED))
        painter.drawText(QRectF(0, line + 7, gutter - 6, line), Qt.AlignmentFlag.AlignRight, "all day")

        hidden = [0] * self._days
        lanes = self._lanes()
        fitting = self.MAX_LANES
        if any(lane >= fitting for _, lane, _, _ in lanes):
            fitting -= 1
        for event, lane, first, last in lanes:
            if lane >= fitting:
                for column in range(first, last + 1):
                    hidden[column] += 1
                continue
            rect = QRectF(gutter + first * column_width + 2, line + 7 + lane * line,
                          (last - first + 1) * column_width - 4, line - 2)
            self._paint_event(painter, rect, event, event.summary or "(No title)")
        for column, count in enumerate(hidden):
            if count:
                rect = QRectF(gutter + column * column_width + 2, line + 7 + fitting * line,
                              column_width - 4, line - 2)
                painter.setPen(QColor(theme.MUTED))
                painter.drawText(rect, Qt.AlignmentFlag.AlignVCenter, f"  +{count} more")
        painter.setPen(QColor(theme.LINE))
        painter.drawLine(0, self.height() - 1, self.width(), self.height() - 1)


class HoursView(_DayColumns):
    """Events placed by hour."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._drag_from: Optional[tuple[int, int]] = None  # (column, minutes)
        self._drag_to = 0
        self.update_height()

        # Keep the line at the current time moving
        self._timer = QTimer(self)
        self._timer.timeout.connect(self.update)
        self._timer.start(60000)

    def update_height(self):
        self._hour_height = max(44, QFontMetrics(self.font()).height() * 2 + 8)
        self.setFixedHeight(self._hour_height * 24)

    def y_of(self, minutes: float) -> float:
        return minutes * self._hour_height / 60

    def _minutes_at(self, y: float) -> int:
        """Get the half hour at a position, as minutes since midnight."""
        return max(0, min(23 * 60 + 30, int(y / self._hour_height * 2) * 30))

    def _times(self, column: int, start: int, end: int) -> tuple[datetime, datetime]:
        day = datetime.combine(self._first + column * DAY, time(0))
        return day + timedelta(minutes=start), day + timedelta(minutes=end)

    def _slot_at(self, position):
        if position.x() < self.gutter():
            return None
        minutes = self._minutes_at(position.y())
        return *self._times(self._column_at(position.x()), minutes, minutes + 60), False

    # Dragging over empty space creates an event of that length

    def mousePressEvent(self, mouse):
        super().mousePressEvent(mouse)
        self._drag_from = None
        if (mouse.button() == Qt.MouseButton.LeftButton and mouse.position().x() >= self.gutter()
                and not self._event_at(mouse.position())):
            minutes = self._minutes_at(mouse.position().y())
            self._drag_from = (self._column_at(mouse.position().x()), minutes)
            self._drag_to = minutes

    def mouseMoveEvent(self, mouse):
        if self._drag_from:
            self._drag_to = self._minutes_at(mouse.position().y())
            self.update()

    def mouseReleaseEvent(self, mouse):
        if self._drag_from:
            column, minutes = self._drag_from
            self._drag_from = None
            self.update()
            if minutes != self._drag_to:
                first, last = sorted((minutes, self._drag_to))
                self.createRequested.emit(*self._times(column, first, last + 30), False)

    def paintEvent(self, _):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        painter.fillRect(self.rect(), QColor(theme.SURFACE))
        self._hits.clear()
        gutter, column_width = self.gutter(), self._column_width()
        now = datetime.now()
        today_column = (now.date() - self._first).days
        show_now = 0 <= today_column < self._days

        if show_now and self._days > 1:
            painter.fillRect(QRectF(gutter + today_column * column_width, 0, column_width, self.height()),
                             QColor(theme.TODAY_FILL))
        for hour in range(24):
            y = self.y_of(hour * 60)
            painter.setPen(QColor(theme.FAINT_LINE))
            painter.drawLine(QPointF(gutter, y + self._hour_height / 2),
                             QPointF(self.width(), y + self._hour_height / 2))
            if hour:
                painter.setPen(QColor(theme.LINE))
                painter.drawLine(QPointF(gutter, y), QPointF(self.width(), y))
                painter.setPen(QColor(theme.MUTED))
                label = f"{(hour - 1) % 12 + 1} {'AM' if hour < 12 else 'PM'}"
                painter.drawText(QRectF(0, y - 12, gutter - 6, 24),
                                 Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, label)
        painter.setPen(QColor(theme.LINE))
        for column in range(self._days):
            x = gutter + column * column_width
            painter.drawLine(QPointF(x, 0), QPointF(x, self.height()))

        for column in range(self._days):
            self._paint_day(painter, self._first + column * DAY, gutter + column * column_width, column_width)

        if self._drag_from and self._drag_from[1] != self._drag_to:
            column, minutes = self._drag_from
            first, last = sorted((minutes, self._drag_to))
            painter.setPen(QColor(theme.ACCENT))
            painter.setBrush(QColor(26, 115, 232, 60))
            painter.drawRoundedRect(
                QRectF(gutter + column * column_width + 2, self.y_of(first), column_width - 4,
                       self.y_of(last + 30 - first)), 3, 3)

        if show_now:
            y = self.y_of(now.hour * 60 + now.minute)
            x = gutter + today_column * column_width
            painter.setPen(QPen(NOW, 1.5))
            painter.drawLine(QPointF(x, y), QPointF(x + column_width, y))
            painter.setBrush(NOW)
            painter.drawEllipse(QPointF(x, y), 3.5, 3.5)

    def _paint_day(self, painter: QPainter, day: date, left: float, width: float):
        midnight = datetime.combine(day, time(0))
        events = [e for e in self._events if not is_block(e) and e.overlaps(day, day + DAY)]
        spans = []
        for event in events:
            start = max(0.0, (event.start - midnight).total_seconds() / 60)
            end = min(1440.0, (event.end - midnight).total_seconds() / 60)
            # Short events still need room for their title
            end = max(end, start + 25)
            spans.append((min(start, 1415.0), min(end, 1440.0)))
        for event, (start, end), (column, columns) in zip(events, spans, assign_columns(spans)):
            part = (width - 8) / columns
            rect = QRectF(left + 2 + column * part, self.y_of(start) + 1, part - 1, self.y_of(end - start) - 1)
            title = event.summary or "(No title)"
            if end - start >= 45:
                text = f"{title}\n{format_time(event.start)}"
                if event.location:
                    text += f"\n{event.location}"
                self._paint_event(painter, rect, event, text, wrap=True)
            else:
                self._paint_event(painter, rect, event, f"{title}, {format_time(event.start)}")


def is_block(event: CalendarEvent) -> bool:
    """Check if an event belongs above the hours: all-day, or a day or longer."""
    return event.all_day or event.end - event.start >= DAY


class TimeGridView(QWidget):
    """A day or week: the header, and the hours in a scroll area below."""

    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)
        self.header = DayHeader()
        self.hours = HoursView()
        self._scroll = QScrollArea()
        self._scroll.setWidgetResizable(True)
        self._scroll.setFrameShape(QFrame.Shape.NoFrame)
        self._scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self._scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOn)
        self._scroll.setWidget(self.hours)
        self._header_layout = QVBoxLayout()
        self._header_layout.addWidget(self.header)
        layout.addLayout(self._header_layout)
        layout.addWidget(self._scroll, 1)
        self._scrolled = False

    def set_days(self, first: date, days: int):
        self.header.set_days(first, days)
        self.hours.set_days(first, days)

    def set_events(self, events: list[CalendarEvent], color_of: Callable):
        self.header.set_events(events, color_of)
        self.hours.set_events(events, color_of)

    def set_selected(self, event_id: Optional[str]):
        self.header.set_selected(event_id)
        self.hours.set_selected(event_id)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        # Line the header's columns up with the hours, which have a scroll bar next to them
        self._header_layout.setContentsMargins(0, 0, self._scroll.verticalScrollBar().sizeHint().width(), 0)

    def showEvent(self, event):
        super().showEvent(event)
        self.hours.update_height()
        if not self._scrolled:
            # Start at the working day
            self._scrolled = True
            QTimer.singleShot(0, self._scroll_to_morning)

    def _scroll_to_morning(self):
        self._scroll.verticalScrollBar().setValue(int(self.hours.y_of(7 * 60 + 30)))
