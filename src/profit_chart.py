"""Cumulative profit, with a keyboard and mouse readout for each active period."""
from bisect import bisect_left
import math

from PyQt6.QtCore import QPointF, QRectF, Qt
from PyQt6.QtGui import QColor, QLinearGradient, QPainter, QPainterPath, QPen
from PyQt6.QtWidgets import QWidget

try:
    from src.bet_details import format_money
    from src.stats_metrics import series
except ModuleNotFoundError:
    from bet_details import format_money
    from stats_metrics import series


def scale(low, high):
    if low == high:
        return -1, 1, 1
    raw = max(0.01, (high - low) / 4)
    unit = 10 ** math.floor(math.log10(raw))
    step = next(n * unit for n in (1, 2, 2.5, 5, 10) if n * unit >= raw)
    return math.floor(low / step), math.ceil(high / step), step


class ProfitChart(QWidget):
    def __init__(self, readout):
        super().__init__()
        self.readout = readout
        self.setMouseTracking(True)
        self.setMinimumHeight(98)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setAccessibleName("Cumulative profit by recorded date. Use left and right arrows to inspect periods.")
        self.points = []
        self.xs = []
        self.active = None
        self.empty = "No recorded results"

    def set_series(self, events, interval, empty):
        self.interval = interval
        self.empty = empty
        self.points = series(events, interval)
        self.xs = []
        self._select(None)

    def period_name(self, point):
        if self.interval == "Monthly":
            return point.period.strftime("%b %Y")
        if self.interval == "Weekly":
            return point.period.strftime("Week of %d %b %Y")
        return point.period.strftime("%d %b %Y")

    def _select(self, index):
        self.active = index
        text = ""
        if self.points:
            if index is None:
                text = "Dated profit  " + format_money(self.points[-1].total, True)
                text += "   ·   Hover or use ← → for details"
            else:
                point = self.points[index]
                text = (f"{self.period_name(point)}   ·   Bets {point.count}   ·   "
                        f"Change {format_money(point.change, True)}   ·   Total {format_money(point.total, True)}")
        self.readout.setText(text)
        self.readout.setToolTip(text)
        self.setAccessibleDescription(text or self.empty)
        self.update()

    def mouseMoveEvent(self, event):
        if not self.xs:
            return
        x = event.position().x()
        index = min(bisect_left(self.xs, x), len(self.xs) - 1)
        if index and abs(x - self.xs[index - 1]) < abs(x - self.xs[index]):
            index -= 1
        if index != self.active:
            self._select(index)

    def leaveEvent(self, event):
        self._select(None)
        super().leaveEvent(event)

    def focusOutEvent(self, event):
        self._select(None)
        super().focusOutEvent(event)

    def keyPressEvent(self, event):
        if self.points and event.key() in (Qt.Key.Key_Left, Qt.Key.Key_Right):
            last = len(self.points) - 1
            if event.key() == Qt.Key.Key_Left:
                if self.active is None:
                    self._select(last)
                else:
                    self._select(max(0, self.active - 1))
            else:
                if self.active is None:
                    self._select(0)
                else:
                    self._select(min(last, self.active + 1))
            return
        super().keyPressEvent(event)

    def paintEvent(self, event):
        painter = QPainter(self)
        try:
            self._draw(painter)
        finally:
            painter.end()

    def _draw(self, p):
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        dark = self.palette().window().color().lightness() < 128
        muted, grid, accent = QColor("#52617a"), QColor("#dce3f0"), QColor("#2055c6")
        if dark:
            muted, grid, accent = QColor("#bcc5dc"), QColor("#424961"), QColor("#93baff")
        p.setPen(muted)
        if not self.points:
            p.drawText(self.rect(), Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, self.empty)
            return
        font = p.font()
        font.setPixelSize(11)
        p.setFont(font)
        values = [0.0] + [point.total for point in self.points]
        lo, hi, step = scale(min(values), max(values))
        def tick(value):
            if step < 1:
                return f"€{value:.2f}"
            return f"€{value:,.1f}".removesuffix(".0")
        width = max(p.fontMetrics().horizontalAdvance(tick(v * step)) for v in (lo, hi))
        left, right = width + 10, self.width() - 9
        top, bottom = 9, self.height() - 23
        def y(value):
            return bottom - (value / step - lo) * (bottom - top) / (hi - lo)
        for i in range(lo, hi + 1):
            height = y(i * step)
            p.setPen(muted)
            p.drawText(QRectF(0, height - 8, width + 1, 16),
                       Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter, tick(i * step))
            if i != 0:
                p.setPen(grid)
            p.drawLine(QPointF(left, height), QPointF(right, height))

        first = self.points[0].index - 1
        span = self.points[-1].index - first
        spacing = (right - left) / span
        self.xs = [left + spacing * (point.index - first) for point in self.points]
        line = QPainterPath(QPointF(left, y(0)))
        previous = first
        for x, point in zip(self.xs, self.points):
            if point.index > previous + 1:
                line.lineTo(x - spacing, line.currentPosition().y())
            line.lineTo(x, y(point.total))
            previous = point.index
        area = QPainterPath(line)
        area.lineTo(right, y(0))
        area.closeSubpath()
        fill = QLinearGradient(0, top, 0, bottom)
        shade = QColor(accent)
        shade.setAlpha(55)
        fill.setColorAt(0, shade)
        shade.setAlpha(12)
        fill.setColorAt(1, shade)
        p.fillPath(area, fill)
        p.setPen(QPen(accent, 2.2))
        p.drawPath(line)
        selected = self.active
        if selected is None:
            selected = len(self.points) - 1
        x = self.xs[selected]
        if self.active is not None:
            p.setPen(QPen(muted, 1, Qt.PenStyle.DashLine))
            p.drawLine(QPointF(x, top), QPointF(x, bottom))
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(accent)
        p.drawEllipse(QPointF(x, y(self.points[selected].total)), 4, 4)

        p.setPen(muted)
        last_edge = 0
        for i, (x, point) in enumerate(zip(self.xs, self.points)):
            label = self.period_name(point).removeprefix("Week of ")
            size = p.fontMetrics().horizontalAdvance(label) + 4
            start = min(self.width() - size, max(0, x - size / 2))
            if start < last_edge or (i < len(self.points) - 1 and start + size + 12 > self.width() - 82):
                continue
            p.drawText(QRectF(start, bottom + 5, size, 17), Qt.AlignmentFlag.AlignCenter, label)
            last_edge = start + size + 34
