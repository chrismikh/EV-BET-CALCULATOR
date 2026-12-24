"""Calculator comparison cards and the sortable historical odds view."""
from PyQt6.QtCore import QEvent, Qt
from PyQt6.QtGui import QBrush
from PyQt6.QtWidgets import (
    QApplication, QButtonGroup, QFrame, QGridLayout, QHBoxLayout, QHeaderView,
    QLineEdit, QMessageBox, QPushButton, QSizePolicy, QTableWidget,
    QTableWidgetItem, QVBoxLayout, QWidget,
)

try:
    from src.bet_validation import optional_number
    from src.navigation import caption, combo
    from src.utils import calc_true_prob, fmt_ev, fmt_wr, format_odds, round_odds_key
except ModuleNotFoundError:
    from bet_validation import optional_number
    from navigation import caption, combo
    from utils import calc_true_prob, fmt_ev, fmt_wr, format_odds, round_odds_key


METHOD = (
    "Break-even is 1 divided by the decimal odds. Historical win rate counts wins "
    "and losses at that price for your filters and bet timing. Pending and void bets are excluded.\n\n"
    "To reduce the effect of small samples, the calculation adds the equivalent of 50 bets "
    "at the break-even rate. With 50 recorded bets, both rates carry equal weight.\n\n"
    "Estimated EV = (adjusted win rate × decimal odds − 1) × 100%."
)
SAMPLES = (
    "Very small (1–9), small (10–49), moderate (50–199), large (200+). "
    "These labels describe the amount of history. Even a large sample can be unrepresentative."
)


def sample_label(count):
    if not count:
        return "No history"
    if count < 10:
        return "Very small"
    if count < 50:
        return "Small"
    if count < 200:
        return "Moderate"
    return "Large"


def ev_display(rate, odds, count):
    text, value = fmt_ev(rate, odds, count)
    if value is None:
        return "—", None, ""
    if round(value * 100, 2) == 0:
        return "0.00%", value, ""
    if value > 0:
        return "+" + text, value, "positiveColor"
    return text, value, "negativeColor"


def timing_sample(values, live):
    live_rate, pre_rate, live_count, pre_count = values
    if live:
        return live_rate, live_count or 0
    return pre_rate, pre_count or 0


class OddsCard(QFrame):
    def __init__(self, letter, hint):
        super().__init__()
        self.setObjectName("OddsCard")
        self.letter = letter
        self.key = None
        self.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        content = QVBoxLayout(self)
        content.setContentsMargins(15, 12, 15, 12)
        content.setSpacing(10)
        top = QHBoxLayout()
        name = "Odds " + letter
        top.addWidget(caption(name, "PriceTitle"))
        self.field = QLineEdit()
        self.field.setPlaceholderText(hint)
        self.field.setAccessibleName(name)
        self.field.setClearButtonEnabled(True)
        self.field.setMaximumWidth(145)
        top.addWidget(self.field, 1)
        top.addStretch()
        self.ev_title = caption("Live EV")
        self.ev_title.setToolTip(METHOD)
        top.addWidget(self.ev_title)
        self.ev = caption("—", "EVValue")
        self.ev.setToolTip(METHOD)
        top.addWidget(self.ev)
        content.addLayout(top)
        grid = QGridLayout()
        grid.setContentsMargins(0, 0, 0, 0)
        grid.setVerticalSpacing(2)
        self.break_even = caption("—", "Rate")
        self.historical = caption("—", "Rate")
        self.adjusted = caption("—", "Rate")
        for i, (title, value) in enumerate((
            ("Break-even", self.break_even), ("Historical win rate", self.historical),
            ("Adjusted win rate", self.adjusted),
        )):
            label = caption(title)
            label.setToolTip(METHOD)
            value.setAccessibleName(title)
            grid.addWidget(label, 0, i)
            grid.addWidget(value, 1, i)
            grid.setColumnStretch(i, 1)
        content.addLayout(grid)
        self.message = caption("", "SampleNote")
        self.message.setToolTip(SAMPLES)
        content.addWidget(self.message)

    def update_price(self, odds_index, timing, minimum):
        self.key = None
        self.ev_title.setText(timing + " EV")
        self.ev.setAccessibleName(timing + " estimated EV")
        for label in (self.ev, self.break_even, self.historical, self.adjusted):
            label.setText("—")
        self.ev.setStyleSheet("")
        self.message.setStyleSheet("")
        self.field.setStyleSheet("")
        text = self.field.text().strip()
        if not text:
            self.message.setText("Enter decimal odds or pick a row below.")
            if self.letter == "B":
                self.message.setText("Optional · Add a second price to compare.")
            return
        odds = optional_number(text, 1)
        app = QApplication.instance()
        if odds is None:
            color = app.property("negativeColor").name()
            self.field.setStyleSheet(f"QLineEdit {{ border-color: {color}; }}")
            self.message.setStyleSheet(f"color: {color};")
            self.message.setText("Enter decimal odds of at least 1.00.")
            return
        self.key = round_odds_key(odds)
        self.break_even.setText(fmt_wr(1 / odds))
        values = odds_index.get(self.key, (None, None, None, None))
        rate, count = timing_sample(values, timing == "Live")
        if not count:
            self.message.setText(f"No settled {timing.lower()} bets at these odds for these filters.")
            return
        self.historical.setText(fmt_wr(rate))
        self.adjusted.setText(fmt_wr(calc_true_prob(odds, rate, count)))
        ev_text, _, tone = ev_display(rate, odds, count)
        self.ev.setText(ev_text)
        if tone:
            self.ev.setStyleSheet(f"color: {app.property(tone).name()};")
        noun = "bets"
        if count == 1:
            noun = "bet"
        note = f"{count:,} {noun}   ·   {sample_label(count)} sample"
        if count < minimum:
            note += "   ·   Below table minimum"
        self.message.setText(note)
        if count < 50:
            self.message.setStyleSheet(f"color: {app.property('sampleWarning').name()};")


class SortableTableWidgetItem(QTableWidgetItem):
    def __init__(self, text, value):
        super().__init__(text)
        self.sort_value = value
        self.setTextAlignment(Qt.AlignmentFlag.AlignCenter)

    def __lt__(self, other):
        if self.sort_value is None:
            return other.sort_value is not None
        if other.sort_value is None:
            return False
        return self.sort_value < other.sort_value


class CalculatorMixin:
    def _build_comparison(self, layout):
        self.compare_card = QWidget()
        content = QVBoxLayout(self.compare_card)
        content.setContentsMargins(0, 0, 0, 0)
        content.setSpacing(12)
        cards = QHBoxLayout()
        cards.setSpacing(12)
        self.card_a = OddsCard("A", "e.g. 1.85")
        self.card_b = OddsCard("B", "e.g. 2.10")
        self.entry_odds_a = self.card_a.field
        self.entry_odds_b = self.card_b.field
        for card in (self.card_a, self.card_b):
            cards.addWidget(card, 1)
            card.field.installEventFilter(self)
        content.addLayout(cards)
        toolbar = QHBoxLayout()
        self.odds_title = caption("Historical odds", "PriceTitle")
        toolbar.addWidget(self.odds_title)
        toolbar.addStretch()
        toolbar.addWidget(caption("Click a row to fill"))
        self.targets = QButtonGroup(self)
        for index, letter in enumerate(("A", "B")):
            button = QPushButton("Odds " + letter)
            button.setObjectName("PickTarget")
            button.setCheckable(True)
            self.targets.addButton(button, index)
            toolbar.addWidget(button)
        self.targets.button(0).setChecked(True)
        toolbar.addSpacing(12)
        self.minimum_sample = combo("Minimum sample for table")
        self.minimum_sample.setFixedWidth(104)
        self.minimum_sample.addItem("Any", 0)
        for minimum in (5, 10, 25, 50, 100, 200):
            self.minimum_sample.addItem(f"{minimum}+", minimum)
        threshold = caption("Minimum bets")
        threshold.setToolTip("Only filters table rows for the selected timing. Your two prices stay visible.")
        toolbar.addWidget(threshold)
        toolbar.addWidget(self.minimum_sample)
        self.minimum_sample.currentIndexChanged.connect(self._filter_sample)
        self.minimum_sample.currentIndexChanged.connect(self.recompute_comparison_inline)
        content.addLayout(toolbar)
        layout.addWidget(self.compare_card)

        self.table = QTableWidget(0, 5)
        self.table.setObjectName("OddsTable")
        self.table.setHorizontalHeaderLabels(["Odds", "Live win rate", "Pre-match win rate", "Live EV", "Live sample"])
        self.table.setSelectionMode(QTableWidget.SelectionMode.NoSelection)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.verticalHeader().hide()
        self.table.verticalHeader().setDefaultSectionSize(34)
        self.table.setShowGrid(False)
        self.table.setSortingEnabled(True)
        self.table.setMouseTracking(True)
        self.table.viewport().setCursor(Qt.CursorShape.PointingHandCursor)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        header.setDefaultAlignment(Qt.AlignmentFlag.AlignCenter)
        self.table.horizontalHeaderItem(3).setToolTip(METHOD)
        self.table.horizontalHeaderItem(4).setToolTip(SAMPLES)
        self.table.cellClicked.connect(self._use_table_price)
        self.table.model().layoutChanged.connect(self._after_sort)
        self.table.installEventFilter(self)
        self._price_items = {}
        self._marked = set()
        self.odds_empty = caption("", "OddsEmpty")
        self.odds_empty.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.odds_empty.setWordWrap(True)
        layout.addWidget(self.table, 1)
        layout.addWidget(self.odds_empty, 1)
        self.odds_empty.hide()
        self.recompute_comparison_inline()

    def _explain_ev(self):
        QMessageBox.information(self, "How estimated EV works", METHOD + "\n\n" + SAMPLES)

    def _clear_odds(self):
        self.entry_odds_a.clear()
        self.entry_odds_b.clear()
        self.targets.button(0).setChecked(True)
        self.entry_odds_a.setFocus()

    def eventFilter(self, obj, event):
        if event.type() == QEvent.Type.FocusIn:
            if obj is self.entry_odds_a:
                self.targets.button(0).setChecked(True)
            elif obj is self.entry_odds_b:
                self.targets.button(1).setChecked(True)
        elif event.type() == QEvent.Type.KeyPress and obj is self.table:
            if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter, Qt.Key.Key_Space):
                self._use_table_price(self.table.currentRow())
                return True
        return super().eventFilter(obj, event)

    def _use_table_price(self, row, column=0):
        if self._busy or row < 0 or self.table.isRowHidden(row):
            return
        key = self.table.item(row, 0).sort_value
        target = self.targets.checkedId()
        fields = (self.entry_odds_a, self.entry_odds_b)
        fields[target].setText(format_odds(key))
        if not fields[1 - target].text().strip():
            self.targets.button(1 - target).setChecked(True)

    def fill_table(self, rows, bet_type):
        self._price_items.clear()
        self._marked.clear()
        self.table.setSortingEnabled(False)
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            odds, live_wr, pre_wr, _, _ = row
            first = SortableTableWidgetItem(format_odds(odds), odds)
            first.setData(Qt.ItemDataRole.UserRole, row)
            self._price_items[odds] = first
            cells = (first, SortableTableWidgetItem(fmt_wr(live_wr), live_wr),
                     SortableTableWidgetItem(fmt_wr(pre_wr), pre_wr),
                     SortableTableWidgetItem("", None), SortableTableWidgetItem("", None))
            for col, cell in enumerate(cells):
                self.table.setItem(index, col, cell)
        self._update_odds_table_estimates(bet_type)

    def update_ev_only(self):
        self._update_odds_table_estimates(self.bettype_combo.currentText())
        self.recompute_comparison_inline()

    def _update_odds_table_estimates(self, timing):
        self.table.setSortingEnabled(False)
        app = QApplication.instance()
        self.table.horizontalHeaderItem(3).setText(timing + " EV")
        self.table.horizontalHeaderItem(4).setText(timing + " sample")
        for i in range(self.table.rowCount()):
            row = self.table.item(i, 0).data(Qt.ItemDataRole.UserRole)
            rate, count = timing_sample(row[1:], timing == "Live")
            text, value, tone = ev_display(rate, row[0], count)
            ev = self.table.item(i, 3)
            ev.setText(text)
            ev.sort_value = value
            ev.setForeground(QBrush())
            if tone:
                ev.setForeground(app.property(tone))
            sample = self.table.item(i, 4)
            sample.setText(str(count))
            sample.sort_value = count
            sample.setToolTip(sample_label(count) + " · " + SAMPLES)
            sample.setForeground(QBrush())
            if 0 < count < 50:
                sample.setForeground(app.property("sampleWarning"))
        self.table.setSortingEnabled(True)
        self._filter_sample()

    def _after_sort(self):
        if self.table.isSortingEnabled() and self.minimum_sample.currentData():
            self._filter_sample()

    def _filter_sample(self):
        minimum = self.minimum_sample.currentData()
        visible = 0
        total = self.table.rowCount()
        for i in range(total):
            hide = self.table.item(i, 4).sort_value < minimum
            self.table.setRowHidden(i, hide)
            if not hide:
                visible += 1
        self.odds_title.setText(f"Historical odds  ({visible})")
        message = ""
        if total and not visible:
            message = "No prices meet the minimum for this timing. Lower Minimum bets to see more."
        elif not total and not self.data_cache:
            message = "No wins or losses recorded yet. Add a bet or import results in Settings."
        elif not total:
            message = "No settled bets match these filters. Try resetting the filters."
        self.odds_empty.setText(message)
        self._show_odds_rows(self.current_view == "table")

    def _show_odds_rows(self, active):
        self.table.setVisible(active and not self.odds_empty.text())
        self.odds_empty.setVisible(active and bool(self.odds_empty.text()))

    def recompute_comparison_inline(self):
        keys = {}
        for card in (self.card_a, self.card_b):
            card.update_price(self.odds_index, self.bettype_combo.currentText(), self.minimum_sample.currentData())
            if card.key in self._price_items:
                keys.setdefault(card.key, []).append(card.letter)
        # Keep markers on the price itself when users sort by another column.
        for key in self._marked.union(keys):
            first = self._price_items[key]
            title = format_odds(key)
            brush = QBrush()
            if key in keys:
                title += "   ·   " + " + ".join(keys[key])
                brush = QBrush(QApplication.instance().property("comparedRow"))
            first.setText(title)
            for column in range(self.table.columnCount()):
                self.table.item(first.row(), column).setBackground(brush)
        self._marked = set(keys)
