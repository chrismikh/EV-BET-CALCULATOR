"""Filter, sort and page the loaded bet snapshot without querying the database."""
from datetime import datetime
from html import escape

from PyQt6.QtCore import QDate, Qt, QSignalBlocker, pyqtSignal
from PyQt6.QtWidgets import (
    QApplication, QButtonGroup, QCheckBox, QDateEdit, QFrame, QGridLayout, QHBoxLayout,
    QHeaderView, QLineEdit, QPushButton, QScrollArea, QTableWidget,
    QTableWidgetItem, QVBoxLayout, QWidget,
)

try:
    from src.bet_details import BetDetails, format_local_date, format_money
    from src.bet_validation import optional_number
    from src.navigation import caption, combo
    from src.utils import format_odds
except ModuleNotFoundError:
    from bet_details import BetDetails, format_local_date, format_money
    from bet_validation import optional_number
    from navigation import caption, combo
    from utils import format_odds


def local_time(value):
    try:
        dt = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
        if dt.tzinfo:
            return dt.astimezone().replace(tzinfo=None)
        return dt
    except (ValueError, OverflowError, OSError):
        return None


def sport_name(value):
    if value == "CStwo":
        return "CS2"
    return value or "Unknown"


def field_value(row, key):
    if key == "Sport":
        return sport_name(row[1])
    if key == "Tournament":
        return row[2] or "Unspecified"
    if key == "Bookmaker":
        return row[11] or "Unspecified"
    if key == "Timing":
        return {"LIVE": "Live", "NOT LIVE": "Pre-match"}.get(str(row[5]).upper(), row[5])
    if key == "Result":
        return row[8]
    raise ValueError(key)


class BetBrowser(QWidget):
    edit = pyqtSignal(object)
    settle = pyqtSignal(object)
    export = pyqtSignal()
    add = pyqtSignal()

    def __init__(self, pending):
        super().__init__()
        self.setObjectName("BetBrowser")
        self.pending = pending
        self.records = []
        self.rows = []
        self.visible_rows = []
        self.metadata = {}
        self.reviews = {}
        self.page = 0
        self.group = "Pending"
        self.filters = {}
        self.sort_key = "Recorded"
        self.descending = True
        self.columns = ["Recorded", "Sport", "Match", "Selection", "Odds", "Stake", "Result", "Profit"]
        if pending:
            self.sort_key = "Attention"
            self.columns = ["Match", "Selection", "Start", "Odds", "Stake", "Tracking", ""]
        body = QVBoxLayout(self)
        body.setContentsMargins(0, 0, 0, 0)
        body.setSpacing(10)
        self.header = QHBoxLayout()
        body.addLayout(self.header)
        if pending:
            self.header.addWidget(caption("Pending Bets", "PageTitle"))
            self.header.addStretch()
            self.summary = QButtonGroup(self)
            bar = QHBoxLayout()
            for group in ("Pending", "Linked", "Manual", "Ready", "Needs review"):
                button = QPushButton()
                button.setProperty("group", group)
                button.setCheckable(True)
                self.summary.addButton(button)
                bar.addWidget(button, 1)
            self.summary.buttons()[0].setChecked(True)
            self.summary.buttonClicked.connect(self._select_group)
            body.addLayout(bar)
            self.tracking_bar = QHBoxLayout()
            body.addLayout(self.tracking_bar)
        else:
            self.header.addWidget(caption("History", "PageTitle"))
            self.history_total = caption("")
            self.header.addWidget(self.history_total)
            self.header.addStretch()
            self.export_button = QPushButton("Export history")
            self.export_button.setToolTip("Save all filtered results in the current order as Excel or CSV")
            self.export_button.clicked.connect(self.export)
            self.header.addWidget(self.export_button)
        self._build_filters(body)
        self._build_table(body)
        self._build_pager(body)
        self.set_records([], {}, [])

    def _build_filters(self, body):
        line = QHBoxLayout()
        self.search = QLineEdit()
        self.search.setClearButtonEnabled(True)
        self.search.setPlaceholderText("Search teams, tournaments, bets…")
        self.search.setAccessibleName("Search bets")
        self.search.textChanged.connect(self._filter_changed)
        line.addWidget(self.search, 5)
        names = ["Sport", "Bookmaker"]
        if not self.pending:
            names = ["Sport", "Tournament", "Bookmaker", "Result"]
        for key in names:
            widget = combo(key)
            widget.currentIndexChanged.connect(self._filter_changed)
            self.filters[key] = widget
            line.addWidget(widget, 3)
        reset = QPushButton("Reset")
        reset.setToolTip("Clear filters and restore default order")
        reset.clicked.connect(self.reset)
        line.addWidget(reset)
        body.addLayout(line)
        line = QHBoxLayout()
        if self.pending:
            self.order = combo("Sort pending bets")
            for title, key, reverse in (
                ("Attention first", "Attention", True), ("Newest first", "Recorded", True),
                ("Oldest first", "Recorded", False), ("Match start", "Start", False),
                ("Highest odds", "Odds", True), ("Largest stake", "Stake", True)
            ):
                self.order.addItem(title, (key, reverse))
            self.order.setMinimumWidth(166)
            self.order.setToolTip("Review suggestions first, then bets needing manual attention, then newest bets")
            self.order.currentIndexChanged.connect(self._change_order)
            line.addWidget(caption("Sort by"))
            line.addWidget(self.order)
            line.addStretch()
            self.cards_toggle = QPushButton("Show cards")
            self.cards_toggle.setCheckable(True)
            self.cards_toggle.setToolTip("Switch between compact list and cards")
            self.cards_toggle.toggled.connect(self._switch_mode)
            line.addWidget(self.cards_toggle)
        else:
            self.dates = QCheckBox("Recorded between")
            self.start = QDateEdit(QDate.currentDate().addMonths(-1))
            self.end = QDateEdit(QDate.currentDate())
            line.addWidget(self.dates)
            for widget, title in ((self.start, "Start date"), (self.end, "End date")):
                widget.setCalendarPopup(True)
                widget.setAccessibleName(title)
                widget.setEnabled(False)
                widget.setDisplayFormat("dd.MM.yyyy")
                widget.dateChanged.connect(self._filter_changed)
                self.dates.toggled.connect(widget.setEnabled)
                if widget == self.end:
                    line.addWidget(caption("and"))
                line.addWidget(widget)
            self.dates.toggled.connect(self._filter_changed)
            line.addStretch()
            self.order = combo("Sort history by")
            self.order.setMinimumWidth(155)
            for key in self.columns + ["Tournament", "Bookmaker", "Timing"]:
                self.order.addItem(key, key)
            self.order.currentIndexChanged.connect(self._change_order)
            line.addWidget(caption("Sort by"))
            line.addWidget(self.order)
            self.direction = QPushButton("Descending")
            self.direction.setToolTip("Reverse sort order")
            self.direction.clicked.connect(lambda: self._sort(self.sort_key, not self.descending))
            line.addWidget(self.direction)
        body.addLayout(line)

    def _build_table(self, body):
        self.table = QTableWidget(0, len(self.columns))
        table = self.table
        table.setHorizontalHeaderLabels(self.columns)
        table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        table.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        table.setAlternatingRowColors(True)
        table.setWordWrap(True)
        table.setShowGrid(False)
        table.verticalHeader().hide()
        table.verticalHeader().setDefaultSectionSize(46)
        head = table.horizontalHeader()
        head.setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        head.setSectionsClickable(True)
        # Sort the complete filtered set, never just the visible page.
        head.sectionClicked.connect(self._header_clicked)
        widths = {"Recorded": 146, "Sport": 88, "Start": 135, "Odds": 78, "Stake": 88,
                  "Tracking": 126, "Result": 85, "Profit": 97, "": 85}
        for i, key in enumerate(self.columns):
            if key in widths:
                head.resizeSection(i, widths[key])
            else:
                head.setSectionResizeMode(i, QHeaderView.ResizeMode.Stretch)
        table.itemSelectionChanged.connect(self._show_selection)
        table.cellDoubleClicked.connect(lambda *_: self._edit_selected())
        body.addWidget(table, 1)

        self.cards = QScrollArea()
        self.cards.setWidgetResizable(True)
        self.cards.setFrameShape(QFrame.Shape.NoFrame)
        holder = QWidget()
        self.grid = QGridLayout(holder)
        self.grid.setAlignment(Qt.AlignmentFlag.AlignTop)
        self.grid.setContentsMargins(0, 0, 4, 0)
        self.cards.setWidget(holder)
        body.addWidget(self.cards, 1)

        self.empty = QWidget()
        empty_layout = QVBoxLayout(self.empty)
        empty_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.empty_message = caption("", "EmptyTitle")
        empty_layout.addWidget(self.empty_message)
        self.empty_action = QPushButton()
        self.empty_action.clicked.connect(self._empty_clicked)
        empty_layout.addWidget(self.empty_action, 0, Qt.AlignmentFlag.AlignHCenter)
        body.addWidget(self.empty, 1)

        self.details_area = QScrollArea()
        self.details_area.setWidgetResizable(True)
        self.details_area.setFrameShape(QFrame.Shape.NoFrame)
        self.details = BetDetails()
        self.details_area.setWidget(self.details)
        body.addWidget(self.details_area)
        self.details_area.hide()

    def _build_pager(self, body):
        line = QHBoxLayout()
        self.hint = caption("Select a row for details")
        line.addWidget(self.hint)
        self.edit_button = QPushButton("Edit bet")
        self.edit_button.clicked.connect(self._edit_selected)
        line.addWidget(self.edit_button)
        close = QPushButton("Close details")
        close.clicked.connect(self.table.clearSelection)
        self.close_details = close
        line.addWidget(close)
        line.addStretch()
        self.range = caption("")
        line.addWidget(self.range)
        self.page_size = combo("Bets per page")
        self.page_size.setMinimumWidth(84)
        self.size_label = caption("Per page")
        line.addWidget(self.size_label)
        self.page_size.addItems(["25", "50", "100"])
        self.page_size.currentIndexChanged.connect(self._filter_changed)
        line.addWidget(self.page_size)
        self.prev = QPushButton("Previous")
        self.next = QPushButton("Next")
        self.prev.clicked.connect(lambda: self.move_page(-1))
        self.next.clicked.connect(lambda: self.move_page(1))
        line.addWidget(self.prev)
        line.addWidget(self.next)
        body.addLayout(line)

    def set_records(self, records, metadata, reviews):
        self.records = records
        self.metadata = metadata
        self.reviews = {item.bet_id: item for item in reviews}
        self.recorded = {r[0]: local_time(r[10]) for r in records}
        self.starts = {r[0]: local_time(metadata.get(r[0], {}).get("scheduled_start")) for r in records}
        self.linked = {r[0] for r in records if metadata.get(r[0], {}).get("fixture_id")}
        self.ready = {bid for bid, item in self.reviews.items() if item.result}
        self.needs_review = {bid for bid, item in self.reviews.items() if item.status == "Needs review"}
        if self.pending:
            self.groups = {"Pending": set(self.recorded), "Linked": self.linked,
                           "Manual": set(self.recorded) - self.linked, "Ready": self.ready,
                           "Needs review": self.needs_review}
            for button in self.summary.buttons():
                key = button.property("group")
                button.setText(f"{key}  {len(self.groups[key])}")
        for key, widget in self.filters.items():
            previous = widget.currentData()
            with QSignalBlocker(widget):
                widget.clear()
                widget.addItem("All " + key.lower() + "s", None)
                for value in sorted({field_value(r, key) for r in records}, key=str.casefold):
                    widget.addItem(value, value)
                widget.setCurrentIndex(max(0, widget.findData(previous)))
                widget.setToolTip(widget.currentText())
        self.refresh()

    def _empty_clicked(self):
        if not self.records and self.pending:
            self.add.emit()
        else:
            self.reset()

    def _select_group(self, button):
        self.group = button.property("group")
        self._filter_changed()

    def reset(self):
        for widget in self.filters.values():
            with QSignalBlocker(widget):
                widget.setCurrentIndex(0)
        with QSignalBlocker(self.search):
            self.search.clear()
        if self.pending:
            self.group = "Pending"
            self.summary.buttons()[0].setChecked(True)
            self._sort("Attention", True)
        else:
            self.dates.setChecked(False)
            self._sort("Recorded", True)

    def _change_order(self):
        if self.order.currentIndex() < 0:
            return
        if self.pending:
            self._sort(*self.order.currentData())
        else:
            self._sort(self.order.currentData(), self.descending)

    def _header_clicked(self, index):
        key = self.columns[index]
        if not key:
            return
        descending = key in ("Odds", "Stake", "Profit", "Recorded")
        if key == self.sort_key:
            descending = not self.descending
        self._sort(key, descending)

    def _sort(self, key, descending):
        self.sort_key = key
        self.descending = descending
        self._filter_changed()

    def _tracking(self, row):
        bid = row[0]
        if bid in self.ready:
            return "Review · " + self.reviews[bid].result
        if bid not in self.linked:
            return "Manual"
        if bid in self.reviews:
            return self.reviews[bid].status
        return "Linked"

    def _sort_value(self, row):
        key = self.sort_key
        bid = row[0]
        if key == "Attention":
            return (bid in self.ready, bid in self.needs_review, self.recorded[bid] or datetime.min)
        if key == "Recorded":
            return self.recorded[bid]
        if key == "Start":
            return self.starts[bid]
        if key in ("Stake", "Odds", "Profit"):
            return optional_number(row[{"Odds": 6, "Stake": 7, "Profit": 9}[key]])
        if key == "Tracking":
            return self._tracking(row).casefold()
        if key == "Match":
            return str(row[3]).casefold()
        if key == "Selection":
            return str(row[4]).casefold()
        return field_value(row, key).casefold()

    def _filter_changed(self):
        self.page = 0
        self.refresh()

    def refresh(self):
        terms = self.search.text().casefold().split()
        active = {k: w.currentData() for k, w in self.filters.items() if w.currentData()}
        use_dates = not self.pending and self.dates.isChecked()
        if use_dates:
            start, end = self.start.date().toPyDate(), self.end.date().toPyDate()
        found, missing = [], []
        for row in self.records:
            bid = row[0]
            if self.pending and bid not in self.groups[self.group]:
                continue
            if any(field_value(row, key) != value for key, value in active.items()):
                continue
            if use_dates:
                stamp = self.recorded[bid]
                if not stamp or not start <= stamp.date() <= end:
                    continue
            if terms:
                haystack = " ".join(str(x) for x in (*row[1:], sport_name(row[1]),
                                   self.metadata.get(bid, {}).get("settlement_note") or "")).casefold()
                if not all(term in haystack for term in terms):
                    continue
            value = self._sort_value(row)
            if value is None:
                missing.append(row)
            else:
                found.append((value, row))
        found.sort(key=lambda pair: pair[0], reverse=self.descending)
        self.rows = [row for _, row in found] + missing
        if not self.pending:
            self.export_button.setEnabled(bool(self.rows))
            count = str(len(self.rows))
            if len(self.rows) != len(self.records):
                count += f" of {len(self.records)}"
            self.history_total.setText(count + " settled")
        self._render()
        if use_dates and start > end:
            self.empty_message.setText("Choose an end date on or after the start date.")

    def move_page(self, delta):
        self.page += delta
        self._render()

    def _switch_mode(self, cards):
        self.page = 0
        self.cards_toggle.setText("Show cards")
        if cards:
            self.cards_toggle.setText("Show list")
        self._render()

    def _sync_order(self):
        head = self.table.horizontalHeader()
        head.setSortIndicatorShown(self.sort_key in self.columns)
        if self.sort_key in self.columns:
            order = Qt.SortOrder.AscendingOrder
            if self.descending:
                order = Qt.SortOrder.DescendingOrder
            head.setSortIndicator(self.columns.index(self.sort_key), order)
        with QSignalBlocker(self.order):
            if self.pending:
                index = next((i for i in range(self.order.count())
                              if self.order.itemData(i) == (self.sort_key, self.descending)), -1)
                arrow = "↑"
                if self.descending:
                    arrow = "↓"
                self.order.setPlaceholderText(f"{self.sort_key} {arrow}")
                self.order.setCurrentIndex(index)
                self.order.setToolTip(self.order.currentText() or self.order.placeholderText())
            else:
                self.order.setCurrentText(self.sort_key)
                self.order.setToolTip(self.sort_key)
                self.direction.setText("Ascending")
                if self.descending:
                    self.direction.setText("Descending")

    def _render(self):
        self._sync_order()
        cards = self.pending and self.cards_toggle.isChecked()
        size = int(self.page_size.currentText())
        if cards:
            size = 10
        total = len(self.rows)
        self.page = max(0, min(self.page, (total - 1) // size))
        start = self.page * size
        selected = self._selected()
        self.visible_rows = self.rows[start:start + size]
        self.range.setText(f"{start + 1}-{start + len(self.visible_rows)} of {total}")
        self.range.setVisible(bool(total))
        self.prev.setEnabled(start > 0)
        self.next.setEnabled(start + size < total)
        self.prev.setVisible(total > size)
        self.next.setVisible(total > size)
        self.size_label.setVisible(not cards and total > 25)
        self.page_size.setVisible(not cards and total > 25)
        self.empty.setVisible(not total)
        self.table.setVisible(bool(total) and not cards)
        self.cards.setVisible(bool(total) and cards)
        self.empty_action.setVisible(bool(self.records) or self.pending)
        if not total:
            self.empty_action.setText("Reset filters")
            self.empty_message.setText("No bets match these filters.")
            if not self.records:
                self.empty_message.setText("Settled bets will appear here.")
                if self.pending:
                    self.empty_message.setText("You have no pending bets.")
                    self.empty_action.setText("Add New Bet")
        with QSignalBlocker(self.table):
            self.table.clearSelection()
            self.table.setRowCount(0)
            if cards:
                self._render_cards()
            elif total:
                self.table.setRowCount(len(self.visible_rows))
                for i, row in enumerate(self.visible_rows):
                    self._render_row(i, row)
                    if selected and selected[0] == row[0]:
                        self.table.selectRow(i)
        self._show_selection()
        if not selected or not self._selected():
            self.table.scrollToTop()

    def _render_row(self, i, row):
        bid = row[0]
        odds = optional_number(row[6], 1)
        values = {"Recorded": format_local_date(row[10]), "Sport": sport_name(row[1]),
                  "Match": row[3], "Selection": row[4], "Stake": format_money(row[7]),
                  "Result": row[8], "Profit": format_money(row[9], signed=True), "Odds": "—"}
        if odds is not None:
            values["Odds"] = format_odds(odds)
        if self.pending:
            values["Start"] = format_local_date(self.metadata.get(bid, {}).get("scheduled_start"))
            values["Tracking"] = self._tracking(row)
        for col, key in enumerate(self.columns):
            if not key:
                btn = QPushButton("Settle")
                btn.setObjectName("RowAction")
                btn.setAccessibleName("Settle " + str(row[3]) + " " + str(row[4]))
                btn.clicked.connect(lambda checked=False: self.settle.emit(row))
                self.table.setCellWidget(i, col, btn)
                continue
            value = str(values[key] or "—")
            item = QTableWidgetItem(value)
            tooltip = value
            if key == "Tracking" and bid in self.reviews:
                tooltip += " · " + self.reviews[bid].note
            if key == "Result":
                metadata = self.metadata.get(bid, {})
                for field in ("settlement_source", "settled_at", "settlement_note"):
                    if metadata.get(field):
                        tooltip += " · " + str(metadata[field])
            if key == "Match":
                tooltip += f" · {row[2]} · {row[11]}"
            item.setToolTip("<qt>" + escape(tooltip) + "</qt>")
            if key in ("Odds", "Stake", "Profit"):
                item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            if key == "Profit":
                amount = optional_number(row[9])
                if amount:
                    tone = "negativeColor"
                    if amount > 0:
                        tone = "positiveColor"
                    item.setForeground(QApplication.instance().property(tone))
            if key == "Tracking" and bid in self.ready:
                font = item.font()
                font.setBold(True)
                item.setFont(font)
            self.table.setItem(i, col, item)

    def _render_cards(self):
        while self.grid.count():
            widget = self.grid.takeAt(0).widget()
            widget.hide()
            widget.deleteLater()
        self.cards.verticalScrollBar().setValue(0)
        for index, row in enumerate(self.visible_rows):
            card = QFrame()
            card.setObjectName("BetSection")
            layout = QVBoxLayout(card)
            info = BetDetails()
            info.set_bet(row, self.metadata.get(row[0]), self.reviews.get(row[0]))
            layout.addWidget(info)
            actions = QHBoxLayout()
            actions.addStretch()
            for title, signal in (("Edit", self.edit), ("Settle", self.settle)):
                btn = QPushButton(title)
                btn.clicked.connect(lambda checked=False, r=row, s=signal: s.emit(r))
                actions.addWidget(btn)
            layout.addLayout(actions)
            self.grid.addWidget(card, index // 2, index % 2)
        for column in range(2):
            self.grid.setColumnStretch(column, 1)

    def _selected(self):
        selected = self.table.selectionModel().selectedRows()
        if selected and selected[0].row() < len(self.visible_rows):
            return self.visible_rows[selected[0].row()]
        return None

    def _edit_selected(self):
        row = self._selected()
        if row:
            self.edit.emit(row)

    def _show_selection(self):
        row = self._selected()
        self.details_area.setVisible(bool(row))
        self.edit_button.setVisible(bool(row))
        self.close_details.setVisible(bool(row))
        self.hint.setVisible(not row and bool(self.rows) and self.cards.isHidden())
        if row:
            self.details.set_bet(row, self.metadata.get(row[0]), self.reviews.get(row[0]))
            self._fit_details()
            self.details_area.verticalScrollBar().setValue(0)

    def _fit_details(self):
        height = self.details.heightForWidth(max(400, self.width() - 24))
        self.details.setMinimumHeight(height)
        self.details_area.setFixedHeight(min(146, max(88, height + 4)))

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if not self.details_area.isHidden():
            self._fit_details()
