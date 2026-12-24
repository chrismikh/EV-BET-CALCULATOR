"""Statistics dashboard built from the window's current offline snapshot."""
from html import escape

from PyQt6.QtCore import QDate, QSignalBlocker, Qt
from PyQt6.QtWidgets import (
    QApplication, QDateEdit, QFrame, QGridLayout, QHBoxLayout, QHeaderView, QLabel,
    QLineEdit, QPushButton, QSizePolicy, QTableWidget, QTableWidgetItem, QVBoxLayout,
)

try:
    from src import stats_metrics as metrics
    from src.bet_details import format_money
    from src.navigation import caption, combo
    from src.profit_chart import ProfitChart
except ModuleNotFoundError:
    import stats_metrics as metrics
    from bet_details import format_money
    from navigation import caption, combo
    from profit_chart import ProfitChart


def percent(value):
    if value is None:
        return "—"
    return f"{value:.1%}"


def decimal(value):
    if value is None:
        return "—"
    return f"{value:.2f}"


def signed(value):
    return format_money(value, signed=True)


def options(name, choices, width=None):
    control = combo(name)
    control.addItems(choices)
    if width:
        control.setFixedWidth(width)
    return control


def replace_options(control, items):
    current = control.currentText()
    with QSignalBlocker(control):
        control.clear()
        control.addItems(items)
        control.setCurrentIndex(max(0, control.findText(current)))
        control.setToolTip(control.currentText())


def color_for(value):
    if not value:
        return None
    if value > 0:
        return QApplication.instance().property("positiveColor")
    return QApplication.instance().property("negativeColor")


COLUMNS = (
    ("Bets", "total_bets", str), ("Settled", "settled_bets", str),
    ("Win rate", "win_rate", percent), ("Avg odds", "avg_odds", decimal),
    ("Wagered", "wagered", format_money), ("Profit", "profit", signed),
    ("ROI", "roi", percent),
)

HINTS = {
    "Total profit": "Sum of recorded profits for wins and losses, including bets without a stake.",
    "Settled ROI": "Recorded profit divided by stake for wins and losses with positive stakes and known profits.",
    "Win rate": "Wins divided by wins and losses. Voids and pending bets are excluded.",
    "Settled bets": "Wins, losses and voids. Pending bets remain open.",
    "Total wagered": "Sum of positive stakes, including open bets and excluding refunded voids.",
    "Average stake": "Average positive stake, including open bets and excluding voids.",
    "Average odds": "Mean decimal odds for all bets in the current selection.",
    "Largest win": "Highest positive recorded profit on one decided bet.",
    "Largest loss": "Most negative recorded profit on one decided bet.",
    "Max drawdown": "Largest fall from a previous cumulative profit peak, starting at €0. "
                    "Uses recorded timestamps, combines ties and excludes undated bets.",
}


class StatisticsMixin:
    def show_statistics_panel(self):
        self.current_view = "statistics"
        self._update_nav_buttons(self.btn_statistics)
        if not self._statistics_panel_built:
            self._build_dashboard()
        self._update_statistics_panel_content()

    def _build_dashboard(self):
        self.statistics_panel.setObjectName("Dashboard")
        layout = QVBoxLayout(self.statistics_panel)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(10)
        head = QHBoxLayout()
        head.addWidget(caption("Statistics", "PageTitle"))
        head.addStretch()
        head.addWidget(caption("Recorded"))
        self.stats_range = options("Recorded date range", ["All time", "Last 7 days", "Last 30 days",
                                                           "Last 90 days", "Custom"], 148)
        head.addWidget(self.stats_range)
        today = QDate.currentDate()
        self.stats_from_date_filter = QDateEdit(today.addDays(-29))
        self.stats_to_date_filter = QDateEdit(today)
        self.stats_to_label = caption("to")
        for control, name in ((self.stats_from_date_filter, "Start date"), (self.stats_to_date_filter, "End date")):
            control.setCalendarPopup(True)
            control.setDisplayFormat("dd.MM.yyyy")
            control.setAccessibleName(name)
            control.setFixedWidth(136)
            control.dateChanged.connect(self._schedule_statistics_refresh)
            if control is self.stats_to_date_filter:
                head.addWidget(self.stats_to_label)
            head.addWidget(control)
        reset = QPushButton("Reset filters")
        reset.clicked.connect(self._reset_statistics_filters)
        head.addWidget(reset)
        layout.addLayout(head)

        filters = QHBoxLayout()
        self.stats_sport_filter = options("Sport", ["All Sports"])
        self.stats_tournament_filter = options("Tournament", ["All Tournaments"])
        self.stats_scope_filter = options("Status", ["All Bets", "Settled Bets", "Pending Bets"])
        self.stats_timing_filter = options("Timing", ["All timings", "Live", "Pre-match"])
        self.stats_search_filter = QLineEdit()
        self.stats_search_filter.setClearButtonEnabled(True)
        self.stats_search_filter.setAccessibleName("Search bets")
        self.stats_search_filter.setPlaceholderText("Search teams, bookmakers, bets…")
        self.stats_search_filter.textChanged.connect(self._schedule_statistics_refresh)
        for widget, weight in ((self.stats_sport_filter, 3), (self.stats_tournament_filter, 4),
                               (self.stats_scope_filter, 3), (self.stats_timing_filter, 3)):
            filters.addWidget(widget, weight)
            widget.currentIndexChanged.connect(self._update_statistics_panel_content)
        filters.addWidget(self.stats_search_filter, 5)
        self.stats_range.currentIndexChanged.connect(self._update_statistics_panel_content)
        layout.addLayout(filters)

        cards = QHBoxLayout()
        self.stats_cards = {}
        for title in ("Total profit", "Settled ROI", "Win rate", "Settled bets"):
            panel = QFrame()
            panel.setObjectName("StatCard")
            panel.setToolTip(HINTS[title])
            panel.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
            box = QVBoxLayout(panel)
            box.setContentsMargins(13, 9, 13, 9)
            box.setSpacing(2)
            value = caption("", "StatValue")
            note = caption("")
            note.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
            self.stats_cards[title] = value, note
            box.addWidget(caption(title, "StatLabel"))
            box.addWidget(value)
            box.addWidget(note)
            cards.addWidget(panel, 1)
        layout.addLayout(cards)

        middle = QHBoxLayout()
        chart_panel = QFrame()
        chart_panel.setObjectName("StatCard")
        chart_box = QVBoxLayout(chart_panel)
        chart_box.setContentsMargins(14, 8, 14, 9)
        chart_box.setSpacing(4)
        top = QHBoxLayout()
        top.addWidget(caption("Cumulative profit", "PriceTitle"))
        top.addStretch()
        self.stats_interval = options("Profit interval", ["Daily", "Weekly", "Monthly"], 120)
        self.stats_interval.currentIndexChanged.connect(self._update_chart)
        top.addWidget(self.stats_interval)
        chart_box.addLayout(top)
        readout = caption("")
        readout.setSizePolicy(QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred)
        self.profit_chart = ProfitChart(readout)
        chart_box.addWidget(self.profit_chart, 1)
        chart_box.addWidget(readout)
        middle.addWidget(chart_panel, 5)

        extras = QFrame()
        extras.setObjectName("StatCard")
        grid = QGridLayout(extras)
        grid.setContentsMargins(15, 9, 15, 9)
        grid.setVerticalSpacing(3)
        self.stats_extras = {}
        for i, title in enumerate(("Total wagered", "Average stake", "Average odds",
                                   "Largest win", "Largest loss", "Max drawdown")):
            label = caption(title)
            value = caption("", "ExtraValue")
            label.setToolTip(HINTS[title])
            value.setToolTip(HINTS[title])
            grid.addWidget(label, i, 0)
            grid.addWidget(value, i, 1, Qt.AlignmentFlag.AlignRight)
            self.stats_extras[title] = value
        middle.addWidget(extras, 2)
        layout.addLayout(middle, 4)

        toolbar = QHBoxLayout()
        toolbar.addWidget(caption("Breakdown", "PriceTitle"))
        self.stats_group = options("Group performance by", metrics.GROUPS, 182)
        self.stats_group.currentIndexChanged.connect(self._change_group)
        toolbar.addWidget(self.stats_group)
        self.stats_focus = options("Limit dashboard to one group", ["All groups"], 220)
        self.stats_focus.currentIndexChanged.connect(self._update_statistics_panel_content)
        toolbar.addWidget(self.stats_focus)
        toolbar.addStretch()
        self.stats_group_hint = caption("Double-click a row to filter")
        toolbar.addWidget(self.stats_group_hint)
        layout.addLayout(toolbar)

        self.stats_table = QTableWidget(0, len(COLUMNS) + 1)
        table = self.stats_table
        table.setHorizontalHeaderLabels(["Sport"] + [c[0] for c in COLUMNS])
        table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        table.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        table.setShowGrid(False)
        table.setAlternatingRowColors(True)
        table.setWordWrap(False)
        table.verticalHeader().hide()
        table.verticalHeader().setDefaultSectionSize(34)
        header = table.horizontalHeader()
        header.setSectionsClickable(True)
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        for column, width in enumerate((86, 96, 106, 110, 113, 104, 85), 1):
            header.resizeSection(column, width)
        header.setSortIndicatorShown(True)
        header.setSortIndicator(1, Qt.SortOrder.DescendingOrder)
        header.sortIndicatorChanged.connect(self._render_groups)
        table.cellDoubleClicked.connect(self._focus_group)
        self.stats_empty = caption("", "OddsEmpty")
        self.stats_empty.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(table, 5)
        layout.addWidget(self.stats_empty, 5)
        self._statistics_panel_built = True
        self.preferences.apply_density(self)

    def _change_group(self):
        with QSignalBlocker(self.stats_focus):
            self.stats_focus.setCurrentIndex(0)
        header = self.stats_table.horizontalHeader()
        with QSignalBlocker(header):
            if self.stats_group.currentText() == "Odds ranges":
                header.setSortIndicator(0, Qt.SortOrder.AscendingOrder)
            else:
                header.setSortIndicator(1, Qt.SortOrder.DescendingOrder)
        self._update_statistics_panel_content()

    def _focus_group(self, row, column):
        if self.stats_focus.currentIndex():
            self.stats_focus.setCurrentIndex(0)
        else:
            self.stats_focus.setCurrentText(self.stats_table.item(row, 0).text())

    def _schedule_statistics_refresh(self, *args):
        if self.current_view == "statistics":
            self._statistics_timer.start()

    def _reset_statistics_filters(self):
        for widget in (self.stats_sport_filter, self.stats_scope_filter, self.stats_timing_filter,
                       self.stats_tournament_filter, self.stats_range, self.stats_focus):
            with QSignalBlocker(widget):
                widget.setCurrentIndex(0)
        self.stats_search_filter.clear()
        self._update_statistics_panel_content()

    def _statistics_dates(self):
        custom = self.stats_range.currentText() == "Custom"
        for widget in (self.stats_from_date_filter, self.stats_to_date_filter, self.stats_to_label):
            widget.setVisible(custom)
        if custom:
            return self.stats_from_date_filter.date().toPyDate(), self.stats_to_date_filter.date().toPyDate()
        days = (0, 7, 30, 90)[self.stats_range.currentIndex()]
        if days:
            today = QDate.currentDate()
            return today.addDays(1 - days).toPyDate(), today.toPyDate()
        return None, None

    def _update_statistics_panel_content(self):
        if not self._statistics_panel_built:
            self.show_statistics_panel()
            return
        self._statistics_timer.stop()
        if (getattr(self, "_statistics_source", None) is not self.all_bets or
                self._stats_metadata is not self.tracking_metadata):
            self._statistics_source = self.all_bets
            self._stats_metadata = self.tracking_metadata
            self._prepared_statistics_records = metrics.prepare(self.all_bets, self.tracking_metadata)
            sports = sorted({bet.sport for bet in self._prepared_statistics_records}, key=str.casefold)
            replace_options(self.stats_sport_filter, ["All Sports"] + sports)
        start, end = self._statistics_dates()
        scope = self.stats_scope_filter.currentText()
        sport = self.stats_sport_filter.currentText()
        timing = self.stats_timing_filter.currentText()
        search = self.stats_search_filter.text().casefold().split()
        matches = []
        tournaments = set()
        group = self.stats_group.currentText()
        choices = set()
        for bet in self._prepared_statistics_records:
            if sport != "All Sports" and sport != bet.sport:
                continue
            # Keep the selected tournament and group even on an empty search or date range.
            tournaments.add(bet.tournament)
            choices.add(bet.category(group))
            if scope == "Settled Bets" and bet.result == "pending":
                continue
            if scope == "Pending Bets" and bet.result != "pending":
                continue
            if self.stats_timing_filter.currentIndex() and bet.timing != timing:
                continue
            if start and (not bet.stamp or not start <= bet.stamp.date() <= end):
                continue
            if all(word in bet.search for word in search):
                matches.append(bet)
        replace_options(self.stats_tournament_filter, ["All Tournaments"] + sorted(tournaments, key=str.casefold))
        if self.stats_tournament_filter.currentIndex():
            event = self.stats_tournament_filter.currentText()
            matches = [bet for bet in matches if bet.tournament == event]

        groups = metrics.group_records(matches, group)
        choices = sorted(choices, key=str.casefold)
        if group == "Odds ranges":
            choices.sort(key=metrics.ODDS_BANDS.index)
        replace_options(self.stats_focus, ["All groups"] + choices)
        if self.stats_focus.currentIndex():
            name = self.stats_focus.currentText()
            matches = groups.get(name, [])
            groups = {}
            if matches:
                groups[name] = matches
            self.stats_group_hint.setText("Double-click to show all groups")
        else:
            self.stats_group_hint.setText("Double-click a row to filter")
        self._statistics_snapshot = metrics.snapshot(matches)
        if group == "Sports":
            self._stats_groups = self._statistics_snapshot["sports"]
        else:
            self._stats_groups = {name: metrics.summarize(bets) for name, bets in groups.items()}
        self._stats_empty_text = "No bets match these filters. Try resetting the filters."
        if not self.all_bets:
            self._stats_empty_text = "Add a bet or import results in Settings to see your statistics."
        if start and start > end:
            self._stats_empty_text = "Choose an end date on or after the start date."
        self._render_metrics()
        self._update_chart()
        self._render_groups()

    def _render_metrics(self):
        stats = self._statistics_snapshot["overall"]
        decided = stats["wins"] + stats["losses"]
        def card(title, text, subtitle, tone=None):
            value, note = self.stats_cards[title]
            value.setText(text)
            color = color_for(tone)
            value.setStyleSheet("")
            if color:
                value.setStyleSheet(f"color: {color.name()};")
            note.setText(subtitle)
            note.setToolTip(subtitle)
        profit_note = f'{stats["total_bets"]:,} bets in view'
        if stats["undated"]:
            profit_note = f'{stats["undated"]} undated · excluded from chart'
        if stats["missing_profit"]:
            profit_note = f'{stats["missing_profit"]} missing profit'
            if stats["undated"]:
                profit_note += f' · {stats["undated"]} undated'
        card("Total profit", signed(stats["profit"]), profit_note, stats["profit"])
        card("Settled ROI", percent(stats["roi"]), f'{stats["roi_count"]} of {decided} wins/losses', stats["roi"])
        card("Win rate", percent(stats["win_rate"]), f'{stats["wins"]} won · {stats["losses"]} lost')
        card("Settled bets", f'{stats["settled_bets"]:,}', f'{stats["pending_bets"]} pending · {stats["voids"]} void')
        for title, text in (
            ("Total wagered", format_money(stats["wagered"])), ("Average stake", format_money(stats["avg_stake"])),
            ("Average odds", decimal(stats["avg_odds"])), ("Largest win", signed(stats["largest_win"])),
            ("Largest loss", signed(stats["largest_loss"])), ("Max drawdown", format_money(stats["drawdown"])),
        ):
            self.stats_extras[title].setText(text)

    def _update_chart(self):
        empty = "No dated wins or losses with recorded profit."
        if not self._statistics_snapshot["records"]:
            empty = self._stats_empty_text
        self.profit_chart.set_series(self._statistics_snapshot["events"], self.stats_interval.currentText(), empty)

    def _render_groups(self):
        table = self.stats_table
        header = table.horizontalHeader()
        column = header.sortIndicatorSection()
        descending = header.sortIndicatorOrder() == Qt.SortOrder.DescendingOrder
        group = self.stats_group.currentText()
        table.horizontalHeaderItem(0).setText(group)
        names = sorted(self._stats_groups, key=str.casefold)
        if column:
            field = COLUMNS[column - 1][1]
            known = [n for n in names if self._stats_groups[n][field] is not None]
            missing = [n for n in names if self._stats_groups[n][field] is None]
            names = sorted(known, key=lambda n: self._stats_groups[n][field], reverse=descending) + missing
        elif group == "Odds ranges":
            names.sort(key=metrics.ODDS_BANDS.index, reverse=descending)
        elif descending:
            names.reverse()

        self.stats_empty.setText(self._stats_empty_text)
        self.stats_empty.setVisible(not names)
        self.stats_group_hint.setVisible(bool(names))
        table.setVisible(bool(names))
        table.clearSelection()
        table.setRowCount(len(names))
        for index, name in enumerate(names):
            data = self._stats_groups[name]
            item = QTableWidgetItem(name)
            item.setToolTip(f'<qt>{escape(name)}<br>{data["wins"]} won · {data["losses"]} lost · '
                            f'{data["voids"]} void · {data["pending_bets"]} pending</qt>')
            table.setItem(index, 0, item)
            for col, (_, key, formatter) in enumerate(COLUMNS, 1):
                value = data[key]
                item = QTableWidgetItem(formatter(value))
                item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                if key == "roi":
                    item.setToolTip(f'{data["roi_count"]} eligible bets · {format_money(data["roi_stake"])} staked')
                if key in ("profit", "roi") and value:
                    item.setForeground(color_for(value))
                table.setItem(index, col, item)
        table.scrollToTop()
