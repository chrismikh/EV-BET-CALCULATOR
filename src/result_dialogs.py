"""Read-only result-tracking dialogs; explicit user selection, no database writes."""

from __future__ import annotations

from datetime import datetime, timezone
from math import fsum
from typing import TYPE_CHECKING

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import (
    QAbstractItemView, QApplication, QComboBox, QDialog, QDialogButtonBox,
    QHeaderView, QHBoxLayout, QLabel, QLineEdit, QMessageBox, QPlainTextEdit,
    QTabBar, QTableWidget, QTableWidgetItem, QVBoxLayout,
)

try:
    from src.bet_details import format_money
    from src.bet_validation import calculate_profit, optional_number
    from src.utils import format_odds
except ModuleNotFoundError:
    from bet_details import format_money
    from bet_validation import calculate_profit, optional_number
    from utils import format_odds

if TYPE_CHECKING:
    from .result_providers import Fixture
    from .result_tracker import ReviewItem


def _plain_label(text: str, role="Muted") -> QLabel:
    label = QLabel(text)
    label.setTextFormat(Qt.TextFormat.PlainText)
    label.setWordWrap(True)
    label.setObjectName(role)
    return label


def _dialog_layout(dialog, title):
    dialog.setObjectName("BetBrowser")
    layout = QVBoxLayout(dialog)
    layout.setContentsMargins(20, 16, 20, 16)
    layout.setSpacing(10)
    layout.addWidget(_plain_label(title, "PageTitle"))
    return layout


def _action(buttons, text, name):
    button = buttons.addButton(text, QDialogButtonBox.ButtonRole.AcceptRole)
    button.setProperty("primary", True)
    button.setObjectName(name)
    button.setAutoDefault(False)
    button.setDefault(False)
    button.setEnabled(False)
    return button


def _emphasize(cell, color=None):
    font = cell.font()
    font.setBold(True)
    cell.setFont(font)
    if color:
        shade = QApplication.instance().property(color)
        if shade:
            cell.setForeground(shade)


def _format_date(value, local=False) -> str:
    """Display an aware start time using local time or UTC."""
    if isinstance(value, datetime):
        parsed = value
    else:
        try:
            parsed = datetime.fromisoformat(str(value or "").replace("Z", "+00:00"))
        except (ValueError, TypeError):
            return "Time unavailable"
    if parsed.utcoffset() is None:
        return "Time zone unavailable"
    try:
        if local:
            return parsed.astimezone().strftime("%Y-%m-%d %H:%M")
        return parsed.astimezone(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    except (ValueError, OverflowError):
        return "Time unavailable"


def _date_utc(value) -> str:
    return _format_date(value)


def _date_local(value) -> str:
    return _format_date(value, local=True)


def _cell(value) -> QTableWidgetItem:
    if value is None:
        text = ""
    else:
        text = str(value)
    item = QTableWidgetItem(text)
    item.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
    return item


def _readonly_table(columns: list[str]) -> QTableWidget:
    table = QTableWidget(0, len(columns))
    table.setHorizontalHeaderLabels(columns)
    table.verticalHeader().hide()
    table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
    table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
    table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
    table.setAlternatingRowColors(True)
    table.setWordWrap(False)
    table.setShowGrid(False)
    table.verticalHeader().setDefaultSectionSize(42)
    table.setSortingEnabled(False)
    table.horizontalHeader().setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
    return table


class _FixtureDialog(QDialog):
    def __init__(self, parent, fixtures):
        super().__init__(parent)
        self.setWindowTitle("Link a match")
        self.setMinimumSize(700, 360)
        self.resize(1060, 490)
        priority = {"live": 0, "scheduled": 1}
        self.fixtures = sorted(fixtures, key=lambda f: (
            priority.get(getattr(f, "status", ""), 2), _date_utc(f.scheduled_start)))
        self.visible_fixtures = []
        self.selected_fixture = None

        layout = _dialog_layout(self, "Link a match")
        filters = QHBoxLayout()
        self.status = QComboBox()
        self.status.setAccessibleName("Match status")
        self.status.addItem("All matches", "")
        for key, title in (("live", "Live"), ("scheduled", "Upcoming"), ("finished", "Completed")):
            number = sum(getattr(f, "status", "") == key for f in self.fixtures)
            self.status.addItem(f"{title} ({number})", key)
        filters.addWidget(self.status)
        self.search = QLineEdit()
        self.search.setObjectName("fixture_filter")
        self.search.setAccessibleName("Filter available matches")
        self.search.setClearButtonEnabled(True)
        self.search.setPlaceholderText("Filter by team, tournament, date or API")
        self.search.textChanged.connect(self._filter_fixtures)
        self.status.currentIndexChanged.connect(lambda: self._filter_fixtures(self.search.text()))
        filters.addWidget(self.search, 1)
        layout.addLayout(filters)

        self.table = _readonly_table(["Start (local)", "Status", "Sport", "Tournament", "Match", "API"])
        self.table.setObjectName("fixture_candidates")
        self.table.setAccessibleName("Available matches")
        header = self.table.horizontalHeader()
        header.setMinimumSectionSize(90)
        header.moveSection(4, 2)
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeaderItem(1).setToolTip("Status reported by the provider at the last lookup.")
        self.table.itemSelectionChanged.connect(self._update_link_button)
        self.table.cellDoubleClicked.connect(self._link_row)
        layout.addWidget(self.table, 1)
        self.empty = _plain_label("", "OddsEmpty")
        self.empty.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.empty, 1)
        self.count = _plain_label("")
        self.count.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        layout.addWidget(self.count)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Cancel)
        self.link_button = _action(buttons, "Link Match", "link_fixture")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        self._filter_fixtures("")
        # A first row must never be treated as a deliberate selection merely
        # because the dialog gained focus.
        self.search.setFocus(Qt.FocusReason.OtherFocusReason)
        if not self.fixtures:
            self.search.hide()
            self.status.hide()
            self.link_button.hide()
            buttons.button(QDialogButtonBox.StandardButton.Cancel).setText("Back to search")

    @staticmethod
    def _values(fixture) -> tuple[str, str, str, str, str, str]:
        labels = {"scheduled": "Upcoming", "live": "Live", "finished": "Completed",
                  "cancelled": "Cancelled", "postponed": "Postponed", "rescheduled": "Rescheduled"}
        status = labels.get(getattr(fixture, "status", ""), "—")
        return (_date_local(fixture.scheduled_start), status, fixture.sport, fixture.tournament,
                f"{fixture.team_a} vs {fixture.team_b}", fixture.provider)

    def _filter_fixtures(self, query: str):
        tokens = query.casefold().split()
        self.visible_fixtures = []
        self.table.blockSignals(True)
        try:
            self.table.clearSelection()
            self.table.setCurrentCell(-1, -1)
            self.table.setRowCount(0)
            for fixture in self.fixtures:
                status = self.status.currentData()
                if status and getattr(fixture, "status", "") != status:
                    continue
                values = self._values(fixture)
                searchable = " ".join(str(value) for value in values).casefold()
                if not all(token in searchable for token in tokens):
                    continue
                row = len(self.visible_fixtures)
                self.visible_fixtures.append(fixture)
                self.table.insertRow(row)
                for column, value in enumerate(values):
                    cell = _cell(value)
                    if column == 0:
                        cell.setToolTip(_date_utc(fixture.scheduled_start))
                        _emphasize(cell)
                    elif column == 1 and value == "Live":
                        _emphasize(cell, "positiveColor")
                    elif column == 1 and value == "Upcoming":
                        _emphasize(cell)
                    elif column == 4:
                        _emphasize(cell)
                    self.table.setItem(row, column, cell)
            self.table.clearSelection()
            self.table.setCurrentCell(-1, -1)
        finally:
            self.table.blockSignals(False)
        self.table.setVisible(bool(self.visible_fixtures))
        self.count.setVisible(bool(self.visible_fixtures))
        self.empty.setVisible(not self.visible_fixtures)
        if self.fixtures:
            self.empty.setText("No matches fit these filters. Clear the search or choose All matches.")
        else:
            self.empty.setText("No matches found. Check the team names and local date, or enter the match manually.")
        self._update_link_button()

    def _selected_row(self) -> int | None:
        rows = self.table.selectionModel().selectedRows()
        if len(rows) != 1:
            return None
        row = rows[0].row()
        if 0 <= row < len(self.visible_fixtures):
            return row
        return None

    def _update_link_button(self):
        row = self._selected_row()
        self.link_button.setEnabled(row is not None)
        if row is None:
            self.count.setText(f"{len(self.visible_fixtures)} of {len(self.fixtures)} matches   ·   "
                               "Check the teams and local start time. Double-click a match to link it.")
        else:
            start, status, sport, tournament, match, api = self._values(self.visible_fixtures[row])
            self.count.setText(f"{match}   ·   {sport}   ·   {tournament}   ·   {start} local   ·   {api}")

    def resizeEvent(self, event):
        super().resizeEvent(event)
        # Sport and API remain visible in the selected match summary.
        self.table.setColumnHidden(2, self.width() < 810)
        self.table.setColumnHidden(5, self.width() < 890)

    def _link_row(self, row, column):
        if 0 <= row < len(self.visible_fixtures):
            self.table.selectRow(row)
            self.accept()

    def accept(self):
        row = self._selected_row()
        if row is None:
            return
        self.selected_fixture = self.visible_fixtures[row]
        super().accept()


def _profit(item):
    expected = item.expected or {}
    stake = optional_number(expected.get("bet_amount"), 0)
    if not stake or not item.result:
        return None
    try:
        return calculate_profit(expected.get("odds"), stake, item.result)
    except ValueError:
        return None


def _total(items):
    values = [_profit(item) for item in items]
    if None in values:
        return None
    return round(fsum(values), 2)


class _ReviewDialog(QDialog):
    _VALID_RESULTS = {"Win", "Lose", "Void"}

    def __init__(self, parent, items):
        super().__init__(parent)
        self.setWindowTitle("Review result proposals")
        self.setMinimumSize(720, 470)
        self.resize(1060, 620)
        self.items = list(items)
        self.accepted_items = []
        self.ready = [item.result in self._VALID_RESULTS for item in self.items]
        self.profits = [_profit(item) for item in self.items]

        layout = _dialog_layout(self, "Review results")
        self.tabs = QTabBar()
        self.tabs.setAccessibleName("Result groups")
        self.tabs.setExpanding(False)
        verified = sum(self.ready)
        self.tabs.addTab(f"Verified proposals ({verified})")
        self.tabs.addTab(f"Manual review ({len(self.items) - verified})")
        self.tabs.setTabEnabled(0, bool(verified))
        self.tabs.setTabEnabled(1, len(self.items) > verified)
        layout.addWidget(self.tabs)
        self.hint = _plain_label("")
        layout.addWidget(self.hint)

        self.table = _readonly_table(["Apply", "Match", "Bet", "Bookmaker", "Odds", "Stake", "Result", "Profit"])
        self.table.setObjectName("result_proposals")
        self.table.setAccessibleName("Reviewed bets")
        header = self.table.horizontalHeader()
        header.setMinimumSectionSize(64)
        for column, width in ((0, 70), (3, 125), (4, 82), (5, 95), (6, 90), (7, 105)):
            header.resizeSection(column, width)
        for column in (1, 2):
            header.setSectionResizeMode(column, QHeaderView.ResizeMode.Stretch)
        self.table.setRowCount(len(self.items))
        for row, item in enumerate(self.items):
            checkbox = QTableWidgetItem()
            checkbox.setCheckState(Qt.CheckState.Unchecked)
            if self.ready[row]:
                checkbox.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsSelectable)
                checkbox.setData(Qt.ItemDataRole.AccessibleTextRole, f"Apply {item.result} to {item.matchup}, {item.bet}")
            else:
                checkbox.setFlags(Qt.ItemFlag.NoItemFlags)
            self.table.setItem(row, 0, checkbox)
            expected = item.expected or {}
            odds = optional_number(expected.get("odds"), 1)
            price = "—"
            if odds is not None:
                price = format_odds(odds)
            outcome = item.status
            if self.ready[row]:
                outcome = item.result
            profit = self.profits[row]
            values = (item.matchup, item.bet, expected.get("provider") or "—", price,
                      format_money(expected.get("bet_amount")), outcome, format_money(profit, signed=True))
            for column, value in enumerate(values, start=1):
                cell = _cell(value)
                if column == 1:
                    _emphasize(cell)
                if column in (6, 7) and profit:
                    if profit > 0:
                        _emphasize(cell, "positiveColor")
                    else:
                        _emphasize(cell, "negativeColor")
                self.table.setItem(row, column, cell)
        layout.addWidget(self.table, 1)

        layout.addWidget(_plain_label("Evidence and match details", "PriceTitle"))
        self.evidence = QPlainTextEdit()
        self.evidence.setReadOnly(True)
        self.evidence.setTabChangesFocus(True)
        self.evidence.setAccessibleName("Complete evidence and match details")
        self.evidence.setFixedHeight(94)
        layout.addWidget(self.evidence)

        footer = QHBoxLayout()
        self.count = _plain_label("", "PriceTitle")
        footer.addWidget(self.count, 1)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Cancel)
        self.apply_button = _action(buttons, "Review selected…", "accept_selected_results")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        footer.addWidget(buttons)
        layout.addLayout(footer)

        self.table.currentCellChanged.connect(self._show_evidence)
        self.table.itemChanged.connect(self._update_count)
        self.tabs.currentChanged.connect(self._show_group)
        self._show_group(self.tabs.currentIndex())

    def resizeEvent(self, event):
        super().resizeEvent(event)
        # Reserve space for the pick and outcome on narrow displays.
        self.table.setColumnHidden(3, self.width() < 920)
        self.table.setColumnHidden(4, self.width() < 790)

    def _show_group(self, index):
        verified = index == 0
        self.table.setColumnHidden(0, not verified)
        self.table.setColumnHidden(7, not verified)
        self.table.horizontalHeaderItem(6).setText("Status")
        self.table.setColumnWidth(6, 184)
        self.hint.setText("These bets stay pending. Read the reason below, then edit or settle them in Pending Bets.")
        if verified:
            self.table.horizontalHeaderItem(6).setText("Result")
            self.table.setColumnWidth(6, 90)
            self.hint.setText("Select a row to read the evidence. Check only the results you want to settle.")
        self.apply_button.setVisible(verified)
        first = -1
        for row, ready in enumerate(self.ready):
            self.table.setRowHidden(row, ready != verified)
            if first < 0 and ready == verified:
                first = row
        self.table.setCurrentCell(first, 1)
        self.table.scrollToTop()
        self._show_evidence()
        self._update_count()

    def _show_evidence(self, *_):
        row = self.table.currentRow()
        if row < 0:
            self.evidence.clear()
            return
        item = self.items[row]
        expected = item.expected or {}
        context = [expected.get(name) for name in ("sport", "tournament", "provider")]
        context.append("Odds " + self.table.item(row, 4).text())
        if expected.get("api_provider"):
            context.append(expected["api_provider"])
        if expected.get("scheduled_start"):
            context.append(_date_local(expected["scheduled_start"]) + " local")
        if expected.get("fixture_id"):
            context.append(f"Match ID {expected['fixture_id']}")
        lines = [f"{item.matchup}   ·   {item.bet}", "   ·   ".join(str(s) for s in context if s),
                 f"{item.status}   ·   {item.note}"]
        if self.ready[row] and self.profits[row] is None:
            lines.insert(0, "Profit unavailable. Check the odds and stake before settling.")
        self.evidence.setPlainText("\n".join(line for line in lines if line))

    def _selected_items(self):
        selected = []
        for row, item in enumerate(self.items):
            checkbox = self.table.item(row, 0)
            if (self.ready[row] and checkbox is not None
                    and checkbox.flags() & Qt.ItemFlag.ItemIsUserCheckable
                    and checkbox.checkState() == Qt.CheckState.Checked):
                selected.append(item)
        return selected

    def _update_count(self, *_):
        items = self._selected_items()
        amount = format_money(_total(items), signed=True)
        self.count.setText(f"{len(items)} selected   ·   Net profit  {amount}")
        self.apply_button.setEnabled(bool(items) and self.tabs.currentIndex() == 0)

    def accept(self):
        selected = self._selected_items()
        if not selected or self.tabs.currentIndex() != 0:
            return
        self.accepted_items = selected
        super().accept()


def _confirm_results(parent, items):
    total = _total(items)
    if total is None:
        QMessageBox.warning(parent, "Review results", "A profit could not be calculated. Verify the odds and stakes first.")
        return False
    summary = "   ·   ".join(f"{sum(i.result == key for i in items)} {label}"
                             for key, label in (("Win", "won"), ("Lose", "lost"), ("Void", "void")))
    box = QMessageBox(parent)
    box.setTextFormat(Qt.TextFormat.PlainText)
    box.setWindowTitle("Confirm settlement")
    box.setText(f"Settle {len(items)} selected bets?")
    if len(items) == 1:
        box.setText("Settle this bet?")
    box.setInformativeText(f"{summary}\nNet profit  {format_money(total, signed=True)}\n\n"
                           "These bets will move to History. All other bets will stay pending.")
    box.setDetailedText("\n".join(
        f"{i.matchup}  ·  {i.bet}  ·  {(i.expected or {}).get('provider') or '—'}  ·  "
        f"{i.result}  ·  {format_money(_profit(i), signed=True)}" for i in items))
    confirm = box.addButton("Confirm Settlement", QMessageBox.ButtonRole.AcceptRole)
    cancel = box.addButton(QMessageBox.StandardButton.Cancel)
    box.setDefaultButton(cancel)
    box.setEscapeButton(cancel)
    box.exec()
    return box.clickedButton() is confirm


def choose_fixture(parent, fixtures) -> Fixture | None:
    """Return the specifically linked fixture, or None if the user cancels."""
    dialog = _FixtureDialog(parent, fixtures)
    if dialog.exec() == QDialog.DialogCode.Accepted:
        return dialog.selected_fixture
    return None


def review_results(parent, items) -> list[ReviewItem]:
    """Return explicitly checked proposals without applying any database writes."""
    dialog = _ReviewDialog(parent, items)
    if dialog.exec() == QDialog.DialogCode.Accepted and _confirm_results(parent, dialog.accepted_items):
        return dialog.accepted_items
    return []
