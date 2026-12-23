"""Read-only result-tracking dialogs; explicit user selection, no database writes."""

from __future__ import annotations

from datetime import datetime, timezone
from typing import TYPE_CHECKING

from PyQt6.QtCore import Qt, QTimer
from PyQt6.QtWidgets import (
    QAbstractItemView, QDialog, QDialogButtonBox, QHeaderView, QLabel,
    QLineEdit, QTableWidget, QTableWidgetItem, QVBoxLayout,
)

if TYPE_CHECKING:
    from .result_providers import Fixture
    from .result_tracker import ReviewItem


def _plain_label(text: str) -> QLabel:
    label = QLabel(text)
    label.setTextFormat(Qt.TextFormat.PlainText)
    label.setWordWrap(True)
    return label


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
    table.setWordWrap(True)
    table.setSortingEnabled(False)
    table.horizontalHeader().setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
    table.verticalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
    return table


class _FixtureDialog(QDialog):
    def __init__(self, parent, fixtures):
        super().__init__(parent)
        self.setWindowTitle("Link a match")
        self.setMinimumSize(740, 330)
        self.resize(1060, 490)
        self.fixtures = list(fixtures)
        self.visible_fixtures = []
        self.selected_fixture = None

        layout = QVBoxLayout(self)
        layout.addWidget(_plain_label("Confirm both teams, the tournament and the local start time before linking."))
        self.search = QLineEdit()
        self.search.setObjectName("fixture_filter")
        self.search.setPlaceholderText("Filter matches by participant, tournament, date, status, sport or API")
        self.search.textChanged.connect(self._filter_fixtures)
        layout.addWidget(self.search)

        self.table = _readonly_table(["Start (local)", "Status", "Sport", "Tournament", "Match", "API"])
        self.table.setObjectName("fixture_candidates")
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.ResizeToContents)
        self.table.horizontalHeaderItem(1).setToolTip("Status reported by the provider at the last lookup.")
        self.table.itemSelectionChanged.connect(self._update_link_button)
        layout.addWidget(self.table, 1)
        self.count = _plain_label("")
        layout.addWidget(self.count)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Cancel)
        self.link_button = buttons.addButton("Link Match", QDialogButtonBox.ButtonRole.AcceptRole)
        self.link_button.setObjectName("link_fixture")
        self.link_button.setDefault(False)
        self.link_button.setAutoDefault(False)
        self.link_button.setEnabled(False)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        self._filter_fixtures("")
        # A first row must never be treated as a deliberate selection merely
        # because the dialog gained focus.
        self.search.setFocus(Qt.FocusReason.OtherFocusReason)
        QTimer.singleShot(0, self.table.resizeRowsToContents)

    @staticmethod
    def _values(fixture) -> tuple[str, str, str, str, str, str]:
        labels = {"scheduled": "Upcoming", "live": "Live", "finished": "Completed",
                  "cancelled": "Cancelled", "postponed": "Postponed"}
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
                    self.table.setItem(row, column, cell)
            self.table.clearSelection()
            self.table.setCurrentCell(-1, -1)
        finally:
            self.table.blockSignals(False)
        self.count.setText(f"Showing {len(self.visible_fixtures)} of {len(self.fixtures)} matches.")
        self.table.resizeRowsToContents()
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
        self.link_button.setEnabled(self._selected_row() is not None)

    def accept(self):
        row = self._selected_row()
        if row is None:
            return
        self.selected_fixture = self.visible_fixtures[row]
        super().accept()


class _ReviewDialog(QDialog):
    _VALID_RESULTS = {"Win", "Lose", "Void"}

    def __init__(self, parent, items):
        super().__init__(parent)
        self.setWindowTitle("Review result proposals")
        self.setMinimumSize(860, 350)
        self.resize(1200, 540)
        self.items = list(items)
        self.accepted_items = []

        layout = QVBoxLayout(self)
        layout.addWidget(_plain_label(
            "Review each proposed result and check the bets you want to settle. "
            "Unchecked bets and results requiring review will remain unchanged."
        ))

        self.table = _readonly_table(["Apply", "Match", "Bet", "Bookmaker", "Odds", "Stake", "Status", "Proposed", "Evidence / note"])
        self.table.setObjectName("result_proposals")
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        for column in (3, 4, 5, 6, 7):
            header.setSectionResizeMode(column, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(8, QHeaderView.ResizeMode.Stretch)
        self.table.setRowCount(len(self.items))
        for row, item in enumerate(self.items):
            checkbox = QTableWidgetItem()
            checkbox.setCheckState(Qt.CheckState.Unchecked)
            if item.result in self._VALID_RESULTS:
                checkbox.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsSelectable)
            else:
                checkbox.setFlags(Qt.ItemFlag.NoItemFlags)
                checkbox.setToolTip("No verified settlement is available for this bet.")
            self.table.setItem(row, 0, checkbox)
            display_result = item.result
            if display_result not in self._VALID_RESULTS:
                display_result = "—"
            expected = item.expected or {}
            evidence = item.note
            api = expected.get("api_provider")
            if api:
                evidence = f"{api}: {evidence}"
            values = (item.matchup, item.bet, expected.get("provider"), expected.get("odds"),
                      expected.get("bet_amount"), item.status, display_result, evidence)
            for column, value in enumerate(values, start=1):
                self.table.setItem(row, column, _cell(value))
        layout.addWidget(self.table, 1)

        self.count = _plain_label("")
        layout.addWidget(self.count)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Cancel)
        self.apply_button = buttons.addButton("Accept Selected", QDialogButtonBox.ButtonRole.AcceptRole)
        self.apply_button.setObjectName("accept_selected_results")
        self.apply_button.setDefault(False)
        self.apply_button.setAutoDefault(False)
        self.apply_button.setEnabled(False)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        self.table.itemChanged.connect(self._update_count)
        self._update_count()
        QTimer.singleShot(0, self.table.resizeRowsToContents)

    def _selected_items(self):
        selected = []
        for row, item in enumerate(self.items):
            checkbox = self.table.item(row, 0)
            if (item.result in self._VALID_RESULTS and checkbox is not None
                    and checkbox.flags() & Qt.ItemFlag.ItemIsUserCheckable
                    and checkbox.checkState() == Qt.CheckState.Checked):
                selected.append(item)
        return selected

    def _update_count(self, *_):
        available = sum(item.result in self._VALID_RESULTS for item in self.items)
        selected = len(self._selected_items())
        self.count.setText(f"{selected} of {available} proposals selected. {len(self.items)} bets checked.")
        self.apply_button.setEnabled(selected > 0)

    def accept(self):
        selected = self._selected_items()
        if not selected:
            return
        self.accepted_items = selected
        super().accept()


def choose_fixture(parent, fixtures) -> Fixture | None:
    """Return the specifically linked fixture, or None if the user cancels."""
    dialog = _FixtureDialog(parent, fixtures)
    if dialog.exec() == QDialog.DialogCode.Accepted:
        return dialog.selected_fixture
    return None


def review_results(parent, items) -> list[ReviewItem]:
    """Return explicitly checked proposals without applying any database writes."""
    dialog = _ReviewDialog(parent, items)
    if dialog.exec() == QDialog.DialogCode.Accepted:
        return dialog.accepted_items
    return []
