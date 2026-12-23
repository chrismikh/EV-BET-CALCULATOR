from __future__ import annotations

from datetime import datetime, timezone
from html import escape
from typing import List, Dict, Tuple, Optional

from PyQt6.QtCore import Qt, QThread, QTimer, QDate
from PyQt6.QtGui import QAction, QIcon, QColor
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QTableWidget, QTableWidgetItem, QComboBox, QPushButton, QGroupBox, QLineEdit,
    QMessageBox, QDialog, QStatusBar, QHeaderView,
    QTreeWidget, QTreeWidgetItem, QTabWidget, QFrame,
    QFormLayout, QScrollArea, QInputDialog, QGridLayout, QDateEdit, QSizePolicy, QCheckBox, QCompleter
)

try:
    import src.theme_manager as theme_manager
except ModuleNotFoundError:
    import theme_manager as theme_manager

try:
    from src.database import DatabaseManager, expected_bet_fields
except ModuleNotFoundError:
    from database import DatabaseManager, expected_bet_fields

try:
    from src.models import RowTuple, MatchBetTuple, SheetCacheEntry
except ModuleNotFoundError:
    from models import RowTuple, MatchBetTuple, SheetCacheEntry

try:
    from src.utils import resource_path, round_odds_key, calc_ev, extract_team_from_bet, fmt_wr, fmt_ev, format_odds
    from src.bet_validation import normalize_bet, calculate_profit, finite_number, optional_number
except ModuleNotFoundError:
    from utils import resource_path, round_odds_key, calc_ev, extract_team_from_bet, fmt_wr, fmt_ev, format_odds
    from bet_validation import normalize_bet, calculate_profit, finite_number, optional_number

try:
    from src.normalization import (
        normalize_tournament_name, tournament_filter_labels, name_key, sport_name_key,
        preferred_bet_names, similar_bet_names, split_matchup,
    )
except ModuleNotFoundError:
    from normalization import (
        normalize_tournament_name, tournament_filter_labels, name_key, sport_name_key,
        preferred_bet_names, similar_bet_names, split_matchup,
    )

try:
    from src.data_processing import process_bets_to_cache, load_bet_snapshot
except ModuleNotFoundError:
    from data_processing import process_bets_to_cache, load_bet_snapshot

try:
    from src.workers import RefreshWorker, TaskWorker
except ModuleNotFoundError:
    from workers import RefreshWorker, TaskWorker

try:
    from src.dialogs import SettingsDialog, review_bet_names
except ModuleNotFoundError:
    from dialogs import SettingsDialog, review_bet_names

try:
    from src.result_settings import ResultSettings
    from src.result_tracker import (ResultTracker, LINK_FIELDS, fixture_metadata,
                                    linked_fixture, market_description, proposal_matches_bet)
    from src.result_identity import (canonical_sport, display_sport, metadata_describes_fixture,
                                     metadata_describes_bet, supported_market_types, map_handicap_lines, total_maps_lines, ROUND_MARKETS)
    from src.result_dialogs import choose_fixture, review_results
except ModuleNotFoundError:
    from result_settings import ResultSettings
    from result_tracker import (ResultTracker, LINK_FIELDS, fixture_metadata,
                                linked_fixture, market_description, proposal_matches_bet)
    from result_identity import (canonical_sport, display_sport, metadata_describes_fixture,
                                 metadata_describes_bet, supported_market_types, map_handicap_lines, total_maps_lines, ROUND_MARKETS)
    from result_dialogs import choose_fixture, review_results

class SortableTableWidgetItem(QTableWidgetItem):
    def __init__(self, text, sort_value):
        super().__init__(text)
        self.sort_value = sort_value

    def __lt__(self, other):
        v1 = self.sort_value
        v2 = other.sort_value
        if v1 is None: v1 = -float('inf')
        if v2 is None: v2 = -float('inf')
        return v1 < v2


class MainWindow(QMainWindow):
    def __init__(self, db=None, result_settings=None, result_tracker=None):
        super().__init__()
        self.db = db if db is not None else DatabaseManager()
        self.setWindowTitle("EV Bet Calculator")
        self.resize(1200, 800)
        self.setMinimumSize(1150, 600)
        self.data_cache: Dict[str, SheetCacheEntry] = {}
        self._previous_data_cache: Dict[str, SheetCacheEntry] = {}
        self.matchbet_data: List[MatchBetTuple] = []
        self.all_bets: List[Tuple] = []
        self.tracking_metadata = {}
        self.result_settings = result_settings
        if self.result_settings is None:
            self.result_settings = ResultSettings()
        self.result_tracker = result_tracker
        if self.result_tracker is None:
            self.result_tracker = ResultTracker()
        self._linked_fixture = None
        self._result_reviews = []
        self._tracking_timer = QTimer(self)
        self._tracking_timer.setInterval(30 * 60 * 1000)
        self._tracking_timer.timeout.connect(self._automatic_result_check)
        self._jobs = {}
        self._busy = False
        self._close_when_idle = False
        self.pending_page_index = 0
        self.current_rows: List[RowTuple] = []
        self.odds_index: Dict[float, Tuple[Optional[float], Optional[float], Optional[int], Optional[int]]] = {}
        self.dark_mode = True
        self.current_view = "table"  # "table", "statistics", "add_bet", "pending_bets"
        self.editing_bet_id: Optional[str] = None  # None = add mode, str = edit/settle mode
        self._editing_original = None
        self._editing_metadata = {}
        self._match_winner_side = None
        self._form_sport_names = {}
        self._form_provider_names = {}
        self._form_names_by_sport = {}
        self._statistics_panel_built = False
        self._statistics_timer = QTimer(self)
        self._statistics_timer.setSingleShot(True)
        self._statistics_timer.setInterval(200)
        self._statistics_timer.timeout.connect(self._update_statistics_panel_content)
        self._build_ui()
        self._connect()
        theme_manager.apply_theme(QApplication.instance(), dark=self.dark_mode)

    # UI
    def _build_ui(self):
        # Central widget and root layout
        central = QWidget()
        self.setCentralWidget(central)
        root_layout = QHBoxLayout(central)

        # --- Sidebar (Controls) ---
        sidebar = QWidget(); sidebar.setObjectName("Sidebar"); sidebar.setFixedWidth(280)
        sidebar_layout = QVBoxLayout(sidebar)
        sidebar_layout.setContentsMargins(10, 10, 10, 10)
        sidebar_layout.setSpacing(10)
        root_layout.addWidget(sidebar)

        # Sport and Bet Type selectors
        controls_layout = QHBoxLayout()
        controls_layout.addWidget(QLabel("Sport:"))
        self.sport_combo = QComboBox(); controls_layout.addWidget(self.sport_combo)
        controls_layout.addWidget(QLabel("Bet Type:"))
        self.bettype_combo = QComboBox(); self.bettype_combo.addItems(["Live", "Not Live"]); controls_layout.addWidget(self.bettype_combo)
        sidebar_layout.addLayout(controls_layout)

        # Team selector
        team_layout = QHBoxLayout()
        team_layout.addWidget(QLabel("Team:"))
        self.team_combo = QComboBox()
        self.team_combo.addItem("All Teams")
        self.team_combo.setSizePolicy(self.team_combo.sizePolicy())
        team_layout.addWidget(self.team_combo, 1)
        sidebar_layout.addLayout(team_layout)

        # Tournament selector
        tournament_layout = QHBoxLayout()
        tournament_layout.addWidget(QLabel("Tournament:"))
        self.tournament_combo = QComboBox()
        self.tournament_combo.addItem("All Tournaments")
        self.tournament_combo.setSizePolicy(self.tournament_combo.sizePolicy())
        tournament_layout.addWidget(self.tournament_combo, 1)
        sidebar_layout.addLayout(tournament_layout)

        # Provider selector
        provider_layout = QHBoxLayout()
        provider_layout.addWidget(QLabel("Provider:"))
        self.provider_combo = QComboBox()
        self.provider_combo.addItem("All Providers")
        self.provider_combo.setSizePolicy(self.provider_combo.sizePolicy())
        provider_layout.addWidget(self.provider_combo, 1)
        sidebar_layout.addLayout(provider_layout)

        # Comparison GroupBox
        self.compare_group = QGroupBox("Historical Odds")
        cg = QVBoxLayout(self.compare_group)
        odds_a_layout = QHBoxLayout(); odds_a_layout.addWidget(QLabel("Odds A:")); self.entry_odds_a = QLineEdit(); odds_a_layout.addWidget(self.entry_odds_a); cg.addLayout(odds_a_layout)
        odds_b_layout = QHBoxLayout(); odds_b_layout.addWidget(QLabel("Odds B:")); self.entry_odds_b = QLineEdit(); self.entry_odds_b.setPlaceholderText("Optional"); odds_b_layout.addWidget(self.entry_odds_b); cg.addLayout(odds_b_layout)
        self.btn_compare = QPushButton("Check Odds"); cg.addWidget(self.btn_compare)
        sidebar_layout.addWidget(self.compare_group)
        
        # Statistics Button
        self.btn_statistics = QPushButton("Statistics")
        self.btn_statistics.setCheckable(True)
        sidebar_layout.addWidget(self.btn_statistics)
        
        # Data Table Button
        self.btn_data_table = QPushButton("Data Table")
        self.btn_data_table.setCheckable(True)
        self.btn_data_table.setChecked(True)  # default view
        sidebar_layout.addWidget(self.btn_data_table)

        # Add New Bet Button
        self.btn_add_bet = QPushButton("Add New Bet")
        self.btn_add_bet.setCheckable(True)
        sidebar_layout.addWidget(self.btn_add_bet)

        # Pending Bets Button
        self.btn_pending_bets = QPushButton("Pending Bets")
        self.btn_pending_bets.setCheckable(True)
        sidebar_layout.addWidget(self.btn_pending_bets)

        self._nav_buttons = [self.btn_statistics, self.btn_data_table, self.btn_add_bet, self.btn_pending_bets]
        
        sidebar_layout.addStretch(1)

        # Bottom buttons
        self.btn_refresh = QPushButton(" Force Refresh"); self.btn_refresh.setIcon(QIcon(resource_path("icons/refresh-cw.svg"))); sidebar_layout.addWidget(self.btn_refresh)

        # --- Main Content (Results) ---
        main_content = QWidget(); main_layout = QVBoxLayout(main_content); main_layout.setContentsMargins(10, 10, 10, 0); root_layout.addWidget(main_content, 1)

        # Comparison Result Card
        self.compare_card = QGroupBox(); self.compare_card.setObjectName("CompareCard"); card_layout = QVBoxLayout(self.compare_card)
        self.compare_result = QLabel("Enter one or two decimal odds to check your historical results."); self.compare_result.setWordWrap(True); self.compare_result.setAlignment(Qt.AlignmentFlag.AlignCenter); self.compare_result.setMinimumHeight(80); card_layout.addWidget(self.compare_result); main_layout.addWidget(self.compare_card)

        # Data Table
        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(["Odds", "Live WR %", "Prematch WR %", "EV %", "Live sample"])
        
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.verticalHeader().setVisible(False)
        self.table.setSortingEnabled(True)

        # Configure Header
        header = self.table.horizontalHeader()
        header.setSortIndicatorShown(True)
        header.setSectionsMovable(False)
        header.setDefaultAlignment(Qt.AlignmentFlag.AlignCenter)
        
        # Stretch all columns to fill available space evenly
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        
        main_layout.addWidget(self.table, 1)
        
        # Statistics Panel (initially hidden)
        self.statistics_panel = QWidget()
        statistics_layout = QVBoxLayout(self.statistics_panel)
        statistics_layout.setContentsMargins(10, 10, 10, 10)
        # Empty panel for now
        placeholder_label = QLabel("Statistics panel - coming soon")
        placeholder_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        placeholder_label.setStyleSheet("font-size: 16px; color: gray;")
        statistics_layout.addWidget(placeholder_label)
        main_layout.addWidget(self.statistics_panel, 1)
        self.statistics_panel.hide()  # Start hidden

        # --- Add Bet Panel (initially hidden) ---
        self._build_add_bet_panel(main_layout)

        # --- Pending Bets Panel (initially hidden) ---
        self._build_pending_bets_panel(main_layout)

        # --- Change Notification Panel (initially hidden) ---
        self.changes_panel = QWidget()
        changes_layout = QVBoxLayout(self.changes_panel)
        changes_layout.setContentsMargins(10, 10, 10, 10)
        
        # Header with title and dismiss button
        changes_header = QHBoxLayout()
        self.changes_title = QLabel("New Data Added")
        self.changes_title.setStyleSheet("font-size: 14px; font-weight: bold;")
        changes_header.addWidget(self.changes_title)
        changes_header.addStretch(1)
        self.btn_dismiss_changes = QPushButton("Dismiss")
        self.btn_dismiss_changes.setFixedWidth(80)
        changes_header.addWidget(self.btn_dismiss_changes)
        changes_layout.addLayout(changes_header)
        
        # Text area for changes
        self.changes_text = QLabel("No new data")
        self.changes_text.setWordWrap(True)
        self.changes_text.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignLeft)
        self.changes_text.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        changes_layout.addWidget(self.changes_text)
        
        main_layout.addWidget(self.changes_panel, 0)
        self.changes_panel.hide()  # Start hidden

        # --- Status Bar & Menu ---
        self.status_bar = QStatusBar(); self.setStatusBar(self.status_bar); self.set_status("Ready")
        self.act_settings = QAction("Settings", self)
        self.act_settings.triggered.connect(self.open_settings_dialog)
        self.menuBar().addAction(self.act_settings)
        act_exit = QAction("Exit", self); act_exit.triggered.connect(self.close); self.menuBar().addAction(act_exit)

    def _connect(self):
        self.btn_refresh.clicked.connect(lambda checked=False: self.refresh_data(force=True, force_network=True))
        self.btn_compare.clicked.connect(self.compare_by_odds)
        self.sport_combo.currentTextChanged.connect(self.on_sport_change)
        self.bettype_combo.currentTextChanged.connect(self.on_bet_type_change)
        self.tournament_combo.currentTextChanged.connect(self.on_tournament_change)
        self.provider_combo.currentTextChanged.connect(self.on_provider_change)
        self.entry_odds_a.textChanged.connect(self.recompute_comparison_inline)
        self.entry_odds_b.textChanged.connect(self.recompute_comparison_inline)
        self.team_combo.currentTextChanged.connect(self.on_team_change)
        self.btn_statistics.clicked.connect(lambda checked=False: self.show_statistics_panel())
        self.btn_data_table.clicked.connect(self.show_data_table_panel)
        self.btn_add_bet.clicked.connect(self.show_add_bet_panel)
        self.btn_pending_bets.clicked.connect(self.show_pending_bets_panel)
        self.btn_dismiss_changes.clicked.connect(self.dismiss_changes_panel)

    # Helpers
    def set_status(self, text: str): self.status_bar.showMessage(text)
    def set_controls_enabled(self, enabled: bool):
        for w in [self.sport_combo,self.bettype_combo,self.team_combo,self.tournament_combo,self.provider_combo,self.btn_refresh,self.entry_odds_a,self.entry_odds_b,self.btn_compare]:
            w.setEnabled(enabled)

    def get_sorted_sports(self) -> List[str]:
        def count_bets(sport):
            entry = self.data_cache[sport]
            total = 0
            for r in entry.rows:
                # r[3] is live_cnt, r[4] is prem_cnt
                total += (r[3] or 0) + (r[4] or 0)
            return total
        return sorted(self.data_cache.keys(), key=count_bets, reverse=True)
    # Data
    def fill_table(self, rows: List[RowTuple], bet_type: str):
        self.table.setSortingEnabled(False)
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            odds, live_wr, prem_wr, _, _ = row
            odds_item = SortableTableWidgetItem(format_odds(odds), odds)
            odds_item.setData(Qt.ItemDataRole.UserRole, row)
            cells = [
                odds_item,
                SortableTableWidgetItem(fmt_wr(live_wr), live_wr),
                SortableTableWidgetItem(fmt_wr(prem_wr), prem_wr),
                SortableTableWidgetItem("", None),
                SortableTableWidgetItem("", None),
            ]
            for column, item in enumerate(cells):
                item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setItem(index, column, item)
        self._update_odds_table_estimates(bet_type)

    def update_ev_only(self):
        self._update_odds_table_estimates(self.bettype_combo.currentText())
        self.recompute_comparison_inline()

    def _update_odds_table_estimates(self, timing):
        self.table.setSortingEnabled(False)
        app = QApplication.instance()
        is_live = timing == "Live"
        self.table.horizontalHeaderItem(4).setText("Live sample" if is_live else "Prematch sample")
        for index in range(self.table.rowCount()):
            odds, live_wr, prem_wr, live_count, prem_count = self.table.item(index, 0).data(Qt.ItemDataRole.UserRole)
            win_rate, count = (live_wr, live_count) if is_live else (prem_wr, prem_count)
            ev_text, ev = fmt_ev(win_rate, odds, count)
            ev_item = self.table.item(index, 3)
            ev_item.setText(ev_text)
            ev_item.sort_value = ev
            tone = "neutralColor"
            if ev is not None and round(ev * 100, 2) != 0:
                tone = "positiveColor" if ev > 0 else "negativeColor"
            color = app.property(tone)
            if isinstance(color, QColor):
                ev_item.setForeground(color)
            sample_item = self.table.item(index, 4)
            sample_item.setText(str(count or 0))
            sample_item.sort_value = count or 0
        self.table.setSortingEnabled(True)
        header = self.table.horizontalHeader()
        self.table.sortItems(header.sortIndicatorSection(), header.sortIndicatorOrder())

    def recompute_comparison_inline(self):
        estimates = []
        is_live = self.bettype_combo.currentText() == "Live"
        for label, field in (("Odds A", self.entry_odds_a), ("Odds B", self.entry_odds_b)):
            text = field.text().strip()
            if not text:
                continue
            try:
                odds = finite_number(text, label, 1)
            except ValueError:
                estimates.append(f"{label} needs decimal odds of at least 1.00.")
                continue

            price = f"{label} · {format_odds(odds)}   |   Break-even win rate {fmt_wr(1 / odds)}"
            live_wr, prem_wr, live_count, prem_count = self.odds_index.get(
                round_odds_key(odds), (None, None, None, None)
            )
            win_rate, count = (live_wr, live_count) if is_live else (prem_wr, prem_count)
            if count:
                ev_text, _ = fmt_ev(win_rate, odds, count)
                evidence = f"Estimated EV {ev_text}   |   Historical win rate {fmt_wr(win_rate)}   |   Sample size {count}"
            else:
                evidence = "No settled bets at these odds for the selected filters. Sample size 0."
            estimates.append(f"{price}\n{evidence}")
        if not estimates:
            estimates.append("Enter one or two decimal odds to see the break-even win rate and your results at that price.")
        self.compare_result.setText("\n\n".join(estimates))

    def compare_by_odds(self):
        self.recompute_comparison_inline()

    def on_bet_type_change(self): self.update_ev_only()

    def on_sport_change(self):
        sport = self.sport_combo.currentText()
        self._populate_tournament_combo(sport)
        self._populate_team_combo(sport)
        self._populate_provider_combo(sport)
        self.refresh_data(False)

    def on_tournament_change(self):
        self._apply_filters()

    def on_team_change(self):
        self._apply_filters()

    def on_provider_change(self):
        self._apply_filters()

    def _get_tournaments_for_sport(self, sport: str) -> List[str]:
        """Return normalized tournament names for the given sport, sorted by bet count descending."""
        counts: Dict[str, int] = {}
        for s, tournament, _, _, _, _, _, _ in self.matchbet_data:
            if s != sport:
                continue
            for label in tournament_filter_labels(tournament):
                counts[label] = counts.get(label, 0) + 1
        return sorted(counts.keys(), key=lambda t: counts[t], reverse=True)

    def _get_teams_for_sport(self, sport: str) -> List[str]:
        """Return team names for the given sport, sorted alphabetically."""
        teams: set = set()
        for s, _, matchup, bet, _, _, _, _ in self.matchbet_data:
            if s != sport:
                continue
            team = extract_team_from_bet(matchup, bet)
            if team:
                teams.add(team)
        return sorted(teams, key=str.lower)

    def _get_providers_for_sport(self, sport: str) -> List[str]:
        """Return provider names for the given sport, sorted alphabetically."""
        providers: set = set()
        for s, _, _, _, _, _, _, provider in self.matchbet_data:
            if s != sport:
                continue
            provider_name = str(provider or "").strip()
            if provider_name:
                providers.add(provider_name)
        return sorted(providers, key=str.lower)

    def _populate_tournament_combo(self, sport: str):
        """Repopulate the tournament combo for the given sport."""
        self.tournament_combo.blockSignals(True)
        self.tournament_combo.clear()
        self.tournament_combo.addItem("All Tournaments")
        for t in self._get_tournaments_for_sport(sport):
            self.tournament_combo.addItem(t)
        self.tournament_combo.setCurrentIndex(0)
        self.tournament_combo.blockSignals(False)

    def _populate_team_combo(self, sport: str):
        """Repopulate the team combo for the given sport."""
        self.team_combo.blockSignals(True)
        self.team_combo.clear()
        self.team_combo.addItem("All Teams")
        for t in self._get_teams_for_sport(sport):
            self.team_combo.addItem(t)
        self.team_combo.setCurrentIndex(0)
        self.team_combo.blockSignals(False)

    def _populate_provider_combo(self, sport: str):
        """Repopulate the provider combo for the given sport."""
        self.provider_combo.blockSignals(True)
        self.provider_combo.clear()
        self.provider_combo.addItem("All Providers")
        for provider in self._get_providers_for_sport(sport):
            self.provider_combo.addItem(provider)
        self.provider_combo.setCurrentIndex(0)
        self.provider_combo.blockSignals(False)

    def _apply_filters(self):
        """Apply all active filters (tournament + team) and update the table and comparison."""
        sport = self.sport_combo.currentText()
        tournament = self.tournament_combo.currentText()
        team = self.team_combo.currentText()
        provider = self.provider_combo.currentText()
        if not sport or sport not in self.data_cache:
            return

        all_tournaments = (tournament == "All Tournaments" or not tournament)
        all_teams = (team == "All Teams" or not team)
        all_providers = (provider == "All Providers" or not provider)

        if all_tournaments and all_teams and all_providers:
            # No filters — use full sport cache
            entry = self.data_cache[sport]
        else:
            # Filter matchbet_data then rebuild cache
            filtered: List[MatchBetTuple] = []
            for row in self.matchbet_data:
                if row[0] != sport:
                    continue
                # Tournament filter
                if not all_tournaments:
                    labels = tournament_filter_labels(row[1])
                    if tournament not in labels:
                        continue
                # Team filter — only include bets explicitly placed on the selected team
                if not all_teams:
                    bet_team = extract_team_from_bet(row[2], row[3])
                    if bet_team != team:
                        continue
                if not all_providers:
                    row_provider = str(row[7] or "").strip()
                    if row_provider != provider:
                        continue
                filtered.append(row)
            if not filtered:
                self.current_rows = []
                self.odds_index = {}
                self.fill_table([], self.bettype_combo.currentText())
                self.recompute_comparison_inline()
                return
            cache = process_bets_to_cache(filtered)
            entry = cache.get(sport)
            if entry is None:
                self.current_rows = []
                self.odds_index = {}
                self.fill_table([], self.bettype_combo.currentText())
                self.recompute_comparison_inline()
                return

        self.current_rows = entry.rows
        self.odds_index = entry.index
        self.fill_table(self.current_rows, self.bettype_combo.currentText())
        self.recompute_comparison_inline()

    def on_theme_toggled(self, checked: bool):
        self.dark_mode = checked
        theme_manager.apply_theme(QApplication.instance(), dark=checked)

    def open_settings_dialog(self):
        if self._busy:
            return
        previous_keys = self.result_settings.keys()
        dlg = SettingsDialog(self)
        dlg.exec()
        dlg.deleteLater()
        current_keys = self.result_settings.keys()
        if current_keys != previous_keys:
            self._result_reviews = []
            self.btn_review_results.setEnabled(False)
            self.lbl_tracking_summary.setText("API settings changed. Check results again.")
            if not current_keys:
                self.chk_auto_check.setChecked(False)
            if self.current_view == "pending_bets":
                self.refresh_pending_bets_table()

    def _update_nav_buttons(self, active):
        """Highlight only the active navigation button."""
        if active is not self.btn_statistics:
            self._statistics_timer.stop()
        for btn in self._nav_buttons:
            btn.setChecked(btn is active)

    def show_statistics_panel(self):
        """Switch to statistics panel view."""
        self.current_view = "statistics"
        self._update_nav_buttons(self.btn_statistics)
        self.table.hide()
        self.compare_card.hide()
        self.add_bet_panel.hide()
        self.pending_bets_panel.hide()
        self.statistics_panel.show()

        if getattr(self, "_statistics_panel_built", False):
            self._update_statistics_panel_content()
            return

        filters = self._get_statistics_filter_state()

        layout = self.statistics_panel.layout()
        if layout is None:
            layout = QVBoxLayout(self.statistics_panel)
            self.statistics_panel.setLayout(layout)

        self._clear_layout(layout)

        records = self.all_bets
        filtered_records, available_tournaments = self._filter_statistics_records(records, filters)
        snapshot = self._build_statistics_snapshot(filtered_records)
        self._statistics_snapshot = snapshot

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)

        content = QWidget()
        content_layout = QVBoxLayout(content)
        content_layout.setContentsMargins(8, 8, 8, 12)
        content_layout.setSpacing(14)
        scroll.setWidget(content)
        layout.addWidget(scroll, 1)

        header_row = QHBoxLayout()
        header_row.setSpacing(12)

        title_block = QVBoxLayout()
        title = QLabel("Statistics Dashboard")
        title.setStyleSheet("font-size: 22px; font-weight: 700;")
        subtitle = QLabel("Scan performance by sport, tournament, status, and market type.")
        subtitle.setWordWrap(True)
        subtitle.setStyleSheet("font-size: 12px; color: #8b90a0;")
        title_block.addWidget(title)
        title_block.addWidget(subtitle)
        header_row.addLayout(title_block, 1)

        self.btn_stats_refresh = QPushButton("Refresh Stats")
        self.btn_stats_refresh.setEnabled(not self._busy)
        self.btn_stats_refresh.clicked.connect(lambda checked=False: self.refresh_data(force=True, force_network=True))
        header_row.addWidget(self.btn_stats_refresh, 0, Qt.AlignmentFlag.AlignRight)
        content_layout.addLayout(header_row)

        filter_group = QGroupBox("Filters")
        filter_layout = QGridLayout(filter_group)
        filter_layout.setHorizontalSpacing(10)
        filter_layout.setVerticalSpacing(8)

        self.stats_sport_filter = QComboBox()
        self.stats_sport_filter.addItem("All Sports")
        sport_options = sorted({self._normalize_stats_sport(str(record[1] or "")) for record in records if str(record[1] or "").strip()}, key=str.lower)
        self.stats_sport_filter.addItems(sport_options)

        self.stats_scope_filter = QComboBox()
        self.stats_scope_filter.addItems(["All Bets", "Settled Bets", "Pending Bets"])

        self.stats_market_filter = QComboBox()
        self.stats_market_filter.addItems(["All Markets", "LIVE Only", "NOT LIVE Only"])

        self.stats_tournament_filter = QComboBox()
        self.stats_tournament_filter.addItem("All Tournaments")
        self.stats_tournament_filter.addItems(available_tournaments)

        self.stats_use_from_date = QCheckBox("Added since")
        self.stats_use_from_date.setChecked(bool(filters["from_date"]))
        self.stats_from_date_filter = QDateEdit()
        self.stats_from_date_filter.setCalendarPopup(True)
        self.stats_from_date_filter.setDisplayFormat("yyyy-MM-dd")
        self.stats_from_date_filter.setMinimumDate(QDate(1, 1, 1))
        self.stats_from_date_filter.setMaximumDate(QDate.currentDate())
        if filters["from_date"]:
            from_date = QDate.fromString(filters["from_date"], "yyyy-MM-dd")
            if from_date.isValid():
                self.stats_from_date_filter.setDate(from_date)
        else:
            self.stats_from_date_filter.setDate(self._get_statistics_default_from_date(records))
        self.stats_from_date_filter.setEnabled(self.stats_use_from_date.isChecked())

        self.stats_search_filter = QLineEdit()
        self.stats_search_filter.setPlaceholderText("Search sport, tournament, matchup, bet, or result")

        self.btn_stats_reset = QPushButton("Reset")
        self.btn_stats_reset.clicked.connect(self._reset_statistics_filters)

        sport_filter_index = self.stats_sport_filter.findText(filters["sport"])
        if sport_filter_index >= 0:
            self.stats_sport_filter.setCurrentIndex(sport_filter_index)

        scope_filter_index = self.stats_scope_filter.findText(filters["scope"])
        if scope_filter_index >= 0:
            self.stats_scope_filter.setCurrentIndex(scope_filter_index)

        market_filter_index = self.stats_market_filter.findText(filters["market"])
        if market_filter_index >= 0:
            self.stats_market_filter.setCurrentIndex(market_filter_index)

        tournament_filter_index = self.stats_tournament_filter.findText(filters["tournament"])
        if tournament_filter_index >= 0:
            self.stats_tournament_filter.setCurrentIndex(tournament_filter_index)

        self.stats_search_filter.setText(filters["search"])

        self.stats_sport_filter.currentTextChanged.connect(self._schedule_statistics_refresh)
        self.stats_scope_filter.currentTextChanged.connect(self._schedule_statistics_refresh)
        self.stats_market_filter.currentTextChanged.connect(self._schedule_statistics_refresh)
        self.stats_tournament_filter.currentTextChanged.connect(self._schedule_statistics_refresh)
        self.stats_from_date_filter.dateChanged.connect(self._schedule_statistics_refresh)
        self.stats_use_from_date.toggled.connect(self.stats_from_date_filter.setEnabled)
        self.stats_use_from_date.toggled.connect(self._schedule_statistics_refresh)
        self.stats_search_filter.textChanged.connect(self._schedule_statistics_refresh)

        filter_layout.addWidget(QLabel("Sport"), 0, 0)
        filter_layout.addWidget(self.stats_sport_filter, 0, 1)
        filter_layout.addWidget(QLabel("Scope"), 0, 2)
        filter_layout.addWidget(self.stats_scope_filter, 0, 3)
        filter_layout.addWidget(QLabel("Market"), 0, 4)
        filter_layout.addWidget(self.stats_market_filter, 0, 5)
        filter_layout.addWidget(QLabel("Tournament"), 1, 0)
        filter_layout.addWidget(self.stats_tournament_filter, 1, 1)
        filter_layout.addWidget(self.stats_use_from_date, 1, 2)
        filter_layout.addWidget(self.stats_from_date_filter, 1, 3)
        filter_layout.addWidget(self.stats_search_filter, 1, 4, 1, 2)
        filter_layout.addWidget(self.btn_stats_reset, 0, 6, 2, 1)
        for column in (1, 3, 5):
            filter_layout.setColumnStretch(column, 1)
        filter_layout.setColumnStretch(4, 2)
        content_layout.addWidget(filter_group)

        overall = snapshot["overall"]
        self.stats_card_grid = QGridLayout()
        self.stats_card_grid.setHorizontalSpacing(10)
        self.stats_card_grid.setVerticalSpacing(10)
        cards = [
            self._make_stat_card("Total Bets", str(overall["total_bets"]), "All records in the current filter set", "neutral"),
            self._make_stat_card("Settled / Pending", f'{overall["settled_bets"]} / {overall["pending_bets"]}', "Closed versus open bets", "neutral"),
            self._make_stat_card("Win Rate", self._format_percent(overall["win_rate"]), self._outcome_summary(overall), "positive"),
            self._make_stat_card("Profit", self._format_money(overall["profit"]), "Sum of settled profits", "positive" if overall["profit"] >= 0 else "negative"),
            self._make_stat_card("Average Odds", self._format_decimal(overall["avg_odds"]), "Mean odds across filtered bets", "neutral"),
            self._make_stat_card("LIVE / NOT LIVE", f'{overall["live_bets"]} / {overall["not_live_bets"]}', "Market split for the current view", "neutral"),
            self._make_stat_card("Settled ROI", self._format_percent(overall["roi"]),
                                 self._roi_subtitle(overall), self._roi_tone(overall["roi"])),
        ]
        # Keep ROI beside profit and fit the seven metrics into two rows.
        positions = [(0, 0, 4), (0, 4, 4), (0, 8, 4), (1, 0, 3), (1, 6, 3), (1, 9, 3), (1, 3, 3)]
        for card, (row, column, span) in zip(cards, positions):
            self.stats_card_grid.addWidget(card, row, column, 1, span)
        for column in range(12):
            self.stats_card_grid.setColumnStretch(column, 1)
        cards[6].setToolTip("Total recorded profit divided by total stake for wins and losses with positive stakes and known profits. Void stakes are excluded.")
        content_layout.addLayout(self.stats_card_grid)

        body_layout = QVBoxLayout()
        body_layout.setSpacing(12)

        left_group = QGroupBox("Sports and Tournaments")
        left_layout = QVBoxLayout(left_group)
        self.stats_tree = QTreeWidget()
        self.stats_tree.setAlternatingRowColors(True)
        self.stats_tree.setHeaderLabels(["Category", "Bets", "Settled", "Win Rate", "Profit"])
        tree_header = self.stats_tree.header()
        tree_header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        for column in (1, 2, 3, 4):
            tree_header.setSectionResizeMode(column, QHeaderView.ResizeMode.Fixed)
        self.stats_tree.setColumnWidth(1, 80)
        self.stats_tree.setColumnWidth(2, 80)
        self.stats_tree.setColumnWidth(3, 90)
        self.stats_tree.setColumnWidth(4, 95)
        self.stats_tree.setRootIsDecorated(True)
        self.stats_tree.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.stats_tree.itemSelectionChanged.connect(self._update_statistics_detail)

        sports = sorted(snapshot["sports"].items(), key=lambda item: item[1]["total"], reverse=True)
        for sport, sport_data in sports:
            sport_item = QTreeWidgetItem(self.stats_tree)
            sport_item.setText(0, sport)
            sport_item.setText(1, str(sport_data["total"]))
            sport_item.setText(2, str(sport_data["settled"]))
            sport_item.setText(3, self._format_percent(sport_data["win_rate"]))
            sport_item.setText(4, self._format_money(sport_data["profit"]))
            sport_item.setData(0, Qt.ItemDataRole.UserRole, ("sport", sport, ""))
            sport_item.setExpanded(True)
            for tournament, tournament_data in sorted(sport_data["tournaments"].items(), key=lambda item: item[1]["total"], reverse=True):
                tournament_item = QTreeWidgetItem(sport_item)
                tournament_item.setText(0, tournament)
                tournament_item.setText(1, str(tournament_data["total"]))
                tournament_item.setText(2, str(tournament_data["settled"]))
                tournament_item.setText(3, self._format_percent(tournament_data["win_rate"]))
                tournament_item.setText(4, self._format_money(tournament_data["profit"]))
                tournament_item.setData(0, Qt.ItemDataRole.UserRole, ("tournament", sport, tournament))

        if self.stats_tree.topLevelItemCount() > 0:
            self.stats_tree.setCurrentItem(self.stats_tree.topLevelItem(0))

        left_layout.addWidget(self.stats_tree)
        body_layout.addWidget(left_group)

        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setSpacing(12)

        detail_group = QGroupBox("Selection Details")
        detail_layout = QVBoxLayout(detail_group)
        self.stats_detail_label = QLabel()
        self.stats_detail_label.setWordWrap(True)
        self.stats_detail_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        detail_layout.addWidget(self.stats_detail_label)
        right_layout.addWidget(detail_group)

        insight_group = QGroupBox("Quick Insights")
        insight_layout = QVBoxLayout(insight_group)
        self.stats_insight_label = QLabel(self._build_statistics_insights(snapshot))
        self.stats_insight_label.setWordWrap(True)
        self.stats_insight_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        insight_layout.addWidget(self.stats_insight_label)
        right_layout.addWidget(insight_group)

        roadmap_group = QGroupBox("Ideas to Add Next")
        roadmap_layout = QVBoxLayout(roadmap_group)
        self.stats_roadmap_label = QLabel(
            "<ul>"
            "<li>Win-rate and profit trend charts over time.</li>"
            "<li>Streak tracking for current hot and cold runs.</li>"
            "<li>A search box that filters down to a single bet or matchup.</li>"
            "<li>Top and bottom performer chips for quick navigation.</li>"
            "<li>Export buttons for CSV or image snapshots of the dashboard.</li>"
            "</ul>"
        )
        self.stats_roadmap_label.setWordWrap(True)
        roadmap_layout.addWidget(self.stats_roadmap_label)
        right_layout.addWidget(roadmap_group)

        body_layout.addWidget(right_widget)
        content_layout.addLayout(body_layout, 1)

        self._statistics_panel_built = True
        self._update_statistics_detail()

    def _clear_layout(self, layout):
        while layout.count():
            item = layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()
            child_layout = item.layout()
            if child_layout is not None:
                self._clear_layout(child_layout)

    def _normalize_stats_sport(self, sport: str) -> str:
        sport_name = str(sport or "").strip()
        if not sport_name:
            return "Unknown"
        if sport_name == "CStwo":
            return "CS2"
        return sport_name

    def _get_statistics_filter_state(self) -> Dict[str, str]:
        return {
            "sport": self.stats_sport_filter.currentText() if hasattr(self, "stats_sport_filter") else "All Sports",
            "tournament": self.stats_tournament_filter.currentText() if hasattr(self, "stats_tournament_filter") else "All Tournaments",
            "scope": self.stats_scope_filter.currentText() if hasattr(self, "stats_scope_filter") else "All Bets",
            "market": self.stats_market_filter.currentText() if hasattr(self, "stats_market_filter") else "All Markets",
            "from_date": self.stats_from_date_filter.date().toString("yyyy-MM-dd")
            if hasattr(self, "stats_use_from_date") and self.stats_use_from_date.isChecked() else "",
            "search": self.stats_search_filter.text().strip() if hasattr(self, "stats_search_filter") else "",
        }

    def _get_statistics_default_from_date(self, records: List[Tuple]) -> QDate:
        dates = []
        for record in records:
            if len(record) < 12:
                continue
            parsed = self._parse_statistics_datetime(record[10])
            if parsed is not None:
                dates.append(parsed.date())
        if dates:
            oldest = min(dates)
            return QDate(oldest.year, oldest.month, oldest.day)
        return QDate.currentDate()

    def _parse_statistics_datetime(self, value) -> Optional[datetime]:
        if not value:
            return None
        try:
            text = str(value).replace("Z", "+00:00")
            return datetime.fromisoformat(text)
        except Exception:
            return None

    def _update_statistics_panel_content(self):
        if not hasattr(self, "stats_tree"):
            self.show_statistics_panel()
            return

        records = self.all_bets
        if not self.stats_use_from_date.isChecked():
            self.stats_from_date_filter.blockSignals(True)
            self.stats_from_date_filter.setDate(self._get_statistics_default_from_date(records))
            self.stats_from_date_filter.blockSignals(False)
        current_sport = self.stats_sport_filter.currentText()
        self.stats_sport_filter.blockSignals(True)
        self.stats_sport_filter.clear()
        self.stats_sport_filter.addItem("All Sports")
        self.stats_sport_filter.addItems(sorted({self._normalize_stats_sport(row[1]) for row in records if row[1]}, key=str.lower))
        if self.stats_sport_filter.findText(current_sport) >= 0:
            self.stats_sport_filter.setCurrentText(current_sport)
        self.stats_sport_filter.blockSignals(False)
        filters = self._get_statistics_filter_state()
        filtered_records, available_tournaments = self._filter_statistics_records(records, filters)
        if filters["tournament"] != "All Tournaments" and filters["tournament"] not in available_tournaments:
            filters["tournament"] = "All Tournaments"
            filtered_records, available_tournaments = self._filter_statistics_records(records, filters)
        snapshot = self._build_statistics_snapshot(filtered_records)
        self._statistics_snapshot = snapshot
        self.stats_tournament_filter.blockSignals(True)
        current_tournament = self.stats_tournament_filter.currentText()
        self.stats_tournament_filter.clear()
        self.stats_tournament_filter.addItem("All Tournaments")
        self.stats_tournament_filter.addItems(available_tournaments)
        if current_tournament and self.stats_tournament_filter.findText(current_tournament) >= 0:
            self.stats_tournament_filter.setCurrentText(current_tournament)
        else:
            self.stats_tournament_filter.setCurrentIndex(0)
        self.stats_tournament_filter.blockSignals(False)

        self._populate_statistics_tree(snapshot)

        overall = snapshot["overall"]
        card_values = [
            (str(overall["total_bets"]), "All records in the current filter set"),
            (f'{overall["settled_bets"]} / {overall["pending_bets"]}', "Closed versus open bets"),
            (self._format_percent(overall["win_rate"]), self._outcome_summary(overall)),
            (self._format_money(overall["profit"]), "Sum of settled profits"),
            (self._format_decimal(overall["avg_odds"]), "Mean odds across filtered bets"),
            (f'{overall["live_bets"]} / {overall["not_live_bets"]}', "Market split for the current view"),
            (self._format_percent(overall["roi"]), self._roi_subtitle(overall)),
        ]
        for index, (value, subtitle) in enumerate(card_values):
            card = self.stats_card_grid.itemAt(index).widget()
            card.findChild(QLabel, "StatValue").setText(value)
            card.findChild(QLabel, "StatSubtitle").setText(subtitle)
            if index in (3, 6):
                metric = overall["profit"] if index == 3 else overall["roi"]
                color = QApplication.instance().property(self._roi_tone(metric) + "Color")
                if isinstance(color, QColor):
                    card.setStyleSheet(f"QFrame#StatCard {{ background-color: rgba(255,255,255,0.03); border: 1px solid {color.name()}; border-radius: 14px; }}")
                    card.findChild(QLabel, "StatTitle").setStyleSheet(f"font-size: 11px; font-weight: 700; color: {color.name()};")
        if hasattr(self, "stats_detail_label"):
            self.stats_detail_label.setText("Select a sport or tournament to inspect the filtered data.")
        if hasattr(self, "stats_insight_label"):
            self.stats_insight_label.setText(self._build_statistics_insights(snapshot))

        self.stats_tree.setEnabled(True)
        if self.stats_tree.topLevelItemCount() > 0:
            self.stats_tree.setCurrentItem(self.stats_tree.topLevelItem(0))
        self._update_statistics_detail()

    def _populate_statistics_tree(self, snapshot: Dict[str, dict]):
        self.stats_tree.blockSignals(True)
        self.stats_tree.clear()

        sports = sorted(snapshot["sports"].items(), key=lambda item: item[1]["total"], reverse=True)
        for sport, sport_data in sports:
            sport_item = QTreeWidgetItem(self.stats_tree)
            sport_item.setText(0, sport)
            sport_item.setText(1, str(sport_data["total"]))
            sport_item.setText(2, str(sport_data["settled"]))
            sport_item.setText(3, self._format_percent(sport_data["win_rate"]))
            sport_item.setText(4, self._format_money(sport_data["profit"]))
            sport_item.setData(0, Qt.ItemDataRole.UserRole, ("sport", sport, ""))
            sport_item.setExpanded(True)
            for tournament, tournament_data in sorted(sport_data["tournaments"].items(), key=lambda item: item[1]["total"], reverse=True):
                tournament_item = QTreeWidgetItem(sport_item)
                tournament_item.setText(0, tournament)
                tournament_item.setText(1, str(tournament_data["total"]))
                tournament_item.setText(2, str(tournament_data["settled"]))
                tournament_item.setText(3, self._format_percent(tournament_data["win_rate"]))
                tournament_item.setText(4, self._format_money(tournament_data["profit"]))
                tournament_item.setData(0, Qt.ItemDataRole.UserRole, ("tournament", sport, tournament))

        if self.stats_tree.topLevelItemCount() > 0:
            self.stats_tree.setCurrentItem(self.stats_tree.topLevelItem(0))
        self.stats_tree.blockSignals(False)

    def _filter_statistics_records(self, records: List[Tuple], filters: Dict[str, str]) -> Tuple[List[dict], List[str]]:
        # Normalize and parse once per published snapshot, rather than per keystroke.
        if getattr(self, "_statistics_source", None) is not records:
            prepared = []
            for record in records:
                if len(record) < 12:
                    continue
                _, sport, tournament, matchup, bet, live_status, odds, amount, result, profit, created, _ = record
                result = str(result or "").strip()
                parsed_date = self._parse_statistics_datetime(created)
                parsed = {
                    "id": record[0], "sport": self._normalize_stats_sport(sport),
                    "tournament": normalize_tournament_name(str(tournament or "")) or "Unspecified",
                    "matchup": str(matchup or ""), "bet": str(bet or ""),
                    "live_status": str(live_status or "").strip(), "odds": optional_number(odds, 1),
                    "bet_amount": optional_number(amount, 0), "result": result, "profit": optional_number(profit),
                    "date_created": str(created or ""), "parsed_date": parsed_date,
                    "is_live": str(live_status or "").strip().upper() == "LIVE",
                    "is_settled": result.lower() in ("win", "lose", "void"), "is_win": result.lower() == "win", "is_loss": result.lower() == "lose",
                    "is_void": result.lower() == "void",
                    "_date": parsed_date.date() if parsed_date else None,
                }
                parsed["_search"] = " ".join(parsed[key] for key in ("sport", "tournament", "matchup", "bet", "live_status", "result")).lower()
                prepared.append(parsed)
            self._statistics_source = records
            self._prepared_statistics_records = prepared
        from_date = QDate.fromString(filters.get("from_date", ""), "yyyy-MM-dd")
        minimum_date = from_date.toPyDate() if from_date.isValid() else None
        search = filters["search"].lower()
        filtered, tournaments = [], set()
        for record in self._prepared_statistics_records:
            if filters["sport"] != "All Sports" and record["sport"] != filters["sport"]:
                continue
            if filters["scope"] == "Settled Bets" and not record["is_settled"]:
                continue
            if filters["scope"] == "Pending Bets" and record["is_settled"]:
                continue
            if filters["market"] == "LIVE Only" and not record["is_live"]:
                continue
            if filters["market"] == "NOT LIVE Only" and record["is_live"]:
                continue
            if minimum_date and (record["_date"] is None or record["_date"] < minimum_date):
                continue
            tournaments.add(record["tournament"])
            if filters["tournament"] != "All Tournaments" and record["tournament"] != filters["tournament"]:
                continue
            if search and search not in record["_search"]:
                continue
            filtered.append(record)
        return filtered, sorted(tournaments, key=str.lower)

    def _build_statistics_snapshot(self, records: List[dict]) -> Dict[str, dict]:
        snapshot: Dict[str, dict] = {
            "records": records,
            "sports": {},
            "overall": {
                "total_bets": 0,
                "settled_bets": 0,
                "pending_bets": 0,
                "wins": 0,
                "losses": 0,
                "voids": 0,
                "profit": 0.0,
                "roi_profit": 0.0, "roi_stake": 0.0, "roi_count": 0,
                "odds_sum": 0.0, "odds_count": 0,
                "live_bets": 0,
                "not_live_bets": 0,
                "live_settled": 0,
                "live_wins": 0,
                "not_live_settled": 0,
                "not_live_wins": 0,
            },
        }

        overall = snapshot["overall"]
        for record in records:
            sport = record["sport"]
            tournament = record["tournament"]
            sport_bucket = snapshot["sports"].setdefault(
                sport,
                {
                    "total": 0,
                    "settled": 0,
                    "pending": 0,
                    "wins": 0,
                    "losses": 0,
                    "voids": 0,
                    "profit": 0.0,
                    "roi_profit": 0.0, "roi_stake": 0.0, "roi_count": 0,
                    "odds_sum": 0.0, "odds_count": 0,
                    "live_total": 0,
                    "live_settled": 0,
                    "live_wins": 0,
                    "not_live_total": 0,
                    "not_live_settled": 0,
                    "not_live_wins": 0,
                    "tournaments": {},
                },
            )

            tournament_bucket = sport_bucket["tournaments"].setdefault(
                tournament,
                {
                    "total": 0,
                    "settled": 0,
                    "pending": 0,
                    "wins": 0,
                    "losses": 0,
                    "voids": 0,
                    "profit": 0.0,
                    "roi_profit": 0.0, "roi_stake": 0.0, "roi_count": 0,
                    "odds_sum": 0.0, "odds_count": 0,
                    "live_total": 0,
                    "live_settled": 0,
                    "live_wins": 0,
                    "not_live_total": 0,
                    "not_live_settled": 0,
                    "not_live_wins": 0,
                },
            )

            for bucket in (overall, sport_bucket, tournament_bucket):
                if record["odds"] is not None:
                    bucket["odds_sum"] += record["odds"]
                    bucket["odds_count"] += 1
                if record["is_settled"] and not record["is_void"] and record["profit"] is not None:
                    bucket["profit"] += record["profit"]
                    if record["bet_amount"] is not None and record["bet_amount"] > 0:
                        bucket["roi_profit"] += record["profit"]
                        bucket["roi_stake"] += record["bet_amount"]
                        bucket["roi_count"] += 1

            for bucket in (sport_bucket, tournament_bucket):
                bucket["total"] += 1
                if record["is_settled"]:
                    bucket["settled"] += 1
                    if record["is_win"]:
                        bucket["wins"] += 1
                    elif record["is_loss"]:
                        bucket["losses"] += 1
                    elif record["is_void"]:
                        bucket["voids"] += 1
                else:
                    bucket["pending"] += 1
                if record["is_live"]:
                    bucket["live_total"] += 1
                    if record["is_win"] or record["is_loss"]:
                        bucket["live_settled"] += 1
                        if record["is_win"]:
                            bucket["live_wins"] += 1
                else:
                    bucket["not_live_total"] += 1
                    if record["is_win"] or record["is_loss"]:
                        bucket["not_live_settled"] += 1
                        if record["is_win"]:
                            bucket["not_live_wins"] += 1

            overall["total_bets"] += 1
            if record["is_live"]:
                overall["live_bets"] += 1
            else:
                overall["not_live_bets"] += 1

            if record["is_settled"]:
                overall["settled_bets"] += 1
                if record["is_win"]:
                    overall["wins"] += 1
                elif record["is_loss"]:
                    overall["losses"] += 1
                elif record["is_void"]:
                    overall["voids"] += 1
                if record["is_live"] and not record["is_void"]:
                    overall["live_settled"] += 1
                    if record["is_win"]:
                        overall["live_wins"] += 1
                elif not record["is_void"]:
                    overall["not_live_settled"] += 1
                    if record["is_win"]:
                        overall["not_live_wins"] += 1
            else:
                overall["pending_bets"] += 1

        def finalize_metrics(bucket):
            bucket["avg_odds"] = bucket["odds_sum"] / bucket["odds_count"] if bucket["odds_count"] else None
            bucket["roi"] = bucket["roi_profit"] / bucket["roi_stake"] if bucket["roi_stake"] else None
            decided = bucket["wins"] + bucket["losses"]
            bucket["win_rate"] = None
            if decided:
                bucket["win_rate"] = bucket["wins"] / decided

        finalize_metrics(overall)
        overall["live_win_rate"] = overall["live_wins"] / overall["live_settled"] if overall["live_settled"] > 0 else None
        overall["not_live_win_rate"] = overall["not_live_wins"] / overall["not_live_settled"] if overall["not_live_settled"] > 0 else None

        for sport_data in snapshot["sports"].values():
            finalize_metrics(sport_data)
            for tournament_data in sport_data["tournaments"].values():
                finalize_metrics(tournament_data)

        snapshot["top_sports_by_volume"] = sorted(snapshot["sports"].items(), key=lambda item: item[1]["total"], reverse=True)
        snapshot["top_tournaments_by_volume"] = self._flatten_tournaments(snapshot, sort_key="total")
        snapshot["top_tournaments_by_profit"] = self._flatten_tournaments(snapshot, sort_key="profit")
        snapshot["top_tournaments_by_win_rate"] = [
            item for item in self._flatten_tournaments(snapshot, sort_key="win_rate", reverse=True)
            if item[2]["wins"] + item[2]["losses"] > 0
        ]
        return snapshot

    def _flatten_tournaments(self, snapshot: Dict[str, dict], sort_key: str = "total", reverse: bool = True):
        items = []
        for sport, sport_data in snapshot["sports"].items():
            for tournament, tournament_data in sport_data["tournaments"].items():
                items.append((sport, tournament, tournament_data))
        return sorted(items, key=lambda item: item[2][sort_key] if item[2][sort_key] is not None else float("-inf"), reverse=reverse)

    def _roi_subtitle(self, overall):
        return f'{overall["roi_count"]} of {overall["wins"] + overall["losses"]} wins/losses with stake and profit'

    def _outcome_summary(self, bucket):
        return f'{bucket["wins"]} wins, {bucket["losses"]} losses, {bucket["voids"]} void'

    def _roi_tone(self, value):
        if value is None or value == 0:
            return "neutral"
        return "positive" if value > 0 else "negative"

    def _format_percent(self, value: Optional[float]) -> str:
        return "N/A" if value is None else f"{value * 100:.1f}%"

    def _format_decimal(self, value: Optional[float]) -> str:
        return "N/A" if value is None else f"{value:.2f}"

    def _format_money(self, value: float) -> str:
        sign = "+" if value >= 0 else ""
        return f"{sign}{value:.2f}"

    def _make_stat_card(self, title: str, value: str, subtitle: str, tone: str = "neutral") -> QWidget:
        app = QApplication.instance()
        positive_color = app.property("positiveColor") if app else None
        negative_color = app.property("negativeColor") if app else None
        neutral_color = app.property("neutralColor") if app else None
        if not isinstance(positive_color, QColor):
            positive_color = QColor("#16a34a")
        if not isinstance(negative_color, QColor):
            negative_color = QColor("#dc2626")
        if not isinstance(neutral_color, QColor):
            neutral_color = QColor("#6b7280")

        tone_color = neutral_color
        if tone == "positive":
            tone_color = positive_color
        elif tone == "negative":
            tone_color = negative_color

        card = QFrame()
        card.setObjectName("StatCard")
        card.setStyleSheet(
            "QFrame#StatCard {"
            " background-color: rgba(255, 255, 255, 0.03);"
            f" border: 1px solid {tone_color.name()};"
            " border-radius: 14px;"
            " }"
        )
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(14, 12, 14, 12)
        card_layout.setSpacing(4)

        title_label = QLabel(title)
        title_label.setObjectName("StatTitle")
        title_label.setStyleSheet(f"font-size: 11px; font-weight: 700; color: {tone_color.name()};")
        value_label = QLabel(value)
        value_label.setObjectName("StatValue")
        value_label.setStyleSheet("font-size: 20px; font-weight: 800;")
        subtitle_label = QLabel(subtitle)
        subtitle_label.setObjectName("StatSubtitle")
        subtitle_label.setWordWrap(True)
        subtitle_label.setStyleSheet("font-size: 11px; color: #8b90a0;")

        card_layout.addWidget(title_label)
        card_layout.addWidget(value_label)
        card_layout.addWidget(subtitle_label)
        return card

    def _build_statistics_insights(self, snapshot: Dict[str, dict]) -> str:
        overall = snapshot["overall"]
        lines = ["<b>Current snapshot</b><br>"]
        lines.append(f'Total records: {overall["total_bets"]}<br>')
        lines.append(f'Settled bets: {overall["settled_bets"]}<br>')
        lines.append(f'Pending bets: {overall["pending_bets"]}<br>')
        lines.append(f'Win rate: {self._format_percent(overall["win_rate"])}<br>')
        lines.append(f'Profit: {self._format_money(overall["profit"])}<br><br>')

        top_sport = snapshot["top_sports_by_volume"][0] if snapshot["top_sports_by_volume"] else None
        if top_sport is not None:
            lines.append(f'<b>Most active sport:</b> {escape(top_sport[0])} ({top_sport[1]["total"]} bets)<br>')

        best_profit_tourney = snapshot["top_tournaments_by_profit"][0] if snapshot["top_tournaments_by_profit"] else None
        if best_profit_tourney is not None:
            lines.append(
                f'<b>Best tournament by profit:</b> {escape(best_profit_tourney[1])} / {escape(best_profit_tourney[0])} '
                f'({self._format_money(best_profit_tourney[2]["profit"])})<br>'
            )

        best_wr_tourney = next((item for item in snapshot["top_tournaments_by_win_rate"] if item[2]["wins"] + item[2]["losses"] >= 3), None)
        if best_wr_tourney is not None:
            lines.append(
                f'<b>Best tournament by win rate:</b> {escape(best_wr_tourney[1])} / {escape(best_wr_tourney[0])} '
                f'({self._format_percent(best_wr_tourney[2]["win_rate"])})<br>'
            )

        live_wr = snapshot["overall"].get("live_win_rate")
        not_live_wr = snapshot["overall"].get("not_live_win_rate")
        lines.append(f'<br><b>LIVE win rate:</b> {self._format_percent(live_wr)}<br>')
        lines.append(f'<b>NOT LIVE win rate:</b> {self._format_percent(not_live_wr)}<br>')
        return "".join(lines)

    def _update_statistics_detail(self):
        tree = getattr(self, "stats_tree", None)
        detail_label = getattr(self, "stats_detail_label", None)
        if tree is None or detail_label is None:
            return

        current = tree.currentItem()
        snapshot = getattr(self, "_statistics_snapshot", {})
        if not current or not snapshot:
            detail_label.setText("Select a sport or tournament to inspect the filtered data.")
            return

        payload = current.data(0, Qt.ItemDataRole.UserRole)
        if not payload:
            detail_label.setText("Select a sport or tournament to inspect the filtered data.")
            return

        kind, sport, tournament = payload
        if kind == "sport":
            bucket = snapshot["sports"].get(sport)
            if bucket is None:
                return
            title = f"<b>{escape(sport)}</b>"
            subtitle = f'{bucket["total"]} bets, {bucket["settled"]} settled, {bucket["pending"]} pending'
            top_tournaments = sorted(bucket["tournaments"].items(), key=lambda item: item[1]["total"], reverse=True)[:3]
            extra_lines = "".join(
                f'<li>{escape(name)}: {data["total"]} bets, {self._format_percent(data["win_rate"])} win rate, {self._format_money(data["profit"])} profit</li>'
                for name, data in top_tournaments
            )
            detail_header = "Top related tournaments"
        else:
            bucket = snapshot["sports"].get(sport, {}).get("tournaments", {}).get(tournament)
            if bucket is None:
                return
            title = f"<b>{escape(tournament)}</b><br><span style='font-size: 12px;'>in {escape(sport)}</span>"
            subtitle = f'{bucket["total"]} bets, {bucket["settled"]} settled, {bucket["pending"]} pending'
            extra_lines = "".join([
                f'<li>LIVE split: {bucket["live_total"]} total, {bucket["live_settled"]} decided, '
                f'{self._format_percent(bucket["live_wins"] / bucket["live_settled"] if bucket["live_settled"] else None)} win rate</li>',
                f'<li>NOT LIVE split: {bucket["not_live_total"]} total, {bucket["not_live_settled"]} decided, '
                f'{self._format_percent(bucket["not_live_wins"] / bucket["not_live_settled"] if bucket["not_live_settled"] else None)} win rate</li>'
            ])
            detail_header = "Market split"

        detail_html = [
            title,
            f'<br><b>Summary:</b> {subtitle}<br>',
            f'<b>Win rate:</b> {self._format_percent(bucket["win_rate"])}<br>',
            f'{self._outcome_summary(bucket)}<br>',
            f'<b>Profit:</b> {self._format_money(bucket["profit"])}<br>',
            f'<b>Settled ROI:</b> {self._format_percent(bucket["roi"])} ({bucket["roi_count"]} of {bucket["wins"] + bucket["losses"]} wins/losses)<br>',
            f'<b>Average odds:</b> {self._format_decimal(bucket["avg_odds"])}<br>',
            f'<b>LIVE / NOT LIVE:</b> {bucket["live_total"]} / {bucket["not_live_total"]}<br><br>',
            f'<b>{detail_header}:</b><ul>',
            extra_lines,
            '</ul>'
        ]
        detail_label.setText("".join(detail_html))

    def _schedule_statistics_refresh(self, *args):
        if self.current_view == "statistics":
            self._statistics_timer.start()

    def _reset_statistics_filters(self):
        for widget, value in (
            (getattr(self, "stats_sport_filter", None), "All Sports"),
            (getattr(self, "stats_scope_filter", None), "All Bets"),
            (getattr(self, "stats_market_filter", None), "All Markets"),
            (getattr(self, "stats_tournament_filter", None), "All Tournaments"),
        ):
            if widget is not None:
                widget.blockSignals(True)
                widget.setCurrentText(value)
                widget.blockSignals(False)
        if hasattr(self, "stats_from_date_filter"):
            self.stats_use_from_date.blockSignals(True)
            self.stats_use_from_date.setChecked(False)
            self.stats_use_from_date.blockSignals(False)
            self.stats_from_date_filter.setEnabled(False)
            self.stats_from_date_filter.blockSignals(True)
            self.stats_from_date_filter.setDate(self._get_statistics_default_from_date(self.all_bets))
            self.stats_from_date_filter.blockSignals(False)
        if hasattr(self, "stats_search_filter"):
            self.stats_search_filter.blockSignals(True)
            self.stats_search_filter.clear()
            self.stats_search_filter.blockSignals(False)
        if getattr(self, "_statistics_panel_built", False):
            self._update_statistics_panel_content()
        else:
            self.show_statistics_panel()

    def show_data_table_panel(self):
        """Switch to data table view"""
        self.current_view = "table"
        self._update_nav_buttons(self.btn_data_table)
        self.statistics_panel.hide()
        self.add_bet_panel.hide()
        self.pending_bets_panel.hide()
        self.table.show()
        self.compare_card.show()

    # ------------------------------------------------------------------
    # Add Bet Panel
    # ------------------------------------------------------------------
    def _build_add_bet_panel(self, parent_layout):
        """Create the Add Bet / Settle Bet form panel."""
        self.add_bet_panel = QWidget()
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        inner = QWidget()
        form_layout = QVBoxLayout(inner)
        form_layout.setContentsMargins(20, 20, 20, 20)
        form_layout.setSpacing(10)

        self.add_bet_title = QLabel("Add New Bet")
        self.add_bet_title.setStyleSheet("font-size: 18px; font-weight: bold;")
        form_layout.addWidget(self.add_bet_title)

        form = QFormLayout()
        form.setSpacing(8)

        # Sport
        self.form_sport = QComboBox()
        self.form_sport.setEditable(True)
        form.addRow("Sport:", self.form_sport)

        # Tournament
        self.form_tournament = QComboBox()
        self.form_tournament.setEditable(True)
        form.addRow("Tournament:", self.form_tournament)

        # Provider
        self.form_provider = QComboBox()
        self.form_provider.setEditable(True)
        form.addRow("Provider:", self.form_provider)

        # Matchup
        matchup_layout = QHBoxLayout()
        self.form_matchup_team_a = QComboBox()
        self.form_matchup_team_a.setEditable(True)
        self.form_matchup_team_b = QComboBox()
        self.form_matchup_team_b.setEditable(True)
        matchup_layout.addWidget(self.form_matchup_team_a, 1)
        # Center "vs" text
        lbl_vs = QLabel("vs")
        lbl_vs.setAlignment(Qt.AlignmentFlag.AlignCenter)
        matchup_layout.addWidget(lbl_vs)
        matchup_layout.addWidget(self.form_matchup_team_b, 1)
        form.addRow("Matchup:", matchup_layout)

        lookup_row = QHBoxLayout()
        self.form_fixture_date = QDateEdit(QDate.currentDate())
        self.form_fixture_date.setCalendarPopup(True)
        self.form_fixture_date.setDisplayFormat("dd.MM.yyyy")
        self.form_fixture_query = QLineEdit()
        self.form_fixture_query.setPlaceholderText("Team or tournament (optional)")
        self.btn_search_fixture = QPushButton("Search API matches")
        self.btn_search_fixture.clicked.connect(self._search_fixture)
        lookup_row.addWidget(self.form_fixture_date)
        lookup_row.addWidget(self.form_fixture_query, 1)
        lookup_row.addWidget(self.btn_search_fixture)
        self.form_fixture_date.setToolTip("Search by the match date in your computer's local time zone.")
        form.addRow("Find match (local):", lookup_row)

        link_row = QHBoxLayout()
        self.lbl_fixture_link = QLabel("Manual entry — no match linked")
        self.lbl_fixture_link.setWordWrap(True)
        self.lbl_fixture_link.setTextFormat(Qt.TextFormat.PlainText)
        self.btn_unlink_fixture = QPushButton("Unlink match")
        self.btn_unlink_fixture.clicked.connect(self._unlink_fixture)
        link_row.addWidget(self.lbl_fixture_link, 1)
        link_row.addWidget(self.btn_unlink_fixture)
        form.addRow("Result tracking:", link_row)

        market_row = QHBoxLayout()
        self.form_market_type = QComboBox()
        self.form_market_type.addItem("Custom / manual", None)
        self.form_market_period = QComboBox()
        for number in range(1, 6):
            self.form_market_period.addItem(f"Map {number}", number)
        self.form_market_line = QComboBox()
        self.form_market_line.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.form_market_line.setToolTip("Map handicap for the selected team across the entire series.")
        self.form_market_side = QComboBox()
        market_row.addWidget(self.form_market_type, 1)
        market_row.addWidget(self.form_market_period)
        market_row.addWidget(self.form_market_line)
        market_row.addWidget(self.form_market_side, 1)
        form.addRow("Tracked market:", market_row)

        # Bet
        self.form_bet = QLineEdit()
        self.form_bet.setPlaceholderText("e.g. Match: Team A or a custom selection")
        form.addRow("Bet:", self.form_bet)
        self.form_market_type.currentIndexChanged.connect(self._on_tracked_market_changed)
        self.form_market_period.currentIndexChanged.connect(self._sync_tracked_description)
        self.form_market_line.currentTextChanged.connect(self._sync_tracked_description)
        self.form_market_side.currentIndexChanged.connect(self._sync_tracked_description)
        self._render_fixture_link()
        winner_row = QHBoxLayout()
        self.btn_pick_team_a = QPushButton("Team A wins")
        self.btn_pick_team_b = QPushButton("Team B wins")
        winner_row.addWidget(self.btn_pick_team_a)
        winner_row.addWidget(self.btn_pick_team_b)
        form.addRow("Match winner:", winner_row)
        self.btn_pick_team_a.clicked.connect(lambda: self._set_match_winner("a"))
        self.btn_pick_team_b.clicked.connect(lambda: self._set_match_winner("b"))
        self.form_bet.textChanged.connect(self._clear_match_winner)
        self.form_matchup_team_a.currentTextChanged.connect(self._sync_match_winner)
        self.form_matchup_team_b.currentTextChanged.connect(self._sync_match_winner)
        self._sync_match_winner()

        for combo, placeholder in (
            (self.form_sport, "Search or enter a sport"),
            (self.form_tournament, "Search or enter a tournament"),
            (self.form_provider, "Search or enter a bookmaker"),
            (self.form_matchup_team_a, "Team A or single matchup"),
            (self.form_matchup_team_b, "Team B (if applicable)"),
        ):
            combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
            combo.lineEdit().setPlaceholderText(placeholder)
            completer = QCompleter(combo.model(), combo)
            completer.setCompletionMode(QCompleter.CompletionMode.PopupCompletion)
            completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
            completer.setFilterMode(Qt.MatchFlag.MatchContains)
            combo.setCompleter(completer)

        # Live Status
        self.form_live_status = QComboBox()
        self.form_live_status.addItems(["LIVE", "NOT LIVE"])
        form.addRow("Live Status:", self.form_live_status)

        # Odds
        self.form_odds = QLineEdit()
        self.form_odds.setPlaceholderText("e.g. 1.75")
        form.addRow("Odds:", self.form_odds)

        # Bet Amount
        self.form_bet_amount = QLineEdit()
        self.form_bet_amount.setPlaceholderText("e.g. 10.00")
        form.addRow("Bet Amount:", self.form_bet_amount)

        # Result
        self.form_result = QComboBox()
        self.form_result.addItems(["(Pending)", "Win", "Lose", "Void"])
        form.addRow("Result:", self.form_result)

        # Profit (auto-calculated)
        self.form_profit = QLineEdit()
        self.form_profit.setPlaceholderText("Auto-calculated from odds & amount")
        self.form_profit.setReadOnly(True)
        form.addRow("Profit:", self.form_profit)

        self.lbl_settlement_source = QLabel()
        self.lbl_settlement_source.setTextFormat(Qt.TextFormat.PlainText)
        self.lbl_settlement_source.setWordWrap(True)
        self._bet_form_layout = form
        form.addRow("Settlement source:", self.lbl_settlement_source)
        self.form_settlement_note = QLineEdit()
        self.form_settlement_note.setPlaceholderText("Optional settlement note")
        form.addRow("Settlement note:", self.form_settlement_note)
        self.form_result.currentTextChanged.connect(self._render_settlement_details)

        form_layout.addLayout(form)

        # Buttons
        btn_row = QHBoxLayout()
        self.btn_save_bet = QPushButton("Save Bet")
        self.btn_save_bet.clicked.connect(self.save_bet)
        btn_row.addWidget(self.btn_save_bet)

        btn_clear = QPushButton("Clear Form")
        btn_clear.clicked.connect(self.clear_bet_form)
        btn_row.addWidget(btn_clear)

        btn_cancel = QPushButton("Cancel")
        
        def on_add_bet_cancel():
            if self.editing_bet_id:
                self._reset_form_to_add_mode()
                self.show_pending_bets_panel()
            else:
                self.show_data_table_panel()

        btn_cancel.clicked.connect(on_add_bet_cancel)
        btn_row.addWidget(btn_cancel)

        form_layout.addLayout(btn_row)
        form_layout.addStretch(1)

        scroll.setWidget(inner)
        panel_layout = QVBoxLayout(self.add_bet_panel)
        panel_layout.setContentsMargins(0, 0, 0, 0)
        panel_layout.addWidget(scroll)
        parent_layout.addWidget(self.add_bet_panel, 1)
        self.add_bet_panel.hide()

        # Connect signals for auto-profit calculation
        self.form_result.currentTextChanged.connect(self._auto_calc_profit)
        self.form_odds.textChanged.connect(self._auto_calc_profit)
        self.form_bet_amount.textChanged.connect(self._auto_calc_profit)

        # Connect signal for sport change to update tournament/team dropdowns
        self.form_sport.currentTextChanged.connect(self._on_form_sport_changed)
        self._render_settlement_details()

    def _replace_form_choices(self, combo, names):
        current = combo.currentText()
        was_blocked = combo.blockSignals(True)
        combo.clear()
        combo.addItems(sorted(names.values(), key=str.casefold))
        combo.setCurrentIndex(-1)
        combo.setEditText(current)
        combo.blockSignals(was_blocked)

    def _build_bet_form_catalog(self):
        sports = []
        providers = []
        grouped = {}
        for row in self.all_bets:
            _, sport, tournament, matchup, _, _, _, _, _, _, _, provider = row
            sports.append(sport)
            providers.append(provider)
            names = grouped.setdefault(sport_name_key(sport), {"tournaments": [], "teams": []})
            names["tournaments"].append(tournament)
            names["teams"].extend(split_matchup(matchup))
        self._form_sport_names = preferred_bet_names(sports, sport_name_key)
        self._form_provider_names = preferred_bet_names(providers)
        self._form_names_by_sport = {
            key: {field: preferred_bet_names(values) for field, values in names.items()}
            for key, names in grouped.items()
        }

    def _populate_bet_form_names(self):
        self._replace_form_choices(self.form_sport, self._form_sport_names)
        self._replace_form_choices(self.form_provider, self._form_provider_names)
        self._on_form_sport_changed(self.form_sport.currentText())

    def _on_form_sport_changed(self, sport: str):
        """Use raw saved tournament names and both participants within this sport."""
        names = self._form_names_by_sport.get(sport_name_key(sport), {})
        self._replace_form_choices(self.form_tournament, names.get("tournaments", {}))
        self._replace_form_choices(self.form_matchup_team_a, names.get("teams", {}))
        self._replace_form_choices(self.form_matchup_team_b, names.get("teams", {}))
        self._sync_match_winner()

    def _render_fixture_link(self):
        fixture = self._linked_fixture
        linked = fixture is not None
        self.btn_unlink_fixture.setEnabled(linked)
        self.form_market_type.setEnabled(linked)
        for control in (self.form_sport, self.form_tournament, self.form_matchup_team_a, self.form_matchup_team_b):
            control.setEnabled(not linked)
        if linked:
            description = f"Linked: {fixture.provider} • {self._tracking_timestamp(fixture.scheduled_start, local=True)}"
            if fixture.best_of is not None:
                description += f" • BO{fixture.best_of}"
            self.lbl_fixture_link.setText(description)
            self.lbl_fixture_link.setToolTip("<qt>" + escape(f"{self._tracking_timestamp(fixture.scheduled_start)} • {fixture.fixture_id}") + "</qt>")
        else:
            self.lbl_fixture_link.setText("Manual entry — no match linked")
            self.lbl_fixture_link.setToolTip("")
        self._on_tracked_market_changed()

    def _render_settlement_details(self, *args):
        result = self.form_result.currentText()
        closed = result != "(Pending)"
        self.form_settlement_note.setEnabled(closed)
        self._bet_form_layout.setRowVisible(self.lbl_settlement_source, closed)
        self._bet_form_layout.setRowVisible(self.form_settlement_note, closed)
        source = self._editing_metadata.get("settlement_source")
        settled_at = self._editing_metadata.get("settled_at")
        if not closed:
            self.lbl_settlement_source.setText("Pending")
        elif source:
            text = self._settlement_source_text(self._editing_metadata)
            if settled_at:
                text += f" • {self._tracking_timestamp(settled_at)}"
            self.lbl_settlement_source.setText(text)
        else:
            self.lbl_settlement_source.setText("Manual / legacy")

    @staticmethod
    def _tracking_timestamp(value, local=False):
        try:
            timestamp = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
            if timestamp.utcoffset() is not None:
                if local:
                    return timestamp.astimezone().strftime("%d.%m.%Y %H:%M (local)")
                return timestamp.astimezone(timezone.utc).strftime("%d.%m.%Y %H:%M UTC")
        except (ValueError, OverflowError):
            pass
        return str(value or "")

    @staticmethod
    def _settlement_source_text(metadata):
        source = metadata.get("settlement_source")
        if source == "api_reviewed":
            api = metadata.get("api_provider")
            if api:
                return f"Reviewed API result ({api})"
            return "Reviewed API result"
        if source == "manual":
            return "Manual"
        return str(source or "Manual / legacy")

    def _set_fixture_markets(self, fixture):
        self.form_market_type.blockSignals(True)
        self.form_market_type.clear()
        self.form_market_type.addItem("Custom / manual", None)
        if fixture is not None:
            labels = {"match_winner": "Match winner (two-way)", "match_1x2": "Match 1X2 (regulation)",
                      "map_winner": "Map winner", "match_handicap": "Map handicap (series)",
                      "maps_total": "Total maps (Over/Under)",
                      "map_handicap": "Round handicap (map)", "map_total": "Total rounds (map)"}
            if canonical_sport(fixture.sport) in {"basketball", "hockey"}:
                labels["match_winner"] = "Match winner (incl. overtime)"
            for market in supported_market_types(fixture):
                self.form_market_type.addItem(labels[market], market)
        self.form_market_type.blockSignals(False)

    def _on_tracked_market_changed(self, *args):
        fixture = self._linked_fixture
        market = self.form_market_type.currentData()
        previous = self.form_market_side.currentData()
        self.form_market_side.blockSignals(True)
        self.form_market_side.clear()
        self.form_market_side.addItem("Select outcome", None)
        if fixture is not None and market:
            if market in {"maps_total", "map_total"}:
                self.form_market_side.addItem("Over", "over")
                self.form_market_side.addItem("Under", "under")
            else:
                self.form_market_side.addItem(fixture.team_a, "a")
                self.form_market_side.addItem(fixture.team_b, "b")
                if market == "match_1x2":
                    self.form_market_side.addItem("Draw", "draw")
            index = self.form_market_side.findData(previous)
            if index >= 0:
                self.form_market_side.setCurrentIndex(index)
        self.form_market_side.blockSignals(False)
        self.form_market_side.setEnabled(fixture is not None and bool(market))
        uses_period = market in {"map_winner"} | ROUND_MARKETS
        previous_period = self.form_market_period.currentData()
        self.form_market_period.blockSignals(True)
        self.form_market_period.clear()
        maximum_map = (fixture.best_of or 7) if fixture is not None and market in ROUND_MARKETS else 5
        for number in range(1, maximum_map + 1):
            self.form_market_period.addItem(f"Map {number}", number)
        period_index = self.form_market_period.findData(previous_period)
        if period_index >= 0:
            self.form_market_period.setCurrentIndex(period_index)
        self.form_market_period.blockSignals(False)
        self.form_market_period.setVisible(uses_period)
        self.form_market_period.setEnabled(fixture is not None and uses_period)
        previous_line = optional_number(self.form_market_line.currentText())
        self.form_market_line.blockSignals(True)
        self.form_market_line.setEditable(market == "map_total")
        self.form_market_line.clear()
        self.form_market_line.setVisible(market in {"match_handicap", "maps_total"} | ROUND_MARKETS)
        lines = ()
        if fixture is not None and market in {"match_handicap", "maps_total"} | ROUND_MARKETS:
            if market == "match_handicap":
                lines = map_handicap_lines(fixture.best_of)
                self.form_market_line.setToolTip("Map handicap for the selected team across the entire series.")
                placeholder = "Select handicap"
                line_format = "+.1f"
            elif market == "maps_total":
                lines = total_maps_lines(fixture.best_of)
                self.form_market_line.setToolTip("Total number of maps played by both teams in the series.")
                placeholder = "Select total"
                line_format = ".1f"
            elif market == "map_handicap":
                lines = tuple(number + 0.5 for number in range(-13, 13))
                self.form_market_line.setToolTip("Round handicap for the chosen map, including overtime.")
                placeholder = "Select handicap"
                line_format = "+.1f"
            else:
                lines = tuple(number + 0.5 for number in range(13, 36))
                self.form_market_line.setToolTip("Total rounds on the chosen map, including overtime. Enter any positive half-round line.")
                placeholder = "Select total"
                line_format = ".1f"
            if lines:
                self.form_market_line.addItem(placeholder, None)
                for line in lines:
                    self.form_market_line.addItem(format(line, line_format), line)
                index = self.form_market_line.findData(previous_line)
                if index >= 0:
                    self.form_market_line.setCurrentIndex(index)
            elif market == "maps_total" and fixture.best_of == 1:
                self.form_market_line.addItem("No totals for BO1", None)
            else:
                self.form_market_line.addItem("Relink to confirm format", None)
        self.form_market_line.setEnabled(bool(lines))
        self.form_market_line.blockSignals(False)
        self.form_bet.setReadOnly(fixture is not None and bool(market))
        self._sync_tracked_description()

    def _sync_tracked_description(self, *args):
        if self._linked_fixture is None or not self.form_market_type.currentData():
            return
        market = self.form_market_type.currentData()
        period, line = None, None
        if market in {"map_winner"} | ROUND_MARKETS:
            period = self.form_market_period.currentData()
        if market == "map_total":
            line = optional_number(self.form_market_line.currentText())
        elif market in {"match_handicap", "maps_total", "map_handicap"}:
            line = self.form_market_line.currentData()
        text = market_description(self._linked_fixture, market, self.form_market_side.currentData(), period, line)
        self.form_bet.setText(text)
        self._match_winner_side = None

    def _unlink_fixture(self, *args):
        self._linked_fixture = None
        self._set_fixture_markets(None)
        self.form_market_period.setCurrentIndex(0)
        self._render_fixture_link()

    def _select_fixture(self, fixture, metadata=None):
        """Link an explicitly chosen fixture, and retain free text for unsupported markets."""
        old_bet = self.form_bet.text()
        self._unlink_fixture()
        self._match_winner_side = None
        stored_sports = preferred_bet_names((row[1] for row in self.all_bets), canonical_sport)
        sport = stored_sports.get(canonical_sport(fixture.sport), display_sport(fixture.sport))
        if self._editing_original is not None and canonical_sport(self._editing_original[1]) == canonical_sport(fixture.sport):
            sport = self._editing_original[1]
        self.form_sport.setCurrentText(sport)
        self.form_tournament.setCurrentText(fixture.tournament)
        self.form_matchup_team_a.setCurrentText(fixture.team_a)
        self.form_matchup_team_b.setCurrentText(fixture.team_b)
        self._linked_fixture = fixture
        self.form_bet.setText(old_bet)
        self._set_fixture_markets(fixture)
        self._render_fixture_link()
        if metadata is not None and metadata.get("market_type"):
            index = self.form_market_type.findData(metadata.get("market_type"))
            if index >= 0:
                self.form_market_type.setCurrentIndex(index)
                period = self.form_market_period.findData(metadata.get("period_number"))
                if period >= 0:
                    self.form_market_period.setCurrentIndex(period)
                line = self.form_market_line.findData(metadata.get("line"))
                if line >= 0:
                    self.form_market_line.setCurrentIndex(line)
                elif metadata.get("market_type") == "map_total" and metadata.get("line") is not None:
                    self.form_market_line.setEditText(str(metadata["line"]))
                side = self.form_market_side.findData(metadata.get("selected_side"))
                if side >= 0:
                    self.form_market_side.setCurrentIndex(side)
        try:
            start = datetime.fromisoformat(fixture.scheduled_start.replace("Z", "+00:00")).astimezone()
            self.form_fixture_date.setDate(QDate(start.year, start.month, start.day))
        except (ValueError, TypeError):
            pass

    def _search_fixture(self):
        if self._busy:
            return
        sport = self.form_sport.currentText().strip()
        if not sport:
            QMessageBox.warning(self, "Find match", "Choose a sport first.")
            return
        keys = self.result_settings.keys()
        if not keys:
            QMessageBox.information(self, "Find match", "Add an API key in Settings → Result APIs first.")
            return
        date = self.form_fixture_date.date().toPyDate()
        query = self.form_fixture_query.text().strip()
        def loaded(fixtures):
            if not fixtures:
                QMessageBox.information(self, "Find match", f"No matching fixtures were found on {date:%d.%m.%Y} in local time. Check the team names or choose another date.")
                return
            fixture = choose_fixture(self, fixtures)
            if fixture is not None:
                self._select_fixture(fixture)
        self._start_task(lambda: self.result_tracker.search(keys, sport, date, query, zone=None), loaded,
                         lambda message: QMessageBox.warning(self, "Match lookup", message))

    def _clear_match_winner(self):
        self._match_winner_side = None

    def _set_match_winner(self, side):
        if self._linked_fixture is not None:
            index = self.form_market_type.findData("match_winner")
            if index < 0:
                index = self.form_market_type.findData("match_1x2")
            if index >= 0:
                self.form_market_type.setCurrentIndex(index)
                self.form_market_side.setCurrentIndex(self.form_market_side.findData(side))
                return
        combo = self.form_matchup_team_a if side == "a" else self.form_matchup_team_b
        team = combo.currentText().strip()
        self.form_bet.setText(f"Match: {team}" if team else "")
        self._match_winner_side = side

    def _sync_match_winner(self):
        self.btn_pick_team_a.setEnabled(bool(self.form_matchup_team_a.currentText().strip()))
        self.btn_pick_team_b.setEnabled(bool(self.form_matchup_team_b.currentText().strip()))
        if self._match_winner_side is not None:
            self._set_match_winner(self._match_winner_side)

    def _resolve_bet_form_names(self, entered, original):
        """Resolve existing spellings and ask before creating a distinct name."""
        resolved = {}
        reviews = {}

        def check(field, label, names, key=name_key):
            value = entered[field]
            if self._linked_fixture is not None and field != "provider":
                # API fixture identities must not be changed by fuzzy name suggestions.
                resolved[field] = value
            elif not value or value == original.get(field):
                resolved[field] = value
            elif key(value) in names:
                resolved[field] = names[key(value)]
            else:
                reviews[field] = (label, value, similar_bet_names(value, names.values(), key))

        # Confirm the sport first so a corrected spelling uses the right sport's history.
        check("sport", "Sport", self._form_sport_names, sport_name_key)
        if reviews:
            confirmed = review_bet_names(self, reviews)
            if confirmed is None:
                return None
            resolved.update(confirmed)
            reviews.clear()

        names = self._form_names_by_sport.get(sport_name_key(resolved["sport"]), {})
        check("tournament", "Tournament", names.get("tournaments", {}))
        check("provider", "Bookmaker", self._form_provider_names)
        check("team_a", "Team A", names.get("teams", {}))
        check("team_b", "Team B", names.get("teams", {}))

        if reviews:
            confirmed = review_bet_names(self, reviews)
            if confirmed is None:
                return None
            resolved.update(confirmed)
        return resolved

    def _resolve_match_winner(self, bet_text, entered, resolved):
        if self._match_winner_side is not None:
            return f'Match: {resolved["team_" + self._match_winner_side]}'
        market, separator, selection = bet_text.partition(":")
        if separator and name_key(market) == "match":
            for field in ("team_a", "team_b"):
                if entered[field] and name_key(selection) == name_key(entered[field]):
                    return f'Match: {resolved[field]}'
        return bet_text

    def _auto_calc_profit(self):
        result = self.form_result.currentText()
        if result == "(Pending)":
            self.form_profit.clear()
            return
        try:
            profit = calculate_profit(self.form_odds.text(), self.form_bet_amount.text(), result)
        except ValueError:
            self.form_profit.clear()
        else:
            self.form_profit.setText(f"{profit:.2f}")

    def show_add_bet_panel(self):
        """Switch to add-bet form in add mode."""
        self.current_view = "add_bet"
        self._update_nav_buttons(self.btn_add_bet)
        self.table.hide()
        self.compare_card.hide()
        self.statistics_panel.hide()
        self.pending_bets_panel.hide()
        self.add_bet_panel.show()
        self._reset_form_to_add_mode()

    def _reset_form_to_add_mode(self):
        """Reset the form to add-bet mode (clear fields, enable all)."""
        self.editing_bet_id = None
        self._editing_original = None
        self._editing_metadata = {}
        self.add_bet_title.setText("Add New Bet")
        self.btn_save_bet.setText("Save Bet")
        self._populate_bet_form_names()

        # Enable all fields
        for w in [self.form_sport, self.form_tournament, 
                  self.form_provider, self.form_matchup_team_a, self.form_matchup_team_b,
                  self.form_bet, self.form_live_status,
                  self.form_odds, self.form_bet_amount]:
            w.setEnabled(True)

        self.form_result.setEnabled(True)
        self.form_profit.setReadOnly(True)
        self.clear_bet_form()

    def clear_bet_form(self):
        """Clear all form fields to defaults."""
        self._unlink_fixture()
        self._match_winner_side = None
        self.form_fixture_date.setDate(QDate.currentDate())
        self.form_fixture_query.clear()
        if self.editing_bet_id is None:
            self.form_sport.setCurrentIndex(0) if self.form_sport.count() > 0 else self.form_sport.setCurrentText("")
        self.form_tournament.setCurrentText("")
        self.form_provider.setCurrentText("")
        self.form_matchup_team_a.setCurrentText("")
        self.form_matchup_team_b.setCurrentText("")
        self.form_bet.clear()
        self.form_live_status.setCurrentIndex(0)
        self.form_odds.clear()
        self.form_bet_amount.clear()
        self.form_result.setCurrentIndex(0)
        self.form_profit.clear()
        self.form_settlement_note.clear()
        self._render_settlement_details()

    def save_bet(self):
        if self._busy:
            return
        entered = {
            "sport": self.form_sport.currentText().strip(),
            "tournament": self.form_tournament.currentText().strip(),
            "provider": self.form_provider.currentText().strip(),
            "team_a": self.form_matchup_team_a.currentText().strip(),
            "team_b": self.form_matchup_team_b.currentText().strip(),
        }
        original = {}
        existing = self._editing_original
        if existing is not None:
            old_a, old_b = split_matchup(existing[3])
            original = {"sport": str(existing[1] or "").strip(),
                        "tournament": str(existing[2] or "").strip(),
                        "provider": str(existing[11] or "").strip(),
                        "team_a": old_a, "team_b": old_b}

        def matchup_from(names):
            team_a, team_b = names["team_a"], names["team_b"]
            return f"{team_a} vs {team_b}" if team_a and team_b else team_a or team_b

        result = self.form_result.currentText()
        result = "" if result == "(Pending)" else result
        linked = self._linked_fixture
        tracking_fields = {}
        if linked is not None:
            market = self.form_market_type.currentData()
            side = self.form_market_side.currentData()
            period, line = None, None
            if market in {"map_winner"} | ROUND_MARKETS:
                period = self.form_market_period.currentData()
            if market in {"match_handicap", "maps_total"}:
                if linked.best_of is None:
                    QMessageBox.warning(self, "Validation Error", "Search for this match again to confirm its best-of format before tracking a series map market.")
                    return
                if market == "maps_total" and not total_maps_lines(linked.best_of):
                    QMessageBox.warning(self, "Validation Error", "This series format has no supported total-map lines.")
                    return
                line = self.form_market_line.currentData()
            elif market == "map_handicap":
                line = self.form_market_line.currentData()
            elif market == "map_total":
                line = optional_number(self.form_market_line.currentText())
            if market and not market_description(linked, market, side, period, line):
                QMessageBox.warning(self, "Validation Error", "Select a valid tracked market line and outcome before saving.")
                return
            tracking_fields = fixture_metadata(linked, market, side, period, line)
            form_row = (None, entered["sport"], entered["tournament"], matchup_from(entered), self.form_bet.text())
            if not metadata_describes_fixture(form_row, tracking_fields) or (market and not metadata_describes_bet(form_row, tracking_fields)):
                QMessageBox.warning(self, "Validation Error", "The match details changed. Unlink and select the correct match before saving.")
                return
        unchanged_financials = (
            existing is not None
            and optional_number(self.form_odds.text()) == optional_number(existing[6])
            and optional_number(self.form_bet_amount.text()) == optional_number(existing[7])
            and name_key(result) == name_key(existing[8])
        )
        # Validate before asking about names. An unchanged settlement keeps its recorded profit.
        try:
            fields = normalize_bet({
                "sport": entered["sport"], "tournament": entered["tournament"],
                "provider": entered["provider"], "matchup": matchup_from(entered),
                "bet": self.form_bet.text(), "live_status": self.form_live_status.currentText(),
                "odds": self.form_odds.text(), "bet_amount": self.form_bet_amount.text(), "result": result,
                "profit": 0.0 if unchanged_financials else None,
            })
        except ValueError as exc:
            QMessageBox.warning(self, "Validation Error", str(exc))
            return

        resolved = self._resolve_bet_form_names(entered, original)
        if resolved is None:
            return
        if self._match_winner_side and not resolved["team_" + self._match_winner_side]:
            QMessageBox.warning(self, "Validation Error", "Enter the team for the match winner.")
            return
        same_legacy_matchup = existing is not None and all(
            resolved[field] == original[field] for field in ("team_a", "team_b")
        )
        if (not same_legacy_matchup and resolved["team_a"]
                and name_key(resolved["team_a"]) == name_key(resolved["team_b"])):
            QMessageBox.warning(self, "Validation Error", "Team A and Team B must be different.")
            return

        for field in ("sport", "tournament", "provider"):
            fields[field] = resolved[field]
        fields["matchup"] = matchup_from(resolved)
        if not (same_legacy_matchup and fields["bet"] == str(existing[4] or "").strip()):
            fields["bet"] = self._resolve_match_winner(fields["bet"], entered, resolved)

        if existing is not None:
            # A metadata edit must not rewrite a legacy matchup or recorded settlement.
            for field in ("sport", "tournament", "provider"):
                if resolved[field] == original[field]:
                    fields.pop(field)
            if same_legacy_matchup:
                fields.pop("matchup")
            if fields["bet"] == str(existing[4] or "").strip():
                fields.pop("bet")
            if fields["live_status"] == str(existing[5] or "").strip().upper():
                fields.pop("live_status")
            if unchanged_financials:
                for field in ("odds", "bet_amount", "result", "profit"):
                    fields.pop(field)

        old_metadata = self._editing_metadata
        if linked is not None:
            # Only send changed metadata on edits, preserving legacy fields on ordinary edits.
            for key, value in tracking_fields.items():
                if existing is None or old_metadata.get(key) != value:
                    fields[key] = value
        elif any(old_metadata.get(key) is not None for key in LINK_FIELDS):
            fields.update({key: None for key in LINK_FIELDS})

        old_note = str(old_metadata.get("settlement_note") or "")
        note = self.form_settlement_note.text().strip()
        selection_changed = bool(set(fields) & (set(LINK_FIELDS) | {"sport", "tournament", "matchup", "bet"}))
        result_changed = existing is None or name_key(result) != name_key(existing[8])
        if result:
            if result_changed or selection_changed:
                fields["settlement_source"] = "manual"
                fields["settled_at"] = datetime.now(timezone.utc).isoformat()
                fields["settlement_note"] = None
                if note and (existing is None or note != old_note):
                    fields["settlement_note"] = note
            elif note != old_note:
                fields["settlement_note"] = note or None
        elif existing is not None and (result_changed or any(old_metadata.get(key) for key in ("settlement_source", "settlement_note", "settled_at"))):
            fields.update(settlement_source=None, settlement_note=None, settled_at=None)

        bet_id = self.editing_bet_id
        source_tab = getattr(self, "editing_bet_source_tab", 0)
        expected = None
        if existing is not None:
            expected = expected_bet_fields(existing, old_metadata)
        def operation():
            if bet_id is not None:
                self.db.update_bet_fields(bet_id, fields, expected_fields=expected)
            else:
                self.db.insert_bet(**fields)
            return load_bet_snapshot(self.db)
        def saved(snapshot):
            self._apply_snapshot(snapshot)
            self._reset_form_to_add_mode()
            if bet_id is not None:
                self.show_pending_bets_panel()
                self.pending_tabs.setCurrentIndex(source_tab)
            else:
                self.show_data_table_panel()
            QMessageBox.information(self, "Success", "Bet updated successfully!" if bet_id is not None else "Bet saved successfully!")
        self._start_task(operation, saved)

    def _format_bet_date(self, date_value: str) -> str:
        if not date_value:
            return "N/A"
        try:
            dt = datetime.fromisoformat(str(date_value).replace("Z", "+00:00"))
            return dt.strftime("%d.%m.%Y, %H:%M")
        except ValueError:
            return str(date_value)

    def _create_bet_card(self, row):
        card = QFrame()
        card.setObjectName("MainCard")
        is_dark = self.dark_mode
        bg_col = "#313244" if is_dark else "#e5e9f0"
        inner_bg_col = "#45475a" if is_dark else "#bcc0cc"
        border_col = "#45475a" if is_dark else "#bcc0cc"
        text_col = "#cdd6f4" if is_dark else "#4c4f69"

        card.setStyleSheet(f"""
            QFrame#MainCard {{
                background-color: {bg_col};
                border: 1px solid {border_col};
                border-radius: 8px;
                padding: 8px;
            }}
            QLabel {{ border: none; color: {text_col}; background: transparent; }}
            QFrame#InnerCard {{
                background-color: {inner_bg_col};
                border-radius: 6px;
                padding: 4px;
                border: none;
            }}
        """)

        c_layout = QVBoxLayout(card)
        c_layout.setContentsMargins(10, 10, 10, 10)
        c_layout.setSpacing(6)

        def make_wrap_label(text):
            lbl = QLabel(text)
            lbl.setWordWrap(True)
            return lbl

        date_str = self._format_bet_date(row[10] if len(row) > 10 else "")
        result_text = str(row[8]) if len(row) > 8 and row[8] else "Pending"

        h_row = QHBoxLayout()
        lbl_date = QLabel(f"<b>Recorded:</b> {escape(date_str)}")
        lbl_status = QLabel(f"<b>Status:</b> {escape(result_text)}")
        h_row.addWidget(lbl_date)
        h_row.addStretch(1)
        h_row.addWidget(lbl_status)
        c_layout.addLayout(h_row)
        tracking_info = self.tracking_metadata.get(row[0], {})
        check = next((item for item in self._result_reviews if item.bet_id == row[0]), None)
        if check is not None:
            tracking_text = check.status
            if check.result:
                tracking_text += f" • Suggested {check.result}"
        elif tracking_info.get("fixture_id"):
            tracking_text = "Linked — awaiting result check"
        else:
            tracking_text = "Manual tracking"
        tracking_label = QLabel(tracking_text)
        tracking_label.setTextFormat(Qt.TextFormat.PlainText)
        tracking_label.setWordWrap(True)
        if check is not None:
            tracking_label.setToolTip("<qt>" + escape(check.note) + "</qt>")
        c_layout.addWidget(tracking_label)

        if tracking_info.get("scheduled_start"):
            start = tracking_info["scheduled_start"]
            fixture_label = QLabel(f"Match start: {self._tracking_timestamp(start, local=True)}")
            fixture_label.setTextFormat(Qt.TextFormat.PlainText)
            fixture_label.setWordWrap(True)
            fixture_label.setToolTip("<qt>" + escape(self._tracking_timestamp(start)) + "</qt>")
            c_layout.addWidget(fixture_label)

        inner_card = QFrame()
        inner_card.setObjectName("InnerCard")
        inner_layout = QVBoxLayout(inner_card)
        inner_layout.setContentsMargins(6, 6, 6, 6)
        inner_layout.setSpacing(4)

        lbl_sport = make_wrap_label(f"<b>Sport:</b> {escape(str(row[1] or ''))}")
        lbl_tourney = make_wrap_label(f"<b>Tournament:</b> {escape(str(row[2] or ''))}")
        lbl_provider = make_wrap_label(f"<b>Provider:</b> {escape(str(row[11] or 'Unspecified'))}")
        lbl_matchup = make_wrap_label(str(row[3] or ""))
        lbl_matchup.setTextFormat(Qt.TextFormat.PlainText)

        inner_layout.addWidget(lbl_sport)
        inner_layout.addWidget(lbl_tourney)
        inner_layout.addWidget(lbl_provider)
        inner_layout.addWidget(lbl_matchup)

        c_layout.addWidget(inner_card)

        lbl_bet = make_wrap_label(f"<b>{escape(str(row[4] or ''))}</b>")
        lbl_bet.setStyleSheet(f"font-size: 15px; color: {text_col}; background: transparent;")
        c_layout.addWidget(lbl_bet)

        bet_row = QHBoxLayout()
        odds_value = float(row[6] or 0.0) if len(row) > 6 else 0.0
        amount_value = float(row[7] or 0.0) if len(row) > 7 else 0.0
        lbl_odds = make_wrap_label(f"<b>Odds:</b> {odds_value:.2f}" if odds_value else "<b>Odds:</b> N/A")
        lbl_amount = make_wrap_label(f"<b>Amount:</b> {amount_value:.2f}" if amount_value else "<b>Amount:</b> N/A")
        bet_row.addWidget(lbl_odds)
        bet_row.addWidget(lbl_amount)
        bet_row.addStretch(1)
        c_layout.addLayout(bet_row)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        btn_edit = QPushButton("Edit")
        btn_edit.setMinimumWidth(60)
        btn_edit.setStyleSheet(
            "QPushButton { background-color: #ffd166; color: #1e1e2e; font-weight: bold; padding: 4px 16px; border-radius: 6px; border: none; }"
            "QPushButton:hover { background-color: #ffcf80; }"
        )
        btn_edit.clicked.connect(lambda checked, b=row: self._edit_pending_bet(b))
        btn_settle = QPushButton("Settle")
        btn_settle.setMinimumWidth(70)
        btn_settle.setStyleSheet(
            "QPushButton { background-color: #89b4fa; color: #1e1e2e; font-weight: bold; padding: 4px 16px; border-radius: 6px; border: none; }"
            "QPushButton:hover { background-color: #74a8f7; }"
        )
        btn_settle.clicked.connect(lambda checked, b=row: self._settle_bet(b))
        btn_row.addWidget(btn_edit)
        btn_row.addWidget(btn_settle)
        c_layout.addLayout(btn_row)

        return card

    def _populate_bet_cards_layout(self, layout, rows):
        while layout.count():
            item = layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()

        layout.setRowStretch(len(rows) // 2 + 1, 1)

        for idx, row in enumerate(rows):
            card = self._create_bet_card(row)
            row_idx = idx // 2
            col_idx = idx % 2
            layout.addWidget(card, row_idx, col_idx)

    def _load_settled_history_rows(self):
        return sorted((row for row in self.all_bets if row[8]), key=lambda row: row[10] or "", reverse=True)

    def _update_settled_history_view(self):
        rows = getattr(self, "settled_history_rows", [])
        if not hasattr(self, "settled_history_table"):
            return

        total_rows = len(rows)
        rows_per_page = 10
        total_pages = max(1, (total_rows + rows_per_page - 1) // rows_per_page)
        self.settled_history_page_index = max(0, min(getattr(self, "settled_history_page_index", 0), total_pages - 1))

        start = self.settled_history_page_index * rows_per_page
        end = min(start + rows_per_page, total_rows)
        page_rows = rows[start:end]

        self.lbl_settled_count.setText(f"{total_rows} settled bet(s)")
        self.lbl_settled_page.setText(f"Showing {start + 1 if total_rows else 0}-{end} of {total_rows}")
        self.btn_settled_prev.setEnabled(self.settled_history_page_index > 0)
        self.btn_settled_next.setEnabled(self.settled_history_page_index < total_pages - 1)

        self.settled_history_table.blockSignals(True)
        self.settled_history_table.setRowCount(len(page_rows))

        headers = ["Date", "Sport", "Tournament", "Matchup", "Bet", "Live", "Provider", "Odds", "Result", "Profit"]
        for row_idx, row in enumerate(page_rows):
            values = [
                self._format_bet_date(row[10] if len(row) > 10 else ""),
                str(row[1] if len(row) > 1 else ""),
                str(row[2] if len(row) > 2 else ""),
                str(row[3] if len(row) > 3 else ""),
                str(row[4] if len(row) > 4 else ""),
                str(row[5] if len(row) > 5 else ""),
                str(row[11] if len(row) > 11 and row[11] else "Unspecified"),
                f"{float(row[6] or 0.0):.2f}" if len(row) > 6 else "N/A",
                str(row[8] if len(row) > 8 else ""),
                self._format_decimal(optional_number(row[9])) if len(row) > 9 else "N/A",
            ]
            for col_idx, value in enumerate(values):
                item = QTableWidgetItem(value)
                if col_idx in (7, 9):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                if col_idx == 8:
                    metadata = self.tracking_metadata.get(row[0], {})
                    source = metadata.get("settlement_source")
                    if source or metadata.get("settlement_note"):
                        details = [self._settlement_source_text(metadata)]
                        if metadata.get("settled_at"):
                            details.append(self._tracking_timestamp(metadata["settled_at"]))
                        if metadata.get("settlement_note"):
                            details.append(str(metadata["settlement_note"]))
                        item.setToolTip("<qt>" + "<br>".join(escape(detail) for detail in details) + "</qt>")
                self.settled_history_table.setItem(row_idx, col_idx, item)

        self.settled_history_table.blockSignals(False)
        self.settled_history_table.resizeRowsToContents()
        self._sync_history_edit_button_state()

    def _build_pending_bets_panel(self, parent_layout):
        """Build the pending-bets view with a scroll area of cards and settle buttons."""
        self.pending_bets_panel = QWidget()
        p_layout = QVBoxLayout(self.pending_bets_panel)
        p_layout.setContentsMargins(10, 10, 10, 10)

        self.pending_tabs = QTabWidget()

        pending_page = QWidget()
        pending_page_layout = QVBoxLayout(pending_page)
        pending_page_layout.setContentsMargins(0, 0, 0, 0)

        self.lbl_pending_count = QLabel("0 pending bet(s)")
        self.lbl_pending_count.setStyleSheet("font-size: 15px; font-weight: bold;")
        pending_page_layout.addWidget(self.lbl_pending_count)
        tracking_row = QHBoxLayout()
        self.btn_check_results = QPushButton("Check Results")
        self.btn_check_results.clicked.connect(lambda: self._check_results(False))
        self.btn_review_results = QPushButton("Review Results")
        self.btn_review_results.setEnabled(False)
        self.btn_review_results.clicked.connect(self._review_results)
        self.chk_auto_check = QCheckBox("Auto-check while open")
        self.chk_auto_check.setToolTip("Checks linked bets in the background, no automatic settlement. Enable each session.")
        self.chk_auto_check.toggled.connect(self._toggle_result_checks)
        self.lbl_tracking_summary = QLabel("No results checked yet")
        self.lbl_tracking_summary.setWordWrap(True)
        tracking_row.addWidget(self.btn_check_results)
        tracking_row.addWidget(self.btn_review_results)
        tracking_row.addWidget(self.chk_auto_check)
        tracking_row.addStretch(1)
        tracking_row.addWidget(self.lbl_tracking_summary, 1)
        pending_page_layout.addLayout(tracking_row)
        pending_nav = QHBoxLayout()
        self.btn_pending_prev = QPushButton("Previous 10")
        self.btn_pending_prev.clicked.connect(lambda checked=False: self._change_pending_page(-1))
        self.btn_pending_next = QPushButton("Next 10")
        self.btn_pending_next.clicked.connect(lambda checked=False: self._change_pending_page(1))
        self.lbl_pending_page = QLabel("Showing 0-0 of 0")
        pending_nav.addWidget(self.btn_pending_prev)
        pending_nav.addWidget(self.btn_pending_next)
        pending_nav.addStretch(1)
        pending_nav.addWidget(self.lbl_pending_page)
        pending_page_layout.addLayout(pending_nav)

        self.pending_scroll = QScrollArea()
        self.pending_scroll.setWidgetResizable(True)
        self.pending_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.pending_scroll.setStyleSheet("QScrollArea { border: none; }")

        self.pending_cards_container = QWidget()
        self.pending_cards_layout = QGridLayout(self.pending_cards_container)
        self.pending_cards_layout.setSpacing(10)
        self.pending_cards_layout.setContentsMargins(0, 0, 0, 0)
        self.pending_cards_layout.setColumnStretch(0, 1)
        self.pending_cards_layout.setColumnStretch(1, 1)

        self.pending_scroll.setWidget(self.pending_cards_container)
        pending_page_layout.addWidget(self.pending_scroll, 1)

        self.settled_page = QWidget()
        settled_page_layout = QVBoxLayout(self.settled_page)
        settled_page_layout.setContentsMargins(0, 0, 0, 0)
        settled_page_layout.setSpacing(8)

        settled_header = QHBoxLayout()
        self.lbl_settled_count = QLabel("0 settled bet(s)")
        self.lbl_settled_count.setStyleSheet("font-size: 15px; font-weight: bold;")
        self.lbl_settled_page = QLabel("Showing 0-0 of 0")
        self.lbl_settled_page.setStyleSheet("font-size: 13px; color: #8b90a0;")
        settled_header.addWidget(self.lbl_settled_count)
        settled_header.addStretch(1)
        settled_header.addWidget(self.lbl_settled_page)
        settled_page_layout.addLayout(settled_header)

        settled_nav = QHBoxLayout()
        self.btn_settled_prev = QPushButton("Previous 10")
        self.btn_settled_prev.clicked.connect(lambda checked=False: self._change_settled_history_page(-1))
        self.btn_settled_next = QPushButton("Next 10")
        self.btn_settled_next.clicked.connect(lambda checked=False: self._change_settled_history_page(1))
        settled_nav.addWidget(self.btn_settled_prev)
        settled_nav.addWidget(self.btn_settled_next)
        self.btn_settled_edit = QPushButton("Edit Selected")
        self.btn_settled_edit.setEnabled(False)
        self.btn_settled_edit.clicked.connect(self._edit_selected_history_bet)
        settled_nav.addWidget(self.btn_settled_edit)
        settled_nav.addStretch(1)
        settled_page_layout.addLayout(settled_nav)

        self.settled_history_table = QTableWidget(0, 10)
        self.settled_history_table.setHorizontalHeaderLabels(["Date", "Sport", "Tournament", "Matchup", "Bet", "Live", "Provider", "Odds", "Result", "Profit"])
        self.settled_history_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.settled_history_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.settled_history_table.setAlternatingRowColors(True)
        self.settled_history_table.verticalHeader().setVisible(False)
        self.settled_history_table.setShowGrid(False)
        self.settled_history_table.setWordWrap(True)
        self.settled_history_table.cellDoubleClicked.connect(self._edit_selected_history_bet)
        self.settled_history_table.itemSelectionChanged.connect(self._sync_history_edit_button_state)
        history_header = self.settled_history_table.horizontalHeader()
        history_header.setStretchLastSection(False)
        history_header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        history_header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        history_header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        history_header.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        history_header.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        history_header.setSectionResizeMode(5, QHeaderView.ResizeMode.ResizeToContents)
        history_header.setSectionResizeMode(6, QHeaderView.ResizeMode.ResizeToContents)
        history_header.setSectionResizeMode(7, QHeaderView.ResizeMode.ResizeToContents)
        history_header.setSectionResizeMode(8, QHeaderView.ResizeMode.ResizeToContents)
        history_header.setSectionResizeMode(9, QHeaderView.ResizeMode.ResizeToContents)
        settled_page_layout.addWidget(self.settled_history_table, 1)

        self.pending_tabs.addTab(pending_page, "Pending Bets")
        self.pending_tabs.addTab(self.settled_page, "History")
        self.pending_tabs.currentChanged.connect(self._refresh_pending_bets_tab)
        p_layout.addWidget(self.pending_tabs, 1)

        parent_layout.addWidget(self.pending_bets_panel, 1)
        self.pending_bets_panel.hide()

    def _refresh_pending_bets_tab(self, index: int):
        if index == 1:
            self.refresh_settled_bets_table()
        else:
            self.refresh_pending_bets_table()

    def _change_settled_history_page(self, delta: int):
        self.settled_history_page_index = max(0, getattr(self, "settled_history_page_index", 0) + delta)
        self._update_settled_history_view()

    def _sync_history_edit_button_state(self):
        if hasattr(self, "btn_settled_edit") and hasattr(self, "settled_history_table"):
            self.btn_settled_edit.setEnabled(self.settled_history_table.currentRow() >= 0)

    def _edit_selected_history_bet(self, *args):
        if not hasattr(self, "settled_history_table"):
            return

        table_row = self.settled_history_table.currentRow()
        if table_row < 0:
            return

        rows = getattr(self, "settled_history_rows", [])
        page_index = getattr(self, "settled_history_page_index", 0)
        source_index = page_index * 10 + table_row
        if source_index < 0 or source_index >= len(rows):
            return

        self._edit_bet(rows[source_index], source_tab=1, preserve_result=True)

    def show_pending_bets_panel(self):
        """Switch to the pending-bets view."""
        self.current_view = "pending_bets"
        self._update_nav_buttons(self.btn_pending_bets)
        self.table.hide()
        self.compare_card.hide()
        self.statistics_panel.hide()
        self.add_bet_panel.hide()
        self.pending_bets_panel.show()
        if hasattr(self, "pending_tabs"):
            self.pending_tabs.setCurrentIndex(0)
        self.settled_history_page_index = 0
        self.refresh_pending_bets_table()
        self.refresh_settled_bets_table()

    def refresh_pending_bets_table(self):
        rows = sorted((row for row in self.all_bets if not row[8]), key=lambda row: row[10] or "", reverse=True)
        total = len(rows)
        page_size = 10
        total_pages = max(1, (total + page_size - 1) // page_size)
        self.pending_page_index = max(0, min(self.pending_page_index, total_pages - 1))
        start = self.pending_page_index * page_size
        end = min(start + page_size, total)
        self.lbl_pending_count.setText(f"{total} pending bet(s)")
        self.lbl_pending_page.setText(f"Showing {start + 1 if total else 0}-{end} of {total}")
        self.btn_pending_prev.setEnabled(self.pending_page_index > 0)
        self.btn_pending_next.setEnabled(self.pending_page_index < total_pages - 1)
        self._populate_bet_cards_layout(self.pending_cards_layout, rows[start:end])

    def _change_pending_page(self, delta):
        self.pending_page_index = max(0, self.pending_page_index + delta)
        self.refresh_pending_bets_table()

    def refresh_settled_bets_table(self):
        """Fetch and display settled bets as a paginated line list."""
        self.settled_history_rows = self._load_settled_history_rows()
        if not hasattr(self, "settled_history_page_index"):
            self.settled_history_page_index = 0
        self._update_settled_history_view()

    def _toggle_result_checks(self, enabled):
        if enabled and not self.result_settings.keys():
            self.chk_auto_check.blockSignals(True)
            self.chk_auto_check.setChecked(False)
            self.chk_auto_check.blockSignals(False)
            QMessageBox.information(self, "Result APIs", "Configure API keys in Settings → Result APIs first.")
            return
        if enabled:
            self._update_tracking_interval()
            self._tracking_timer.start()
            self._automatic_result_check()
        else:
            self._tracking_timer.stop()

    def _update_tracking_interval(self):
        has_round_bets = any(not row[8] and self.tracking_metadata.get(row[0], {}).get("market_type") in ROUND_MARKETS
                             for row in self.all_bets)
        interval = (5 if has_round_bets else 30) * 60 * 1000
        if self._tracking_timer.interval() != interval:
            self._tracking_timer.setInterval(interval)

    def _automatic_result_check(self):
        if self._busy or self._close_when_idle or QApplication.activeModalWidget() is not None:
            return
        self._check_results(True)

    def _check_results(self, automatic=False):
        if self._busy:
            return
        rows = [row for row in self.all_bets if not row[8]]
        if not rows:
            self._result_reviews = []
            self.btn_review_results.setEnabled(False)
            self.lbl_tracking_summary.setText("No pending bets to check")
            if not automatic:
                QMessageBox.information(self, "Check Results", "There are no pending bets to check.")
            return
        keys = self.result_settings.keys()
        if not keys:
            self._result_reviews = []
            self.btn_review_results.setEnabled(False)
            self.lbl_tracking_summary.setText("Configure a results API key to check matches")
            if not automatic:
                QMessageBox.information(self, "Check Results", "Add an API key in Settings → Result APIs first.")
            return
        metadata = {row[0]: dict(self.tracking_metadata.get(row[0], {})) for row in rows}
        self.lbl_tracking_summary.setText("Checking linked results…")
        def loaded(items):
            self._result_reviews = items
            count = sum(bool(item.result) for item in items)
            self.lbl_tracking_summary.setText(f"{count} suggestion(s) • {len(items)} pending checked")
            self.btn_review_results.setEnabled(bool(items))
            if self.current_view == "pending_bets":
                self.refresh_pending_bets_table()
            if not automatic:
                self._review_results()
        def failed(message):
            self._result_reviews = []
            self.btn_review_results.setEnabled(False)
            self.lbl_tracking_summary.setText("Result check failed. Try again later.")
            if self.current_view == "pending_bets":
                self.refresh_pending_bets_table()
        self._start_task(lambda: self.result_tracker.check(keys, rows, metadata, automatic), loaded, failed)

    def _review_results(self):
        if self._busy:
            return
        pending = {row[0]: row for row in self.all_bets if not row[8]}
        items = [item for item in self._result_reviews if item.bet_id in pending
                 and proposal_matches_bet(item, pending[item.bet_id], self.tracking_metadata.get(item.bet_id, {}))]
        self._result_reviews = items
        self.btn_review_results.setEnabled(bool(items))
        if not items:
            QMessageBox.information(self, "Review Results", "No pending result suggestions. Use Check Results first.")
            return
        selected = review_results(self, items)
        if not selected:
            return
        selected = [item for item in selected if item in items and item.result and item.expected]
        if not selected:
            return
        def operation():
            settled = []
            failed = []
            for item in selected:
                if not item.result or not item.expected:
                    continue
                try:
                    self.db.settle_tracked_bet(item.bet_id, item.expected, item.result, item.note)
                    settled.append(item.bet_id)
                except Exception:
                    failed.append(item.bet_id)
            return settled, failed, load_bet_snapshot(self.db, force_refresh_network=bool(failed))
        def saved(outcome):
            settled, failed, snapshot = outcome
            self._result_reviews = [item for item in self._result_reviews if item.bet_id not in settled + failed]
            self._apply_snapshot(snapshot)
            self.lbl_tracking_summary.setText(f"{len(settled)} saved • {len(failed)} not saved")
            if failed:
                QMessageBox.warning(self, "Review Results", f"{len(settled)} saved; {len(failed)} could not be saved or changed on another device. Check again before settling.")
            else:
                QMessageBox.information(self, "Review Results", f"{len(settled)} reviewed result(s) saved.")
        def failed(message):
            self._result_reviews = []
            self.btn_review_results.setEnabled(False)
            self.lbl_tracking_summary.setText("Review interrupted. Refresh bets before checking again.")
            self.refresh_pending_bets_table()
            QMessageBox.warning(self, "Review Results", "The review could not finish. Refresh bets to see which results were saved.")
        self._start_task(operation, saved, failed)

    def _settle_bet(self, row_data):
        """Settle a pending bet manually or remove it explicitly."""
        if self._busy:
            return
        # row_data: (id, sport, tournament, matchup, bet,
        #            live_status, odds, bet_amount, result, profit, date_created, provider)
        bid = row_data[0]
        sport = str(row_data[1])
        tournament = str(row_data[2])
        matchup = str(row_data[3])
        bet_text = str(row_data[4])
        odds = float(row_data[6] or 0.0)
        bet_amount = float(row_data[7] or 0.0)
        expected = expected_bet_fields(row_data, self.tracking_metadata.get(bid, {}))

        dlg = QDialog(self)
        dlg.setWindowTitle("Settle Bet")
        dlg.setModal(True)
        dlg.resize(620, 250)
        layout = QVBoxLayout(dlg)

        amount_str = f"{bet_amount:.2f}" if bet_amount else "N/A"
        info = QLabel(
            f"<b>Sport:</b> {escape(sport)}<br>"
            f"<b>Tournament:</b> {escape(tournament)}<br>"
            f"<b>Provider:</b> {escape(str(row_data[11] or 'Unspecified'))}<br>"
            f"<b>Matchup:</b> {escape(matchup)}<br>"
            f"<b>Bet:</b> {escape(bet_text)}<br>"
            f"<b>Odds:</b> {odds:.2f}   <b>Amount:</b> {amount_str}"
        )
        info.setWordWrap(True)
        layout.addWidget(info)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)

        btn_win = QPushButton("Win")
        btn_win.setStyleSheet("QPushButton { background-color: #2ecc71; color: white; font-weight: bold; padding: 6px 18px; border-radius: 6px; }")
        btn_lose = QPushButton("Lose")
        btn_lose.setStyleSheet("QPushButton { background-color: #e74c3c; color: white; font-weight: bold; padding: 6px 18px; border-radius: 6px; }")
        btn_void = QPushButton("Void")
        btn_void.setStyleSheet("QPushButton { background-color: #f39c12; color: white; font-weight: bold; padding: 6px 18px; border-radius: 6px; }")
        btn_delete = QPushButton("Delete Bet")
        btn_cancel = QPushButton("Close")
        btn_cancel.setStyleSheet("QPushButton { padding: 6px 12px; }")

        def ensure_amount() -> Optional[float]:
            nonlocal bet_amount
            if bet_amount and bet_amount > 0:
                return bet_amount
            val, ok = QInputDialog.getDouble(self, "Bet Amount", "Enter bet amount:", 0.01, 0.01, 1000000.0, 2)
            if not ok:
                return None
            bet_amount = float(val)
            return bet_amount

        def do_settle(result):
            if self._busy:
                return
            fields = {"result": result, "settlement_source": "manual", "settlement_note": None,
                      "settled_at": datetime.now(timezone.utc).isoformat()}
            profit = 0.0
            if result != "Void":
                amt = ensure_amount()
                if amt is None:
                    return
                try:
                    profit = calculate_profit(odds, amt, result)
                except ValueError as exc:
                    QMessageBox.warning(self, "Validation Error", str(exc))
                    return
                fields["bet_amount"] = amt
            fields["profit"] = profit
            def operation():
                self.db.update_bet_fields(bid, fields, expected_fields=expected)
                return load_bet_snapshot(self.db)
            def settled(snapshot):
                self._apply_snapshot(snapshot)
                QMessageBox.information(self, "Success", f"Bet settled as {result} (Profit: {profit:.2f})")
                dlg.accept()
                self.show_pending_bets_panel()
            self._start_task(operation, settled)

        def do_delete():
            if self._busy:
                return
            def operation():
                self.db.delete_bet(bid, expected_fields=expected)
                return load_bet_snapshot(self.db)
            def deleted(snapshot):
                self._apply_snapshot(snapshot)
                QMessageBox.information(self, "Success", "Bet has been removed.")
                dlg.accept()
                self.show_pending_bets_panel()
            self._start_task(operation, deleted)

        btn_win.clicked.connect(lambda checked: do_settle("Win"))
        btn_lose.clicked.connect(lambda checked: do_settle("Lose"))
        btn_void.clicked.connect(lambda checked: do_settle("Void"))
        btn_delete.clicked.connect(lambda checked: do_delete())
        btn_cancel.clicked.connect(dlg.reject)

        btn_row.addWidget(btn_win)
        btn_row.addWidget(btn_lose)
        btn_row.addWidget(btn_void)
        btn_row.addWidget(btn_delete)
        btn_row.addWidget(btn_cancel)
        layout.addLayout(btn_row)

        dlg.exec()

    def _edit_bet(self, row_data, source_tab: int = 0, preserve_result: bool = False):
        """Open the add-bet form in editable mode for a bet row."""
        # row_data: (id, sport, tournament, matchup, bet,
        #            live_status, odds, bet_amount, result, profit, date_created, provider)
        self._unlink_fixture()
        self.editing_bet_id = row_data[0]
        self._editing_original = row_data
        self._editing_metadata = dict(self.tracking_metadata.get(row_data[0], {}))
        self._match_winner_side = None
        self.editing_bet_source_tab = source_tab
        self.current_view = "add_bet"
        self._update_nav_buttons(self.btn_add_bet)
        self.table.hide()
        self.compare_card.hide()
        self.statistics_panel.hide()
        self.pending_bets_panel.hide()
        self.add_bet_panel.show()

        self.add_bet_title.setText("Edit Bet")
        self.btn_save_bet.setText("Update Bet")

        self._populate_bet_form_names()

        # Fill fields (keep all editable)
        self.form_sport.setCurrentText(str(row_data[1]))
        self.form_tournament.setCurrentText(str(row_data[2]))
        if len(row_data) > 11:
            self.form_provider.setCurrentText(str(row_data[11]))
        
        team_a, team_b = split_matchup(row_data[3])
        self.form_matchup_team_a.setCurrentText(team_a)
        self.form_matchup_team_b.setCurrentText(team_b)
        self.form_bet.setText(str(row_data[4]))
        for side, team in (("a", team_a), ("b", team_b)):
            if team and self.form_bet.text() == f"Match: {team}":
                self._match_winner_side = side
                break
        idx = self.form_live_status.findText(str(row_data[5]))
        if idx >= 0:
            self.form_live_status.setCurrentIndex(idx)
        self.form_odds.setText(str(row_data[6]) if row_data[6] is not None else "")
        self.form_bet_amount.setText(str(row_data[7]) if row_data[7] is not None else "")
        if preserve_result and len(row_data) > 8 and row_data[8]:
            result_text = str(row_data[8]).strip().capitalize()
            result_index = self.form_result.findText(result_text)
            if result_index >= 0:
                self.form_result.setCurrentIndex(result_index)
            else:
                self.form_result.setCurrentIndex(0)
            recorded_profit = optional_number(row_data[9])
            self.form_profit.setText(f"{recorded_profit:.2f}" if recorded_profit is not None else "")
        else:
            self.form_result.setCurrentIndex(0)  # keep as Pending
            self.form_profit.clear()

        # Ensure fields are enabled for editing
        for w in [self.form_sport, self.form_tournament, 
                self.form_provider, self.form_matchup_team_a, self.form_matchup_team_b,
                  self.form_bet, self.form_live_status,
                  self.form_odds, self.form_bet_amount]:
            w.setEnabled(True)

        self.form_result.setEnabled(True)
        self.form_profit.setReadOnly(True)
        metadata = self._editing_metadata
        fixture = linked_fixture(metadata)
        if fixture is not None:
            if metadata_describes_bet(row_data, metadata):
                self._select_fixture(fixture, metadata)
            elif not metadata.get("market_type") and metadata_describes_fixture(row_data, metadata):
                self._select_fixture(fixture)
            else:
                self.lbl_fixture_link.setText("Previous match link no longer matches this bet. Choose a match again to track it.")
        self.form_settlement_note.setText(str(metadata.get("settlement_note") or ""))
        self._render_settlement_details()

    def _edit_pending_bet(self, row_data):
        self._edit_bet(row_data, source_tab=0, preserve_result=False)

    def dismiss_changes_panel(self):
        """Hide the changes notification panel"""
        self.changes_panel.hide()

    def _detect_odds_changes(self) -> List[Dict]:
        """Detect changes at the odds level showing previous vs new EV, WR, and count"""
        if not self._previous_data_cache:
            return []  # No previous data to compare against
        
        changes = []
        
        # Check each sport in the new data
        for sport, new_entry in self.data_cache.items():
            old_entry = self._previous_data_cache.get(sport)
            
            # Build dict of old odds data for quick lookup
            old_odds_map = {}
            if old_entry:
                for row in old_entry.rows:
                    odds = row[0]  # odds is first element
                    old_odds_map[odds] = {
                        'live_wr': row[1],
                        'prem_wr': row[2], 
                        'live_cnt': row[3],
                        'prem_cnt': row[4]
                    }
            
            # Check each new odds entry
            for row in new_entry.rows:
                odds, live_wr, prem_wr, live_cnt, prem_cnt = row
                
                if odds not in old_odds_map:
                    # New odds entry - check which type has data
                    has_live = live_cnt is not None and live_cnt > 0
                    has_prem = prem_cnt is not None and prem_cnt > 0
                    
                    if has_live:
                        changes.append({
                            'sport': sport,
                            'odds': odds,
                            'bet_type': 'LIVE',
                            'type': 'new',
                            'prev_wr': None,
                            'prev_cnt': None,
                            'new_wr': live_wr,
                            'new_cnt': live_cnt
                        })
                    if has_prem:
                        changes.append({
                            'sport': sport,
                            'odds': odds,
                            'bet_type': 'PREMATCH',
                            'type': 'new',
                            'prev_wr': None,
                            'prev_cnt': None,
                            'new_wr': prem_wr,
                            'new_cnt': prem_cnt
                        })
                else:
                    # Existing odds - check which type changed
                    old = old_odds_map[odds]
                    
                    # Check LIVE changes
                    if old['live_cnt'] != live_cnt or old['live_wr'] != live_wr:
                        changes.append({
                            'sport': sport,
                            'odds': odds,
                            'bet_type': 'LIVE',
                            'type': 'updated',
                            'prev_wr': old['live_wr'],
                            'prev_cnt': old['live_cnt'],
                            'new_wr': live_wr,
                            'new_cnt': live_cnt
                        })
                    
                    # Check PREMATCH changes
                    if old['prem_cnt'] != prem_cnt or old['prem_wr'] != prem_wr:
                        changes.append({
                            'sport': sport,
                            'odds': odds,
                            'bet_type': 'PREMATCH',
                            'type': 'updated',
                            'prev_wr': old['prem_wr'],
                            'prev_cnt': old['prem_cnt'],
                            'new_wr': prem_wr,
                            'new_cnt': prem_cnt
                        })
        
        return changes

    def _calc_ev_display(self, wr: Optional[float], odds: float, cnt: Optional[int]) -> Tuple[str, Optional[float]]:
        """Calculate EV for display"""
        if wr is None or cnt is None:
            return "N/A", None
        ev = calc_ev(odds, wr, cnt)
        if ev is None:
            return "N/A", None
        return f"{ev*100:.2f}%", ev

    def _format_odds_change(self, change: Dict) -> str:
        """Format a single odds change for display - showing only the specific bet type that changed"""
        sport = change['sport']
        odds = change['odds']
        ctype = change['type']
        bet_type = change['bet_type']
        
        icon = "🔴" if bet_type == "LIVE" else "⚫"
        
        prev_ev_str, prev_ev = self._calc_ev_display(change['prev_wr'], odds, change['prev_cnt'])
        new_ev_str, new_ev = self._calc_ev_display(change['new_wr'], odds, change['new_cnt'])
        
        lines = [f"<b>{sport}</b> | Odds: {odds:.2f} | {icon} {bet_type} ({ctype.upper()})<br>"]
        
        if change['prev_cnt'] is not None:
            lines.append(f"&nbsp;&nbsp;Previous: WR={fmt_wr(change['prev_wr'])}, Count={change['prev_cnt']}, EV={prev_ev_str}<br>")
        else:
            lines.append(f"&nbsp;&nbsp;Previous: No data<br>")
        
        lines.append(f"&nbsp;&nbsp;<b>Updated:</b> WR={fmt_wr(change['new_wr'])}, Count={change['new_cnt']}, EV={new_ev_str}<br>")
        
        if change['prev_cnt'] is not None and prev_ev is not None and new_ev is not None:
            diff = new_ev - prev_ev
            diff_str = f"+{diff*100:.2f}%" if diff >= 0 else f"{diff*100:.2f}%"
            color = "green" if diff >= 0 else "red"
            lines.append(f"&nbsp;&nbsp;EV Change: <span style='color:{color}'>{diff_str}</span><br>")
        
        lines.append("<br>")
        return "".join(lines)

    def _format_changes_message(self, changes: List[Dict]) -> str:
        """Format the list of odds changes into a readable message"""
        if not changes:
            return "No new data was added."
        
        lines = [f"<b>{len(changes)} odds value(s) updated:</b><br><br>"]
        
        for change in changes:
            lines.append(self._format_odds_change(change))
        
        return "".join(lines)

    def _display_changes(self, changes: List[Dict]):
        """Display the changes panel with detected changes only"""
        if not changes:
            self.changes_panel.hide()
            return
        
        message = self._format_changes_message(changes)
        count = len(changes)
        self.changes_title.setText(f"📊 {count} Odds Value(s) Changed")
        self.changes_text.setText(message)
        self.changes_panel.show()

    def _set_busy(self, busy):
        self._busy = busy
        self.set_controls_enabled(not busy)
        for button in (self.btn_statistics, self.btn_data_table, self.btn_add_bet, self.btn_pending_bets):
            button.setEnabled(not busy)
        self.act_settings.setEnabled(not busy)
        self.add_bet_panel.setEnabled(not busy)
        self.pending_bets_panel.setEnabled(not busy)
        self.btn_save_bet.setEnabled(not busy)
        if hasattr(self, "btn_stats_refresh"):
            self.btn_stats_refresh.setEnabled(not busy)

    def _run_worker(self, worker, callback):
        if self._busy:
            self.set_status("Please wait for the current operation to finish.")
            return False
        thread = QThread(self)
        self._jobs[thread] = worker
        worker.moveToThread(thread)
        thread.started.connect(worker.run)
        worker.finished.connect(worker.deleteLater)
        worker.finished.connect(thread.quit)
        def completed(*args):
            self._set_busy(False)
            if not self._close_when_idle:
                callback(*args)
        worker.finished.connect(completed)
        def cleanup():
            self._jobs.pop(thread, None)
            thread.deleteLater()
            if self._close_when_idle and not self._jobs:
                self.close()
        thread.finished.connect(cleanup)
        self._set_busy(True)
        self.set_status("Working...")
        thread.start()
        return True

    def _start_task(self, operation, on_success, on_error=None):
        def completed(ok, info, result):
            self.set_status("Ready" if ok else "Operation failed")
            if ok:
                on_success(result)
            elif on_error:
                on_error(info)
            else:
                QMessageBox.critical(self, "Database Error", info)
        return self._run_worker(TaskWorker(operation), completed)

    def refresh_data(self, force: bool = False, force_network: bool = False):
        if self._busy:
            return
        sport = self.sport_combo.currentText()
        if not force and sport in self.data_cache:
            self._apply_filters()
            return
        def completed(ok, info, snapshot):
            if ok:
                self._apply_snapshot(snapshot)
                self.set_status("Ready")
            else:
                self.set_status("Refresh failed; showing last loaded data")
                QMessageBox.critical(self, "Refresh Failed", info)
        self._run_worker(RefreshWorker(self.db, force_network), completed)

    def _apply_snapshot(self, snapshot):
        cache, data, records = snapshot[:3]
        previous_rows = {row[0]: row for row in self.all_bets}
        previous_metadata = self.tracking_metadata
        self.tracking_metadata = {}
        if len(snapshot) > 3:
            self.tracking_metadata = snapshot[3]
        self._previous_data_cache = self.data_cache
        self.data_cache, self.matchbet_data, self.all_bets = cache, data, records
        self._update_tracking_interval()
        pending = {row[0]: row for row in records if not row[8]}
        before_count = len(self._result_reviews)
        self._result_reviews = [item for item in self._result_reviews if item.bet_id in pending
                                and previous_rows.get(item.bet_id) == pending[item.bet_id]
                                and previous_metadata.get(item.bet_id, {}) == self.tracking_metadata.get(item.bet_id, {})
                                and proposal_matches_bet(item, pending[item.bet_id], self.tracking_metadata.get(item.bet_id, {}))]
        self.btn_review_results.setEnabled(bool(self._result_reviews))
        if len(self._result_reviews) != before_count:
            count = sum(bool(item.result) for item in self._result_reviews)
            self.lbl_tracking_summary.setText(f"{count} current suggestion(s) • Check results for changed bets")
        self._build_bet_form_catalog()
        self._populate_bet_form_names()
        self._display_changes(self._detect_odds_changes())
        selections = [(combo, combo.currentText()) for combo in (self.tournament_combo, self.team_combo, self.provider_combo)]
        current_sport = self.sport_combo.currentText()
        self.sport_combo.blockSignals(True)
        self.sport_combo.clear()
        self.sport_combo.addItems(self.get_sorted_sports())
        if current_sport in cache:
            self.sport_combo.setCurrentText(current_sport)
        self.sport_combo.blockSignals(False)
        sport = self.sport_combo.currentText()
        self._populate_tournament_combo(sport)
        self._populate_team_combo(sport)
        self._populate_provider_combo(sport)
        if current_sport == sport:
            for combo, value in selections:
                combo.blockSignals(True)
                if combo.findText(value) >= 0:
                    combo.setCurrentText(value)
                combo.blockSignals(False)
        self.current_rows, self.odds_index = [], {}
        self.fill_table([], self.bettype_combo.currentText())
        if sport in cache:
            self._apply_filters()
        else:
            self.recompute_comparison_inline()
        self.setWindowTitle(f"EV Bet Calculator - {sport}" if sport else "EV Bet Calculator")
        if self.current_view == "statistics":
            self._update_statistics_panel_content()
        if self.current_view == "pending_bets":
            self.refresh_pending_bets_table()
            self.refresh_settled_bets_table()

    def closeEvent(self, event):
        self._tracking_timer.stop()
        if self._jobs:
            self._close_when_idle = True
            self._statistics_timer.stop()
            self.set_status("Closing after the current operation finishes...")
            event.ignore()
            return
        self.db.close()
        super().closeEvent(event)
