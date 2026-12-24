from __future__ import annotations

from datetime import datetime, timedelta, timezone
from pathlib import Path
from html import escape
from typing import List, Dict, Tuple, Optional

from PyQt6.QtCore import Qt, QThread, QTimer, QDate
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QComboBox, QPushButton,
    QMessageBox, QDialog, QStatusBar,
    QFileDialog, QFrame,
    QTextBrowser, QCheckBox
)

try:
    from src.bet_form import BetFormMixin
    from src.preferences import Preferences
    from src.dashboard import StatisticsMixin
    from src.calculator import CalculatorMixin
    from src.navigation import NavigationMixin, caption
    from src.bet_browser import BetBrowser
    from src.history_export import export_history
    from src.settlement_dialog import choose_settlement
    import src.theme_manager as theme_manager
except ModuleNotFoundError:
    from bet_form import BetFormMixin
    from preferences import Preferences
    from dashboard import StatisticsMixin
    from calculator import CalculatorMixin
    from navigation import NavigationMixin, caption
    from bet_browser import BetBrowser
    from history_export import export_history
    from settlement_dialog import choose_settlement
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
    from src.utils import calc_ev, extract_team_from_bet, fmt_wr
    from src.bet_validation import normalize_bet, calculate_profit, optional_number
except ModuleNotFoundError:
    from utils import calc_ev, extract_team_from_bet, fmt_wr
    from bet_validation import normalize_bet, calculate_profit, optional_number

try:
    from src.normalization import (
        tournament_filter_labels, name_key, sport_name_key,
        preferred_bet_names, similar_bet_names, split_matchup,
    )
except ModuleNotFoundError:
    from normalization import (
        tournament_filter_labels, name_key, sport_name_key,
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
    from src.result_identity import (markets, canonical_sport, display_sport, metadata_describes_fixture,
                                     metadata_describes_bet, supported_market_types, map_handicap_lines, total_maps_lines, ROUND_MARKETS, FAST_MARKETS)
    from src.result_dialogs import choose_fixture, review_results
except ModuleNotFoundError:
    from result_settings import ResultSettings
    from result_tracker import (ResultTracker, LINK_FIELDS, fixture_metadata,
                                linked_fixture, market_description, proposal_matches_bet)
    from result_identity import (markets, canonical_sport, display_sport, metadata_describes_fixture,
                                 metadata_describes_bet, supported_market_types, map_handicap_lines, total_maps_lines, ROUND_MARKETS, FAST_MARKETS)
    from result_dialogs import choose_fixture, review_results

class MainWindow(StatisticsMixin, CalculatorMixin, NavigationMixin, BetFormMixin, QMainWindow):
    def __init__(self, db=None, result_settings=None, result_tracker=None, preferences=None):
        super().__init__()
        if preferences is None:
            preferences = Preferences()
            if db is None:
                preferences = Preferences.local()
        self.preferences = preferences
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
        self._last_check = None
        self.current_rows: List[RowTuple] = []
        self.odds_index: Dict[float, Tuple[Optional[float], Optional[float], Optional[int], Optional[int]]] = {}
        self.dark_mode = self.preferences.dark()
        self.current_view = "table"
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
        QApplication.styleHints().colorSchemeChanged.connect(self._system_theme_changed)
        self.preferences.apply_density(self)
        self._update_tracking_interval()
        startup = {"Add New Bet": self.show_add_bet_panel, "Pending Bets": self.show_pending_bets_panel,
                   "History": self.show_history_panel, "Statistics": self.show_statistics_panel}
        if self.preferences["startup"] in startup:
            startup[self.preferences["startup"]]()

    # UI
    def _build_ui(self):
        # Central widget and root layout
        central = QWidget()
        self.setCentralWidget(central)
        root_layout = QHBoxLayout(central)

        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)
        self._build_sidebar(root_layout)
        main_content = QWidget()
        main_layout = QVBoxLayout(main_content)
        main_layout.setContentsMargins(22, 18, 22, 10)
        main_layout.setSpacing(12)
        root_layout.addWidget(main_content, 1)
        self._build_calculator_controls(main_layout)

        self._build_comparison(main_layout)

        self.statistics_panel = QWidget()
        main_layout.addWidget(self.statistics_panel, 1)
        self._build_add_bet_panel(main_layout)
        self._build_bet_pages(main_layout)
        self.refresh_pending_bets_table()

        self.changes_panel = QFrame()
        self.changes_panel.setObjectName("OddsPanel")
        changes_layout = QHBoxLayout(self.changes_panel)
        changes_layout.setContentsMargins(12, 5, 6, 5)
        self.changes_title = QLabel()
        changes_layout.addWidget(self.changes_title, 1)
        self.btn_view_changes = QPushButton("View changes")
        self.btn_view_changes.clicked.connect(self._view_changes)
        changes_layout.addWidget(self.btn_view_changes)
        self.btn_dismiss_changes = QPushButton("Dismiss")
        changes_layout.addWidget(self.btn_dismiss_changes)
        main_layout.addWidget(self.changes_panel)
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.set_status("Ready")
        self.show_data_table_panel()

    def _connect(self):
        self.sport_combo.currentTextChanged.connect(self.on_sport_change)
        self.bettype_combo.currentTextChanged.connect(self.on_bet_type_change)
        self.tournament_combo.currentTextChanged.connect(self.on_tournament_change)
        self.provider_combo.currentTextChanged.connect(self.on_provider_change)
        self.entry_odds_a.textChanged.connect(self.recompute_comparison_inline)
        self.entry_odds_b.textChanged.connect(self.recompute_comparison_inline)
        self.team_combo.currentTextChanged.connect(self.on_team_change)
        self.btn_dismiss_changes.clicked.connect(self.dismiss_changes_panel)

    # Helpers
    def set_status(self, text: str): self.status_bar.showMessage(text)
    def set_controls_enabled(self, enabled: bool):
        self.history_controls.setEnabled(enabled)
        self.compare_card.setEnabled(enabled)
        self.table.setEnabled(enabled)
        self.btn_refresh.setEnabled(enabled)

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
        self.provider_combo.addItem("All Bookmakers")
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
        all_providers = (provider == "All Bookmakers" or not provider)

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
        self._refresh_icons()
        self.update_ev_only()
        self.history_page.refresh()
        if self.current_view == "statistics":
            self._update_statistics_panel_content()

    def _system_theme_changed(self, *args):
        if self.preferences["theme"] == "System":
            self.on_theme_toggled(self.preferences.dark())

    def apply_preferences(self, **changes):
        clean = self.editing_bet_id is None and self._entry_state() == self._initial_entry
        self.preferences.update(**changes)
        if self.preferences.dark() != self.dark_mode:
            self.on_theme_toggled(self.preferences.dark())
        self.preferences.apply_density(self)
        self._update_tracking_interval()
        self._update_check_times()
        if clean:
            self._apply_entry_defaults()
            self._initial_entry = self._entry_state()

    def open_tracking_settings(self):
        self.open_settings_dialog(tracking=True)

    def open_settings_dialog(self, *, tracking=False):
        if self._busy:
            return
        previous_keys = self.result_settings.keys()
        dlg = SettingsDialog(self)
        if tracking:
            dlg.tabs.setCurrentIndex(1)
        dlg.exec()
        dlg.deleteLater()
        current_keys = self.result_settings.keys()
        if current_keys != previous_keys:
            self._show_match_controls()
            self._check_fields()
            self._result_reviews = []
            self._last_check = None
            self.lbl_tracking_summary.setText("API settings changed. Check results again.")
            if not current_keys:
                self.chk_auto_check.setChecked(False)
            self.refresh_pending_bets_table()

    def _update_nav_buttons(self, active):
        for btn in self._nav_buttons:
            btn.setChecked(btn is active)
        self.history_controls.setVisible(active is self.btn_data_table)
        self.compare_card.setVisible(active is self.btn_data_table)
        self._show_odds_rows(active is self.btn_data_table)
        self.add_bet_panel.setVisible(active is self.btn_add_bet)
        self.pending_page.setVisible(active is self.btn_pending_bets)
        self.history_page.setVisible(active is self.btn_history)
        self.statistics_panel.setVisible(active is self.btn_statistics)
        self.changes_panel.setVisible(active is self.btn_data_table and getattr(self, "_has_changes", False))
        if active is not self.btn_statistics:
            self._statistics_timer.stop()

    def show_data_table_panel(self):
        """Switch to data table view"""
        self.current_view = "table"
        self._update_nav_buttons(self.btn_data_table)

    # ------------------------------------------------------------------
    # Add Bet Panel
    # ------------------------------------------------------------------
    def _replace_form_choices(self, combo, names):
        current = combo.currentText()
        was_blocked = combo.blockSignals(True)
        combo.clear()
        combo.addItems(sorted(names.values(), key=str.casefold))
        combo.setCurrentIndex(-1)
        combo.setEditText(current)
        combo.blockSignals(was_blocked)
        empty = combo.count() == 0
        if combo.property("noSuggestions") != empty:
            combo.setProperty("noSuggestions", empty)
            combo.style().unpolish(combo)
            combo.style().polish(combo)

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
        sports = self._form_sport_names.copy()
        saved = {canonical_sport(value) for value in sports.values()}
        for sport in ("cs2", "valorant", "dota2", "lol", "r6s", "cod", "football",
                      "hockey", "basketball", "tennis", "mma"):
            if sport not in saved:
                sports.setdefault(sport, display_sport(sport))
        self._replace_form_choices(self.form_sport, sports)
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
        for control in (self.form_sport, self.form_tournament, self.form_matchup_team_a, self.form_matchup_team_b):
            control.setEnabled(not linked)
        if linked:
            when = self._tracking_timestamp(fixture.scheduled_start, local=True)
            description = (f"{fixture.team_a} vs {fixture.team_b}    ·    {fixture.tournament}    ·    "
                           f"{self.form_sport.currentText()}    ·    {when}")
            if fixture.best_of is not None:
                description += f"    ·    BO{fixture.best_of}"
            self.lbl_fixture_link.setText(description)
            self.lbl_fixture_link.setToolTip("<qt>" + escape(f"{fixture.provider} · {fixture.fixture_id}") + "</qt>")
        else:
            self.lbl_fixture_link.clear()
        self._set_search_mode(False)
        self._on_tracked_market_changed()

    def _render_settlement_details(self, *args):
        self._sync_entry_actions()
        result = self.form_result.currentText()
        closed = result != "(Pending)"
        self.result_hint.setVisible(not closed)
        self.form_settlement_note.setVisible(closed)
        self.form_profit.setVisible(closed)
        self.amount_caption.setText("Stake (€) · optional")
        if result in ("Win", "Lose"):
            self.amount_caption.setText("Stake (€)")
        source = self._editing_metadata.get("settlement_source")
        self.lbl_settlement_source.setVisible(closed and bool(source))
        if source:
            text = self._settlement_source_text(self._editing_metadata)
            settled_at = self._editing_metadata.get("settled_at")
            if settled_at:
                text += f" · {self._tracking_timestamp(settled_at)}"
            self.lbl_settlement_source.setText("Recorded settlement · " + text)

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
        if fixture is None:
            self.form_market_type.addItem("Match winner", None)
        else:
            labels = {"match_winner": "Match winner (two-way)", "match_1x2": "Match 1X2 (regulation)",
                      "map_winner": "Map winner", "match_handicap": "Map handicap (series)",
                      "maps_total": "Total maps (Over/Under)",
                      "map_handicap": "Round handicap (map)", "map_total": "Total rounds (map)"}
            if canonical_sport(fixture.sport) in {"basketball", "hockey"}:
                labels["match_winner"] = "Match winner (incl. overtime)"
            sport = canonical_sport(fixture.sport)
            if sport == "mma":
                labels["match_winner"] = "Fight winner"
            for key, spec in markets.EXTRA.items():
                label = spec.label
                if key in markets.PERIOD_BETS:
                    name = markets.PERIOD_NAMES.get(sport, ("Period", 0))[0]
                    label = name + " " + label.removeprefix("Period ").lower()
                if key in markets.PLAYER_MARKETS:
                    label = "Player " + label.lower()
                if key in {"rounds_a", "reg_a", "period_a"}:
                    label = label.replace("Team A", fixture.team_a).replace("team a", fixture.team_a)
                if key in {"rounds_b", "reg_b", "period_b"}:
                    label = label.replace("Team B", fixture.team_b).replace("team b", fixture.team_b)
                labels[key] = label
            for market in supported_market_types(fixture):
                if market == "maps_total" and not total_maps_lines(fixture.best_of):
                    continue
                if market == "match_handicap" and not map_handicap_lines(fixture.best_of):
                    continue
                self.form_market_type.addItem(labels[market], market)
        self.form_market_type.addItem("Custom bet", None)
        self.form_market_type.setCurrentIndex(0)
        if fixture is not None:
            self.form_market_type.setCurrentIndex(-1)
        self.form_market_type.blockSignals(False)

    def _on_tracked_market_changed(self, *args):
        fixture = self._linked_fixture
        market = self.form_market_type.currentData()
        self._match_winner_side = None
        self.form_bet.clear()
        spec = markets.EXTRA.get(market)
        previous = self.form_market_side.currentData()
        sport = canonical_sport(fixture.sport) if fixture else ""
        prompt = spec.detail if spec else ""
        self.form_market_detail.setVisible(bool(prompt))
        self.form_market_detail.setPlaceholderText(prompt)
        self.form_market_detail.setToolTip(prompt)
        self.form_market_detail.setAccessibleName(prompt)
        self.form_market_detail.clear()
        self.form_market_side.blockSignals(True)
        self.form_market_side.clear()
        self.form_market_side.addItem("Select outcome", None)
        if fixture is not None and market:
            if spec:
                for key, label in markets.outcomes(spec, fixture.team_a, fixture.team_b).items():
                    self.form_market_side.addItem(label, key)
                if spec.sides == "exact":
                    self.form_market_side.setCurrentIndex(1)
            elif market in {"maps_total", "map_total"}:
                self.form_market_side.addItem("Over", "over")
                self.form_market_side.addItem("Under", "under")
            else:
                self.form_market_side.addItem(fixture.team_a, "a")
                self.form_market_side.addItem(fixture.team_b, "b")
                if market == "match_1x2":
                    self.form_market_side.addItem("Draw", "draw")
            index = self.form_market_side.findData(previous)
            if previous is not None and index >= 0:
                self.form_market_side.setCurrentIndex(index)
        self.form_market_side.blockSignals(False)
        self.form_market_side.setVisible(not spec or spec.sides != "exact")
        self.form_market_side.setEnabled(fixture is not None and bool(market))
        uses_period = bool(spec.period) if spec else market in {"map_winner"} | ROUND_MARKETS
        previous_period = self.form_market_period.currentData()
        self.form_market_period.blockSignals(True)
        self.form_market_period.clear()
        unit, maximum_map = markets.period_info(market, sport, fixture.best_of if fixture else None)
        for number in range(1, maximum_map + 1):
            self.form_market_period.addItem(f"{unit} {number}", number)
        period_index = self.form_market_period.findData(previous_period)
        if period_index >= 0:
            self.form_market_period.setCurrentIndex(period_index)
        self.form_market_period.blockSignals(False)
        self.form_market_period.setVisible(uses_period)
        self.form_market_period.setEnabled(fixture is not None and uses_period)
        previous_line = optional_number(self.form_market_line.currentText())
        self.form_market_line.blockSignals(True)
        has_line = bool(spec.line) if spec else market in {"match_handicap", "maps_total"} | ROUND_MARKETS
        editable = market == "map_total"
        if spec and has_line:
            options, prompt, editable = markets.line_options(spec.line, fixture.best_of)
        self.form_market_line.setEditable(editable)
        self.form_market_line.clear()
        self.form_market_line.setVisible(has_line)
        lines = ()
        if fixture is not None and has_line:
            if spec:
                lines, placeholder = options, prompt
                line_format = "+.1f" if spec.line in {"sets", "spread"} else "g"
                hint = " (custom half-lines allowed)" if editable and spec.line in {"total", "spread"} else ""
                self.form_market_line.setToolTip(prompt + hint)
            elif market == "match_handicap":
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
        self._show_pick_controls()
        self._sync_tracked_description()

    def _market_values(self):
        market = self.form_market_type.currentData()
        spec = markets.EXTRA.get(market)
        uses_period = bool(spec.period) if spec else market in {"map_winner"} | ROUND_MARKETS
        period = self.form_market_period.currentData() if uses_period else None
        line = None
        if self.form_market_line.isEnabled():
            line = (optional_number(self.form_market_line.currentText()) if self.form_market_line.isEditable()
                    else self.form_market_line.currentData())
        detail = self.form_market_detail.text().strip() if spec and spec.detail else None
        return market, self.form_market_side.currentData(), period, line, detail

    def _sync_tracked_description(self, *args):
        if self._linked_fixture is None or not self.form_market_type.currentData():
            return
        text = market_description(self._linked_fixture, *self._market_values())
        self.form_bet.setText(text)
        self._match_winner_side = None
        self._show_pick_controls()

    def _unlink_fixture(self, *args):
        previous = self.form_bet.text()
        winner = None
        if self.form_market_type.currentData() == "match_winner":
            winner = self.form_market_side.currentData()
        self._linked_fixture = None
        self._set_fixture_markets(None)
        self.form_market_period.setCurrentIndex(0)
        self._render_fixture_link()
        if previous and winner:
            self._set_match_winner(winner)
        elif previous:
            self.form_market_type.setCurrentText("Custom bet")
            self.form_bet.setText(previous)

    def _select_fixture(self, fixture, metadata=None):
        """Only restore saved selections when opening the original linked bet."""
        self._linked_fixture = None
        self._match_winner_side = None
        self.form_market_period.setCurrentIndex(0)
        self.form_bet.clear()
        stored_sports = preferred_bet_names((row[1] for row in self.all_bets), canonical_sport)
        sport = stored_sports.get(canonical_sport(fixture.sport), display_sport(fixture.sport))
        if self._editing_original is not None and canonical_sport(self._editing_original[1]) == canonical_sport(fixture.sport):
            sport = self._editing_original[1]
        self.form_sport.setCurrentText(sport)
        self.form_tournament.setCurrentText(fixture.tournament)
        self.form_matchup_team_a.setCurrentText(fixture.team_a)
        self.form_matchup_team_b.setCurrentText(fixture.team_b)
        self._linked_fixture = fixture
        self._set_fixture_markets(fixture)
        self._render_fixture_link()
        if metadata is not None and not metadata.get("market_type"):
            self.form_market_type.setCurrentText("Custom bet")
            self.form_bet.setText(str(self._editing_original[4]))
        elif metadata is not None:
            index = self.form_market_type.findData(metadata.get("market_type"))
            if index >= 0:
                self.form_market_type.setCurrentIndex(index)
                period = self.form_market_period.findData(metadata.get("period_number"))
                if period >= 0:
                    self.form_market_period.setCurrentIndex(period)
                line = self.form_market_line.findData(metadata.get("line"))
                if line >= 0:
                    self.form_market_line.setCurrentIndex(line)
                elif self.form_market_line.isEditable() and metadata.get("line") is not None:
                    self.form_market_line.setEditText(str(metadata["line"]))
                self.form_market_detail.setText(metadata.get("market_detail") or "")
                side = self.form_market_side.findData(metadata.get("selected_side"))
                if side >= 0:
                    self.form_market_side.setCurrentIndex(side)
        elif self.editing_bet_id is None:
            for market in ("match_winner", "match_1x2"):
                index = self.form_market_type.findData(market)
                if index >= 0:
                    self.form_market_type.setCurrentIndex(index)
                    break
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
            QMessageBox.information(self, "Find match", "Add an API key in Settings → Result Tracking first.")
            return
        date = self.form_fixture_date.date().toPyDate()
        query = self.form_fixture_query.text().strip()
        def loaded(fixtures):
            fixture = choose_fixture(self, fixtures)
            if fixture is not None:
                self._select_fixture(fixture)
        self._start_task(lambda: self.result_tracker.search(keys, sport, date, query, zone=None), loaded,
                         lambda message: QMessageBox.warning(self, "Match lookup", message))

    def _clear_match_winner(self):
        self._match_winner_side = None
        self._show_pick_controls()

    def _set_match_winner(self, side):
        if self._custom_selected():
            return
        if self._linked_fixture is not None:
            if self.form_market_type.currentIndex() == -1:
                self.form_market_type.setCurrentIndex(0)
            if self.form_market_type.currentData() not in ("match_winner", "match_1x2"):
                return
            index = self.form_market_side.findData(side)
            if index >= 0:
                self.form_market_side.setCurrentIndex(index)
        else:
            combo = self.form_matchup_team_a
            if side == "b":
                combo = self.form_matchup_team_b
            team = combo.currentText().strip()
            self.form_bet.clear()
            if team:
                self.form_bet.setText(f"Match: {team}")
                self._match_winner_side = side
        self._show_pick_controls()

    def _sync_match_winner(self):
        if self._match_winner_side is not None:
            self._set_match_winner(self._match_winner_side)
        else:
            self._show_pick_controls()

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

    def show_add_bet_panel(self):
        """Keep unfinished entries when navigating away and back."""
        if self.editing_bet_id is not None:
            if not self._confirm_discard():
                self.btn_add_bet.setChecked(self.current_view == "add_bet")
                return
            self._reset_form_to_add_mode()
        self.current_view = "add_bet"
        self._update_nav_buttons(self.btn_add_bet)
        self._show_match_controls()

    def _reset_form_to_add_mode(self):
        self.editing_bet_id = None
        self._editing_original = None
        self._editing_metadata = {}
        self.add_bet_title.setText("Add New Bet")
        self.btn_save_bet.setText("Save Bet")
        self.btn_clear_bet.show()
        self._populate_bet_form_names()
        self.clear_bet_form()
        self._initial_entry = self._entry_state()
        self._restore_add_draft()

    def _apply_entry_defaults(self):
        prefs = self.preferences
        self.form_sport.setCurrentText(prefs["sport"] or prefs["last_sport"])
        self.form_provider.setCurrentText(prefs["bookmaker"] or prefs["last_bookmaker"])
        self.form_live_status.setCurrentText(prefs["timing"])

    def clear_bet_form(self):
        """Clear fields without changing the saved records."""
        self._attempted_save = False
        self._match_winner_side = None
        self.form_bet.clear()
        self._unlink_fixture()
        self.form_fixture_date.setDate(QDate.currentDate())
        self.form_fixture_query.clear()
        for combo in (self.form_sport, self.form_tournament, self.form_provider,
                      self.form_matchup_team_a, self.form_matchup_team_b):
            combo.setCurrentIndex(-1)
            combo.setCurrentText("")
        self.form_live_status.setCurrentIndex(0)
        self.form_odds.clear()
        self.form_bet_amount.clear()
        self.form_result.setCurrentIndex(0)
        self.form_profit.clear()
        self.form_settlement_note.clear()
        if self.editing_bet_id is None:
            self._apply_entry_defaults()
        self._render_settlement_details()
        self._check_fields()
        self.bet_scroll.verticalScrollBar().setValue(0)
        if self.editing_bet_id is None:
            self._initial_entry = self._entry_state()

    def save_bet(self, *, add_another=False):
        if self._busy or not self._validate_entry():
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
            market, side, period, line, detail = self._market_values()
            if market in {"match_handicap", "maps_total"}:
                if linked.best_of is None:
                    QMessageBox.warning(self, "Validation Error", "Search for this match again to confirm its best-of format before tracking a series map market.")
                    return
                if market == "maps_total" and not total_maps_lines(linked.best_of):
                    QMessageBox.warning(self, "Validation Error", "This series format has no supported total-map lines.")
                    return
            if market and not market_description(linked, market, side, period, line, detail):
                QMessageBox.warning(self, "Validation Error", "Check the outcome and selection details. Use half-lines for totals and handicaps, and whole numbers for rounds.")
                return
            tracking_fields = fixture_metadata(linked, market, side, period, line, detail)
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
                "bet": self.form_bet.text(), "live_status": self.form_live_status.currentData(),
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
            if bet_id is None:
                self.preferences.update(last_sport=resolved["sport"], last_bookmaker=resolved["provider"])
            self._reset_form_to_add_mode()
            if bet_id is not None:
                self._return_to_bets(source_tab)
                self.set_status("Bet updated")
            elif add_another:
                self.show_add_bet_panel()
                self.form_tournament.setFocus()
                self.set_status("Bet saved. Ready for the next bet.")
            else:
                self.show_data_table_panel()
                self.set_status("Bet saved")
        self._start_task(operation, saved)

    def _build_bet_pages(self, layout):
        self.pending_page = BetBrowser(pending=True)
        self.history_page = BetBrowser(pending=False)
        layout.addWidget(self.pending_page, 1)
        layout.addWidget(self.history_page, 1)
        self.pending_page.add.connect(self.show_add_bet_panel)
        self.pending_page.edit.connect(self._edit_pending_bet)
        self.pending_page.settle.connect(self._settle_bet)
        self.history_page.edit.connect(lambda row: self._edit_bet(row, source_tab=1, preserve_result=True))
        self.history_page.export.connect(self._export_history)

        self.btn_check_results = QPushButton("Check results")
        self.btn_check_results.clicked.connect(lambda: self._check_results(False))
        self.btn_review_results = QPushButton("Review results")
        self.btn_review_results.setEnabled(False)
        self.btn_review_results.clicked.connect(self._review_results)
        self.pending_page.header.addWidget(self.btn_check_results)
        self.pending_page.header.addWidget(self.btn_review_results)
        self.chk_auto_check = QCheckBox("Auto-check while open")
        self.chk_auto_check.setToolTip("Checks linked bets in the background. You confirm every result.")
        self.chk_auto_check.toggled.connect(self._toggle_result_checks)
        self.lbl_tracking_summary = caption("")
        self.lbl_tracking_summary.setWordWrap(True)
        self.check_times = caption("No checks yet")
        bar = self.pending_page.tracking_bar
        bar.addWidget(self.chk_auto_check)
        bar.addWidget(self.lbl_tracking_summary, 1)
        bar.addWidget(self.check_times)
        self.clock = QTimer(self)
        self.clock.timeout.connect(self._update_check_times)
        self.clock.start(15000)

    def _update_check_times(self):
        text = "No checks yet"
        if self._last_check:
            text = self._last_check.strftime("Last check %H:%M")
        if self._tracking_timer.isActive():
            delay = max(0, self._tracking_timer.remainingTime())
            due = datetime.now() + timedelta(milliseconds=delay)
            text += due.strftime("   ·   Next %H:%M")
        self.check_times.setText(text)

    def _export_history(self):
        rows = list(self.history_page.rows)
        if self._busy or not rows:
            return
        path, selected = QFileDialog.getSaveFileName(
            self, "Export filtered history", "bet-history", "Excel (*.xlsx);;CSV (*.csv)")
        if not path:
            return
        if not Path(path).suffix:
            extension = ".xlsx"
            if selected.startswith("CSV"):
                extension = ".csv"
            path += extension
            if Path(path).exists() and QMessageBox.question(
                self, "Replace existing file?", f"Replace {Path(path).name}?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
                return
        self._start_task(lambda: export_history(path, rows),
                         lambda _: self.set_status(f"Exported {len(rows)} bets to {path}"),
                         lambda message: QMessageBox.warning(self, "Export failed", message))

    def _return_to_bets(self, source_tab):
        if source_tab == 1:
            self.show_history_panel()
        else:
            self.show_pending_bets_panel()

    def show_history_panel(self):
        self.current_view = "history"
        self._update_nav_buttons(self.btn_history)

    def show_pending_bets_panel(self):
        self.current_view = "pending_bets"
        self._update_nav_buttons(self.btn_pending_bets)
        self._update_check_times()

    def refresh_pending_bets_table(self):
        rows = [r for r in self.all_bets if not r[8]]
        self.btn_pending_bets.setText(f"Pending Bets ({len(rows)})")
        self.pending_page.set_records(rows, self.tracking_metadata, self._result_reviews)
        count = len(self.pending_page.ready)
        label = "Review results"
        if count == 1:
            label = "Review 1 result"
        elif count:
            label = f"Review {count} results"
        elif self._result_reviews:
            label = "View checks"
        self.btn_review_results.setText(label)
        self.btn_review_results.setEnabled(bool(self._result_reviews))
        self.btn_check_results.setEnabled(bool(rows))
        self.chk_auto_check.setEnabled(bool(rows) or self.chk_auto_check.isChecked())
        for button, primary in ((self.btn_review_results, bool(count)), (self.btn_check_results, not count)):
            button.setProperty("primary", primary)
            button.style().unpolish(button)
            button.style().polish(button)
        self._update_check_times()

    def _toggle_result_checks(self, enabled):
        if enabled and not self.result_settings.keys():
            self.chk_auto_check.blockSignals(True)
            self.chk_auto_check.setChecked(False)
            self.chk_auto_check.blockSignals(False)
            QMessageBox.information(self, "Result Tracking", "Configure API keys in Settings → Result Tracking first.")
            return
        if enabled:
            self._update_tracking_interval()
            self._tracking_timer.start()
            self._automatic_result_check()
        else:
            self._tracking_timer.stop()
            self.chk_auto_check.setEnabled(bool(self.pending_page.records))
        self._update_check_times()

    def _update_tracking_interval(self):
        if isinstance(self.result_tracker, ResultTracker):
            self.result_tracker.standard_minutes = self.preferences["normal_minutes"]
            self.result_tracker.fast_minutes = self.preferences["fast_minutes"]
        has_round_bets = any(not row[8] and self.tracking_metadata.get(row[0], {}).get("market_type") in FAST_MARKETS
                             for row in self.all_bets)
        minutes = self.preferences["normal_minutes"]
        if has_round_bets:
            minutes = self.preferences["fast_minutes"]
        interval = minutes * 60 * 1000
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
            self.refresh_pending_bets_table()
            self.lbl_tracking_summary.setText("Configure a results API key to check matches")
            if not automatic:
                QMessageBox.information(self, "Check Results", "Add an API key in Settings → Result Tracking first.")
            return
        metadata = {row[0]: dict(self.tracking_metadata.get(row[0], {})) for row in rows}
        self.lbl_tracking_summary.setText("Checking linked results…")
        def loaded(items):
            self._result_reviews = items
            self._last_check = datetime.now()
            count = sum(bool(item.result) for item in items)
            self.lbl_tracking_summary.setText(f"{len(items)} checked · {count} ready for review")
            self.refresh_pending_bets_table()
            if not automatic:
                self._review_results()
        def failed(message):
            self._result_reviews = []
            self.btn_review_results.setEnabled(False)
            self.lbl_tracking_summary.setText("Result check failed. Try again later.")
            self.refresh_pending_bets_table()
        self._start_task(lambda: self.result_tracker.check(keys, rows, metadata, automatic), loaded, failed)

    def _review_results(self):
        if self._busy:
            return
        pending = {row[0]: row for row in self.all_bets if not row[8]}
        items = [item for item in self._result_reviews if item.bet_id in pending
                 and proposal_matches_bet(item, pending[item.bet_id], self.tracking_metadata.get(item.bet_id, {}))]
        self._result_reviews = items
        if self.pending_page.reviews != {item.bet_id: item for item in items}:
            self.refresh_pending_bets_table()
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
        if self._busy:
            return
        bid = row_data[0]
        expected = expected_bet_fields(row_data, self.tracking_metadata.get(bid, {}))
        choice = choose_settlement(self, row_data)
        if choice is None:
            return
        result, stake = choice
        fields = {}
        if result != "Delete":
            profit = 0.0
            if result != "Void":
                profit = calculate_profit(row_data[6], stake, result)
                fields["bet_amount"] = stake
            fields.update(result=result, profit=profit, settlement_source="manual",
                          settlement_note=None, settled_at=datetime.now(timezone.utc).isoformat())

        def operation():
            if result == "Delete":
                self.db.delete_bet(bid, expected_fields=expected)
            else:
                self.db.update_bet_fields(bid, fields, expected_fields=expected)
            return load_bet_snapshot(self.db)

        def saved(snapshot):
            self._apply_snapshot(snapshot)
            if result == "Delete":
                self.set_status("Bet deleted.")
            else:
                self.set_status(f"Bet settled as {result} · Profit €{profit:.2f}")

        self._start_task(operation, saved)

    def _edit_bet(self, row_data, source_tab: int = 0, preserve_result: bool = False):
        """Open the add-bet form in editable mode for a bet row."""
        # row_data: (id, sport, tournament, matchup, bet,
        #            live_status, odds, bet_amount, result, profit, date_created, provider)
        if self.editing_bet_id is None:
            if self._entry_state() != self._initial_entry:
                self._add_draft = self._entry_state()
        elif self.editing_bet_id == row_data[0] and self._entry_state() != self._initial_entry:
            self.current_view = "add_bet"
            self._update_nav_buttons(self.btn_add_bet)
            return
        elif not self._confirm_discard():
            return
        self.clear_bet_form()
        self.btn_clear_bet.hide()
        self.editing_bet_id = row_data[0]
        self._editing_original = row_data
        self._editing_metadata = dict(self.tracking_metadata.get(row_data[0], {}))
        self._match_winner_side = None
        self.editing_bet_source_tab = source_tab
        self.current_view = "add_bet"
        self._update_nav_buttons(self.btn_add_bet)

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
        if self._match_winner_side is None:
            self.form_market_type.setCurrentText("Custom bet")
            self.form_bet.setText(str(row_data[4]))
        self._show_pick_controls()
        idx = self.form_live_status.findData(str(row_data[5]).strip().upper())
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
            self.form_profit.clear()
            if recorded_profit is not None:
                self.form_profit.setText(f"Profit  €{recorded_profit:.2f}")
        else:
            self.form_result.setCurrentIndex(0)  # keep as Pending
            self.form_profit.clear()

        metadata = self._editing_metadata
        fixture = linked_fixture(metadata)
        if fixture is not None:
            if metadata_describes_bet(row_data, metadata):
                self._select_fixture(fixture, metadata)
            elif not metadata.get("market_type") and metadata_describes_fixture(row_data, metadata):
                self._select_fixture(fixture, metadata)
            else:
                self.lbl_fixture_link.show()
                self.lbl_fixture_link.setText("Previous match link no longer matches this bet. Choose a match again to track it.")
        self.form_settlement_note.setText(str(metadata.get("settlement_note") or ""))
        self._render_settlement_details()
        self._initial_entry = self._entry_state()

    def _edit_pending_bet(self, row_data):
        self._edit_bet(row_data, source_tab=0, preserve_result=False)

    def dismiss_changes_panel(self):
        """Hide the changes notification panel"""
        self._has_changes = False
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
        sport = escape(str(change['sport']))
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
        self._has_changes = bool(changes)
        if not changes:
            self.changes_panel.hide()
            return
        
        self._changes = changes
        self.changes_title.setText(f"{len(changes)} historical odds updated")
        self.changes_panel.setVisible(self.current_view == "table")

    def _view_changes(self):
        dialog = QDialog(self)
        dialog.setWindowTitle("Historical odds updates")
        dialog.resize(640, 480)
        layout = QVBoxLayout(dialog)
        text = QTextBrowser()
        text.setHtml(self._format_changes_message(self._changes))
        layout.addWidget(text)
        close = QPushButton("Close")
        close.clicked.connect(dialog.accept)
        layout.addWidget(close, 0, Qt.AlignmentFlag.AlignRight)
        dialog.exec()
        dialog.deleteLater()

    def _set_busy(self, busy):
        self._busy = busy
        self.set_controls_enabled(not busy)
        for widget in (*self._nav_buttons, self.btn_settings, self.add_bet_panel,
                       self.pending_page, self.history_page):
            widget.setEnabled(not busy)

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
                self.last_sync.setText(datetime.now().strftime("Last sync  %H:%M:%S"))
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
        if sport in cache:
            self._apply_filters()
        else:
            self.fill_table([], self.bettype_combo.currentText())
            self.recompute_comparison_inline()
        if self.current_view == "statistics":
            self._update_statistics_panel_content()
        self.refresh_pending_bets_table()
        self.history_page.set_records([r for r in records if r[8]], self.tracking_metadata, [])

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
