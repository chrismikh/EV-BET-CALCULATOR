import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import threading
import time
import unittest
from unittest.mock import patch

from PyQt6.QtCore import QDate, Qt
from PyQt6.QtWidgets import QApplication, QLabel, QPushButton, QComboBox, QDialogButtonBox
import requests

from src import main_window as mw
from src.data_processing import load_bet_snapshot
from src.database import DatabaseManager
from tests.helpers import Auth, MemorySession, bet

APP = QApplication.instance() or QApplication([])


def wait_until(predicate, seconds=5):
    deadline = time.monotonic() + seconds
    while not predicate():
        APP.processEvents()
        if time.monotonic() >= deadline:
            raise AssertionError("Background operation did not finish")
        time.sleep(0.002)
    APP.processEvents()


class UITests(unittest.TestCase):
    def setUp(self):
        self.session = MemorySession()
        self.db = DatabaseManager(Auth(), self.session)
        self.win = mw.MainWindow(self.db)
        self.messages = []
        self.patches = [patch.object(mw.QMessageBox, name,
                        side_effect=lambda *args: self.messages.append(args))
                        for name in ("information", "warning", "critical")]
        for item in self.patches:
            item.start()

    def tearDown(self):
        wait_until(lambda: not self.win._jobs)
        self.win.close()
        self.win.deleteLater()
        APP.processEvents()
        for item in self.patches:
            item.stop()

    def publish(self):
        self.win._apply_snapshot(load_bet_snapshot(self.db, True))

    def card(self, title):
        return self.win.stats_cards[title][0].text()

    def test_construction_and_browsing_are_offline(self):
        self.win.show_statistics_panel()
        self.win.show_pending_bets_panel()
        self.win.show_add_bet_panel()
        self.assertFalse(self.session.calls)

    def test_empty_statistics_and_zero_match_search(self):
        self.win.show_statistics_panel()
        self.assertEqual(self.win._statistics_snapshot["overall"]["total_bets"], 0)
        self.session.docs["a"] = bet()
        self.publish()
        self.win.stats_search_filter.setText("does not exist")
        self.win._update_statistics_panel_content()
        self.assertEqual(self.win._statistics_snapshot["overall"]["total_bets"], 0)
        self.assertEqual(self.win.stats_table.rowCount(), 0)

    def test_statistics_cards_follow_filters(self):
        self.session.docs = {"a": bet(), "b": bet(sport="LoL", tournament="Worlds", result="Lose", profit=-10)}
        self.publish()
        self.win.show_statistics_panel()
        self.assertEqual(self.win._statistics_snapshot["overall"]["total_bets"], 2)
        self.win.stats_sport_filter.setCurrentText("CS2")
        self.win._update_statistics_panel_content()
        self.assertEqual(self.win._statistics_snapshot["overall"]["total_bets"], 1)
        self.assertEqual(self.card("Total profit"), "+€10.00")
        self.win.stats_sport_filter.setCurrentText("LoL")
        self.win._update_statistics_panel_content()
        self.assertEqual(self.card("Total profit"), "−€10.00")

    def test_switching_sport_clears_incompatible_tournament(self):
        self.session.docs = {"a": bet(), "b": bet(sport="LoL", tournament="Worlds")}
        self.publish()
        self.win.show_statistics_panel()
        self.win.stats_sport_filter.setCurrentText("CS2")
        self.win._update_statistics_panel_content()
        self.win.stats_tournament_filter.setCurrentText("IEM")
        self.win.stats_sport_filter.setCurrentText("LoL")
        self.win._update_statistics_panel_content()
        self.assertEqual(self.win.stats_tournament_filter.currentText(), "All Tournaments")
        self.assertEqual(self.win._statistics_snapshot["overall"]["total_bets"], 1)

    def test_snapshot_refreshes_active_views_and_provider_options(self):
        self.session.docs["a"] = bet()
        self.publish()
        self.win.show_pending_bets_panel()
        self.session.docs["b"] = bet(result="", profit=0, provider="P2")
        self.session.docs["d"] = bet(provider="P2")
        self.publish()
        self.assertEqual(self.win.btn_pending_bets.text(), "Pending Bets (1)")
        self.assertGreaterEqual(self.win.provider_combo.findText("P2"), 0)
        self.win.show_statistics_panel()
        self.session.docs["c"] = bet(sport="LoL")
        self.publish()
        self.assertEqual(self.win._statistics_snapshot["overall"]["total_bets"], 4)
        self.assertGreaterEqual(self.win.stats_sport_filter.findText("LoL"), 0)

    def test_empty_snapshot_clears_comparison_and_history(self):
        self.session.docs["a"] = bet()
        self.publish()
        self.win.entry_odds_a.setText("2")
        self.win.entry_odds_b.setText("2")
        self.win.show_pending_bets_panel()
        self.assertEqual(len(self.win.history_page.rows), 1)
        self.session.docs.clear()
        self.publish()
        self.assertFalse(self.win.odds_index)
        self.assertFalse(self.win.current_rows)
        self.assertEqual(self.win.table.rowCount(), 0)
        self.assertEqual(self.win.history_page.table.rowCount(), 0)
        self.assertIn("No settled", self.win.card_a.message.text())
        self.assertEqual(self.win.card_a.ev.text(), "—")

    def test_failed_async_refresh_preserves_visible_data(self):
        self.session.docs["a"] = bet()
        self.publish()
        with patch.object(self.session, "request", side_effect=requests.Timeout("offline")):
            self.win.refresh_data(force=True, force_network=True)
            wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.win.table.rowCount(), 1)
        self.assertTrue(self.win.data_cache)
        self.assertTrue(any("offline" in str(message) for message in self.messages))

    def test_edit_settled_bet_saves_all_fields_and_consistent_profit(self):
        self.session.docs["a"] = bet()
        self.publish()
        self.win._edit_bet(self.win.all_bets[0], source_tab=1, preserve_result=True)
        self.win.form_odds.setText("3.1234")
        self.win.form_bet_amount.setText("20")
        self.win.form_tournament.setCurrentText("PGL")
        self.win.form_provider.setCurrentText("P2")
        with patch.object(mw, "review_bet_names", side_effect=lambda parent, reviews: {
            field: value for field, (_, value, _) in reviews.items()
        }):
            self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        saved = self.session.docs["a"]
        self.assertEqual(saved["odds"], 3.1234)
        self.assertEqual(saved["bet_amount"], 20)
        self.assertEqual(saved["profit"], 42.47)
        self.assertEqual(saved["tournament"], "PGL")
        self.assertEqual(saved["provider"], "P2")

    def test_edit_pending_can_clear_stake_and_reopen_settled(self):
        self.session.docs["a"] = bet(odds=1.9876)
        self.publish()
        self.win._edit_bet(self.win.all_bets[0], source_tab=1, preserve_result=True)
        self.assertEqual(self.win.form_odds.text(), "1.9876")
        self.win.form_result.setCurrentText("(Pending)")
        self.win.form_bet_amount.clear()
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs["a"]["result"], "")
        self.assertEqual(self.session.docs["a"]["profit"], 0)
        self.assertEqual(self.session.docs["a"]["bet_amount"], 0)

    def test_quick_settlement_persists_prompted_stake(self):
        self.session.docs["a"] = bet(result="", profit=0, bet_amount=0)
        self.publish()
        def click_win(dialog):
            next(button for button in dialog.findChildren(QPushButton) if button.text() == "Win").click()
            dialog.stake.setText("20")
            dialog.confirm.click()
            return dialog.result()
        with patch.object(mw.QDialog, "exec", click_win):
            self.win._settle_bet(self.win.all_bets[0])
            wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs["a"]["bet_amount"], 20)
        self.assertEqual(self.session.docs["a"]["profit"], 20)

    def test_invalid_form_does_not_start_a_write(self):
        self.win.show_add_bet_panel()
        for widget, value in ((self.win.form_sport, "CS2"), (self.win.form_tournament, "IEM"),
                              (self.win.form_provider, "P"), (self.win.form_matchup_team_a, "A")):
            widget.setCurrentText(value)
        self.win.form_bet.setText("A")
        for value in ("nan", "inf", "0.5"):
            self.win.form_odds.setText(value)
            self.win.save_bet()
        self.assertFalse(self.session.calls)
        self.assertFalse(self.win._jobs)

    def test_ev_uses_full_precision_after_toggle(self):
        self.win.fill_table([(3.0, 1/3, 2/3, 72, 72)], "Live")
        before = self.win.table.item(0, 3).text()
        self.win.bettype_combo.setCurrentText("Pre-match")
        self.win.bettype_combo.setCurrentText("Live")
        self.assertEqual(self.win.table.item(0, 3).text(), before)

    def test_pending_cards_are_paginated(self):
        self.session.docs = {str(i): bet(result="", profit=0) for i in range(23)}
        self.publish()
        self.win.show_pending_bets_panel()
        self.win.pending_page.cards_toggle.click()
        self.assertEqual(self.win.pending_page.grid.count(), 10)
        self.assertIn("1-10 of 23", self.win.pending_page.range.text())
        self.win.pending_page.move_page(2)
        self.assertEqual(self.win.pending_page.grid.count(), 3)
        self.assertFalse(self.win.pending_page.next.isEnabled())

    def test_statistics_search_is_debounced_and_reuses_parsed_records(self):
        self.session.docs["a"] = bet()
        self.publish()
        self.win.show_statistics_panel()
        prepared = self.win._prepared_statistics_records
        self.win.stats_search_filter.setText("A")
        self.win.stats_search_filter.setText("B")
        self.assertTrue(self.win._statistics_timer.isActive())
        self.assertEqual(self.win._statistics_timer.interval(), 200)
        wait_until(lambda: not self.win._statistics_timer.isActive())
        self.assertIs(self.win._prepared_statistics_records, prepared)

    def test_network_runs_off_ui_thread_and_close_does_not_wait(self):
        entered, release = threading.Event(), threading.Event()
        real_request = self.session.request
        def slow_request(*args, **kwargs):
            entered.set()
            release.wait(3)
            return real_request(*args, **kwargs)
        with patch.object(self.session, "request", side_effect=slow_request):
            self.win.refresh_data(force=True, force_network=True)
            wait_until(entered.is_set)
            start = time.monotonic()
            self.win.close()
            self.assertLess(time.monotonic() - start, 0.2)
            self.assertTrue(self.win._close_when_idle)
            release.set()
            wait_until(lambda: not self.win._jobs)
        self.assertNotEqual(self.session.calls[0][3], threading.get_ident())
        self.assertTrue(self.session.closed)


    def test_historical_odds_single_two_missing_and_prematch_samples(self):
        self.session.docs = {
            "a": bet(odds=5.4, profit=44),
            "b": bet(odds=5.4, profit=44),
            "c": bet(odds=5.4, result="Lose", profit=-10),
            "d": bet(odds=5.4, live_status="NOT LIVE"),
            "e": bet(odds=1.9876),
        }
        self.publish()
        self.win.entry_odds_a.setText("5,40")
        a, b = self.win.card_a, self.win.card_b
        self.assertEqual(a.break_even.text(), "18.52%")
        self.assertEqual(a.historical.text(), "66.67%")
        self.assertEqual(a.ev.text(), "+14.72%")
        self.assertIn("3 bets", a.message.text())
        self.win.entry_odds_b.setText("5.41")
        self.assertIn("No settled", b.message.text())
        self.assertIn("3 bets", a.message.text())
        self.win.entry_odds_b.setText("invalid")
        self.assertIn("Enter decimal odds", b.message.text())
        self.assertIn("3 bets", a.message.text())
        self.win.entry_odds_a.clear()
        self.win.entry_odds_b.setText("1.9876")
        self.assertEqual(b.key, 1.9876)
        self.assertIn("1 bet", b.message.text())
        row = next(i for i in range(self.win.table.rowCount()) if self.win.table.item(i, 0).text() == "5.40")
        self.assertEqual(self.win.table.item(row, 4).text(), "3")
        self.win.bettype_combo.setCurrentText("Pre-match")
        row = next(i for i in range(self.win.table.rowCount()) if self.win.table.item(i, 0).text() == "5.40")
        self.assertEqual(self.win.table.horizontalHeaderItem(4).text(), "Pre-match sample")
        self.assertEqual(self.win.table.item(row, 4).text(), "1")
        self.assertIn("No settled pre-match", b.message.text())

    def test_roi_uses_recorded_profits_valid_stakes_and_all_dates(self):
        self.session.docs = {
            "a": bet(odds=4, bet_amount=10, profit=30, date_created=""),
            "b": bet(result="Lose", bet_amount=90, profit=-90),
            "c": bet(profit=5, bet_amount=None, date_created="unknown"),
            "d": bet(profit=None),
            "e": bet(profit=2, bet_amount=0),
            "f": bet(result="", profit=123, bet_amount=100),
        }
        # A truly absent profit must also remain absent through storage.
        self.session.docs["d"].pop("profit")
        self.publish()
        self.win.show_statistics_panel()
        self.assertEqual(self.win.stats_range.currentText(), "All time")
        self.assertEqual(self.win._statistics_snapshot["overall"]["total_bets"], 6)
        self.assertEqual(self.card("Total profit"), "−€53.00")
        self.assertEqual(self.card("Settled ROI"), "-60.0%")
        subtitle = self.win.stats_cards["Settled ROI"][1].text()
        self.assertIn("2 of 5", subtitle)
        self.assertEqual(self.win._statistics_snapshot["sports"]["CS2"]["roi"], -0.6)
        self.win.stats_from_date_filter.setDate(QDate(2026, 11, 1))
        self.win.stats_to_date_filter.setDate(QDate(2026, 11, 30))
        self.win.stats_range.setCurrentText("Custom")
        self.win._update_statistics_panel_content()
        self.assertEqual(self.win._statistics_snapshot["overall"]["total_bets"], 4)
        self.assertEqual(self.card("Settled ROI"), "-100.0%")
        self.win.stats_scope_filter.setCurrentText("Pending Bets")
        self.win._update_statistics_panel_content()
        self.assertEqual(self.card("Settled ROI"), "—")
        self.assertEqual(self.card("Total profit"), "€0.00")
        self.win._reset_statistics_filters()
        self.assertEqual(self.win._statistics_snapshot["overall"]["total_bets"], 6)

    def test_autocomplete_correction_cancel_and_match_winner(self):
        self.session.docs = {
            "a": bet(sport="CStwo", tournament="IEM", matchup="Natus Vincere vs Team Vitality",
                     bet="Match: Natus Vincere", provider="BetBy"),
            "b": bet(sport="CStwo", tournament="PGL Copenhagen", matchup="Natus Vincere VS FURIA",
                     bet="Match: Natus Vincere", provider="Rainbet", result="", profit=0),
            "c": bet(sport="LoL", tournament="Worlds", matchup="T1 vs Gen.G"),
        }
        self.publish()
        self.win.show_add_bet_panel()
        self.win.form_sport.setCurrentText("CS2")
        self.assertGreaterEqual(self.win.form_tournament.findText("PGL Copenhagen"), 0)
        self.assertEqual(self.win.form_tournament.findText("Worlds"), -1)
        self.assertGreaterEqual(self.win.form_matchup_team_a.findText("Team Vitality"), 0)
        self.assertGreaterEqual(self.win.form_matchup_team_b.findText("FURIA"), 0)
        self.assertGreaterEqual(self.win.form_provider.findText("Rainbet"), 0)
        self.assertEqual(self.win.form_matchup_team_a.completer().filterMode(), Qt.MatchFlag.MatchContains)
        self.win.form_tournament.setCurrentText("IME")
        self.win.form_provider.setCurrentText("betby")
        self.win.form_matchup_team_a.setCurrentText("Natus Vincere")
        self.win.form_matchup_team_b.setCurrentText(" team  vitality ")
        self.win.btn_pick_team_b.click()
        self.win.form_odds.setText("1,85")
        prior_docs = dict(self.session.docs)
        before_calls = len(self.session.calls)

        def cancel_review(dialog):
            choice = dialog.findChild(QComboBox)
            self.assertGreaterEqual(choice.findData("IEM"), 0)
            self.assertFalse(dialog.findChild(QDialogButtonBox).button(QDialogButtonBox.StandardButton.Ok).isEnabled())
            return 0

        with patch.object(mw.QDialog, "exec", cancel_review):
            self.win.save_bet()
        self.assertEqual(len(self.session.calls), before_calls)
        self.assertEqual(self.win.form_tournament.currentText(), "IME")
        self.assertEqual(self.session.docs, prior_docs)

        def choose_saved_name(dialog):
            choice = dialog.findChild(QComboBox)
            choice.setCurrentIndex(choice.findData("IEM"))
            self.assertTrue(dialog.findChild(QDialogButtonBox).button(QDialogButtonBox.StandardButton.Ok).isEnabled())
            return 1

        with patch.object(mw.QDialog, "exec", choose_saved_name):
            self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        key = (set(self.session.docs) - set(prior_docs)).pop()
        saved = self.session.docs[key]
        self.assertEqual(saved["sport"], "CStwo")
        self.assertEqual(saved["tournament"], "IEM")
        self.assertEqual(saved["provider"], "BetBy")
        self.assertEqual(saved["matchup"], "Natus Vincere vs Team Vitality")
        self.assertEqual(saved["bet"], "Match: Team Vitality")
        self.assertEqual(saved["odds"], 1.85)
        self.assertEqual({key: self.session.docs[key] for key in prior_docs}, prior_docs)

    def test_confirm_new_names_custom_bet_and_refresh_preserves_draft(self):
        self.session.docs["a"] = bet()
        self.publish()
        self.win.show_add_bet_panel()
        self.win.form_sport.setCurrentText("CS2")
        self.win.form_tournament.setCurrentText("New Tournament")
        self.win.form_provider.setCurrentText("P1")
        self.win.form_matchup_team_a.setCurrentText("A")
        self.win.form_matchup_team_b.setCurrentText("B")
        self.win.btn_pick_team_a.click()
        self.win.form_matchup_team_a.setCurrentText("New Team")
        self.assertEqual(self.win.form_bet.text(), "Match: New Team")
        self.win.form_bet.setText("Map handicap -2.5")
        self.win.form_odds.setText("2.50")
        self.publish()
        self.assertEqual(self.win.form_tournament.currentText(), "New Tournament")
        self.assertEqual(self.win.form_bet.text(), "Map handicap -2.5")

        def keep_names(dialog):
            for choice in dialog.findChildren(QComboBox):
                choice.setCurrentIndex(choice.count() - 1)
            return 1

        with patch.object(mw.QDialog, "exec", keep_names):
            self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        saved = next(data for key, data in self.session.docs.items() if key != "a")
        self.assertEqual(saved["tournament"], "New Tournament")
        self.assertEqual(saved["matchup"], "New Team vs B")
        self.assertEqual(saved["bet"], "Map handicap -2.5")

    def test_metadata_edit_preserves_legacy_profit_and_matchup(self):
        self.session.docs["a"] = bet(matchup="A VS B", profit=3.23)
        self.publish()
        self.win._edit_bet(self.win.all_bets[0], source_tab=1, preserve_result=True)
        self.win.form_bet.setText("Map: B")
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs["a"]["profit"], 3.23)
        self.assertEqual(self.session.docs["a"]["matchup"], "A VS B")
        self.assertEqual(self.session.docs["a"]["bet"], "Map: B")

    def test_metadata_edit_does_not_invent_missing_financials(self):
        self.session.docs["a"] = bet()
        self.session.docs["a"].pop("profit")
        self.session.docs["a"].pop("bet_amount")
        self.publish()
        self.win._edit_bet(self.win.all_bets[0], source_tab=1, preserve_result=True)
        self.win.form_bet.setText("Map: B")
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        self.assertNotIn("profit", self.session.docs["a"])
        self.assertNotIn("bet_amount", self.session.docs["a"])
        self.assertEqual(self.session.docs["a"]["bet"], "Map: B")
