import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import threading
import time
import unittest
from unittest.mock import patch

from PyQt6.QtWidgets import QApplication, QLabel, QPushButton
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

    def card(self, index):
        return self.win.stats_card_grid.itemAt(index).widget().findChild(QLabel, "StatValue").text()

    def test_construction_and_browsing_are_offline(self):
        self.win.show_statistics_panel()
        self.win.show_pending_bets_panel()
        self.win.show_add_bet_panel()
        self.assertFalse(self.session.calls)

    def test_empty_statistics_and_zero_match_search(self):
        self.win.show_statistics_panel()
        self.assertEqual(self.card(0), "0")
        self.session.docs["a"] = bet()
        self.publish()
        self.win.stats_search_filter.setText("does not exist")
        self.win._update_statistics_panel_content()
        self.assertEqual(self.card(0), "0")
        self.assertEqual(self.win.stats_tree.topLevelItemCount(), 0)

    def test_statistics_cards_follow_filters(self):
        self.session.docs = {"a": bet(), "b": bet(sport="LoL", tournament="Worlds", result="Lose", profit=-10)}
        self.publish()
        self.win.show_statistics_panel()
        self.assertEqual(self.card(0), "2")
        self.win.stats_sport_filter.setCurrentText("CS2")
        self.win._update_statistics_panel_content()
        self.assertEqual(self.card(0), "1")
        self.assertEqual(self.card(3), "+10.00")
        self.win.stats_sport_filter.setCurrentText("LoL")
        self.win._update_statistics_panel_content()
        self.assertEqual(self.card(3), "-10.00")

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
        self.assertEqual(self.card(0), "1")

    def test_snapshot_refreshes_active_views_and_provider_options(self):
        self.session.docs["a"] = bet()
        self.publish()
        self.win.show_pending_bets_panel()
        self.session.docs["b"] = bet(result="", profit=0, provider="P2")
        self.session.docs["d"] = bet(provider="P2")
        self.publish()
        self.assertEqual(self.win.lbl_pending_count.text(), "1 pending bet(s)")
        self.assertGreaterEqual(self.win.provider_combo.findText("P2"), 0)
        self.win.show_statistics_panel()
        self.session.docs["c"] = bet(sport="LoL")
        self.publish()
        self.assertEqual(self.card(0), "4")
        self.assertGreaterEqual(self.win.stats_sport_filter.findText("LoL"), 0)

    def test_empty_snapshot_clears_comparison_and_history(self):
        self.session.docs["a"] = bet()
        self.publish()
        self.win.entry_odds_a.setText("2")
        self.win.entry_odds_b.setText("2")
        self.win.show_pending_bets_panel()
        self.assertEqual(len(self.win.settled_history_rows), 1)
        self.session.docs.clear()
        self.publish()
        self.assertFalse(self.win.odds_index)
        self.assertFalse(self.win.current_rows)
        self.assertEqual(self.win.table.rowCount(), 0)
        self.assertEqual(self.win.settled_history_table.rowCount(), 0)
        self.assertNotIn("EV:", self.win.compare_result.text())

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
            return 1
        with patch.object(mw.QDialog, "exec", click_win), patch.object(mw.QInputDialog, "getDouble", return_value=(20.0, True)):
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
        self.win.bettype_combo.setCurrentText("Not Live")
        self.win.bettype_combo.setCurrentText("Live")
        self.assertEqual(self.win.table.item(0, 3).text(), before)

    def test_pending_cards_are_paginated(self):
        self.session.docs = {str(i): bet(result="", profit=0) for i in range(23)}
        self.publish()
        self.win.show_pending_bets_panel()
        self.assertEqual(self.win.pending_cards_layout.count(), 10)
        self.assertIn("1-10 of 23", self.win.lbl_pending_page.text())
        self.win._change_pending_page(2)
        self.assertEqual(self.win.pending_cards_layout.count(), 3)
        self.assertFalse(self.win.btn_pending_next.isEnabled())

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
