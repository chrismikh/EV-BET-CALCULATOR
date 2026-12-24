import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from dataclasses import replace
from datetime import datetime, timedelta, timezone
import threading
import unittest
from unittest.mock import patch

from PyQt6.QtCore import QDate
from PyQt6.QtWidgets import QPushButton

from src import main_window as mw
from src.data_processing import load_bet_snapshot
from src.database import DatabaseManager
from src.result_providers import Fixture, FixtureResult
from src.result_tracker import fixture_metadata, market_description
from tests.helpers import Auth, MemorySession, bet
from tests.test_ui import APP, wait_until


class FakeSettings:
    def __init__(self):
        self.api_keys = {"cito": "offline-test"}

    def keys(self):
        return dict(self.api_keys)


class FakeProvider:
    def __init__(self, fixture):
        self.fixture = fixture
        self.searches = []
        self.checks = []
        self.fail = False

    def supports(self, sport):
        return True

    def search_fixtures(self, sport, date, query):
        self.searches.append(threading.get_ident())
        return [self.fixture]

    def fetch_result(self, fixture):
        self.checks.append((fixture.fixture_id, threading.get_ident()))
        if self.fail:
            raise RuntimeError("private API error offline-test")
        return FixtureResult(fixture, "finished", (1, 2), {1: (13, 9), 2: (10, 13)})


class TrackingUITests(unittest.TestCase):
    def setUp(self):
        self.session = MemorySession()
        self.db = DatabaseManager(Auth(), self.session)
        self.settings = FakeSettings()
        start = (datetime.now(timezone.utc) - timedelta(days=1)).isoformat()
        self.fixture = Fixture("cito", "fixture-1", "cs2", "IEM", "A", "B", "1", "2", start)
        self.provider = FakeProvider(self.fixture)
        self.provider_patch = patch("src.result_tracker.build_providers", return_value={"cito": self.provider})
        self.provider_patch.start()
        self.messages = []
        self.message_patches = [patch.object(mw.QMessageBox, name,
                                 side_effect=lambda *args: self.messages.append(args))
                                for name in ("information", "warning", "critical")]
        for item in self.message_patches:
            item.start()
        self.win = mw.MainWindow(self.db, result_settings=self.settings)

    def tearDown(self):
        wait_until(lambda: not self.win._jobs)
        self.win.close()
        self.win.deleteLater()
        APP.processEvents()
        self.provider_patch.stop()
        for item in self.message_patches:
            item.stop()

    def publish(self):
        self.win._apply_snapshot(load_bet_snapshot(self.db, True))

    def tracked(self, fixture=None, market="match_winner", side="b", period=None, line=None, **changes):
        if fixture is None:
            fixture = self.fixture
        data = bet(sport="CStwo", tournament=fixture.tournament, matchup=f"{fixture.team_a} vs {fixture.team_b}",
                   bet=market_description(fixture, market, side, period, line), result="", profit=0)
        data.update(fixture_metadata(fixture, market, side, period, line))
        data.update(changes)
        return data

    def check(self):
        with patch.object(mw, "review_results", return_value=[]):
            self.win._check_results(False)
            wait_until(lambda: not self.win._jobs)
        return {item.bet_id: item for item in self.win._result_reviews}

    def test_manual_entry_and_draft_navigation(self):
        w = self.win
        self.session.docs["history"] = bet()
        self.publish()
        w.show()
        w.btn_add_bet.click()
        APP.processEvents()
        self.assertFalse(w.history_controls.isVisible())
        self.assertFalse(w.form_fixture_date.isVisible())
        self.assertFalse(w.btn_pick_team_a.isVisible())
        self.assertFalse(w.form_profit.isVisible())
        self.assertEqual(w.form_live_status.currentData(), "NOT LIVE")
        w.form_sport.setCurrentText("CS2")
        w.form_tournament.setCurrentText("IEM")
        w.form_matchup_team_a.setCurrentText("A")
        w.form_matchup_team_b.setCurrentText("B")
        self.assertEqual(w.btn_pick_team_a.text(), "A wins")
        w.btn_pick_team_a.click()
        w.form_provider.setCurrentText("P1")
        w.form_odds.setText("1,75")
        w.form_bet_amount.setText("10")
        self.assertIn("17.50", w.potential.text())
        self.assertIn("7.50", w.potential.text())
        draft = w._entry_state()
        w.btn_add_bet.click()
        w.btn_data_table.click()
        self.assertTrue(w.history_controls.isVisible())
        w.btn_add_bet.click()
        self.assertEqual(w._entry_state(), draft)
        w.show_pending_bets_panel()
        w._edit_bet(w.all_bets[0], source_tab=1, preserve_result=True)
        self.assertEqual(w.form_live_status.currentData(), "LIVE")
        w.btn_cancel_bet.click()
        w.btn_add_bet.click()
        self.assertEqual(w._entry_state(), draft)
        self.assertTrue(w.btn_pick_team_a.isChecked())
        w.btn_save_bet.click()
        wait_until(lambda: not w._jobs)
        saved = next(data for key, data in self.session.docs.items() if key != "history")
        self.assertEqual(saved["live_status"], "NOT LIVE")
        self.assertEqual(saved["bet"], "Match: A")
        self.assertFalse(w.form_bet.text())

    def test_search_requirements_validation_and_clear(self):
        w = self.win
        self.settings.api_keys.clear()
        w.show()
        w.show_add_bet_panel()
        w.btn_lookup.click()
        self.assertFalse(w.btn_search_fixture.isVisible())
        self.assertIn("Settings", w.lookup_hint.text())
        w.btn_manual.click()
        w.form_odds.setText("0.5")
        self.assertTrue(w.form_odds.property("invalid"))
        w.btn_save_bet.click()
        self.assertTrue(w.form_sport.property("invalid"))
        w.form_sport.setCurrentText("CS2")
        self.assertFalse(w.form_sport.property("invalid"))
        with patch.object(mw.QMessageBox, "question", return_value=mw.QMessageBox.StandardButton.Cancel):
            w.btn_clear_bet.click()
        self.assertEqual(w.form_odds.text(), "0.5")
        with patch.object(mw.QMessageBox, "question", return_value=mw.QMessageBox.StandardButton.Discard):
            w.btn_clear_bet.click()
        self.assertFalse(w.form_odds.text())
        self.assertFalse(w.form_feedback.text())
        self.assertFalse(self.session.calls)

    def test_link_replacement_and_market_switches(self):
        w = self.win
        w.show()
        w.show_add_bet_panel()
        w.form_matchup_team_a.setCurrentText("Old team")
        w.btn_pick_team_a.click()
        w.btn_lookup.click()
        self.assertTrue(w.form_fixture_date.isVisible())
        self.assertFalse(w.form_tournament.isVisible())
        self.assertFalse(w._validate_entry())
        w._select_fixture(replace(self.fixture, best_of=3))
        self.assertFalse(w.form_bet.text())
        self.assertFalse(w.form_matchup_team_a.isVisible())
        w.btn_pick_team_a.click()
        self.assertEqual(w.form_bet.text(), "Match: A")
        w.form_market_type.setCurrentIndex(w.form_market_type.findData("map_handicap"))
        w.form_market_line.setCurrentIndex(1)
        self.assertFalse(w.btn_pick_team_b.isVisible())
        w.btn_pick_team_b.click()
        self.assertEqual(w.form_market_type.currentData(), "map_handicap")
        w.btn_change_fixture.click()
        self.assertFalse(w._validate_entry())
        w._select_fixture(replace(self.fixture, fixture_id="second", team_a="X", team_b="Y"))
        self.assertFalse(w.form_bet.text())
        self.assertIsNone(w.form_market_side.currentData())
        w.form_market_type.setCurrentText("Custom bet")
        self.assertTrue(w.form_bet.isVisible())
        self.assertFalse(w.form_market_side.isVisible())
        self.assertFalse(w.form_market_line.isVisible())
        self.assertFalse(w.form_market_period.isVisible())

    def test_linked_draft_restored_after_edit_and_short_window(self):
        w = self.win
        self.session.docs["pending"] = bet(result="", profit=0)
        self.publish()
        w.resize(1150, 600)
        w.show()
        w.show_add_bet_panel()
        w._select_fixture(replace(self.fixture, best_of=3))
        w.form_market_type.setCurrentIndex(w.form_market_type.findData("map_total"))
        w.form_market_line.setEditText("37.5")
        w.form_market_period.setCurrentIndex(2)
        w.form_market_side.setCurrentIndex(2)
        w.form_result.setCurrentText("Win")
        w.form_settlement_note.setText("Example")
        draft = w._entry_state()
        w._edit_pending_bet(w.all_bets[0])
        w.btn_cancel_bet.click()
        w.show_add_bet_panel()
        APP.processEvents()
        self.assertEqual(w._entry_state(), draft)
        self.assertEqual(w.bet_scroll.horizontalScrollBar().maximum(), 0)
        self.assertTrue(w.btn_save_bet.isVisible())
        self.assertFalse(w.bet_scroll.isAncestorOf(w.btn_save_bet))
        self.assertTrue(w.form_settlement_note.isVisible())
        self.assertIn("37.5", w.form_bet.text())

    def test_three_way_draw_and_custom_entry(self):
        w = self.win
        w.show_add_bet_panel()
        w._select_fixture(replace(self.fixture, sport="football", provider="oddspapi"))
        self.assertFalse(w.btn_pick_draw.isHidden())
        w.btn_pick_draw.click()
        self.assertEqual(w.form_market_side.currentData(), "draw")
        self.assertTrue(w.form_bet.text())
        w.form_market_type.setCurrentText("Custom bet")
        self.assertFalse(w.form_bet.text())
        self.assertFalse(w.form_bet.isReadOnly())
        w.form_bet.setText("First goal")
        w.btn_unlink_fixture.click()
        self.assertEqual(w.form_bet.text(), "First goal")
        self.assertEqual(w.form_market_type.currentText(), "Custom bet")
        self.assertTrue(w.btn_pick_draw.isHidden())

    def test_explicit_lookup_save_reload_relink_and_unlink(self):
        self.session.docs["history"] = bet(sport="CStwo")
        original = dict(self.session.docs["history"])
        self.publish()
        self.win.show_add_bet_panel()
        self.win.form_sport.setCurrentText("CS2")
        scheduled = datetime.fromisoformat(self.fixture.scheduled_start).astimezone().date()
        self.win.form_fixture_date.setDate(QDate(scheduled.year, scheduled.month, scheduled.day))
        with patch.object(mw, "choose_fixture", return_value=self.fixture):
            self.win._search_fixture()
            wait_until(lambda: not self.win._jobs)
        self.assertNotEqual(self.provider.searches[0], threading.get_ident())
        self.assertEqual(self.win.form_sport.currentText(), "CStwo")
        self.assertFalse(self.win.form_matchup_team_a.isEnabled())
        self.assertEqual(self.win.form_market_type.findData("match_1x2"), -1)
        self.win.form_market_type.setCurrentIndex(self.win.form_market_type.findData("map_winner"))
        self.win.form_market_period.setCurrentIndex(self.win.form_market_period.findData(2))
        self.win.form_market_side.setCurrentIndex(self.win.form_market_side.findData("b"))
        self.win.form_provider.setCurrentText("P1")
        self.win.form_odds.setText("2.1")
        self.win.form_bet_amount.setText("10")
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        bid = next(key for key in self.session.docs if key != "history")
        self.assertEqual(self.session.docs[bid]["bet"], "2nd Map: B")
        self.assertEqual(self.session.docs[bid]["market_type"], "map_winner")
        self.assertEqual(self.session.docs[bid]["fixture_id"], self.fixture.fixture_id)
        self.assertEqual(self.session.docs[bid]["sport"], "CStwo")
        self.assertEqual(self.session.docs["history"], original)

        row = next(row for row in self.win.all_bets if row[0] == bid)
        self.assertEqual(len(row), 12)
        self.win._edit_pending_bet(row)
        self.assertEqual(self.win.form_market_period.currentData(), 2)
        self.assertEqual(self.win.form_market_side.currentData(), "b")
        self.assertTrue(self.win.form_bet.isReadOnly())
        replacement = replace(self.fixture, fixture_id="fixture-2", team_b="C", team_b_id="3")
        self.win._select_fixture(replacement)
        self.assertIsNone(self.win.form_market_type.currentData())
        self.win.btn_pick_team_a.click()
        self.assertEqual(self.win.form_bet.text(), "Match: A")
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs[bid]["fixture_id"], "fixture-2")
        self.assertEqual(self.session.docs[bid]["matchup"], "A vs C")

        row = next(row for row in self.win.all_bets if row[0] == bid)
        self.win._edit_pending_bet(row)
        self.win.btn_unlink_fixture.click()
        self.assertTrue(self.win.form_matchup_team_a.isEnabled())
        self.win.form_bet.setText("Total maps over 2.5")
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        self.assertIsNone(self.session.docs[bid]["fixture_id"])
        self.assertIsNone(self.session.docs[bid]["market_type"])
        self.assertEqual(self.session.docs[bid]["bet"], "Total maps over 2.5")

    def test_check_is_read_only_grouped_and_accepts_selected_only(self):
        self.session.docs = {
            "series": self.tracked(),
            "map": self.tracked(market="map_winner", side="a", period=1),
            "no-stake": self.tracked(bet_amount=0),
            "settled": self.tracked(result="Lose", profit=-10),
        }
        self.publish()
        checked = self.check()
        self.assertEqual(checked["series"].result, "Win")
        self.assertEqual(checked["map"].result, "Win")
        self.assertIsNone(checked["no-stake"].result)
        self.assertNotIn("settled", checked)
        self.assertEqual(len(self.provider.checks), 1)
        self.assertNotEqual(self.provider.checks[0][1], threading.get_ident())
        self.assertTrue(all(call[0] == "GET" for call in self.session.calls))
        with patch.object(mw, "review_results", return_value=[checked["map"]]):
            self.win._review_results()
            wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs["map"]["result"], "Win")
        self.assertEqual(self.session.docs["map"]["profit"], 10)
        self.assertEqual(self.session.docs["map"]["settlement_source"], "api_reviewed")
        self.assertIn("13-9", self.session.docs["map"]["settlement_note"])
        self.assertEqual(self.session.docs["series"]["result"], "")
        self.assertEqual(self.session.docs["settled"]["result"], "Lose")

    def test_review_can_settle_the_completed_map_while_series_is_live(self):
        self.session.docs = {"series": self.tracked(),
                             "map2": self.tracked(market="map_winner", side="b", period=2),
                             "map3": self.tracked(market="map_winner", side="b", period=3)}
        self.publish()
        live = FixtureResult(self.fixture, "live", map_scores={1: (13, 10), 2: (11, 13)})
        with patch.object(self.provider, "fetch_result", return_value=live) as fetch:
            checked = self.check()
            fetch.assert_called_once()
        self.assertEqual(checked["series"].status, "In progress")
        self.assertEqual(checked["map2"].result, "Win")
        self.assertEqual(checked["map3"].status, "Awaiting map result")
        self.assertTrue(all(call[0] == "GET" for call in self.session.calls))
        with patch.object(mw, "review_results", return_value=[checked["map2"]]):
            self.win._review_results()
            wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs["map2"]["result"], "Win")
        self.assertIn("11-13", self.session.docs["map2"]["settlement_note"])
        self.assertEqual(self.session.docs["series"]["result"], "")
        self.assertEqual(self.session.docs["map3"]["result"], "")

    def test_map_handicap_form_save_reload_and_early_review(self):
        self.fixture = replace(self.fixture, best_of=3)
        self.provider.fixture = self.fixture
        self.session.docs["history"] = bet(sport="CStwo")
        self.publish()
        self.win.show_add_bet_panel()
        self.win._select_fixture(self.fixture)
        self.assertIn("BO3", self.win.lbl_fixture_link.text())
        self.win.form_market_type.setCurrentIndex(self.win.form_market_type.findData("match_handicap"))
        available = [self.win.form_market_line.itemData(index) for index in range(self.win.form_market_line.count())]
        self.assertEqual(available, [None, -1.5, -0.5, 0.5, 1.5])
        self.win.form_market_line.setCurrentIndex(self.win.form_market_line.findData(1.5))
        self.win.form_market_side.setCurrentIndex(self.win.form_market_side.findData("a"))
        self.assertEqual(self.win.form_bet.text(), "Match: +1.5 A")
        self.win.form_provider.setCurrentText("P1")
        self.win.form_odds.setText("2.00")
        self.win.form_bet_amount.setText("10")
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        bid = next(key for key in self.session.docs if key != "history")
        self.assertEqual(self.session.docs[bid]["line"], 1.5)
        self.assertEqual(self.session.docs[bid]["fixture_best_of"], 3)
        self.assertEqual(self.session.docs[bid]["market_type"], "match_handicap")
        self.assertIsNone(self.session.docs[bid]["period_number"])

        self.publish()
        row = next(row for row in self.win.all_bets if row[0] == bid)
        self.win._edit_pending_bet(row)
        self.assertEqual(self.win.form_market_type.currentData(), "match_handicap")
        self.assertEqual(self.win.form_market_line.currentData(), 1.5)
        self.assertEqual(self.win.form_market_side.currentData(), "a")
        self.assertEqual(self.win.form_bet.text(), "Match: +1.5 A")
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)

        self.session.docs["minus"] = self.tracked(market="match_handicap", side="b", line=-1.5)
        self.session.docs["match"] = self.tracked()
        self.publish()
        live = FixtureResult(self.fixture, "live", map_scores={1: (13, 9)}, best_of=3, completed_maps_score=(1, 0))
        with patch.object(self.provider, "fetch_result", return_value=live) as fetch:
            checked = self.check()
            fetch.assert_called_once()
        self.assertEqual(checked[bid].result, "Win")
        self.assertEqual(checked["minus"].result, "Lose")
        self.assertEqual(checked["match"].status, "In progress")
        with patch.object(mw, "review_results", return_value=[checked[bid], checked["minus"]]):
            self.win._review_results()
            wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs[bid]["result"], "Win")
        self.assertEqual(self.session.docs[bid]["profit"], 10)
        self.assertEqual(self.session.docs["minus"]["result"], "Lose")
        self.assertEqual(self.session.docs["minus"]["profit"], -10)
        self.assertEqual(self.session.docs["match"]["result"], "")

    def test_total_maps_form_save_reload_and_early_review(self):
        self.fixture = replace(self.fixture, best_of=3)
        self.provider.fixture = self.fixture
        self.session.docs["history"] = bet(sport="CStwo")
        self.publish()
        self.win.show_add_bet_panel()
        self.win._select_fixture(self.fixture)
        self.win.form_market_type.setCurrentIndex(self.win.form_market_type.findData("maps_total"))
        lines = [self.win.form_market_line.itemData(index) for index in range(self.win.form_market_line.count())]
        sides = [self.win.form_market_side.itemData(index) for index in range(self.win.form_market_side.count())]
        self.assertEqual(lines, [None, 2.5])
        self.assertEqual(sides, [None, "over", "under"])
        self.win.form_market_line.setCurrentIndex(self.win.form_market_line.findData(2.5))
        self.win.form_market_side.setCurrentIndex(self.win.form_market_side.findData("over"))
        self.assertEqual(self.win.form_bet.text(), "Total maps: Over 2.5")
        self.win.form_provider.setCurrentText("P1")
        self.win.form_odds.setText("2.00")
        self.win.form_bet_amount.setText("10")
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        bid = next(key for key in self.session.docs if key != "history")
        self.assertEqual(self.session.docs[bid]["market_type"], "maps_total")
        self.assertEqual(self.session.docs[bid]["selected_side"], "over")
        self.assertEqual(self.session.docs[bid]["line"], 2.5)
        self.assertIsNone(self.session.docs[bid]["period_number"])
        self.publish()
        self.win._edit_pending_bet(next(row for row in self.win.all_bets if row[0] == bid))
        self.assertEqual(self.win.form_market_type.currentData(), "maps_total")
        self.assertEqual(self.win.form_market_line.currentData(), 2.5)
        self.assertEqual(self.win.form_market_side.currentData(), "over")
        self.assertEqual(self.win.form_bet.text(), "Total maps: Over 2.5")
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)

        self.session.docs["under"] = self.tracked(market="maps_total", side="under", line=2.5)
        self.session.docs["match"] = self.tracked()
        self.publish()
        live = FixtureResult(self.fixture, "live", map_scores={1: (13, 9), 2: (9, 13)},
                             best_of=3, completed_maps_score=(1, 1))
        with patch.object(self.provider, "fetch_result", return_value=live) as fetch:
            checked = self.check()
            fetch.assert_called_once()
        self.assertEqual(checked[bid].result, "Win")
        self.assertEqual(checked["under"].result, "Lose")
        self.assertEqual(checked["match"].status, "In progress")
        with patch.object(mw, "review_results", return_value=[checked[bid], checked["under"]]):
            self.win._review_results()
            wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs[bid]["profit"], 10)
        self.assertEqual(self.session.docs["under"]["profit"], -10)
        self.assertEqual(self.session.docs["match"]["result"], "")

    def test_round_markets_form_and_live_review(self):
        self.fixture = replace(self.fixture, best_of=3)
        self.provider.fixture = self.fixture
        self.session.docs["history"] = bet(sport="CStwo")
        self.publish()
        self.win.show_add_bet_panel()
        self.win._select_fixture(self.fixture)
        self.win.form_market_type.setCurrentIndex(self.win.form_market_type.findData("map_total"))
        self.assertEqual(self.win.form_market_period.count(), 3)
        self.win.form_market_period.setCurrentIndex(self.win.form_market_period.findData(2))
        self.win.form_market_side.setCurrentIndex(self.win.form_market_side.findData("over"))
        self.win.form_market_line.setEditText("37.5")
        self.assertEqual(self.win.form_bet.text(), "2nd Map: Over 37.5 rounds (incl. OT)")
        self.win.form_market_line.setEditText("20.5")
        self.assertEqual(self.win.form_bet.text(), "2nd Map: Over 20.5 rounds (incl. OT)")
        self.win.form_provider.setCurrentText("P1")
        self.win.form_odds.setText("2.00")
        self.win.form_bet_amount.setText("10")
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        bid = next(key for key in self.session.docs if key != "history")
        self.assertEqual(self.session.docs[bid]["market_type"], "map_total")
        self.assertEqual(self.session.docs[bid]["period_number"], 2)
        self.assertEqual(self.session.docs[bid]["line"], 20.5)
        self.assertEqual(self.win._tracking_timer.interval(), 5 * 60 * 1000)
        self.win._edit_pending_bet(next(row for row in self.win.all_bets if row[0] == bid))
        self.assertEqual(self.win.form_market_type.currentData(), "map_total")
        self.assertEqual(self.win.form_market_period.currentData(), 2)
        self.assertEqual(self.win.form_market_line.currentText(), "20.5")
        self.assertEqual(self.win.form_market_side.currentData(), "over")
        self.win.form_market_type.setCurrentIndex(self.win.form_market_type.findData("map_handicap"))
        self.assertFalse(self.win.form_market_line.isEditable())
        self.win.form_market_line.setCurrentIndex(self.win.form_market_line.findData(4.5))
        self.win.form_market_side.setCurrentIndex(self.win.form_market_side.findData("a"))
        self.assertEqual(self.win.form_bet.text(), "2nd Map: +4.5 A (incl. OT)")
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs[bid]["market_type"], "map_handicap")
        self.assertEqual(self.session.docs[bid]["line"], 4.5)
        self.session.docs["under"] = self.tracked(market="map_total", side="under", period=2, line=20.5)
        self.session.docs["winner"] = self.tracked(market="map_winner", side="a", period=2)
        self.publish()
        live = FixtureResult(self.fixture, "live", best_of=3, map_scores={1: (13, 9)}, live_map_scores={2: (11, 8)})
        with patch.object(self.provider, "fetch_result", return_value=live) as fetch:
            checked = self.check()
            fetch.assert_called_once()
        self.assertEqual(checked[bid].result, "Win")
        self.assertEqual(checked["under"].result, "Lose")
        self.assertIsNone(checked["winner"].result)
        with patch.object(mw, "review_results", return_value=[checked[bid], checked["under"]]):
            self.win._review_results()
            wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs[bid]["profit"], 10)
        self.assertEqual(self.session.docs["under"]["profit"], -10)
        self.assertEqual(self.win._tracking_timer.interval(), 30 * 60 * 1000)

    def test_refresh_invalidates_changed_proposals_and_api_acceptance_rejects_remote_edit(self):
        self.session.docs = {"first": self.tracked(), "second": self.tracked()}
        self.publish()
        checked = self.check()
        self.session.docs["first"]["bet"] = "To Qualify: B"
        self.publish()
        self.assertEqual([item.bet_id for item in self.win._result_reviews], ["second"])
        self.session.docs["second"].update(result="Lose", profit=-10)
        with patch.object(mw, "review_results", return_value=[checked["second"]]):
            self.win._review_results()
            wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs["second"]["result"], "Lose")
        self.assertEqual(self.session.docs["first"]["result"], "")
        self.assertFalse(self.win._result_reviews)
        self.assertFalse(any(call[0] == "PATCH" for call in self.session.calls))

    def test_edit_draft_rejects_newer_remote_link_and_preserves_history_note(self):
        self.session.docs = {"linked": self.tracked(), "settled": self.tracked(
            result="Win", profit=7.25, settlement_source="api_reviewed", settlement_note="Original evidence",
            settled_at="2026-11-02T12:00:00+00:00")}
        self.publish()
        linked = next(row for row in self.win.all_bets if row[0] == "linked")
        self.win._edit_pending_bet(linked)
        self.win.form_bet_amount.setText("25")
        self.session.docs["linked"]["fixture_id"] = "newer-link"
        self.publish()
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs["linked"]["fixture_id"], "newer-link")
        self.assertEqual(self.session.docs["linked"]["bet_amount"], 10)
        self.assertFalse(any(call[0] == "PATCH" for call in self.session.calls))

        settled = next(row for row in self.win.all_bets if row[0] == "settled")
        with patch.object(mw.QMessageBox, "question", return_value=mw.QMessageBox.StandardButton.Discard) as discard:
            self.win._edit_bet(settled, source_tab=1, preserve_result=True)
            discard.assert_called_once()
        self.assertIn("Reviewed API result", self.win.lbl_settlement_source.text())
        self.assertEqual(self.win.form_settlement_note.text(), "Original evidence")
        self.win.form_settlement_note.setText("Reviewed score evidence and bookmaker receipt")
        self.win.save_bet()
        wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs["settled"]["profit"], 7.25)
        self.assertEqual(self.session.docs["settled"]["settlement_source"], "api_reviewed")
        self.assertEqual(self.session.docs["settled"]["settlement_note"], "Reviewed score evidence and bookmaker receipt")

    def test_no_key_scheduled_background_delay_and_cached_failure(self):
        soon = replace(self.fixture, fixture_id="future", scheduled_start=(datetime.now(timezone.utc) + timedelta(hours=2)).isoformat())
        recent = replace(self.fixture, fixture_id="recent", scheduled_start=(datetime.now(timezone.utc) - timedelta(minutes=10)).isoformat())
        self.session.docs = {"future": self.tracked(soon), "recent": self.tracked(recent)}
        self.publish()
        self.settings.api_keys.clear()
        self.win.chk_auto_check.setChecked(True)
        self.assertFalse(self.win.chk_auto_check.isChecked())
        self.assertFalse(self.win._tracking_timer.isActive())
        self.assertFalse(self.provider.checks)
        self.settings.api_keys["cito"] = "offline-test"
        self.win.chk_auto_check.setChecked(True)
        wait_until(lambda: not self.win._jobs)
        self.assertTrue(self.win._tracking_timer.isActive())
        self.assertFalse(self.provider.checks)
        self.assertEqual({item.bet_id: item.status for item in self.win._result_reviews},
                         {"future": "Scheduled", "recent": "Awaiting result"})
        self.session.docs["past"] = self.tracked()
        self.session.docs["same-fixture"] = self.tracked(market="map_winner", side="a", period=1)
        self.publish()
        self.provider.fail = True
        self.win._automatic_result_check()
        wait_until(lambda: not self.win._jobs)
        self.assertEqual(len(self.provider.checks), 1)
        self.win._automatic_result_check()
        wait_until(lambda: not self.win._jobs)
        self.assertEqual(len(self.provider.checks), 1)
        for item in self.win._result_reviews:
            self.assertNotIn("offline-test", item.note)
            self.assertIsNone(item.result)
        self.win.chk_auto_check.setChecked(False)
        self.assertFalse(self.win._tracking_timer.isActive())
        self.assertTrue(all(call[0] == "GET" for call in self.session.calls))

    def test_manual_void_retained_in_history_and_excluded_from_rates(self):
        self.session.docs = {"void": self.tracked(bet_amount=50),
                             "win": bet(result="Win", profit=10),
                             "lose": bet(result="Lose", profit=-10),
                             "open": bet(result="", profit=0)}
        self.publish()
        row = next(row for row in self.win.all_bets if row[0] == "void")
        def click_void(dialog):
            buttons = {button.text(): button for button in dialog.findChildren(QPushButton)}
            self.assertIn("Delete Bet", buttons)
            buttons["Void"].click()
            buttons["Confirm Settlement"].click()
            return dialog.result()
        with patch.object(mw.QDialog, "exec", click_void):
            self.win._settle_bet(row)
            wait_until(lambda: not self.win._jobs)
        self.assertEqual(self.session.docs["void"]["result"], "Void")
        self.assertEqual(self.session.docs["void"]["profit"], 0)
        self.assertEqual(self.session.docs["void"]["bet_amount"], 50)
        self.assertEqual(self.session.docs["void"]["settlement_source"], "manual")
        self.win.show_statistics_panel()
        stats = self.win._statistics_snapshot["overall"]
        self.assertEqual((stats["settled_bets"], stats["pending_bets"], stats["voids"]), (3, 1, 1))
        self.assertEqual(stats["win_rate"], .5)
        self.assertEqual(stats["live_win_rate"], .5)
        self.assertEqual(stats["roi_stake"], 20)
        self.assertEqual(stats["roi"], 0)
        self.assertEqual(len(self.win.matchbet_data), 2)
        self.win.show_pending_bets_panel()
        self.win.btn_history.click()
        self.assertTrue(any(row[8] == "Void" for row in self.win.history_page.rows))

    def test_player_detail_save_reopen_and_switch_to_round(self):
        self.session.docs["history"] = bet()
        self.publish()
        self.win.show_add_bet_panel()
        self.win._select_fixture(replace(self.fixture, best_of=3))
        w = self.win
        w.form_market_type.setCurrentIndex(w.form_market_type.findData("player_kills"))
        w.form_market_detail.setText("ExamplePlayer")
        w.form_market_line.setEditText("33.5")
        w.form_market_side.setCurrentIndex(w.form_market_side.findData("over"))
        w.form_market_period.setCurrentIndex(1)
        self.assertIn("ExamplePlayer player kills: Over 33.5", w.form_bet.text())
        w.form_provider.setCurrentText("P1")
        w.form_odds.setText("2.1")
        w.form_bet_amount.setText("10")
        w.save_bet()
        wait_until(lambda: not w._jobs)
        bid, = set(self.session.docs) - {"history"}
        self.assertEqual(self.session.docs[bid]["market_detail"], "ExamplePlayer")
        w._edit_pending_bet(next(row for row in w.all_bets if row[0] == bid))
        self.assertEqual(w.form_market_detail.text(), "ExamplePlayer")
        self.assertEqual(w.form_market_line.currentText(), "33.5")
        w.form_market_type.setCurrentIndex(w.form_market_type.findData("round_winner"))
        w.form_market_line.setEditText("13")
        w.form_market_side.setCurrentIndex(w.form_market_side.findData("b"))
        self.assertIn("Round 13: B", w.form_bet.text())
        w.save_bet()
        wait_until(lambda: not w._jobs)
        self.assertIsNone(self.session.docs[bid]["market_detail"])
        self.assertEqual(self.session.docs[bid]["period_number"], 2)
        self.assertEqual(self.session.docs[bid]["line"], 13)

    def test_form_accepts_sport_specific_periods_and_exact_score(self):
        self.publish()
        self.win.show_add_bet_panel()
        w = self.win
        for sport, api, market, unit, count in (
            ("football", "api_sports", "period_total", "Half", 2),
            ("basketball", "api_sports", "period_1x2", "Quarter", 4),
            ("hockey", "api_sports", "period_total", "Period", 3),
            ("tennis", "cito", "set_winner", "Set", 5),
            ("lol", "cito", "first_blood", "Map", 5),
            ("r6s", "oddspapi", "map_winner", "Map", 5),
        ):
            w._select_fixture(replace(self.fixture, provider=api, sport=sport))
            w.form_market_type.setCurrentIndex(w.form_market_type.findData(market))
            self.assertEqual(w.form_market_period.count(), count)
            self.assertEqual(w.form_market_period.itemText(0), unit + " 1")
        w._select_fixture(replace(self.fixture, sport="valorant", best_of=3))
        w.form_market_type.setCurrentIndex(w.form_market_type.findData("series_score"))
        w.form_market_detail.setText("2-2")
        self.assertFalse(w.form_bet.text())
        w.form_market_detail.setText("2-1")
        self.assertIn("A 2-1 B", w.form_bet.text())
