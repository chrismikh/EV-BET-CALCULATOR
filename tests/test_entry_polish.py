import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import unittest
from unittest.mock import patch

from src.data_processing import load_bet_snapshot
from src.database import DatabaseManager
from src.main_window import MainWindow
from src.smoke_test import _FIXTURE
from tests.helpers import Auth, MemorySession, bet
from tests.test_tracking_ui import FakeSettings
from tests.test_ui import APP, wait_until


class EntryPolishTests(unittest.TestCase):
    def setUp(self):
        self.session = MemorySession()
        self.session.docs["old"] = bet()
        self.settings = FakeSettings()
        self.win = MainWindow(DatabaseManager(Auth(), self.session), result_settings=self.settings)
        self.win._apply_snapshot(load_bet_snapshot(self.win.db))
        self.win.resize(1150, 600)
        self.win.show()
        self.win.show_add_bet_panel()
        APP.processEvents()

    def tearDown(self):
        wait_until(lambda: not self.win._jobs)
        self.win.close()
        self.win.deleteLater()
        APP.processEvents()

    def fill(self):
        w = self.win
        w.form_sport.setCurrentText("CS2")
        w.form_tournament.setCurrentText("IEM")
        w.form_matchup_team_a.setCurrentText("A")
        w.form_matchup_team_b.setCurrentText("B")
        w.btn_pick_team_a.click()
        w.form_odds.setText("2.50")
        w.form_provider.setCurrentText("P1")

    def test_explicit_settlement_and_save_another(self):
        w = self.win
        self.fill()
        self.assertFalse(w.form_result.isVisible())
        self.assertTrue(w._validate_entry())
        w.already_settled.click()
        self.assertTrue(w.form_result.isVisible())
        self.assertFalse(w._validate_entry())
        self.assertTrue(w._inline_errors[w.form_result].isVisible())
        w.form_result.setCurrentText("Win")
        self.assertTrue(w._inline_errors[w.form_bet_amount].isVisible())
        w.form_bet_amount.setText("10")
        self.assertFalse(w._inline_errors[w.form_bet_amount].isVisible())
        self.assertIn("15.00", w.form_profit.text())
        w.btn_save_another.click()
        wait_until(lambda: not w._jobs)
        self.assertEqual(len(self.session.docs), 2)
        saved, = [v for k, v in self.session.docs.items() if k != "old"]
        self.assertEqual(saved["profit"], 15)
        self.assertEqual(saved["result"], "Win")
        self.assertEqual(w.current_view, "add_bet")
        self.assertEqual(w.form_sport.currentText(), "CS2")
        self.assertEqual(w.form_provider.currentText(), "P1")
        self.assertFalse(w.form_tournament.currentText())
        self.assertFalse(w.form_odds.text())
        self.assertFalse(w.already_settled.isChecked())
        self.assertFalse(w.form_result.isVisible())

    def test_editing_preserves_incomplete_settlement_choice(self):
        w = self.win
        self.fill()
        w.already_settled.click()
        w._edit_bet(w.all_bets[0], source_tab=1, preserve_result=True)
        self.assertFalse(w.already_settled.isVisible())
        self.assertFalse(w.btn_save_another.isVisible())
        self.assertEqual(w.form_result.currentText(), "Win")
        w.btn_cancel_bet.click()
        w.show_add_bet_panel()
        self.assertTrue(w.already_settled.isChecked())
        self.assertEqual(w.form_result.currentIndex(), -1)
        w.already_settled.click()
        self.assertEqual(w.form_result.currentText(), "(Pending)")
        self.assertTrue(w._validate_entry())

    def test_api_shortcut_and_market_captions(self):
        w = self.win
        self.settings.api_keys.clear()
        w.btn_lookup.click()
        self.assertTrue(w.btn_configure_api.isVisible())
        with patch.object(w, "open_tracking_settings") as configure:
            w.btn_configure_api.click()
            configure.assert_called_once_with()
        w._select_fixture(_FIXTURE)
        w.form_market_type.setCurrentIndex(w.form_market_type.findData("player_kills"))
        APP.processEvents()
        self.assertFalse(w.btn_configure_api.isVisible())
        self.assertEqual(w.period_caption.text(), "Map")
        self.assertEqual(w.line_caption.text(), "Total")
        self.assertEqual(w.detail_caption.text(), "Exact player handle")
        self.assertEqual(w.bet_scroll.horizontalScrollBar().maximum(), 0)
        w.form_market_type.setCurrentText("Custom bet")
        self.assertFalse(w.period_caption.isVisible())
        self.assertFalse(w.line_caption.isVisible())
        self.assertFalse(w.detail_caption.isVisible())
