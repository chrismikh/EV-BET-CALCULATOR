import os
import unittest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt6.QtCore import Qt
from PyQt6.QtTest import QTest
from PyQt6.QtWidgets import QApplication

from src.calculator import sample_label
from src.data_processing import load_bet_snapshot
from src.main_window import MainWindow
from src.smoke_test import _OfflineDatabase

APP = QApplication.instance() or QApplication([])


class OddsData(_OfflineDatabase):
    def fetch_bet_snapshot_records(self, force_refresh=False):
        rows = []
        for odds, timing, wins, losses in (
            (2, "LIVE", 2, 1), (2, "NOT LIVE", 3, 7),
            (1.85, "LIVE", 4, 1), (1.85, "NOT LIVE", 0, 1),
            (2.1, "LIVE", 6, 6), (1.9876, "NOT LIVE", 12, 0)
        ):
            for result in ["Win"] * wins + ["Lose"] * losses + ["Void", ""]:
                rows.append((str(len(rows)), "CS2", "IEM", "A vs B", "Match: B", timing,
                             odds, 10.0, result, 0, "2026-12-01T10:00:00", "Test"))
        return rows, {}


class CalculatorTests(unittest.TestCase):
    def setUp(self):
        self.w = MainWindow(OddsData())
        self.w._apply_snapshot(load_bet_snapshot(self.w.db))
        self.w.show()
        APP.processEvents()
        self.table = self.w.table

    def tearDown(self):
        self.w.close()
        self.w.deleteLater()
        APP.processEvents()

    def visible_keys(self):
        return {self.table.item(i, 0).sort_value for i in range(self.table.rowCount())
                if not self.table.isRowHidden(i)}

    def click_price(self, price):
        first = self.w._price_items[price]
        self.table.scrollToItem(first)
        APP.processEvents()
        point = self.table.visualItemRect(self.table.item(first.row(), 3)).center()
        QTest.mouseClick(self.table.viewport(), Qt.MouseButton.LeftButton, pos=point)

    def test_row_click_and_replacement_after_sort(self):
        w = self.w
        self.click_price(2)
        self.assertEqual(w.entry_odds_a.text(), "2.00")
        self.assertEqual(w.targets.checkedId(), 1)
        self.table.sortItems(3, Qt.SortOrder.DescendingOrder)
        self.click_price(1.9876)
        self.assertEqual(w.entry_odds_b.text(), "1.9876")
        self.assertEqual(w.card_a.ev.text(), "+1.89%")
        self.assertEqual(w.card_a.historical.text(), "66.67%")
        self.assertEqual(w.card_a.adjusted.text(), "50.94%")
        self.assertEqual(w.card_b.ev.text(), "—")
        self.assertEqual(w._marked, {2, 1.9876})
        w.targets.button(0).click()
        self.click_price(1.9876)
        self.assertIn("A + B", w._price_items[1.9876].text())
        self.assertEqual(w._price_items[2].text(), "2.00")
        w._clear_odds()
        self.assertEqual(w.targets.checkedId(), 0)
        self.assertFalse(w._marked)

    def test_filter_follows_timing_sort_refresh_and_reset(self):
        w = self.w
        w.entry_odds_a.setText("2,00")
        w.minimum_sample.setCurrentText("5+")
        self.assertEqual(self.visible_keys(), {1.85, 2.1})
        self.assertIn("Below table minimum", w.card_a.message.text())
        self.assertEqual(w.card_a.ev.text(), "+1.89%")
        for col in range(5):
            for direction in (Qt.SortOrder.AscendingOrder, Qt.SortOrder.DescendingOrder):
                self.table.sortItems(col, direction)
                self.assertEqual(self.visible_keys(), {1.85, 2.1})
        w.bettype_combo.setCurrentText("Pre-match")
        self.assertEqual(self.visible_keys(), {2, 1.9876})
        self.assertEqual(self.table.horizontalHeaderItem(3).text(), "Pre-match EV")
        self.assertEqual(w.card_a.ev.text(), "-6.67%")
        self.assertNotIn("Below table minimum", w.card_a.message.text())
        w._apply_snapshot(load_bet_snapshot(w.db))
        self.assertEqual(self.visible_keys(), {2, 1.9876})
        self.assertIn("A", w._price_items[2].text())
        w.minimum_sample.setCurrentText("50+")
        self.assertTrue(w.odds_empty.isVisible())
        self.assertFalse(w.table.isVisible())
        w.show_pending_bets_panel()
        self.assertFalse(w.odds_empty.isVisible())
        w.show_data_table_panel()
        w._reset_calculator_filters()
        self.assertTrue(w.table.isVisible())
        self.assertEqual(len(self.visible_keys()), 4)
        self.assertEqual(w.entry_odds_a.text(), "2,00")

    def test_sample_categories_and_no_stale_estimates(self):
        self.assertEqual([sample_label(n) for n in (0, 1, 9, 10, 49, 50, 199, 200)],
                         ["No history", "Very small", "Very small", "Small", "Small",
                          "Moderate", "Moderate", "Large"])
        w = self.w
        w.entry_odds_b.setText("1.85")
        self.assertEqual(w.card_b.historical.text(), "80.00%")
        for bad in ("0.99", "nan", "inf", "x", ""):
            w.entry_odds_b.setText(bad)
            self.assertFalse(w._marked)
            self.assertEqual(w.card_b.adjusted.text(), "—")
            self.assertEqual(w.card_b.ev.text(), "—")
        w.entry_odds_b.setText("1.25")
        self.assertEqual(w.card_b.break_even.text(), "80.00%")
        self.assertIn("No settled", w.card_b.message.text())

    def test_keyboard_selection_and_theme_change_keep_markers(self):
        w = self.w
        w.targets.button(1).click()
        self.table.setCurrentCell(w._price_items[2.1].row(), 2)
        QTest.keyClick(self.table, Qt.Key.Key_Return)
        self.assertEqual(w.entry_odds_b.text(), "2.10")
        for dark in (False, True):
            w.on_theme_toggled(dark)
            first = w._price_items[2.1]
            self.assertEqual(first.background().color(), APP.property("comparedRow"))
            self.assertEqual(self.table.item(first.row(), 3).text(), w.card_b.ev.text())
