import csv
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt6.QtCore import QDate
from src import main_window as mw
from src.data_processing import load_bet_snapshot
from src.result_tracker import ReviewItem
from tests.helpers import Auth, MemorySession, bet
from tests.test_ui import APP, wait_until


class BrowserTests(unittest.TestCase):
    def setUp(self):
        self.session = MemorySession()
        self.db = mw.DatabaseManager(Auth(), self.session)
        self.w = mw.MainWindow(self.db)
        self.history = self.w.history_page
        self.pending = self.w.pending_page
        self.w.show()
        APP.processEvents()

    def tearDown(self):
        wait_until(lambda: not self.w._jobs)
        self.w.close()
        self.w.deleteLater()
        APP.processEvents()

    def publish(self):
        self.w._apply_snapshot(load_bet_snapshot(self.db, True))

    def test_sidebar_is_stationary_and_page_controls_are_local(self):
        w = self.w
        w.resize(1150, 600)
        APP.processEvents()
        positions = [btn.geometry() for btn in w._nav_buttons]
        for btn in (w.btn_statistics, w.btn_pending_bets, w.btn_history,
                    w.btn_add_bet, w.btn_data_table):
            btn.click()
            APP.processEvents()
            self.assertEqual([b.geometry() for b in w._nav_buttons], positions)
            self.assertEqual([b for b in w._nav_buttons if b.isChecked()], [btn])
            self.assertEqual(w.history_controls.isVisible(), btn == w.btn_data_table)
            self.assertEqual(self.history.isVisible(), btn == w.btn_history)
            self.assertEqual(self.pending.isVisible(), btn == w.btn_pending_bets)
            self.assertTrue(w.btn_refresh.isVisible())
        self.assertFalse(self.session.calls)

    def test_history_sorts_all_pages_preserves_selection_and_edits_by_id(self):
        self.session.docs = {str(i): bet(odds=1 + i / 100, profit=i, tournament="IEM")
                             for i in range(90)}
        self.session.docs["other"] = bet(tournament="Worlds", profit=999)
        self.publish()
        self.w.btn_history.click()
        h = self.history
        h.filters["Tournament"].setCurrentText("IEM")
        h.table.horizontalHeader().sectionClicked.emit(h.columns.index("Profit"))
        self.assertEqual(h.visible_rows[0][0], "89")
        h.page_size.setCurrentText("50")
        h.next.click()
        APP.processEvents()
        self.assertFalse(h.order.geometry().intersects(h.direction.geometry()))
        self.assertFalse(h.page_size.geometry().intersects(h.prev.geometry()))
        self.assertEqual(h.visible_rows[0][0], "39")
        h.table.selectRow(1)
        self.assertIn("+€38.00", h.details.result.text())
        self.w.btn_statistics.click()
        self.w.btn_history.click()
        self.publish()
        self.assertEqual(h.page, 1)
        self.assertEqual(h.filters["Tournament"].currentText(), "IEM")
        h.edit_button.click()
        self.assertEqual(self.w.editing_bet_id, "38")
        self.w.btn_cancel_bet.click()
        self.assertEqual(self.w.current_view, "history")
        self.assertEqual(h.page, 1)
        h.search.setText("unmatched")
        self.assertFalse(h.rows)
        self.assertTrue(h.details_area.isHidden())
        self.assertFalse(h.export_button.isEnabled())
        h.reset()
        self.assertEqual(len(h.rows), 91)

    def test_dates_are_inclusive_and_missing_dates_are_visible_by_default(self):
        self.session.docs = {"a": bet(date_created="2026-01-02T00:00:00"),
                             "b": bet(date_created="2026-01-02T23:59:59"),
                             "c": bet(date_created="2026-01-03T00:00:00"),
                             "d": bet(date_created="unknown")}
        self.publish()
        h = self.history
        self.assertEqual(len(h.rows), 4)
        h.start.setDate(QDate(2026, 1, 2))
        h.end.setDate(QDate(2026, 1, 2))
        h.dates.click()
        self.assertEqual([r[0] for r in h.rows], ["b", "a"])
        h.start.setDate(QDate(2026, 1, 3))
        self.assertFalse(h.rows)
        self.assertIn("end date", h.empty_message.text())

    def test_pending_filters_highlight_proposals_and_keep_unknown_starts_last(self):
        self.session.docs = {key: bet(result="", profit=0) for key in ("first", "second", "manual")}
        self.publish()
        self.w.tracking_metadata = {
            "first": {"fixture_id": "1", "scheduled_start": "2026-11-02T15:00:00Z"},
            "second": {"fixture_id": "2", "scheduled_start": "2026-11-02T17:00:00Z"}}
        self.w._result_reviews = [ReviewItem("second", "A vs B", "B", "Ready for review", "Won", "Win"),
                                  ReviewItem("first", "A vs B", "A", "Needs review", "No score")]
        self.w.refresh_pending_bets_table()
        self.w.btn_pending_bets.click()
        page = self.pending
        self.assertEqual(page.rows[0][0], "second")
        self.assertEqual(self.w.btn_review_results.text(), "Review 1 result")
        page.order.setCurrentText("Match start")
        self.assertEqual([r[0] for r in page.rows], ["first", "second", "manual"])
        for button in page.summary.buttons():
            if button.property("group") == "Ready":
                button.click()
        self.assertEqual([r[0] for r in page.rows], ["second"])
        page.table.selectRow(0)
        self.assertIn("Suggested Win", page.details.result.text())
        page.reset()
        self.assertEqual(len(page.rows), 3)

    def test_cancel_and_confirm_settlement_from_filtered_list(self):
        self.session.docs = {"1": bet(result="", provider="One"), "2": bet(result="", provider="Two")}
        self.publish()
        self.w.btn_pending_bets.click()
        page = self.pending
        page.filters["Bookmaker"].setCurrentText("Two")
        action = page.table.cellWidget(0, len(page.columns) - 1)
        with patch.object(mw, "choose_settlement", return_value=None):
            action.click()
        self.assertFalse(self.w._jobs)
        with patch.object(mw, "choose_settlement", return_value=("Lose", 10)):
            action.click()
            wait_until(lambda: not self.w._jobs)
        self.assertEqual(self.session.docs["2"]["profit"], -10)
        self.assertEqual(self.session.docs["1"]["result"], "")
        self.assertEqual(self.history.rows[0][0], "2")
        self.assertEqual(self.w.btn_pending_bets.text(), "Pending Bets (1)")

    def test_export_uses_every_matching_page_in_display_order(self):
        self.session.docs = {str(i): bet(profit=i, matchup="Red vs Blue") for i in range(64)}
        self.session.docs["other"] = bet(matchup="Alpha vs Beta")
        self.publish()
        self.w.btn_history.click()
        self.history.search.setText("Red")
        self.history.order.setCurrentText("Profit")
        self.history.next.click()
        with tempfile.TemporaryDirectory() as folder:
            target = Path(folder) / "bets.csv"
            with patch.object(mw.QFileDialog, "getSaveFileName", return_value=(str(target), "CSV (*.csv)")):
                self.history.export_button.click()
                wait_until(lambda: not self.w._jobs)
            with target.open(encoding="utf-8-sig", newline="") as stream:
                rows = list(csv.reader(stream))
            self.assertEqual([float(r[-1]) for r in rows[1:]], list(range(63, -1, -1)))
        self.assertEqual(self.history.page, 1)
