import os
import unittest
from datetime import datetime

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import QApplication, QLabel

from src.bet_details import BetDetails, format_local_date
from src.result_tracker import ReviewItem


APP = QApplication.instance() or QApplication([])
ROW = ("private-id", "CS2", "IEM", "A vs B", "Match: <b>B</b>", "NOT LIVE",
       1.7525, None, "", 0, "2026-12-01T22:00:00", "Example")


class BetDetailsTests(unittest.TestCase):
    def setUp(self):
        self.details = BetDetails()
        self.addCleanup(self.details.deleteLater)

    def test_suggested_result_is_distinct_from_settlement(self):
        start = "2026-12-01T23:00:00+00:00"
        review = ReviewItem(ROW[0], ROW[3], ROW[4], "Finished", "Map score 0–2", "Win")
        metadata = {"fixture_id": "private-fixture", "scheduled_start": start,
                    "market_type": "match_winner", "api_provider": "cito"}
        self.details.set_bet(ROW, metadata, review)
        self.assertIn("Pending", self.details.result.text())
        self.assertIn("Suggested Win", self.details.result.text())
        self.assertIn("Map score 0–2", self.details.note.text())
        self.assertIn(datetime.fromisoformat(start).astimezone().strftime("%d.%m.%Y %H:%M"),
                      self.details.start.text())
        for label in self.details.findChildren(QLabel):
            self.assertEqual(label.textFormat(), Qt.TextFormat.PlainText)
            self.assertNotIn("private-", label.text())
        self.assertEqual(self.details.pick.text(), ROW[4])

    def test_switching_rows_clears_previous_details_and_preserves_missing_stake(self):
        settled = ROW[:7] + (10, "Lose", -10) + ROW[10:]
        self.details.set_bet(settled, {"settlement_source": "manual", "settlement_note": "Checked",
                                      "scheduled_start": "2026-12-01T23:00:00Z"})
        self.assertIn("−€10.00", self.details.result.text())
        self.assertIn("Checked", self.details.note.text())
        self.details.set_bet(ROW, {})
        self.assertFalse(self.details.note.text())
        self.assertFalse(self.details.start.text())
        self.assertIn("Stake —", self.details.price.text())
        self.assertIn("1.7525", self.details.price.text())
        self.assertEqual(format_local_date(ROW[10]), "01.12.2026 22:00")
        self.assertEqual(format_local_date(None), "—")
