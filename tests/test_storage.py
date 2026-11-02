import math
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook
import requests

from src.bet_validation import normalize_bet
from src.database import BulkWriteError, DatabaseManager
from src.workers import MigrationWorker, RefreshWorker
from tests.helpers import Auth, MemorySession, bet


class StorageTests(unittest.TestCase):
    def setUp(self):
        self.session = MemorySession()
        self.db = DatabaseManager(Auth(), self.session)

    def tearDown(self):
        self.db.close()

    def test_database_construction_does_not_authenticate(self):
        with patch("src.database.FirebaseAuthManager") as auth:
            db = DatabaseManager()
            auth.assert_not_called()
            db.close()

    def test_missing_profit_is_calculated(self):
        key = self.db.insert_bet(**bet(profit=None))
        self.assertEqual(self.session.docs[key]["profit"], 10)

    def test_invalid_numbers_and_results_are_rejected_before_writing(self):
        for changes in ({"odds": math.nan}, {"odds": math.inf}, {"odds": 0.5},
                        {"bet_amount": -1}, {"bet_amount": math.nan},
                        {"profit": math.inf}, {"result": "Void"}):
            with self.subTest(changes=changes), self.assertRaises(ValueError):
                self.db.insert_bet(**bet(**changes))
        self.assertFalse(self.session.calls)

    def test_update_preserves_other_fields_and_uses_precondition(self):
        self.session.docs["a"] = bet()
        self.db.update_bet_fields("a", {"odds": 3, "profit": 20, "tournament": "PGL"})
        self.assertEqual(self.session.docs["a"]["odds"], 3)
        self.assertEqual(self.session.docs["a"]["provider"], "P1")
        self.assertIn(("currentDocument.exists", "true"), self.session.calls[-1][2]["params"])
        with self.assertRaises(requests.HTTPError):
            self.db.update_bet_fields("missing", {"profit": 0})

    def test_failed_refresh_preserves_cache_and_reports_failure(self):
        self.session.docs["a"] = bet()
        old = self.db.fetch_all_bets()
        results = []
        worker = RefreshWorker(self.db, True)
        worker.finished.connect(lambda *args: results.append(args))
        with patch.object(self.session, "request", side_effect=requests.Timeout("offline")):
            worker.run()
        self.assertFalse(results[0][0])
        self.assertIsNone(results[0][2])
        self.assertEqual(self.db.fetch_all_bets(), old)

    def test_requests_are_bounded_and_reuse_the_session(self):
        self.db.fetch_all_bets()
        self.db.insert_bet(**bet())
        self.assertTrue(all(call[2]["timeout"] == (5, 20) for call in self.session.calls))

    def test_failed_batch_retry_does_not_duplicate_or_overwrite_edits(self):
        self.db.BATCH_SIZE = 2
        records = [(str(i), bet()) for i in range(3)]
        self.session.fail_commit = 2
        with self.assertRaises(BulkWriteError) as failure:
            self.db.import_bets(records)
        self.assertEqual(len(failure.exception.completed), 2)
        self.session.docs["0"]["tournament"] = "Manual edit"
        self.session.fail_commit = None
        self.assertEqual(len(self.db.import_bets(records)), 3)
        self.assertEqual(len(self.session.docs), 3)
        self.assertEqual(self.session.docs["0"]["tournament"], "Manual edit")

    def test_lost_commit_ack_is_resolved_without_duplicates(self):
        self.session.lose_ack = True
        self.db.import_bets([("a", bet()), ("b", bet())])
        self.assertEqual(set(self.session.docs), {"a", "b"})
        self.assertEqual(self.session.commits, 1)

    def test_delete_all_uses_batches(self):
        self.db.BATCH_SIZE = 2
        self.session.docs = {str(i): bet() for i in range(5)}
        self.assertEqual(self.db.delete_all_bets(), 5)
        self.assertEqual(self.session.commits, 3)
        self.assertFalse(self.db.fetch_all_bets())

    def test_partial_delete_updates_confirmed_cache(self):
        self.db.BATCH_SIZE = 2
        self.session.docs = {str(i): bet() for i in range(5)}
        self.session.fail_commit = 2
        with self.assertRaises(BulkWriteError) as failure:
            self.db.delete_all_bets()
        self.assertEqual(failure.exception.completed, 2)
        self.assertEqual(len(self.session.docs), 3)


class MigrationTests(unittest.TestCase):
    def workbook(self, path, rows):
        wb = Workbook()
        ws = wb.active
        ws.title = "MATCHBET"
        ws.append(["Sport", "Tournament", "Matchup", "Bet", "Live", "Odds", "Amount", "Result", "Profit", "Provider"])
        for row in rows:
            ws.append(row)
        wb.save(path)
        wb.close()

    def test_import_validates_every_row_before_writing_and_releases_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "bets.xlsx"
            self.workbook(path, [["CS2", "IEM", "A vs B", "A", "LIVE", 2, 10, "Win"],
                                 ["CS2", "IEM", "A vs B", "A", "LIVE", "nan", 10, "Win"]])
            session = MemorySession()
            db = DatabaseManager(Auth(), session)
            results = []
            worker = MigrationWorker(str(path), db)
            worker.finished.connect(lambda *args: results.append(args))
            worker.run()
            self.assertFalse(results[0][0])
            self.assertIn("Row 3", results[0][1])
            self.assertFalse(session.calls)
            path.rename(Path(tmp) / "released.xlsx")
            db.close()

    def test_retry_is_stable_and_identical_rows_remain_separate(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "bets.xlsx"
            row = ["CS2", "IEM", "A vs B", "A", "LIVE", 2, 10, "Win", None]
            self.workbook(path, [row, row])
            session = MemorySession()
            db = DatabaseManager(Auth(), session)
            worker = MigrationWorker(str(path), db)
            worker.run()
            first = set(session.docs)
            worker.run()
            self.assertEqual(len(first), 2)
            self.assertEqual(first, set(session.docs))
            self.assertTrue(all(doc["profit"] == 10 for doc in session.docs.values()))
            db.close()

    def test_pending_profit_is_zero_and_unknown_results_are_rejected(self):
        self.assertEqual(normalize_bet(bet(result="", profit=10))["profit"], 0)
        with self.assertRaises(ValueError):
            normalize_bet(bet(result="Won"))
