"""Tracking metadata and reviewed settlement tests with no real network calls."""

import copy
import math
import unittest
from unittest.mock import patch

from src.bet_validation import LINK_FIELDS, calculate_profit, normalize_bet, normalize_result
from src.data_processing import load_bet_snapshot
from src.database import DatabaseManager, SettlementConflict, expected_bet_fields
from tests.helpers import Auth, MemorySession, bet


def tracking(**changes):
    metadata = {
        "api_provider": "cito",
        "fixture_id": "game-1",
        "fixture_sport": "CS2",
        "fixture_tournament": "IEM",
        "fixture_team_a": "A",
        "fixture_team_b": "B",
        "team_a_id": "a1",
        "team_b_id": "b1",
        "scheduled_start": "2026-04-19T13:00:00+00:00",
        "market_type": "map_winner",
        "selected_side": "a",
        "period_number": 1,
        "line": None,
    }
    metadata.update(changes)
    return metadata


class TrackingStorageTests(unittest.TestCase):
    def setUp(self):
        self.session = MemorySession()
        self.db = DatabaseManager(Auth(), self.session)

    def tearDown(self):
        self.db.close()

    def pending(self, **changes):
        fields = bet(result="", profit=0, bet="1st Map: A", **tracking())
        fields.update(changes)
        return fields

    def test_metadata_roundtrip_and_optional_legacy_rows(self):
        tracked = self.db.insert_bet(**self.pending())
        self.db.insert_bet(**bet())
        cache, settled, rows, metadata = load_bet_snapshot(self.db, True)
        self.assertEqual(len(rows), 2)
        self.assertTrue(all(len(row) == 12 for row in rows))
        self.assertEqual(metadata, {tracked: tracking()})
        self.assertEqual(len(settled), 1)
        self.assertIn("CS2", cache)
        self.assertEqual(sum(call[0] == "GET" for call in self.session.calls), 1)
        metadata[tracked]["fixture_id"] = "tampered"
        self.assertEqual(self.db.fetch_tracking_metadata()[tracked]["fixture_id"], "game-1")

    def test_invalid_tracking_metadata_rejected_before_insert(self):
        errors = (
            {"fixture_id": None}, {"team_b_id": "a1"},
            {"scheduled_start": "2026-04-19T13:00:00"},
            {"period_number": 0}, {"period_number": 1.5}, {"period_number": math.inf},
            {"selected_side": "draw"}, {"market_type": "invented"},
            {"line": math.nan}, {"line": 1},
        )
        for change in errors:
            with self.subTest(change=change), self.assertRaises(ValueError):
                self.db.insert_bet(**self.pending(**change))
        self.assertFalse(self.session.calls)

    def test_timezone_and_numeric_metadata_normalized(self):
        key = self.db.insert_bet(**self.pending(
            fixture_id=123, team_a_id=1, team_b_id=2,
            scheduled_start="2026-04-19T16:00:00+03:00", period_number="2",
        ))
        data = self.db.fetch_tracking_metadata(True)[key]
        self.assertEqual(data["scheduled_start"], "2026-04-19T13:00:00+00:00")
        self.assertEqual(data["fixture_id"], "123")
        self.assertEqual(data["period_number"], 2)

    def test_legacy_link_update_and_clear_preserve_other_fields(self):
        self.session.docs["legacy"] = bet()
        self.db.fetch_all_bets()
        self.db.update_bet_fields("legacy", tracking())
        self.assertEqual(self.db.fetch_tracking_metadata()["legacy"], tracking())
        self.assertEqual(self.session.docs["legacy"]["provider"], "P1")
        self.db.update_bet_fields("legacy", {"period_number": 2})
        self.assertEqual(self.session.docs["legacy"]["period_number"], 2)
        self.assertEqual(self.session.docs["legacy"]["fixture_id"], "game-1")
        with self.assertRaises(ValueError):
            self.db.update_bet_fields("legacy", {"period_number": -1})
        self.assertEqual(self.session.docs["legacy"]["period_number"], 2)
        self.db.update_bet_fields("legacy", {key: None for key in LINK_FIELDS})
        self.assertTrue(all(self.session.docs["legacy"][key] is None for key in LINK_FIELDS))
        self.assertEqual(self.session.docs["legacy"]["tournament"], "IEM")
        self.assertEqual(self.session.docs["legacy"]["result"], "Win")

    def test_link_without_market_is_valid_manual_tracking(self):
        metadata = tracking(market_type=None, selected_side=None, period_number=None)
        key = self.db.insert_bet(**self.pending(**metadata))
        self.assertIsNone(self.session.docs[key]["market_type"])

    def test_accept_review_writes_only_settlement_fields_and_updates_cache(self):
        self.session.docs["a"] = self.pending()
        self.db.fetch_all_bets()
        review = dict(self.session.docs["a"])
        before = copy.deepcopy(self.session.docs["a"])
        self.assertTrue(self.db.settle_tracked_bet("a", review, "Win", "Final map 13-9"))
        self.assertEqual(self.db.fetch_all_bets()[0][8:10], ("Win", 10))
        metadata = self.db.fetch_tracking_metadata()["a"]
        self.assertEqual(metadata["settlement_note"], "Final map 13-9")
        self.assertEqual(metadata["settlement_source"], "api_reviewed")
        params = self.session.calls[-1][2]["params"]
        self.assertIn("currentDocument.updateTime", dict(params))
        fields = set(value for key, value in params if key == "updateMask.fieldPaths")
        self.assertEqual(fields, {"result", "profit", "settlement_note", "settlement_source", "settled_at"})
        for key in before.keys() - fields:
            self.assertEqual(before[key], self.session.docs["a"][key])
        with self.assertRaises(SettlementConflict):
            self.db.settle_tracked_bet("a", review, "Lose")
        self.assertEqual(self.session.docs["a"]["result"], "Win")

    def test_series_handicap_roundtrip_and_conditional_review(self):
        bid = self.db.insert_bet(**self.pending(bet="Match: +1.5 A", market_type="match_handicap",
                                                period_number=None, line="1,5", fixture_best_of=3))
        rows, metadata = self.db.fetch_bet_snapshot_records(True)
        self.assertEqual(metadata[bid]["line"], 1.5)
        self.assertEqual(metadata[bid]["fixture_best_of"], 3)
        expected = expected_bet_fields(rows[0], metadata[bid])
        self.session.docs[bid]["fixture_best_of"] = 5
        with self.assertRaises(SettlementConflict):
            self.db.settle_tracked_bet(bid, expected, "Win")
        self.session.docs[bid]["fixture_best_of"] = 3
        self.session.docs[bid]["line"] = -1.5
        with self.assertRaises(SettlementConflict):
            self.db.settle_tracked_bet(bid, expected, "Win")
        self.session.docs[bid]["line"] = 1.5
        self.assertTrue(self.db.settle_tracked_bet(bid, expected, "Win", "BO3 1-0; handicap clinched"))
        self.assertEqual(self.session.docs[bid]["result"], "Win")
        self.assertEqual(self.session.docs[bid]["profit"], 10.0)
        self.assertEqual(self.session.docs[bid]["line"], 1.5)
        self.assertEqual(self.session.docs[bid]["fixture_best_of"], 3)

    def test_invalid_or_unknown_handicap_format_cannot_be_reviewed(self):
        valid = self.pending(bet="Match: +1.5 A", market_type="match_handicap", period_number=None,
                             fixture_best_of=3, line=1.5)
        for changed in ({"line": 1}, {"line": 2.5}, {"fixture_best_of": 2}, {"fixture_best_of": True}):
            with self.subTest(changed=changed), self.assertRaises(ValueError):
                self.db.insert_bet(**dict(valid, **changed))
        self.session.docs["old"] = dict(valid, fixture_best_of=None)
        with self.assertRaises(ValueError):
            self.db.settle_tracked_bet("old", dict(self.session.docs["old"]), "Win")
        self.session.docs["old"] = dict(valid, bet="Match: -1.5 A")
        with self.assertRaises(ValueError):
            self.db.settle_tracked_bet("old", dict(self.session.docs["old"]), "Win")
        self.assertFalse(any(call[0] == "PATCH" for call in self.session.calls))

    def test_total_maps_metadata_validation_and_conditional_review(self):
        valid = self.pending(bet="Total maps: Over 2.5", market_type="maps_total", selected_side="over",
                             period_number=None, fixture_best_of=3, line=2.5)
        for changed in ({"line": 2}, {"line": 3.5}, {"line": -2.5}, {"fixture_best_of": 1},
                        {"selected_side": "a"}, {"period_number": 1}):
            with self.subTest(changed=changed), self.assertRaises(ValueError):
                self.db.insert_bet(**dict(valid, **changed))
        bid = self.db.insert_bet(**dict(valid, line="2,5"))
        rows, metadata = self.db.fetch_bet_snapshot_records(True)
        self.assertEqual(metadata[bid]["line"], 2.5)
        expected = expected_bet_fields(rows[0], metadata[bid])
        self.session.docs[bid]["selected_side"] = "under"
        with self.assertRaises(SettlementConflict):
            self.db.settle_tracked_bet(bid, expected, "Win")
        self.session.docs[bid]["selected_side"] = "over"
        self.assertTrue(self.db.settle_tracked_bet(bid, expected, "Win", "BO3 1-1; third map required"))
        self.assertEqual(self.session.docs[bid]["result"], "Win")
        self.assertEqual(self.session.docs[bid]["profit"], 10.0)
        self.assertEqual(self.session.docs[bid]["settlement_note"], "BO3 1-1; third map required")

    def test_round_market_validation_and_review(self):
        valid = self.pending(bet="2nd Map: Over 20.5 rounds (incl. OT)", market_type="map_total",
                             selected_side="over", period_number=2, fixture_best_of=3, line=20.5)
        for changed in ({"line": 20}, {"line": -20.5}, {"period_number": 4}, {"selected_side": "a"},
                        {"market_type": "map_handicap", "selected_side": "b", "line": 13.5}):
            with self.subTest(changed=changed), self.assertRaises(ValueError):
                self.db.insert_bet(**dict(valid, **changed))
        bid = self.db.insert_bet(**valid)
        rows, metadata = self.db.fetch_bet_snapshot_records(True)
        expected = expected_bet_fields(rows[0], metadata[bid])
        self.session.docs[bid]["period_number"] = 1
        with self.assertRaises(SettlementConflict):
            self.db.settle_tracked_bet(bid, expected, "Win")
        self.session.docs[bid]["period_number"] = 2
        self.assertTrue(self.db.settle_tracked_bet(bid, expected, "Win", "Map 2 live; minimum final total 21"))
        self.assertEqual(self.session.docs[bid]["profit"], 10.0)
        self.assertEqual(self.session.docs[bid]["period_number"], 2)

    def test_reject_changed_bet_at_fresh_read(self):
        for field, value in (("odds", 3.0), ("bet_amount", 25), ("fixture_id", "game-2"),
                             ("bet", "Match: B"), ("period_number", 2),
                             ("profit", 4.0), ("settlement_note", "Edited note")):
            self.session.docs["a"] = self.pending()
            review = dict(self.session.docs["a"])
            self.session.docs["a"][field] = value
            with self.subTest(field=field), self.assertRaises(SettlementConflict):
                self.db.settle_tracked_bet("a", review, "Win")
            self.assertEqual(self.session.docs["a"]["result"], "")
        self.assertFalse(any(call[0] == "PATCH" for call in self.session.calls))

    def test_reject_modified_after_read_with_version_precondition(self):
        self.session.docs["a"] = self.pending()
        review = dict(self.session.docs["a"])
        original_request = self.session.request

        def mutate_before_patch(method, url, **kwargs):
            if method == "PATCH":
                self.session.docs["a"].update(result="Lose", profit=-10)
            return original_request(method, url, **kwargs)

        with patch.object(self.session, "request", side_effect=mutate_before_patch), self.assertRaises(SettlementConflict):
            self.db.settle_tracked_bet("a", review, "Win")
        self.assertEqual(self.session.docs["a"]["result"], "Lose")
        self.assertEqual(self.session.docs["a"]["profit"], -10)

    def test_api_settlement_requires_matching_description_and_supported_market(self):
        for changes in ({"bet": "Match: B"}, {"sport": "Valorant"},
                        {"tournament": "Different event"}, {"matchup": "C vs B"},
                        {"sport": "Football", "fixture_sport": "Football"},
                        {"market_type": "maps_total", "period_number": None,
                         "selected_side": "over", "line": 2.5}):
            self.session.docs["a"] = self.pending(**changes)
            with self.subTest(changes=changes), self.assertRaises(ValueError):
                self.db.settle_tracked_bet("a", dict(self.session.docs["a"]), "Win")
        self.assertFalse(any(call[0] == "PATCH" for call in self.session.calls))

    def test_api_review_accepts_existing_historical_sport_spelling(self):
        self.session.docs["a"] = self.pending(sport="CStwo")
        self.assertTrue(self.db.settle_tracked_bet("a", dict(self.session.docs["a"]), "Win"))
        self.assertEqual(self.session.docs["a"]["sport"], "CStwo")

    def test_guarded_update_rejects_an_existing_manual_settlement(self):
        self.session.docs["a"] = self.pending()
        rows, metadata = self.db.fetch_bet_snapshot_records()
        expected = expected_bet_fields(rows[0], metadata["a"])
        self.session.docs["a"].update(result="Lose", profit=-10)
        with self.assertRaises(SettlementConflict):
            self.db.update_bet_fields("a", {"result": "Win", "profit": 10}, expected_fields=expected)
        self.assertFalse(any(call[0] == "PATCH" for call in self.session.calls))
        self.assertEqual(self.db.fetch_all_bets()[0][8:10], ("Lose", -10))

    def test_guarded_update_rejects_a_concurrent_link_or_note_change(self):
        for change in ({"fixture_id": "game-2"}, {"settlement_note": "Manual note"}):
            self.session.docs["a"] = self.pending()
            rows, metadata = self.db.fetch_bet_snapshot_records(True)
            expected = expected_bet_fields(rows[0], metadata["a"])
            self.session.docs["a"].update(change)
            with self.subTest(change=change), self.assertRaises(SettlementConflict):
                self.db.update_bet_fields("a", {"odds": 3}, expected_fields=expected)
        self.assertFalse(any(call[0] == "PATCH" for call in self.session.calls))

    def test_guarded_update_checks_version_between_read_and_write(self):
        self.session.docs["a"] = self.pending()
        rows, metadata = self.db.fetch_bet_snapshot_records()
        expected = expected_bet_fields(rows[0], metadata["a"])
        original_request = self.session.request

        def mutate_before_patch(method, url, **kwargs):
            if method == "PATCH":
                self.session.docs["a"]["bet_amount"] = 25
            return original_request(method, url, **kwargs)

        with patch.object(self.session, "request", side_effect=mutate_before_patch), self.assertRaises(SettlementConflict):
            self.db.update_bet_fields("a", {"result": "Void"}, expected_fields=expected)
        self.assertEqual(self.session.docs["a"]["result"], "")
        self.assertEqual(self.db.fetch_all_bets()[0][7], 25)

    def test_guarded_delete_preserves_a_bet_settled_concurrently(self):
        self.session.docs["a"] = self.pending()
        rows, metadata = self.db.fetch_bet_snapshot_records()
        expected = expected_bet_fields(rows[0], metadata["a"])
        original_request = self.session.request

        def mutate_before_delete(method, url, **kwargs):
            if method == "DELETE":
                self.session.docs["a"].update(result="Win", profit=10)
            return original_request(method, url, **kwargs)

        with patch.object(self.session, "request", side_effect=mutate_before_delete), self.assertRaises(SettlementConflict):
            self.db.delete_bet("a", expected_fields=expected)
        self.assertEqual(self.db.fetch_all_bets()[0][8:10], ("Win", 10))

    def test_guarded_manual_void_sets_zero_profit_and_preserves_link(self):
        self.session.docs["a"] = self.pending()
        rows, metadata = self.db.fetch_bet_snapshot_records()
        expected = expected_bet_fields(rows[0], metadata["a"])
        self.db.update_bet_fields("a", {
            "result": "Void", "profit": 10, "settlement_source": "manual",
            "settlement_note": "Bookmaker refunded the stake",
        }, expected_fields=expected)
        rows, metadata = self.db.fetch_bet_snapshot_records()
        self.assertEqual(rows[0][8:10], ("Void", 0))
        self.assertEqual(metadata["a"]["fixture_id"], "game-1")
        self.assertEqual(metadata["a"]["settlement_source"], "manual")
        self.assertEqual(metadata["a"]["settlement_note"], "Bookmaker refunded the stake")

    def test_reject_deleted_and_nonpositive_stakes(self):
        with self.assertRaises(SettlementConflict):
            self.db.settle_tracked_bet("missing", self.pending(), "Win")
        self.session.docs["zero"] = self.pending(bet_amount=0)
        with self.assertRaises(ValueError):
            self.db.settle_tracked_bet("zero", dict(self.session.docs["zero"]), "Win")
        self.assertFalse(any(call[0] == "PATCH" for call in self.session.calls))

    def test_void_settlement_excluded_from_historical_odds(self):
        self.session.docs["a"] = self.pending()
        self.assertEqual(normalize_result(" VOID "), "Void")
        self.assertEqual(calculate_profit(2, 10, "Void"), 0)
        self.assertEqual(normalize_bet(bet(result="Void", profit=10))["profit"], 0)
        self.assertTrue(self.db.settle_tracked_bet("a", dict(self.session.docs["a"]), "Void"))
        cache, settled, rows, metadata = load_bet_snapshot(self.db)
        self.assertEqual(rows[0][8:10], ("Void", 0))
        self.assertFalse(cache)
        self.assertFalse(settled)
        self.assertEqual(metadata["a"]["settlement_source"], "api_reviewed")


if __name__ == "__main__":
    unittest.main()
