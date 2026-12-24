"""Cito tennis and UFC contract tests with synthetic, offline fixtures."""
from datetime import date
import unittest
from unittest.mock import Mock

from src.result_providers import CitoProvider, ProviderError
from src.result_tracker import fixture_metadata
from src.settlement_engine import grade_result


DAY = date(2026, 12, 19)
WHEN = "2026-12-19T13:00:00Z"
A = {"id": "p1", "name": "Alpha"}
B = {"id": "p2", "name": "Bravo"}
TENNIS = {"id": "t1", "tournament_name": "Test Open", "scheduled_at": WHEN,
          "status": "SCHEDULED", "player1": A, "player2": B}
EVENT = {"slug": "ufc-test", "title": "UFC Test", "startsAt": WHEN}
FIGHTERS = [{"fighterId": "f1", "fighterSlug": "alpha", "fighterName": "Alpha", "outcome": "loss"},
            {"fighterId": "f2", "fighterSlug": "bravo", "fighterName": "Bravo", "outcome": "win"}]
BOUT = {"id": "101", "eventSlug": EVENT["slug"], "status": "completed", "fighters": FIGHTERS,
        "winnerFighterSlug": "bravo", "method": "KO/TKO"}


def tennis_sets(*pairs):
    return [dict(set_number=i, player1_games=a, player2_games=b, is_completed=True)
            for i, (a, b) in enumerate(pairs, 1)]


def tennis_final(**changes):
    result = dict(TENNIS, success=True, player1=B, player2=A, winner_id="p2", loser_id="p1",
                  status="COMPLETED", outcome="COMPLETED", best_of=3, winner_sets_won=2,
                  loser_sets_won=1, sets=tennis_sets((4, 6), (7, 5), (7, 6)))
    result.update(changes)
    return result


class CitoIndividual(unittest.TestCase):
    def setUp(self):
        self.session = Mock()
        self.provider = CitoProvider("test", session=self.session)
        self.provider.calls_per_minute = 0  # Synthetic table-driven cases.

    def serve(self, **body):
        response = self.session.get.return_value
        response.status_code = 200
        response.json.return_value = {"success": True, **body}

    def tennis_fixture(self):
        self.serve(items=[TENNIS, dict(TENNIS, id="t2", is_doubles=True),
                          dict(TENNIS, id="t3", start_time_known=False),
                          dict(TENNIS, id="t4", is_simulated=True)])
        fixture, = self.provider.search_fixtures("Tennis", DAY, "Alpha vs Bravo")
        self.assertTrue(self.session.get.call_args.args[0].endswith("/tennis/schedule"))
        self.assertEqual(self.session.get.call_args.kwargs["params"], {"date": DAY.isoformat()})
        return fixture

    def ufc_fixture(self):
        self.serve(data=[dict(EVENT, bouts=[dict(BOUT, status="scheduled")])])
        fixture, = self.provider.search_fixtures("UFC", DAY, "Bravo")
        self.assertTrue(self.session.get.call_args.args[0].endswith("/ufc/events"))
        self.assertEqual(fixture.sport, "mma")
        return fixture

    def test_tennis_winner_moves_to_player_one_after_completion(self):
        fixture = self.tennis_fixture()
        self.serve(**tennis_final())
        result = self.provider.fetch_result(fixture)
        self.assertTrue(self.session.get.call_args.args[0].endswith("/tennis/matches/t1"))
        self.assertEqual(result.status, "finished")
        self.assertEqual(result.best_of, 3)
        self.assertEqual(result.fixture.team_a_id, fixture.team_b_id)
        self.assertEqual(result.score, (2, 1))
        self.assertEqual(result.map_scores, {1: (4, 6), 2: (7, 5), 3: (7, 6)})
        meta = dict(fixture_metadata(fixture, "match_winner", "b"), sport="Tennis")
        self.assertEqual(grade_result(meta, result).result, "Win")
        self.assertEqual(grade_result(dict(meta, selected_side="a"), result).result, "Lose")

    def test_live_set_proof_and_five_set_match(self):
        fixture = self.tennis_fixture()
        sets = tennis_sets((6, 4), (5, 7), (4, 3))
        sets[2]["is_completed"] = False
        self.serve(**dict(TENNIS, status="IN_PROGRESS", best_of=5, sets=sets))
        result = self.provider.fetch_result(fixture)
        self.assertEqual(result.status, "live")
        self.assertEqual(result.completed_maps_score, (1, 1))
        self.assertEqual(result.map_scores, {1: (6, 4), 2: (5, 7)})
        self.assertIsNone(result.score)
        self.serve(**tennis_final(best_of=5, sets=tennis_sets((6, 4), (5, 7), (6, 0), (6, 1)),
                                  winner_sets_won=3))
        self.assertEqual(self.provider.fetch_result(fixture).score, (3, 1))

    def test_explicit_final_set_counts_without_individual_set_results(self):
        fixture = self.tennis_fixture()
        self.serve(**tennis_final(sets=[]))
        result = self.provider.fetch_result(fixture)
        self.assertEqual(result.score, (2, 1))
        self.assertFalse(result.map_scores)
        self.serve(**tennis_final(sets=[], loser_sets_won=2))
        self.assertIsNone(self.provider.fetch_result(fixture).score)

    def test_abnormal_or_inconsistent_tennis_results_have_no_set_or_match_scores(self):
        fixture = self.tennis_fixture()
        for changes in ({"outcome": "RETIREMENT"}, {"outcome": "DEFAULT"}, {"outcome": "WALKOVER"},
                        {"outcome": "ABANDONED"}, {"outcome": None}, {"winner_id": "p1"},
                        {"loser_id": "p2"}, {"winner_sets_won": 3}, {"result_available": False},
                        {"player1": A}, {"id": "another"}, {"sets": tennis_sets((6, 5), (6, 2))},
                        {"sets": tennis_sets((6, 1), (6, 0), (1, 6))}):
            with self.subTest(changes=changes):
                self.serve(**tennis_final(**changes))
                result = self.provider.fetch_result(fixture)
                self.assertEqual(result.map_scores, {})
                self.assertIsNone(result.score)

    def test_incomplete_or_warming_tennis_feed(self):
        for changes in ({"has_next": True}, {"delayed": {"ready": False}}):
            self.serve(items=[TENNIS], **changes)
            with self.assertRaises(ProviderError):
                self.provider.search_fixtures("Tennis", DAY)

    def test_ufc_bout_reordered_corners(self):
        fixture = self.ufc_fixture()
        self.serve(data=dict(BOUT, event=EVENT, fighters=FIGHTERS[::-1]))
        result = self.provider.fetch_result(fixture)
        self.assertTrue(self.session.get.call_args.args[0].endswith("/ufc/bouts/101"))
        self.assertEqual(result.score, (1, 0))
        meta = dict(fixture_metadata(fixture, "match_winner", "b"), sport="MMA")
        self.assertEqual(grade_result(meta, result).result, "Win")
        self.serve(data=dict(BOUT, event=dict(EVENT, startsAt="2026-12-19T14:00:00Z")))
        self.assertEqual(self.provider.fetch_result(fixture).status, "rescheduled")

    def test_ufc_requires_both_fighters_and_consistent_result(self):
        fixture = self.ufc_fixture()
        for changes in ({"method": "No Contest"}, {"method": "Draw"}, {"winnerFighterSlug": "alpha"},
                        {"method": "CNC"}, {"method": "Overturned"}, {"outcome": "no_contest"},
                        {"status": "live"}, {"isCancelled": True}, {"id": "other"},
                        {"fighters": [FIGHTERS[0], dict(FIGHTERS[1], outcome="loss")]},
                        {"fighters": [FIGHTERS[0], dict(FIGHTERS[1], fighterId="replacement")]}):
            with self.subTest(changes=changes):
                self.serve(data=dict(BOUT, event=EVENT, **changes))
                self.assertIsNone(self.provider.fetch_result(fixture).score)
