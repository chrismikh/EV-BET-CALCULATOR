"""Cross-market checks using simulated results and no user credentials."""
import unittest
from dataclasses import replace
from unittest.mock import patch, Mock

from src import markets
from src.bet_validation import normalize_tracking_metadata
from src.result_identity import _API_MARKETS, market_description, metadata_describes_fields
from src.result_providers import ApiSportsProvider, FixtureResult, OddsPapiProvider
from src.result_tracker import ResultTracker, fixture_metadata, proposal_matches_bet
from src.settlement_engine import grade_result
from tests.test_result_providers import game, football, oddspapi_fixture, odds_period
from tests.test_result_tracker import fixture, row


class MarketTests(unittest.TestCase):
    def grade(self, result, market, side, period=None, line=None, detail=None, linked=None):
        f = linked or result.fixture
        meta = fixture_metadata(f, market, side, period, line, detail)
        return grade_result(dict(meta, sport=f.sport), result).result

    def test_all_new_markets_round_trip_through_validation_and_description(self):
        tested = set()
        for provider, sports in _API_MARKETS.items():
            for sport, keys in sports.items():
                f = fixture(sport, provider=provider, best_of=3 if provider == "cito" else None)
                for key in keys:
                    if key not in markets.EXTRA:
                        continue
                    tested.add(key)
                    spec = markets.EXTRA[key]
                    period = 1 if spec.period else None
                    line = float(markets.line_options(spec.line, f.best_of)[0][0]) if spec.line else None
                    detail = {"kill_h2h": "Alex vs Sam", "round_kills": "9", "series_score": "2-1",
                              "map_score": "13-9", "correct_score": "1-0"}.get(key, "Player" if spec.detail else None)
                    for side in markets.SIDES[spec.sides]:
                        with self.subTest(sport=sport, market=key, side=side):
                            meta = normalize_tracking_metadata(fixture_metadata(f, key, side, period, line, detail))
                            text = market_description(f, key, side, period, line, detail)
                            fields = (sport, f.tournament, f.team_a + " vs " + f.team_b)
                            self.assertTrue(metadata_describes_fields(*fields, text, meta))
                            self.assertFalse(metadata_describes_fields(*fields, text + " changed", meta))
                            with self.assertRaises(ValueError):
                                normalize_tracking_metadata(dict(meta, selected_side="not-an-option"))
        self.assertEqual(tested, set(markets.EXTRA))

    def test_round_timeline_pistols_race_and_halves(self):
        f = fixture(best_of=3)
        history = dict(enumerate("aaaaaabbbbbbb", 1))
        live = FixtureResult(f, "live", best_of=3, live_map_scores={1: (6, 7)}, round_winners={1: history})
        for key, side, line, expected in (
                ("round_winner", "b", 7, "Win"), ("round_winner", "a", 14, None),
                ("pistol_winner", "a", 1, "Win"), ("pistol_winner", "a", 2, "Lose"),
                ("race_rounds", "a", 5, "Win"), ("race_rounds", "b", 8, None),
                ("first_half", "a", None, None), ("first_half_1x2", "draw", None, "Win"),
                ("rounds_b", "under", 6.5, "Lose"), ("rounds_b", "under", 7.5, None)):
            with self.subTest(key=key, line=line):
                self.assertEqual(self.grade(live, key, side, 1, line), expected)
        no_history = replace(live, round_winners={})
        self.assertIsNone(self.grade(no_history, "race_rounds", "a", 1, 5))
        self.assertEqual(self.grade(no_history, "race_rounds", "b", 1, 7), "Win")
        self.assertIsNone(self.grade(no_history, "round_winner", "b", 1, 13))
        reversed_f = replace(f, team_a_id=f.team_b_id, team_b_id=f.team_a_id)
        self.assertEqual(self.grade(live, "round_winner", "a", 1, 13, linked=reversed_f), "Win")
        self.assertIsNone(self.grade(replace(live, status="cancelled"), "pistol_winner", "a", 1, 1))
        self.assertIsNone(self.grade(replace(live, live_map_scores={1: (7, 6)}), "race_rounds", "a", 1, 5))

    def test_shutout_and_clinched_half_without_timeline(self):
        f = fixture(best_of=3)
        live = FixtureResult(f, "live", best_of=3, live_map_scores={1: (0, 7)})
        self.assertEqual(self.grade(live, "round_winner", "b", 1, 7), "Win")
        self.assertIsNone(self.grade(live, "round_winner", "b", 1, 8))
        self.assertEqual(self.grade(live, "first_half_1x2", "draw", 1), "Lose")
        self.assertEqual(self.grade(live, "first_half", "b", 1), "Win")
        self.assertIsNone(self.grade(replace(live, live_map_scores={1: (3, 6)}), "first_half", "b", 1))
        second = replace(live, live_map_scores={1: (5, 8)}, map_stats={1: {"first_half": (4, 8)}})
        self.assertEqual(self.grade(second, "pistol_winner", "a", 1, 2), "Win")

    def test_regulation_and_player_markets(self):
        f = fixture(best_of=3)
        live = FixtureResult(f, "live", best_of=3, live_map_scores={1: (12, 12)})
        self.assertEqual(self.grade(live, "map_1x2", "draw", 1), "Win")
        self.assertEqual(self.grade(live, "map_score", "exact", 1, detail="13-8"), "Lose")
        stats = {"first_half": (8, 4), "player_kills": {"Sam": 20, "Alex": 21},
                 "round_kills": {9: 7}, "bomb_detonations": 4}
        done = replace(live, live_map_scores={}, map_scores={1: (16, 13)}, map_stats={1: stats})
        for market, side, line, detail, expected in (
                ("first_half", "a", None, None, "Win"), ("map_1x2", "b", None, None, "Lose"),
                ("map_score", "exact", None, "16-13", "Win"), ("rounds_a", "over", 14.5, None, "Win"),
                ("player_kills", "over", 20.5, "alex", "Win"), ("player_kills", "under", 10.5, "Al", None),
                ("kill_h2h", "a", None, "Sam vs Alex", "Lose"), ("kill_h2h", "a", None, "Sam vs Sam", None),
                ("bomb_detonations", "over", 4.5, None, "Lose"), ("round_kills", "under", 6.5, "9", "Lose"),
                ("round_kills", "under", 6.5, "10", None)):
            with self.subTest(market=market, detail=detail):
                self.assertEqual(self.grade(done, market, side, 1, line, detail), expected)

    def test_tennis_format_must_be_verified_before_set_handicap(self):
        f = fixture("tennis")
        live = FixtureResult(f, "live", best_of=3, completed_maps_score=(1, 1), map_scores={2: (4, 6)})
        self.assertEqual(self.grade(live, "set_winner", "b", 2), "Win")
        self.assertEqual(self.grade(live, "sets_total", "over", line=2.5), "Win")
        self.assertEqual(self.grade(live, "set_handicap", "a", line=-1.5), "Lose")
        self.assertIsNone(self.grade(live, "sets_total", "over", line=3.5))
        self.assertIsNone(self.grade(replace(live, best_of=None), "set_handicap", "a", line=-1.5))
        self.assertIsNone(self.grade(replace(live, status="cancelled"), "set_winner", "b", 2))

    def test_optional_details_are_requested_once_and_proposals_invalidate_on_edits(self):
        f = fixture(best_of=3)
        provider = Mock()
        provider.fetch_result.return_value = FixtureResult(
            f, "live", best_of=3, live_map_scores={1: (5, 0)}, round_winners={1: {1: "a"}})
        rows, metadata = [], {}
        for market, side, number, line in (("match_winner", "b", None, None),
                                           ("race_rounds", "a", 1, 5), ("round_winner", "a", 1, 1)):
            rows.append(row(market, selection=market_description(f, market, side, number, line)))
            metadata[market] = fixture_metadata(f, market, side, number, line)
        with patch("src.result_tracker.build_providers", return_value={"cito": provider}):
            items = ResultTracker().check({"cito": "offline"}, rows, metadata)
        self.assertEqual([i.result for i in items], [None, "Win", "Win"])
        provider.fetch_result.assert_called_once_with(f, markets={"race_rounds", "round_winner"}, periods={1})
        self.assertFalse(proposal_matches_bet(items[2], rows[2], dict(metadata["round_winner"], market_detail="other")))

    def test_football_and_hockey_period_scopes(self):
        provider = ApiSportsProvider("offline")
        row_data = football("AET", {"home": 3, "away": 2}, {"home": 2, "away": 2})
        row_data["score"]["halftime"] = {"home": 0, "away": 1}
        with patch.object(provider, "_request", return_value=[row_data]):
            result = provider.fetch_result(provider._fixture("football", row_data))
        self.assertEqual(self.grade(result, "double_chance", "12"), "Lose")
        self.assertEqual(self.grade(result, "both_score", "yes"), "Win")
        self.assertEqual(self.grade(result, "correct_score", "exact", detail="2-2"), "Win")
        self.assertEqual(self.grade(result, "reg_total", "over", line=4.5), "Lose")
        self.assertEqual(self.grade(result, "period_1x2", "b", 1), "Win")
        self.assertEqual(self.grade(result, "period_a", "under", 2, 1.5), "Lose")
        hockey = game("AOT", {"home": 3, "away": 2}, periods={"first": "1-1", "second": "1-0", "third": "0-1"})
        with patch.object(provider, "_request", return_value=[hockey]):
            result = provider.fetch_result(provider._fixture("hockey", hockey))
        self.assertEqual(self.grade(result, "period_both", "yes", 1), "Win")
        self.assertEqual(self.grade(result, "period_total", "under", 3, 1.5), "Win")
        self.assertEqual(self.grade(result, "reg_spread", "a", line=-.5), "Lose")
        self.assertIsNone(self.grade(result, "period_winner", "a", 1))

    def test_basketball_overtime_quarters_and_player_stats(self):
        provider = ApiSportsProvider("offline")
        values = {f"quarter_{n}": 25 for n in range(1, 5)}
        game_row = game("AOT", {"home": dict(values, total=110), "away": dict(values, total=105)})
        player = {"game": {"id": 42}, "player": {"id": 3, "name": "Alex West"}, "team": {"id": 2},
                  "minutes": "29:10", "points": 17, "assists": 4, "rebounds": {"total": 9}, "threepoint_goals": {"total": 3}}
        f = provider._fixture("basketball", game_row)
        with patch.object(provider, "_request", side_effect=[[game_row], [player]]) as fetch:
            result = provider.fetch_result(f, player_stats=True)
            fetch.assert_called_with("basketball", {"id": "42"}, "/games/statistics/players")
        self.assertEqual(self.grade(result, "points_total", "over", line=212.5), "Win")
        self.assertEqual(self.grade(result, "points_spread", "b", line=4.5), "Lose")
        self.assertEqual(self.grade(result, "period_1x2", "draw", 4), "Win")
        self.assertEqual(self.grade(result, "player_pra", "over", line=29.5, detail="Alex West"), "Win")
        self.assertEqual(self.grade(result, "player_threes", "over", line=3.5, detail="alex west"), "Lose")
        self.assertIsNone(self.grade(result, "player_steals", "under", line=.5, detail="Alex West"))
        for bad in ([dict(player, minutes="00:00")], [player, dict(player, player={"name": "Alex West", "id": 4})],
                    [dict(player, game={"id": 99})]):
            with patch.object(provider, "_request", side_effect=[[game_row], bad]):
                result = provider.fetch_result(f, player_stats=True)
                self.assertIsNone(self.grade(result, "player_points", "under", line=19.5, detail="Alex West"))

    def test_rainbow_six_requires_complete_corresponding_map_results(self):
        provider = OddsPapiProvider("offline")
        record = oddspapi_fixture(58)
        f = provider._fixture("Rainbow Six Siege", record)
        periods = {"result": odds_period(2, 1), "p1": odds_period(0, 1),
                   "p2": odds_period(1, 0), "p3": odds_period(1, 0)}
        for replacements, valid in (({}, True), ({"p2": None}, False), ({"p2": odds_period(0, 1)}, False)):
            scores = {"fixtureId": f.fixture_id, "scores": {"periods": dict(periods, **replacements)}}
            with patch.object(provider, "_request", side_effect=[record, scores]):
                result = provider.fetch_result(f)
            self.assertEqual(self.grade(result, "map_winner", "b", 1), "Win" if valid else None)
            self.assertEqual(self.grade(result, "final_handicap", "a", line=-1.5), "Lose" if valid else None)
            self.assertEqual(self.grade(result, "final_total", "over", line=2.5), "Win" if valid else None)
            self.assertEqual(self.grade(result, "series_score", "exact", detail="2-1"), "Win" if valid else None)
