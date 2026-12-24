"""Offline provider-adapter tests; no production API requests or keys."""
from datetime import date, datetime, timezone
import unittest
from unittest.mock import Mock, patch

import requests

from src.result_providers import (
    ApiSportsProvider, CitoProvider, Fixture, OddsPapiProvider, ProviderError,
    build_providers, canonical_sport, supported_market_types,
)
from src.result_tracker import fixture_metadata
from src.settlement_engine import grade_result


DAY = date(2026, 12, 19)
WHEN = "2026-12-19T13:00:00Z"
KEY = "example-not-a-real-key"


def response(payload, status=200):
    obj = Mock()
    obj.status_code = status
    obj.json.return_value = payload
    return obj


def cito_cs2(**changes):
    row = {"id": "cs2-match-42", "eventName": "Test Cup", "startsAt": WHEN,
           "team1Id": "cs2-team-1", "team1Name": "Alpha", "team2Id": "cs2-team-2",
           "team2Name": "Bravo", "status": "completed", "team1Score": 2,
           "team2Score": 0, "winnerTeamId": "cs2-team-1", "resultType": "played",
           "isForfeit": False, "bestOf": 3}
    row.update(changes)
    return row


def cito_val(**changes):
    row = {"id": "val-match-42", "event_name": "Test Cup", "starts_at": WHEN,
           "team1": {"id": "val-team-1", "name": "Alpha"},
           "team2": {"id": "val-team-2", "name": "Bravo"},
           "status": "Completed", "team1_score": 1, "team2_score": 2,
           "winner_side": "team2", "best_of": "Bo3"}
    row.update(changes)
    return row


def cito_val_documented(**changes):
    row = {
        "id": "val-match-42", "event_name": "Test Cup", "starts_at": WHEN,
        "teams": {"team1_id": "val-team-1", "team1_name": "Alpha",
                  "team2_id": "val-team-2", "team2_name": "Bravo"},
        "status": "Completed", "score": {"team1": 1, "team2": 2},
        "winner_side": "team2", "best_of": "Bo3",
    }
    row.update(changes)
    return row


def football(status="FT", goals=None, fulltime=None):
    return {"fixture": {"id": 42, "date": WHEN, "status": {"short": status}},
            "league": {"name": "Test League"}, "teams": {"home": {"id": 1, "name": "Alpha"},
                                                         "away": {"id": 2, "name": "Bravo"}},
            "goals": goals, "score": {"fulltime": fulltime}}


def game(status, scores, **extra):
    row = {"id": 42, "date": WHEN, "status": {"short": status},
           "league": {"name": "Test League"}, "teams": {"home": {"id": 1, "name": "Alpha"},
                                                        "away": {"id": 2, "name": "Bravo"}},
           "scores": scores}
    row.update(extra)
    return row


def oddspapi_fixture(sport=16, status=2, **changes):
    row = {"fixtureId": "id42", "participant1Id": 1, "participant2Id": 2,
           "participant1Name": "Alpha", "participant2Name": "Bravo", "sportId": sport,
           "statusId": status, "startTime": WHEN, "tournamentName": "Test Cup"}
    row.update(changes)
    return row


def odds_period(a, b):
    return {"participant1Score": a, "participant2Score": b}


class ProviderTests(unittest.TestCase):
    def setUp(self):
        self.session = Mock()
        # CS2 selects its API route relative to the current UTC day.
        clock = patch("src.result_providers.datetime", wraps=datetime)
        clock.start().now.return_value = datetime(2026, 12, 20, 15, 30, tzinfo=timezone.utc)
        self.addCleanup(clock.stop)

    def enqueue(self, *payloads):
        self.session.get.side_effect = [response(data) for data in payloads]

    def find_cito(self, row, sport="CS2"):
        provider = CitoProvider(KEY, self.session)
        self.enqueue({"success": True, "data": [row]})
        fixtures = provider.search_fixtures(sport, DAY)
        self.assertEqual(len(fixtures), 1)
        return provider, fixtures[0]

    def find_api_sports(self, row, sport="Football"):
        provider = ApiSportsProvider(KEY, self.session)
        self.enqueue({"response": [row], "errors": []})
        fixtures = provider.search_fixtures(sport, DAY)
        self.assertEqual(len(fixtures), 1)
        return provider, fixtures[0]

    def find_odds(self, row, sport="Dota 2"):
        provider = OddsPapiProvider(KEY, self.session)
        self.enqueue([row])
        fixtures = provider.search_fixtures(sport, DAY)
        self.assertEqual(len(fixtures), 1)
        return provider, fixtures[0]

    def test_build_only_configured(self):
        providers = build_providers({"cito": KEY, "api_sports": " ", "oddspapi": KEY, "unknown": KEY})
        self.assertEqual(set(providers), {"cito", "oddspapi"})
        self.assertTrue(providers["cito"].supports("Counter-Strike 2"))
        self.assertTrue(providers["cito"].supports("CStwo"))
        self.assertTrue(providers["cito"].supports("LoL"))
        self.assertTrue(providers["oddspapi"].supports("League of Legends"))
        self.assertEqual(canonical_sport("Ice Hockey"), "hockey")
        self.assertEqual(canonical_sport("Dota 2"), "dota2")
        self.assertFalse(providers["oddspapi"].supports("Tennis"))
        self.assertFalse(providers["oddspapi"].supports("Valorant"))

    def test_cito_search_excludes_tbd_wrong_date_and_duplicates(self):
        provider = CitoProvider(KEY, self.session)
        row = cito_cs2()
        self.enqueue({"success": True, "data": [row, row, cito_cs2(id="x", team1Id=None),
                      cito_cs2(id="y", startsAt="2026-12-20T01:00:00Z"), cito_cs2(id="z", team1Name="TBD")]})
        result = provider.search_fixtures("CStwo", DAY, "Alpha vs Bravo")
        self.assertEqual(len(result), 1)
        self.assertEqual(result[0].scheduled_start, "2026-12-19T13:00:00+00:00")
        self.assertEqual(result[0].team_a_id, "cs2-team-1")
        self.assertEqual(result[0].sport, "cs2")
        self.assertEqual(supported_market_types(result[0])[:6], ("match_winner", "map_winner", "match_handicap", "maps_total", "map_handicap", "map_total"))
        self.assertEqual(result[0].best_of, 3)
        self.assertTrue(self.session.get.call_args.args[0].endswith("/cs2/matches/past"))
        kwargs = self.session.get.call_args.kwargs
        self.assertEqual(kwargs["headers"]["x-api-key"], KEY)
        self.assertEqual(kwargs["params"]["from"], DAY.isoformat())
        self.assertEqual(kwargs["timeout"], (5, 15))
        self.assertFalse(kwargs["allow_redirects"])

    def test_cito_cs2_today_feed_finds_live_inner_circle_b8(self):
        today = date(2026, 12, 20)
        live = cito_cs2(id="cs2-match-2401203", eventName="Digital Crusade DraculaN Season 8",
                       startsAt="2026-12-20T13:52:04.912Z", status="live", team1Name="Inner Circle",
                       team2Name="B8", team1Id="cs2-team-13117", team2Id="cs2-team-11241",
                       team1Score=1, team2Score=0, winnerTeamId=None)
        upcoming = cito_cs2(id="future", startsAt="2026-12-20T19:00:00Z", status="upcoming")
        completed = cito_cs2(id="completed", startsAt="2026-12-20T10:00:00Z")
        provider = CitoProvider(KEY, self.session)
        self.enqueue({"data": [live, upcoming, completed], "meta": {"total": 3, "hasNext": False}})
        fixtures = provider.search_fixtures("CStwo", today)
        self.assertEqual({fixture.status for fixture in fixtures}, {"live", "scheduled", "finished"})
        self.assertEqual(fixtures[0].fixture_id, "cs2-match-2401203")
        self.assertEqual(fixtures[0].team_b, "B8")
        self.assertTrue(self.session.get.call_args.args[0].endswith("/cs2/matches/today"))
        self.assertNotIn("from", self.session.get.call_args.kwargs["params"])

    def test_cs2_upcoming_pages_until_the_selected_day_has_been_covered(self):
        selected = date(2026, 12, 21)
        provider = CitoProvider(KEY, self.session)
        self.enqueue(
            {"data": [cito_cs2(id="today", startsAt="2026-12-20T19:00:00Z", status="upcoming"),
                      cito_cs2(id="tomorrow1", startsAt="2026-12-21T11:00:00Z", status="upcoming")],
             "meta": {"total": 10, "hasNext": True}},
            {"data": [cito_cs2(id="tomorrow2", startsAt="2026-12-21T14:00:00Z", status="upcoming"),
                      cito_cs2(id="later", startsAt="2026-12-22T13:00:00Z", status="upcoming")],
             "meta": {"total": 10, "hasNext": True}},
        )
        fixtures = provider.search_fixtures("CS2", selected)
        self.assertEqual([fixture.fixture_id for fixture in fixtures], ["tomorrow1", "tomorrow2"])
        self.assertTrue(all(call.args[0].endswith("/cs2/matches/upcoming") for call in self.session.get.call_args_list))
        self.assertEqual(self.session.get.call_count, 2)
        self.assertEqual(self.session.get.call_args.kwargs["params"]["page"], 2)
        self.assertNotIn("from", self.session.get.call_args.kwargs["params"])

    def test_cito_final_series_and_maps_only_when_played(self):
        provider, fixture = self.find_cito(cito_cs2())
        self.enqueue({"success": True, "data": cito_cs2(maps=[
            {"mapNumber": 1, "team1Score": 13, "team2Score": 7, "status": "completed", "winnerTeamId": "cs2-team-1"},
            {"mapNumber": 2, "team1Score": 16, "team2Score": 13, "status": "completed", "winnerTeamId": "cs2-team-1"},
            {"mapNumber": 3, "team1Score": 1, "team2Score": 0, "status": "map_not_played"},
        ])})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.status, "finished")
        self.assertEqual(result.score, (2, 0))
        self.assertEqual(result.map_scores, {1: (13, 7), 2: (16, 13)})
        self.assertEqual(result.best_of, 3)
        self.assertEqual(result.completed_maps_score, (2, 0))

    def test_cito_live_cs2_exposes_completed_map_two_without_a_series_result(self):
        provider, fixture = self.find_cito(cito_cs2())
        maps = [
            {"mapNumber": 1, "mapName": "Dust2", "status": "completed", "resultStatus": "completed",
             "team1Score": 13, "team2Score": 10, "winnerTeamId": "cs2-team-1", "resultType": "played"},
            {"mapNumber": 2, "mapName": "Mirage", "status": "completed", "resultStatus": "completed",
             "team1Score": 11, "team2Score": 13, "winnerTeamId": "cs2-team-2", "resultType": "played"},
            {"mapNumber": 3, "mapName": "Ancient", "status": "live", "resultStatus": "live",
             "team1Score": 13, "team2Score": 9, "winnerTeamId": None, "resultType": "played"},
        ]
        live = cito_cs2(status="live", team1Score=1, team2Score=1, winnerTeamId=None, maps=maps)
        self.enqueue({"data": live})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.status, "live")
        self.assertIsNone(result.score)
        self.assertEqual(result.map_scores, {1: (13, 10), 2: (11, 13)})
        self.assertEqual(result.completed_maps_score, (1, 1))
        self.assertEqual(result.best_of, 3)
        total = dict(fixture_metadata(fixture, "maps_total", "over", line=2.5), sport="cs2")
        self.assertEqual(grade_result(total, result).result, "Win")
        self.assertEqual(grade_result(dict(total, selected_side="under"), result).result, "Lose")

        for invalid in ({"winnerTeamId": None}, {"winnerTeamId": "cs2-team-1"},
                        {"resultStatus": "live"}, {"isForfeit": True}, {"team2Score": 12}):
            with self.subTest(invalid=invalid):
                modified_maps = [maps[0], dict(maps[1], **invalid), maps[2]]
                self.enqueue({"data": dict(live, maps=modified_maps)})
                result = provider.fetch_result(fixture)
                self.assertNotIn(2, result.map_scores)
                self.assertIsNone(result.completed_maps_score)
                self.assertIsNone(grade_result(total, result).result)
        self.enqueue({"data": dict(live, team1Score=2, team2Score=0)})
        self.assertEqual(provider.fetch_result(fixture).map_scores, {})

    def test_cito_cs2_live_round_score_is_separate_from_completed_maps(self):
        provider, fixture = self.find_cito(cito_cs2())
        active = {"mapNumber": 1, "mapName": "Mirage", "status": "live", "resultStatus": "live",
                  "resultType": "played", "team1Score": 11, "team2Score": 8, "winnerTeamId": None}
        total = dict(fixture_metadata(fixture, "map_total", "over", period=1, line=20.5), sport="cs2")
        for series_score in ((0, 0), (None, None)):
            live = cito_cs2(status="live", team1Score=series_score[0], team2Score=series_score[1], winnerTeamId=None,
                            maps=[active, {"mapNumber": 2, "status": "upcoming"}])
            self.enqueue({"data": live})
            result = provider.fetch_result(fixture)
            self.assertEqual(result.live_map_scores, {1: (11, 8)})
            self.assertEqual(result.map_scores, {})
            self.assertEqual(grade_result(total, result).result, "Win")
        self.enqueue({"data": dict(live, team1Score=1, team2Score=None)})
        self.assertEqual(provider.fetch_result(fixture).live_map_scores, {})
        provider = CitoProvider(KEY, self.session)
        for invalid in ({"status": "upcoming"}, {"resultStatus": "completed"}, {"isForfeit": True},
                        {"resultType": "not_played"}, {"winnerTeamId": "cs2-team-1"},
                        {"team1Score": 13}, {"mapNumber": 2}, {"matchId": "wrong"}):
            self.enqueue({"data": dict(live, maps=[dict(active, **invalid)])})
            self.assertEqual(provider.fetch_result(fixture).live_map_scores, {}, invalid)
        self.enqueue({"data": dict(live, maps=[active, active])})
        self.assertEqual(provider.fetch_result(fixture).live_map_scores, {})

        finished = dict(active, status="completed", resultStatus="completed", team1Score=13, winnerTeamId="cs2-team-1")
        self.enqueue({"data": dict(live, team1Score=1, team2Score=0, maps=[finished, dict(active, mapNumber=2)])})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.map_scores, {1: (13, 8)})
        self.assertEqual(result.live_map_scores, {2: (11, 8)})

    def test_cito_valorant_live_rounds_use_confirmed_order_and_ignore_future_games(self):
        provider, fixture = self.find_cito(cito_val_documented(), "Valorant")
        first = {"game_id": "100", "map": "Haven", "team1_score": 13, "team2_score": 9}
        second = {"game_id": "200", "map": "Bind", "team1_score": 11, "team2_score": 8}
        future = {"game_id": "300", "map": "TBD", "team1_score": 0, "team2_score": 0}
        live = cito_val_documented(status="Live", score={"team1": 1, "team2": 0}, winner_side=None)
        self.enqueue({"data": {"match": dict(live, games=[first, second, future])}})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.map_scores, {1: (13, 9)})
        self.assertEqual(result.live_map_scores, {2: (11, 8)})
        total = dict(fixture_metadata(fixture, "map_total", "over", period=2, line=20.5), sport="valorant")
        self.assertEqual(grade_result(total, result).result, "Win")
        for games in ([second, future], [first, dict(second, game_id="100"), future],
                      [first, second, dict(future, team1_score=1)], [first, dict(second, map="TBD"), future],
                      [first, dict(second, team1_score=13), future]):
            self.enqueue({"data": {"match": dict(live, games=games)}})
            self.assertEqual(provider.fetch_result(fixture).live_map_scores, {})
        self.enqueue({"data": {"match": dict(live, score={"team1": 0, "team2": 0}, games=[second, future])}})
        self.assertEqual(provider.fetch_result(fixture).live_map_scores, {1: (11, 8)})
        self.enqueue({"data": {"match": dict(live, games=[dict(first, map_number=1), dict(second, map_number=2), dict(future, map_number=3)])}})
        self.assertEqual(provider.fetch_result(fixture).live_map_scores, {2: (11, 8)})

    def test_cito_unfinished_wrong_identity_and_forfeit_do_not_grade(self):
        provider, fixture = self.find_cito(cito_cs2())
        for row, expected in ((cito_cs2(status="live"), "live"),
                              (cito_cs2(team1Id="other"), "unknown"),
                              (cito_cs2(isForfeit=True), "unknown"),
                              (cito_cs2(resultType="partial_forfeit"), "unknown"),
                              (cito_cs2(team2Score=None), "unknown"),
                              (cito_cs2(team1Score=1, team2Score=0), "unknown"),
                              (cito_cs2(winnerTeamId="cs2-team-2"), "unknown")):
            self.enqueue({"data": row})
            result = provider.fetch_result(fixture)
            self.assertEqual(result.status, expected)
            self.assertIsNone(result.score)
            self.assertEqual(result.map_scores, {})

    def test_valorant_games_fetch_and_terminal_score_validation(self):
        provider, fixture = self.find_cito(cito_val(), "Valorant")
        self.enqueue({"data": cito_val()}, {"data": [
            {"map_number": 1, "team1_score": 13, "team2_score": 11},
            {"map_number": 2, "team1_score": 11, "team2_score": 13},
            {"map_number": 3, "team1_score": 4, "team2_score": 10},
        ]})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.score, (1, 2))
        self.assertEqual(result.map_scores, {1: (13, 11), 2: (11, 13)})
        self.assertTrue(self.session.get.call_args.args[0].endswith("/games"))

    def test_valorant_documented_nested_fixture_and_ordered_games(self):
        provider = CitoProvider(KEY, self.session)
        row = cito_val_documented(status="Upcoming")
        self.enqueue({"data": {"matches": [row]}, "meta": {"has_more": False}})
        fixture, = provider.search_fixtures("Valorant", DAY, "Alpha")
        self.assertEqual(fixture.sport, "valorant")
        self.assertEqual(fixture.team_a_id, "val-team-1")
        self.assertEqual(self.session.get.call_args.kwargs["params"]["include_games"], "false")
        games = [
            {"game_id": "100", "map": "Ascent", "team1_score": 13, "team2_score": 9},
            {"game_id": "200", "map": "Abyss", "team1_score": 10, "team2_score": 13},
            {"game_id": "300", "map": "Haven", "team1_score": 12, "team2_score": 14},
        ]
        self.enqueue({"data": {"match": cito_val_documented(games=games), "data_available": True}})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.score, (1, 2))
        self.assertEqual(result.map_scores, {1: (13, 9), 2: (10, 13), 3: (12, 14)})
        # If any map is missing, never infer an ordinal from the remaining rows.
        self.enqueue({"data": {"match": cito_val_documented(games=games[1:])}})
        self.assertEqual(provider.fetch_result(fixture).map_scores, {})

    def test_cito_live_valorant_only_grades_verified_completed_game_prefix(self):
        provider, fixture = self.find_cito(cito_val_documented(), "Valorant")
        map_one = {"game_id": "100", "map": "Haven", "team1_score": 11, "team2_score": 13}
        map_two = {"game_id": "200", "map": "Bind", "team1_score": 13, "team2_score": 9, "status": "live"}
        live = cito_val_documented(status="Live", score={"team1": 0, "team2": 1}, winner_side=None)
        for games in ([map_one], [map_one, map_two]):
            self.enqueue({"data": {"match": dict(live, games=games)}})
            result = provider.fetch_result(fixture)
            self.assertEqual(result.status, "live")
            self.assertIsNone(result.score)
            self.assertEqual(result.map_scores, {1: (11, 13)})
            self.assertEqual(result.completed_maps_score, (0, 1))
            self.assertEqual(result.best_of, 3)
        self.enqueue({"data": {"match": dict(live, games=[map_one], score={"team1": 1, "team2": 0})}})
        self.assertEqual(provider.fetch_result(fixture).map_scores, {})
        self.enqueue({"data": {"match": dict(live, games=[map_one, dict(map_two, game_id="100")])}})
        self.assertEqual(provider.fetch_result(fixture).map_scores, {})
        self.enqueue({"data": {"match": dict(live, games=[map_one, dict(map_two, status="completed")],
                                               score={"team1": 1, "team2": 1})}})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.completed_maps_score, (1, 1))
        total = dict(fixture_metadata(fixture, "maps_total", "over", line=2.5), sport="valorant")
        self.assertEqual(grade_result(total, result).result, "Win")

    def test_valorant_documented_games_endpoint_rejects_mismatched_match_id(self):
        provider, fixture = self.find_cito(cito_val(), "Valorant")
        game_row = {"map_number": 1, "team1_score": 13, "team2_score": 9}
        self.enqueue({"data": {"match": cito_val_documented()}},
                     {"data": {"match_id": "wrong", "games": [game_row]}})
        self.assertEqual(provider.fetch_result(fixture).map_scores, {})
        self.enqueue({"data": {"match": cito_val_documented()}},
                     {"data": {"match_id": fixture.fixture_id, "games": [game_row]}})
        self.assertEqual(provider.fetch_result(fixture).map_scores, {1: (13, 9)})

    def test_api_sports_football_ft_and_extra_time(self):
        provider, fixture = self.find_api_sports(football())
        regulation = {"home": 1, "away": 1}
        self.enqueue({"response": [football("AET", {"home": 2, "away": 1}, regulation)]})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.status, "finished")
        self.assertEqual(result.regulation_score, (1, 1))
        self.assertIsNone(result.score)
        self.enqueue({"response": [football("FT", regulation, regulation)]})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.score, (1, 1))
        self.assertEqual(result.regulation_score, (1, 1))
        self.assertEqual(self.session.get.call_args.kwargs["params"], {"id": "42"})

    def test_api_sports_awarded_football_not_finished(self):
        provider, fixture = self.find_api_sports(football())
        self.enqueue({"response": [football("AWD", {"home": 3, "away": 0})]})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.status, "unknown")
        self.assertIsNone(result.score)

    def test_api_sports_hockey_with_overtime(self):
        row = game("AOT", {"home": 3, "away": 2}, periods={"first": "1-0", "second": "0-1", "third": "1-1", "overtime": "1-0"})
        provider, fixture = self.find_api_sports(row, "Ice Hockey")
        self.enqueue({"response": [row]})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.score, (3, 2))
        self.assertEqual(result.regulation_score, (2, 2))
        self.assertEqual(fixture.sport, "hockey")

    def test_api_sports_basketball_overtime(self):
        row = game("AOT", {"home": {"quarter_1": 20, "quarter_2": 25, "quarter_3": 20, "quarter_4": 25, "over_time": 12, "total": 102},
                           "away": {"quarter_1": 20, "quarter_2": 25, "quarter_3": 25, "quarter_4": 20, "over_time": 9, "total": 99}})
        provider, fixture = self.find_api_sports(row, "NBA")
        self.enqueue({"response": [row]})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.score, (102, 99))
        self.assertEqual(result.regulation_score, (90, 90))
        self.assertEqual(fixture.sport, "basketball")

    def test_odds_dota_series_and_map_winners(self):
        row = oddspapi_fixture()
        provider, fixture = self.find_odds(row)
        self.enqueue(row, {"fixtureId": "id42", "scores": {"periods": {"result": odds_period(2, 1),
                     "p1": odds_period(1, 0), "p2": odds_period(0, 1), "p3": odds_period(1, 0),
                     "p4": odds_period(0, 0)}}})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.score, (2, 1))
        self.assertEqual(result.map_scores, {1: (1, 0), 2: (0, 1), 3: (1, 0)})

    def test_odds_pre_game_does_not_spend_score_call(self):
        provider, fixture = self.find_odds(oddspapi_fixture())
        self.enqueue(oddspapi_fixture(status=0))
        calls = self.session.get.call_count
        result = provider.fetch_result(fixture)
        self.assertEqual(result.status, "scheduled")
        self.assertEqual(self.session.get.call_count - calls, 1)
        self.assertIsNone(result.score)

    def test_odds_ambiguous_numeric_period_rejected(self):
        row = oddspapi_fixture(17)
        provider, fixture = self.find_odds(row, "CS2")
        self.enqueue(row, {"fixtureId": "id42", "scores": {"0": odds_period(2, 1)}})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.status, "unknown")
        self.assertIsNone(result.score)

    def test_odds_football_only_returns_documented_regulation_score(self):
        row = oddspapi_fixture(10)
        provider, fixture = self.find_odds(row, "Football")
        self.enqueue(row, {"fixtureId": "id42", "scores": {"periods": {
            "result": odds_period(4, 3), "fulltime": odds_period(1, 1)
        }}})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.regulation_score, (1, 1))
        self.assertIsNone(result.score)
        self.assertIn("match_1x2", supported_market_types(fixture))

    def test_denied_stats_endpoint_does_not_block_fixture_lookup(self):
        provider = CitoProvider(KEY, self.session)
        self.session.get.side_effect = [response({}, 403), response({"data": []})]
        for _ in range(2):
            with self.assertRaises(ProviderError):
                provider._request("/cs2/maps/123/rounds")
        self.assertEqual(provider.search_fixtures("CS2", DAY), [])
        self.assertEqual(self.session.get.call_count, 2)

    def test_errors_never_leak_credentials_and_no_retry(self):
        provider = CitoProvider(KEY, self.session)
        self.session.get.side_effect = requests.ConnectionError("Request URL?apiKey=" + KEY)
        with self.assertRaises(ProviderError) as err:
            provider.search_fixtures("CS2", DAY)
        self.assertNotIn(KEY, str(err.exception))
        self.assertEqual(self.session.get.call_count, 1)
        with self.assertRaisesRegex(ProviderError, "temporarily paused"):
            provider.search_fixtures("CS2", DAY)
        self.assertEqual(self.session.get.call_count, 1)
        provider = CitoProvider(KEY, self.session)
        self.session.get.side_effect = None
        self.session.get.return_value = response({"error": KEY}, 429)
        with self.assertRaisesRegex(ProviderError, "quota/rate limit"):
            provider.search_fixtures("CS2", DAY)
        self.assertEqual(self.session.get.call_count, 2)

    @patch("src.result_providers.clock.monotonic", return_value=1000)
    def test_cito_free_rate_limit_counts_actual_attempts(self, _monotonic):
        provider = CitoProvider(KEY, self.session)
        self.session.get.return_value = response({"data": []})
        for _ in range(10):
            provider.search_fixtures("CS2", DAY)
        with self.assertRaisesRegex(ProviderError, "per-minute"):
            provider.search_fixtures("CS2", DAY)
        self.assertEqual(self.session.get.call_count, 10)

    def test_provider_quota_tracks_remaining_header(self):
        provider = CitoProvider(KEY, self.session)
        obj = response({"data": []})
        obj.headers = {"X-Cito-Credits-Remaining": "0"}
        self.session.get.return_value = obj
        self.assertEqual(provider.search_fixtures("CS2", DAY), [])
        with self.assertRaisesRegex(ProviderError, "temporarily paused"):
            provider.search_fixtures("CS2", DAY)
        self.assertEqual(self.session.get.call_count, 1)

    @patch("src.result_providers.clock.monotonic")
    def test_rate_limit_respects_retry_after_without_retrying(self, monotonic):
        monotonic.return_value = 100
        provider = CitoProvider(KEY, self.session)
        obj = response({"error": {"code": "RATE_LIMIT_EXCEEDED"}}, 429)
        obj.headers = {"Retry-After": "42"}
        self.session.get.return_value = obj
        with self.assertRaises(ProviderError):
            provider.search_fixtures("CS2", DAY)
        monotonic.return_value = 141
        with self.assertRaisesRegex(ProviderError, "temporarily paused"):
            provider.search_fixtures("CS2", DAY)
        self.assertEqual(self.session.get.call_count, 1)
        monotonic.return_value = 142
        self.session.get.return_value = response({"data": []})
        self.assertEqual(provider.search_fixtures("CS2", DAY), [])

    def test_historical_quota_is_independent_of_current_fixtures(self):
        provider = CitoProvider(KEY, self.session)
        self.session.get.return_value = response(
            {"error": {"code": "HISTORICAL_ARCHIVE_CAP_EXCEEDED"}}, 429)
        with self.assertRaisesRegex(ProviderError, "historical request allowance"):
            provider.search_fixtures("CS2", date(2026, 4, 19))
        self.session.get.return_value = response({"data": []})
        self.assertEqual(provider.search_fixtures("CS2", DAY), [])

    def test_actual_request_budget_counts_secondary_endpoint(self):
        row = oddspapi_fixture()
        provider, fixture = self.find_odds(row)
        provider.quota = 2
        self.enqueue(row)
        with self.assertRaisesRegex(ProviderError, "request allowance"):
            provider.fetch_result(fixture)
        self.assertEqual(self.session.get.call_count, 2)

    def test_provider_market_capabilities(self):
        _, cito = self.find_cito(cito_cs2(), "CStwo")
        _, odds = self.find_odds(oddspapi_fixture(17), "CS2")
        _, hockey = self.find_api_sports(game("NS", {}), "Ice Hockey")
        self.assertIn("map_winner", supported_market_types(cito))
        self.assertEqual(supported_market_types(odds), ("match_winner",))
        self.assertTrue({"match_winner", "match_1x2", "period_total"} <= set(supported_market_types(hockey)))

    def test_cito_refuses_incomplete_candidate_list(self):
        provider = CitoProvider(KEY, self.session)
        first_page = {"success": True, "data": [cito_cs2()], "meta": {"has_more": True}}
        self.enqueue(first_page, first_page)
        with self.assertRaises(ProviderError):
            provider.search_fixtures("CS2", DAY)
        self.assertEqual(self.session.get.call_count, 2)

    def test_conflicting_duplicate_fixture_ids_are_not_selectable(self):
        provider = CitoProvider(KEY, self.session)
        self.enqueue({"data": [cito_cs2(), cito_cs2(team2Id="different")]})
        self.assertEqual(provider.search_fixtures("CS2", DAY), [])

    def test_changed_schedule_requires_reconfirmation(self):
        provider, fixture = self.find_cito(cito_cs2())
        self.enqueue({"data": cito_cs2(startsAt="2026-12-19T14:00:00+01:00")})
        self.assertEqual(provider.fetch_result(fixture).status, "finished")
        self.enqueue({"data": cito_cs2(startsAt="2026-12-19T13:15:00Z")})
        result = provider.fetch_result(fixture)
        self.assertEqual(result.status, "rescheduled")
        self.assertIsNone(result.score)

        row = game("FT", {"home": 2, "away": 1})
        provider, fixture = self.find_api_sports(row, "Ice Hockey")
        row["date"] = "2026-12-20T13:00:00Z"
        self.enqueue({"response": [row]})
        self.assertEqual(provider.fetch_result(fixture).status, "rescheduled")

        provider, fixture = self.find_odds(oddspapi_fixture())
        self.enqueue(oddspapi_fixture(startTime="2026-12-19T13:30:00Z"))
        call_count = self.session.get.call_count
        self.assertEqual(provider.fetch_result(fixture).status, "rescheduled")
        self.assertEqual(self.session.get.call_count - call_count, 1)

    def test_overtime_requires_tied_regulation_when_periods_available(self):
        row = game("AOT", {"home": 4, "away": 2},
                   periods={"first": "1-0", "second": "2-1", "third": "0-1"})
        provider, fixture = self.find_api_sports(row, "Ice Hockey")
        self.enqueue({"response": [row]})
        self.assertEqual(provider.fetch_result(fixture).status, "unknown")


if __name__ == "__main__":
    unittest.main()
