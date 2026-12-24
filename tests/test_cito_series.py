"""Cito REST response shapes for LoL, CoD and Dota 2. All data is synthetic."""
from datetime import date, datetime, timezone
import unittest
from unittest.mock import Mock, patch

from src.result_providers import CitoProvider, ProviderError
from src.result_tracker import fixture_metadata
from src.settlement_engine import grade_result


DAY = date(2026, 12, 12)
START = "2026-12-12T03:00:00Z"


def lol(**override):
    return dict({
        "matchId": "lol-match-1", "tournamentName": "Winter Finals", "leagueName": "Winter",
        "strategy": "Bo3", "startTime": START, "state": "completed", "winnerSlug": "a",
        "team1": {"name": "Alpha", "slug": "a", "score": 2},
        "team2": {"name": "Beta", "slug": "b", "score": 0},
    }, **override)


def lol_game(number, **override):
    return dict({
        "matchId": "lol-match-1", "gameId": f"game-{number}", "gameNumber": number, "winnerSlug": "a",
        "winningSide": "red", "duration": 1691, "statsSettled": True, "statsStatus": "final",
        "redTeam": {"slug": "a", "kills": 14, "inhibitors": 1, "towers": 10, "dragons": 3},
        "blueTeam": {"slug": "b", "kills": 26, "inhibitors": 0, "towers": 3, "dragons": 1},
        "firstObjectives": {"firstBlood": "blue", "firstTower": "red", "firstDragon": None},
    }, **override)


def dota(**override):
    return dict({
        "id": "dota-1", "tournamentName": "Main Event", "startsAt": START, "bestOf": 3,
        "status": "live", "team1Id": "a", "team2Id": "b", "team1Name": "Alpha", "team2Name": "Beta",
        "team1Score": 1, "team2Score": 1, "winnerTeamId": None,
        "games": [
            {"id": "g1", "matchId": "dota-1", "gameNumber": 1, "duration": 2644,
             "radiantTeamId": "a", "direTeamId": "b", "winnerTeamId": "b"},
            {"id": "g2", "matchId": "dota-1", "gameNumber": 2, "duration": 2000,
             "radiantTeamId": "b", "direTeamId": "a", "winnerTeamId": "a"},
        ],
    }, **override)


def cod(**override):
    return dict({
        "matchId": "99", "tournament": {"name": "Major"}, "status": "scheduled", "bestOf": 3,
        "startsAt": START, "team1": {"name": "Alpha", "slug": "a"}, "team2": {"name": "Beta", "slug": "b"},
    }, **override)


class CitoSeriesTests(unittest.TestCase):
    def setUp(self):
        self.session = Mock()
        self.provider = CitoProvider("fake", self.session)
        clock = patch("src.cito_series.datetime", wraps=datetime)
        self.addCleanup(clock.stop)
        self.now = clock.start().now
        self.now.return_value = datetime(2026, 12, 17, tzinfo=timezone.utc)

    def enqueue(self, *payloads):
        responses = []
        for data in payloads:
            response = Mock(status_code=200, headers={})
            if isinstance(data, int):
                response.status_code = data
            response.json.return_value = data
            responses.append(response)
        self.session.get.side_effect = responses

    def linked(self, sport, row):
        rows = [row]
        if sport == "lol":
            rows.append(dict(row, startTime="2026-12-11T00:00:00Z", matchId="other"))
        self.enqueue({"data": rows})
        items = self.provider.search_fixtures(sport, DAY, "Alpha vs Beta")
        self.assertEqual(len(items), 1)
        return items[0]

    def test_lol_flat_detail_and_separate_games_map_colours_to_teams(self):
        fixture = self.linked("lol", lol(state="unstarted"))
        self.assertEqual(fixture.status, "scheduled")
        self.assertEqual(self.session.get.call_args.kwargs["params"], {"date": DAY.isoformat()})
        match = lol(gamesAvailable=True)
        del match["tournamentName"]
        self.enqueue(match, [lol_game(2), lol_game(1)])
        result = self.provider.fetch_result(fixture)
        self.assertEqual((result.status, result.score, result.best_of), ("finished", (2, 0), 3))
        self.assertEqual(result.map_scores, {1: (1, 0), 2: (1, 0)})
        self.assertEqual(result.map_stats[1], {"duration": 1691, "first_blood": "b",
                                              "first_tower": "a", "first_inhibitor": "a", "kills": (14, 26)})
        self.assertTrue(self.session.get.call_args.args[0].endswith("/lol/matches/lol-match-1/games"))

    def test_lol_stats_pending_does_not_count_objectives(self):
        fixture = self.linked("League of Legends", lol())
        self.enqueue(lol(games=[lol_game(1), lol_game(2, statsSettled=False)]))
        result = self.provider.fetch_result(fixture)
        self.assertEqual(result.map_stats[2], {"duration": 1691})

    def test_lol_live_market_proposals_follow_stored_team_ids(self):
        fixture = self.linked("lol", lol())
        match = lol(state="inProgress", winnerSlug=None, games=[lol_game(1)],
                    team1={"slug": "b", "name": "Beta", "score": 0},
                    team2={"slug": "a", "name": "Alpha", "score": 1})
        self.enqueue(match)
        result = self.provider.fetch_result(fixture)
        self.assertEqual(result.status, "live")
        for market, side, line, expected in (
                ("map_winner", "a", None, "Win"), ("first_blood", "a", None, "Lose"),
                ("first_inhibitor", "a", None, "Win"), ("first_dragon", "a", None, None),
                ("kills_total", "over", 39.5, "Win"), ("kills_spread", "a", 9.5, "Lose"),
                ("kills_race", "b", 20, "Win"), ("kills_race", "b", 10, None),
                ("duration", "under", 28.5, "Win")):
            with self.subTest(market=market, line=line):
                meta = fixture_metadata(fixture, market, side, 1, line)
                self.assertEqual(grade_result(dict(meta, sport="lol"), result).result, expected)

    def test_lol_unavailable_games_preserve_series(self):
        fixture = self.linked("lol", lol())
        self.enqueue(lol(gamesAvailable=True), 403)
        result = self.provider.fetch_result(fixture)
        self.assertEqual(result.score, (2, 0))
        self.assertFalse(result.map_scores)
        self.assertFalse(result.map_stats)

    def test_lol_explicitly_missing_games_skip_request(self):
        fixture = self.linked("lol", lol())
        self.enqueue(lol(gamesAvailable=False))
        self.assertEqual(self.provider.fetch_result(fixture).score, (2, 0))
        self.assertEqual(self.session.get.call_count, 2)

    def test_lol_inconsistent_or_unrelated_game_never_grades_a_map(self):
        fixture = self.linked("lol", lol())
        for change in ({"gameId": "game-1"}, {"gameNumber": 1}, {"matchId": "other"},
                       {"winningSide": "blue"}, {"blueTeam": {"slug": "another"}}):
            with self.subTest(change=change):
                self.enqueue(lol(games=[lol_game(1), lol_game(2, **change)]))
                result = self.provider.fetch_result(fixture)
                self.assertFalse(result.map_scores)
                self.assertFalse(result.map_stats)

    def test_lol_series_safeguards(self):
        fixture = self.linked("lol", lol())
        for change in ({"winnerSlug": "b"}, {"matchId": "other"}, {"strategy": "Bo5"}, {"walkover": True},
                       {"games": [lol_game(1, isForfeit=True)]}, {"team1": {"slug": "other", "name": "Alpha"}}):
            with self.subTest(change=change):
                self.enqueue(lol(**change))
                self.assertEqual(self.provider.fetch_result(fixture).status, "unknown")
        self.enqueue(lol(startTime="2026-12-12T04:00:00Z"))
        self.assertEqual(self.provider.fetch_result(fixture).status, "rescheduled")

    def test_dota_live_search_and_verified_prefix(self):
        self.now.return_value = datetime(2026, 12, 12, tzinfo=timezone.utc)
        self.enqueue({"data": [dota()]}, {"data": []}, {"data": []}, {"data": dota()})
        fixture, = self.provider.search_fixtures("Dota 2", DAY)
        self.assertEqual([call.args[0].split("/")[-1] for call in self.session.get.call_args_list],
                         ["live", "upcoming", "recent"])
        result = self.provider.fetch_result(fixture)
        self.assertEqual(result.status, "live")
        self.assertIsNone(result.score)
        self.assertEqual(result.completed_maps_score, (1, 1))
        self.assertEqual(result.map_scores, {1: (0, 1), 2: (1, 0)})
        self.assertEqual(result.map_stats[1], {"duration": 2644})
        meta = fixture_metadata(fixture, "maps_total", "over", line=2.5)
        self.assertEqual(grade_result(dict(meta, sport="dota2"), result).result, "Win")

    def test_dota_incomplete_live_prefix_waits(self):
        fixture = self.linked("dota2", dota())
        match = dota()
        match["games"][1]["winnerTeamId"] = None
        self.enqueue({"data": match})
        result = self.provider.fetch_result(fixture)
        self.assertIsNone(result.completed_maps_score)
        self.assertFalse(result.map_scores)

    def test_dota_best_of_two_never_uses_odd_series_rules(self):
        match = dota(bestOf=2, status="completed")
        fixture = self.linked("dota2", match)
        self.assertIsNone(fixture.best_of)
        self.enqueue({"data": match})
        result = self.provider.fetch_result(fixture)
        self.assertIsNone(result.best_of)
        self.assertEqual(result.score, (1, 1))
        self.assertEqual(result.map_scores[2], (1, 0))

    def test_cod_schedule_format_and_final_map_scores(self):
        self.now.return_value = datetime(2026, 12, 10, tzinfo=timezone.utc)
        fixture = self.linked("Call of Duty", cod())
        self.assertTrue(self.session.get.call_args.args[0].endswith("/cod/matches/upcoming"))
        detail = cod(status="completed", team1Score=2, team2Score=0, winnerSlug="a",
                     matchDate=START, maps=[
                         {"mapNumber": 1, "team1Score": 250, "team2Score": 180, "played": True, "duration": "10:23"},
                         {"mapNumber": 2, "team1Score": 6, "team2Score": 5, "played": True, "winner": "a"},
                         {"mapNumber": 3, "played": False},
                     ])
        del detail["bestOf"], detail["startsAt"]
        self.enqueue({"data": detail})
        result = self.provider.fetch_result(fixture)
        self.assertEqual((result.score, result.best_of), ((2, 0), 3))
        self.assertEqual(result.map_scores, {1: (250, 180), 2: (6, 5)})
        self.assertEqual(result.map_stats, {1: {"duration": 623}})
        detail["maps"][1]["winner"] = "b"
        self.enqueue({"data": detail})
        self.assertFalse(self.provider.fetch_result(fixture).map_scores)

    def test_truncated_feeds_are_not_presented_as_complete(self):
        self.enqueue({"data": [cod()], "pagination": {"hasMore": True}})
        with self.assertRaises(ProviderError):
            self.provider.search_fixtures("cod", DAY)

    def test_cod_live_without_reconfirmed_format_allows_only_verified_maps(self):
        fixture = self.linked("cod", cod())
        detail = cod(status="live", team1Score=1, team2Score=0, maps=[
            {"mapNumber": 1, "team1Score": 250, "team2Score": 190, "winner": "a", "played": True}])
        del detail["bestOf"]
        self.enqueue({"data": detail})
        result = self.provider.fetch_result(fixture)
        self.assertIsNone(result.best_of)
        self.assertEqual(result.map_scores, {1: (250, 190)})
        meta = fixture_metadata(fixture, "match_handicap", "a", line=1.5)
        self.assertIsNone(grade_result(dict(meta, sport="cod"), result).result)
