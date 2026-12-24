"""Cito timeline hydration, validation and API budget tests (offline)."""

from dataclasses import replace
import unittest
from unittest.mock import Mock

from src.cito_rounds import enrich
from src.result_providers import CitoProvider, Fixture, FixtureResult, ProviderError


FIXTURE = Fixture("cito", "match", "cs2", "Cup", "Alpha", "Beta", "red", "blue",
                  "2026-12-19T13:00:00+00:00", best_of=3)
VAL = replace(FIXTURE, sport="valorant")


def cs_rounds(order):
    return [dict(round=i, winnerTeamId="red" if side == "a" else "blue",
                 winReason="bomb_exploded" if i == 2 else "t_killed",
                 matchId="match", tKills=2, ctKills=5, killCount=7)
            for i, side in enumerate(order, 1)]


def val_rounds(order):
    return [dict(round_number=i, winner_side="team1" if side == "a" else "team2",
                 score_after={"team1": order[:i].count("a"), "team2": order[:i].count("b")})
            for i, side in enumerate(order, 1)]


class CitoRoundTests(unittest.TestCase):
    def setUp(self):
        self.api = CitoProvider("offline", Mock())
        self.api._request = Mock()
        self.active = FixtureResult(FIXTURE, "live", best_of=3, live_map_scores={1: (1, 2)})
        self.finished = FixtureResult(FIXTURE, "finished", score=(2, 0), best_of=3,
                                      map_scores={1: (13, 1), 2: (13, 5)})
        self.map = dict(mapNumber=1, mapName="Nuke", status="live", team1Score=1, team2Score=2)
        self.live_map = dict(self.map, complete=True, missingRounds=[], rounds=cs_rounds("bab"))
        self.live = dict(matchId="match", team1Id="red", team2Id="blue", mapRounds=[self.live_map])
        self.game = dict(game_id="g1", map="Lotus", team1_score=1, team2_score=2)
        self.final_map = dict(self.map, id="m1", status="completed", team1Score=13, team2Score=1)

    def test_live_cs2_missing_series_score_still_checks_rounds_once(self):
        match = dict(id="match", eventName="Cup", startsAt=FIXTURE.scheduled_start,
                     team1Id="red", team2Id="blue", team1Name="Alpha", team2Name="Beta",
                     bestOf=3, status="live", maps=[self.map])
        self.api._request.side_effect = [{"data": match}, {"data": self.live}]
        result = self.api.fetch_result(FIXTURE, periods={1})
        self.assertEqual(result.round_winners, {1: {1: "b", 2: "a", 3: "b"}})
        self.assertEqual(result.map_stats[1]["bomb_detonations"], 1)
        self.assertEqual(self.api._request.call_count, 2)
        self.assertEqual(self.api._request.call_args.args, ("/cs2/live/match", {"include": "rounds"}))

    def test_cs2_rejects_mismatched_map_team_status_and_timeline(self):
        bad_maps = [
            {"team1Score": 2}, {"status": "completed"}, {"mapNumber": 2},
            {"mapName": "Mirage"}, {"isForfeit": True}, {"complete": False},
            {"missingRounds": [2]}, {"rounds": cs_rounds("aba")}, {"rounds": cs_rounds("ba")},
        ]
        for change in ({"winnerTeamId": "other"}, {"matchId": "other"}, {"round": 1},
                       {"winReason": "draw"}, {"winnerSide": "CT"}):
            rounds = cs_rounds("bab")
            rounds[1].update(change)
            bad_maps.append({"rounds": rounds})
        bad_snapshots = [dict(self.live, mapRounds=[dict(self.live_map, **change)]) for change in bad_maps]
        bad_snapshots.extend([dict(self.live, matchId="other"), dict(self.live, team2Id="red"),
                              dict(self.live, status="cancelled"), dict(self.live, bestOf=5),
                              dict(self.live, mapRounds=[self.live_map, self.live_map])])
        for payload in bad_snapshots:
            self.api._request.return_value = {"data": payload}
            actual = enrich(self.api, self.active, [self.map])
            self.assertEqual(actual, self.active, payload)

    def test_cs2_indexed_rounds_check_map_and_kills_and_limit_periods(self):
        rounds = cs_rounds("b" + "a" * 13)
        rounds[1]["killCount"] = 4
        rounds[2]["winReason"] = None
        detail = {"mapId": "m1", "rounds": rounds}
        self.api._request.return_value = {"data": detail}
        rows = [self.final_map, dict(self.final_map, id="m2", mapNumber=2, team2Score=5)]
        result = enrich(self.api, self.finished, rows, periods={1}, markets={"round_kills", "bomb_detonations"})
        self.assertEqual(set(result.round_winners), {1})
        self.assertEqual(result.map_stats[1]["round_kills"][1], 7)
        self.assertNotIn(2, result.map_stats[1]["round_kills"])
        self.assertNotIn("bomb_detonations", result.map_stats[1])
        self.api._request.assert_called_once_with("/cs2/maps/m1/rounds", None, allow_not_found=True)
        self.api._request.return_value = {"data": dict(detail, mapId="m2")}
        self.assertEqual(enrich(self.api, self.finished, rows, {1}, {"round_winner"}), self.finished)

    def test_cs2_missing_demo_uses_match_wide_fallback(self):
        history = dict(self.final_map, rounds=cs_rounds("b" + "a" * 13))
        self.api._request.side_effect = [{"data": {"dataAvailable": False}},
                                         {"data": dict(self.live, mapRounds=[history])}]
        result = enrich(self.api, self.finished, [self.final_map], markets={"pistol_winner"})
        self.assertEqual(result.round_winners[1][13], "a")

    def test_val_games_fallback_joins_by_id_and_score(self):
        active = replace(self.active, fixture=VAL)
        full = dict(self.game, rounds=val_rounds("bba"))
        for change in ({}, {"game_id": "wrong"}, {"team2_score": 1}, {"map_number": 2},
                       {"map": "Ascent"}, {"match_id": "other"}):
            data = {"match_id": "match", "games": [dict(full, **change)]}
            self.api._request.return_value = {"data": data}
            actual = enrich(self.api, active, [self.game])
            self.assertEqual(actual.round_winners, {} if change else {1: {1: "b", 2: "b", 3: "a"}})
        self.assertEqual(self.api._request.call_args.args[0], "/valorant/matches/match/games")
        self.api._request.side_effect = ProviderError("plan restricted")
        self.assertEqual(enrich(self.api, active, [self.game]), active)

    def test_val_ordered_games_reject_bad_progress_and_duplicates(self):
        active = replace(self.active, fixture=VAL, map_scores={1: (13, 1)}, live_map_scores={2: (1, 2)})
        first = dict(self.game, team1_score=13, team2_score=1, rounds=val_rounds("b" + "a" * 13))
        second = dict(self.game, map="Ascent", game_id="g2", rounds=val_rounds("abb"))
        result = enrich(self.api, active, [first, second], markets={"race_rounds"})
        self.assertEqual(result.round_winners[2], {1: "a", 2: "b", 3: "b"})
        self.assertEqual(result.round_winners[1][1], "b")
        first["rounds"] = val_rounds("a" * 13 + "b")  # round after match point
        second["rounds"][2]["score_after"] = {"team1": 2, "team2": 1}
        self.assertEqual(enrich(self.api, active, [first, second], markets={"race_rounds"}), active)
        self.assertEqual(enrich(self.api, active, [first, first], markets={"round_winner"}), active)
        self.api._request.assert_not_called()

    def test_val_halftime_side_switch_validated_when_present(self):
        rounds = val_rounds("b" + "a" * 13)
        for i, row in enumerate(rounds, 1):
            row["winning_half_side"] = "defense" if i == 1 or i > 12 else "attack"
        game = dict(self.game, team1_score=13, team2_score=1, rounds=rounds)
        final = replace(self.finished, fixture=VAL)
        self.assertEqual(enrich(self.api, final, [game], markets={"pistol_winner"}).round_winners[1][13], "a")
        rounds[12]["winning_half_side"] = "attack"
        self.assertEqual(enrich(self.api, final, [game], markets={"pistol_winner"}), final)
        self.api._request.assert_not_called()

    def test_half_split_only_if_unambiguous(self):
        cs = dict(self.final_map, team1Halves=[11, 2], team2Halves=[1, 0])
        result = enrich(self.api, self.finished, [cs], markets={"first_half"})
        self.assertEqual(result.map_stats[1]["first_half"], (11, 1))
        val = dict(self.game, team1_score=13, team2_score=1, team1_halves={"t": 2, "ct": 11},
                   team2_halves={"t": 1, "ct": 0})
        result = enrich(self.api, replace(self.finished, fixture=VAL), [val], markets={"first_half_1x2"})
        self.assertEqual(result.map_stats[1]["first_half"], (11, 1))
        self.api._request.assert_not_called()
        self.api._request.return_value = None
        inconsistent = dict(cs, team1Halves=[11, 0])
        self.assertEqual(enrich(self.api, self.finished, [inconsistent], markets={"first_half"}), self.finished)
        val.update(team2_score=11, team2_halves={"t": 1, "ct": 10})
        final = replace(self.finished, fixture=VAL, map_scores={1: (13, 11)})
        self.assertEqual(enrich(self.api, final, [val], markets={"first_half"}), final)

    def test_complete_players_unique_per_map_with_no_live_projection(self):
        roster = [dict(playerId=i, playerName=f"P{i}", teamId="red" if i < 5 else "blue",
                       mapId="m1", kills=i) for i in range(10)]
        cs = dict(self.final_map, playerStats=roster)
        result = enrich(self.api, self.finished, [cs], markets={"kill_h2h"})
        self.assertEqual(result.map_stats[1]["player_kills"]["P0"], 0)
        self.assertEqual(enrich(self.api, self.active, [self.map], markets={"player_kills"}), self.active)
        for change in ({"playerName": "p1"}, {"kills": None}, {"kills": True}, {"playerId": 1},
                       {"mapId": "m2"}, {"teamId": "blue"}):
            bad = dict(cs, playerStats=[dict(roster[0], **change)] + roster[1:])
            self.assertEqual(enrich(self.api, self.finished, [bad], markets={"player_kills"}), self.finished)
        self.api._request.assert_not_called()
        self.api._request.return_value = {"data": [cs]}
        result = enrich(self.api, self.finished, [self.final_map], markets={"player_kills"})
        self.assertEqual(result.map_stats[1]["player_kills"]["P9"], 9)
        self.api._request.assert_called_once_with("/cs2/matches/match/maps", None, allow_not_found=True)
        val = dict(self.game, team1_score=13, team2_score=1, players=[
            dict(player_id=i, handle=f"Q{i}", team_side="team1" if i < 5 else "team2", kills=i)
            for i in range(10)])
        result = enrich(self.api, replace(self.finished, fixture=VAL), [val], markets={"player_kills"})
        self.assertEqual(result.map_stats[1]["player_kills"]["Q9"], 9)
