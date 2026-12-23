import unittest
from functools import lru_cache
from types import SimpleNamespace

from src.result_identity import map_handicap_lines, total_maps_lines
from src.round_scoring import live_round_bounds
from src.settlement_engine import SettlementProposal, grade_result


def fixture(sport="CS2", a="Spirit", b="Vitality", a_id="team-a", b_id="team-b"):
    return SimpleNamespace(
        provider="cito", fixture_id="fixture-1", sport=sport,
        tournament="Test tournament", team_a=a, team_b=b,
        team_a_id=a_id, team_b_id=b_id, scheduled_start="2026-04-19T12:00:00Z",
    )


def metadata(**updates):
    bet = dict(api_provider="cito", fixture_id="fixture-1", sport="CStwo",
               team_a_id="team-a", team_b_id="team-b", market_type="match_winner",
               selected_side="b", period_number=None, line=None)
    bet.update(updates)
    return bet


def result(**updates):
    value = dict(fixture=fixture(), status="finished", score=(0, 3),
                 map_scores={1: (5, 13), 2: (10, 13), 3: (11, 13)}, regulation_score=None)
    value.update(updates)
    return SimpleNamespace(**value)


class TestSettlementEngine(unittest.TestCase):
    def test_round_bounds_against_possible_regulation_and_overtime_finishes(self):
        for sport in ("cs2", "valorant"):
            @lru_cache(None)
            def finishes(a, b):
                high, low = max(a, b), min(a, b)
                won_regulation = high == 13 and low <= 11
                if sport == "cs2":
                    won_overtime = high >= 16 and (high - 16) % 3 == 0 and high - low in (2, 3, 4)
                else:
                    won_overtime = low >= 12 and high - low == 2
                if won_regulation or won_overtime:
                    return frozenset({(a, b)})
                if high >= 30:
                    return frozenset()
                return finishes(a + 1, b) | finishes(a, b + 1)

            # Traverse only reachable in-progress scores and include multiple
            # overtime blocks. The cutoff still leaves more overtime finishes.
            remaining = [(0, 0)]
            visited = set()
            while remaining:
                a, b = remaining.pop()
                if (a, b) in visited or max(a, b) >= 21:
                    continue
                visited.add((a, b))
                possible = finishes(a, b)
                if possible == {(a, b)}:
                    self.assertIsNone(live_round_bounds((a, b), sport))
                    continue
                expected = (min(x + y for x, y in possible), min(x - y for x, y in possible), max(x - y for x, y in possible))
                self.assertEqual(live_round_bounds((a, b), sport), expected, (sport, a, b))
                remaining.extend(((a + 1, b), (a, b + 1)))

    def test_round_handicaps_and_totals_can_be_decided_during_the_map(self):
        total = metadata(market_type="map_total", period_number=2, line=20.5, selected_side="over", fixture_best_of=3)
        handicap = dict(total, market_type="map_handicap", line=4.5, selected_side="a")
        event = result(status="live", score=None, map_scores={}, best_of=3, live_map_scores={2: (11, 8)})
        self.assertEqual(grade_result(total, event).result, "Win")
        self.assertEqual(grade_result(dict(total, selected_side="under"), event).result, "Lose")
        self.assertIsNone(grade_result(dict(total, line=23.5), event).result)
        self.assertEqual(grade_result(handicap, event).result, "Win")
        self.assertEqual(grade_result(dict(handicap, selected_side="b", line=-4.5), event).result, "Lose")
        self.assertIsNone(grade_result(dict(handicap, line=2.5), event).result)  # CS2 overtime can lose by four.
        self.assertIsNone(grade_result(dict(total, period_number=1), event).result)
        self.assertIsNone(grade_result(dict(total, market_type="map_winner", line=None, selected_side="a"), event).result)
        event.fixture = fixture("Valorant")
        self.assertEqual(grade_result(dict(handicap, sport="Valorant", line=2.5), event).result, "Win")

    def test_round_markets_use_final_scores_include_overtime_and_reject_invalid_data(self):
        total = metadata(market_type="map_total", period_number=1, line=29.5, selected_side="over", fixture_best_of=3)
        handicap = dict(total, market_type="map_handicap", line=-2.5, selected_side="a")
        event = result(status="live", best_of=3, map_scores={1: (16, 13)}, live_map_scores={2: (10, 4)})
        self.assertEqual(grade_result(total, event).result, "Lose")
        self.assertEqual(grade_result(dict(total, selected_side="under"), event).result, "Win")
        self.assertEqual(grade_result(handicap, event).result, "Win")
        event.fixture = fixture(a="Vitality", b="Spirit", a_id="team-b", b_id="team-a")
        self.assertEqual(grade_result(handicap, event).result, "Lose")
        for changed in ({"line": 20}, {"line": -20.5}, {"period_number": 4}, {"selected_side": "a"}, {"fixture_best_of": 5}):
            self.assertIsNone(grade_result(dict(total, **changed), event).result)
        for invalid in (result(status="cancelled", best_of=3, live_map_scores={1: (12, 12)}),
                        result(status="live", best_of=3, map_scores={}, live_map_scores={1: (13, 9)}),
                        result(status="live", best_of=3, map_scores={}, live_map_scores={1: (15, 11)}),
                        result(status="finished", best_of=3, map_scores={}, live_map_scores={1: (12, 12)})):
            self.assertIsNone(grade_result(total, invalid).result)

    def test_total_maps_all_formats_and_possible_final_scores(self):
        def terminal_scores(a, b, target):
            if a == target or b == target:
                return {(a, b)}
            return terminal_scores(a + 1, b, target) | terminal_scores(a, b + 1, target)

        formats = {1: (), 3: (2.5,), 5: (3.5, 4.5), 7: (4.5, 5.5, 6.5)}
        for best_of, lines in formats.items():
            self.assertEqual(total_maps_lines(best_of), lines)
            target = best_of // 2 + 1
            for a in range(target + 1):
                for b in range(target + 1):
                    if a == b == target:
                        continue
                    for line in lines:
                        for side in ("over", "under"):
                            with self.subTest(best_of=best_of, score=(a, b), line=line, side=side):
                                over_outcomes = {sum(final) > line for final in terminal_scores(a, b, target)}
                                expected = None
                                if len(over_outcomes) == 1:
                                    expected = "Win" if over_outcomes.pop() == (side == "over") else "Lose"
                                market = metadata(market_type="maps_total", fixture_best_of=best_of,
                                                  line=line, selected_side=side)
                                event = result(status="live", score=None, best_of=best_of, completed_maps_score=(a, b))
                                self.assertEqual(grade_result(market, event).result, expected)
                                if max(a, b) == target:
                                    event = result(status="finished", score=(a, b), best_of=best_of)
                                    self.assertEqual(grade_result(market, event).result, expected)

    def test_total_maps_uses_verified_counts_and_linked_format(self):
        market = metadata(market_type="maps_total", fixture_best_of=3, line=2.5, selected_side="over")
        event = result(status="live", score=None, best_of=3, completed_maps_score=(1, 1))
        proposal = grade_result(market, event)
        self.assertEqual(proposal.result, "Win")
        self.assertIn("Possible final map count: 3.", proposal.note)
        self.assertEqual(grade_result(dict(market, selected_side="under"), event).result, "Lose")
        event.fixture = fixture(a="Vitality", b="Spirit", a_id="team-b", b_id="team-a")
        self.assertEqual(grade_result(market, event).result, "Win")
        for change in ({"line": 2}, {"line": 3.5}, {"line": -2.5}, {"fixture_best_of": None},
                       {"selected_side": "a"}, {"period_number": 1}):
            self.assertIsNone(grade_result(dict(market, **change), event).result)
        for invalid in (result(status="live", best_of=3, score=(1, 1), completed_maps_score=None),
                        result(status="live", best_of=5, completed_maps_score=(1, 1)),
                        result(status="live", best_of=3, completed_maps_score=(2, 2)),
                        result(status="cancelled", best_of=3, completed_maps_score=(1, 1)),
                        result(status="rescheduled", best_of=3, completed_maps_score=(1, 1)),
                        result(status="finished", best_of=3, score=(1, 1))):
            self.assertIsNone(grade_result(market, invalid).result)
        unsupported = fixture()
        unsupported.provider = "oddspapi"
        self.assertIsNone(grade_result(dict(market, api_provider="oddspapi"), result(fixture=unsupported, best_of=3, score=(2, 1))).result)

    def test_map_handicap_is_decided_as_soon_as_all_possible_series_scores_agree(self):
        event = result(status="live", score=None, best_of=3, completed_maps_score=(1, 0), map_scores={1: (13, 9)})
        handicap = metadata(market_type="match_handicap", fixture_best_of=3, line=1.5, selected_side="a")
        self.assertEqual(grade_result(handicap, event).result, "Win")
        self.assertEqual(grade_result(dict(handicap, line=-1.5, selected_side="b"), event).result, "Lose")
        self.assertIsNone(grade_result(dict(handicap, line=-1.5), event).result)
        self.assertIsNone(grade_result(dict(handicap, selected_side="b"), event).result)
        event.completed_maps_score = (1, 1)
        self.assertEqual(grade_result(dict(handicap, selected_side="b"), event).result, "Win")
        self.assertEqual(grade_result(dict(handicap, line=-1.5), event).result, "Lose")

    def test_best_of_five_requires_the_correct_number_of_maps(self):
        event = result(status="live", score=None, best_of=5, completed_maps_score=(1, 0))
        handicap = metadata(market_type="match_handicap", fixture_best_of=5, line=1.5, selected_side="a")
        self.assertIsNone(grade_result(handicap, event).result)
        self.assertEqual(grade_result(dict(handicap, line=2.5), event).result, "Win")
        event.completed_maps_score = (2, 0)
        self.assertEqual(grade_result(handicap, event).result, "Win")
        self.assertEqual(grade_result(dict(handicap, line=-1.5, selected_side="b"), event).result, "Lose")

    def test_handicap_all_valid_formats_lines_and_scores_against_possible_final_scores(self):
        def terminal_scores(a, b, target):
            if a == target or b == target:
                return {(a, b)}
            return terminal_scores(a + 1, b, target) | terminal_scores(a, b + 1, target)

        for best_of in (1, 3, 5, 7):
            target = best_of // 2 + 1
            for a in range(target + 1):
                for b in range(target + 1):
                    if a == b == target:
                        continue
                    for line in map_handicap_lines(best_of):
                        for side in ("a", "b"):
                            with self.subTest(best_of=best_of, score=(a, b), line=line, side=side):
                                possible = terminal_scores(a, b, target)
                                outcomes = set()
                                for final_a, final_b in possible:
                                    difference = final_a - final_b
                                    if side == "b":
                                        difference = -difference
                                    outcomes.add("Win" if difference + line > 0 else "Lose")
                                expected = None
                                if len(outcomes) == 1:
                                    expected = outcomes.pop()
                                market = metadata(market_type="match_handicap", fixture_best_of=best_of,
                                                  line=line, selected_side=side)
                                event = result(status="live", score=None, best_of=best_of, completed_maps_score=(a, b))
                                self.assertEqual(grade_result(market, event).result, expected)
                                if a == target or b == target:
                                    event = result(status="finished", score=(a, b), best_of=best_of)
                                    self.assertEqual(grade_result(market, event).result, expected)

    def test_handicap_uses_saved_participant_order_and_rejects_unverified_data(self):
        handicap = metadata(market_type="match_handicap", fixture_best_of=3, line=1.5)
        event = result(fixture=fixture(a="Vitality", b="Spirit", a_id="team-b", b_id="team-a"),
                       status="live", score=None, best_of=3, completed_maps_score=(1, 0))
        self.assertEqual(grade_result(handicap, event).result, "Win")
        for changed in ({"line": 1}, {"line": 2.5}, {"fixture_best_of": None}, {"period_number": 1}):
            self.assertIsNone(grade_result(dict(handicap, **changed), event).result)
        for invalid in (result(status="live", best_of=3, completed_maps_score=None),
                        result(status="live", best_of=5, completed_maps_score=(1, 0)),
                        result(status="live", best_of=3, completed_maps_score=(2, 2)),
                        result(status="cancelled", best_of=3, completed_maps_score=(1, 0)),
                        result(status="rescheduled", best_of=3, completed_maps_score=(1, 0)),
                        result(status="finished", best_of=3, score=(1, 1))):
            self.assertIsNone(grade_result(handicap, invalid).result)

    def test_spirit_vitality_match_and_map(self):
        self.assertEqual(grade_result(metadata(), result()).result, "Win")
        map_two = grade_result(metadata(market_type="map_winner", period_number=2), result())
        self.assertEqual(map_two, SettlementProposal("Win", "Map 2: Spirit 10-13 Vitality."))
        opposite = metadata(selected_side="a", market_type="map_winner", period_number=2)
        self.assertEqual(grade_result(opposite, result()).result, "Lose")

    def test_karmine_map_winner_differs_from_series_winner(self):
        event = result(fixture=fixture("Valorant", "Karmine Corp", "FUT"),
                       score=(1, 2), map_scores={1: (13, 9), 2: (9, 13), 3: (8, 13)})
        self.assertEqual(grade_result(metadata(sport="Valorant", selected_side="a"), event).result, "Lose")
        map_one = metadata(sport="Valorant", selected_side="a", market_type="map_winner", period_number=1)
        self.assertEqual(grade_result(map_one, event).result, "Win")

    def test_football_match_and_qualification_are_not_the_same(self):
        event = result(fixture=fixture("Football", "Atlético Madrid", "Barcelona"),
                       score=(1, 2), regulation_score=(1, 2))
        self.assertEqual(grade_result(metadata(sport="Soccer"), event).result, "Win")
        self.assertEqual(grade_result(metadata(sport="Football", market_type="match_1x2"), event).result, "Win")
        self.assertIsNone(grade_result(metadata(sport="Football", market_type="to_qualify"), event).result)

    def test_soccer_extra_time_never_used_for_regulation_market(self):
        event = result(fixture=fixture("Football"), score=(1, 2), regulation_score=(1, 1))
        self.assertIsNone(grade_result(metadata(sport="Football"), event).result)
        three_way = metadata(sport="Football", market_type="match_1x2", selected_side="draw")
        self.assertEqual(grade_result(three_way, event).result, "Win")
        self.assertEqual(grade_result(metadata(sport="Football", market_type="match_1x2"), event).result, "Lose")

    def test_missing_regulation_score_requires_review(self):
        event = result(fixture=fixture("Football"), score=(2, 1), regulation_score=None)
        self.assertIsNone(grade_result(metadata(sport="Football"), event).result)
        self.assertIsNone(grade_result(metadata(sport="Football", market_type="match_1x2"), event).result)

    def test_hockey_full_time_and_regulation_have_separate_scopes(self):
        event = result(fixture=fixture("Ice Hockey"), score=(2, 3), regulation_score=(2, 2))
        self.assertEqual(grade_result(metadata(sport="Hockey"), event).result, "Win")
        three_way = metadata(sport="Hockey", market_type="match_1x2", selected_side="draw")
        self.assertEqual(grade_result(three_way, event).result, "Win")

    def test_unfinished_and_cancelled_fixtures_never_get_a_proposal(self):
        for status in ("scheduled", "live", "cancelled", "postponed", "rescheduled", "unknown", "abandoned", "retired"):
            with self.subTest(status=status):
                self.assertIsNone(grade_result(metadata(), result(status=status)).result)

    def test_live_series_can_propose_a_verified_map_winner_only(self):
        event = result(status="live", score=None, map_scores={1: (13, 10), 2: (11, 13)})
        map_two = metadata(market_type="map_winner", period_number=2)
        self.assertEqual(grade_result(map_two, event), SettlementProposal("Win", "Map 2: Spirit 11-13 Vitality."))
        self.assertEqual(grade_result(dict(map_two, selected_side="a"), event).result, "Lose")
        self.assertIsNone(grade_result(metadata(), event).result)
        self.assertIsNone(grade_result(dict(map_two, period_number=3), event).result)
        for status in ("scheduled", "cancelled", "postponed", "rescheduled", "unknown"):
            self.assertIsNone(grade_result(map_two, result(status=status, map_scores={2: (11, 13)})).result)

    def test_provider_fixture_sport_and_participant_ids_must_match(self):
        for changed in (dict(api_provider="oddspapi"), dict(fixture_id="other"), dict(sport="Valorant"),
                        dict(team_a_id=None), dict(team_b_id="outsider"), dict(team_b_id="team-a")):
            with self.subTest(changed=changed):
                self.assertIsNone(grade_result(metadata(**changed), result()).result)

    def test_reversed_returned_participants_are_reoriented_using_ids(self):
        event = result(fixture=fixture(a="Vitality", b="Spirit", a_id="team-b", b_id="team-a"),
                       score=(3, 0), map_scores={2: (13, 10)})
        self.assertEqual(grade_result(metadata(), event).result, "Win")
        map_two = grade_result(metadata(market_type="map_winner", period_number=2), event)
        self.assertEqual(map_two, SettlementProposal("Win", "Map 2: Spirit 10-13 Vitality."))

    def test_names_are_not_used_as_replacements_for_participant_ids(self):
        event = result(fixture=fixture(a_id="", b_id="team-b"))
        self.assertIsNone(grade_result(metadata(), event).result)

    def test_returned_fixture_schedule_must_agree_with_saved_time(self):
        self.assertEqual(grade_result(metadata(scheduled_start="2026-04-19T13:00:00+01:00"), result()).result, "Win")
        for value in (None, "2026-04-19T12:00:00", "2026-04-19T12:01:00Z"):
            self.assertIsNone(grade_result(metadata(scheduled_start=value), result()).result)

    def test_match_draw_and_unplayed_or_tied_map_require_review(self):
        self.assertIsNone(grade_result(metadata(), result(score=(1, 1))).result)
        for maps in ({}, {2: (12, 12)}, {1: (5, 13)}, {2: (10, None)}):
            with self.subTest(maps=maps):
                value = grade_result(metadata(market_type="map_winner", period_number=2), result(map_scores=maps))
                self.assertIsNone(value.result)
        draw = metadata(market_type="match_1x2", selected_side="draw")
        self.assertEqual(grade_result(draw, result(score=(1, 1))).result, "Win")

    def test_bad_score_market_or_selection_never_guessed(self):
        for score in (None, (1,), (1, -1), (False, 1), (1, 2.5), ("0", "3")):
            with self.subTest(score=score):
                self.assertIsNone(grade_result(metadata(), result(score=score)).result)
        for changed in (dict(market_type="match_handicap", line=-1.5), dict(market_type="unknown"),
                        dict(selected_side="draw"), dict(selected_side="over"),
                        dict(market_type="map_winner", period_number=0),
                        dict(market_type="map_winner", period_number=True)):
            with self.subTest(changed=changed):
                self.assertIsNone(grade_result(metadata(**changed), result()).result)

    def test_pure_grading_does_not_mutate_saved_metadata_or_fixture(self):
        saved = metadata()
        event = result()
        saved_copy = saved.copy()
        scores_copy = event.map_scores.copy()
        self.assertEqual(grade_result(saved, event).result, "Win")
        self.assertEqual(saved, saved_copy)
        self.assertEqual(event.map_scores, scores_copy)


if __name__ == "__main__":
    unittest.main()
