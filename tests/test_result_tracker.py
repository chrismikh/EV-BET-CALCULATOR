import unittest
from datetime import date, datetime, timedelta, timezone
from unittest.mock import Mock, patch

from src.result_identity import canonical_sport, metadata_describes_bet, metadata_describes_fixture
from src.result_providers import Fixture, FixtureResult
from src.result_tracker import ResultTracker, fixture_metadata, proposal_matches_bet


def fixture(subject="cs2", fixture_id="match-1", start=None, provider="cito", best_of=None):
    if start is None:
        start = datetime.now(timezone.utc) - timedelta(days=1)
    return Fixture(provider, fixture_id, subject, "IEM Rio", "Spirit", "Vitality",
                   "team-a", "team-b", start.isoformat(), best_of=best_of)


def row(bet_id, *, sport="CStwo", selection="Match: Vitality", amount=10, result=""):
    return (bet_id, sport, "IEM Rio", "Spirit vs Vitality", selection, "NOT LIVE",
            2.0, amount, result, 0, "2026-04-19", "Bookmaker")


class ResultTrackerTests(unittest.TestCase):
    def setUp(self):
        self.tracker = ResultTracker()
        self.fixture = fixture()
        self.source = Mock()
        self.source.supports.return_value = True
        self.source.fetch_result.return_value = FixtureResult(
            self.fixture, "finished", (0, 3), {1: (5, 13), 2: (10, 13), 3: (11, 13)},
        )
        self.keys = {"cito": "fake-key"}
        builder = patch("src.result_tracker.build_providers", return_value={"cito": self.source})
        self.build = builder.start()
        self.addCleanup(builder.stop)

    def linked(self, market="match_winner", side="b", period=None, line=None):
        return fixture_metadata(self.fixture, market, side, period, line)

    def test_round_bets_refresh_live_data_early_and_share_requests(self):
        self.fixture = fixture(start=datetime.now(timezone.utc) - timedelta(minutes=10), best_of=3)
        rows = [row("series"), row("over", selection="1st Map: Over 20.5 rounds (incl. OT)"),
                row("plus", selection="1st Map: +4.5 Spirit (incl. OT)")]
        meta = {"series": self.linked(), "over": self.linked("map_total", "over", period=1, line=20.5),
                "plus": self.linked("map_handicap", "a", period=1, line=4.5)}
        self.source.fetch_result.return_value = FixtureResult(self.fixture, "live", best_of=3, live_map_scores={1: (3, 3)})
        with patch("src.result_tracker.time.monotonic", return_value=100) as clock:
            initial = self.tracker.check(self.keys, rows, meta, automatic=True)
            self.assertEqual([item.status for item in initial], ["Awaiting result", "Awaiting round result", "Awaiting round result"])
            self.source.fetch_result.assert_called_once()
            self.source.fetch_result.return_value = FixtureResult(self.fixture, "live", best_of=3, live_map_scores={1: (11, 8)})
            clock.return_value += 299
            self.assertIsNone(self.tracker.check(self.keys, rows, meta, automatic=True)[1].result)
            clock.return_value += 1
            updated = self.tracker.check(self.keys, rows, meta, automatic=True)
            self.assertEqual([item.result for item in updated], [None, "Win", "Win"])
            self.assertEqual(self.source.fetch_result.call_count, 2)
        self.assertTrue(proposal_matches_bet(updated[1], rows[1], meta["over"]))
        self.assertFalse(proposal_matches_bet(updated[1], rows[1], dict(meta["over"], period_number=2)))

    def test_auto_check_refreshes_total_maps_and_proposes_both_sides_at_one_one(self):
        self.fixture = fixture(start=datetime.now(timezone.utc) - timedelta(minutes=60), best_of=3)
        rows = [row("series"), row("over", selection="Total maps: Over 2.5"),
                row("under", selection="Total maps: Under 2.5")]
        meta = {"series": self.linked(), "over": self.linked("maps_total", "over", line=2.5),
                "under": self.linked("maps_total", "under", line=2.5)}
        self.source.fetch_result.return_value = FixtureResult(self.fixture, "live", best_of=3, completed_maps_score=(1, 0))
        with patch("src.result_tracker.time.monotonic", return_value=100) as clock:
            initial = self.tracker.check(self.keys, rows, meta, automatic=True)
            self.assertEqual([item.status for item in initial], ["Awaiting result", "Awaiting total maps result", "Awaiting total maps result"])
            self.source.fetch_result.assert_called_once()
            self.source.fetch_result.return_value = FixtureResult(self.fixture, "live", best_of=3, completed_maps_score=(1, 1))
            clock.return_value += 1799
            self.assertIsNone(self.tracker.check(self.keys, rows, meta, automatic=True)[1].result)
            clock.return_value += 1
            updated = self.tracker.check(self.keys, rows, meta, automatic=True)
            self.assertEqual([item.result for item in updated], [None, "Win", "Lose"])
            self.assertEqual(self.source.fetch_result.call_count, 2)
        self.assertTrue(proposal_matches_bet(updated[1], rows[1], meta["over"]))
        self.assertFalse(proposal_matches_bet(updated[1], rows[1], dict(meta["over"], selected_side="under")))
        self.assertFalse(proposal_matches_bet(updated[1], rows[1], dict(meta["over"], line=3.5)))

    def test_auto_check_proposes_locked_handicaps_during_series_with_single_request(self):
        self.fixture = fixture(start=datetime.now(timezone.utc) - timedelta(minutes=60), best_of=3)
        rows = [row("plus", selection="Match: +1.5 Spirit"), row("minus", selection="Match: -1.5 Vitality"), row("series")]
        meta = {"plus": self.linked("match_handicap", "a", line=1.5),
                "minus": self.linked("match_handicap", "b", line=-1.5),
                "series": self.linked()}
        self.source.fetch_result.return_value = FixtureResult(self.fixture, "live", map_scores={1: (13, 9)},
                                                              best_of=3, completed_maps_score=(1, 0))
        checked = self.tracker.check(self.keys, rows, meta, automatic=True)
        self.assertEqual([item.result for item in checked], ["Win", "Lose", None])
        self.source.fetch_result.assert_called_once()
        self.assertTrue(proposal_matches_bet(checked[0], rows[0], meta["plus"]))
        self.assertFalse(proposal_matches_bet(checked[0], rows[0], dict(meta["plus"], line=-1.5)))
        self.assertFalse(proposal_matches_bet(checked[0], rows[0], dict(meta["plus"], fixture_best_of=5)))

    def test_unknown_format_or_changed_handicap_description_does_not_grade(self):
        self.fixture = fixture(best_of=3)
        meta = self.linked("match_handicap", "b", line=1.5)
        pending = row("handicap", selection="Match: +1.5 Vitality")
        for invalid in (dict(meta, fixture_best_of=None), dict(meta, line=-1.5), dict(meta, line=1), dict(meta, period_number=2)):
            checked = self.tracker.check(self.keys, [pending], {"handicap": invalid})
            self.assertIsNone(checked[0].result)
        self.source.fetch_result.assert_not_called()

    def test_multiple_pending_bets_share_one_result_lookup_and_preserve_original_snapshot(self):
        match = row("match")
        losing_map = row("map", selection="2nd Map: Spirit")
        meta = {"match": self.linked(), "map": self.linked("map_winner", "a", 2)}
        before = {bid: values.copy() for bid, values in meta.items()}
        review = self.tracker.check(self.keys, [match, losing_map], meta)
        self.source.fetch_result.assert_called_once_with(self.fixture)
        self.assertEqual([item.result for item in review], ["Win", "Lose"])
        self.assertIn("Map 2: Spirit 10-13 Vitality.", review[1].note)
        self.assertEqual(meta, before)
        self.assertEqual(review[0].expected["bet_amount"], 10)
        self.assertEqual(match[8], "")
        self.assertTrue(proposal_matches_bet(review[0], match, meta["match"]))

    def test_reject_stale_review_on_edit_relink_or_settlement(self):
        pending = row("match")
        meta = self.linked()
        item = self.tracker.check(self.keys, [pending], {"match": meta})[0]
        self.assertTrue(proposal_matches_bet(item, pending, meta))
        for updated in (
            row("match", amount=20),
            row("match", result="Lose"),
            row("match", selection="Match: Spirit"),
            row("another-id"),
        ):
            self.assertFalse(proposal_matches_bet(item, updated, meta))
        self.assertFalse(proposal_matches_bet(item, pending, dict(meta, fixture_id="different")))
        self.assertFalse(proposal_matches_bet(item, pending, {}))

    def test_invalid_or_untracked_bets_do_not_request_results(self):
        rows = [row("done", result="Win"), row("cancelled", result="Void"), row("manual"),
                row("no-stake", amount=None), row("nan", amount=float("nan")),
                row("changed", selection="Match: Spirit"), row("custom"),
                row("unsupported", selection="Match 1x2: Draw")]
        meta = {r[0]: self.linked() for r in rows if r[0] != "manual"}
        meta["custom"] = dict(meta["custom"], market_type=None, selected_side=None)
        meta["unsupported"] = dict(meta["unsupported"], market_type="match_1x2", selected_side="draw")
        review = self.tracker.check(self.keys, rows, meta)
        self.assertEqual(len(review), 6)
        self.assertTrue(all(item.result is None for item in review))
        self.source.fetch_result.assert_not_called()
        self.assertIn("Stored text", review[3].note)
        self.assertIn("does not provide", review[5].note)

    def test_scheduled_and_recent_fixtures_are_skipped_automatically(self):
        self.fixture = fixture(start=datetime.now(timezone.utc) + timedelta(hours=1))
        pending = row("match")
        review = self.tracker.check(self.keys, [pending], {"match": self.linked()})
        self.assertEqual(review[0].status, "Scheduled")
        self.fixture = fixture(start=datetime.now(timezone.utc) - timedelta(hours=2))
        review = self.tracker.check(self.keys, [pending], {"match": self.linked()}, automatic=True)
        self.assertEqual(review[0].status, "Awaiting result")
        self.source.fetch_result.assert_not_called()

    def test_missing_linked_key_does_not_grade(self):
        pending = row("match")
        review = self.tracker.check({}, [pending], {"match": self.linked()})
        self.assertIsNone(review[0].result)
        self.assertIn("key is not configured", review[0].note)
        self.source.fetch_result.assert_not_called()

    def test_failed_check_and_cache_retries_share_one_call_per_fixture(self):
        pending = [row("one"), row("two")]
        meta = {r[0]: self.linked() for r in pending}
        self.source.fetch_result.side_effect = RuntimeError("sensitive secret")
        with patch("src.result_tracker.time.monotonic", return_value=100) as clock:
            for _ in range(2):
                review = self.tracker.check(self.keys, pending, meta, automatic=True)
                self.assertTrue(all(item.result is None and "sensitive" not in item.note for item in review))
            self.assertEqual(self.source.fetch_result.call_count, 1)
            clock.return_value += 3600
            self.tracker.check(self.keys, pending, meta, automatic=True)
            self.assertEqual(self.source.fetch_result.call_count, 1)
            clock.return_value += 14400
            self.tracker.check(self.keys, pending, meta, automatic=True)
            self.assertEqual(self.source.fetch_result.call_count, 2)

    def test_final_result_has_long_automatic_cache_and_short_manual_refresh(self):
        pending = row("match")
        metadata = {"match": self.linked()}
        with patch("src.result_tracker.time.monotonic", return_value=100) as clock:
            self.tracker.check(self.keys, [pending], metadata, automatic=True)
            clock.return_value += 1800
            self.tracker.check(self.keys, [pending], metadata, automatic=True)
            self.assertEqual(self.source.fetch_result.call_count, 1)
            self.tracker.check(self.keys, [pending], metadata)
            self.assertEqual(self.source.fetch_result.call_count, 2)

    def test_manual_map_checks_refresh_live_data_after_one_minute(self):
        pending = row("map", selection="2nd Map: Vitality")
        meta = {"map": self.linked("map_winner", "b", 2)}
        self.source.fetch_result.return_value = FixtureResult(self.fixture, "live", map_scores={1: (13, 10)})
        with patch("src.result_tracker.time.monotonic", return_value=100) as clock:
            initial = self.tracker.check(self.keys, [pending], meta)[0]
            self.assertEqual(initial.status, "Awaiting map result")
            self.source.fetch_result.return_value = FixtureResult(self.fixture, "live", map_scores={1: (13, 10), 2: (11, 13)})
            clock.return_value += 59
            self.assertIsNone(self.tracker.check(self.keys, [pending], meta)[0].result)
            self.assertEqual(self.source.fetch_result.call_count, 1)
            clock.return_value += 1
            updated = self.tracker.check(self.keys, [pending], meta)[0]
            self.assertEqual(updated.result, "Win")
            self.assertEqual(updated.status, "Ready for review")
            self.assertEqual(self.source.fetch_result.call_count, 2)

    def test_automatic_live_map_check_does_not_wait_for_the_whole_series(self):
        self.fixture = fixture(start=datetime.now(timezone.utc) - timedelta(minutes=100))
        rows = [row("series"), row("map2", selection="2nd Map: Vitality"), row("map3", selection="3rd Map: Vitality")]
        meta = {"series": self.linked(), "map2": self.linked("map_winner", "b", 2),
                "map3": self.linked("map_winner", "b", 3)}
        self.source.fetch_result.return_value = FixtureResult(self.fixture, "live", map_scores={1: (13, 10)})
        with patch("src.result_tracker.time.monotonic", return_value=100) as clock:
            checked = self.tracker.check(self.keys, rows, meta, automatic=True)
            self.assertEqual([item.status for item in checked], ["Awaiting result", "Awaiting map result", "Awaiting result"])
            self.assertEqual(self.source.fetch_result.call_count, 1)
            self.source.fetch_result.return_value = FixtureResult(self.fixture, "live", map_scores={1: (13, 10), 2: (11, 13)})
            clock.return_value += 1799
            self.assertIsNone(self.tracker.check(self.keys, rows, meta, automatic=True)[1].result)
            clock.return_value += 1
            updated = self.tracker.check(self.keys, rows, meta, automatic=True)
            self.assertEqual([item.result for item in updated], [None, "Win", None])
            self.assertEqual(self.source.fetch_result.call_count, 2)

    def test_automatic_check_preserves_manual_early_map_proposal(self):
        self.fixture = fixture(start=datetime.now(timezone.utc) - timedelta(minutes=20))
        pending = row("map", selection="1st Map: Vitality")
        meta = {"map": self.linked("map_winner", "b", 1)}
        self.source.fetch_result.return_value = FixtureResult(self.fixture, "live", map_scores={1: (5, 13)})
        self.assertEqual(self.tracker.check(self.keys, [pending], meta, automatic=True)[0].status, "Awaiting result")
        self.source.fetch_result.assert_not_called()
        self.assertEqual(self.tracker.check(self.keys, [pending], meta)[0].result, "Win")
        self.assertEqual(self.tracker.check(self.keys, [pending], meta, automatic=True)[0].result, "Win")
        self.source.fetch_result.assert_called_once()

    def test_old_automatic_missing_map_result_does_not_poll_every_half_hour(self):
        pending = row("map", selection="2nd Map: Vitality")
        meta = {"map": self.linked("map_winner", "b", 2)}
        self.source.fetch_result.return_value = FixtureResult(self.fixture, "unknown")
        with patch("src.result_tracker.time.monotonic", return_value=100) as clock:
            self.tracker.check(self.keys, [pending], meta, automatic=True)
            clock.return_value += 1800
            self.tracker.check(self.keys, [pending], meta, automatic=True)
            self.assertEqual(self.source.fetch_result.call_count, 1)

    def test_automatic_shared_fixture_cache_respects_map_polling_even_if_series_comes_first(self):
        self.fixture = fixture(start=datetime.now(timezone.utc) - timedelta(hours=5))
        rows = [row("series"), row("map2", selection="2nd Map: Vitality")]
        metadata = {"series": self.linked(), "map2": self.linked("map_winner", "b", 2)}
        self.source.fetch_result.return_value = FixtureResult(self.fixture, "live", map_scores={1: (13, 10)})
        with patch("src.result_tracker.time.monotonic", return_value=100) as clock:
            self.tracker.check(self.keys, rows, metadata, automatic=True)
            self.source.fetch_result.return_value = FixtureResult(self.fixture, "live", map_scores={1: (13, 10), 2: (11, 13)})
            clock.return_value += 1800
            checked = self.tracker.check(self.keys, rows, metadata, automatic=True)
            self.assertEqual([item.result for item in checked], [None, "Win"])
            self.assertEqual(self.source.fetch_result.call_count, 2)

    def test_key_change_invalidates_only_that_providers_cached_results(self):
        sports = Mock()
        self.build.side_effect = lambda keys: {
            name: {"cito": self.source, "api_sports": sports}[name] for name in keys
        }
        pending = row("match")
        metadata = {"match": self.linked()}
        self.tracker.check(self.keys, [pending], metadata)
        self.tracker.check(dict(self.keys, api_sports="fake-sports-key"), [pending], metadata)
        self.assertEqual(self.source.fetch_result.call_count, 1)
        self.tracker.check({"cito": "replacement-key"}, [pending], metadata)
        self.assertEqual(self.source.fetch_result.call_count, 2)
        review = self.tracker.check({}, [pending], metadata)
        self.assertIsNone(review[0].result)
        self.assertEqual(self.source.fetch_result.call_count, 2)

    def test_batch_cap_defers_older_unchecked_fixtures_to_the_next_tick(self):
        def result_for(f):
            return FixtureResult(f, "finished", (0, 3))

        self.source.fetch_result.side_effect = result_for
        rows = [row(str(i)) for i in range(7)]
        metadata = {r[0]: fixture_metadata(fixture(fixture_id=r[0]), "match_winner", "b") for r in rows}
        first = self.tracker.check(self.keys, rows, metadata, automatic=True)
        self.assertEqual(self.source.fetch_result.call_count, 5)
        self.assertEqual(sum(bool(item.result) for item in first), 5)
        second = self.tracker.check(self.keys, rows, metadata, automatic=True)
        self.assertEqual(self.source.fetch_result.call_count, 7)
        self.assertTrue(all(item.result == "Win" for item in second))

    def test_lookup_reuses_date_feed_when_search_text_and_sport_alias_change(self):
        self.source.search_fixtures.return_value = [self.fixture]
        scheduled_date = datetime.fromisoformat(self.fixture.scheduled_start).date()
        first = self.tracker.search(self.keys, "CStwo", scheduled_date, "Spirit")
        second = self.tracker.search(self.keys, "Counter-Strike 2", scheduled_date, "Vitality")
        empty = self.tracker.search(self.keys, "CS2", scheduled_date, "Not present")
        self.assertEqual(first, [self.fixture])
        self.assertEqual(second, first)
        self.assertEqual(empty, [])
        self.source.search_fixtures.assert_called_once_with("CStwo", scheduled_date, "")

    def test_local_date_finds_fnatic_after_midnight_in_two_utc_day_feeds(self):
        local_zone = timezone(timedelta(hours=2))
        december_19 = date(2026, 12, 19)
        december_20 = date(2026, 12, 20)
        fnatic = Fixture("cito", "val-match-803553", "valorant", "SEN City Classic 2026",
                         "Sentinels", "FNATIC", "val-team-2", "val-team-2593", "2026-12-19T23:30:00+00:00")
        thieves = Fixture("cito", "val-match-803555", "valorant", "SEN City Classic 2026",
                          "Sentinels", "100 Thieves", "val-team-2", "val-team-120", "2026-12-20T06:30:00+00:00")
        yesterday = fixture("valorant", "yesterday", datetime(2026, 12, 19, 21, 59, tzinfo=timezone.utc))
        tomorrow = fixture("valorant", "tomorrow", datetime(2026, 12, 20, 22, 0, tzinfo=timezone.utc))
        feeds = {december_19: [yesterday, fnatic], december_20: [thieves, tomorrow]}
        self.source.search_fixtures.side_effect = lambda sport, day, query: feeds[day]
        matches = self.tracker.search(self.keys, "Valorant", december_20, "", zone=local_zone)
        self.assertEqual(matches, [fnatic, thieves])
        self.assertEqual(self.source.search_fixtures.call_count, 2)
        matches = self.tracker.search(self.keys, "Valorant", december_20, "Sentinels vs Fnatic", zone=local_zone)
        self.assertEqual(matches, [fnatic])
        self.assertEqual(self.source.search_fixtures.call_count, 2)

    def test_local_date_search_in_negative_offset_and_excludes_upper_boundary(self):
        local_zone = timezone(timedelta(hours=-5))
        selected = date(2026, 12, 19)
        next_day = date(2026, 12, 20)
        evening = fixture(start=datetime(2026, 12, 20, 4, 59, tzinfo=timezone.utc), fixture_id="evening")
        following_day = fixture(start=datetime(2026, 12, 20, 5, 0, tzinfo=timezone.utc), fixture_id="following")
        self.source.search_fixtures.side_effect = lambda sport, day, query: [] if day == selected else [evening, following_day]
        self.assertEqual(self.tracker.search(self.keys, "CS2", selected, "", zone=local_zone), [evening])
        self.assertEqual([call.args[1] for call in self.source.search_fixtures.call_args_list], [selected, next_day])

    def test_partial_local_day_lookup_does_not_offer_incomplete_matches(self):
        local_zone = timezone(timedelta(hours=2))
        old_match = fixture(start=datetime(2026, 12, 19, 23, 30, tzinfo=timezone.utc))
        self.source.search_fixtures.side_effect = [[old_match], RuntimeError("network failure")]
        with self.assertRaisesRegex(ValueError, "lookup failed"):
            self.tracker.search(self.keys, "CS2", date(2026, 12, 20), "", zone=local_zone)

    def test_failed_lookup_is_throttled_and_does_not_reveal_raw_error(self):
        self.source.search_fixtures.side_effect = RuntimeError("secret-in-url")
        scheduled_date = datetime.fromisoformat(self.fixture.scheduled_start).date()
        with patch("src.result_tracker.time.monotonic", return_value=100):
            for query in ("Spirit", "Vitality"):
                with self.assertRaises(ValueError) as raised:
                    self.tracker.search(self.keys, "cs2", scheduled_date, query)
                self.assertNotIn("secret", str(raised.exception))
        self.source.search_fixtures.assert_called_once()

    def test_the_same_aliases_work_for_search_and_saved_fixture_identity(self):
        hockey = fixture(subject="Ice Hockey", provider="api_sports")
        meta = fixture_metadata(hockey, "match_winner", "b")
        pending = row("hockey", sport="Hockey")
        self.assertTrue(metadata_describes_fixture(pending, meta))
        self.assertTrue(metadata_describes_bet(pending, meta))
        self.assertFalse(metadata_describes_bet(pending, dict(meta, market_type="map_winner", period_number=2)))
        for label in ("CS2", "CStwo", "Counter-Strike 2"):
            self.assertEqual(canonical_sport(label), "cs2")
        self.assertEqual(canonical_sport("Dota 2"), "dota2")
        self.assertEqual(canonical_sport("League of Legends"), "lol")


if __name__ == "__main__":
    unittest.main()
