"""Cito tennis singles and UFC. Use the same quota and session as other Cito sports."""
from __future__ import annotations

from urllib.parse import quote

try:
    from .result_providers import (
        FixtureResult, ProviderError, _dict, _forfeit, _int, _list, _make_fixture,
        _same_schedule, _score, _str, canonical_sport, filter_fixtures,
    )
except ImportError:
    from result_providers import (
        FixtureResult, ProviderError, _dict, _forfeit, _int, _list, _make_fixture,
        _same_schedule, _score, _str, canonical_sport, filter_fixtures,
    )


def _status(row):
    if row.get("isCancelled") or _forfeit(row):
        return "cancelled"
    return {
        "scheduled": "scheduled", "upcoming": "scheduled", "in_progress": "live",
        "live": "live", "completed": "finished", "cancelled": "cancelled",
        "canceled": "cancelled", "postponed": "postponed",
    }.get(_str(row.get("status")).casefold(), "unknown")


def _tennis_request(provider, path, params=None):
    # Tennis returns top-level fields, not the usual Cito data envelope.
    body = provider._get("/tennis/" + path, params, {"x-api-key": provider._api_key},
                         allow_not_found=params is None)
    if body is None and params is None:
        return {}
    if _dict(body).get("success") is not True:
        raise ProviderError("cito returned an unrecognized tennis response")
    if _dict(body.get("delayed")).get("ready") is False:
        raise ProviderError("cito is preparing delayed tennis data. Retry in a minute.")
    return body


def _player_id(player):
    return _str(player.get("canonical_id") or player.get("id"))


def _tennis_fixture(row):
    if (row.get("is_simulated") or row.get("start_time_known") is False or
            row.get("is_doubles") or _str(row.get("match_type")).casefold() == "doubles" or
            any(row.get(k) for k in ("winner_partner_id", "loser_partner_id",
                                     "player1_partner_id", "player2_partner_id"))):
        return None
    a, b = _dict(row.get("player1")), _dict(row.get("player2"))
    if not a and not b and _status(row) == "finished":
        a, b = _dict(row.get("winner")), _dict(row.get("loser"))
    if a.get("partner_id") or b.get("partner_id"):
        return None
    best_of = _int(row.get("best_of"))
    return _make_fixture(
        "cito", row.get("canonical_id") or row.get("id") or row.get("match_id"), "tennis",
        row.get("tournament_name") or _dict(row.get("tournament")).get("name"),
        a.get("name"), b.get("name"), _player_id(a), _player_id(b),
        row.get("scheduled_at") or row.get("starts_at"), _status(row),
        best_of if best_of in {3, 5} else None,
    )


def _ufc_fixture(event, row):
    fighters = _list(row.get("fighters"))
    if len(fighters) != 2 or (row.get("eventSlug") and row["eventSlug"] != event.get("slug")):
        return None
    a, b = map(_dict, fighters)
    if any(f.get("boutId") is not None and _str(f["boutId"]) != _str(row.get("id")) for f in (a, b)):
        return None
    status = _status(event)
    if status not in {"cancelled", "postponed"}:
        status = _status(row)
    # The per-corner "id" changes with the bout. Use the fighter identities.
    return _make_fixture(
        "cito", row.get("id"), "mma", event.get("title"),
        a.get("fighterName"), b.get("fighterName"),
        a.get("fighterId") or a.get("fighterSlug"), b.get("fighterId") or b.get("fighterSlug"),
        event.get("startsAt"), status,
    )


def search(provider, sport, scheduled_date, query=""):
    if canonical_sport(sport) == "tennis":
        # Without a limit, schedule includes the whole UTC day, including live matches.
        body = _tennis_request(provider, "schedule", {"date": scheduled_date.isoformat()})
        rows = body.get("items")
        if (not isinstance(rows, list) or body.get("has_next") or
                (_int(body.get("total")) or 0) > len(rows)):
            raise ProviderError("cito returned an incomplete tennis schedule")
        fixtures = (_tennis_fixture(_dict(row)) for row in rows)
    elif canonical_sport(sport) == "mma":
        # Every bout shares its event's advertised start time. Fetch the recent
        # and upcoming cards together, without making one request per fight.
        events = provider._request("/ufc/events", {"includeBouts": "true", "limit": 20})["data"]
        if not isinstance(events, list):
            raise ProviderError("cito returned an unrecognized UFC schedule")
        fixtures = (_ufc_fixture(event, _dict(row)) for event in map(_dict, events)
                    for row in _list(event.get("bouts")))
    else:
        raise ProviderError("Unsupported individual sport")
    return filter_fixtures([f for f in fixtures if f is not None], scheduled_date, query)


def _tennis_sets(row, finished, target):
    """Only grade a consistent prefix of completed ordinary singles sets."""
    completed, wins = {}, [0, 0]
    for index, item in enumerate(_list(row.get("sets")), 1):
        item = _dict(item)
        if _int(item.get("set_number")) != index or index > 2 * target - 1:
            return None
        if not finished and item.get("is_completed") is not True:
            continue
        if index != len(completed) + 1 or max(wins) == target or item.get("is_completed", True) is not True:
            return None
        games = _score(item.get("player1_games"), item.get("player2_games"))
        # On the archived endpoint player1 is always the match winner.
        if finished and ("winner_games" in item or "loser_games" in item):
            pair = _score(item.get("winner_games"), item.get("loser_games"))
            if pair is None or (("player1_games" in item or "player2_games" in item) and games != pair):
                return None
            games = pair
        if games is None or not ((max(games) == 6 and min(games) <= 4) or
                                 (max(games) == 7 and min(games) in (5, 6))):
            return None
        completed[index] = games
        wins[int(games[1] > games[0])] += 1
    if finished and not completed and row.get("sets") in (None, []):
        # Some feeds have only the explicit sets tally. No set-level proposal.
        pair = _score(row.get("winner_sets_won"), row.get("loser_sets_won"))
        if pair is None or pair[0] != target or pair[1] >= target:
            return None
        wins = list(pair)
    for index, name in enumerate(("player1", "player2")):
        for value in (row.get(name + "_sets"), _dict(row.get(name)).get("sets_won"),
                      row.get(("winner_sets_won", "loser_sets_won")[index]) if finished else None):
            if value is not None and _int(value) != wins[index]:
                return None
    return completed, tuple(wins)


def _tennis_result(actual, row):
    finished = actual.status == "finished"
    outcome = _str(row.get("outcome")).upper()
    if outcome and outcome != "COMPLETED":
        return FixtureResult(actual, "cancelled")
    if not actual.best_of or (not finished and outcome):
        return FixtureResult(actual, "unknown")
    target = actual.best_of // 2 + 1
    parsed = _tennis_sets(row, finished, target)
    if parsed is None:
        return FixtureResult(actual, "unknown")
    sets, score = parsed
    if finished:
        winners = {_str(row.get("winner_id")), _player_id(_dict(row.get("winner")))} - {""}
        losers = {_str(row.get("loser_id")), _player_id(_dict(row.get("loser")))} - {""}
        if (outcome != "COMPLETED" or row.get("result_available") is False or
                score[0] != target or winners != {actual.team_a_id} or losers - {actual.team_b_id} or
                _dict(row.get("player1")).get("is_winner") is False or
                _dict(row.get("player2")).get("is_winner") is True or
                _str(row.get("winner_side")).lower() not in ("", "1", "player1")):
            return FixtureResult(actual, "unknown")
    return FixtureResult(actual, actual.status, score if finished else None, sets,
                         best_of=actual.best_of, completed_maps_score=score if sets else None)


def _ufc_result(actual, row):
    fighters = list(map(_dict, row["fighters"]))
    outcomes = [_str(f.get("outcome")).casefold() for f in fighters]
    slugs = [_str(f.get("fighterSlug")) for f in fighters]
    method = _str(row.get("method")).casefold()
    ordinary = {"ko/tko", "ko", "tko", "sub", "submission", "technical submission",
                "u-dec", "s-dec", "m-dec", "dq", "disqualification", "decision",
                "decision - unanimous", "decision - split", "decision - majority",
                "unanimous decision", "split decision", "majority decision"}
    if (method not in ordinary or _str(row.get("outcome")).casefold() not in ("", "win") or
            sorted(outcomes) != ["loss", "win"] or not all(slugs) or slugs[0] == slugs[1] or
            slugs[outcomes.index("win")] != _str(row.get("winnerFighterSlug"))):
        return FixtureResult(actual, "unknown")
    return FixtureResult(actual, "finished", (1, 0) if outcomes[0] == "win" else (0, 1))


def fetch(provider, fixture):
    sport = canonical_sport(fixture.sport)
    key = quote(fixture.fixture_id, safe="")
    if sport == "tennis":
        row = _tennis_request(provider, "matches/" + key)
        actual = _tennis_fixture(row)
    elif sport == "mma":
        body = provider._request("/ufc/bouts/" + key, allow_not_found=True)
        row = _dict(_dict(body).get("data"))
        actual = _ufc_fixture(_dict(row.get("event")), row)
    else:
        return FixtureResult(fixture, "unknown")
    # Cito moves the winning tennis player to player1 after a match. Keep the
    # returned order on the result so grade_result can orient it by linked ID.
    if (actual is None or actual.provider != fixture.provider or actual.fixture_id != fixture.fixture_id or
            {actual.team_a_id, actual.team_b_id} != {fixture.team_a_id, fixture.team_b_id} or
            (fixture.best_of and fixture.best_of != actual.best_of)):
        return FixtureResult(fixture, "unknown")
    if not _same_schedule(fixture, actual):
        return FixtureResult(fixture, "rescheduled")
    if actual.status == "finished" and sport == "mma":
        return _ufc_result(actual, row)
    if actual.status in {"live", "finished"} and sport == "tennis":
        return _tennis_result(actual, row)
    return FixtureResult(actual, actual.status)
