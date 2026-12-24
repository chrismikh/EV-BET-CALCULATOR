"""Cito League of Legends, Dota 2 and Call of Duty series adapters."""
from __future__ import annotations

from datetime import datetime, timedelta, timezone
import re
from urllib.parse import quote

try:
    from .result_providers import (
        FixtureResult, ProviderError, SERIES_FORMATS, _dict, _forfeit, _int, _list,
        _make_fixture, _same_schedule, _score, _str, _timestamp, canonical_sport,
        filter_fixtures,
    )
except ImportError:
    from result_providers import (
        FixtureResult, ProviderError, SERIES_FORMATS, _dict, _forfeit, _int, _list,
        _make_fixture, _same_schedule, _score, _str, _timestamp, canonical_sport,
        filter_fixtures,
    )


def _format(row):
    match = re.fullmatch(r"(?:bo\s*)?([1-9])", _str(row.get("bestOf") or row.get("strategy")), re.I)
    return int(match[1]) if match else None


def _fixture(provider, sport, row):
    if _forfeit(row) or row.get("metadataWarning") or row.get("metadataWarnings"):
        return None
    status = provider._status(row)
    if sport == "lol":
        state = _str(row.get("state")).lower()
        status = {"unstarted": "scheduled", "inprogress": "live"}.get(state, provider._status({"status": state}))
    one, two = _dict(row.get("team1")), _dict(row.get("team2"))
    tournament = row.get("tournamentName") or _dict(row.get("tournament")).get("name") or row.get("leagueName")
    if sport == "dota2":
        return _make_fixture(provider.name, row.get("id"), sport, tournament,
                             row.get("team1Name") or one.get("name"), row.get("team2Name") or two.get("name"),
                             row.get("team1Id") or one.get("id"), row.get("team2Id") or two.get("id"),
                             row.get("startsAt"), status, _format(row))
    return _make_fixture(provider.name, row.get("matchId"), sport, tournament,
                         one.get("name"), two.get("name"), one.get("slug"), two.get("slug"),
                         row.get("startTime") or row.get("startsAt") or row.get("matchDate"),
                         status, _format(row))


def _feeds(sport, day):
    if sport == "lol":
        yield "/lol/schedule/today", {"date": day.isoformat()}
        return
    today = datetime.now(timezone.utc).date()
    # A match that started before midnight UTC can still be live today.
    yesterday = today - timedelta(days=1)
    if sport == "dota2" and yesterday <= day <= today:
        yield "/dota2/matches/live", {"limit": 100}
    # The CoD upcoming feed includes in-progress matches.
    if day >= today or (sport == "cod" and day == yesterday):
        yield f"/{sport}/matches/upcoming", {"limit": 100}
    if day <= today:
        params = {"limit": 100}
        if sport == "cod":
            params.update(startDate=day.isoformat(), endDate=day.isoformat())
        yield f"/{sport}/matches/recent", params


def _feed(provider, path, params, day):
    seen = set()
    for page in range(3):
        if page:
            params = dict(params, offset=page * params["limit"])
        body = provider._request(path, params)
        rows = body.get("data")
        if not isinstance(rows, list):
            raise ProviderError("cito returned an unrecognized fixture list")
        yield from rows
        meta = _dict(body.get("pagination") or body.get("meta"))
        total = _int(meta.get("total", body.get("total")))
        limit = params.get("limit")
        if not limit or not rows:
            return
        more = (meta.get("hasNext") is True or meta.get("hasMore") is True or
                (total is not None and total > page * limit + len(rows)) or
                (total is None and len(rows) == limit))
        if not more:
            return
        # Stop once the chronological page extends past the requested UTC day.
        dates = [_timestamp(_dict(row).get("startsAt"))[:10] for row in rows]
        recent = path.endswith("/recent")
        if (all(dates) and dates == sorted(dates, reverse=recent) and
                (dates[-1] < day.isoformat() if recent else dates[-1] > day.isoformat())):
            return
        ids = {_str(_dict(row).get("id") or _dict(row).get("matchId")) for row in rows}
        if seen.intersection(ids) or len(rows) < limit:
            break
        seen.update(ids)
    raise ProviderError("cito fixture list exceeded the safe search limit")


def search(provider, sport, scheduled_date, query=""):
    sport = canonical_sport(sport)
    fixtures = []
    for path, params in _feeds(sport, scheduled_date):
        for row in _feed(provider, path, params, scheduled_date):
            fixture = _fixture(provider, sport, _dict(row))
            if fixture:
                fixtures.append(fixture)
    return filter_fixtures(fixtures, scheduled_date, query)


def _lol_get(provider, path):
    # LoL match details are flat JSON, unlike Cito's usual data envelope.
    body = provider._get(path, headers={"x-api-key": provider._api_key}, allow_not_found=True)
    if _dict(body).get("success") is False:
        return None
    return _dict(body).get("data", body)


def _duration(value):
    duration = _int(value)
    if isinstance(value, str) and re.fullmatch(r"\d+:[0-5]\d", value):
        minutes, seconds = value.split(":")
        duration = int(minutes) * 60 + int(seconds)
    if duration and 0 < duration < 6 * 3600:
        return duration
    return None


def _lol_stats(game, teams, stats):
    status = _str(game.get("statsStatus")).lower()
    if (game.get("statsSettled") is False or status not in ("", "final") or
            (status != "final" and game.get("statsSettled") is not True)):
        return
    blue, red = _dict(game.get("blueTeam")), _dict(game.get("redTeam"))
    if {_str(blue.get("slug")), _str(red.get("slug"))} != set(teams):
        return
    first, second = (blue, red) if blue["slug"] == teams[0] else (red, blue)
    kills = _score(first.get("kills"), second.get("kills"))
    if kills is not None:
        stats["kills"] = kills
    objectives = _dict(game.get("firstObjectives"))
    for kind in ("Blood", "Inhibitor", "Baron", "Tower", "Dragon", "Herald"):
        raw = _str(objectives.get("first" + kind))
        # Side colours are per-game and can change between games in a series.
        if raw in ("blue", "red"):
            winner = (blue if raw == "blue" else red)["slug"]
        else:
            winner = raw
        counts = _score(first.get(kind.lower() + "s"), second.get(kind.lower() + "s"))
        if kind == "Blood":
            counts = kills
        if winner in teams:
            if counts is None or counts[teams.index(winner)] > 0:
                stats["first_" + kind.lower()] = "a" if winner == teams[0] else "b"
        elif not raw and counts and min(counts) == 0 < max(counts):
            # Only one team ever took this objective. Final totals do not tell
            # us who was first when both teams scored.
            stats["first_" + kind.lower()] = "a" if counts[0] else "b"


def _map_result(game, sport, teams, live):
    duration = _duration(game.get("duration"))
    stats = {"duration": duration} if duration else {}
    if sport == "cod":
        score = _score(game.get("team1Score"), game.get("team2Score"))
        if game.get("played") is not True or not score or score[0] == score[1]:
            return None
        winner = _str(game.get("winner"))
        if (live or winner) and winner != teams[int(score[1] > score[0])]:
            return None
        return score, stats
    if sport == "dota2":
        ids = {_str(game.get("radiantTeamId")), _str(game.get("direTeamId"))}
        winner = _str(game.get("winnerTeamId"))
    else:
        sides = {colour: _str(_dict(game.get(colour + "Team")).get("slug")) for colour in ("blue", "red")}
        ids = set(sides.values())
        winner = _str(game.get("winnerSlug"))
        side = _str(game.get("winningSide"))
        if side and sides.get(side) != winner:
            return None
        _lol_stats(game, teams, stats)
    if winner not in teams or ids != set(teams) or (live and not duration):
        return None
    # MOBA games have no goal/round score. Encode the verified winner as one
    # game won. Using kills for this purpose would give incorrect results.
    return ((1, 0) if winner == teams[0] else (0, 1)), stats


def _maps(fixture, games, score, live, best_of):
    teams = (fixture.team_a_id, fixture.team_b_id)
    maps, stats = {}, {}
    seen_ids, seen_numbers = set(), set()
    for game in games:
        if not isinstance(game, dict):
            return {}, {}
        number = _int(game.get("mapNumber" if fixture.sport == "cod" else "gameNumber"))
        if not number or number in seen_numbers or _forfeit(game):
            return {}, {}
        seen_numbers.add(number)
        if fixture.sport != "cod":
            game_id = _str(game.get("gameId") or game.get("id"))
            if not game_id or game_id in seen_ids or _str(game.get("matchId")) != fixture.fixture_id:
                return {}, {}
            seen_ids.add(game_id)
        parsed = _map_result(game, fixture.sport, teams, live)
        if parsed is None:
            continue
        maps[number], details = parsed
        if details:
            stats[number] = details
    # Only a complete, internally consistent prefix supports an early proposal.
    wins_a = sum(a > b for a, b in maps.values())
    if (set(maps) != set(range(1, sum(score) + 1)) or
            (wins_a, len(maps) - wins_a) != score):
        return {}, {}
    if best_of in SERIES_FORMATS and max(score) == best_of // 2 + 1:
        a, b = maps[len(maps)]
        if (a > b) != (score[0] > score[1]):
            return {}, {}
    return maps, stats


def fetch(provider, fixture):
    sport = canonical_sport(fixture.sport)
    path = f"/{sport}/matches/{quote(fixture.fixture_id, safe='')}"
    if sport == "lol":
        row = _dict(_lol_get(provider, path))
    else:
        row = _dict(_dict(provider._request(path, allow_not_found=True)).get("data"))
    actual = _fixture(provider, sport, row)
    unknown = FixtureResult(fixture, "unknown")
    if (not actual or fixture.provider != actual.provider or actual.fixture_id != fixture.fixture_id or
            {fixture.team_a_id, fixture.team_b_id} != {actual.team_a_id, actual.team_b_id}):
        return unknown
    if not _same_schedule(fixture, actual):
        return FixtureResult(fixture, "rescheduled")
    if actual.status not in {"live", "finished"}:
        return FixtureResult(actual, actual.status)

    live = actual.status == "live"
    best_of = _format(row)
    # CoD detail can omit bestOf. Use the scheduled format to bound map
    # numbers but only report it once corroborated by the final score.
    missing_format = sport == "cod" and row.get("bestOf") is None
    if missing_format:
        best_of = fixture.best_of
    if (best_of not in SERIES_FORMATS and best_of != 2) or (fixture.best_of and best_of != fixture.best_of):
        return FixtureResult(actual, "live") if live else unknown
    score = _score(row.get("team1Score", _dict(row.get("team1")).get("score")),
                   row.get("team2Score", _dict(row.get("team2")).get("score")))
    if (not score or sum(score) > best_of or max(score) > best_of // 2 + 1):
        return FixtureResult(actual, "live") if live else unknown
    if not live:
        if (best_of == 2 and sum(score) != 2) or (best_of != 2 and max(score) != best_of // 2 + 1):
            return unknown
        winner = _str(row.get("winnerTeamId") if sport == "dota2" else row.get("winnerSlug"))
        expected = actual.team_a_id if score[0] > score[1] else actual.team_b_id
        if winner != ("" if score[0] == score[1] else expected):
            return unknown
    games = _list(row.get("maps") if sport == "cod" else row.get("games"))
    if sport == "lol" and not games and sum(score) and row.get("gamesAvailable") is not False:
        try:
            payload = _lol_get(provider, path + "/games")
            games = _list(_dict(payload).get("games", payload))
        except ProviderError:
            # A free-plan history limit on map details need not hide a
            # separately verified series result.
            games = []
    if any(_forfeit(_dict(game)) for game in games):
        return unknown
    maps, stats = _maps(actual, games, score, live, best_of)
    confirmed_format = best_of in SERIES_FORMATS and not (live and missing_format)
    return FixtureResult(actual, actual.status, None if live else score, maps,
                         best_of=best_of if confirmed_format else None,
                         completed_maps_score=score if maps else None, map_stats=stats)
