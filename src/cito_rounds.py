"""Optional Cito round and player detail for already-verified maps."""

from dataclasses import replace
from urllib.parse import quote

try:
    from .result_providers import ProviderError, _dict, _forfeit, _int, _list, _score, _str, canonical_sport
    from .round_scoring import live_round_bounds
except ImportError:
    from result_providers import ProviderError, _dict, _forfeit, _int, _list, _score, _str, canonical_sport
    from round_scoring import live_round_bounds


_PLAYERS = {"player_kills", "kill_h2h"}
_HALVES = {"first_half", "first_half_1x2"}
_REASONS = {"bomb_exploded": "T", "bomb_defused": "CT", "t_killed": "CT",
            "ct_killed": "T", "time_ran_out": "CT"}


def _detail(provider, path, params=None):
    """A missing or plan-restricted timeline must not discard the series score."""
    try:
        body = provider._request(path, params, allow_not_found=True)
    except ProviderError:
        return None
    if not body or _dict(body.get("meta")).get("dataAvailable") is False:
        return None
    data = body.get("data")
    if isinstance(data, dict) and (data.get("dataAvailable") is False or data.get("data_available") is False):
        return None
    return data


def _matches(row, fixture, game_id):
    return (not _forfeit(row) and
            all(row.get(k) is None or _str(row[k]) == fixture.fixture_id for k in ("matchId", "match_id")) and
            all(row.get(k) is None or _str(row[k]) == game_id for k in ("mapId", "gameId", "game_id")) and
            all(row.get(k) is None or _str(row[k]) == team_id for k, team_id in (
                ("team1Id", fixture.team_a_id), ("team2Id", fixture.team_b_id),
                ("team1_id", fixture.team_a_id), ("team2_id", fixture.team_b_id))))


def _players(players, fixture, game_id, cs2):
    """Only use an unambiguous scoreboard with both complete five-player teams."""
    if len(players) != 10:
        return {}
    teams = {fixture.team_a_id: 0, fixture.team_b_id: 0} if cs2 else {"team1": 0, "team2": 0}
    names, ids, kills = set(), set(), {}
    for raw in players:
        player = _dict(raw)
        name = _str(player.get("playerName" if cs2 else "handle"))
        team = _str(player.get("teamId" if cs2 else "team_side"))
        identifier = _str(player.get("playerId" if cs2 else "player_id"))
        count = _int(player.get("kills"))
        if (not _matches(player, fixture, game_id) or not name or name.casefold() in names or
                not identifier or identifier in ids or count is None or team not in teams):
            return {}
        names.add(name.casefold())
        ids.add(identifier)
        kills[name] = count
        teams[team] += 1
    return kills if all(n == 5 for n in teams.values()) else {}


def _first_half(row, score, cs2):
    if cs2:
        a, b = _list(row.get("team1Halves")), _list(row.get("team2Halves"))
        if a and b:
            first = _score(a[0], b[0])
            if len(a) > 1 or len(b) > 1:
                if len(a) != len(b):
                    return None
                second = _score(a[1], b[1])
                regulation = (12, 12) if sum(score) > 24 else score
                if not first or not second or (first[0] + second[0], first[1] + second[1]) != regulation:
                    return None
            if first and sum(first) == 12 and first[0] <= score[0] and first[1] <= score[1]:
                return first
    else:
        # Valorant groups regulation rounds by attacking/defending side, not
        # chronology. Before 24 rounds only the first half can contain 12.
        a, b = _dict(row.get("team1_halves")), _dict(row.get("team2_halves"))
        x, y = _score(a.get("t"), b.get("ct")), _score(a.get("ct"), b.get("t"))
        if (x and y and sum(score) < 24 and (x[0] + y[0], x[1] + y[1]) == score):
            if sum(x) == 12:
                return x
            if sum(y) == 12:
                return y
    return None


def _rounds(detail, fixture, game_id, score, cs2, first):
    """Reconstruct every point and verify that play never continued after a win."""
    rounds = _list(detail.get("rounds"))
    if (len(rounds) != sum(score) or detail.get("complete", True) is not True or detail.get("missingRounds")
            or not _matches(detail, fixture, game_id)):
        return {}, {}
    sides = {fixture.team_a_id: "a", fixture.team_b_id: "b"}
    winners, kills, reasons = {}, {}, []
    a = b = 0
    started_on_attack = None
    for n, raw in enumerate(rounds, 1):
        row = _dict(raw)
        number = _int(row.get("round" if cs2 else "round_number"))
        if (number != n or not _matches(row, fixture, game_id) or
                live_round_bounds((a, b), "cs2" if cs2 else "valorant") is None):
            return {}, {}
        if cs2:
            winner = sides.get(_str(row.get("winnerTeamId")))
            reason = _str(row.get("winReason"))
            side = _str(row.get("winnerSide")).upper()
            if reason == "draw" or (side and reason in _REASONS and side != _REASONS[reason]):
                return {}, {}
            attack = {"CT": False, "T": True}.get(side)
            reasons.append(reason)
            counts = _score(row.get("tKills"), row.get("ctKills"))
            if counts and max(counts) <= 5 and (
                    row.get("killCount") is None or _int(row["killCount"]) == sum(counts)):
                kills[n] = sum(counts)
        else:
            winner = {"team1": "a", "team2": "b"}.get(_str(row.get("winner_side")))
            attack = {"attack": True, "defense": False}.get(_str(row.get("winning_half_side")))
            if row.get("winner_team_id") is not None and sides.get(_str(row["winner_team_id"])) != winner:
                return {}, {}
        if not winner:
            return {}, {}
        if attack is not None and n <= 24:
            # During regulation both teams swap sides exactly once at 12.
            initial = attack ^ (winner == "b") ^ (n > 12)
            if started_on_attack is not None and initial != started_on_attack:
                return {}, {}
            started_on_attack = initial
        winners[n] = winner
        a += winner == "a"
        b += winner == "b"
        if n == 12 and first and first != (a, b):
            return {}, {}
        if row.get("score_after") is not None:
            after = _dict(row["score_after"])
            if _score(after.get("team1"), after.get("team2")) != (a, b):
                return {}, {}
    if (a, b) != score:
        return {}, {}
    stats = {}
    if kills:
        stats["round_kills"] = kills
    if reasons and all(reason in _REASONS for reason in reasons):
        stats["bomb_detonations"] = reasons.count("bomb_exploded")
    return winners, stats


def _live_maps(provider, fixture, match):
    data = _dict(_detail(provider, f"/cs2/live/{match}", {"include": "rounds"}))
    teams = _dict(data.get("teams"))
    if (not _matches(data, fixture, "") or not _matches(teams, fixture, "") or
            _str(data.get("status")).casefold() not in {"", "live", "in_progress", "completed", "finished"} or
            (fixture.best_of and data.get("bestOf") is not None and _int(data["bestOf"]) != fixture.best_of) or
            _str(data.get("matchId") or data.get("id")) != fixture.fixture_id or
            (data.get("id") is not None and _str(data["id"]) != fixture.fixture_id) or
            _str(data.get("team1Id") or teams.get("team1Id")) != fixture.team_a_id or
            _str(data.get("team2Id") or teams.get("team2Id")) != fixture.team_b_id):
        return []
    return _list(data.get("mapRounds"))


def _supplement(rows, number, original, fixture, game_id, score, cs2, completed):
    """Join a second snapshot only if map identity and score still agree."""
    if cs2:
        candidates = [_dict(r) for r in rows if _int(_dict(r).get("mapNumber")) == number]
    else:
        candidates = [_dict(r) for r in rows if _str(_dict(r).get("game_id")) == game_id]
    if len(candidates) != 1:
        return {}
    row = candidates[0]
    if not _matches(row, fixture, game_id):
        return {}
    if cs2:
        if game_id and row.get("id") is not None and _str(row["id"]) != game_id:
            return {}
        reported = _score(row.get("team1Score"), row.get("team2Score"))
        name = "mapName"
    else:
        if row.get("map_number") is not None and _int(row["map_number"]) != number:
            return {}
        reported = _score(row.get("team1_score"), row.get("team2_score"))
        name = "map"
    statuses = {"completed", "finished"} if completed else {"live", "in_progress"}
    if any(row.get(k) and _str(row[k]).casefold() not in statuses for k in ("status", "resultStatus", "result_status")):
        return {}
    winner = _str(row.get("winnerTeamId") or row.get("winner_team_id"))
    if winner and (not completed or winner != (fixture.team_a_id if score[0] > score[1] else fixture.team_b_id)):
        return {}
    if row.get("winner_side") and (not completed or row["winner_side"] != ("team1" if score[0] > score[1] else "team2")):
        return {}
    if reported != score or _str(row.get(name)).casefold() != _str(original.get(name)).casefold():
        return {}
    return row


def enrich(provider, result, rows, periods=None, markets=None):
    """Fetch optional details once per fixture or requested completed map."""
    fixture = result.fixture
    sport = canonical_sport(fixture.sport)
    if fixture.provider != "cito" or sport not in {"cs2", "valorant"} or result.status not in {"live", "finished"}:
        return result
    cs2 = sport == "cs2"
    match = quote(fixture.fixture_id, safe="")
    rows = [_dict(row) for row in rows]
    ordered = not cs2 and all(r.get("map_number") is None for r in rows)
    number_field = "mapNumber" if cs2 else "map_number"
    numbers = [i if ordered else _int(row.get(number_field)) for i, row in enumerate(rows, 1)]
    ids = [_str(row.get("id" if cs2 else "game_id")) for row in rows]
    by_map, stats = {}, {}
    details = live_maps = None
    for row, number, game_id in zip(rows, numbers, ids):
        if periods is not None and number not in periods:
            continue
        completed = number in result.map_scores
        score = result.map_scores.get(number) or result.live_map_scores.get(number)
        if (not score or not number or numbers.count(number) != 1 or (not cs2 and not game_id)
                or (result.best_of and number > result.best_of)
                or (game_id and ids.count(game_id) != 1) or not _matches(row, fixture, game_id)):
            continue
        if cs2:
            reported = _score(row.get("team1Score"), row.get("team2Score"))
        else:
            reported = _score(row.get("team1_score"), row.get("team2_score"))
        if score != reported:
            continue
        values = {}
        first = _first_half(row, score, cs2)
        need_rounds = markets is None or bool(set(markets) - _PLAYERS - (_HALVES if first else set()))
        need_players = completed and (markets is None or bool(_PLAYERS.intersection(markets)))
        player_key = "playerStats" if cs2 else "players"
        players = _list(row.get(player_key))
        history = row
        if (need_players and not players) or (not cs2 and need_rounds and not row.get("rounds")):
            if details is None:
                data = _detail(provider, f"/cs2/matches/{match}/maps" if cs2 else f"/valorant/matches/{match}/games")
                if isinstance(data, dict):
                    data = data.get("games") if _matches(data, fixture, "") else None
                details = _list(data)
            extra = _supplement(details, number, row, fixture, game_id, score, cs2, completed)
            if not players:
                players = _list(extra.get(player_key))
            if not cs2 and not row.get("rounds"):
                history = extra
        if need_players:
            kills = _players(players, fixture, game_id, cs2)
            if kills:
                values["player_kills"] = kills
        if cs2 and need_rounds and not row.get("rounds"):
            # One live snapshot covers all maps. Indexed post-match rounds
            # additionally supply kill counts unavailable in live snapshots.
            if completed and game_id and (result.status == "finished" or (markets and "round_kills" in markets)):
                data = _dict(_detail(provider, f"/cs2/maps/{quote(game_id, safe='')}/rounds"))
                if data and (_str(data.get("mapId")) != game_id or _int(data.get("mapNumber", number)) != number):
                    continue
                history = data
            if not history.get("rounds"):
                if live_maps is None:
                    live_maps = _live_maps(provider, fixture, match)
                history = _supplement(live_maps, number, row, fixture, game_id, score, True, completed)
        if history.get("rounds"):
            winners, extras = _rounds(history, fixture, game_id, score, cs2, first)
            if winners:
                by_map[number] = winners
                values.update(extras)
        elif first:
            values["first_half"] = first
        if values:
            stats[number] = values
    return replace(result, round_winners=by_map, map_stats=stats)
