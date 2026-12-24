"""Additional market grading after the caller has verified the fixture and schedule."""
if __package__:
    from . import markets
    from .round_scoring import valid_final_round_score, live_round_bounds
else:
    import markets
    from round_scoring import valid_final_round_score, live_round_bounds


def _pair(raw, reverse):
    if not isinstance(raw, (tuple, list)) or len(raw) != 2 or any(type(n) is not int or n < 0 for n in raw):
        return None
    return tuple(reversed(raw)) if reverse else tuple(raw)


def _oriented(side, reverse):
    if side in ("a", "b"):
        return ("b" if side == "a" else "a") if reverse else side
    return None


def _decision(won, note):
    return ("Win" if won else "Lose"), note


def _total(value, side, line, note):
    if type(value) not in (int, float) or value < 0 or value == line:
        return None, "A verified value away from the line is required."
    return _decision((value > line) == (side == "over"), f"{note} · Total {value:g}")


def _score_market(market, score, side, line, detail, note):
    if score is None:
        return None, "The provider has no verified score for this selection yet."
    a, b = score
    note = f"{note} · Score {a}-{b}"
    spec = markets.EXTRA[market]
    if spec.sides == "exact":
        return _decision(detail == f"{a}-{b}", note)
    if spec.sides == "yesno":
        return _decision((min(score) > 0) == (side == "yes"), note)
    if spec.sides == "double":
        return _decision({"1x": a >= b, "x2": b >= a, "12": a != b}[side], note)
    if spec.sides == "total":
        value = a if market.endswith("_a") else b if market.endswith("_b") else a + b
        return _total(value, side, line, note)
    if spec.line == "spread":
        return _decision((a-b if side == "a" else b-a) + line > 0, note)
    if a == b and spec.sides != "three":
        return None, f"{note}. Two-way tie requires review."
    return _decision(side == ("a" if a > b else "b" if b > a else "draw"), note)


def _lookup(stats, name):
    key = " ".join(name.casefold().split())
    found = [v for k, v in stats.items() if isinstance(k, str) and " ".join(k.casefold().split()) == key]
    if len(found) == 1:
        return found[0]
    return None


def _race(score, target, history):
    if min(score) < target <= max(score):
        return "a" if score[0] >= target else "b"
    counts = {"a": 0, "b": 0}
    for i in range(1, sum(score) + 1):
        winner = history.get(i)
        if winner not in ("a", "b"):
            break
        counts[winner] += 1
        if counts[winner] == target:
            return winner
    return None


def _rounds(result, market, number, side, line, detail, reverse, sport, note):
    final = number in result.map_scores
    raw = result.map_scores.get(number) if final else result.live_map_scores.get(number)
    score = _pair(raw, reverse)
    if (not score or (final and not valid_final_round_score(score, sport))
            or (not final and (result.status != "live" or live_round_bounds(score, sport) is None))):
        return None, "Awaiting a confirmed score for the selected map."
    stats = result.map_stats.get(number, {})
    history = {i: _oriented(w, reverse) for i, w in result.round_winners.get(number, {}).items()}
    if (any(type(i) is not int or not 1 <= i <= sum(score) or w is None for i, w in history.items())
            or any(list(history.values()).count(w) > score[i] for i, w in enumerate(("a", "b")))):
        return None, "Round history conflicts with the reported map score."
    if market in {"round_winner", "pistol_winner", "race_rounds"}:
        if market == "race_rounds":
            winner = _race(score, line, history)
        else:
            index = int(line) if market == "round_winner" else (1 if line == 1 else 13)
            winner = history.get(index)
            # Even without a timeline, a shutout proves every round so far.
            if index <= sum(score) and min(score) == 0:
                winner = "a" if score[0] else "b"
            elif index == 13 and sum(score) == 13:
                half = _pair(stats.get("first_half"), reverse)
                if half and sum(half) == 12 and all(x <= y for x, y in zip(half, score)):
                    winner = "a" if score[0] > half[0] else "b"
        if winner:
            return _decision(winner == side, f"{note} · Winner {winner.upper()} at map score {score[0]}-{score[1]}")
        return None, "The round result is missing or the order cannot be verified."
    if market in {"first_half", "first_half_1x2"}:
        if sum(score) < 12 and max(score) >= 7:
            winner = "a" if score[0] > score[1] else "b"
            return _decision(side == winner, f"{note} · First half clinched at {score[0]}-{score[1]}")
        half = _pair(stats.get("first_half"), reverse)
        if sum(score) == 12:
            half = score
        if all(i in history for i in range(1, 13)):
            a = sum(history[i] == "a" for i in range(1, 13))
            if half and half != (a, 12-a):
                return None, "Half score and round history disagree."
            half = a, 12-a
        if not half or sum(half) != 12 or any(x > y for x, y in zip(half, score)):
            return None, "Awaiting the first 12 verified rounds."
        return _score_market(market, half, side, line, detail, note)
    if market == "bomb_detonations" and not final:
        count = stats.get(market)
        if type(count) is int and count > line:
            return _decision(side == "over", f"{note} · Already reached {count} detonations")
    if market == "map_1x2" and min(score) >= 12:
        return _score_market(market, (12, 12), side, line, detail, note)
    if market == "round_kills" and int(detail) <= sum(score):
        return _total(stats.get("round_kills", {}).get(int(detail)), side, line, note)
    if not final:
        if market in ("rounds_a", "rounds_b") and score[market == "rounds_b"] > line:
            return _decision(side == "over", f"{note} · Already reached {score[market == 'rounds_b']} rounds")
        if market == "map_score" and any(n > int(target) for n, target in zip(score, detail.split("-"))):
            return "Lose", f"{note} · Current score {score[0]}-{score[1]} exceeds the selection."
        return None, "Awaiting the completed map or a decisive round result."
    if market == "bomb_detonations":
        return _total(stats.get(market), side, line, note)
    if market == "round_kills":
        return None, "The selected round was not played."
    if market in {"player_kills", "kill_h2h"}:
        players = stats.get("player_kills", {})
        if market == "player_kills":
            return _total(_lookup(players, detail), side, line, note)
        pair = _pair([_lookup(players, name) for name in detail.split(" vs ")], False)
        return _score_market(market, pair, side, line, detail, note)
    return _score_market(market, score, side, line, detail, note)


def grade_extra(meta, result, reverse, sport, a, b):
    market, side = meta["market_type"], meta["selected_side"]
    number, line, detail = meta.get("period_number"), meta.get("line"), meta.get("market_detail")
    best_of = meta.get("fixture_best_of")
    note = markets.describe_extra(a, b, market, side, number, line, best_of, sport, detail)
    if not note:
        return None, "Invalid market details. Recheck the selection."
    spec = markets.EXTRA[market]
    if spec.period in {"Map", "Set"} and result.best_of is not None:
        if best_of not in (None, result.best_of) or number > result.best_of:
            return None, "Series format changed or the selected map or set is unavailable."
    if market in markets.ROUND_EXTRAS:
        if result.best_of not in (1, 3, 5, 7):
            return None, "A confirmed map format is required."
        return _rounds(result, market, number, side, line, detail, reverse, sport, note)
    if market in markets.PLAYER_MARKETS:
        player = _lookup(result.player_stats, detail)
        if not player:
            return None, "No unique player with verified playing time. Check the full name and statistics coverage."
        return _total(player.get(market.removeprefix("player_")), side, line, note)
    if market in markets.MOBA:
        stats = result.map_stats.get(number, {})
        if number not in result.map_scores:
            return None, "Awaiting a verified completed game."
        if market == "duration":
            seconds = stats.get(market)
            if type(seconds) is not int or seconds <= 0 or seconds == 60 * line:
                return None, "Missing duration or exact tie on the line."
            return _decision((seconds > 60 * line) == (side == "over"), f"{note} · {seconds // 60}:{seconds % 60:02}")
        if market.startswith("kills_"):
            kills = _pair(stats.get("kills"), reverse)
            if kills and market == "kills_race":
                winner = _race(kills, line, {})
            elif market != "kills_race":
                return _score_market(market, kills, side, line, detail, note)
            else:
                winner = None
        else:
            winner = _oriented(stats.get(market), reverse)
        if not winner:
            return None, "The provider did not establish which team reached this objective first."
        return _decision(winner == side, f"{note} · Winner {a if winner == 'a' else b}")
    if market == "set_winner":
        score = result.map_scores.get(number)
    elif market in markets.PERIOD_BETS:
        score = result.period_scores.get(number)
    elif market in markets.REGULATION:
        score = result.regulation_score
    else:
        score = result.score
    return _score_market(market, _pair(score, reverse), side, line, detail, note)
