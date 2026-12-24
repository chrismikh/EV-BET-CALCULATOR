"""Market definitions shared by the entry form, storage and result checker."""
from dataclasses import dataclass
import math
import re


@dataclass(frozen=True)
class Market:
    label: str
    sides: str = "team"
    period: str = ""
    line: str = ""
    detail: str = ""


PLAYER_STATS = {"points": "Points", "rebounds": "Rebounds", "assists": "Assists",
                "pra": "Points + rebounds + assists", "threes": "3-pointers made",
                "steals": "Steals", "blocks": "Blocks"}
PLAYER_MARKETS = {"player_" + stat: Market(label, "total", line="total", detail="Exact player name")
                  for stat, label in PLAYER_STATS.items()}
HISTORY = {
    "round_winner": Market("Round winner", period="Map", line="round"),
    "pistol_winner": Market("Pistol winner", period="Map", line="pistol"),
    "race_rounds": Market("Race to rounds", period="Map", line="race"),
    "first_half": Market("First half winner", period="Map"),
    "first_half_1x2": Market("First half 1X2", "three", "Map"),
    "player_kills": Market("Player kills", "total", "Map", "total", "Exact player handle"),
    "kill_h2h": Market("More kills", "duel", "Map", detail="Player A vs Player B"),
    "round_kills": Market("Total kills", "total", "Map", "total", "Round number"),
    "bomb_detonations": Market("Bomb detonations", "total", "Map", "total"),
}
ROUND_EXTRAS = {
    **HISTORY,
    "map_1x2": Market("Regulation 1X2", "three", "Map"),
    "map_score": Market("Exact score incl. OT", "exact", "Map", detail="Score A-B"),
    "rounds_a": Market("Team A rounds incl. OT", "total", "Map", "total"),
    "rounds_b": Market("Team B rounds incl. OT", "total", "Map", "total"),
}
SETS = {
    "set_winner": Market("Set winner", period="Set"),
    "set_handicap": Market("Set handicap", line="sets"),
    "sets_total": Market("Total sets", "total", line="sets_total"),
}
SERIES_EXTRAS = {
    "series_score": Market("Series score", "exact", detail="Score A-B"),
    "final_handicap": Market("Final map handicap", line="spread"),
    "final_total": Market("Final map total", "total", line="total"),
}
SPORT_MARKETS = {
    "double_chance": Market("Double chance (reg.)", "double"),
    "both_score": Market("Both score (reg.)", "yesno"),
    "correct_score": Market("Exact score (reg.)", "exact", detail="Score A-B"),
    "reg_total": Market("Total goals (reg.)", "total", line="total"),
    "reg_a": Market("Team A goals (reg.)", "total", line="total"),
    "reg_b": Market("Team B goals (reg.)", "total", line="total"),
    "reg_spread": Market("Handicap (reg.)", line="spread"),
    "points_total": Market("Total points incl. OT", "total", line="total"),
    "points_spread": Market("Point spread incl. OT", line="spread"),
    "period_winner": Market("Period winner", period="Period"),
    "period_1x2": Market("Period 1X2", "three", "Period"),
    "period_total": Market("Period total", "total", "Period", "total"),
    "period_a": Market("Team A total", "total", "Period", "total"),
    "period_b": Market("Team B total", "total", "Period", "total"),
    "period_both": Market("Both score", "yesno", "Period"),
    "period_spread": Market("Period handicap", period="Period", line="spread"),
}
MOBA = {
    "duration": Market("Duration in minutes", "total", "Map", "minutes"),
    "kills_total": Market("Total kills", "total", "Map", "total"),
    "kills_spread": Market("Kill handicap", period="Map", line="spread"),
    "kills_race": Market("Race to kills", period="Map", line="kills"),
    "first_tower": Market("First tower", period="Map"),
    "first_dragon": Market("First dragon", period="Map"),
    "first_baron": Market("First baron", period="Map"),
    "first_herald": Market("First herald", period="Map"),
    "first_blood": Market("First blood", period="Map"),
    "first_inhibitor": Market("First inhibitor", period="Map"),
}
EXTRA = {**MOBA, **ROUND_EXTRAS, **SETS, **SERIES_EXTRAS, **SPORT_MARKETS, **PLAYER_MARKETS}
SIDES = {"team": ("a", "b"), "three": ("a", "b", "draw"), "total": ("over", "under"),
         "yesno": ("yes", "no"), "exact": ("exact",), "double": ("1x", "x2", "12"), "duel": ("a", "b")}
PERIOD_NAMES = {"basketball": ("Quarter", 4), "football": ("Half", 2), "hockey": ("Period", 3)}
PERIOD_BETS = tuple(m for m in SPORT_MARKETS if m.startswith("period_"))
REGULATION = tuple(m for m in SPORT_MARKETS if not m.startswith(("period_", "points_")))
LIVE_MARKETS = frozenset(ROUND_EXTRAS) | frozenset(SETS) | frozenset(MOBA) | {"map_winner", "match_handicap", "maps_total", "map_handicap", "map_total"}


def period_info(market, sport, best_of):
    if market in PERIOD_BETS:
        return PERIOD_NAMES.get(sport, ("Period", 0))
    if market == "set_winner":
        return "Set", best_of or 5
    return "Map", best_of or (5 if sport in {"r6s", "dota2", "lol"} else 7)


def outcomes(spec, a, b):
    labels = {"a": a, "b": b, "draw": "Draw", "over": "Over", "under": "Under", "exact": "Exact",
              "1x": f"{a} or draw", "x2": f"{b} or draw", "12": "Either team", "yes": "Yes", "no": "No"}
    if spec.sides == "duel":
        labels.update(a="First player", b="Second player")
    return {key: labels[key] for key in SIDES[spec.sides]}


def line_options(kind, best_of):
    """Return suggestions, prompt and whether a custom line is allowed."""
    if kind == "minutes":
        return range(15, 51), "Minutes", True
    if kind == "kills":
        return [5, 10, 15, 20], "First to", True
    if kind in {"pistol", "race", "round"}:
        limit = {"pistol": 2, "race": 13, "round": 24}[kind]
        return range(1, limit + 1), {"pistol": "Pistol #", "race": "First to", "round": "Round #"}[kind], kind == "round"
    if kind in {"sets", "sets_total"}:
        if kind == "sets":
            return [n + .5 for n in range(-2 if best_of == 3 else -3, 2 if best_of == 3 else 3)], "Set line", False
        return {3: [2.5], 5: [3.5, 4.5]}.get(best_of, [2.5, 3.5, 4.5]), "Total sets", False
    if kind == "spread":
        return [n + .5 for n in range(-10, 10)], "Handicap", True
    return [n + .5 for n in range(30)], "Total", True


def valid_line(kind, value, best_of):
    if not kind:
        return value is None
    if type(value) not in (int, float) or not math.isfinite(value):
        return False
    if kind == "minutes":
        return 0 < value < 360 and value % .5 == 0
    if kind in {"round", "pistol", "race", "kills"}:
        return value % 1 == 0 and 1 <= value <= {"round": 999, "pistol": 2, "race": 13, "kills": 999}[kind]
    if kind in {"sets", "sets_total"}:
        return value in line_options(kind, best_of)[0]
    return value % 1 == .5 and (kind == "spread" or value > 0)


def describe_extra(a, b, market, side, period, line, best_of, sport, detail):
    spec = EXTRA[market]
    if best_of is not None and (type(best_of) is not int or best_of not in (1, 3, 5, 7)):
        return ""
    if market in SETS and best_of not in (None, 3, 5):
        return ""
    if not valid_line(spec.line, line, best_of):
        return ""
    options = outcomes(spec, a, b)
    if not isinstance(side, str) or side not in options:
        return ""
    prefix = ""
    if spec.period:
        name, maximum = period_info(market, sport, best_of)
        if type(period) is not int or not 1 <= period <= maximum:
            return ""
        prefix = f"{name} {period} · "
    elif period is not None:
        return ""
    title = spec.label
    if market in PERIOD_BETS:
        title = title.removeprefix("Period ").capitalize()
    if market in {"rounds_a", "rounds_b", "reg_a", "reg_b", "period_a", "period_b"}:
        title = (a if market.endswith("_a") else b) + " " + title[7:]
    if spec.detail:
        if not isinstance(detail, str) or not detail.strip() or len(detail) > 100 or not detail.isprintable():
            return ""
        detail = detail.strip()
        if spec.sides == "exact":
            if not re.fullmatch(r"(?:0|[1-9]\d{0,2})-(?:0|[1-9]\d{0,2})", detail):
                return ""
            x, y = map(int, detail.split("-"))
            if market == "series_score" and (x == y or (best_of and (max(x,y) != best_of // 2 + 1 or x+y > best_of))):
                return ""
            if market == "map_score":
                if __package__:
                    from .round_scoring import valid_final_round_score
                else:
                    from round_scoring import valid_final_round_score
                if not valid_final_round_score((x, y), sport):
                    return ""
            return f"{prefix}{title}: {a} {detail} {b}"
        if market == "round_kills":
            if not re.fullmatch(r"[1-9]\d{0,2}", detail):
                return ""
            title = f"Round {detail} total kills"
        elif market == "kill_h2h":
            names = [name.strip() for name in detail.split(" vs ")]
            if len(names) != 2 or not all(names) or names[0].casefold() == names[1].casefold():
                return ""
            return f"{prefix}{title} ({detail}): {names[side == 'b']}"
        else:
            title = f"{detail} {title.lower()}"
    elif detail is not None:
        return ""
    if spec.line in {"round", "pistol", "race", "kills"}:
        title = {"round": f"Round {line:g}", "pistol": f"Pistol {line:g}", "race": f"Race to {line:g} rounds", "kills": f"Race to {line:g} kills"}[spec.line]
    elif spec.line:
        value = format(line, "+.1f" if spec.line in {"spread", "sets"} else ".1f")
        return f"{prefix}{title}: {options[side]} {value}"
    return f"{prefix}{title}: {options[side]}"
