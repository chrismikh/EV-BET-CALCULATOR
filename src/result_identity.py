"""Shared fixture identity and supported market description checks."""

import math
import re

if __package__:
    from . import markets
else:
    import markets


_SPORT_ALIASES = {
    "cstwo": "cs2",
    "counterstrike": "cs2",
    "counterstrike2": "cs2",
    "csgo": "cs2",
    "leagueoflegends": "lol",
    "dota": "dota2",
    "r6": "r6s",
    "rainbowsix": "r6s",
    "rainbowsixsiege": "r6s",
    "callofduty": "cod",
    "soccer": "football",
    "associationfootball": "football",
    "icehockey": "hockey",
    "nhl": "hockey",
    "nba": "basketball",
    "basketballnba": "basketball",
    "ufc": "mma",
    "nfl": "americanfootball",
}

_SPORT_LABELS = {
    "cs2": "CS2", "valorant": "Valorant", "dota2": "Dota 2", "lol": "LoL",
    "r6s": "R6S", "cod": "Call of Duty", "hockey": "Hockey", "football": "Football",
    "basketball": "Basketball", "tennis": "Tennis", "mma": "MMA",
    "baseball": "Baseball", "americanfootball": "American Football",
    "handball": "Handball", "volleyball": "Volleyball", "rugby": "Rugby",
}


_SERIES = ("match_winner", "map_winner", "match_handicap", "maps_total")
_SHOOTERS = _SERIES + ("map_handicap", "map_total", "series_score") + tuple(markets.ROUND_EXTRAS)
_TRADITIONAL = ("match_winner", "match_1x2")
_API_MARKETS = {
    "cito": {
        "cs2": _SHOOTERS,
        "valorant": tuple(key for key in _SHOOTERS if key not in {"round_kills", "bomb_detonations"}),
        "tennis": ("match_winner", *markets.SETS),
        "mma": ("match_winner",),
        "dota2": (*_SERIES, "series_score", "duration"),
        "lol": (*_SERIES, "series_score", *markets.MOBA),
        "cod": (*_SERIES, "series_score", "duration"),
    },
    "api_sports": {
        "football": _TRADITIONAL + markets.REGULATION + markets.PERIOD_BETS,
        "hockey": _TRADITIONAL + markets.REGULATION + markets.PERIOD_BETS,
        "basketball": (*_TRADITIONAL, "points_total", "points_spread", *markets.PERIOD_BETS, *markets.PLAYER_MARKETS),
    },
    "oddspapi": {
        "football": ("match_1x2", *markets.REGULATION),
        "cs2": ("match_winner",),
        "dota2": ("match_winner", "map_winner", *markets.SERIES_EXTRAS),
        "lol": ("match_winner", "map_winner", *markets.SERIES_EXTRAS),
        "r6s": ("match_winner", "map_winner", *markets.SERIES_EXTRAS),
    },
}

SERIES_FORMATS = frozenset({1, 3, 5, 7})
ROUND_MARKETS = frozenset({"map_handicap", "map_total"})
FAST_MARKETS = ROUND_MARKETS | frozenset(markets.ROUND_EXTRAS)


def canonical_sport(value):
    key = re.sub(r"[^a-z0-9]", "", str(value or "").casefold())
    return _SPORT_ALIASES.get(key, key)


def display_sport(value):
    return _SPORT_LABELS.get(canonical_sport(value), value)


def market_types_for(provider, sport):
    return _API_MARKETS.get(provider, {}).get(canonical_sport(sport), ())


def supported_market_types(fixture):
    return market_types_for(fixture.provider, fixture.sport)


def map_handicap_lines(best_of):
    """Half-map lines within the maximum possible victory margin of a series."""
    if type(best_of) is not int or best_of not in SERIES_FORMATS:
        return ()
    positive = tuple(number + 0.5 for number in range(best_of // 2 + 1))
    return tuple(-line for line in reversed(positive)) + positive


def total_maps_lines(best_of):
    """Half-map totals between the shortest and longest possible series."""
    if type(best_of) is not int or best_of not in SERIES_FORMATS:
        return ()
    return tuple(number + 0.5 for number in range(best_of // 2 + 1, best_of))


def valid_round_market(market, period, line, best_of):
    if best_of is not None and (type(best_of) is not int or best_of not in SERIES_FORMATS):
        return False
    if type(period) is not int or not 1 <= period <= (best_of or 7):
        return False
    if type(line) is not float or not math.isfinite(line) or line % 1 != 0.5:
        return False
    if market == "map_handicap":
        return abs(line) <= 12.5
    return market == "map_total" and line > 0


def describe_selection(team_a, team_b, market, side, period=None, line=None, best_of=None, sport="", detail=None):
    """Derive the stored description from the chosen participant and market."""
    if market in markets.EXTRA:
        return markets.describe_extra(team_a, team_b, market, side, period, line, best_of, canonical_sport(sport), detail)
    if detail is not None or not isinstance(side, str):
        return ""
    if market == "maps_total" and side in {"over", "under"} and period is None and line in total_maps_lines(best_of):
        return f"Total maps: {side.title()} {line:.1f}"
    if market in ROUND_MARKETS and valid_round_market(market, period, line, best_of):
        ordinal = {1: "1st", 2: "2nd", 3: "3rd", 4: "4th", 5: "5th", 6: "6th", 7: "7th"}[period]
        if market == "map_total" and side in {"over", "under"}:
            return f"{ordinal} Map: {side.title()} {line:.1f} rounds (incl. OT)"
        if market == "map_handicap" and side in {"a", "b"}:
            team = team_a if side == "a" else team_b
            if team:
                return f"{ordinal} Map: {line:+.1f} {team} (incl. OT)"
    selections = {"a": team_a, "b": team_b, "draw": "Draw"}
    selection = selections.get(side)
    if not selection:
        return ""
    if market == "match_winner" and side != "draw":
        return f"Match: {selection}"
    if market == "match_1x2":
        return f"Match 1x2: {selection}"
    if (market == "map_winner" and side != "draw" and type(period) is int
            and (best_of is None or (type(best_of) is int and best_of in SERIES_FORMATS))
            and 1 <= period <= (best_of or 7)):
        ordinal = {1: "1st", 2: "2nd", 3: "3rd", 4: "4th", 5: "5th", 6: "6th", 7: "7th"}[period]
        return f"{ordinal} Map: {selection}"
    if market == "match_handicap" and side in {"a", "b"} and period is None and line in map_handicap_lines(best_of):
        return f"Match: {line:+.1f} {selection}"
    return ""


def market_description(fixture, market, side, period=None, line=None, detail=None):
    return describe_selection(fixture.team_a, fixture.team_b, market, side, period, line, getattr(fixture, "best_of", None), fixture.sport, detail)


def _key(text):
    return " ".join(str(text or "").split()).casefold()


def _metadata_matches_fixture_fields(sport, tournament, matchup, metadata):
    team_a = metadata.get("fixture_team_a")
    team_b = metadata.get("fixture_team_b")
    fixture_sport = canonical_sport(metadata.get("fixture_sport"))
    fixture_tournament = _key(metadata.get("fixture_tournament"))
    return bool(
        team_a and team_b and fixture_sport and fixture_tournament
        and _key(matchup) == _key(f"{team_a} vs {team_b}")
        and _key(tournament) == fixture_tournament
        and canonical_sport(sport) == fixture_sport
    )


def metadata_describes_fixture(row, metadata):
    """A cross-device edit must still agree with the linked fixture's text."""
    return _metadata_matches_fixture_fields(row[1], row[2], row[3], metadata)


def metadata_describes_fields(sport, tournament, matchup, bet, metadata):
    if not _metadata_matches_fixture_fields(sport, tournament, matchup, metadata):
        return False
    market = metadata.get("market_type")
    if market not in market_types_for(metadata.get("api_provider"), sport):
        return False
    line = metadata.get("line")
    if market not in markets.EXTRA and market not in {"match_handicap", "maps_total"} | ROUND_MARKETS and line is not None:
        return False
    period = metadata.get("period_number")
    if market not in markets.EXTRA and market not in {"map_winner"} | ROUND_MARKETS and period is not None:
        return False
    description = describe_selection(
        metadata.get("fixture_team_a"), metadata.get("fixture_team_b"),
        market, metadata.get("selected_side"), period, line, metadata.get("fixture_best_of"), sport, metadata.get("market_detail"),
    )
    return bool(description and _key(bet) == _key(description))


def metadata_describes_bet(row, metadata):
    return metadata_describes_fields(row[1], row[2], row[3], row[4], metadata)
