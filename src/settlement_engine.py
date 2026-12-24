"""Conservative, read-only settlement proposals for verified fixture results.

This module deliberately has no database, bookmaker, or network dependencies.
Only a caller's explicit confirmation may turn a proposal into a saved result.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from typing import TYPE_CHECKING

try:
    from src.result_identity import markets, market_types_for, ROUND_MARKETS, SERIES_FORMATS, canonical_sport, map_handicap_lines, total_maps_lines, valid_round_market
    from src.market_grading import grade_extra
    from src.round_scoring import live_round_bounds, valid_final_round_score
except ModuleNotFoundError:
    from result_identity import markets, market_types_for, ROUND_MARKETS, SERIES_FORMATS, canonical_sport, map_handicap_lines, total_maps_lines, valid_round_market
    from market_grading import grade_extra
    from round_scoring import live_round_bounds, valid_final_round_score

if TYPE_CHECKING:
    from .result_providers import FixtureResult


@dataclass(frozen=True)
class SettlementProposal:
    result: str | None
    note: str


_ESPORTS = {"cs2", "valorant", "lol", "dota2", "r6s", "cod"}
_TWO_WAY_SPORTS = _ESPORTS | {
    "football", "hockey", "basketball", "tennis", "mma", "baseball",
    "americanfootball", "handball", "volleyball", "rugby",
}


def _pending(note: str) -> SettlementProposal:
    return SettlementProposal(None, note)


def _identifier(value) -> str:
    """Keep opaque identities case-sensitive; permit numeric provider IDs."""
    if isinstance(value, bool) or value is None:
        return ""
    if not isinstance(value, (str, int)):
        return ""
    return str(value).strip()


def _scheduled_start(value):
    if not isinstance(value, str):
        return None
    try:
        start = datetime.fromisoformat(value.replace("Z", "+00:00"))
        if start.utcoffset() is not None:
            return start
    except (ValueError, OverflowError):
        pass
    return None


def _valid_score(value, reversed_order: bool) -> tuple[int, int] | None:
    """Reject absent, partial, fractional, negative and boolean scores."""
    if not isinstance(value, (tuple, list)) or len(value) != 2:
        return None
    a, b = value
    if type(a) is not int or type(b) is not int or a < 0 or b < 0:
        return None
    if reversed_order:
        return b, a
    return a, b


def _winner(score: tuple[int, int]) -> str:
    if score[0] > score[1]:
        return "a"
    if score[1] > score[0]:
        return "b"
    return "draw"


def _grade_series_maps(metadata, result, status, reversed_order, team_a, team_b, market):
    best_of = metadata.get("fixture_best_of")
    line = metadata.get("line")
    side = str(metadata.get("selected_side") or "").strip().lower()
    if market == "maps_total":
        if side not in {"over", "under"} or metadata.get("period_number") is not None:
            return _pending("Select Over or Under and a series map total.")
        if line not in total_maps_lines(best_of):
            return _pending("A valid half-map total and linked best-of format are required.")
    else:
        if side not in {"a", "b"} or metadata.get("period_number") is not None:
            return _pending("Select a team and a series map handicap.")
        if line not in map_handicap_lines(best_of):
            return _pending("A valid half-map handicap and linked best-of format are required.")
    reported_format = getattr(result, "best_of", None)
    if type(reported_format) is not int or reported_format != best_of:
        return _pending("The series format is unavailable or has changed. Confirm the linked match before settlement.")

    if status == "finished":
        score = _valid_score(getattr(result, "score", None), reversed_order)
    else:
        score = _valid_score(getattr(result, "completed_maps_score", None), reversed_order)
    if score is None:
        return _pending("Verified completed-map counts are not yet available.")

    target = best_of // 2 + 1
    if max(score) > target or sum(score) > best_of or (status == "finished" and max(score) != target):
        return _pending("The series score is inconsistent with its best-of format.")

    if market == "maps_total":
        # A series ends when either team reaches the target. Until then, the
        # earliest possible finish is a sweep of the remaining maps by the leader.
        if max(score) == target:
            minimum = maximum = sum(score)
        else:
            minimum = target + min(score)
            maximum = best_of
        selection = f"{side.title()} {line:.1f} maps"
        possible = str(minimum) if minimum == maximum else f"{minimum}-{maximum}"
        evidence = (f"BO{best_of}: {team_a} {score[0]}-{score[1]} {team_b}. "
                    f"{selection}. Possible final map count: {possible}.")
        if minimum > line:
            return SettlementProposal("Win" if side == "over" else "Lose", evidence)
        if maximum < line:
            return SettlementProposal("Lose" if side == "over" else "Win", evidence)
        return _pending(evidence)

    if side == "a":
        selected, opponent = score
        team = team_a
    else:
        opponent, selected = score
        team = team_b

    # If neither team has clinched the series, the selected team can still win
    # every remaining map or lose every remaining map. These two feasible final
    # scores bound the adjusted margin of every possible series outcome.
    if max(score) == target:
        minimum = maximum = selected - opponent + line
    else:
        minimum = selected - target + line
        maximum = target - opponent + line

    evidence = f"BO{best_of}: {team_a} {score[0]}-{score[1]} {team_b}. {team} {line:+.1f} maps."
    if minimum > 0:
        return SettlementProposal("Win", f"{evidence} Worst possible adjusted map difference {minimum:+.1f}.")
    if maximum < 0:
        return SettlementProposal("Lose", f"{evidence} Best possible adjusted map difference {maximum:+.1f}.")
    return _pending(f"{evidence} The handicap can still be won or lost.")


def _grade_round_market(metadata, result, status, reversed_order, team_a, team_b, market, sport):
    number = metadata.get("period_number")
    line = metadata.get("line")
    side = metadata.get("selected_side")
    best_of = metadata.get("fixture_best_of")
    if not valid_round_market(market, number, line, best_of):
        return _pending("Select a valid map number and half-round line.")
    if not isinstance(side, str) or side not in ({"a", "b"} if market == "map_handicap" else {"over", "under"}):
        return _pending("Select a valid round market outcome.")
    reported_format = getattr(result, "best_of", None)
    if (type(reported_format) is not int or reported_format not in SERIES_FORMATS or
            number > reported_format or (best_of is not None and best_of != reported_format)):
        return _pending("Confirm the linked map and best-of format before settlement.")

    completed = getattr(result, "map_scores", {})
    active = getattr(result, "live_map_scores", {})
    score = _valid_score(completed.get(number), reversed_order) if isinstance(completed, dict) else None
    if score is not None and valid_final_round_score(score, sport):
        minimum_total = maximum_total = sum(score)
        minimum_margin = maximum_margin = score[0] - score[1]
        scope = "completed"
    elif status == "live":
        score = _valid_score(active.get(number), reversed_order) if isinstance(active, dict) else None
        bounds = live_round_bounds(score, sport)
        if bounds is None:
            return _pending(f"Map {number} has no verified live or completed round score yet.")
        minimum_total, minimum_margin, maximum_margin = bounds
        maximum_total = None
        scope = "live"
    else:
        return _pending(f"Map {number} was unplayed or its round result is unavailable; review required.")

    evidence = f"Map {number} ({scope}): {team_a} {score[0]}-{score[1]} {team_b}."
    if market == "map_total":
        evidence += f" {side.title()} {line:.1f} rounds (incl. OT)."
        if maximum_total is not None:
            evidence += f" Final total {minimum_total}."
        else:
            evidence += f" Minimum final total {minimum_total}."
        if minimum_total > line:
            return SettlementProposal("Win" if side == "over" else "Lose", evidence)
        if maximum_total is not None and maximum_total < line:
            return SettlementProposal("Lose" if side == "over" else "Win", evidence)
        return _pending(f"{evidence} More rounds are possible, including overtime.")

    if side == "b":
        minimum_margin, maximum_margin = -maximum_margin, -minimum_margin
    team = team_a if side == "a" else team_b
    minimum_margin += line
    maximum_margin += line
    evidence += f" {team} {line:+.1f} rounds (incl. OT)."
    if minimum_margin > 0:
        return SettlementProposal("Win", f"{evidence} Worst possible adjusted round difference {minimum_margin:+.1f}.")
    if maximum_margin < 0:
        return SettlementProposal("Lose", f"{evidence} Best possible adjusted round difference {maximum_margin:+.1f}.")
    return _pending(f"{evidence} The handicap can still be won or lost.")


def grade_result(metadata: dict, result: FixtureResult) -> SettlementProposal:
    """Propose Win/Lose only when the linked fixture and market are unambiguous.

    Provider adapters must report ``finished`` only for an ordinary finalized
    event, and map scores only for completed maps with verified map winners.
    Completed maps and mathematically decided map or round markets can be
    graded while a series is live.
    ``score`` is the final overall score; ``regulation_score`` omits extra time,
    overtime and shootouts. All scores initially follow the returned fixture's
    A/B order. The stored participant IDs, rather than mutable names, determine
    the appropriate orientation.

    No automatic Void proposal is made for a cancellation, postponement, tie in
    a two-way market, absent map, retirement, or other bookmaker-specific rule.
    Unimplemented markets, including qualification, remain subject to manual review.
    """
    if not isinstance(metadata, dict) or result is None:
        return _pending("No linked fixture result is available.")
    fixture = getattr(result, "fixture", None)
    if fixture is None:
        return _pending("The results provider did not return a fixture identity.")

    provider = _identifier(metadata.get("api_provider")).lower()
    fixture_id = _identifier(metadata.get("fixture_id"))
    sport = canonical_sport(metadata.get("sport"))
    if not provider or not fixture_id or not sport:
        return _pending("The saved bet has no complete fixture link.")
    if (
        provider != _identifier(getattr(fixture, "provider", None)).lower()
        or fixture_id != _identifier(getattr(fixture, "fixture_id", None))
        or sport != canonical_sport(getattr(fixture, "sport", None))
    ):
        return _pending("The returned fixture does not match the saved provider, event or sport.")
    if "scheduled_start" in metadata:
        saved = _scheduled_start(metadata["scheduled_start"])
        actual = _scheduled_start(getattr(fixture, "scheduled_start", None))
        if saved is None or actual != saved:
            return _pending("The returned fixture start does not match the scheduled UTC time saved with the bet.")

    stored_a = _identifier(metadata.get("team_a_id"))
    stored_b = _identifier(metadata.get("team_b_id"))
    returned_a = _identifier(getattr(fixture, "team_a_id", None))
    returned_b = _identifier(getattr(fixture, "team_b_id", None))
    if not stored_a or not stored_b or stored_a == stored_b:
        return _pending("The saved participant identities are missing or invalid.")
    if (stored_a, stored_b) == (returned_a, returned_b):
        reversed_order = False
        team_a = getattr(fixture, "team_a", "Team A")
        team_b = getattr(fixture, "team_b", "Team B")
    elif (stored_a, stored_b) == (returned_b, returned_a):
        reversed_order = True
        team_a = getattr(fixture, "team_b", "Team A")
        team_b = getattr(fixture, "team_a", "Team B")
    else:
        return _pending("The returned participant IDs do not match the linked bet.")

    status = str(getattr(result, "status", "unknown") or "unknown").strip().lower()
    market = str(metadata.get("market_type") or "").strip().lower()
    if status != "finished" and not (status == "live" and market in markets.LIVE_MARKETS):
        if status == "rescheduled":
            return _pending("The fixture start changed. Relink the confirmed match or review the bookmaker's settlement rules.")
        if status in {"cancelled", "postponed"}:
            return _pending(f"Fixture {status}; bookmaker settlement rules require review.")
        return _pending(f"Fixture status: {status}. A verified final result is required.")

    side = str(metadata.get("selected_side") or "").strip().lower()
    if market in markets.EXTRA:
        if (market not in market_types_for(provider, sport) or metadata.get("market_type") != market
                or metadata.get("selected_side") != side):
            return _pending("This provider or selection cannot verify the requested market.")
        if market in {"set_handicap", "sets_total"}:
            best_of = result.best_of
            if best_of not in (3, 5) or metadata.get("fixture_best_of") not in (None, best_of):
                return _pending("Confirm the match format before grading sets.")
            series = "maps_total" if market == "sets_total" else "match_handicap"
            equivalent = dict(metadata, fixture_best_of=best_of)
            proposal = _grade_series_maps(equivalent, result, status, reversed_order, team_a, team_b, series)
            return SettlementProposal(proposal.result, proposal.note.replace("map", "set"))
        return SettlementProposal(*grade_extra(metadata, result, reversed_order, sport, team_a, team_b))
    if market in ROUND_MARKETS:
        if provider != "cito" or sport not in {"cs2", "valorant"}:
            return _pending("This API does not provide verified map round scores.")
        return _grade_round_market(metadata, result, status, reversed_order, team_a, team_b, market, sport)
    if market in {"match_handicap", "maps_total"}:
        if market not in market_types_for(provider, sport):
            return _pending("This API does not provide verified series map counts.")
        return _grade_series_maps(metadata, result, status, reversed_order, team_a, team_b, market)
    if market == "match_winner":
        if sport not in _TWO_WAY_SPORTS or side not in {"a", "b"}:
            return _pending("Unsupported sport or selection for a two-way match winner.")
        score = _valid_score(getattr(result, "score", None), reversed_order)
        if score is None:
            return _pending("A verified final match score is unavailable.")
        scope = "Final match"
        if sport == "football":
            # A football 'winner' label is ambiguous between the 90-minute
            # and extra-time-inclusive markets. Only agree where the two
            # scopes produce the same winner, not merely the same result.
            regulation = _valid_score(getattr(result, "regulation_score", None), reversed_order)
            if regulation is None or _winner(regulation) != _winner(score):
                return _pending("Football winner scope is ambiguous; regulation and final winners must agree.")
            score = regulation
            scope = "Regulation match (same winner as final)"
        if _winner(score) == "draw":
            return _pending("Two-way market ended level; bookmaker draw/void rules require review.")
    elif market == "match_1x2":
        if sport not in _TWO_WAY_SPORTS or side not in {"a", "b", "draw"}:
            return _pending("Unsupported sport or selection for a three-way market.")
        if sport in _ESPORTS:
            score = _valid_score(getattr(result, "score", None), reversed_order)
            scope = "Final series"
        else:
            # Never substitute a final, extra-time-inclusive score for 1X2.
            score = _valid_score(getattr(result, "regulation_score", None), reversed_order)
            scope = "Regulation match"
        if score is None:
            return _pending("The score needed for this three-way market is unavailable.")
    elif market == "map_winner":
        if sport not in _ESPORTS or side not in {"a", "b"}:
            return _pending("Unsupported sport or selection for a map winner.")
        number = metadata.get("period_number")
        if type(number) is not int or number < 1:
            return _pending("A positive map number is required.")
        maps = getattr(result, "map_scores", None)
        if not isinstance(maps, dict):
            return _pending("No verified completed map scores are available.")
        score = _valid_score(maps.get(number), reversed_order)
        if score is None:
            if status == "live":
                return _pending(f"Map {number} has no verified completed score yet.")
            return _pending(f"Map {number} was unplayed or its result is unavailable; review required.")
        if _winner(score) == "draw":
            return _pending(f"Map {number} ended level; bookmaker rules require review.")
        scope = f"Map {number}"
    else:
        return _pending("This market needs manual settlement.")

    if sport == "mma" and market == "match_winner":
        winner = team_a if _winner(score) == "a" else team_b
        return SettlementProposal("Win" if _winner(score) == side else "Lose", f"Fight winner: {winner}.")
    if _winner(score) == side:
        proposed = "Win"
    else:
        proposed = "Lose"
    return SettlementProposal(proposed, f"{scope}: {team_a} {score[0]}-{score[1]} {team_b}.")
