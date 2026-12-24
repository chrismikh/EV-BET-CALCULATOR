"""Validation shared by the form, spreadsheet importer, and database boundary."""

from datetime import datetime, timezone
import math

try:
    from src.result_identity import markets, market_types_for, describe_selection, SERIES_FORMATS, ROUND_MARKETS, map_handicap_lines, total_maps_lines, valid_round_market
except ModuleNotFoundError:
    from result_identity import markets, market_types_for, describe_selection, SERIES_FORMATS, ROUND_MARKETS, map_handicap_lines, total_maps_lines, valid_round_market


# Flat optional fields live alongside the historical bet document. Old documents
# with no tracking metadata remain valid and continue to use manual settlement.
FIXTURE_FIELDS = frozenset({
    "api_provider", "fixture_id", "fixture_sport", "fixture_tournament",
    "fixture_team_a", "fixture_team_b", "team_a_id", "team_b_id", "scheduled_start",
})
MARKET_FIELDS = frozenset({"market_type", "selected_side", "period_number", "line"})
OPTIONAL_FIXTURE_FIELDS = frozenset({"fixture_best_of", "market_detail"})
LINK_FIELDS = FIXTURE_FIELDS | OPTIONAL_FIXTURE_FIELDS | MARKET_FIELDS
SETTLEMENT_FIELDS = frozenset({"settlement_source", "settlement_note", "settled_at"})
TRACKING_FIELDS = LINK_FIELDS | SETTLEMENT_FIELDS

_MARKETS = {
    "match_winner": {"a", "b"},
    "match_1x2": {"a", "b", "draw"},
    "map_winner": {"a", "b"},
    "match_handicap": {"a", "b"},
    "map_handicap": {"a", "b"},
    "maps_total": {"over", "under"},
    "map_total": {"over", "under"},
}
_PERIOD_MARKETS = frozenset({"map_winner", "map_handicap", "map_total"})
_LINE_MARKETS = frozenset({"match_handicap", "map_handicap", "maps_total", "map_total"})


def _utc_isoformat(value, label):
    if not isinstance(value, str):
        raise ValueError(f"{label} must be a timezone-aware ISO timestamp.")
    try:
        timestamp = datetime.fromisoformat(value.strip().replace("Z", "+00:00"))
        if timestamp.utcoffset() is None:
            raise ValueError
        return timestamp.astimezone(timezone.utc).isoformat()
    except (ValueError, OverflowError):
        raise ValueError(f"{label} must be a timezone-aware ISO timestamp.") from None


def normalize_tracking_metadata(data: dict) -> dict:
    """Validate complete merged tracking metadata, keeping explicitly-null fields.

    Missing fields are not added to legacy documents. If any fixture field is
    present, all identity fields are required for an unambiguous API link.
    A fixture can be linked without a supported market (manual review only).
    """
    metadata = {key: value for key, value in data.items() if key in TRACKING_FIELDS}
    for key in metadata:
        value = metadata[key]
        if value is None:
            continue
        if key == "period_number":
            if isinstance(value, bool):
                raise ValueError("Period number must be a positive integer.")
            number = finite_number(value, "Period number", 1)
            if not number.is_integer():
                raise ValueError("Period number must be a positive integer.")
            metadata[key] = int(number)
        elif key == "fixture_best_of":
            if isinstance(value, bool):
                raise ValueError("Series format must be best-of 1, 3, 5 or 7.")
            number = finite_number(value, "Series format", 1)
            if not number.is_integer() or int(number) not in SERIES_FORMATS:
                raise ValueError("Series format must be best-of 1, 3, 5 or 7.")
            metadata[key] = int(number)
        elif key == "line":
            if isinstance(value, bool):
                raise ValueError("Line must be a valid number.")
            metadata[key] = finite_number(value, "Line")
        elif key in {"scheduled_start", "settled_at"}:
            metadata[key] = _utc_isoformat(value, key.replace("_", " ").capitalize())
        else:
            # Provider IDs can be numeric in source payloads; store stable text.
            if key in {"fixture_id", "team_a_id", "team_b_id"} and isinstance(value, int) and not isinstance(value, bool):
                value = str(value)
            if not isinstance(value, str):
                raise ValueError(f"{key.replace('_', ' ').capitalize()} must be text.")
            value = value.strip()
            metadata[key] = value or None

    linked = any(metadata.get(key) is not None for key in FIXTURE_FIELDS)
    if linked:
        missing = [key for key in sorted(FIXTURE_FIELDS) if metadata.get(key) is None]
        if missing:
            raise ValueError(f"Incomplete fixture link: missing {', '.join(missing)}.")
        if metadata["team_a_id"] == metadata["team_b_id"]:
            raise ValueError("Fixture participants must have different IDs.")
    market = metadata.get("market_type")
    if market == "manual":
        market = None
        metadata["market_type"] = None
    if not linked and any(metadata.get(key) is not None for key in MARKET_FIELDS | OPTIONAL_FIXTURE_FIELDS):
        raise ValueError("A structured market requires a linked fixture.")
    detail = metadata.get("market_detail")
    if market in markets.EXTRA:
        sport = metadata["fixture_sport"]
        if market not in market_types_for(metadata["api_provider"], sport) or not describe_selection(
                metadata["fixture_team_a"], metadata["fixture_team_b"], market, metadata.get("selected_side"),
                metadata.get("period_number"), metadata.get("line"), metadata.get("fixture_best_of"), sport, detail):
            raise ValueError("Check the linked market, outcome, period and selection details.")
        return metadata
    if detail is not None:
        raise ValueError("This market does not take extra selection details.")
    if market is None:
        if any(metadata.get(key) is not None for key in ("selected_side", "period_number", "line")):
            raise ValueError("A market type is required before selecting a side, period or line.")
    else:
        if market not in _MARKETS:
            raise ValueError("Unsupported structured market type.")
        if metadata.get("selected_side") not in _MARKETS[market]:
            raise ValueError("Select a valid side for the structured market.")
        if market in _PERIOD_MARKETS:
            if metadata.get("period_number") is None:
                raise ValueError("The structured market requires a period number.")
        elif metadata.get("period_number") is not None:
            raise ValueError("This market does not use a period number.")
        if market in _LINE_MARKETS:
            if metadata.get("line") is None:
                raise ValueError("The structured market requires a line.")
            if market == "match_handicap" and metadata.get("fixture_best_of") is not None:
                if metadata["line"] not in map_handicap_lines(metadata["fixture_best_of"]):
                    raise ValueError("Select a half-map handicap valid for the linked series format.")
            if market == "maps_total" and metadata.get("fixture_best_of") is not None:
                if metadata["line"] not in total_maps_lines(metadata["fixture_best_of"]):
                    raise ValueError("Select a half-map total valid for the linked series format.")
            if market in ROUND_MARKETS and not valid_round_market(market, metadata.get("period_number"), metadata["line"], metadata.get("fixture_best_of")):
                raise ValueError("Choose a valid map number and half-round line.")
        elif metadata.get("line") is not None:
            raise ValueError("This market does not use a line.")
    return metadata


def finite_number(value, label: str, minimum=None) -> float:
    try:
        number = float(str(value).strip().replace(",", "."))
    except (TypeError, ValueError):
        raise ValueError(f"{label} must be a valid number.") from None
    if not math.isfinite(number):
        raise ValueError(f"{label} must be finite.")
    if minimum is not None and number < minimum:
        raise ValueError(f"{label} must be >= {minimum}.")
    return number


def optional_number(value, minimum=None):
    """Return a finite stored number, or None for absent/invalid historical data."""
    try:
        return finite_number(value, "Value", minimum)
    except ValueError:
        return None


def normalize_result(value) -> str:
    text = str(value or "").strip().lower()
    if text not in ("", "win", "lose", "void"):
        raise ValueError("Result must be Win, Lose, Void, or blank for pending bets.")
    return text.capitalize()


def calculate_profit(odds, amount, result) -> float:
    odds = finite_number(odds, "Decimal odds", 1)
    amount = finite_number(amount, "Bet amount", 0)
    result = normalize_result(result)
    if result == "Win":
        profit = (odds - 1) * amount
    elif result == "Lose":
        profit = -amount
    else:
        profit = 0.0
    return round(finite_number(profit, "Profit"), 2)


def normalize_bet(data: dict) -> dict:
    bet = dict(data)
    for field in ("sport", "tournament", "matchup", "bet", "provider"):
        bet[field] = str(bet.get(field) or "").strip()
        if not bet[field]:
            raise ValueError(f"{field.replace('_', ' ').capitalize()} is required.")
    bet["odds"] = finite_number(bet.get("odds"), "Decimal odds", 1)
    amount = bet.get("bet_amount")
    bet["result"] = normalize_result(bet.get("result"))
    if bet["result"] in ("Win", "Lose") and amount in (None, "") and bet.get("profit") in (None, ""):
        raise ValueError("Bet amount is required to calculate missing profit.")
    bet["bet_amount"] = finite_number(0 if amount in (None, "") else amount, "Bet amount", 0)
    status = str(bet.get("live_status") or "NOT LIVE").strip().upper()
    if status not in ("LIVE", "NOT LIVE"):
        raise ValueError("Live status must be LIVE or NOT LIVE.")
    bet["live_status"] = status
    if bet["result"] in ("", "Void"):
        bet["profit"] = 0.0
    elif bet.get("profit") in (None, ""):
        bet["profit"] = calculate_profit(bet["odds"], bet["bet_amount"], bet["result"])
    else:
        bet["profit"] = finite_number(bet["profit"], "Profit")
    bet.update(normalize_tracking_metadata(bet))
    return bet
