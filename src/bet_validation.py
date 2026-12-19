"""Validation shared by the form, spreadsheet importer, and database boundary."""

import math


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
    if text not in ("", "win", "lose"):
        raise ValueError("Result must be Win, Lose, or blank for pending bets.")
    return text.capitalize()


def calculate_profit(odds, amount, result) -> float:
    odds = finite_number(odds, "Decimal odds", 1)
    amount = finite_number(amount, "Bet amount", 0)
    result = normalize_result(result)
    profit = (odds - 1) * amount if result == "Win" else -amount if result else 0.0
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
    if bet["result"] and amount in (None, "") and bet.get("profit") in (None, ""):
        raise ValueError("Bet amount is required to calculate missing profit.")
    bet["bet_amount"] = finite_number(0 if amount in (None, "") else amount, "Bet amount", 0)
    status = str(bet.get("live_status") or "NOT LIVE").strip().upper()
    if status not in ("LIVE", "NOT LIVE"):
        raise ValueError("Live status must be LIVE or NOT LIVE.")
    bet["live_status"] = status
    if not bet["result"]:
        bet["profit"] = 0.0
    elif bet.get("profit") in (None, ""):
        bet["profit"] = calculate_profit(bet["odds"], bet["bet_amount"], bet["result"])
    else:
        bet["profit"] = finite_number(bet["profit"], "Profit")
    return bet
