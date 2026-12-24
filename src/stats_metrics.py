"""Read-only statistics on the same row snapshot as History."""
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from math import fsum
import re

try:
    from src.bet_validation import optional_number
    from src.normalization import name_key, normalize_tournament_name, split_matchup
    from src.result_identity import display_sport, markets, metadata_describes_bet
except ModuleNotFoundError:
    from bet_validation import optional_number
    from normalization import name_key, normalize_tournament_name, split_matchup
    from result_identity import display_sport, markets, metadata_describes_bet


MARKETS = {
    "match_winner": "Match winner", "match_1x2": "Match 1X2", "map_winner": "Map winner",
    "match_handicap": "Map handicap (series)", "maps_total": "Total maps",
    "map_handicap": "Round handicap (map)", "map_total": "Total rounds (map)",
}
ODDS_BANDS = ("1.00 to <1.50", "1.50 to <2.00", "2.00 to <3.00", "3.00 to <5.00", "5.00+", "Unknown")
GROUPS = ("Sports", "Tournaments", "Teams", "Bookmakers", "Bet markets", "Live vs pre-match", "Odds ranges")


def classify_pick(row, meta):
    """Use verified metadata first. Infer only familiar, unambiguous legacy formats."""
    no_team = "No identified team"
    teams = split_matchup(row[3])
    market = meta.get("market_type")
    if market and metadata_describes_bet(row, meta):
        side = meta.get("selected_side")
        team = no_team
        spec = markets.EXTRA.get(market)
        if side in ("a", "b") and (not spec or spec.sides in ("team", "three")):
            team = dict(zip(("a", "b"), teams))[side]
        if market in ("rounds_a", "reg_a", "period_a"):
            team = teams[0]
        if market in ("rounds_b", "reg_b", "period_b"):
            team = teams[1]
        if spec:
            label = spec.label.replace("Team A", "Team").replace("Team B", "Team")
            if market in markets.PLAYER_MARKETS:
                label = "Player " + label.lower()
            return label, team
        return MARKETS.get(market, "Other"), team

    prefix, _, pick = str(row[4] or "").partition(":")
    prefix = name_key(prefix)
    pick = name_key(pick)
    is_map = bool(re.fullmatch(r"\d+(?:st|nd|rd|th) map", prefix))
    if prefix == "total maps" and re.fullmatch(r"(?:over|under) \d+(?:\.\d+)?", pick):
        return "Total maps", no_team
    if is_map and re.fullmatch(r"(?:over|under) \d+(?:\.\d+)? rounds \(incl\. ot\)", pick):
        return MARKETS["map_total"], no_team
    if prefix == "match 1x2" and pick == "draw":
        return "Match 1X2", no_team
    if prefix in ("match", "match 1x2") or is_map:
        handicap = re.fullmatch(r"[+-]\d+(?:\.\d+)? (.+?)(?: \(incl\. ot\))?", pick)
        if handicap:
            pick = handicap.group(1)
        for team in teams:
            if not team or name_key(team) != pick:
                continue
            if is_map:
                if handicap:
                    return MARKETS["map_handicap"], team
                return "Map winner", team
            if handicap:
                return MARKETS["match_handicap"], team
            if prefix == "match 1x2":
                return "Match 1X2", team
            return "Match winner", team
    return "Custom / unclassified", no_team


def local_stamp(value):
    try:
        stamp = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
        if stamp.tzinfo:
            return stamp.astimezone().replace(tzinfo=None)
        return stamp
    except (ValueError, OverflowError, OSError):
        return None


def odds_band(odds):
    if odds is None:
        return ODDS_BANDS[-1]
    for i, upper in enumerate((1.5, 2, 3, 5)):
        if odds < upper:
            return ODDS_BANDS[i]
    return ODDS_BANDS[4]


@dataclass(frozen=True)
class Bet:
    sport: str
    tournament: str
    team: str
    bookmaker: str
    market: str
    timing: str
    odds: float | None
    stake: float | None
    result: str
    profit: float | None
    stamp: datetime | None
    search: str

    def category(self, group):
        if group == "Sports":
            return self.sport
        if group == "Tournaments":
            return f"{self.tournament} · {self.sport}"
        if group == "Teams":
            if self.team == "No identified team":
                return self.team
            return f"{self.team} · {self.sport}"
        if group == "Bookmakers":
            return self.bookmaker
        if group == "Bet markets":
            return self.market
        if group == "Live vs pre-match":
            return self.timing
        return odds_band(self.odds)


def prepare(records, metadata):
    prepared = []
    spellings = {}

    def canonical(kind, value):
        value = " ".join(str(value or "").split()) or "Unspecified"
        return spellings.setdefault((kind, name_key(value)), value)

    for row in records:
        if len(row) < 12:
            continue
        bid, sport, tournament, matchup, pick, timing, odds, stake, result, profit, created, book = row
        sport = canonical("sport", display_sport(str(sport or "").strip()))
        event = canonical("event", normalize_tournament_name(str(tournament or "")))
        market, team = classify_pick(row, metadata.get(bid) or {})
        status = name_key(result)
        if status not in ("win", "lose", "void"):
            status = "pending"
        mode = "Pre-match"
        if name_key(timing) == "live":
            mode = "Live"
        net = None
        if status in ("win", "lose"):
            net = optional_number(profit)
        search = name_key(" ".join(str(v or "") for v in (
            sport, event, tournament, matchup, pick, mode, status, market, book)))
        prepared.append(Bet(sport, event, canonical("team", team), canonical("book", book),
                            market, mode, optional_number(odds, 1), optional_number(stake, 0),
                            status, net, local_stamp(created), search))
    return prepared


def ratio(a, b):
    if b:
        return a / b
    return None


def net_sum(values):
    # Avoid displaying a signed zero after cancelling decimal stakes and returns.
    return round(fsum(values), 10)


def summarize(records):
    wins = losses = voids = live_wins = live_losses = 0
    odds, stakes, profits, roi_profits, roi_stakes = [], [], [], [], []
    for bet in records:
        if bet.odds is not None:
            odds.append(bet.odds)
        if bet.stake and bet.result != "void":
            stakes.append(bet.stake)
        if bet.result == "win":
            wins += 1
            live_wins += bet.timing == "Live"
        elif bet.result == "lose":
            losses += 1
            live_losses += bet.timing == "Live"
        elif bet.result == "void":
            voids += 1
        if bet.profit is not None:
            profits.append(bet.profit)
            if bet.stake:
                roi_stakes.append(bet.stake)
                roi_profits.append(bet.profit)
    decided = wins + losses
    settled = decided + voids
    return dict(total_bets=len(records), settled_bets=settled, pending_bets=len(records) - settled,
                wins=wins, losses=losses, voids=voids, win_rate=ratio(wins, decided),
                live_win_rate=ratio(live_wins, live_wins + live_losses),
                not_live_win_rate=ratio(wins - live_wins, decided - live_wins - live_losses),
                profit=net_sum(profits), roi_stake=fsum(roi_stakes), roi_count=len(roi_stakes),
                roi=ratio(net_sum(roi_profits), fsum(roi_stakes)), avg_odds=ratio(fsum(odds), len(odds)),
                wagered=fsum(stakes), avg_stake=ratio(fsum(stakes), len(stakes)),
                largest_win=max((p for p in profits if p > 0), default=None),
                largest_loss=min((p for p in profits if p < 0), default=None),
                missing_profit=decided - len(profits))


def group_records(records, group):
    groups = defaultdict(list)
    for bet in records:
        groups[bet.category(group)].append(bet)
    return groups


def timeline(records):
    """Net simultaneous entries before measuring a peak-to-trough drop."""
    changes = defaultdict(list)
    undated = 0
    for bet in records:
        if bet.profit is None:
            continue
        if bet.stamp is None:
            undated += 1
        else:
            changes[bet.stamp].append(bet.profit)
    running = peak = 0.0
    drawdown = None
    events = []
    for stamp, values in sorted(changes.items()):
        delta = net_sum(values)
        running = net_sum((running, delta))
        peak = max(peak, running)
        drawdown = max(drawdown or 0, round(peak - running, 10))
        events.append((stamp.date(), delta, len(values)))
    return events, drawdown, undated


def snapshot(records):
    overall = summarize(records)
    events, overall["drawdown"], overall["undated"] = timeline(records)
    sports = {name: summarize(group) for name, group in group_records(records, "Sports").items()}
    return dict(records=records, overall=overall, sports=sports, events=events)


@dataclass(frozen=True)
class Point:
    period: date
    index: int
    count: int
    change: float
    total: float


def series(events, interval):
    """One point per active local period. Keep calendar distances across gaps."""
    grouped = defaultdict(list)
    for day, delta, count in events:
        if interval == "Weekly":
            day -= timedelta(days=day.weekday())
        elif interval == "Monthly":
            day = day.replace(day=1)
        grouped[day].append((delta, count))
    points = []
    total = 0.0
    for day, values in sorted(grouped.items()):
        index = day.toordinal()
        if interval == "Weekly":
            index = (index - 1) // 7
        elif interval == "Monthly":
            index = day.year * 12 + day.month
        change = net_sum(value for value, _ in values)
        total = net_sum((total, change))
        points.append(Point(day, index, sum(n for _, n in values), change, total))
    return points
