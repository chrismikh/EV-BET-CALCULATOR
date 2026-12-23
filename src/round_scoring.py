"""Full-map round score rules for standard CS2 and Valorant competition."""


def valid_final_round_score(score, sport):
    if score is None:
        return False
    high, low = max(score), min(score)
    if high == 13 and low <= 11:
        return True
    if sport == "cs2":
        # MR3 overtime: 16-12/13/14, 19-15/16/17, and so on.
        return high >= 16 and (high - 16) % 3 == 0 and 2 <= high - low <= 4
    return high > 13 and high - low == 2


def live_round_bounds(score, sport):
    """Return the minimum final total and min/max team A margin.

    Regulation is first to 13 with overtime at 12-12. CS2 uses repeated
    six-round overtime blocks; Valorant overtime requires a two-round lead.
    A live nonterminal score can always reach more overtime, so there is no
    finite maximum final total. Terminal or inconsistent scores need a result.
    """
    if score is None or sport not in {"cs2", "valorant"}:
        return None
    a, b = score
    high, low = max(score), min(score)
    overtime_margin = 4 if sport == "cs2" else 2
    if high <= 12 and low < 12:
        # Every regulation finish must leave the loser on at most 11.
        # Overtime is also reachable from any such nonterminal score.
        return (13 + low, min(a - 13, -overtime_margin), max(13 - b, overtime_margin))
    if low < 12:
        return None
    if sport == "cs2":
        base = 12 + 3 * ((low - 12) // 3)
        if high > base + 3:
            return None
        minimum_total = base + 4 + low
    else:
        if high - low > 1:
            return None
        minimum_total = 2 * low + 2
    return minimum_total, -overtime_margin, overtime_margin
