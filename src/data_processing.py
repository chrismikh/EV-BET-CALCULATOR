from __future__ import annotations

from typing import List, Dict

try:
    from src.database import DatabaseManager
except ModuleNotFoundError:
    from database import DatabaseManager

try:
    from src.models import MatchBetTuple, SheetCacheEntry
except ModuleNotFoundError:
    from models import MatchBetTuple, SheetCacheEntry

try:
    from src.utils import round_odds_key
except ModuleNotFoundError:
    from utils import round_odds_key

def load_bet_snapshot(db: DatabaseManager, force_refresh_network: bool = False):
    """Load one consistent snapshot; errors propagate without clearing good data."""
    fetch_snapshot = getattr(db, "fetch_bet_snapshot_records", None)
    if callable(fetch_snapshot):
        records, tracking = fetch_snapshot(force_refresh=force_refresh_network)
    else:
        records = db.fetch_all_bets(force_refresh=force_refresh_network)
        tracking = {}
        fetch_metadata = getattr(db, "fetch_tracking_metadata", None)
        if callable(fetch_metadata):
            tracking = fetch_metadata(force_refresh=False)
    settled = [(r[1], r[2], r[3], r[4], r[5], r[6], r[8], r[11])
               for r in records if str(r[8] or "").strip().lower() in ("win", "lose")]
    return process_bets_to_cache(settled), settled, records, tracking


def process_bets_to_cache(bets: List[MatchBetTuple]) -> Dict[str, SheetCacheEntry]:
    agg = {}
    for sport, _, _, _, live_status, odds, result, _provider in bets:
        k = round_odds_key(odds)
        if k is None: continue
        if str(result or "").strip().lower() not in ("win", "lose"): continue
        if sport not in agg: agg[sport] = {}
        if k not in agg[sport]: agg[sport][k] = {'lw':0,'lt':0,'pw':0,'pt':0}
        
        is_live = str(live_status or "").strip().upper() == "LIVE"
        is_win = str(result).strip().lower() == "win"
        
        if is_live:
            agg[sport][k]['lt'] += 1
            if is_win: agg[sport][k]['lw'] += 1
        else:
            agg[sport][k]['pt'] += 1
            if is_win: agg[sport][k]['pw'] += 1
            
    cache = {}
    for sport, odds_map in agg.items():
        rows = []
        index = {}
        for k in sorted(odds_map.keys()):
            stats = odds_map[k]
            lt, lw = stats['lt'], stats['lw']
            pt, pw = stats['pt'], stats['pw']
            live_wr = (lw / lt) if lt > 0 else None
            prem_wr = (pw / pt) if pt > 0 else None
            tup = (k, live_wr, prem_wr, lt if lt > 0 else None, pt if pt > 0 else None)
            rows.append(tup)
            index[k] = (live_wr, prem_wr, lt if lt > 0 else None, pt if pt > 0 else None)
        cache[sport] = SheetCacheEntry(rows, index)
    return cache


