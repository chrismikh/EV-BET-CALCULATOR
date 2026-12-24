"""Read-only match lookup and settlement suggestions, shared by every pending bet."""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
from datetime import datetime, time as day_time, timezone, timedelta
import math
import time

try:
    from src.result_providers import Fixture, ProviderError, build_providers, supported_market_types, filter_fixtures
    from src.result_identity import markets, FAST_MARKETS, SERIES_FORMATS, canonical_sport, market_description, metadata_describes_bet, metadata_describes_fixture
    from src.settlement_engine import grade_result
except ModuleNotFoundError:
    from result_providers import Fixture, ProviderError, build_providers, supported_market_types, filter_fixtures
    from result_identity import markets, FAST_MARKETS, SERIES_FORMATS, canonical_sport, market_description, metadata_describes_bet, metadata_describes_fixture
    from settlement_engine import grade_result


LINK_FIELDS = (
    "api_provider", "fixture_id", "fixture_sport", "fixture_tournament",
    "fixture_team_a", "fixture_team_b", "team_a_id", "team_b_id",
    "scheduled_start", "market_type", "selected_side", "period_number", "line",
    "fixture_best_of", "market_detail",
)


def fixture_metadata(fixture, market=None, side=None, period=None, line=None, detail=None):
    return dict(api_provider=fixture.provider, fixture_id=fixture.fixture_id,
                fixture_sport=fixture.sport, fixture_tournament=fixture.tournament,
                fixture_team_a=fixture.team_a, fixture_team_b=fixture.team_b,
                team_a_id=fixture.team_a_id, team_b_id=fixture.team_b_id,
                scheduled_start=fixture.scheduled_start, market_type=market,
                selected_side=side, period_number=period, line=line,
                fixture_best_of=fixture.best_of, market_detail=detail)


def linked_fixture(metadata):
    if not isinstance(metadata, dict):
        return None
    required = LINK_FIELDS[:9]
    if not all(isinstance(metadata.get(field), str) and metadata[field].strip() for field in required):
        return None
    if metadata["team_a_id"] == metadata["team_b_id"]:
        return None
    best_of = metadata.get("fixture_best_of")
    if type(best_of) is not int or best_of not in SERIES_FORMATS:
        best_of = None
    return Fixture(provider=metadata["api_provider"], fixture_id=metadata["fixture_id"],
                   sport=metadata["fixture_sport"], tournament=metadata["fixture_tournament"],
                   team_a=metadata["fixture_team_a"], team_b=metadata["fixture_team_b"],
                   team_a_id=metadata["team_a_id"], team_b_id=metadata["team_b_id"],
                   scheduled_start=metadata["scheduled_start"], best_of=best_of)


def _review_context(row, metadata):
    if not isinstance(metadata, dict):
        metadata = {}
    expected = {field: metadata.get(field) for field in LINK_FIELDS}
    for field in ("settlement_source", "settlement_note", "settled_at"):
        expected[field] = metadata.get(field)
    expected.update(sport=row[1], tournament=row[2], matchup=row[3], bet=row[4],
                    live_status=row[5], odds=row[6], bet_amount=row[7], result=row[8],
                    profit=row[9], provider=row[11])
    return expected


def proposal_matches_bet(item, row, metadata):
    """Keep local suggestions only while their entire reviewed context is current."""
    return bool(item.bet_id == row[0] and not row[8] and item.expected == _review_context(row, metadata))


def _has_stake(value):
    if isinstance(value, bool):
        return False
    try:
        amount = float(value)
        return math.isfinite(amount) and amount > 0
    except (ValueError, TypeError, OverflowError):
        return False


def _automatic_delay(sport, map_number=None):
    """Wait for the estimated end of the selected map or the full match."""
    if map_number is not None:
        return timedelta(minutes=45 * map_number)
    sport = canonical_sport(sport)
    if sport == "football":
        return timedelta(hours=2)
    if sport in {"tennis", "cs2", "valorant", "dota2", "lol"}:
        return timedelta(hours=4)
    return timedelta(hours=3)


@dataclass
class ReviewItem:
    bet_id: str
    matchup: str
    bet: str
    status: str
    note: str
    result: str | None = None
    expected: dict | None = None


class ResultTracker:
    """No database writes here; results are cached and proposed for manual review."""

    def __init__(self):
        self._keys = {}
        self._providers = {}
        self._request_counts = Counter()
        self.standard_minutes = 30
        self.fast_minutes = 5
        self._cache = {}
        self._lookup_cache = {}

    def request_counts(self):
        """Snapshot HTTP attempts across all keys used in this application session."""
        return dict(self._request_counts)

    def test_connection(self, keys, provider):
        """Probe one fixture feed, respecting the same limits as normal lookups."""
        try:
            source = self._configured(keys).get(provider)
            if source is None:
                return "No key configured."
            return source.test_connection()
        except ProviderError as exc:
            return exc.status
        except Exception:
            # Never expose a request URL, response body or credential to the UI.
            return "Connection test failed. Check the key and service."

    def _configured(self, keys):
        if self._keys != keys:
            changed = {name for name in self._keys.keys() | keys.keys()
                       if self._keys.get(name) != keys.get(name)}
            for name in changed:
                self._providers.pop(name, None)
            replacements = build_providers({name: keys[name] for name in changed if name in keys})
            for provider in replacements.values():
                provider.request_counts = self._request_counts
            self._providers.update(replacements)
            self._cache = {key: value for key, value in self._cache.items() if key[0] not in changed}
            self._lookup_cache = {key: value for key, value in self._lookup_cache.items() if key[0] not in changed}
            self._keys = dict(keys)
        return self._providers

    def search(self, keys, sport, scheduled_date, query, *, zone=timezone.utc):
        """Find matches on a calendar day in the given time zone (None = system local)."""
        # Convert both midnight boundaries separately because a local day can span
        # different UTC dates and have a changing offset at daylight-saving time.
        start = datetime.combine(scheduled_date, day_time.min, tzinfo=zone).astimezone(timezone.utc)
        end = datetime.combine(scheduled_date + timedelta(days=1), day_time.min, tzinfo=zone).astimezone(timezone.utc)
        utc_dates = []
        current_date = start.date()
        while datetime.combine(current_date, day_time.min, tzinfo=timezone.utc) < end:
            utc_dates.append(current_date)
            current_date += timedelta(days=1)
        providers = self._configured(keys)
        if not providers:
            raise ValueError("Configure a results API key in Settings → Result Tracking first.")
        errors = []
        attempted = False
        for name in ("cito", "api_sports", "oddspapi"):
            provider = providers.get(name)
            if provider is None or not provider.supports(sport):
                continue
            attempted = True
            fixtures = []
            complete = True
            for utc_date in utc_dates:
                cache_key = (name, canonical_sport(sport), utc_date)
                cached = self._lookup_cache.get(cache_key)
                if not cached or time.monotonic() - cached[0] >= (60 if cached[1] is None else 300):
                    try:
                        # Cache the complete UTC day feed so neighboring local dates
                        # or different search terms can reuse previously retrieved matches.
                        day_fixtures = provider.search_fixtures(sport, utc_date, "")
                    except Exception:
                        # Never display raw failures: URLs can contain API keys.
                        day_fixtures = None
                    self._lookup_cache[cache_key] = (time.monotonic(), day_fixtures)
                else:
                    day_fixtures = cached[1]
                if day_fixtures is None:
                    complete = False
                    break
                fixtures.extend(day_fixtures)
            if not complete:
                errors.append(name)
                continue
            matches = []
            for fixture in filter_fixtures(fixtures, None, query):
                scheduled_start = datetime.fromisoformat(fixture.scheduled_start.replace("Z", "+00:00"))
                if start <= scheduled_start < end:
                    matches.append(fixture)
            if matches:
                return sorted(matches, key=lambda fixture: fixture.scheduled_start)
        if not attempted:
            raise ValueError("No configured API supports this sport. Manual entry is still available.")
        if errors:
            raise ValueError("No matching fixtures were retrieved; lookup failed for " + ", ".join(errors) + ". Check API availability, key and quota.")
        return []

    def check(self, keys, rows, metadata, automatic=False):
        providers = self._configured(keys)
        result = []
        now = datetime.now(timezone.utc)
        batch_scores = {}
        attempts = Counter()
        batch_limit = 10
        early_map_fixtures = set()
        round_fixtures = set()
        details = {}
        rows = list(rows)
        if automatic:
            batch_limit = 5
        # Plan optional calls for the entire batch, including checks where the
        # match winner happens to come before a round or player selection.
        for row in rows:
            meta = metadata.get(row[0]) or {}
            market = meta.get("market_type")
            if row[8] or not market or not _has_stake(row[7]) or not metadata_describes_bet(row, meta):
                continue
            sport = canonical_sport(meta.get("fixture_sport"))
            key = (meta.get("api_provider"), meta.get("fixture_id"), sport)
            if key[0] == "cito" and market in markets.LIVE_MARKETS:
                early_map_fixtures.add(key)
                if market in FAST_MARKETS:
                    round_fixtures.add(key)
            if market in markets.HISTORY or market in markets.PLAYER_MARKETS:
                details.setdefault(key, set()).add((market, meta.get("period_number")))
        for row in rows:
            if row[8]:
                continue
            bid = row[0]
            meta = metadata.get(bid) or {}
            fixture = linked_fixture(meta)
            expected = _review_context(row, meta)

            def item(status, note, outcome=None):
                return ReviewItem(bid, str(row[3]), str(row[4]), status, note, outcome, expected)

            if fixture is None:
                result.append(item("Not tracked", "Link a match using Edit → Search API matches."))
                continue
            if not meta.get("market_type"):
                result.append(item("Needs review", "Custom selection: choose a supported market to check automatically."))
                continue
            if meta.get("market_type") not in supported_market_types(fixture):
                result.append(item("Needs review", "This API does not provide verified scores for the linked market."))
                continue
            if not metadata_describes_bet(row, meta):
                result.append(item("Needs review", "Stored text no longer agrees with the linked selection. Edit and confirm the match."))
                continue
            if not _has_stake(row[7]):
                result.append(item("Needs review", "Enter the actual stake before accepting a result."))
                continue
            try:
                start = datetime.fromisoformat(fixture.scheduled_start.replace("Z", "+00:00"))
                if start.utcoffset() is None:
                    raise ValueError("Missing timezone")
            except (AttributeError, TypeError, ValueError, OverflowError):
                result.append(item("Needs review", "Missing or invalid match starting time."))
                continue
            if start > now:
                result.append(item("Scheduled", "The match has not started yet."))
                continue
            source = providers.get(fixture.provider)
            if source is None:
                result.append(item("Needs review", "The linked API key is not configured."))
                continue
            cache_key = (fixture.provider, fixture.fixture_id, canonical_sport(fixture.sport),
                         fixture.team_a_id, fixture.team_b_id, start)
            requested = frozenset(details.get(cache_key[:3], ()))
            cache_key += (requested,)
            live_maps = fixture.provider == "cito"
            map_number = None
            if live_maps and meta.get("market_type") in {"map_winner", "set_winner", *markets.MOBA}:
                map_number = meta.get("period_number")
            elif live_maps and meta.get("market_type") in {"match_handicap", "maps_total", "set_handicap", "sets_total"}:
                # Start checking series map markets early, as maps finish.
                map_number = 1
            delay = _automatic_delay(fixture.sport, map_number)
            if live_maps and meta.get("market_type") in FAST_MARKETS:
                # Check early enough to observe individual maps in progress.
                delay = timedelta(minutes=5)
            grading_metadata = dict(meta, sport=fixture.sport)
            if automatic and start + delay > now:
                # If a manual check already verified a short map, preserve that
                # proposal without making a background request before its estimate.
                cached = self._cache.get(cache_key)
                if cached and cached[1] is not None:
                    proposal = grade_result(grading_metadata, cached[1])
                    if proposal.result:
                        result.append(item("Ready for review", proposal.note, proposal.result))
                        continue
                minutes = delay // timedelta(minutes=1)
                if minutes % 60 == 0:
                    timing = f"{minutes // 60} hours"
                else:
                    timing = f"{minutes} minutes"
                result.append(item("Awaiting result", f"Automatic checks start {timing} after the scheduled start."))
                continue
            if cache_key not in batch_scores:
                cache = self._cache.get(cache_key)
                ttl = 900
                if automatic:
                    ttl = 14400
                    round_refresh = cache_key[:3] in round_fixtures and now < start + timedelta(hours=8)
                    if cache and cache[1] is not None:
                        if requested and cache[1].status == "finished" and now < start + timedelta(hours=8):
                            # Detailed stats may arrive after the series is marked finished.
                            ttl = 1800
                        elif cache[1].status in {"finished", "cancelled", "rescheduled"}:
                            ttl = 86400
                        elif cache_key[:3] in early_map_fixtures and now < start + timedelta(hours=8) and cache[1].status in {"live", "scheduled", "unknown"}:
                            ttl = 300 if round_refresh else 1800
                    elif round_refresh:
                        ttl = 300
                    # A second, faster fixture can wake the shared timer early.
                    minimum = self.standard_minutes
                    if round_refresh:
                        minimum = self.fast_minutes
                    ttl = max(ttl, 60 * minimum)
                elif cache and (requested or cache[1] is None or cache[1].status in {"live", "scheduled", "unknown"}):
                    # Check Results should promptly see a newly completed map,
                    # while avoiding repeated API calls within the same minute.
                    ttl = 60
                if cache and time.monotonic() - cache[0] < ttl:
                    batch_scores[cache_key] = cache[1]
                elif attempts[fixture.provider] >= batch_limit:
                    result.append(item("Awaiting result", "The batch request limit was reached; check again later."))
                    continue
                else:
                    attempts[fixture.provider] += 1
                    try:
                        if requested and fixture.provider == "cito":
                            scores = source.fetch_result(fixture, markets={m for m, n in requested},
                                                         periods={n for m, n in requested})
                        elif requested and fixture.provider == "api_sports":
                            scores = source.fetch_result(fixture, player_stats=True)
                        else:
                            scores = source.fetch_result(fixture)
                    except Exception:
                        scores = None
                    # Cache both successes and failures, measured after completion.
                    self._cache[cache_key] = (time.monotonic(), scores)
                    batch_scores[cache_key] = scores
            scores = batch_scores[cache_key]
            if scores is None:
                result.append(item("Awaiting result", "The result API could not return a result. Check the key, service and quota, then try again later."))
                continue
            proposal = grade_result(grading_metadata, scores)
            if proposal.result:
                result.append(item("Ready for review", proposal.note, proposal.result))
            else:
                status = {"scheduled": "Scheduled", "live": "In progress", "unknown": "Awaiting result"}.get(scores.status, "Needs review")
                if scores.status == "live" and meta.get("market_type") in {"map_winner", "set_winner", *markets.MOBA}:
                    status = "Awaiting set result" if fixture.sport == "tennis" else "Awaiting map result"
                elif scores.status == "live" and meta.get("market_type") in {"match_handicap", "set_handicap"}:
                    status = "Awaiting handicap result"
                elif scores.status == "live" and meta.get("market_type") in {"maps_total", "sets_total"}:
                    status = "Awaiting total sets result" if fixture.sport == "tennis" else "Awaiting total maps result"
                elif scores.status == "live" and meta.get("market_type") in FAST_MARKETS:
                    status = "Awaiting round result"
                result.append(item(status, proposal.note))
        return result
