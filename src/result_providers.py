"""Conservative, read-only adapters for match results.

Provider schemas are isolated here. Missing, ambiguous, or awarded scores are
never converted to a result on which a bet can be settled.
"""
from __future__ import annotations

from collections import Counter, defaultdict, deque
from collections.abc import Mapping
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta, timezone
import re
import time as clock
from typing import Any
from urllib.parse import quote

import requests

try:
    from .result_identity import SERIES_FORMATS, canonical_sport, supported_market_types
    from .round_scoring import live_round_bounds, valid_final_round_score
except ImportError:
    from result_identity import SERIES_FORMATS, canonical_sport, supported_market_types
    from round_scoring import live_round_bounds, valid_final_round_score


@dataclass(frozen=True)
class Fixture:
    provider: str
    fixture_id: str
    sport: str
    tournament: str
    team_a: str
    team_b: str
    team_a_id: str
    team_b_id: str
    scheduled_start: str
    status: str = field(default="", compare=False)
    best_of: int | None = None


@dataclass(frozen=True)
class FixtureResult:
    fixture: Fixture
    status: str
    score: tuple[int, int] | None = None
    map_scores: dict[int, tuple[int, int]] = field(default_factory=dict)
    regulation_score: tuple[int, int] | None = None
    best_of: int | None = None
    completed_maps_score: tuple[int, int] | None = None
    live_map_scores: dict[int, tuple[int, int]] = field(default_factory=dict)
    round_winners: dict[int, dict[int, str]] = field(default_factory=dict)
    map_stats: dict[int, dict] = field(default_factory=dict)
    period_scores: dict[int, tuple[int, int]] = field(default_factory=dict)
    player_stats: dict[str, dict] = field(default_factory=dict)


class ProviderError(RuntimeError):
    """A safe-to-display provider error. Never includes credentials or URLs."""

    def __init__(self, message, *, status="Unexpected response. Check the key and service."):
        super().__init__(message)
        self.status = status


def _dict(value: Any) -> dict:
    if isinstance(value, dict):
        return value
    return {}


def _list(value: Any) -> list:
    if isinstance(value, list):
        return value
    return []


def _str(value: Any) -> str:
    if isinstance(value, str):
        return value.strip()
    if isinstance(value, int) and not isinstance(value, bool):
        return str(value)
    return ""


def _int(value: Any) -> int | None:
    # Never turn null, booleans or fractional values into a real score.
    if isinstance(value, int) and not isinstance(value, bool) and value >= 0:
        return value
    if isinstance(value, str) and re.fullmatch(r"\d+", value):
        return int(value)
    return None


def _score(a: Any, b: Any) -> tuple[int, int] | None:
    left, right = _int(a), _int(b)
    if left is None or right is None:
        return None
    return left, right


def _home_away(value: Any) -> tuple[int, int] | None:
    value = _dict(value)
    return _score(value.get("home"), value.get("away"))


def _timestamp(value: Any) -> str:
    try:
        stamp = datetime.fromisoformat(_str(value).replace("Z", "+00:00"))
        if stamp.tzinfo is None:
            return ""
        return stamp.astimezone(timezone.utc).isoformat()
    except (ValueError, OverflowError):
        return ""


def _make_fixture(provider: str, fixture_id: Any, sport: str, tournament: Any,
                  team_a: Any, team_b: Any, team_a_id: Any, team_b_id: Any,
                  scheduled_start: Any, status: str = "", best_of: int | None = None) -> Fixture | None:
    values = [_str(fixture_id), _str(tournament), _str(team_a), _str(team_b),
              _str(team_a_id), _str(team_b_id), _timestamp(scheduled_start)]
    if not all(values) or values[4] == values[5]:
        return None
    if values[2].casefold() == values[3].casefold():
        return None
    if any(v.casefold() in {"tbd", "unknown", "to be determined"} for v in values[2:4]):
        return None
    if best_of not in SERIES_FORMATS:
        best_of = None
    return Fixture(provider, values[0], canonical_sport(sport), values[1], values[2], values[3],
                   values[4], values[5], values[6], status, best_of)


def _matches_identity(expected: Fixture, actual: Fixture | None) -> bool:
    if actual is None:
        return False
    return (expected.provider, expected.fixture_id, canonical_sport(expected.sport),
            expected.team_a_id, expected.team_b_id) == (
                actual.provider, actual.fixture_id, canonical_sport(actual.sport),
                actual.team_a_id, actual.team_b_id)


def _same_schedule(expected: Fixture, actual: Fixture) -> bool:
    # A postponement or changed scheduled kickoff can change the bookmaker's
    # settlement rules. Require renewed fixture confirmation in either case.
    linked_start = _timestamp(expected.scheduled_start)
    return bool(linked_start and linked_start == _timestamp(actual.scheduled_start))


def filter_fixtures(fixtures: list[Fixture], scheduled_date: date | None, query: str) -> list[Fixture]:
    tokens = re.findall(r"\w+", query.casefold())
    tokens = [token for token in tokens if token not in {"vs", "v", "versus"}]
    candidates = {}
    conflicting = set()
    for fixture in fixtures:
        existing = candidates.get(fixture.fixture_id)
        if existing is not None and existing != fixture:
            conflicting.add(fixture.fixture_id)
        candidates[fixture.fixture_id] = fixture
    result = []
    for fixture in candidates.values():
        if fixture.fixture_id in conflicting:
            continue
        if scheduled_date is not None and fixture.scheduled_start[:10] != scheduled_date.isoformat():
            continue
        haystack = f"{fixture.team_a} {fixture.team_b} {fixture.tournament}".casefold()
        if all(token in haystack for token in tokens):
            result.append(fixture)
    return result


def _forfeit(row: dict) -> bool:
    for key in ("isForfeit", "is_forfeit", "forfeit", "forfeitedMaps", "forfeited_maps", "walkover"):
        if row.get(key):
            return True
    status_long = _dict(row.get("status")).get("long")
    for raw in (row.get("resultType"), row.get("result_type"), row.get("status"),
                row.get("statusName"), status_long):
        value = _str(raw).casefold()
        if any(word in value for word in ("forfeit", "walkover", "abandon", "awarded", "default", "retired")):
            return True
    return False


class _Provider:
    name = ""
    base_url = ""
    sports: dict[str, Any] = {}
    quota = 0
    quota_window = 30 * 24 * 3600
    calls_per_minute = 0
    endpoint_intervals: dict[str, float] = {}
    remaining_header = ""
    quota_per_base_url = False

    def __init__(self, api_key: str, session: requests.Session | None = None):
        self._api_key = api_key
        if session is None:
            session = requests.Session()
        self._session = session
        self.request_counts = Counter()
        self._requests = defaultdict(deque)
        self._last_request = {}
        self._blocked_until = {}
        self._restricted_paths = {}

    def supports(self, sport: str) -> bool:
        return canonical_sport(sport) in self.sports

    def _require_sport(self, sport: str) -> Any:
        if not self.supports(sport):
            raise ProviderError(f"{self.name} does not support this sport")
        return self.sports[canonical_sport(sport)]

    def _quota_bucket(self, base_url):
        if self.quota_per_base_url:
            return base_url
        return self.name

    def _reserve_request(self, path, base_url):
        """Bound actual HTTP attempts, including secondary lookups, during this session."""
        bucket = self._quota_bucket(base_url)
        now = clock.monotonic()
        if self._restricted_paths.get((bucket, path), 0) > now:
            raise ProviderError(f"{self.name} access to this endpoint is temporarily unavailable",
                                status="Access restricted. Check your plan and retry later.")
        if self._blocked_until.get(bucket, 0) > now:
            raise ProviderError(f"{self.name} is temporarily paused after an API limit or error",
                                status="Paused after an API limit or error. Try later.")
        requests_made = self._requests[bucket]
        while requests_made and now - requests_made[0] >= self.quota_window:
            requests_made.popleft()
        if self.quota and len(requests_made) >= self.quota:
            raise ProviderError(f"{self.name} free-plan request allowance reached for this session",
                                status="Request allowance reached. Try later.")
        if self.calls_per_minute and sum(
                now - stamp < 60 for stamp in requests_made) >= self.calls_per_minute:
            raise ProviderError(f"{self.name} per-minute request limit reached; try again later",
                                status="Rate limit reached. Try later.")
        interval = self.endpoint_intervals.get(path, 0)
        last = self._last_request.get(path)
        if last is not None and now - last < interval:
            # Only bounded sub-second/second endpoint pacing; work runs in a worker.
            clock.sleep(interval - (now - last))
        now = clock.monotonic()
        self._last_request[path] = now
        requests_made.append(now)
        return bucket

    def _get(self, path: str, params: dict | None = None, headers: dict | None = None,
             allow_not_found: bool = False, base_url: str | None = None) -> Any:
        if params is None:
            params = {}
        if headers is None:
            headers = {}
        if base_url is None:
            base_url = self.base_url
        bucket = self._reserve_request(path, base_url)
        # Count actual attempts, including failed and secondary requests, but never cache hits.
        self.request_counts[self.name] += 1
        try:
            response = self._session.get(base_url + path, params=params, headers=headers,
                                         timeout=(5, 15), allow_redirects=False)
        except requests.RequestException:
            self._blocked_until[bucket] = clock.monotonic() + 60
            raise ProviderError(f"{self.name} connection failed", status="Connection failed. Try later.") from None
        response_headers = getattr(response, "headers", {})
        if not isinstance(response_headers, Mapping):
            response_headers = {}
        if self.remaining_header and _int(response_headers.get(self.remaining_header)) == 0:
            # The provider also counts use outside this app. Respect its quota.
            delay = 4 * 3600
            reset_at = _int(response_headers.get("X-RateLimit-Monthly-Reset"))
            if reset_at is not None:
                delay = max(60, reset_at - clock.time())
            self._blocked_until[bucket] = clock.monotonic() + delay
        if response.status_code == 404 and allow_not_found:
            return None
        if response.status_code == 429:
            try:
                error = _dict(_dict(response.json()).get("error"))
            except ValueError:
                error = {}
            code = _str(error.get("code")).upper()
            if code == "HISTORICAL_ARCHIVE_CAP_EXCEEDED":
                # This restriction does not apply to ordinary current fixtures.
                raise ProviderError(f"{self.name} historical request allowance reached")
            delay = _int(response_headers.get("Retry-After"))
            if delay is None:
                if code in {"RATE_LIMITED", "RATE_LIMIT_EXCEEDED", "TOO_MANY_CONCURRENT_REQUESTS"}:
                    delay = 60
                else:
                    delay = 4 * 3600
            self._blocked_until[bucket] = max(
                self._blocked_until.get(bucket, 0), clock.monotonic() + max(1, delay)
            )
            raise ProviderError(f"{self.name} quota/rate limit reached; try again later",
                                status="Rate limit or quota reached. Try later.")
        if not 200 <= response.status_code < 300:
            if response.status_code == 403:
                # A plan restriction on optional stats does not invalidate the key.
                self._restricted_paths[bucket, path] = clock.monotonic() + 300
            elif response.status_code == 401 or response.status_code >= 500:
                self._blocked_until[bucket] = clock.monotonic() + 300
            status = "Provider unavailable. Try later."
            if response.status_code == 401:
                status = "Key rejected. Check your API key."
            elif response.status_code == 403:
                status = "Access denied. Check your key and plan."
            raise ProviderError(f"{self.name} request failed (HTTP {response.status_code})", status=status)
        try:
            return response.json()
        except ValueError:
            raise ProviderError(f"{self.name} returned invalid JSON") from None


class CitoProvider(_Provider):
    """Cito esports, tennis and fight fixtures. API documentation: citoapi.com/docs/api."""
    name = "cito"
    base_url = "https://api.citoapi.com/api/v1"
    sports = {sport: sport for sport in ("cs2", "valorant", "tennis", "mma", "dota2", "lol", "cod")}
    quota = 500
    calls_per_minute = 10
    remaining_header = "X-Cito-Credits-Remaining"

    def test_connection(self):
        body = self._request("/cs2/matches/today", {"limit": 1})
        if not isinstance(body.get("data"), list):
            raise ProviderError("cito returned an unrecognized fixture list")
        return "Connected · CS2 fixtures"

    def _request(self, path: str, params: dict | None = None, allow_not_found: bool = False) -> Any:
        body = self._get(path, params, {"x-api-key": self._api_key}, allow_not_found)
        if body is None and allow_not_found:
            return None
        if not isinstance(body, dict) or body.get("success") is False or "data" not in body:
            self._blocked_until[self._quota_bucket(self.base_url)] = clock.monotonic() + 300
            raise ProviderError("cito returned an unsuccessful or unrecognized response")
        return body

    def _fixture(self, sport: str, row: dict) -> Fixture | None:
        if canonical_sport(sport) == "cs2":
            return _make_fixture(self.name, row.get("id"), sport, row.get("eventName"),
                                 row.get("team1Name"), row.get("team2Name"),
                                 row.get("team1Id"), row.get("team2Id"), row.get("startsAt"), self._status(row), self._best_of(row, True))
        a, b = _dict(row.get("team1")), _dict(row.get("team2"))
        teams = _dict(row.get("teams"))
        return _make_fixture(self.name, row.get("id"), sport,
                             row.get("event_name") or _dict(row.get("event")).get("name"),
                             teams.get("team1_name") or a.get("name") or row.get("team1_name"),
                             teams.get("team2_name") or b.get("name") or row.get("team2_name"),
                             teams.get("team1_id") or a.get("id") or row.get("team1_id"),
                             teams.get("team2_id") or b.get("id") or row.get("team2_id"),
                             row.get("starts_at"), self._status(row), self._best_of(row, False))

    def _cs2_match_rows(self, scheduled_date: date) -> list:
        # The generic CS2 /matches route can return an empty delayed feed despite
        # matching records on the dedicated schedule and results endpoints.
        today = datetime.now(timezone.utc).date()
        params = {"limit": 200}
        if scheduled_date == today:
            path = "/cs2/matches/today"
        elif scheduled_date < today:
            path = "/cs2/matches/past"
            params.update({"from": scheduled_date.isoformat(), "to": scheduled_date.isoformat()})
        else:
            path = "/cs2/matches/upcoming"
            params["limit"] = 100

        matches = []
        seen_ids = set()
        # Bound pagination to protect the free request allowance. The upcoming
        # endpoint is ordered by start time, so later days need not be downloaded.
        for page in range(1, 6):
            request_params = dict(params)
            if page > 1:
                request_params["page"] = page
            body = self._request(path, request_params)
            rows = body.get("data")
            if not isinstance(rows, list):
                raise ProviderError("cito returned an unrecognized fixture list")
            page_ids = {_str(_dict(row).get("id")) for row in rows}
            page_ids.discard("")
            if seen_ids.intersection(page_ids):
                break
            seen_ids.update(page_ids)
            meta = _dict(body.get("meta"))
            matches.extend(rows)
            total = _int(meta.get("total"))
            more = (meta.get("hasNext") is True or meta.get("has_more") is True or
                    meta.get("hasMore") is True or (total is not None and total > len(matches)))
            if not more and total is None and not any(meta.get(key) is False for key in ("hasNext", "has_more", "hasMore")):
                more = len(rows) >= params["limit"]
            if not more:
                return matches
            if path.endswith("/upcoming"):
                starts = [_timestamp(_dict(row).get("startsAt")) for row in matches]
                if all(starts) and starts == sorted(starts) and starts[-1][:10] > scheduled_date.isoformat():
                    return matches
            if not rows:
                break
        raise ProviderError("cito fixture list exceeded the safe search limit")

    def search_fixtures(self, sport: str, scheduled_date: date, query: str = "") -> list[Fixture]:
        slug = self._require_sport(sport)
        if slug not in {"cs2", "valorant"}:
            return self._adapter(slug).search(self, slug, scheduled_date, query)
        if slug == "cs2":
            fixtures = []
            for row in self._cs2_match_rows(scheduled_date):
                item = self._fixture(sport, _dict(row))
                if item is not None:
                    fixtures.append(item)
            return filter_fixtures(fixtures, scheduled_date, query)

        params = {"from": scheduled_date.isoformat(), "to": scheduled_date.isoformat(), "limit": 200}
        params["status"] = "all"
        params["include_games"] = "false"
        body = self._request(f"/{slug}/matches", params)
        data = body.get("data")
        rows = data
        if slug == "valorant" and isinstance(data, dict):
            rows = data.get("matches")
        if not isinstance(rows, list):
            raise ProviderError("cito returned an unrecognized fixture list")
        fixtures = []
        for row in rows:
            item = self._fixture(sport, _dict(row))
            if item is not None:
                fixtures.append(item)
        # Never choose a match from an incomplete feed: a second candidate may be
        # outside this page. The caller can search another provider/date.
        meta = _dict(body.get("meta"))
        if (meta.get("has_more") is True or meta.get("hasMore") is True or
                meta.get("hasNext") is True or
                (_int(meta.get("total")) or 0) > len(rows) or
                _dict(data).get("has_more") is True or
                len(rows) >= params["limit"]):
            raise ProviderError("cito fixture list exceeded the safe search limit")
        return filter_fixtures(fixtures, scheduled_date, query)

    @staticmethod
    def _status(row: dict) -> str:
        raw = _str(row.get("status")).casefold()
        if raw in {"completed", "finished"}:
            return "finished"
        if raw in {"upcoming", "scheduled", "pending"}:
            return "scheduled"
        if raw in {"live", "in_progress"}:
            return "live"
        if raw in {"cancelled", "canceled"}:
            return "cancelled"
        if raw == "postponed":
            return "postponed"
        return "unknown"

    @staticmethod
    def _valid_rounds(score: tuple[int, int] | None, cs2: bool) -> bool:
        return valid_final_round_score(score, "cs2" if cs2 else "valorant")

    @staticmethod
    def _best_of(row, cs2):
        if cs2:
            return _int(row.get("bestOf"))
        value = row.get("best_of")
        if isinstance(value, str) and re.fullmatch(r"bo[1357]", value, re.I):
            return int(value[-1])
        return _int(value)

    def _maps(self, fixture: Fixture, rows: list, series_score: tuple[int, int], live=False) -> dict[int, tuple[int, int]]:
        scores = {}
        invalid = set()
        cs2 = canonical_sport(fixture.sport) == "cs2"
        # Valorant REST has an ordered games list, often without map_number.
        # Require a full completed prefix whose count agrees with the series.
        completed_count = sum(series_score)
        ordered = False
        if not cs2 and completed_count > 0 and len(rows) >= completed_count:
            prefix = rows[:completed_count]
            remainder = rows[completed_count:]
            game_ids = [_str(_dict(row).get("game_id")) for row in prefix]
            map_names = [_str(_dict(row).get("map")).casefold() for row in prefix]
            all_ids = [_str(_dict(row).get("game_id")) for row in rows]
            all_ids = [game_id for game_id in all_ids if game_id]
            pending_remainder = not remainder
            if live and remainder:
                pending_remainder = True
                for raw in remainder:
                    extra = _dict(raw)
                    extra_status = _str(extra.get("status")).casefold()
                    extra_score = _score(extra.get("team1_score"), extra.get("team2_score"))
                    if extra_status in {"completed", "finished"} or (
                        self._valid_rounds(extra_score, False)
                        and extra_status not in {"live", "in_progress", "upcoming", "scheduled", "pending"}
                    ):
                        pending_remainder = False
                        break
            ordered = (
                all(game_ids) and len(set(game_ids)) == completed_count and
                all(map_names) and len(set(map_names)) == completed_count and
                len(set(all_ids)) == len(all_ids) and
                all(_dict(row).get("map_number") is None for row in rows) and
                pending_remainder
            )
        for index, raw in enumerate(rows, start=1):
            row = _dict(raw)
            if cs2:
                number = _int(row.get("mapNumber"))
                score = _score(row.get("team1Score"), row.get("team2Score"))
            else:
                number = _int(row.get("map_number"))
                if ordered:
                    if index > completed_count:
                        continue
                    number = index
                score = _score(row.get("team1_score"), row.get("team2_score"))
            if number is None or number < 1:
                continue
            status = _str(row.get("status")).casefold()
            result_status = _str(row.get("resultStatus") or row.get("result_status")).casefold()
            result_type = _str(row.get("resultType") or row.get("result_type")).casefold()
            if (_forfeit(row) or not self._valid_rounds(score, cs2) or
                    result_type in {"not_played", "unplayed"} or
                    (status not in {"completed", "finished"} and (cs2 or status)) or
                    (result_status and result_status not in {"completed", "finished"})):
                invalid.add(number)
                continue
            winner_id = _str(row.get("winnerTeamId") or row.get("winner_team_id"))
            winner_side = _str(row.get("winner_side"))
            if score[0] > score[1]:
                expected_winner, expected_side = fixture.team_a_id, "team1"
            else:
                expected_winner, expected_side = fixture.team_b_id, "team2"
            if ((live and cs2 and not winner_id) or
                    (winner_id and winner_id != expected_winner) or
                    (winner_side and winner_side != expected_side)):
                invalid.add(number)
                continue
            if number in scores and scores[number] != score:
                invalid.add(number)
            scores[number] = score
        for number in invalid:
            scores.pop(number, None)
        if ordered and len(scores) != completed_count:
            return {}
        return scores

    def _active_map(self, fixture, rows, series_score, best_of, completed_maps):
        """Keep the verified in-progress map separate from final map scores."""
        cs2 = canonical_sport(fixture.sport) == "cs2"
        if series_score is None and not cs2:
            return {}
        if series_score is not None and max(series_score) >= best_of // 2 + 1:
            return {}
        completed_count = sum(series_score) if series_score is not None else 0
        number = completed_count + 1
        if number > best_of:
            return {}
        rows = [_dict(row) for row in rows]
        number_key = "mapNumber" if cs2 else "map_number"
        status_live = {"live", "in_progress"}
        ordered = not cs2 and all(row.get(number_key) is None for row in rows)
        if ordered:
            # Valorant normally supplies game IDs in series order, without map
            # numbers or a status on an active game. Confirm the completed prefix
            # and ensure no later game has started before using that order.
            if len(rows) < number or set(completed_maps) != set(range(1, number)):
                return {}
            ids = [_str(row.get("game_id")) for row in rows]
            names = [_str(row.get("map")).casefold() for row in rows[:number]]
            if not all(ids) or len(set(ids)) != len(ids) or len(set(names)) != number:
                return {}
            if any(name in {"", "tbd", "tba", "unknown", "default"} for name in names):
                return {}
            for other in rows[number:]:
                other_score = _score(other.get("team1_score"), other.get("team2_score"))
                if (_str(other.get("status")).casefold() in status_live | {"completed", "finished"} or
                        (other_score is not None and sum(other_score) > 0)):
                    return {}
            candidate = rows[number - 1]
        else:
            candidates = [row for row in rows if _int(row.get(number_key)) == number]
            if len(candidates) != 1:
                return {}
            candidate = candidates[0]
            if any(row is not candidate and _str(row.get("status")).casefold() in status_live for row in rows):
                return {}
            if series_score is None and any(_str(row.get("status")).casefold() in {"completed", "finished"} for row in rows):
                return {}
            if not cs2:
                for other in rows:
                    other_number = _int(other.get(number_key))
                    other_score = _score(other.get("team1_score"), other.get("team2_score"))
                    if other is not candidate and (other_number is None or other_number > number) and other_score and sum(other_score) > 0:
                        return {}

        status = _str(candidate.get("status")).casefold()
        result_status = _str(candidate.get("resultStatus") or candidate.get("result_status")).casefold()
        result_type = _str(candidate.get("resultType") or candidate.get("result_type")).casefold()
        match_id = _str(candidate.get("matchId") or candidate.get("match_id"))
        if (_forfeit(candidate) or (match_id and match_id != fixture.fixture_id) or
                (status not in status_live and (cs2 or status)) or
                (result_status and result_status not in status_live) or
                (result_type and result_type != "played") or
                candidate.get("winnerTeamId") or candidate.get("winner_team_id") or candidate.get("winner_side")):
            return {}
        if cs2:
            score = _score(candidate.get("team1Score"), candidate.get("team2Score"))
        else:
            score = _score(candidate.get("team1_score"), candidate.get("team2_score"))
        if score is None or sum(score) == 0 or live_round_bounds(score, canonical_sport(fixture.sport)) is None:
            return {}
        return {number: score}

    @staticmethod
    def _adapter(slug):
        if slug in {"tennis", "mma"}:
            if __package__:
                from . import cito_individual
            else:
                import cito_individual
            return cito_individual
        if __package__:
            from . import cito_series
        else:
            import cito_series
        return cito_series

    def fetch_result(self, fixture: Fixture, *, periods=None, markets=None) -> FixtureResult:
        slug = self._require_sport(fixture.sport)
        if fixture.provider != self.name:
            return FixtureResult(fixture, "unknown")
        if slug not in {"cs2", "valorant"}:
            return self._adapter(slug).fetch(self, fixture)
        path = f"/{slug}/matches/{quote(fixture.fixture_id, safe='')}"
        body = self._request(path, allow_not_found=True)
        if body is None:
            return FixtureResult(fixture, "unknown")
        data = _dict(body.get("data"))
        if data.get("data_available") is False:
            return FixtureResult(fixture, "unknown")
        row = data
        if slug == "valorant" and "match" in data:
            row = _dict(data.get("match"))
        actual = self._fixture(fixture.sport, row)
        if not _matches_identity(fixture, actual) or _forfeit(row):
            return FixtureResult(fixture, "unknown")
        if not _same_schedule(fixture, actual):
            return FixtureResult(fixture, "rescheduled")
        status = self._status(row)
        if status not in {"live", "finished"}:
            return FixtureResult(fixture, status)
        if slug == "cs2":
            score = _score(row.get("team1Score"), row.get("team2Score"))
        else:
            if "score" in row:
                details = _dict(row.get("score"))
                score = _score(details.get("team1"), details.get("team2"))
            else:
                score = _score(row.get("team1_score"), row.get("team2_score"))
        winner_id = _str(row.get("winnerTeamId") or row.get("winner_team_id"))
        winner_side = _str(row.get("winner_side"))
        best_of = self._best_of(row, slug == "cs2")
        if status == "live":
            # A first map may be live before the series score is populated.
            if (best_of not in SERIES_FORMATS or
                    (score is not None and (sum(score) > best_of or max(score) > best_of // 2 + 1))):
                return FixtureResult(fixture, "live", best_of=actual.best_of)
            if slug == "cs2" and score is None and any(
                    raw is not None and _int(raw) != 0 for raw in (row.get("team1Score"), row.get("team2Score"))):
                return FixtureResult(fixture, "live", best_of=actual.best_of)
        else:
            if score is None or score[0] == score[1] or not (winner_id or winner_side):
                return FixtureResult(fixture, "unknown")
            if best_of not in SERIES_FORMATS or max(score) != best_of // 2 + 1:
                return FixtureResult(fixture, "unknown")
            if score[0] > score[1]:
                expected_winner, expected_side = fixture.team_a_id, "team1"
            else:
                expected_winner, expected_side = fixture.team_b_id, "team2"
            if ((winner_id and winner_id != expected_winner) or
                    (winner_side and winner_side != expected_side)):
                return FixtureResult(fixture, "unknown")
        rows = _list(row.get("maps") or row.get("games"))
        if slug == "valorant" and not rows:
            try:
                games = self._request(path + "/games", allow_not_found=True)
                if games is not None:
                    game_data = games.get("data")
                    if isinstance(game_data, dict):
                        if (_str(game_data.get("match_id")) == fixture.fixture_id and
                                game_data.get("data_available") is not False):
                            rows = _list(game_data.get("games"))
                    else:
                        rows = _list(game_data)
            except ProviderError:
                # The verified series result is still usable. No map settlement.
                rows = []
        maps = {}
        completed_maps_score = None
        if score is not None:
            maps = self._maps(fixture, rows, score, live=status == "live")
            wins_a = sum(a > b for a, b in maps.values())
            wins_b = sum(b > a for a, b in maps.values())
            if wins_a > score[0] or wins_b > score[1] or any(n > sum(score) for n in maps):
                maps = {}
            if sum(score) > 0 and (wins_a, wins_b) == score and set(maps) == set(range(1, sum(score) + 1)):
                completed_maps_score = score
        active = self._active_map(fixture, rows, score, best_of, maps) if status == "live" else {}
        result = FixtureResult(fixture, status, score if status == "finished" else None, maps,
                               best_of=best_of, completed_maps_score=completed_maps_score, live_map_scores=active)
        if periods:
            if __package__:
                from .cito_rounds import enrich
            else:
                from cito_rounds import enrich
            try:
                return enrich(self, result, rows, periods=periods, markets=markets)
            except ProviderError:
                pass  # An optional breakdown must not hide verified match and map scores.
        return result


class ApiSportsProvider(_Provider):
    """API-Sports football, ice hockey and basketball (including NBA leagues)."""
    name = "api_sports"
    sports = {"football": "https://v3.football.api-sports.io",
              "hockey": "https://v1.hockey.api-sports.io",
              "basketball": "https://v1.basketball.api-sports.io"}
    quota = 100
    quota_window = 24 * 3600
    quota_per_base_url = True
    remaining_header = "x-ratelimit-requests-remaining"

    def test_connection(self):
        today = datetime.now(timezone.utc).date()
        self._request("football", {"date": today.isoformat(), "timezone": "UTC"}, probe=True)
        return "Connected · Football fixtures"

    def _request(self, sport: str, params: dict, path="/games", *, probe=False) -> list:
        base_url = self._require_sport(sport)
        if canonical_sport(sport) == "football":
            path = "/fixtures"
        body = self._get(path, params, {"x-apisports-key": self._api_key}, base_url=base_url)
        if not isinstance(body, dict) or body.get("errors") or not isinstance(body.get("response"), list):
            self._blocked_until[self._quota_bucket(base_url)] = clock.monotonic() + 300
            status = "Request declined. Check your key or quota."
            errors = _dict(_dict(body).get("errors"))
            if errors.keys() & {"token", "key"}:
                status = "Key rejected. Check your API key."
            elif errors.keys() & {"rateLimit", "requests", "limit"}:
                status = "Rate limit or quota reached. Try later."
            raise ProviderError("api_sports returned an unsuccessful response; check API key or quota",
                                status=status)
        paging = _dict(body.get("paging"))
        if not probe and (_int(paging.get("total")) or 1) > 1:
            raise ProviderError("api_sports fixture list exceeded the safe search limit")
        return body["response"]

    def _fixture(self, sport: str, row: dict) -> Fixture | None:
        match = row
        if canonical_sport(sport) == "football":
            match = _dict(row.get("fixture"))
        teams = _dict(row.get("teams"))
        a, b = _dict(teams.get("home")), _dict(teams.get("away"))
        return _make_fixture(self.name, match.get("id"), sport, _dict(row.get("league")).get("name"),
                             a.get("name"), b.get("name"), a.get("id"), b.get("id"), match.get("date"),
                             self._status(row, canonical_sport(sport)))

    def search_fixtures(self, sport: str, scheduled_date: date, query: str = "") -> list[Fixture]:
        rows = self._request(sport, {"date": scheduled_date.isoformat(), "timezone": "UTC"})
        fixtures = []
        for row in rows:
            item = self._fixture(sport, _dict(row))
            if item is not None:
                fixtures.append(item)
        return filter_fixtures(fixtures, scheduled_date, query)

    @staticmethod
    def _status(row: dict, sport: str) -> str:
        match = row
        if sport == "football":
            match = _dict(row.get("fixture"))
        if _forfeit(match):
            return "unknown"
        raw = _str(_dict(match.get("status")).get("short")).upper()
        finished = {
            "football": {"FT", "AET", "PEN"},
            "hockey": {"FT", "AOT", "AP"},
            "basketball": {"FT", "AOT"},
        }
        if raw in finished.get(sport, set()):
            return "finished"
        if raw in {"NS", "TBD"}:
            return "scheduled"
        if raw in {"PST", "POST"}:
            return "postponed"
        if raw in {"CANC", "CAN"}:
            return "cancelled"
        if raw in {"1H", "HT", "2H", "ET", "BT", "P", "LIVE", "SUSP", "INT", "P1", "P2",
                   "P3", "OT", "PT", "Q1", "Q2", "Q3", "Q4"}:
            return "live"
        return "unknown"

    @staticmethod
    def _hockey_regulation(row: dict) -> tuple[int, int] | None:
        periods = _dict(row.get("periods"))
        scores = []
        for key in ("first", "second", "third"):
            value = periods.get(key)
            if not isinstance(value, str) or not re.fullmatch(r"\d+\s*-\s*\d+", value):
                return None
            a, b = value.split("-")
            score = _score(a.strip(), b.strip())
            if score is None:
                return None
            scores.append(score)
        return sum(a for a, b in scores), sum(b for a, b in scores)

    @staticmethod
    def _basketball_regulation(home: dict, away: dict) -> tuple[int, int] | None:
        scores = []
        for key in ("quarter_1", "quarter_2", "quarter_3", "quarter_4"):
            value = _score(home.get(key), away.get(key))
            if value is None:
                return None
            scores.append(value)
        return sum(a for a, b in scores), sum(b for a, b in scores)

    def _player_stats(self, fixture):
        rows = self._request("basketball", {"id": fixture.fixture_id}, "/games/statistics/players")
        players = {}
        seen_ids = set()
        for raw in rows:
            row = _dict(raw)
            if (_str(_dict(row.get("game")).get("id")) != fixture.fixture_id or
                    _str(_dict(row.get("team")).get("id")) not in (fixture.team_a_id, fixture.team_b_id)):
                return {}
            player = _dict(row.get("player"))
            name = " ".join(_str(player.get("name")).casefold().split())
            pid = _str(player.get("id"))
            if not name or not pid or pid in seen_ids:
                return {}
            seen_ids.add(pid)
            minutes = _str(row.get("minutes"))
            if name in players or not re.fullmatch(r"\d+:[0-5]\d", minutes) or not any(int(n) for n in minutes.split(":")):
                players[name] = {}
                continue
            stats = {key: _int(row.get(key)) for key in ("points", "assists", "steals", "blocks")}
            stats["rebounds"] = _int(_dict(row.get("rebounds")).get("total"))
            stats["threes"] = _int(_dict(row.get("threepoint_goals")).get("total"))
            pra = [stats[key] for key in ("points", "rebounds", "assists")]
            if None not in pra:
                stats["pra"] = sum(pra)
            players[name] = stats
        return players

    def fetch_result(self, fixture: Fixture, *, player_stats=False) -> FixtureResult:
        if fixture.provider != self.name:
            return FixtureResult(fixture, "unknown")
        sport = canonical_sport(fixture.sport)
        rows = self._request(fixture.sport, {"id": fixture.fixture_id})
        if len(rows) != 1:
            return FixtureResult(fixture, "unknown")
        row = _dict(rows[0])
        actual = self._fixture(fixture.sport, row)
        if not _matches_identity(fixture, actual) or _forfeit(row):
            return FixtureResult(fixture, "unknown")
        if not _same_schedule(fixture, actual):
            return FixtureResult(fixture, "rescheduled")
        status = self._status(row, sport)
        if status != "finished":
            return FixtureResult(fixture, status)
        if sport == "football":
            regulation = _home_away(_dict(row.get("score")).get("fulltime"))
            # Extra-time and penalty shootout scores are not 90-minute results.
            score = None
            raw_status = _str(_dict(_dict(row.get("fixture")).get("status")).get("short")).upper()
            if raw_status == "FT":
                score = _home_away(row.get("goals"))
                if regulation is not None and score != regulation:
                    return FixtureResult(fixture, "unknown")
                if regulation is None:
                    regulation = score
            if regulation is None:
                return FixtureResult(fixture, "unknown")
            periods = {}
            half = _home_away(_dict(row.get("score")).get("halftime"))
            if half and all(a <= b for a, b in zip(half, regulation)):
                periods = {1: half, 2: tuple(b-a for a, b in zip(half, regulation))}
            return FixtureResult(fixture, status, score, regulation_score=regulation, period_scores=periods)
        if sport == "hockey":
            score = _home_away(row.get("scores"))
            regulation = self._hockey_regulation(row)
        else:
            scores = _dict(row.get("scores"))
            home, away = _dict(scores.get("home")), _dict(scores.get("away"))
            score = _score(home.get("total"), away.get("total"))
            regulation = self._basketball_regulation(home, away)
        if score is None:
            return FixtureResult(fixture, "unknown")
        if regulation is not None and (regulation[0] > score[0] or regulation[1] > score[1]):
            return FixtureResult(fixture, "unknown")
        raw_status = _str(_dict(row.get("status")).get("short")).upper()
        if raw_status == "FT":
            if regulation is not None and regulation != score:
                return FixtureResult(fixture, "unknown")
            regulation = score
        elif regulation is not None and regulation[0] != regulation[1]:
            return FixtureResult(fixture, "unknown")
        periods = {}
        if sport == "hockey" and self._hockey_regulation(row) is not None:
            for n, label in enumerate(("first", "second", "third"), 1):
                periods[n] = tuple(int(v) for v in row["periods"][label].split("-"))
        if sport == "basketball" and self._basketball_regulation(home, away) is not None:
            periods = {i: _score(home[f"quarter_{i}"], away[f"quarter_{i}"]) for i in range(1, 5)}
        players = {}
        if sport == "basketball" and player_stats:
            try:
                players = self._player_stats(fixture)
            except ProviderError:
                pass
        return FixtureResult(fixture, status, score, regulation_score=regulation,
                             period_scores=periods, player_stats=players)


class OddsPapiProvider(_Provider):
    """OddsPapi v4 match results. Only documented score periods are accepted."""
    name = "oddspapi"
    base_url = "https://api.oddspapi.io/v4"
    # Score-period semantics are documented for these sports. Additional sport
    # IDs alone do not establish which score represents the settled market.
    sports = {"football": 10, "dota2": 16, "cs2": 17, "lol": 18, "r6s": 58}
    quota = 250
    endpoint_intervals = {"/fixtures": 2.0, "/fixture": 0.5, "/scores": 1.0}

    def test_connection(self):
        # A 404 can mean no fixtures. Do not report a successful key check in that case.
        rows = self._fixture_rows("cs2", datetime.now(timezone.utc).date())
        if rows is None:
            return "No fixtures returned. Key unverified."
        return "Connected · CS2 fixtures"

    def _request(self, path: str, params: dict, allow_not_found: bool = False) -> Any:
        params = dict(params)
        params["apiKey"] = self._api_key
        return self._get(path, params, allow_not_found=allow_not_found)

    def _fixture(self, sport: str, row: dict) -> Fixture | None:
        expected_sport = self._require_sport(sport)
        if _int(row.get("sportId")) != expected_sport:
            return None
        return _make_fixture(self.name, row.get("fixtureId"), sport, row.get("tournamentName"),
                             row.get("participant1Name"), row.get("participant2Name"),
                             row.get("participant1Id"), row.get("participant2Id"), row.get("startTime"), self._status(row))

    @staticmethod
    def _status(row: dict) -> str:
        return {0: "scheduled", 1: "live", 2: "finished", 3: "cancelled"}.get(_int(row.get("statusId")), "unknown")

    def _fixture_rows(self, sport: str, scheduled_date: date) -> list | None:
        sport_id = self._require_sport(sport)
        start = datetime.combine(scheduled_date, time.min, tzinfo=timezone.utc)
        end = start + timedelta(days=1)
        rows = self._request("/fixtures", {"sportId": sport_id, "from": start.isoformat(),
                                          "to": end.isoformat()}, allow_not_found=True)
        if rows is not None and not isinstance(rows, list):
            raise ProviderError("oddspapi returned an unrecognized fixture list")
        return rows

    def search_fixtures(self, sport: str, scheduled_date: date, query: str = "") -> list[Fixture]:
        rows = self._fixture_rows(sport, scheduled_date)
        fixtures = []
        for row in rows or []:
            item = self._fixture(sport, _dict(row))
            if item is not None:
                fixtures.append(item)
        return filter_fixtures(fixtures, scheduled_date, query)

    @staticmethod
    def _period_score(period: Any) -> tuple[int, int] | None:
        period = _dict(period)
        return _score(period.get("participant1Score"), period.get("participant2Score"))

    def fetch_result(self, fixture: Fixture) -> FixtureResult:
        if fixture.provider != self.name:
            return FixtureResult(fixture, "unknown")
        self._require_sport(fixture.sport)
        row = _dict(self._request("/fixture", {"fixtureId": fixture.fixture_id}, allow_not_found=True))
        actual = self._fixture(fixture.sport, row)
        if not _matches_identity(fixture, actual) or _forfeit(row):
            return FixtureResult(fixture, "unknown")
        if not _same_schedule(fixture, actual):
            return FixtureResult(fixture, "rescheduled")
        status = self._status(row)
        if status != "finished":
            return FixtureResult(fixture, status)
        if _str(row.get("statusName")).casefold() not in {"", "finished", "ended"}:
            return FixtureResult(fixture, "unknown")
        body = _dict(self._request("/scores", {"fixtureId": fixture.fixture_id}, allow_not_found=True))
        if _str(body.get("fixtureId")) != fixture.fixture_id or _forfeit(body):
            return FixtureResult(fixture, "unknown")
        for key, expected in (("participant1Id", fixture.team_a_id), ("participant2Id", fixture.team_b_id)):
            if key in body and _str(body[key]) != expected:
                return FixtureResult(fixture, "unknown")
        periods = _dict(_dict(body.get("scores")).get("periods"))
        score = self._period_score(periods.get("result"))
        sport = canonical_sport(fixture.sport)
        regulation = None
        if sport == "football":
            regulation = self._period_score(periods.get("fulltime"))
            if regulation is None:
                return FixtureResult(fixture, "unknown")
            return FixtureResult(fixture, status, regulation_score=regulation)
        if score is None or max(score) > 3 or not 1 <= sum(score) <= 5:
            return FixtureResult(fixture, "unknown")
        maps = {}
        if sport in {"dota2", "lol"}:
            for i in range(1, 6):
                value = self._period_score(periods.get(f"p{i}"))
                if value in {(1, 0), (0, 1)} and i <= sum(score):
                    maps[i] = value
            if (sum(a for a, b in maps.values()) > score[0] or
                    sum(b for a, b in maps.values()) > score[1]):
                maps = {}
        if sport == "r6s":
            # Require all played map results to independently confirm the series.
            # Do not assume a BO3, or treat a round score as a map count.
            for i in range(1, 6):
                period = self._period_score(periods.get(f"p{i}"))
                if i > sum(score):
                    if period not in (None, (0, 0)):
                        return FixtureResult(fixture, "unknown")
                    continue
                if period not in ((1, 0), (0, 1)):
                    return FixtureResult(fixture, "unknown")
                maps[i] = period
            if tuple(map(sum, zip(*maps.values()))) != score:
                return FixtureResult(fixture, "unknown")
            return FixtureResult(fixture, status, score, maps, completed_maps_score=score)
        return FixtureResult(fixture, status, score, maps, regulation)


def build_providers(keys: dict[str, str]) -> dict[str, _Provider]:
    """Create only explicitly configured providers; no API call is made here."""
    providers = {}
    for cls in (CitoProvider, ApiSportsProvider, OddsPapiProvider):
        key = _str(keys.get(cls.name))
        if key:
            providers[cls.name] = cls(key)
    return providers
