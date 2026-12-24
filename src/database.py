"""Firestore storage with serialized access, bounded requests, and batched writes."""
from __future__ import annotations

from datetime import datetime, timezone
from functools import wraps
import math
import threading
import time
from uuid import uuid4
import requests

try:
    from src.firebase_manager import FirebaseAuthManager
    from src.bet_validation import (
        LINK_FIELDS, OPTIONAL_FIXTURE_FIELDS, SETTLEMENT_FIELDS,
        TRACKING_FIELDS, calculate_profit, finite_number, normalize_bet,
        normalize_result, normalize_tracking_metadata,
    )
    from src.paths import client_secrets_path
    from src.result_identity import metadata_describes_bet
except ModuleNotFoundError:
    from firebase_manager import FirebaseAuthManager
    from bet_validation import (
        LINK_FIELDS, OPTIONAL_FIXTURE_FIELDS, SETTLEMENT_FIELDS,
        TRACKING_FIELDS, calculate_profit, finite_number, normalize_bet,
        normalize_result, normalize_tracking_metadata,
    )
    from paths import client_secrets_path
    from result_identity import metadata_describes_bet


def _serialized(method):
    @wraps(method)
    def call(self, *args, **kwargs):
        with self._lock:
            return method(self, *args, **kwargs)
    return call


class BulkWriteError(RuntimeError):
    """A bulk operation failed after some batches were confirmed."""
    def __init__(self, message, completed):
        super().__init__(message)
        self.completed = completed


class SettlementConflict(RuntimeError):
    """The bet changed or disappeared; a fresh review is required."""


_BET_FIELDS = frozenset({
    "sport", "tournament", "matchup", "bet", "live_status", "provider", "odds",
    "bet_amount", "result", "profit",
})


def expected_bet_fields(row, metadata=None):
    """Capture the editable fields and optional tracking fields of a displayed bet."""
    expected = dict(zip(
        ("sport", "tournament", "matchup", "bet", "live_status", "odds", "bet_amount", "result", "profit"),
        row[1:10],
    ))
    expected["provider"] = row[11]
    if metadata is not None:
        expected.update({key: metadata[key] for key in TRACKING_FIELDS if key in metadata})
    return expected


class DatabaseManager:
    BATCH_SIZE = 100
    REQUEST_TIMEOUT = (5, 20)

    def __init__(self, auth=None, session=None):
        # Construction is offline; authentication happens in a worker.
        self._auth = auth
        self._session = session or requests.Session()
        self._lock = threading.RLock()
        self._cached_docs = None
        self._cache_timestamp = 0.0
        self._cache_ttl = 14400

    @property
    def auth(self):
        if self._auth is None:
            auth = FirebaseAuthManager(str(client_secrets_path()), session=self._session)
            auth.login()
            self._auth = auth  # A failed login remains retryable.
        return self._auth

    def _request_with_backoff(self, method, url, **kwargs):
        kwargs.setdefault("timeout", self.REQUEST_TIMEOUT)
        for attempt in range(5):
            response = self._session.request(method, url, headers=self.auth.auth_headers, **kwargs)
            if response.status_code not in (429, 503) or attempt == 4:
                response.raise_for_status()
                return response
            response.close()
            time.sleep(2 ** attempt + 0.5)

    @staticmethod
    def _to_firestore_fields(data):
        fields = {}
        for key, value in data.items():
            if isinstance(value, str):
                fields[key] = {"stringValue": value}
            elif isinstance(value, bool):
                fields[key] = {"booleanValue": value}
            elif isinstance(value, int):
                fields[key] = {"integerValue": str(value)}
            elif isinstance(value, float):
                if not math.isfinite(value):
                    raise ValueError(f"{key} must be finite.")
                fields[key] = {"doubleValue": value}
            elif value is None:
                fields[key] = {"nullValue": None}
            else: raise ValueError(f"Unsupported value for {key}.")
        return {"fields": fields}

    @staticmethod
    def _from_firestore_fields(doc_name, fields):
        result = {"id": doc_name.rsplit("/", 1)[-1]}
        converters = {"stringValue": str, "doubleValue": float, "integerValue": int, "booleanValue": bool}
        for key, value in fields.items():
            if "nullValue" in value:
                result[key] = None
            else:
                for kind, convert in converters.items():
                    if kind in value:
                        result[key] = convert(value[kind])
                        break
        return result

    def _document_name(self, bet_id):
        return self.auth.get_bets_url(bet_id).split("/v1/", 1)[1]

    def _commit(self, writes):
        return self._request_with_backoff("POST", self.auth.db_url + ":commit", json={"writes": writes})

    def _read_versioned_bet(self, bet_id):
        """A fresh single-document read is required before a conditional update."""
        try:
            data = self._request_with_backoff("GET", self.auth.get_bets_url(bet_id)).json()
        except requests.HTTPError as exc:
            if exc.response is not None and exc.response.status_code == 404:
                self._cache_timestamp = float("-inf")
                raise SettlementConflict("The bet no longer exists. Refresh the list.") from exc
            raise
        version = data.get("updateTime")
        if not isinstance(version, str) or not version.strip() or "name" not in data:
            raise RuntimeError("Firestore did not return a usable document version. Try refreshing first.")
        return self._from_firestore_fields(data["name"], data.get("fields", {})), version

    def _request_bet_mutation(self, method, bet_id, version=None, **kwargs):
        try:
            self._request_with_backoff(method, self.auth.get_bets_url(bet_id), **kwargs)
        except requests.HTTPError as exc:
            self._cache_timestamp = float("-inf")
            if version is not None and exc.response is not None:
                status_code = exc.response.status_code
                status_name = None
                try:
                    status_name = exc.response.json().get("error", {}).get("status")
                except (ValueError, AttributeError):
                    pass
                if status_code in (404, 409, 412) or status_name in ("FAILED_PRECONDITION", "ABORTED", "NOT_FOUND"):
                    raise SettlementConflict("The bet changed while being reviewed. Refresh and review it again.") from exc
            raise
        except requests.RequestException:
            # A network failure can occur after the update was applied.
            self._cache_timestamp = float("-inf")
            raise

    def _write_bet_fields(self, bet_id, fields, version=None, latest=None):
        params = [("updateMask.fieldPaths", key) for key in fields]
        if version is not None:
            # A document changed after its fresh read cannot be updated here.
            params.append(("currentDocument.updateTime", version))
        else:
            # Preserve the prior safeguard for ordinary manual edits.
            params.append(("currentDocument.exists", "true"))
        self._request_bet_mutation("PATCH", bet_id, version, params=params, json=self._to_firestore_fields(fields))
        if self._cached_docs is not None:
            for doc in self._cached_docs:
                if doc["id"] == bet_id:
                    if latest is not None:
                        doc.clear()
                        doc.update(latest)
                    doc.update(fields)
                    break
            else:
                # Another client created this document since the list was fetched.
                self._cache_timestamp = float("-inf")

    def _check_expected_fields(self, latest, expected_fields, keys):
        actual = expected_bet_fields(self._row(latest), latest)
        if any(expected_fields.get(key) != actual.get(key) for key in keys):
            self._cache_timestamp = float("-inf")
            raise SettlementConflict("The bet or fixture changed. Refresh and review it again.")

    def _read_expected_bet(self, bet_id, expected_fields):
        if _BET_FIELDS - expected_fields.keys():
            raise ValueError("The edit is missing bet details. Refresh the list and try again.")
        latest, version = self._read_versioned_bet(bet_id)
        self._check_expected_fields(latest, expected_fields, _BET_FIELDS | TRACKING_FIELDS)
        return latest, version

    @_serialized
    def insert_bet(self, **data):
        data = normalize_bet(data)
        data["date_created"] = datetime.now(timezone.utc).isoformat()
        bet_id = uuid4().hex
        payload = {"name": self._document_name(bet_id), **self._to_firestore_fields(data)}
        self._commit([{"update": payload, "currentDocument": {"exists": False}}])
        if self._cached_docs is not None:
            self._cached_docs.append({"id": bet_id, **data})
        return bet_id

    @_serialized
    def update_bet_fields(self, bet_id, fields, expected_fields=None):
        """Update a bet, optionally guarding every editable field of a displayed snapshot."""
        if not fields:
            return
        fields = dict(fields)
        allowed = _BET_FIELDS | TRACKING_FIELDS
        if set(fields) - allowed:
            raise ValueError("Unknown bet field.")
        for key, minimum in (("odds", 1), ("bet_amount", 0), ("profit", None)):
            if key in fields:
                fields[key] = finite_number(fields[key], key.replace("_", " ").capitalize(), minimum)
        if "result" in fields:
            fields["result"] = normalize_result(fields["result"])
        if "live_status" in fields and fields["live_status"] not in ("LIVE", "NOT LIVE"):
            raise ValueError("Live status must be LIVE or NOT LIVE.")
        for key in ("sport", "tournament", "matchup", "bet", "provider"):
            if key in fields and not str(fields[key] or "").strip():
                raise ValueError(f"{key.capitalize()} is required.")
        version = None
        latest = None
        if expected_fields is not None:
            latest, version = self._read_expected_bet(bet_id, expected_fields)
        elif set(fields) & LINK_FIELDS:
            latest, version = self._read_versioned_bet(bet_id)
        if set(fields) & LINK_FIELDS:
            normalized = normalize_tracking_metadata({**latest, **fields})
            for key in fields.keys() & TRACKING_FIELDS:
                fields[key] = normalized[key]
        elif set(fields) & SETTLEMENT_FIELDS:
            # Changing manual settlement annotations need not validate a stale link.
            fields.update(normalize_tracking_metadata(fields))
        if fields.get("result") in ("", "Void"):
            fields["profit"] = 0.0
        self._write_bet_fields(bet_id, fields, version, latest)

    @_serialized
    def settle_tracked_bet(self, bet_id, expected_fields: dict, result: str, note: str = "") -> bool:
        """Accept a reviewed proposal if its bet and fixture are still unchanged.

        The review supplies the displayed bet fields and optional tracking
        metadata. Firestore updateTime then guards the read/write race.
        A duplicate or conflicting review never changes an existing settlement.
        """
        result = normalize_result(result)
        if not result:
            raise ValueError("A reviewed settlement must be Win, Lose or Void.")
        required_review = _BET_FIELDS | (LINK_FIELDS - OPTIONAL_FIXTURE_FIELDS)
        if required_review - expected_fields.keys():
            raise ValueError("Review is missing bet or fixture details. Refresh and review the result again.")
        latest, version = self._read_versioned_bet(bet_id)
        if normalize_result(latest.get("result")):
            self._cache_timestamp = float("-inf")
            raise SettlementConflict("The bet has already been settled. Refresh the list.")
        self._check_expected_fields(latest, expected_fields, _BET_FIELDS | TRACKING_FIELDS)
        metadata = normalize_tracking_metadata(latest)
        if not metadata.get("fixture_id") or not metadata.get("market_type"):
            raise ValueError("The bet needs a linked fixture and a supported market.")
        if not metadata_describes_bet(self._row(latest), metadata):
            raise ValueError("The saved bet description no longer agrees with its linked fixture and selection.")
        amount = finite_number(latest.get("bet_amount"), "Bet amount", 0)
        if amount <= 0:
            raise ValueError("Enter a positive bet amount before accepting an API settlement.")
        fields = {
            "result": result,
            "profit": calculate_profit(latest.get("odds"), amount, result),
            "settlement_source": "api_reviewed",
            "settlement_note": str(note).strip(),
            "settled_at": datetime.now(timezone.utc).isoformat(),
        }
        self._write_bet_fields(bet_id, fields, version, latest)
        return True

    @_serialized
    def _fetch_docs_as_dicts(self, force_refresh=False):
        if self._cached_docs is not None and not force_refresh and time.monotonic() - self._cache_timestamp <= self._cache_ttl:
            return [dict(doc) for doc in self._cached_docs]
        documents = []
        params = {"pageSize": 1000}
        while True:
            data = self._request_with_backoff("GET", self.auth.get_bets_url(), params=params).json()
            documents.extend(self._from_firestore_fields(doc["name"], doc.get("fields", {})) for doc in data.get("documents", []))
            page_token = data.get("nextPageToken")
            if not page_token:
                break
            params["pageToken"] = page_token
        # Publish only after every page succeeds.
        self._cached_docs = documents
        self._cache_timestamp = time.monotonic()
        return [dict(doc) for doc in documents]

    @staticmethod
    def _row(doc):
        return (doc["id"], doc.get("sport", ""), doc.get("tournament", ""), doc.get("matchup", ""),
                doc.get("bet", ""), doc.get("live_status", ""), doc.get("odds", 0.0), doc.get("bet_amount"),
                doc.get("result", ""), doc.get("profit"), doc.get("date_created", ""), doc.get("provider", ""))

    def fetch_all_bets(self, force_refresh=False):
        docs = self._fetch_docs_as_dicts(force_refresh)
        return [self._row(doc) for doc in sorted(docs, key=lambda doc: str(doc.get("date_created") or ""))]

    @staticmethod
    def _tracking_metadata(docs):
        records = {}
        for doc in docs:
            metadata = {key: doc[key] for key in TRACKING_FIELDS if key in doc}
            if metadata:
                records[doc["id"]] = metadata
        return records

    def fetch_tracking_metadata(self, force_refresh=False):
        """Return optional metadata separately, leaving existing 12-tuples intact."""
        return self._tracking_metadata(self._fetch_docs_as_dicts(force_refresh))

    def fetch_bet_snapshot_records(self, force_refresh=False):
        """Project rows and tracking metadata from the same document snapshot."""
        docs = self._fetch_docs_as_dicts(force_refresh)
        rows = [self._row(doc) for doc in sorted(docs, key=lambda doc: str(doc.get("date_created") or ""))]
        return rows, self._tracking_metadata(docs)

    @_serialized
    def import_bets(self, records, progress=None):
        """Create import IDs once; skip earlier batches and preserve manual edits on retry."""
        prepared = [(bet_id, normalize_bet(data)) for bet_id, data in records]
        existing = {doc["id"] for doc in self._fetch_docs_as_dicts(force_refresh=True)}
        completed = []
        for start in range(0, len(prepared), self.BATCH_SIZE):
            batch = prepared[start:start + self.BATCH_SIZE]
            try:
                for attempt in range(2):
                    pending = [(key, data) for key, data in batch if key not in existing]
                    if not pending:
                        break
                    timestamp = datetime.now(timezone.utc).isoformat()
                    docs = [(key, {**data, "date_created": timestamp}) for key, data in pending]
                    writes = [{"update": {"name": self._document_name(key), **self._to_firestore_fields(data)},
                               "currentDocument": {"exists": False}} for key, data in docs]
                    try:
                        self._commit(writes)
                    except requests.RequestException:
                        if attempt:
                            raise
                        # Resolve both conflicts and lost acknowledgements before retrying.
                        existing = {doc["id"] for doc in self._fetch_docs_as_dicts(force_refresh=True)}
                        continue
                    self._cached_docs.extend({"id": key, **data} for key, data in docs)
                    existing.update(key for key, _ in docs)
                    break
            except Exception as exc:
                raise BulkWriteError(f"Import stopped after {len(completed)} confirmed rows: {exc}", completed) from exc
            completed.extend(batch)
            if progress:
                progress(len(completed), len(prepared))
        return completed

    @_serialized
    def delete_bet(self, bet_id, expected_fields=None):
        if expected_fields is None:
            self._request_bet_mutation("DELETE", bet_id)
        else:
            _, version = self._read_expected_bet(bet_id, expected_fields)
            self._request_bet_mutation("DELETE", bet_id, version, params={"currentDocument.updateTime": version})
        if self._cached_docs is not None:
            self._cached_docs = [doc for doc in self._cached_docs if doc["id"] != bet_id]

    @_serialized
    def delete_all_bets(self, expected=None):
        docs = self._fetch_docs_as_dicts(force_refresh=True)
        if expected is not None:
            rows, metadata = expected
            current = {doc["id"]: self._row(doc) for doc in docs}
            if current != {row[0]: row for row in rows} or metadata != self._tracking_metadata(docs):
                raise SettlementConflict("Bets changed since the last refresh. Review the updated count and try again.")
        completed = 0
        try:
            for start in range(0, len(docs), self.BATCH_SIZE):
                batch = docs[start:start + self.BATCH_SIZE]
                self._commit([{"delete": self._document_name(doc["id"])} for doc in batch])
                deleted = {doc["id"] for doc in batch}
                self._cached_docs = [doc for doc in self._cached_docs if doc["id"] not in deleted]
                completed += len(batch)
        except Exception as exc:
            self._cache_timestamp = 0.0
            raise BulkWriteError(f"Reset stopped after {completed} confirmed deletions: {exc}", completed) from exc
        return completed

    def close(self):
        self._session.close()
