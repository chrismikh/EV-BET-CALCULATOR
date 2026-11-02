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
    from src.bet_validation import finite_number, normalize_bet, normalize_result
    from src.paths import client_secrets_path
except ModuleNotFoundError:
    from firebase_manager import FirebaseAuthManager
    from bet_validation import finite_number, normalize_bet, normalize_result
    from paths import client_secrets_path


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
    def update_bet_fields(self, bet_id, fields):
        if not fields:
            return
        fields = dict(fields)
        allowed = {"sport", "tournament", "matchup", "bet", "live_status", "provider", "odds", "bet_amount", "result", "profit"}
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
        params = [("updateMask.fieldPaths", key) for key in fields]
        # Prevent recreating a bet another client deleted while this form was open.
        params.append(("currentDocument.exists", "true"))
        self._request_with_backoff("PATCH", self.auth.get_bets_url(bet_id), params=params, json=self._to_firestore_fields(fields))
        if self._cached_docs is not None:
            for doc in self._cached_docs:
                if doc["id"] == bet_id:
                    doc.update(fields)
                    break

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
                doc.get("bet", ""), doc.get("live_status", ""), doc.get("odds", 0.0), doc.get("bet_amount", 0.0),
                doc.get("result", ""), doc.get("profit", 0.0), doc.get("date_created", ""), doc.get("provider", ""))

    def fetch_all_bets(self, force_refresh=False):
        docs = self._fetch_docs_as_dicts(force_refresh)
        return [self._row(doc) for doc in sorted(docs, key=lambda doc: doc.get("date_created", ""))]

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
    def delete_bet(self, bet_id):
        self._request_with_backoff("DELETE", self.auth.get_bets_url(bet_id))
        if self._cached_docs is not None:
            self._cached_docs = [doc for doc in self._cached_docs if doc["id"] != bet_id]

    @_serialized
    def delete_all_bets(self):
        docs = self._fetch_docs_as_dicts(force_refresh=True)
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
