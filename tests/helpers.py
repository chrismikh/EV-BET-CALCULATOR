import copy
import hashlib
import json
import threading

import requests


def bet(**changes):
    data = dict(sport="CS2", tournament="IEM", matchup="A vs B", bet="Match: A",
                live_status="LIVE", provider="P1", odds=2.0, bet_amount=10.0,
                result="Win", profit=10.0, date_created="2026-11-02T12:00:00+00:00")
    data.update(changes)
    return data


class Auth:
    db_url = "https://firestore.googleapis.com/v1/projects/test/databases/(default)/documents"
    auth_headers = {"Authorization": "Bearer test"}

    def get_bets_url(self, doc_id=""):
        base = self.db_url + "/users/test/matchbets"
        return base + "/" + doc_id if doc_id else base


class MemorySession:
    """Small atomic Firestore fake that checks create and update preconditions."""
    def __init__(self):
        self.docs = {}
        self.calls = []
        self.commits = 0
        self.fail_commit = None
        self.lose_ack = False
        self.closed = False

    @staticmethod
    def response(status, data):
        response = requests.Response()
        response.status_code = status
        response._content = json.dumps(data).encode()
        return response

    def version(self, key):
        # A content version lets tests simulate changes made by another client,
        # including direct mutations of the in-memory document.
        data = json.dumps(self.docs[key], sort_keys=True).encode("utf-8")
        return hashlib.sha256(data).hexdigest()

    def request(self, method, url, **kwargs):
        from src.database import DatabaseManager
        self.calls.append((method, url, copy.deepcopy(kwargs), threading.get_ident()))
        if method == "GET":
            if url != Auth().get_bets_url():
                key = url.rsplit("/", 1)[-1]
                if key not in self.docs:
                    return self.response(404, {"error": {"status": "NOT_FOUND"}})
                return self.response(200, {
                    "name": Auth().get_bets_url(key).split("/v1/", 1)[1],
                    "updateTime": self.version(key),
                    **DatabaseManager._to_firestore_fields(self.docs[key]),
                })
            return self.response(200, {"documents": [
                {"name": Auth().get_bets_url(key).split("/v1/", 1)[1], **DatabaseManager._to_firestore_fields(data)}
                for key, data in self.docs.items()
            ]})
        if method == "POST" and url.endswith(":commit"):
            self.commits += 1
            if self.commits == self.fail_commit:
                raise RuntimeError("Simulated batch failure")
            writes = kwargs["json"]["writes"]
            for write in writes:
                if "update" in write:
                    key = write["update"]["name"].rsplit("/", 1)[-1]
                    if write.get("currentDocument", {}).get("exists") is False and key in self.docs:
                        return self.response(409, {"error": "ALREADY_EXISTS"})
            for write in writes:
                if "delete" in write:
                    self.docs.pop(write["delete"].rsplit("/", 1)[-1], None)
                else:
                    doc = write["update"]
                    data = DatabaseManager._from_firestore_fields(doc["name"], doc["fields"])
                    key = data.pop("id")
                    self.docs[key] = data
            if self.lose_ack:
                self.lose_ack = False
                raise requests.Timeout("Response lost after commit")
            return self.response(200, {"writeResults": [{} for _ in writes]})
        if method in ("PATCH", "DELETE"):
            key = url.rsplit("/", 1)[-1]
            params = dict(kwargs.get("params", []))
            if "currentDocument.updateTime" in params:
                if key not in self.docs:
                    return self.response(404, {})
                if params["currentDocument.updateTime"] != self.version(key):
                    return self.response(400, {"error": {"status": "FAILED_PRECONDITION"}})
        if method == "PATCH":
            if key not in self.docs:
                return self.response(404, {})
            fields = DatabaseManager._from_firestore_fields(key, kwargs["json"]["fields"])
            fields.pop("id")
            self.docs[key].update(fields)
            return self.response(200, {})
        if method == "DELETE":
            self.docs.pop(key, None)
            return self.response(200, {})
        raise AssertionError((method, url))

    def close(self):
        self.closed = True
