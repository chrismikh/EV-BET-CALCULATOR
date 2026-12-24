"""Offline tests for provider checks and session request counts in Settings."""
from datetime import datetime, timezone
import unittest
from unittest.mock import Mock, patch

import requests

from src.result_tracker import ResultTracker


KEY = "fake-key-no-network"


def response(payload, status=200):
    result = Mock(status_code=status, headers={})
    result.json.return_value = payload
    return result


class ConnectionTests(unittest.TestCase):
    def setUp(self):
        online = patch("src.result_providers.requests.Session.get")
        self.get = online.start()
        self.addCleanup(online.stop)
        self.tracker = ResultTracker()
        self.keys = dict.fromkeys(("cito", "api_sports", "oddspapi"), KEY)

    def test_no_key_no_requests(self):
        self.assertIn("No key", self.tracker.test_connection({}, "cito"))
        self.get.assert_not_called()
        self.assertEqual(self.tracker.request_counts(), {})

    def test_one_authenticated_request_even_on_paginated_feeds(self):
        self.get.side_effect = [
            response({"data": [], "meta": {"hasNext": True}}),
            response({"response": [], "errors": [], "paging": {"total": 3}}),
            response([]),
        ]
        for provider in self.keys:
            status = self.tracker.test_connection(self.keys, provider)
            self.assertTrue(status.startswith("Connected"), status)
            self.assertNotIn(KEY, status)
        self.assertEqual(self.get.call_count, 3)
        cito, sports, odds = self.get.call_args_list
        self.assertTrue(cito.args[0].endswith("/cs2/matches/today"))
        self.assertEqual(cito.kwargs["headers"]["x-api-key"], KEY)
        self.assertEqual(sports.kwargs["headers"]["x-apisports-key"], KEY)
        self.assertEqual(odds.kwargs["params"]["apiKey"], KEY)
        for call in self.get.call_args_list:
            self.assertFalse(call.kwargs["allow_redirects"])
        self.assertEqual(self.tracker.request_counts(), dict.fromkeys(self.keys, 1))

    def test_counts_survive_key_change_but_skip_lookup_cache_and_throttled_tests(self):
        today = datetime.now(timezone.utc).date()
        keys = {"cito": KEY}
        self.get.side_effect = [
            response({"data": []}), response({}, 429), response({"data": []}),
        ]
        for query in ("one", "two"):
            self.assertEqual(self.tracker.search(keys, "CS2", today, query), [])
        self.assertIn("limit", self.tracker.test_connection(keys, "cito"))
        self.assertIn("Paused", self.tracker.test_connection(keys, "cito"))
        self.assertEqual(self.tracker.request_counts(), {"cito": 2})
        self.assertIn("Connected", self.tracker.test_connection({"cito": "second-key"}, "cito"))
        self.assertEqual(self.tracker.request_counts(), {"cito": 3})
        self.assertEqual(self.get.call_count, 3)

    def test_failed_checks_do_not_echo_keys_or_raw_provider_errors(self):
        for provider, reply, expected in (
            ("cito", response({"error": KEY}, 401), "rejected"),
            ("cito", response({"error": KEY}, 403), "denied"),
            ("api_sports", response({"errors": {"token": KEY}}), "rejected"),
            ("api_sports", response({"errors": {"requests": KEY}}), "quota"),
            ("oddspapi", response({}, 404), "unverified"),
            ("oddspapi", response({"error": KEY}), "Unexpected"),
            ("oddspapi", requests.ConnectionError("error?apiKey=" + KEY), "failed"),
            ("oddspapi", ValueError(KEY), "failed"),
        ):
            with self.subTest(provider=provider, expected=expected):
                tracker = ResultTracker()
                self.get.side_effect = [reply]
                status = tracker.test_connection(self.keys, provider)
                self.assertIn(expected, status)
                self.assertNotIn(KEY, status)
                self.assertEqual(tracker.request_counts(), {provider: 1})
