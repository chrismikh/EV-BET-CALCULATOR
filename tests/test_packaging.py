import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from src.firebase_manager import FirebaseAuthManager
from src.paths import client_secrets_path, token_cache_path


class PackagingTests(unittest.TestCase):
    def test_source_configuration_remains_in_src(self):
        with patch.object(sys, "frozen", False, create=True):
            self.assertEqual(client_secrets_path(), Path(__file__).resolve().parents[1] / "src" / "client_secrets.json")

    def test_executable_uses_adjacent_config_and_persistent_user_cache(self):
        with tempfile.TemporaryDirectory() as tmp:
            executable = Path(tmp) / "portable" / "ev-bet-calculator.exe"
            local = Path(tmp) / "local-app-data"
            with patch.object(sys, "frozen", True, create=True), patch.object(sys, "executable", str(executable)), patch.dict(os.environ, {"LOCALAPPDATA": str(local)}):
                config = client_secrets_path()
                self.assertEqual(config, executable.resolve().parent / "client_secrets.json")
                self.assertEqual(token_cache_path(config), local / "EV Bet Calculator" / "token.json")

    def test_missing_config_gives_actionable_path(self):
        with tempfile.TemporaryDirectory() as tmp:
            config = str(Path(tmp) / "client_secrets.json")
            with self.assertRaisesRegex(ValueError, "Place client_secrets.json") as failure:
                FirebaseAuthManager(config)
            self.assertIn(config, str(failure.exception))
