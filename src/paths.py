"""Persistent paths for source runs and the portable Windows executable."""

import os
from pathlib import Path
import sys

APP_NAME = "EV Bet Calculator"
APP_VERSION = "1.1.0"


def client_secrets_path() -> Path:
    base = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
    return base / "client_secrets.json"


def token_cache_path(config_path) -> Path:
    if getattr(sys, "frozen", False):
        base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".config")
        return base / APP_NAME / "token.json"
    return Path(config_path).with_name("token.json")
