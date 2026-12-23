"""Local-only API credentials for fixture and result lookups.

Windows DPAPI encrypts each saved configuration for the current Windows user.
If the secure store is unavailable, explicit edits remain usable for the current
application session; keys are never written to an unencrypted file or Firestore.
"""

from __future__ import annotations

import ctypes
from ctypes import wintypes
import json
import os
from pathlib import Path
import tempfile
import threading
from typing import Callable, Mapping, Optional


PROVIDER_ENV_VARS = {
    "cito": "CITO_API_KEY",
    "api_sports": "API_SPORTS_API_KEY",
    "oddspapi": "ODDSPAPI_API_KEY",
}

_FILE_HEADER = b"EVBetResultKeys-DPAPI\x01\n"
_MAX_FILE_BYTES = 64 * 1024
_MAX_KEY_CHARS = 4096


class _DataBlob(ctypes.Structure):
    _fields_ = [
        ("cbData", wintypes.DWORD),
        ("pbData", ctypes.POINTER(ctypes.c_ubyte)),
    ]


def _dpapi_transform(data: bytes, decrypt: bool) -> bytes:
    """Transform in memory; no files, subprocesses or external dependencies."""
    if os.name != "nt":
        raise OSError("Windows DPAPI is unavailable.")

    crypt32 = ctypes.WinDLL("Crypt32", use_last_error=True)
    kernel32 = ctypes.WinDLL("Kernel32", use_last_error=True)
    blob_pointer = ctypes.POINTER(_DataBlob)
    data_buffer = ctypes.create_string_buffer(data)
    source = _DataBlob(len(data), ctypes.cast(data_buffer, ctypes.POINTER(ctypes.c_ubyte)))
    result = _DataBlob()

    # Do not set CRYPTPROTECT_LOCAL_MACHINE: protection is scoped to the current user.
    # CRYPTPROTECT_UI_FORBIDDEN also avoids unexpected prompts during normal use.
    flags = 0x01
    if decrypt:
        function = crypt32.CryptUnprotectData
        second_arg = ctypes.c_void_p
        description = None
    else:
        function = crypt32.CryptProtectData
        second_arg = wintypes.LPCWSTR
        description = "EV Bet Calculator result API credentials"

    function.argtypes = [
        blob_pointer, second_arg, blob_pointer, ctypes.c_void_p,
        ctypes.c_void_p, wintypes.DWORD, blob_pointer,
    ]
    function.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p

    if not function(ctypes.byref(source), description, None, None, None, flags, ctypes.byref(result)):
        raise OSError("Windows could not access the protected credential store.")

    try:
        return ctypes.string_at(result.pbData, result.cbData)
    finally:
        if result.pbData:
            if decrypt and result.cbData:
                # Remove the native plaintext copy before releasing the DPAPI allocation.
                ctypes.memset(result.pbData, 0, result.cbData)
            kernel32.LocalFree(ctypes.cast(result.pbData, ctypes.c_void_p))


def _protect(data: bytes) -> bytes:
    return _dpapi_transform(data, decrypt=False)


def _unprotect(data: bytes) -> bytes:
    return _dpapi_transform(data, decrypt=True)


def _default_storage_path() -> Optional[Path]:
    if os.name != "nt":
        return None
    local = os.environ.get("LOCALAPPDATA")
    if not local:
        return None
    return Path(local) / "EV Bet Calculator" / "result_api_keys.dpapi"


class ResultSettings:
    """Lazy, thread-safe API settings; constructing the object accesses no files.

    Nonempty locally configured keys override the corresponding environment
    variables. Blank local keys remove that override and restore the environment
    fallback. ``set_keys`` replaces the whole local mapping and returns whether
    the changes were saved securely for future sessions.
    """

    def __init__(
        self,
        path: Optional[Path] = None,
        *,
        protect: Callable[[bytes], bytes] = _protect,
        unprotect: Callable[[bytes], bytes] = _unprotect,
        environ: Optional[Mapping[str, str]] = None,
    ):
        if path is None:
            self._path = _default_storage_path()
        else:
            self._path = Path(path)
        self._protect = protect
        self._unprotect = unprotect
        self._environ = environ
        self._local_keys: dict[str, str] = {}
        self._loaded = False
        self._lock = threading.RLock()
        if self._path is None:
            self._storage_message = "Secure local storage is unavailable. Keys will stay in this session only."
        else:
            self._storage_message = "Saved keys are encrypted with Windows DPAPI for this Windows user."

    @staticmethod
    def _clean_keys(keys: Mapping[str, str]) -> dict[str, str]:
        if not isinstance(keys, Mapping):
            raise ValueError("Invalid API configuration.")
        result = {}
        for provider in PROVIDER_ENV_VARS:
            key = keys.get(provider, "")
            if not isinstance(key, str):
                raise ValueError("API keys must be text.")
            key = key.strip()
            if len(key) > _MAX_KEY_CHARS:
                raise ValueError("An API key is too long.")
            if key:
                result[provider] = key
        return result

    def _load(self) -> None:
        if self._loaded:
            return
        self._loaded = True
        if self._path is None:
            return
        try:
            with self._path.open("rb") as handle:
                protected_data = handle.read(_MAX_FILE_BYTES + 1)
            if len(protected_data) > _MAX_FILE_BYTES or not protected_data.startswith(_FILE_HEADER):
                raise ValueError("Invalid protected file.")
            data = self._unprotect(protected_data[len(_FILE_HEADER):])
            self._local_keys = self._clean_keys(json.loads(data.decode("utf-8")))
        except FileNotFoundError:
            return
        except (OSError, ValueError, UnicodeError, TypeError):
            # Never include the raw exception or file contents in messages/logs.
            self._storage_message = (
                "Saved keys could not be opened. Enter replacement keys and save, "
                "or use environment variables. The existing file is unchanged."
            )

    @property
    def storage_message(self) -> str:
        with self._lock:
            self._load()
            return self._storage_message

    def stored_keys(self) -> dict[str, str]:
        """Return a defensive copy of local key overrides (not env variables)."""
        with self._lock:
            self._load()
            return dict(self._local_keys)

    def keys(self) -> dict[str, str]:
        """Effective provider-ID to API-key mapping; absent keys are omitted."""
        with self._lock:
            self._load()
            environment = self._environ
            if environment is None:
                environment = os.environ
            merged = {}
            for provider, variable in PROVIDER_ENV_VARS.items():
                key = environment.get(variable, "").strip()
                if key:
                    merged[provider] = key
            merged.update(self._local_keys)
            return merged

    def _write_protected(self, keys: dict[str, str]) -> None:
        if self._path is None:
            raise OSError("Secure local storage is unavailable.")
        if not keys:
            try:
                self._path.unlink()
            except FileNotFoundError:
                pass
            return

        # Encrypt first, before creating any on-disk files or directories.
        plain = json.dumps(keys, ensure_ascii=False).encode("utf-8")
        cipher = self._protect(plain)
        if not isinstance(cipher, bytes) or not cipher or len(cipher) + len(_FILE_HEADER) > _MAX_FILE_BYTES:
            raise ValueError("Secure credential protection failed.")

        self._path.parent.mkdir(parents=True, exist_ok=True)
        temporary_path = None
        try:
            with tempfile.NamedTemporaryFile(
                mode="wb", dir=self._path.parent, prefix="result_keys_", suffix=".dpapi", delete=False,
            ) as handle:
                temporary_path = Path(handle.name)
                handle.write(_FILE_HEADER + cipher)
                handle.flush()
                os.fsync(handle.fileno())
            os.replace(temporary_path, self._path)
            temporary_path = None
        finally:
            if temporary_path is not None:
                try:
                    temporary_path.unlink()
                except OSError:
                    pass

    def set_keys(self, keys: Mapping[str, str]) -> bool:
        """Save all local overrides; fall back to session-only keys on failure."""
        cleaned = self._clean_keys(keys)
        with self._lock:
            self._load()
            self._local_keys = cleaned
            try:
                self._write_protected(cleaned)
            except (OSError, ValueError, OverflowError, TypeError):
                self._storage_message = (
                    "Changes apply only to this session because secure storage could not be updated. "
                    "Previously saved keys may still be present on disk."
                )
                return False
            if cleaned:
                self._storage_message = "API keys saved with Windows DPAPI protection for this Windows user."
            else:
                self._storage_message = "Saved local API keys cleared. Any environment variables still apply."
            return True
