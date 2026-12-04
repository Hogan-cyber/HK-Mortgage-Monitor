"""Cache the published Monitor workbook and its parsed snapshot independently of the dashboard."""

from __future__ import annotations

from dataclasses import dataclass, replace
from datetime import datetime, timezone
import hashlib
from http.client import HTTPException
import json
import math
import os
from pathlib import Path
import sys
import tempfile
import threading
import time
from urllib.error import HTTPError
from urllib.request import Request, urlopen
import warnings


WORKBOOK_URL = (
    "https://raw.githubusercontent.com/Hogan-cyber/HK-Mortgage-Monitor/"
    "main/hk_mortgage_data.xlsx"
)
_CACHE_NAME = "workbook-v1.cache"
_MAX_BYTES = 8 * 1024 * 1024
_TTL_SECONDS = 3600
_HEADER_LIMIT = 4096
_HK_UPDATE_UTC = 10 * 3600  # Scheduled for 18:00 HKT, which has no daylight saving.
_lock = threading.RLock()
_session = None


def _path():
    override = os.environ.get("HK_MORTGAGE_MONITOR_CACHE_DIR")
    if override:
        return Path(override).expanduser().absolute() / _CACHE_NAME
    if sys.platform == "darwin":
        base = Path.home() / "Library" / "Caches"
    elif os.name == "nt":
        base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local")
    else:
        base = Path(os.environ.get("XDG_CACHE_HOME") or Path.home() / ".cache")
    return base / "hk-mortgage-monitor" / _CACHE_NAME


@dataclass(frozen=True)
class _Workbook:
    payload: bytes
    digest: str
    checked: float
    etag: str
    modified: str

    def fresh(self, now):
        def update_day(timestamp):
            return (timestamp - _HK_UPDATE_UTC) // 86400

        return 0 <= now - self.checked < _TTL_SECONDS and update_day(self.checked) == update_day(now)


@dataclass(frozen=True)
class _Session:
    path: Path
    loader: object
    workbook: _Workbook
    snapshot: object


def _read_file(path):
    # A single file binds the validators, checksum and workbook atomically.
    try:
        with path.open("rb") as stream:
            header = stream.readline(_HEADER_LIMIT)
            if not header.endswith(b"\n"):
                return None
            meta = json.loads(header)
            if not isinstance(meta, dict) or meta.get("url") != WORKBOOK_URL:
                return None
            payload = stream.read(_MAX_BYTES + 1)
        digest = hashlib.sha256(payload).hexdigest()
        if not payload or len(payload) > _MAX_BYTES or meta["sha256"] != digest:
            return None
        checked = float(meta["checked"])
        if not math.isfinite(checked) or checked < 0:
            return None
        for key in ("etag", "modified"):
            value = meta[key]
            if not isinstance(value, str) or "\r" in value or "\n" in value:
                return None
        return _Workbook(payload, digest, checked, meta["etag"], meta["modified"])
    except (OSError, KeyError, ValueError, TypeError):
        return None


def _write_file(path, entry):
    meta = dict(url=WORKBOOK_URL, sha256=entry.digest, checked=entry.checked,
                etag=entry.etag, modified=entry.modified)
    header = (json.dumps(meta, separators=(",", ":")) + "\n").encode()
    if len(header) > _HEADER_LIMIT:
        return
    tmp_path = None
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.NamedTemporaryFile(dir=path.parent, prefix=".monitor-", delete=False) as stream:
            tmp_path = Path(stream.name)
            stream.write(header)
            stream.write(entry.payload)
        os.replace(tmp_path, path)
    except OSError as exc:
        warnings.warn(f"Could not save the Monitor disk cache: {exc}", RuntimeWarning, stacklevel=3)
    finally:
        if tmp_path is not None:
            tmp_path.unlink(missing_ok=True)


def _fetch(prior, timeout):
    headers = {"User-Agent": "hk-mortgage-monitor", "Cache-Control": "no-cache"}
    if prior and prior.etag:
        headers["If-None-Match"] = prior.etag
    if prior and prior.modified:
        headers["If-Modified-Since"] = prior.modified
    request = Request(WORKBOOK_URL, headers=headers)
    try:
        response = urlopen(request, timeout=timeout)
    except HTTPError as exc:
        exc.close()
        if exc.code == 304 and prior:
            return replace(prior, checked=time.time())
        raise
    with response:
        if response.status == 304 and prior:
            return replace(prior, checked=time.time())
        if response.status != 200:
            raise OSError(f"Unexpected HTTP status {response.status} for the Monitor workbook")
        payload = response.read()
        return _Workbook(payload, hashlib.sha256(payload).hexdigest(), time.time(),
                         response.headers.get("ETag", ""), response.headers.get("Last-Modified", ""))


def get_snapshot(loader, *, refresh=False, cache=True, timeout=90):
    """Read, validate and share the workbook. The caller must treat the snapshot as read-only.

    First use downloads the workbook. Repeated reads reuse the parsed snapshot. Across
    processes the same file is good for up to one hour or the next 18:00 HKT boundary.
    A forced refresh checks the remote source immediately. A normal read warns if a
    network failure requires use of an older verified snapshot.
    """
    global _session
    if isinstance(timeout, bool) or not isinstance(timeout, (int, float)) or not math.isfinite(timeout) or timeout <= 0:
        raise ValueError("timeout must be a positive finite number of seconds")
    if not isinstance(cache, bool) or not isinstance(refresh, bool):
        raise ValueError("cache and refresh must be booleans")
    if not cache:
        return loader(_fetch(None, timeout).payload)

    path = _path()
    with _lock:
        prior = None
        snapshot = None
        if _session is not None and _session.path == path and _session.loader is loader:
            prior = _session.workbook
            snapshot = _session.snapshot
        else:
            prior = _read_file(path)
            if prior is not None:
                try:
                    snapshot = loader(prior.payload)
                except Exception:
                    # An older or damaged cached workbook must not supply conditional
                    # headers. Ask for a complete file and validate it with this loader.
                    prior = None
                else:
                    _session = _Session(path, loader, prior, snapshot)
        if prior and not refresh and prior.fresh(time.time()):
            return snapshot

        try:
            current = _fetch(prior, timeout)
        except (OSError, HTTPException) as exc:
            if refresh or prior is None:
                raise
            checked = datetime.fromtimestamp(prior.checked, timezone.utc).isoformat(timespec="seconds")
            warnings.warn(f"Could not check the Monitor workbook ({exc}); using the snapshot "
                          f"last checked at {checked}.", RuntimeWarning, stacklevel=2)
            return snapshot

        if prior is None or prior.digest != current.digest:
            snapshot = loader(current.payload)
        if len(current.payload) <= _MAX_BYTES:
            _write_file(path, current)
            _session = _Session(path, loader, current, snapshot)
        else:
            _session = None
            path.unlink(missing_ok=True)
        return snapshot


def clear_cache():
    """Remove the current session and its single workbook cache file."""
    global _session
    with _lock:
        _session = None
        _path().unlink(missing_ok=True)


def cache_info():
    """Describe cache state without downloading, opening the workbook or creating files."""
    with _lock:
        path = _path()
        entry = _session.workbook if _session is not None and _session.path == path else None
        return dict(directory=str(path.parent), file=str(path), disk_cached=path.is_file(),
                    in_memory=entry is not None, max_workbook_bytes=_MAX_BYTES,
                    ttl_seconds=_TTL_SECONDS, source=WORKBOOK_URL,
                    checked_at=datetime.fromtimestamp(entry.checked, timezone.utc).isoformat() if entry else None)
