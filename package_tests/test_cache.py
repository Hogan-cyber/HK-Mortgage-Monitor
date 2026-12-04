"""Offline tests for the workbook cache; no dashboard or updater imports."""
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch
from urllib.error import HTTPError, URLError

from hk_mortgage_monitor import cache


class Response(BytesIO):
    def __init__(self, payload=b"first", status=200, etag='"a"'):
        super().__init__(payload)
        self.status = status
        self.headers = {"ETag": etag, "Last-Modified": "Tue, 01 Dec 2026 01:02:03 GMT"}


class WorkbookCacheTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.directory = Path(tmp.name) / "cache"
        self.enter_patch(patch.dict(os.environ, HK_MORTGAGE_MONITOR_CACHE_DIR=str(self.directory)))
        self.enter_patch(patch.object(cache, "_session", None))
        self.http = self.enter_patch(patch.object(cache, "urlopen"))
        self.clock = self.enter_patch(patch.object(cache.time, "time", return_value=18000.0))
        self.loader = Mock(side_effect=lambda body: body.decode().upper())

    def enter_patch(self, p):
        value = p.start()
        self.addCleanup(p.stop)
        return value

    def read(self, **kwargs):
        return cache.get_snapshot(self.loader, **kwargs)

    def test_session_disk_and_conditional_refresh(self):
        self.http.side_effect = [Response(), HTTPError(cache.WORKBOOK_URL, 304, "", {}, BytesIO()),
                                 Response(b"different", etag='"b"')]
        self.assertFalse(cache.cache_info()["disk_cached"])
        self.assertFalse(self.directory.exists())
        self.assertEqual(self.read(), "FIRST")
        self.assertIs(self.read(), self.read())
        self.assertEqual(self.http.call_count, 1)
        self.assertEqual(self.loader.call_count, 1)
        cache._session = None  # A new interpreter reopens the verified disk snapshot.
        self.assertEqual(self.read(), "FIRST")
        self.assertEqual(self.http.call_count, 1)
        self.assertEqual(self.read(refresh=True), "FIRST")
        req = self.http.call_args.args[0]
        self.assertEqual(req.get_header("If-none-match"), '"a"')
        self.assertEqual(self.loader.call_count, 2)
        self.clock.return_value += 3601
        self.assertEqual(self.read(), "DIFFERENT")
        self.assertEqual(self.http.call_count, 3)
        self.assertEqual(self.loader.call_count, 3)
        self.assertEqual(len(list(self.directory.iterdir())), 1)
        cache.clear_cache()
        self.assertFalse(cache.cache_info()["in_memory"])
        self.assertFalse(cache.cache_info()["disk_cached"])

    def test_revalidates_at_hk_schedule_boundary(self):
        self.clock.return_value = 10 * 3600 - 10
        self.http.side_effect = [Response(), Response(status=304)]
        self.read()
        self.clock.return_value += 15
        self.assertEqual(self.read(), "FIRST")
        self.assertEqual(self.http.call_count, 2)
        self.assertEqual(self.loader.call_count, 1)

    def test_concurrent_cold_requests_share_one_fetch_and_parse(self):
        self.http.return_value = Response()
        with ThreadPoolExecutor(4) as pool:
            results = list(pool.map(lambda _: self.read(), range(8)))
        self.assertEqual(results, ["FIRST"] * 8)
        self.assertEqual(self.http.call_count, 1)
        self.assertEqual(self.loader.call_count, 1)

    def test_bypass_and_offline(self):
        self.http.side_effect = [Response(b"bypass"), Response(), URLError("offline"), URLError("offline")]
        self.assertEqual(self.read(cache=False), "BYPASS")
        self.assertFalse(self.directory.exists())
        self.assertFalse(cache.cache_info()["in_memory"])
        self.assertEqual(self.read(), "FIRST")
        self.clock.return_value += 3700
        with self.assertWarnsRegex(RuntimeWarning, "last checked"):
            self.assertEqual(self.read(), "FIRST")
        with self.assertRaises(URLError):
            self.read(refresh=True)

    def test_recover_corruption_without_reusing_invalid_validators(self):
        self.http.side_effect = [Response(), Response(b"second")]
        self.read()
        path = Path(cache.cache_info()["file"])
        data = path.read_bytes()
        path.write_bytes(data[:-1] + b"q")
        cache._session = None
        self.assertEqual(self.read(), "SECOND")
        self.assertIsNone(self.http.call_args.args[0].get_header("If-none-match"))

    def test_invalid_refresh_never_replaces_verified_file_or_snapshot(self):
        self.http.side_effect = [Response(), Response(b"malformed")]
        self.read()
        path = Path(cache.cache_info()["file"])
        before = path.read_bytes()
        self.loader.side_effect = ValueError("invalid workbook")
        with self.assertRaisesRegex(ValueError, "invalid workbook"):
            self.read(refresh=True)
        self.assertEqual(before, path.read_bytes())
        self.assertEqual(self.read(), "FIRST")

    def test_above_budget_is_parsed_and_returned_without_caching(self):
        self.http.side_effect = [Response(), Response(b"a longer workbook")]
        with patch.object(cache, "_MAX_BYTES", 8):
            self.assertEqual(self.read(), "FIRST")
            self.assertEqual(self.read(refresh=True), "A LONGER WORKBOOK")
        self.assertFalse(cache.cache_info()["disk_cached"])
        self.assertFalse(cache.cache_info()["in_memory"])


if __name__ == "__main__":
    unittest.main()
