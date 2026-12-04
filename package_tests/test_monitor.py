"""Read the repository workbook through the public client, with its HTTP transport offline."""
from io import BytesIO
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import load_workbook
import pandas as pd

from hk_mortgage_monitor import Monitor, cache


WORKBOOK = Path(__file__).resolve().parents[1] / "hk_mortgage_data.xlsx"
TOTAL = "monitor_registration_total_count"
BANK = "monitor_bank_purchase_drawn_count_estimate"
NONBANK = "monitor_nonbank_residual_count"


class PublishedWorkbookTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        body = BytesIO(WORKBOOK.read_bytes())
        body.status, body.headers = 200, {}
        self.http = self._patch(patch.object(cache, "urlopen", return_value=body))
        self._patch(patch.dict(os.environ, HK_MORTGAGE_MONITOR_CACHE_DIR=directory.name))
        self._patch(patch.object(cache, "_session", None))
        self._patch(patch.object(cache.time, "time", return_value=18000))
        self.book = load_workbook(WORKBOOK, read_only=True, data_only=True)
        self.addCleanup(self.book.close)

    def _patch(self, p):
        value = p.start()
        self.addCleanup(p.stop)
        return value

    def rows(self, sheet):
        return {row[0]: row for row in self.book[sheet].iter_rows(min_row=2, values_only=True) if row[0]}

    def test_registration_and_estimates_by_reference_month(self):
        banks, registrations, model = (self.rows(s) for s in ("HKMA", "中原按揭", "非银行"))
        result = Monitor([TOTAL, BANK, NONBANK]).history(labels="id")
        self.assertEqual(result[TOTAL].first_valid_index(), pd.Timestamp("2017-01-31"))
        self.assertTrue(pd.isna(result.loc["2016-12-31", TOTAL]))
        self.assertEqual(list(result.columns), [TOTAL, BANK, NONBANK])
        self.assertEqual(set(result.dtypes.astype(str)), {"float64"})
        recent = [m for m in sorted(model) if model[m][1] is not None][-2:]
        self.assertEqual(len(recent), 2)
        for month in recent:
            with self.subTest(month=month):
                date = pd.Period(month, freq="M")
                source = banks[month]
                purchase = (source[4] + source[5]) * source[10] / source[2]
                following = registrations[str(date + 1)]
                row = result.loc[date.to_timestamp(how="end").normalize()]
                self.assertEqual(row[TOTAL], sum(registrations[month][1:3]))
                self.assertAlmostEqual(row[BANK], purchase)
                self.assertAlmostEqual(row[NONBANK], sum(following[1:3]) - purchase)
                self.assertEqual(tuple(row), (model[month][3], model[month][2], model[month][1]))
        # Future source releases can fill earlier estimates. Preserve the last saved blank.
        self.assertIsNone(model[max(model)][1])
        self.assertTrue(pd.isna(result[NONBANK].iloc[-1]))

    def test_daily_and_effective_rates_keep_the_workbook_dates(self):
        for freq, sheet, metric in (("D", "HIBOR Daily", "monitor_hibor_overnight_daily"),
                                    ("E", "HSBC Prime", "monitor_prime_rate_hsbc_effective")):
            with self.subTest(freq=freq):
                source = self.rows(sheet)
                frame = Monitor(metric, frequency=freq).history(labels="id")
                self.assertEqual(frame.index.name, "Date")
                self.assertEqual(list(frame.index), list(pd.to_datetime(sorted(source))))
                self.assertEqual(frame.iloc[-1, 0], source[max(source)][1])
        self.assertEqual(set(Monitor(group="Monitor registrations").catalog().frequency), {"M"})

    def test_single_workbook_fetch_across_readers_and_independent_frames(self):
        monitor = Monitor(group="estimates")
        self.http.assert_not_called()
        overview = monitor.overview()
        self.assertEqual(overview.indicators.sum(), 2)
        obs = monitor.observations(start="2026-10", end="2026-10")
        self.assertEqual(set(obs.period), {"2026-10"})
        self.assertEqual(set(obs.status), {"Estimate"})
        before = monitor.history(start="2026-10", end="2026-10", labels="id")
        before.iloc[:, :] = 0.0
        after = Monitor(NONBANK).history(start="2026-10", end="2026-10", labels="id")
        self.assertEqual(after.iloc[0, 0], self.rows("非银行")["2026-10"][1])
        self.http.assert_called_once()
        self.assertEqual(self.http.call_args.args[0].full_url, cache.WORKBOOK_URL)


if __name__ == "__main__":
    unittest.main()
