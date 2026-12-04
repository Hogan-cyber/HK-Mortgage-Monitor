"""Check the installed Residential client without contacting its publisher."""
from contextlib import closing
from datetime import date
from importlib.util import find_spec
from io import BytesIO
import subprocess
import sys
from textwrap import dedent
import unittest
from unittest.mock import patch

import hk_mortgage_monitor as hk


METRIC = "rvd_1_4_all_classes"
PARQUET_URL = "https://raw.githubusercontent.com/Hogan-cyber/Real-Estate-Data/residential-data/observations.parquet"


def snapshot(first_value):
    import pyarrow as pa
    import pyarrow.parquet as pq
    from hk_mortgage_monitor._residential.residential_parquet import schema

    contract = schema()
    base = dict.fromkeys(contract.names, "")
    base.update(metric_id=METRIC, metric_name="All-class price index", frequency="M",
                unit="1999=100", source_name="RVD", source_url="https://www.rvd.gov.hk/")
    records = [
        dict(base, period="2025-02", date=date(2025, 2, 28), value=None, status="Missing"),
        dict(base, period="2025-01", date=date(2025, 1, 31), value=first_value, status="Published"),
    ]
    output = BytesIO()
    pq.write_table(pa.Table.from_pylist(records, schema=contract), output)
    return BytesIO(output.getvalue())


class ResidentialTests(unittest.TestCase):
    def test_install_without_arrow(self):
        # Use a fresh interpreter so other tests cannot pre-load the backend.
        script = dedent("""
            import sys
            from unittest.mock import patch
            with patch("urllib.request.urlopen", side_effect=AssertionError("unexpected HTTP")):
                import hk_mortgage_monitor as hk
                hk.Monitor()
                client = hk.Residential()
                assert "pyarrow" not in sys.modules
                sys.modules["pyarrow"] = None
                try:
                    client.history()
                except ImportError as error:
                    assert "hk-mortgage-monitor[residential]" in str(error), error
                else:
                    raise AssertionError("a missing Parquet dependency must be reported")
        """)
        result = subprocess.run([sys.executable, "-c", script], capture_output=True, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)

    @unittest.skipUnless(find_spec("pyarrow"), "Install the residential extra for the Parquet test")
    def test_history_and_shared_cache(self):
        import pandas as pd

        hk.clear_residential_cache()
        self.addCleanup(hk.clear_residential_cache)
        client = hk.Residential(group="Price indices", frequency="M")
        with patch("urllib.request.urlopen", side_effect=[snapshot(292.5), snapshot(293.0)]) as get:
            history = client.history(labels="id", start="2025-01", end="2025-02")
            self.assertEqual(list(history.columns), [METRIC])
            self.assertEqual(history.index.tolist(), [pd.Timestamp("2025-01-31"), pd.Timestamp("2025-02-28")])
            self.assertEqual(history[METRIC].dtype, "float64")
            self.assertEqual(history[METRIC].iloc[0], 292.5)
            self.assertTrue(pd.isna(history[METRIC].iloc[1]))
            self.assertEqual(history.attrs["series"][METRIC]["unit"], "1999=100")
            self.assertEqual(get.call_args.args[0].full_url, PARQUET_URL)

            self.assertEqual(hk.Residential().catalog().loc[METRIC, "metric_name"], "All-class price index")
            self.assertEqual(client.overview().loc[("Price indices", "M"), "available_values"], 1)
            self.assertEqual(hk.fetch_residential(series=METRIC, end="2025-01")[0]["value"], 292.5)
            with closing(hk.connect_residential(start="2025-02")) as database:
                self.assertEqual(database.execute("SELECT date, value FROM observations").fetchall(),
                                 [("2025-02-28", None)])
            self.assertEqual(hk.residential_cache_info()["source"], PARQUET_URL)
            self.assertEqual(get.call_count, 1)

            revised = client.history(start="2025-01", end="2025-01", refresh=True)
            self.assertEqual(revised["All-class price index"].tolist(), [293.0])
            self.assertEqual(get.call_count, 2)
            self.assertTrue(get.call_args.args[0].full_url.startswith(PARQUET_URL + "?refresh="))
