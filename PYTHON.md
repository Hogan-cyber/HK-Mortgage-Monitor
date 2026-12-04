# Python access to Hong Kong Mortgage Monitor

The package provides two DataFrame readers. `Monitor()` reads this repository’s published Excel workbook. `Residential()` reads the Residential Dataset project’s published Parquet data, including property sales, price and rent series. Each reader uses its own data source and cache. The standalone dashboard and its Excel updater run independently of this package.

## Install

In Jupyter, run this cell in the kernel you use for analysis (Python 3.10 or later):

```python
%pip install "hk-mortgage-monitor[residential] @ https://raw.githubusercontent.com/Hogan-cyber/HK-Mortgage-Monitor/main/packages/hk_mortgage_monitor-0.1.0-py3-none-any.whl"
```

In Spyder, use the Anaconda Prompt or a terminal for the same environment as the Spyder console:

```sh
python -m pip install "hk-mortgage-monitor[residential] @ https://raw.githubusercontent.com/Hogan-cyber/HK-Mortgage-Monitor/main/packages/hk_mortgage_monitor-0.1.0-py3-none-any.whl"
```

For the Mortgage Monitor workbook alone, omit `[residential]` in either command. The small wheel contains the readers. Data is fetched on the first read. The import name is `hk_mortgage_monitor`, so this client can coexist with `hk_property_data`.

## Explore the workbook

```python
import hk_mortgage_monitor as hk

m = hk.Monitor()
m.overview()                    # Indicator groups and coverage
```

```python
catalog = m.catalog()           # Index: stable indicator IDs
catalog[["metric_name", "group", "unit", "frequency"]]
```

```python
df = m.history()                # All indicators as numeric columns, dates as the index
df.tail()
```

Monthly observations use calendar month-end. Daily HIBOR uses the fixing date and HSBC prime uses the rate’s effective date. A full mixed-frequency frame naturally contains empty cells. Use a group or frequency to compare similar series:

```python
bank = m.history(group="Monitor bank mortgages", start="2026-01", end="2026-10")
on = m.history(series="monitor_hibor_overnight_daily", start="2026-11-01")
catalog[catalog.index.str.contains("drawn|hibor")]
```

Both ends of a date filter are inclusive. A month-only end date includes the whole month. Use a list for multiple indicators and `labels="id"` for programmatic column names:

```python
ids = [
    "monitor_nonbank_residual_count",
    "monitor_bank_purchase_drawn_count_estimate",
    "monitor_registration_total_count",
]
m.history(series=ids, start="2026-09", end="2026-11", labels="id").round(2)
```

These three columns match the Excel sheet **非银行**, columns B, C and D. D records registrations in their own calendar month from January 2017. B is reported for the estimated drawdown month and uses the following month’s D minus the current month’s C. For October 2026, the calculation uses November registrations. Missing inputs produce an empty estimate. Use `m.observations(series=ids, start="2026-09")` for long-form records with units and source information.

| Group for `history(group=...)` | Workbook content |
| --- | --- |
| Monitor registrations | Centaline registrations and the combined completed/off-plan total |
| Monitor bank mortgages | HKMA applications, approvals, drawdowns and outstanding balances |
| Monitor registry documents | Land Registry mortgage and discharge document counts |
| Monitor money supply | HKD and all-currency M3 |
| Monitor prime rate | HSBC prime by effective date |
| Monitor HIBOR | Daily tenors from overnight to 12 months |
| Monitor estimates | Bank purchase drawdown and non-bank residual count estimates |

## Reuse and refresh

The first Monitor read downloads the workbook. Subsequent reads share its parsed data in memory. A small local cache also allows a new Python session to reopen the workbook. The reader rechecks GitHub on demand after one hour or after crossing 18:00 Hong Kong time. A network failure on an ordinary read can return the last valid cached workbook with a warning.

```python
m.history(series=ids, refresh=True)    # Check the published workbook now
hk.cache_info()                         # Cache location and current state
hk.clear_cache()                        # Remove the Monitor session and disk cache
```

Set the environment variable `HK_MORTGAGE_MONITOR_CACHE_DIR` to choose a directory. Pass `cache=False` to a read to bypass both Monitor caches. A refresh checks the workbook already published on GitHub. The repository’s scheduled updater collects new source data.

## Read the Residential Dataset

Install the `residential` extra shown above. This reader uses the original project’s published indicators, groups and session cache.

```python
res = hk.Residential()
res.overview()
prices = res.history(series="rvd_1_4_all_classes", start="2025-01", end="2025-12")
prices.tail()
```

Use `res.catalog()` to find the IDs available in the current release. `hk.connect_residential()` makes a SQLite connection for queries over the selected Residential observations. The Residential data continues to follow the [original project’s publication schedule](https://github.com/Hogan-cyber/Real-Estate-Data).

## Develop the client

From a checkout, install with `python -m pip install -e ".[residential]"` and run `python -m unittest discover -s package_tests -v`. To build a wheel, run `python -m pip wheel --no-deps --wheel-dir packages .`. Publish a new versioned wheel for a client code change. Routine workbook updates are picked up by installed clients without a new package version.
