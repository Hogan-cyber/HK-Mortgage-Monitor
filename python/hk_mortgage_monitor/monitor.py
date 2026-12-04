"""Read the published Mortgage Monitor workbook as pandas DataFrames."""
import calendar
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from hashlib import sha256
from io import BytesIO
import math
import re

from .cache import get_snapshot
from .monitor_schema import ESTIMATE_IDS, GROUPS, LAYOUTS, METRIC_IDS, NOTES, REPOSITORY, SOURCES, WORKBOOK


def _items(value, kind):
    if value is None:
        return None
    try:
        items = (value,) if isinstance(value, str) else tuple(value)
    except TypeError as exc:
        raise ValueError(f"{kind} must be a name or an iterable of names") from exc
    if not items or any(not isinstance(item, str) or not item.strip() for item in items):
        raise ValueError(f"{kind} must contain at least one nonempty name")
    return tuple(dict.fromkeys(sorted(items) if isinstance(value, (set, frozenset)) else items))


def _groups(value):
    items = _items(value, "group")
    if items is None:
        return None
    aliases = {}
    for name in GROUPS.values():
        aliases[name.casefold()] = aliases[name.removeprefix("Monitor ").casefold()] = name
    result = []
    for item in items:
        key = ' '.join(item.replace('_', ' ').split()).casefold()
        if key not in aliases:
            raise ValueError(f"Unknown group {item!r}. Available groups: {', '.join(sorted(set(GROUPS.values())))}")
        result.append(aliases[key])
    return tuple(result)


def _frequency(value):
    if value is None:
        return None
    if not isinstance(value, str) or value.strip().upper() not in ('M', 'D', 'E', 'Q', 'A'):
        raise ValueError("frequency must be D, M, Q, A, E, or None")
    return value.strip().upper()


def _bound(value, *, end=False):
    if value is None:
        return None
    if isinstance(value, str):
        if re.fullmatch(r'\d{4}-\d{2}', value):
            month = date.fromisoformat(value + '-01')
            return month.replace(day=calendar.monthrange(month.year, month.month)[1] if end else 1).isoformat()
        if re.fullmatch(r'\d{4}-\d{2}-\d{2}', value):
            return date.fromisoformat(value).isoformat()
    raise ValueError("Date bounds must be YYYY-MM or YYYY-MM-DD")


def _period(value, frequency):
    if isinstance(value, (date, datetime)):
        value = value.strftime('%Y-%m' if frequency == 'M' else '%Y-%m-%d')
    pattern = r'\d{4}-\d{2}' if frequency == 'M' else r'\d{4}-\d{2}-\d{2}'
    if not isinstance(value, str) or not re.fullmatch(pattern, value):
        raise ValueError(f"Invalid workbook period {value!r} for frequency {frequency}")
    return _bound(value, end=True)


@dataclass(frozen=True)
class _Snapshot:
    values: dict
    catalog: object
    checked_at: str


def _read_workbook(raw):
    import pandas as pd
    from openpyxl import load_workbook

    series = {}
    metadata = []
    source_url = f'https://github.com/{REPOSITORY}/blob/main/{WORKBOOK}'
    wb = load_workbook(BytesIO(raw), read_only=True, data_only=True)
    generated_at = None
    try:
        if '说明' in wb.sheetnames:
            stamp = next(wb['说明'].iter_rows(min_row=3, max_row=3, max_col=2, values_only=True), ())
            if len(stamp) == 2 and stamp[0] == '生成时间' and stamp[1]:
                generated = datetime.fromisoformat(str(stamp[1]))
                if generated.tzinfo is None:
                    generated = generated.replace(tzinfo=timezone(timedelta(hours=8)))
                generated_at = generated.isoformat()
        for key, (sheet, date_heading, freq, _, fields) in LAYOUTS.items():
            if sheet not in wb.sheetnames:
                raise ValueError(f"Missing worksheet {sheet}")
            rows = wb[sheet].iter_rows(max_col=len(fields) + 1, values_only=True)
            headings = (date_heading, *(field[1] for field in fields))
            if next(rows, None) != headings:
                raise ValueError(f"Unexpected headings on {sheet}; check the workbook version")
            dates, records = [], []
            for row in rows:
                if all(cell is None for cell in row):
                    continue
                dates.append(_period(row[0], freq))
                cells = [None if value == '' else value for value in row[1:]]
                if any(v is not None and (type(v) not in (int, float) or not math.isfinite(v)) for v in cells):
                    raise ValueError(f"Invalid numeric observation on {sheet} at {row[0]}")
                records.append(cells)
            idx = pd.DatetimeIndex(dates, name='Date')
            if idx.empty or idx.has_duplicates:
                raise ValueError(f"Empty worksheet or duplicate dates on {sheet}")
            frame = pd.DataFrame(records, index=idx, dtype='float64').sort_index()
            for pos, (suffix, heading, name, unit) in enumerate(fields):
                metric = 'monitor_' + suffix
                column = frame.iloc[:, pos].rename(metric)
                series[metric] = column
                source = 'Centaline Mortgage (workbook sum)' if suffix == 'registration_total_count' else SOURCES[key]
                metadata.append(dict(
                    metric_id=metric, metric_name=name, unit=unit, frequency=freq, group=GROUPS[metric],
                    sources=source, source_urls=source_url, source_table=sheet, source_field=heading,
                    first_date=column.index[0], last_date=column.index[-1], observations=len(column),
                    non_missing=int(column.count()), last_available=column.last_valid_index(),
                ))
    finally:
        wb.close()
    catalog = pd.DataFrame.from_records(metadata).set_index('metric_id').sort_index()
    catalog.attrs.update(data_generated_at=generated_at, workbook_sha256=sha256(raw).hexdigest())
    return _Snapshot(series, catalog, datetime.now(timezone.utc).isoformat())


def _slice_dates(column, first, last):
    if first is None and last is None:
        return column
    low, high = column.index[0].date().isoformat(), column.index[-1].date().isoformat()
    if (first and first > high) or (last and last < low):
        return column.iloc[:0]
    # Limit bounds to the observed range before pandas parses the timestamps.
    return column.loc[max(first or low, low):min(last or high, high)]


class Monitor:
    """A lazy view over Mortgage Monitor. Select IDs, groups or original frequencies."""

    def __init__(self, series=None, *, group=None, frequency=None):
        self._series = _items(series, "series")
        self._groups = _groups(group)
        self._frequency = _frequency(frequency)

    def _select(self, series, group, frequency, timeout, refresh, cache):
        ids = self._series if series is None else _items(series, "series")
        groups = self._groups if group is None else _groups(group)
        freq = self._frequency if frequency is None else _frequency(frequency)
        ids = sorted(METRIC_IDS) if ids is None else ids
        unknown = set(ids).difference(METRIC_IDS)
        if unknown:
            raise ValueError(f"Unknown metric IDs: {', '.join(sorted(unknown))}; see Monitor().catalog()")
        snapshot = get_snapshot(_read_workbook, refresh=refresh, cache=cache, timeout=timeout)
        catalog = snapshot.catalog.loc[list(ids)]
        if groups is not None:
            catalog = catalog[catalog['group'].isin(groups)]
        if freq is not None:
            catalog = catalog[catalog['frequency'].eq(freq)]
        if catalog.empty:
            raise ValueError("No indicators match the selected IDs, groups and frequency")
        return snapshot, catalog

    def catalog(self, *, series=None, group=None, frequency=None, timeout=90, refresh=False, cache=True):
        """Indicator IDs, English names, units, sources and coverage including recorded blanks."""
        _, catalog = self._select(series, group, frequency, timeout, refresh, cache)
        return catalog.copy()

    def overview(self, *, series=None, group=None, frequency=None, timeout=90, refresh=False, cache=True):
        """Summarise source records and non-missing values by group and frequency."""
        catalog = self.catalog(series=series, group=group, frequency=frequency,
                               timeout=timeout, refresh=refresh, cache=cache)
        result = catalog.groupby(['group', 'frequency'], observed=True, sort=True).agg(
            indicators=('metric_name', 'size'), records=('observations', 'sum'),
            available_values=('non_missing', 'sum'), first_date=('first_date', 'min'),
            last_date=('last_date', 'max'))
        result.attrs.update(catalog.attrs)
        return result

    def _rows(self, series, group, frequency, start, end, timeout, refresh, cache):
        first, last = _bound(start), _bound(end, end=True)
        if first and last and first > last:
            raise ValueError("start must not be after end")
        snapshot, catalog = self._select(series, group, frequency, timeout, refresh, cache)
        values = [_slice_dates(snapshot.values[metric], first, last) for metric in catalog.index]
        return snapshot, catalog, values

    def history(self, *, series=None, group=None, frequency=None, start=None, end=None,
                labels='name', timeout=90, refresh=False, cache=True):
        """Return numeric indicator columns on a DatetimeIndex. Date bounds are inclusive."""
        import pandas as pd

        if labels not in ('name', 'id'):
            raise ValueError("labels must be 'name' or 'id'")
        _, catalog, values = self._rows(series, group, frequency, start, end, timeout, refresh, cache)
        result = pd.concat(values, axis=1).sort_index().copy()
        result.columns = catalog.index.tolist() if labels == 'id' else catalog.metric_name.tolist()
        fields = ['metric_name', 'unit', 'frequency', 'sources', 'source_urls', 'group']
        result.attrs['series'] = {
            label: {'metric_id': metric, **row} for label, (metric, row) in
            zip(result.columns, catalog[fields].to_dict('index').items())
        }
        result.attrs.update(catalog.attrs)
        return result

    def observations(self, *, series=None, group=None, frequency=None, start=None, end=None,
                     timeout=90, refresh=False, cache=True):
        """Long-form source records, with original periods, units, estimate flags and source fields."""
        import pandas as pd

        snapshot, catalog, values = self._rows(series, group, frequency, start, end, timeout, refresh, cache)
        frames = []
        for metric, column in zip(catalog.index, values):
            meta = catalog.loc[metric]
            frame = column.rename('value').rename_axis('date').reset_index()
            frame['metric_id'] = metric
            frame['metric_name'] = meta.metric_name
            frame['period'] = frame.date.dt.strftime('%Y-%m' if meta.frequency == 'M' else '%Y-%m-%d')
            frame['frequency'] = meta.frequency
            frame['unit'] = meta.unit
            frame['source_name'] = meta.sources
            frame['source_url'] = meta.source_urls
            frame['source_table'] = meta.source_table
            frame['source_field'] = meta.source_field
            frame['note'] = NOTES.get(metric, '')
            frame['status'] = 'Published'
            frame['flags'] = ''
            if metric in ESTIMATE_IDS:
                frame['status'] = 'Estimate'
                frame['flags'] = 'MODEL_ESTIMATE'
                if metric == 'monitor_nonbank_residual_count':
                    frame['flags'] += ';REGISTRATION_LAG_ASSUMED_1_MONTH'
                    frame.loc[frame.value.lt(0), 'flags'] += ';NEGATIVE_RESIDUAL'
            elif metric == 'monitor_registration_total_count':
                frame['status'] = 'Calculated'
            missing = frame.value.isna()
            frame.loc[missing, 'status'] = 'Missing'
            if metric in ESTIMATE_IDS:
                frame.loc[missing, 'flags'] += ';MISSING_INPUT'
            else:
                frame.loc[missing, 'flags'] = 'SOURCE_BLANK'
            frame['checked_at'] = snapshot.checked_at
            frame['source_checked_at'] = pd.NaT
            frames.append(frame)
        fields = ['metric_id', 'metric_name', 'period', 'date', 'frequency', 'value', 'unit', 'status', 'flags',
                  'source_name', 'source_url', 'source_table', 'source_field', 'note', 'checked_at', 'source_checked_at']
        result = pd.concat(frames, ignore_index=True)[fields]
        result.attrs.update(catalog.attrs)
        return result
