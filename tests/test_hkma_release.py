import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path
from unittest.mock import patch

import update_mortgage_data as updater


# Numeric rows from the HKMA's 30 November 2026 survey annex, pages 1 and 2.
PAGE_ONE = """Residential Mortgage Survey
Results of Survey for October 2026
(Value in HK$ million)
Oct 2026  Sep 2026
1. New applications received during the month
a. Number 7,247 7,560
2. New loans approved during the month
a. Value 30,594 31,835
b. Number 5,901 6,240
c. Average size 5.18 5.10
g. Type of property transaction
Value
- Primary market 9,955 8,452
- Secondary market 13,875 14,443
- Refinancing 6,764 8,940
Number
- Primary market 1,794 1,499
- Secondary market 2,812 2,974
- Refinancing 1,295 1,767
h. New loans approved during the month but not yet drawn
- Value 28,968 29,669
- Number 5,581 5,809
3. New loans drawn down during the month
a. Value 19,194 25,291
b. Number 3,743 4,788"""
PAGE_TWO = """(Value in HK$ million)
Oct 2026  Sep 2026
4. Outstanding loans
a. Value 1,979,793 1,980,257
5. Loans written off"""

OCTOBER_TITLE = 'Residential Mortgage Survey Results for October 2026'
RELEASE = '/eng/news-and-media/press-releases/2026/11/20261130-5/'
PDF = '/media/eng/doc/key-information/press-release/2026/20261130e5a1.pdf'


class HKMASurveyReleaseTests(unittest.TestCase):
    def test_both_explicit_months_all_fields(self):
        rows = updater.parse_hkma_annex([PAGE_ONE, PAGE_TWO], '2026-10')
        self.assertEqual(rows['2026-10'], {
            '新申请宗数': 7247, '新批出宗数': 5901, '新批出金额_HK$Mn': 30594,
            '一手宗数': 1794, '二手宗数': 2812, '转按宗数': 1295,
            '一手金额_HK$Mn': 9955, '二手金额_HK$Mn': 13875, '转按金额_HK$Mn': 6764,
            '新取用宗数': 3743, '新取用金额_HK$Mn': 19194, '平均贷款额_HK$Mn': 5.18,
            '未偿还总额_HK$Mn': 1979793,
        })
        self.assertEqual(len(rows['2026-09']), 13)
        self.assertEqual(rows['2026-09']['未偿还总额_HK$Mn'], 1980257)
        self.assertEqual(rows['2026-09']['新取用宗数'], 4788)

    def test_january_requires_previous_december_column(self):
        pages = [page.replace('October 2026', 'January 2026')
                     .replace('Oct 2026  Sep 2026', 'Jan 2026  Dec 2025')
                 for page in (PAGE_ONE, PAGE_TWO)]
        rows = updater.parse_hkma_annex(pages, '2026-01')
        self.assertEqual(set(rows), {'2026-01', '2025-12'})

    def test_new_release_then_revised_bulletin_and_feedback(self):
        annex = updater.parse_hkma_annex([PAGE_ONE, PAGE_TWO], '2026-10')
        report = {'period': '2026-10', 'published': '2026-11-30'}
        history = {'2026-08': {'新取用宗数': 6233}, '2026-09': annex['2026-09']}
        # Simulate T0307 first lagging by a month and then publishing a revised October figure.
        revised = dict(annex['2026-10'], 新取用宗数=3744)
        next_bulletin = {**history, '2026-10': revised}
        with (tempfile.TemporaryDirectory() as folder,
              patch.object(updater, 'BASE', Path(folder)),
              patch.object(updater, 'HKMA_CHECK', {}),
              patch.object(updater, 'HKMA_FRESH_ROWS', {}),
              patch.object(updater, 'http_get', return_value=b'official workbook'),
              patch.object(updater, 'read_hkma_bulletin', side_effect=[history, next_bulletin]),
              patch.object(updater, 'fetch_hkma_release', return_value=(annex, report))):
            combined = updater.fetch_hkma()
            self.assertEqual(combined, {**history, '2026-10': annex['2026-10']})
            self.assertEqual(updater.HKMA_CHECK['supplemented_periods'], ['2026-10'])
            self.assertEqual(updater.HKMA_FRESH_ROWS['2026-10']['新取用宗数'], 3743)
            status = updater.update_feedback({'HKMA': history}, {'HKMA': combined},
                                             {'HKMA': updater.HKMA_FRESH_ROWS}, datetime(2026, 12, 4))['HKMA']
            self.assertEqual(status['target'], '2026-10')
            self.assertEqual(status['new_periods'], 1)
            self.assertFalse(status['target_missing'])
            self.assertFalse(status['fresh_target_missing'])

            combined = updater.fetch_hkma()
            self.assertEqual(combined, next_bulletin)
            self.assertEqual(updater.HKMA_FRESH_ROWS['2026-10']['新取用宗数'], 3744)
            self.assertEqual(updater.HKMA_CHECK['supplemented_periods'], [])
            self.assertEqual(updater.HKMA_CHECK['overlapping_field_differences'], {'2026-10': ['新取用宗数']})

    def test_rejects_changed_layout_or_values(self):
        changes = [
            (0, 'October 2026', 'September 2026'),
            (0, 'HK$ million', 'HK$ billion'),
            (1, 'Oct 2026  Sep 2026', 'Sep 2026  Oct 2026'),
            (0, 'g. Type of property transaction\nValue', 'g. Type of property transaction\nNumber'),
            (0, 'b. Number 3,743 4,788', 'b. Number 3.7 4,788'),
            (0, 'c. Average size 5.18 5.10', 'c. Average size 5.18 *'),
            (0, 'b. Number 3,743 4,788', 'b. Number 3,743 4,788\nb. Number 3,743 4,788'),
            (0, '1,295 1,767', '1,295 1,867'),
        ]
        for i, original, replacement in changes:
            with self.subTest(replacement=replacement), self.assertRaises(ValueError):
                pages = [PAGE_ONE, PAGE_TWO]
                pages[i] = pages[i].replace(original, replacement)
                updater.parse_hkma_annex(pages, '2026-10')

    def test_catalog_uses_dated_published_release_as_of_requested_day(self):
        catalog = f'<a href="{RELEASE}">{OCTOBER_TITLE}</a>' + (
            '<a href="/eng/news-and-media/press-releases/2026/12/20261231-3/">'
            'Residential Mortgage Survey Results for November 2026</a>')
        landing = (f'<h3 class="press-release-title">{OCTOBER_TITLE}</h3>'
                   f'<meta name="date" content="2026-11-30T00:00:00+08:00"><a href="{PDF}">Annex</a>')
        with patch.object(updater, 'http_get', side_effect=[catalog, landing]):
            report = updater.discover_hkma_release(date(2026, 12, 4))
        self.assertEqual(report['period'], '2026-10')
        self.assertEqual(report['published'], '2026-11-30')
        self.assertEqual(report['annex_url'], 'https://www.hkma.gov.hk' + PDF)
        with patch.object(updater, 'http_get', return_value=catalog), self.assertRaises(ValueError):
            updater.discover_hkma_release(date(2026, 11, 29))
        for wrong_page in [landing.replace('October', 'September'), landing.replace('2026-11-30T', '2026-11-29T'),
                           landing.replace(PDF, 'https://example.org/file.pdf')]:
            with self.subTest(page=wrong_page), patch.object(updater, 'http_get', side_effect=[catalog, wrong_page]), self.assertRaises(ValueError):
                updater.discover_hkma_release(date(2026, 12, 4))
