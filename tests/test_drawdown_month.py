"""Regression checks for dating the mortgage residual by the HKMA drawdown month."""
import calendar
from datetime import date, timedelta
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

import update_mortgage_data as updater


def legacy_workbook(path):
    book = Workbook()
    registrations = book.active
    registrations.title = "中原按揭"
    registrations.append(updater.SOURCE_HEADERS[registrations.title])
    for row in [
        ("2025-12", 10, 2),
        ("2026-01", 70, 6),
        ("2026-02", 0, 0),
        ("2026-03", None, 3),
        ("2026-04", 8, 2),
    ]:
        registrations.append(row)
    bank = book.create_sheet("HKMA")
    bank.append(updater.SOURCE_HEADERS["HKMA"])
    # Approvals split (2 + 3) / 10 gives a 50% purchase share.
    for month, draws in [("2025-11", 0), ("2025-12", 80), ("2026-01", 30),
                         ("2026-02", 20), ("2026-03", None), ("2026-04", 10)]:
        bank.append((month, 40, 10, 100, 2, 3, 5, 20, 30, 50, draws))
    registry = book.create_sheet("土地注册处")
    registry.append(updater.SOURCE_HEADERS[registry.title])
    sheet = book.create_sheet("非银行")
    sheet.append(("Date", "非银行贷款宗数", "真实买卖总数"))
    # The old December residual used November's bank cell, while C3 was December.
    sheet.append(("2025-11", None, "=(HKMA!E2+HKMA!F2)/HKMA!C2*HKMA!K2"))
    sheet.append(("2025-12", "=SUM(中原按揭!B2:C2)-C2", "=(HKMA!E3+HKMA!F3)/HKMA!C3*HKMA!K3"))
    sheet["E7"], sheet["F7"] = "Notes:", "Estimation Result"
    book.save(path)
    book.close()


def sheet_values(path, names, *, formulas=False):
    book = load_workbook(path, read_only=True, data_only=not formulas)
    try:
        return {name: list(book[name].values) for name in names}
    finally:
        book.close()


class DrawdownMonthTests(unittest.TestCase):
    def test_legacy_migration_and_repeat_refresh_preserve_calendar_and_missingness(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "hk_mortgage_data.xlsx"
            legacy_workbook(path)
            unchanged = sheet_values(path, ["HKMA", "中原按揭", "土地注册处"])
            updater.recalculate_existing(path)
            first = sheet_values(path, ["非银行"])["非银行"]
            monthly = {row[0]: row[1:4] for row in first[1:] if row[0]}
            self.assertEqual(monthly["2025-11"], (12, 0, "2025-12"))
            self.assertEqual(monthly["2025-12"], (36, 40, "2026-01"))
            self.assertEqual(monthly["2026-01"], (-15, 15, "2026-02"))
            self.assertIsNone(monthly["2026-02"][0])   # Missing completed registrations.
            self.assertIsNone(monthly["2026-03"][0])   # Missing drawdowns.
            self.assertIsNone(monthly["2026-03"][1])
            self.assertEqual(monthly["2026-04"], (None, 5, None))  # May has not arrived.
            self.assertEqual(first[6][4:6], ("Notes:", "Estimation Result"))

            formulas = sheet_values(path, ["非银行"], formulas=True)["非银行"]
            december_index = next(i for i, row in enumerate(formulas) if row[0] == "2025-12")
            # Check Excel's actual references as well as the saved numeric caches:
            # January registrations (row 3) minus December bank purchases (same row).
            self.assertEqual(formulas[december_index][1], f"=SUM(中原按揭!B3:C3)-C{december_index + 1}")
            self.assertEqual(formulas[december_index][2], "=(HKMA!E3+HKMA!F3)/HKMA!C3*HKMA!K3")

            # Exercise the standard collection writer on an already migrated workbook.
            updater.write_xlsx({}, {}, {}, path)
            self.assertEqual(sheet_values(path, unchanged), unchanged)
            self.assertEqual(sheet_values(path, ["非银行"])["非银行"], first)
            self.assertEqual(sheet_values(path, ["非银行"], formulas=True)["非银行"], formulas)

            # May's registrations arrive before the May HKMA survey. Only April gets filled.
            updater.write_xlsx({"2026-05": {"现楼按揭宗数": 1, "楼花按揭宗数": 4}}, {}, {}, path)
            extended = sheet_values(path, ["非银行"])["非银行"]
            new_monthly = {row[0]: row[1:4] for row in extended[1:] if row[0]}
            self.assertEqual(new_monthly.pop("2026-04"), (0, 5, "2026-05"))
            self.assertEqual(new_monthly, {k: v for k, v in monthly.items() if k != "2026-04"})

    def test_published_residuals_reconcile_to_same_month_bank_and_next_month_registrations(self):
        source = Path(__file__).resolve().parents[1] / "hk_mortgage_data.xlsx"
        series = updater.dashboard_snapshot(source)["series"]
        bank = {row[0]: row for row in series["bank"]}
        registrations = {row[0]: row for row in series["registrations"]}
        output = {row[0]: row for row in series["nonbank"]}
        self.assertEqual(set(output), set(bank))
        for month, b in bank.items():
            with self.subTest(month=month):
                first = date.fromisoformat(month + "-01")
                month_days = calendar.monthrange(first.year, first.month)[1]
                following = (first + timedelta(days=month_days)).strftime("%Y-%m")
                _, residual, purchases, registration_month = output[month]
                next_registration = registrations.get(following)
                self.assertEqual(registration_month, following if next_registration else None)
                if any(b[i] is None for i in (2, 4, 5, 10)) or b[2] == 0:
                    self.assertIsNone(purchases)
                    self.assertIsNone(residual)
                    continue
                expected_bank = b[10] * (b[4] + b[5]) / b[2]
                self.assertAlmostEqual(purchases, expected_bank)
                if not next_registration or None in next_registration[1:3]:
                    self.assertIsNone(residual)
                else:
                    self.assertAlmostEqual(residual, sum(next_registration[1:3]) - expected_bank)
