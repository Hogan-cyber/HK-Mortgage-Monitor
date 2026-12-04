"""Regression checks for the four-column workbook and published monthly series."""
import calendar
from datetime import date, timedelta
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

import update_mortgage_data as updater


LEGACY_HEADERS = {
    1: ("Date", "非银行贷款宗数", "真实买卖总数"),
    2: ("估算放款月（HKMA）", "非银行按揭估算差额（宗）", "银行购房放款估算（宗）", "中原登记月"),
}
RAW_SHEETS = ("中原按揭", "HKMA", "土地注册处", "M3", "HSBC Prime", "HIBOR Daily")


def legacy_workbook(path, version):
    book = Workbook()
    registrations = book.active
    registrations.title = "中原按揭"
    registrations.append(updater.SOURCE_HEADERS[registrations.title])
    for row in [
        ("2016-12", 100, 1),
        ("2017-01", 70, 6),
        ("2017-02", 0, 0),
        ("2017-03", None, 3),
        ("2017-04", 8, 2),
        ("2017-06", 99, 1),  # May has no row. June cannot be paired to April.
    ]:
        registrations.append(row)
    bank = book.create_sheet("HKMA")
    bank.append(updater.SOURCE_HEADERS["HKMA"])
    # Purchase approvals (2 + 3) / 10 give a 50% estimated purchase share.
    for month, draws in [("2016-12", 80), ("2017-01", 30), ("2017-02", 0),
                         ("2017-03", None), ("2017-04", 10)]:
        bank.append((month, 40, 10, 100, 2, 3, 5, 20, 30, 50, draws))
    registry = book.create_sheet("土地注册处")
    registry.append(updater.SOURCE_HEADERS[registry.title])
    for name, headers in updater.MACRO_LAYOUT.items():
        book.create_sheet(name).append(headers)
    sheet = book.create_sheet("非银行")
    sheet.append(LEGACY_HEADERS[version])
    december = ["2016-12", None, "=(HKMA!E2+HKMA!F2)/HKMA!C2*HKMA!K2"]
    january = ["2017-01", "=SUM(中原按揭!B3:C3)-C2", "=(HKMA!E3+HKMA!F3)/HKMA!C3*HKMA!K3"]
    if version == 2:
        december[1] = "=SUM(中原按揭!B3:C3)-C2"
        january[1] = "=SUM(中原按揭!B4:C4)-C3"
        december.append("2017-01")
        january.append("2017-02")
    sheet.append(december)
    sheet.append(january)
    sheet["E7"], sheet["F7"] = "Notes:", "Estimation Result"
    sheet["F7"].fill = PatternFill("solid", fgColor="FFC000")
    book.save(path)
    book.close()


def read_sheets(path, names, *, formulas=False):
    book = load_workbook(path, read_only=True, data_only=not formulas)
    try:
        return {name: list(book[name].values) for name in names}
    finally:
        book.close()


def monthly_rows(sheet):
    return {row[0]: row[1:4] for row in sheet[1:] if row[0]}


class DrawdownMonthTests(unittest.TestCase):
    def test_both_migrations_repeated_refresh_and_sparse_inputs(self):
        for version in LEGACY_HEADERS:
            with self.subTest(version=version), tempfile.TemporaryDirectory() as directory:
                path = Path(directory) / "hk_mortgage_data.xlsx"
                legacy_workbook(path, version)
                old_bytes = path.read_bytes()
                with self.assertRaisesRegex(ValueError, "--recalculate-only"):
                    updater.dashboard_snapshot(path)
                self.assertEqual(path.read_bytes(), old_bytes)
                unchanged = read_sheets(path, RAW_SHEETS)
                updater.recalculate_existing(path)
                values = read_sheets(path, ["非银行"])["非银行"]
                formulas = read_sheets(path, ["非银行"], formulas=True)["非银行"]
                monthly = monthly_rows(values)
                self.assertEqual(monthly["2016-12"], (36, 40, None))
                self.assertEqual(monthly["2017-01"], (-15, 15, 76))
                self.assertEqual(monthly["2017-02"], (None, 0, 0))
                self.assertEqual(monthly["2017-03"], (None, None, None))
                self.assertEqual(monthly["2017-04"], (None, 5, 10))
                self.assertEqual(monthly["2017-06"], (None, None, 100))
                snapshot = updater.dashboard_snapshot(path)
                self.assertEqual(snapshot["schemaVersion"], 3)
                self.assertEqual(
                    snapshot["series"]["nonbank"],
                    [[month, *cells] for month, cells in monthly.items()],
                )
                self.assertEqual(snapshot["series"]["nonbank"][-1], ["2017-06", None, None, 100])
                self.assertEqual(values[6][4:6], ("Notes:", "Estimation Result"))

                rows = {row[0]: i for i, row in enumerate(formulas[1:], 2) if row[0]}
                dec, jan = rows["2016-12"], rows["2017-01"]
                self.assertEqual(formulas[dec - 1][1], f"=D{jan}-C{dec}")
                self.assertEqual(formulas[dec - 1][2], "=(HKMA!E2+HKMA!F2)/HKMA!C2*HKMA!K2")
                self.assertIsNone(formulas[dec - 1][3])
                self.assertEqual(formulas[jan - 1][3].replace("'", ""), "=SUM(中原按揭!B3:C3)")

                # The routine daily writer must also work with the already migrated layout.
                updater.write_xlsx({}, {}, {}, path)
                self.assertEqual(read_sheets(path, RAW_SHEETS), unchanged)
                self.assertEqual(read_sheets(path, ["非银行"])["非银行"], values)
                self.assertEqual(read_sheets(path, ["非银行"], formulas=True)["非银行"], formulas)
                book = load_workbook(path)
                try:
                    sheet = book["非银行"]
                    self.assertEqual(sheet["F7"].fill.fgColor.rgb[-6:], "FFC000")
                    self.assertEqual(sheet.cell(jan, 4).number_format, "#,##0")
                    for column in (2, 3):
                        self.assertEqual(sheet.cell(jan, column).number_format, "#,##0.00")
                finally:
                    book.close()

                # An arriving missing registration month can yield a genuine zero residual.
                updater.write_xlsx({"2017-05": {"现楼按揭宗数": 1, "楼花按揭宗数": 4}}, {}, {}, path)
                updated = monthly_rows(read_sheets(path, ["非银行"])["非银行"])
                self.assertEqual(updated["2017-04"], (0, 5, 10))
                self.assertEqual(updated["2017-05"], (None, None, 5))

    def test_workbook_history_reconciles_to_the_source_rows(self):
        # Recalculate an isolated copy, so either a pre-migration or v3 baseline works.
        source = Path(__file__).resolve().parents[1] / "hk_mortgage_data.xlsx"
        with tempfile.TemporaryDirectory() as directory:
            preview = Path(directory) / source.name
            preview.write_bytes(source.read_bytes())
            original = read_sheets(source, RAW_SHEETS)
            updater.recalculate_existing(preview)
            self.assertEqual(read_sheets(preview, RAW_SHEETS), original)
            result = read_sheets(preview, ["非银行"])["非银行"]
        bank = {row[0]: row for row in original["HKMA"][1:]}
        registrations = {row[0]: row for row in original["中原按揭"][1:]}
        output = monthly_rows(result)
        required_months = set(bank) | {m for m in registrations if m >= "2017-01"}
        self.assertTrue(required_months.issubset(output))
        for month, (residual, purchases, reg_total) in output.items():
            with self.subTest(month=month):
                raw = registrations.get(month)
                if month >= "2017-01" and raw and None not in raw[1:3]:
                    self.assertEqual(reg_total, sum(raw[1:3]))
                else:
                    self.assertIsNone(reg_total)
                b = bank.get(month)
                if not b or any(b[i] is None for i in (2, 4, 5, 10)) or not b[2]:
                    self.assertIsNone(purchases)
                    self.assertIsNone(residual)
                    continue
                expected = b[10] * (b[4] + b[5]) / b[2]
                self.assertAlmostEqual(purchases, expected)
                first = date.fromisoformat(month + "-01")
                following = (first + timedelta(days=calendar.monthrange(first.year, first.month)[1])).strftime("%Y-%m")
                next_total = output.get(following, (None, None, None))[2]
                if next_total is None:
                    self.assertIsNone(residual)
                else:
                    self.assertAlmostEqual(residual, next_total - expected)
