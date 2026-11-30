import contextlib
import io
import json
from pathlib import Path
import re
import tempfile
import unittest

from openpyxl import Workbook

import build_dashboard as dashboard


class DashboardTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.workbook = self.root / "sample.xlsx"

    def create_workbook(self, rows):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "monthly"
        sheet.append(list(dashboard.REQUIRED))
        for row in rows:
            sheet.append(row)
        workbook.save(self.workbook)
        workbook.close()

    def test_build_future_month_filters_claims_and_extends_sliders(self):
        self.create_workbook([
            ["AUT", 100, 50, 2026, 2025, "C", 2, 2028],
            ["AUT", 400, 200, 2028, 2027, "C", 2, 2028],
            ["AUT", 200, 900, 2027, 2027, "O", 2, 2028],
            ["AUT", 0, 0, 2028, 2028, "C", 2, 2028],
            ["OTHER", 999, 999, 2028, 2028, "C", 2, 2028],
        ])
        incurred, paid, period = dashboard.read_claims(self.workbook, "monthly")
        self.assertEqual(period, (2028, 2))
        self.assertEqual(len(incurred), 3)
        self.assertEqual(len(paid), 2)
        text = dashboard.render_dashboard(self.workbook, "monthly", incurred, paid, period)
        data = json.loads(re.search(
            r'<script id="dashboard-data" type="application/json">(.*?)</script>', text
        ).group(1))
        self.assertEqual(data["incurred"]["start"], 2026)
        self.assertEqual(data["incurred"]["end"], 2028)
        self.assertEqual(data["paidOccurrence"]["start"], 2025)
        self.assertEqual(data["paidOccurrence"]["end"], 2028)
        window = next(w for w in data["incurred"]["windows"]
                      if w["from"] == 2026 and w["to"] == 2028)
        self.assertEqual((window["n"], window["total"], window["median"]), (3, 700, 200))
        self.assertIn("February 2028 accounting period", text)
        self.assertIn("sample.xlsx", text)
        self.assertNotIn("__DASHBOARD_DATA__", text)

    def test_quartiles_and_loss_band_boundaries(self):
        result = dashboard.summarize([250_000, 1_000_000, 5_000_000, 10_000_000, 25_000_000, 30_000_000])
        self.assertEqual(result["bands"], [1, 1, 1, 1, 1, 1])
        self.assertEqual(result["p25"], 2_000_000)
        self.assertEqual(result["median"], 7_500_000)
        self.assertEqual(result["p75"], 21_250_000)
        self.assertAlmostEqual(result["over5share"], 65_000_000 / 71_250_000)

    def test_rejects_mixed_period_and_missing_numeric_value(self):
        self.create_workbook([
            ["AUT", 100, 50, 2026, 2025, "C", 1, 2028],
            ["AUT", 200, 100, 2027, 2027, "C", 2, 2028],
        ])
        with self.assertRaisesRegex(ValueError, "one accounting period"):
            dashboard.read_claims(self.workbook, "monthly")
        self.create_workbook([["AUT", None, 50, 2026, 2025, "C", 2, 2028]])
        with self.assertRaisesRegex(ValueError, "AO_UNL_INC_AMT"):
            dashboard.read_claims(self.workbook, "monthly")

    def test_output_is_not_overwritten_without_force(self):
        output = self.root / "out.html"
        dashboard.write_output(output, "old", False)
        with self.assertRaises(FileExistsError):
            dashboard.write_output(output, "new", False)
        self.assertEqual(output.read_text(encoding="utf-8"), "old")
        dashboard.write_output(output, "new", True)
        self.assertEqual(output.read_text(encoding="utf-8"), "new")

    def test_negative_amounts_are_excluded_with_warning(self):
        self.create_workbook([
            ["AUT", -1, -2, 2027, 2027, "C", 2, 2028],
            ["AUT", 10, 5, 2028, 2027, "C", 2, 2028],
        ])
        error = io.StringIO()
        with contextlib.redirect_stderr(error):
            incurred, paid, _ = dashboard.read_claims(self.workbook, "monthly")
        self.assertEqual((len(incurred), len(paid)), (1, 1))
        self.assertIn("excluded 1 negative incurred and 1 negative closed-paid", error.getvalue())


if __name__ == "__main__":
    unittest.main()
