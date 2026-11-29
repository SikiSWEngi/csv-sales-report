import csv
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from aggregate import generate_report


class ReportTest(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.root = Path(self.directory.name)
        self.csv = self.root / "sales.csv"
        with self.csv.open("w", encoding="utf-8-sig", newline="") as file:
            writer = csv.writer(file)
            writer.writerow(["日付", "注文ID", "店舗", "商品名", "カテゴリ", "数量", "単価"])
            writer.writerow(["2026-06-01", "A1", "渋谷店", "商品", "食品", "2", "100"])

    def test_multiple_inputs_and_duplicate_review(self):
        second = self.root / "other.csv"
        second.write_bytes(self.csv.read_bytes())
        report = generate_report([self.csv, second], self.root / "report.xlsx")
        self.assertEqual(report.detail_count, 2)
        self.assertEqual(report.sales_total, 400)
        self.assertTrue(report.needs_review)
        workbook = load_workbook(report.output)
        self.assertEqual(workbook["要確認"]["C2"].value, "重複候補")
        self.assertEqual(len(workbook["店舗別"]._charts), 1)

    def test_no_valid_rows_creates_error_report(self):
        self.csv.write_text("日付,注文ID,店舗,商品名,カテゴリ,数量,単価\n", encoding="utf-8")
        report = generate_report([self.csv], self.root / "report.xlsx")
        self.assertEqual(report.detail_count, 0)
        self.assertEqual(report.output.name, "report_import_errors.xlsx")
        self.assertTrue(report.output.exists())
        self.assertFalse((self.root / "report.xlsx").exists())

    def test_invalid_output_does_not_overwrite_input(self):
        with self.assertRaises(ValueError):
            generate_report([self.csv], self.csv)
        self.assertTrue(self.csv.exists())

    def test_cli_still_writes_report(self):
        output = self.root / "cli.xlsx"
        subprocess.run(
            [sys.executable, str(Path(__file__).with_name("aggregate.py")), str(self.csv), "-o", str(output)],
            check=True, capture_output=True, text=True,
        )
        self.assertTrue(output.exists())

    def test_cli_reports_missing_file(self):
        output = self.root / "cli.xlsx"
        result = subprocess.run(
            [sys.executable, str(Path(__file__).with_name("aggregate.py")), str(self.root / "missing.csv"), "-o", str(output)],
            capture_output=True, text=True,
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("集計できる明細がありません", result.stderr)
        self.assertTrue((self.root / "cli_import_errors.xlsx").exists())


if __name__ == "__main__":
    unittest.main()
