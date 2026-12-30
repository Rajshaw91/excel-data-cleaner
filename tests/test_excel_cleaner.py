"""Tests for excel_cleaner."""

import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from openpyxl import Workbook, load_workbook

from excel_cleaner import clean_rows, clean_workbook, normalize_header


def make_messy_workbook(path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Customers"
    sheet.append(["  Full   Name ", " City ", "Order  Amount"])
    sheet.append(["  Aarav   Sharma ", " Delhi ", 1200])
    sheet.append(["Priya Singh", " Mumbai", 850])
    sheet.append(["Aarav Sharma", "Delhi", 1200])  # duplicate after cleaning
    sheet.append([None, None, None])  # empty row
    sheet.append(["Rohan  Verma", "Jaipur ", 430])
    sheet.append(["Sneha Patel", " Pune ", 990])
    sheet.append([" Priya   Singh ", "Mumbai", 850])  # duplicate after cleaning
    sheet.append(["Karan Mehta", "Delhi", 610])
    workbook.save(path)


class NormalizeHeaderTests(unittest.TestCase):
    def test_trims_lowercases_and_underscores(self):
        self.assertEqual(normalize_header("  Full   Name "), "full_name")
        self.assertEqual(normalize_header("City"), "city")
        self.assertEqual(normalize_header(None), "")


class CleanRowsTests(unittest.TestCase):
    def test_empty_input(self):
        cleaned, stats = clean_rows([])
        self.assertEqual(cleaned, [])
        self.assertEqual(stats["rows_out"], 0)


class CleanWorkbookTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.input_path = Path(self.tmp.name) / "messy.xlsx"
        self.output_path = Path(self.tmp.name) / "cleaned.xlsx"
        make_messy_workbook(self.input_path)

    def read_output_rows(self):
        workbook = load_workbook(self.output_path)
        sheet = workbook["Customers"]
        return [list(row) for row in sheet.iter_rows(values_only=True)]

    def test_cleaning_and_summary(self):
        summary = clean_workbook(self.input_path, self.output_path)

        self.assertEqual(summary["rows_in"], 8)
        self.assertEqual(summary["rows_out"], 5)
        self.assertEqual(summary["empty_rows_removed"], 1)
        self.assertEqual(summary["duplicate_rows_removed"], 2)

        self.assertEqual(
            self.read_output_rows(),
            [
                ["full_name", "city", "order_amount"],
                ["Aarav Sharma", "Delhi", 1200],
                ["Priya Singh", "Mumbai", 850],
                ["Rohan Verma", "Jaipur", 430],
                ["Sneha Patel", "Pune", 990],
                ["Karan Mehta", "Delhi", 610],
            ],
        )

    def test_no_dedupe_keeps_duplicates(self):
        summary = clean_workbook(self.input_path, self.output_path, dedupe=False)

        self.assertEqual(summary["rows_out"], 7)
        self.assertEqual(summary["empty_rows_removed"], 1)
        self.assertEqual(summary["duplicate_rows_removed"], 0)

    def test_cli(self):
        script = Path(__file__).resolve().parent.parent / "excel_cleaner.py"
        result = subprocess.run(
            [sys.executable, str(script), str(self.input_path), "-o", str(self.output_path)],
            capture_output=True,
            text=True,
            check=True,
        )
        self.assertIn("8 data rows in, 5 out", result.stdout)
        self.assertTrue(self.output_path.is_file())


if __name__ == "__main__":
    unittest.main()


class CleanContactsTests(unittest.TestCase):
    def test_email_and_phone_cleaning(self):
        rows = [
            ["Name", "Email", "Mobile Number"],
            ["Aarav", "  Aarav.Sharma@Example.COM ", "+91 98765-43210"],
            ["Priya", "priya@example.com", "098765 43211"],
            ["Rohan", "not-an-email", "98765 43212"],
            ["Sneha", "", "(+91) 98765.43213"],
            ["Karan", "karan@example", "12345"],
            ["Meera", None, None],
        ]
        cleaned, stats = clean_rows(rows, clean_contacts=True)
        self.assertEqual(
            cleaned,
            [
                ["name", "email", "mobile_number"],
                ["Aarav", "aarav.sharma@example.com", "+919876543210"],
                ["Priya", "priya@example.com", "+919876543211"],
                ["Rohan", "not-an-email", "+919876543212"],
                ["Sneha", None, "+919876543213"],
                ["Karan", "karan@example", "12345"],
                ["Meera", None, None],
            ],
        )
        self.assertEqual(stats["emails_cleaned"], 1)
        self.assertEqual(stats["emails_invalid"], 2)
        self.assertEqual(stats["phones_cleaned"], 4)
        self.assertEqual(stats["phones_invalid"], 1)

    def test_contacts_off_by_default(self):
        rows = [
            ["Name", "Email", "Phone"],
            ["Aarav", "Aarav@Example.COM", "98765 43210"],
        ]
        cleaned, stats = clean_rows(rows)
        self.assertEqual(cleaned[1], ["Aarav", "Aarav@Example.COM", "98765 43210"])
        self.assertEqual(stats["emails_cleaned"], 0)
        self.assertEqual(stats["phones_cleaned"], 0)

    def test_explicit_columns(self):
        rows = [
            ["Name", "Reach Me", "Call On"],
            ["Aarav", "Aarav@Example.COM", "0-98765-43210"],
        ]
        cleaned, stats = clean_rows(
            rows, email_columns=["Reach Me"], phone_columns=["Call On"]
        )
        self.assertEqual(cleaned[1], ["Aarav", "aarav@example.com", "+919876543210"])
        self.assertEqual(stats["emails_invalid"], 0)
        self.assertEqual(stats["phones_invalid"], 0)

    def test_numeric_phone_cell(self):
        rows = [["Name", "Phone"], ["Aarav", 9876543210]]
        cleaned, stats = clean_rows(rows, clean_contacts=True)
        self.assertEqual(cleaned[1][1], "+919876543210")
        self.assertEqual(stats["phones_cleaned"], 1)
