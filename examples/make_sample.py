#!/usr/bin/env python3
"""Create a small messy sample workbook to try excel_cleaner on.

Usage:
    python3 examples/make_sample.py [output_path]

Defaults to writing messy_sample.xlsx next to this script. The sample has
8 data rows: 1 empty row and 2 rows that become duplicates once extra
spaces are trimmed, so cleaning it leaves 5 data rows.
"""

import sys
from pathlib import Path

from openpyxl import Workbook


def make_sample(path):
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


if __name__ == "__main__":
    output = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name("messy_sample.xlsx")
    make_sample(output)
    print(f"Sample written to: {output}")
