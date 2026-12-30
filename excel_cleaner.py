#!/usr/bin/env python3
"""Clean messy .xlsx files from the command line.

The cleaner trims extra whitespace from text cells, normalizes the header
row, removes fully empty rows, and (by default) removes duplicate data rows.
It writes a new workbook and prints a short summary of what changed.

Only cell values are copied to the output workbook; cell formatting,
charts, and images from the source file are not preserved.
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook

_WHITESPACE = re.compile(r"\s+")


def clean_text(value):
    """Trim leading/trailing whitespace and collapse repeated spaces."""
    if isinstance(value, str):
        return _WHITESPACE.sub(" ", value).strip()
    return value


def normalize_header(value):
    """Normalize a header cell to lowercase words joined by underscores."""
    if value is None:
        return ""
    text = clean_text(str(value)).lower()
    text = _WHITESPACE.sub("_", text)
    return text.strip("_")


def _is_empty_row(row) -> bool:
    return all(cell is None or (isinstance(cell, str) and cell == "") for cell in row)


def clean_rows(rows, dedupe: bool = True):
    """Clean an iterable of rows.

    The first row is treated as the header. Returns ``(cleaned_rows, stats)``
    where ``cleaned_rows`` is a list of lists and ``stats`` is a dict with
    ``rows_in``, ``rows_out``, ``empty_rows_removed`` and
    ``duplicate_rows_removed`` counts. ``rows_in``/``rows_out`` count data
    rows only (the header is not included).
    """
    rows = [list(row) for row in rows]
    stats = {
        "rows_in": 0,
        "rows_out": 0,
        "empty_rows_removed": 0,
        "duplicate_rows_removed": 0,
    }
    if not rows:
        return [], stats

    header = [normalize_header(cell) for cell in rows[0]]
    # Drop trailing empty header cells so rows are not padded with blanks.
    while header and header[-1] == "":
        header.pop()
    width = len(header)

    cleaned = [header]
    seen = set()
    for raw_row in rows[1:]:
        stats["rows_in"] += 1
        row = [clean_text(cell) for cell in raw_row[:width]]
        if len(row) < width:
            row.extend([None] * (width - len(row)))
        # Treat empty strings the same as empty cells.
        row = [None if cell == "" else cell for cell in row]

        if _is_empty_row(row):
            stats["empty_rows_removed"] += 1
            continue
        if dedupe:
            key = tuple(row)
            if key in seen:
                stats["duplicate_rows_removed"] += 1
                continue
            seen.add(key)
        cleaned.append(row)

    stats["rows_out"] = len(cleaned) - 1
    return cleaned, stats


def clean_workbook(input_path, output_path, dedupe: bool = True):
    """Clean every sheet of ``input_path`` and write ``output_path``.

    Returns a summary dict with per-sheet stats and totals.
    """
    source = load_workbook(input_path)
    result = Workbook()
    result.remove(result.active)

    summary = {
        "sheets": {},
        "rows_in": 0,
        "rows_out": 0,
        "empty_rows_removed": 0,
        "duplicate_rows_removed": 0,
    }

    for sheet in source.worksheets:
        cleaned, stats = clean_rows(sheet.iter_rows(values_only=True), dedupe=dedupe)
        target = result.create_sheet(title=sheet.title)
        for row in cleaned:
            target.append(row)
        summary["sheets"][sheet.title] = stats
        for key in ("rows_in", "rows_out", "empty_rows_removed", "duplicate_rows_removed"):
            summary[key] += stats[key]

    result.save(output_path)
    return summary


def format_summary(summary, output_path) -> str:
    lines = []
    for title, stats in summary["sheets"].items():
        lines.append(
            f"Sheet '{title}': {stats['rows_in']} data rows in, "
            f"{stats['rows_out']} out "
            f"({stats['empty_rows_removed']} empty removed, "
            f"{stats['duplicate_rows_removed']} duplicates removed)"
        )
    lines.append(
        f"Total: {summary['rows_in']} data rows in, {summary['rows_out']} out "
        f"({summary['empty_rows_removed']} empty removed, "
        f"{summary['duplicate_rows_removed']} duplicates removed)"
    )
    lines.append(f"Cleaned file written to: {output_path}")
    return "\n".join(lines)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        prog="excel_cleaner",
        description="Clean a messy .xlsx file: trim extra spaces, normalize "
        "headers, remove empty rows and duplicate rows.",
    )
    parser.add_argument("input", help="Path to the input .xlsx file")
    parser.add_argument(
        "-o",
        "--output",
        help="Path for the cleaned .xlsx file "
        "(default: cleaned_<input name> next to the input file)",
    )
    parser.add_argument(
        "--no-dedupe",
        action="store_true",
        help="Keep duplicate rows instead of removing them",
    )
    args = parser.parse_args(argv)

    input_path = Path(args.input)
    if not input_path.is_file():
        parser.error(f"input file not found: {input_path}")
    output_path = (
        Path(args.output)
        if args.output
        else input_path.with_name(f"cleaned_{input_path.name}")
    )

    summary = clean_workbook(input_path, output_path, dedupe=not args.no_dedupe)
    print(format_summary(summary, output_path))
    return 0


if __name__ == "__main__":
    sys.exit(main())
