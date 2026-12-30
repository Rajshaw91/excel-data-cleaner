#!/usr/bin/env python3
"""Clean messy .xlsx files from the command line.

The cleaner trims extra whitespace from text cells, normalizes the header
row, removes fully empty rows, and (by default) removes duplicate data rows.
With ``--clean-contacts`` it also normalizes email and phone columns.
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
_EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
_PHONE_SEPARATORS = re.compile(r"[\s\-().]+")

_EMAIL_HEADER_HINTS = ("email", "e_mail", "mail")
_PHONE_HEADER_HINTS = ("phone", "mobile", "contact", "whatsapp", "cell")


def clean_email(value):
    """Normalize an email cell.

    Returns ``(cleaned, is_valid)``. Empty cells return ``(None, True)``.
    Invalid addresses are returned trimmed and lowercased but otherwise
    unchanged, with ``is_valid`` False, so no data is silently dropped.
    """
    if value is None or (isinstance(value, str) and value.strip() == ""):
        return None, True
    text = clean_text(str(value)).lower()
    return text, bool(_EMAIL_RE.match(text))


def clean_phone(value):
    """Normalize an Indian phone number cell to ``+91XXXXXXXXXX`` form.

    Spaces, dashes, brackets and dots are removed. A 10-digit number, an
    11-digit number starting with ``0``, and a 12-digit number starting
    with ``91`` (with or without ``+``) are all accepted. Returns
    ``(cleaned, is_valid)``; empty cells return ``(None, True)`` and
    numbers that do not fit are returned unchanged with ``is_valid``
    False.
    """
    if value is None or (isinstance(value, str) and value.strip() == ""):
        return None, True
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = _PHONE_SEPARATORS.sub("", str(value).strip())
    digits = text[1:] if text.startswith("+") else text
    if not digits.isdigit():
        return clean_text(str(value)), False
    if len(digits) == 10:
        return "+91" + digits, True
    if len(digits) == 11 and digits.startswith("0"):
        return "+91" + digits[1:], True
    if len(digits) == 12 and digits.startswith("91"):
        return "+" + digits, True
    return clean_text(str(value)), False


def _detect_contact_columns(header, email_columns=None, phone_columns=None):
    """Return (email_indexes, phone_indexes) for a normalized header."""
    email_names = {normalize_header(name) for name in (email_columns or [])}
    phone_names = {normalize_header(name) for name in (phone_columns or [])}
    email_indexes, phone_indexes = [], []
    for index, name in enumerate(header):
        if name in email_names:
            email_indexes.append(index)
        elif name in phone_names:
            phone_indexes.append(index)
        elif any(hint in name for hint in _EMAIL_HEADER_HINTS):
            email_indexes.append(index)
        elif any(hint in name for hint in _PHONE_HEADER_HINTS):
            phone_indexes.append(index)
    return email_indexes, phone_indexes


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


def clean_rows(
    rows,
    dedupe: bool = True,
    clean_contacts: bool = False,
    email_columns=None,
    phone_columns=None,
):
    """Clean an iterable of rows.

    The first row is treated as the header. Returns ``(cleaned_rows, stats)``
    where ``cleaned_rows`` is a list of lists and ``stats`` is a dict with
    ``rows_in``, ``rows_out``, ``empty_rows_removed`` and
    ``duplicate_rows_removed`` counts. ``rows_in``/``rows_out`` count data
    rows only (the header is not included).

    When ``clean_contacts`` is true (or explicit ``email_columns`` /
    ``phone_columns`` names are given), email and phone columns are
    normalized and ``stats`` also counts ``emails_cleaned``,
    ``emails_invalid``, ``phones_cleaned`` and ``phones_invalid``.
    "Cleaned" counts values whose text changed; invalid values are kept
    as they are and only counted.
    """
    rows = [list(row) for row in rows]
    stats = {
        "rows_in": 0,
        "rows_out": 0,
        "empty_rows_removed": 0,
        "duplicate_rows_removed": 0,
        "emails_cleaned": 0,
        "emails_invalid": 0,
        "phones_cleaned": 0,
        "phones_invalid": 0,
    }
    if not rows:
        return [], stats

    header = [normalize_header(cell) for cell in rows[0]]
    # Drop trailing empty header cells so rows are not padded with blanks.
    while header and header[-1] == "":
        header.pop()
    width = len(header)
    if clean_contacts or email_columns or phone_columns:
        email_indexes, phone_indexes = _detect_contact_columns(
            header, email_columns, phone_columns
        )
    else:
        email_indexes, phone_indexes = [], []

    cleaned = [header]
    seen = set()
    for raw_row in rows[1:]:
        stats["rows_in"] += 1
        row = [clean_text(cell) for cell in raw_row[:width]]
        if len(row) < width:
            row.extend([None] * (width - len(row)))
        # Treat empty strings the same as empty cells.
        row = [None if cell == "" else cell for cell in row]

        for index in email_indexes:
            original = row[index]
            value, is_valid = clean_email(original)
            row[index] = value
            if original is not None and not is_valid:
                stats["emails_invalid"] += 1
            elif original is not None and value != original:
                stats["emails_cleaned"] += 1
        for index in phone_indexes:
            original = row[index]
            value, is_valid = clean_phone(original)
            row[index] = value
            if original is not None and not is_valid:
                stats["phones_invalid"] += 1
            elif original is not None and value != original:
                stats["phones_cleaned"] += 1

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


def clean_workbook(
    input_path,
    output_path,
    dedupe: bool = True,
    clean_contacts: bool = False,
    email_columns=None,
    phone_columns=None,
):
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
        "emails_cleaned": 0,
        "emails_invalid": 0,
        "phones_cleaned": 0,
        "phones_invalid": 0,
    }

    for sheet in source.worksheets:
        cleaned, stats = clean_rows(
            sheet.iter_rows(values_only=True),
            dedupe=dedupe,
            clean_contacts=clean_contacts,
            email_columns=email_columns,
            phone_columns=phone_columns,
        )
        target = result.create_sheet(title=sheet.title)
        for row in cleaned:
            target.append(row)
        summary["sheets"][sheet.title] = stats
        for key in (
            "rows_in",
            "rows_out",
            "empty_rows_removed",
            "duplicate_rows_removed",
            "emails_cleaned",
            "emails_invalid",
            "phones_cleaned",
            "phones_invalid",
        ):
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
    contact_keys = (
        "emails_cleaned",
        "emails_invalid",
        "phones_cleaned",
        "phones_invalid",
    )
    if any(summary.get(key) for key in contact_keys):
        def plural(count, word):
            return f"{count} {word}" + ("" if count == 1 else "s")

        lines.append(
            f"Contacts: {plural(summary['emails_cleaned'], 'email')} cleaned, "
            f"{summary['emails_invalid']} invalid; "
            f"{plural(summary['phones_cleaned'], 'phone')} cleaned, "
            f"{summary['phones_invalid']} invalid"
        )
    lines.append(f"Cleaned file written to: {output_path}")
    return "\n".join(lines)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        prog="excel_cleaner",
        description="Clean a messy .xlsx file: trim extra spaces, normalize "
        "headers, remove empty rows and duplicate rows. Optionally also "
        "clean email and phone columns with --clean-contacts.",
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
    parser.add_argument(
        "--clean-contacts",
        action="store_true",
        help="Also clean email and phone columns (detected from headers "
        "such as email, phone, mobile, contact). Emails are lowercased; "
        "Indian phone numbers are normalized to +91XXXXXXXXXX. Invalid "
        "values are kept and counted in the summary.",
    )
    parser.add_argument(
        "--email-column",
        action="append",
        default=[],
        metavar="NAME",
        help="Header name of an email column to clean (repeatable). "
        "Implies contact cleaning for that column.",
    )
    parser.add_argument(
        "--phone-column",
        action="append",
        default=[],
        metavar="NAME",
        help="Header name of a phone column to clean (repeatable). "
        "Implies contact cleaning for that column.",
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

    summary = clean_workbook(
        input_path,
        output_path,
        dedupe=not args.no_dedupe,
        clean_contacts=args.clean_contacts,
        email_columns=args.email_column,
        phone_columns=args.phone_column,
    )
    print(format_summary(summary, output_path))
    return 0


if __name__ == "__main__":
    sys.exit(main())
