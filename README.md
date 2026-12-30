# excel-data-cleaner

A small Python command-line tool that cleans up messy `.xlsx` files.

It is meant for the kind of spreadsheet you receive from someone else:
headers with inconsistent spacing and capitalization, text cells padded
with extra spaces, blank rows in the middle of the data, and the same row
pasted in twice.

## Features

- Trims leading/trailing whitespace from text cells and collapses repeated
  spaces inside them.
- Normalizes the header row to lowercase words joined by underscores
  (for example, `"  Full   Name "` becomes `full_name`).
- Removes fully empty rows.
- Removes duplicate data rows, keeping the first occurrence
  (can be turned off with `--no-dedupe`).
- Cleans every sheet in the workbook.
- Prints a short summary: rows in, rows out, empty rows removed, and
  duplicates removed, per sheet and in total.
- Optional contact cleaning (`--clean-contacts`): email columns are
  trimmed and lowercased, and Indian phone numbers are normalized to
  `+91XXXXXXXXXX` form. Invalid emails/numbers are kept as they are and
  counted in the summary — nothing is silently deleted.

## Requirements

- Python 3.9 or newer
- [openpyxl](https://openpyxl.readthedocs.io/) (see `requirements.txt`)

## Installation

```bash
git clone https://github.com/Rajshaw91/excel-data-cleaner.git
cd excel-data-cleaner
pip install -r requirements.txt
```

## Usage

```bash
python3 excel_cleaner.py input.xlsx -o output.xlsx
```

Options:

- `-o`, `--output` — where to write the cleaned file. If omitted, the tool
  writes `cleaned_<input name>` next to the input file.
- `--no-dedupe` — keep duplicate rows instead of removing them.
- `--clean-contacts` — also clean email and phone columns. Columns are
  detected from headers containing words like `email`, `mail`, `phone`,
  `mobile` or `contact`. Emails are trimmed and lowercased. Phone numbers
  have spaces, dashes, brackets and dots removed, and Indian numbers
  (10 digits, or starting with `0` or `91`) are written as
  `+91XXXXXXXXXX`. Values that do not look like a valid email or phone
  number are left unchanged and counted as invalid in the summary.
- `--email-column NAME` / `--phone-column NAME` — name a specific header
  as an email or phone column (repeatable), for headers the automatic
  detection would miss. Using either flag turns on contact cleaning for
  that column.

Contact cleaning example:

```bash
python3 excel_cleaner.py customers.xlsx -o cleaned.xlsx --clean-contacts
```

```text
Sheet 'Customers': 3 data rows in, 3 out (0 empty removed, 0 duplicates removed)
Total: 3 data rows in, 3 out (0 empty removed, 0 duplicates removed)
Contacts: 1 email cleaned, 1 invalid; 2 phones cleaned, 1 invalid
Cleaned file written to: cleaned.xlsx
```

For example, `"  Aarav.Sharma@Example.COM "` becomes
`aarav.sharma@example.com`, and `"+91 98765-43210"`, `"098765 43211"` and
`"98765 43212"` all become `+91` followed by the 10-digit number.

Example run:

```text
$ python3 excel_cleaner.py examples/messy_sample.xlsx -o cleaned.xlsx
Sheet 'Customers': 8 data rows in, 5 out (1 empty removed, 2 duplicates removed)
Total: 8 data rows in, 5 out (1 empty removed, 2 duplicates removed)
Cleaned file written to: cleaned.xlsx
```

To generate the sample file used above:

```bash
python3 examples/make_sample.py
```

## How it works

The first row of each sheet is treated as the header. Data rows are cleaned
cell by cell, then empty rows are dropped, then duplicates are removed
(after cleaning, so rows that differ only by extra spaces count as
duplicates). Row order is otherwise preserved.

## Limitations

- Only cell values are copied to the output. Cell formatting, charts,
  images, and formulas (formulas are read as their last calculated values
  only if the file was saved by Excel) are not preserved.
- The header must be in the first row of each sheet.
- Columns beyond the last non-empty header cell are dropped.

## Running the tests

```bash
python3 -m unittest discover -s tests -v
```

## License

MIT — see [LICENSE](LICENSE).

## Author

Rajshaw91
