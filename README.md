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
