# DataFlow Excel Cleaner & Report Generator

[![CI](https://github.com/MuslimDev-sys/excel-data-cleaner/actions/workflows/ci.yml/badge.svg)](https://github.com/MuslimDev-sys/excel-data-cleaner/actions/workflows/ci.yml)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://www.python.org/downloads/)
[![MIT License](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

A desktop tool that cleans messy Excel and CSV files and writes a styled,
multi-sheet Excel report. The interface lets users choose cleaning rules,
watch progress, and open the finished workbook folder in one click.

## Overview

DataFlow Excel Cleaner & Report Generator turns raw order logs, exports, and
spreadsheets into consistent data. It removes duplicate and empty rows, repairs
text and dates, fills missing numbers, and produces an executive summary of the
results.

The application uses a service-layer design:

- **Core services** read files, clean data, and write workbooks.
- **UI layer** handles layout, user input, and progress messages.
- **Background thread** runs all file work so the window stays responsive.

## Key Features

- Load `.xlsx`, `.xls`, and `.csv` files.
- CSV encoding fallback: UTF-8, UTF-8 with BOM, then Latin-1.
- Clean column names: trim spaces, collapse repeated spaces, and fix blank headers.
- Trim leading, trailing, and repeated whitespace inside cells.
- Standardize text case while protecting IDs, codes, and date columns.
- Remove exact duplicate rows.
- Drop completely empty rows.
- Fill missing numeric values with zero.
- Parse date columns from mixed formats.
- Compute totals, averages, minimums, and maximums for numeric columns.
- Export a styled workbook with:
  - A bold navy header row and white text.
  - Frozen header row and auto-filter.
  - Zebra-striped rows and thin cell borders.
  - Auto-fitted column widths.
  - An executive summary sheet with cleaning counts and numeric statistics.
- Generate a realistic messy sample workbook in one click.
- Light and dark themes.
- Live activity log with clear error messages.

## Architecture Overview

```text
excel-data-cleaner/
├── main.py
├── requirements.txt
├── requirements-dev.txt
├── .gitignore
├── LICENSE
├── README.md
├── assets/
│   └── screenshots/
│       ├── app_ui.png
│       ├── before_after.png
│       └── executive_summary.png
├── sample_data/
│   └── create_sample_data.py
├── src/
│   ├── __init__.py
│   ├── config.py
│   ├── core/
│   │   ├── __init__.py
│   │   ├── cleaner.py
│   │   └── exporter.py
│   └── ui/
│       ├── __init__.py
│       └── app.py
└── tests/
    ├── __init__.py
    └── test_cleaner.py
```

| Layer | Module | Responsibility |
| --- | --- | --- |
| Presentation | `src/ui/app.py` | Window layout, options, progress log, theme switch |
| Service | `src/core/cleaner.py` | File loading, cleaning rules, statistics |
| Service | `src/core/exporter.py` | Workbook layout, styling, summary sheet |
| Configuration | `src/config.py` | Metadata, window size, colours, supported formats |
| Tooling | `sample_data/create_sample_data.py` | Sample messy order data |
| Tests | `tests/test_cleaner.py` | Service-layer tests for cleaning and export |

The UI imports the service layer. The service layer never imports the UI.

## Screenshots

![App UI](assets/screenshots/app_ui.png)

![Before and After](assets/screenshots/before_after.png)

![Executive Summary](assets/screenshots/executive_summary.png)

## Quick Start

Clone the repository:

```bash
git clone https://github.com/MuslimDev-sys/excel-data-cleaner.git
cd excel-data-cleaner
```

Create and activate a virtual environment:

**Windows**

```bash
python -m venv venv
venv\Scripts\activate
```

**macOS / Linux**

```bash
python -m venv venv
source venv/bin/activate
```

Install dependencies and start the app:

```bash
pip install -r requirements.txt
python main.py
```

## Using the Application

1. Click **Browse File (.xlsx / .csv)** and choose a spreadsheet.
   - Or click **Generate Sample Messy File** to create
     `sample_data/messy_orders_sample.xlsx`.
2. Select the cleaning options you need. All options are on by default.
3. Click **Clean & Export Report**.
4. Watch the progress in the **Activity log** and the four result cards.
5. Click **Open Output Folder** to open the folder with the new workbook.

Reports are saved as `outputs/<source-name>_cleaned_<timestamp>.xlsx`.

## Running Tests

Install the development dependencies:

```bash
pip install -r requirements-dev.txt
```

Run the linter and the test suite:

```bash
ruff check src tests
pytest -v
```

The tests import only the service layer, so they run on a headless machine
without a display server. The CI workflow in `.github/workflows/ci.yml` runs
the same two commands on every push and pull request to `main`.

## Output Workbook

**Cleaned Data**

- All cleaned rows and columns.
- Styled header, frozen top row, and auto-filter.
- Zebra striping, thin borders, and fitted column widths.

**Executive Summary**

- Rows before and after cleaning.
- Duplicates removed, empty rows removed, and missing values handled.
- Numeric column summary: name, sum, average, minimum, and maximum.

## Sample Data

The sample workbook contains about 60 rows with:

- Leading and trailing spaces in text and headers.
- Mixed capitalisation such as `cairo`, `CAIRO`, and `Cairo `.
- Duplicate rows and completely blank rows.
- Missing quantities, prices, and notes.
- Mixed date formats and a few real Excel date values.
- Currency-formatted price text such as `$120.50`.

Regenerate it from the command line when needed:

```bash
python sample_data/create_sample_data.py
```

## Notes

- Close any workbook with the same name before exporting again. The app uses a
  timestamped file name, so old reports are not overwritten.
- CustomTkinter uses Tkinter, which ships with standard Python installers on
  Windows and macOS. On Linux, install `python3-tk` if the window does not open.
- The app writes report files only to the `outputs/` folder. It does not change
  the source file.

## License

This project is released under the MIT License. See [LICENSE](LICENSE).
