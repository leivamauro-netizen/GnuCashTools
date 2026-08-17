# GnuCashTools

Python tools for generating financial reports from [GnuCash](https://www.gnucash.org/) XML data files.

Parses the GnuCash XML format directly — no GnuCash installation required at runtime.

---

## Features

- **Account position tracking** across multiple dates in a single pass (efficient O(N) traversal).
- **FIFO cost-basis calculation** for mutual fund accounts, including realized/unrealized gains.
- **Historical metrics**: market value, cost basis, cash flows, income, fees, return percentages.
- **Reports in Excel or HTML** with multi-date comparison columns (current, BoM, BoY, and custom dates).
- **Cross-platform**: runs on Windows, Linux, and macOS.
- **No Excel required**: all configuration and calendar data use plain CSV/JSON files — nothing needs Microsoft Excel or LibreOffice installed to *run* the tools (only to *view* the `.xlsx` reports they produce, and even those can be opened with any spreadsheet app, or you can just use the HTML output).

---

## Requirements

- Python 3.10 or later
- GnuCash 5.x (file format v2 XML, compressed or uncompressed)

---

## Installation

Clone the repository and install it as a package (editable mode, so any change you make to the code takes effect immediately):

```bash
git clone https://github.com/leivamauro-netizen/GnuCashTools.git
cd GnuCashTools
python -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -e .
```

This installs the project's dependencies (`pandas`, `xlsxwriter`, `python-dateutil`) and registers two commands in your virtual environment:

- `gnucash-accounts-report`
- `gnucash-portfolio-report`

Both can be run from **any directory**, no `PYTHONPATH` setup needed.

---

## Setup

1. **Create your configuration file:**

```bash
cp config_data/config.json.example config_data/config.json
```

2. **Edit `config_data/config.json`** with your actual file paths:

```json
{
    "gnucash_file": "/home/user/finances/my_book.gnucash",
    "reports_folder": "/home/user/finances/reports",
    "holidays_file": "/home/user/finances/config_data/holidays.csv"
}
```

- `gnucash_file`: path to your `.gnucash` file (compressed or plain XML).
- `reports_folder`: folder where generated reports will be saved (created automatically if missing).
- `holidays_file`: path to a CSV file with a `Holiday` header and one `DD/MM/YYYY` date per row (only required for the Portfolio Report; see below). A working sample for Argentine public holidays ships in `config_data/holidays.csv` — copy and adapt it for your own country/market.

This file is listed in `.gitignore` and never committed — it's meant to hold your own local paths.

---

## Usage

Both reports share the same positional arguments and default to today's date, level 2, HTML output:

```
<command> [output_format] [target_date] [max_level] [all_branch_level1]
```

| Argument | Default | Description |
|---|---|---|
| `output_format` | `html` | `html` or `excel` |
| `target_date` | today | Reference date. Formats: `dd/mm/yyyy`, `dd-mm-yyyy`, `yyyy-mm-dd`, `yyyy/mm/dd`, `dd.mm.yyyy` |
| `max_level` | `2` (Accounts) / `3` (Portfolio) | Maximum account hierarchy depth to display |
| `all_branch_level1` | `False` (Accounts) / `True` (Portfolio) | If `True`, includes every descendant of a qualifying level-1 account regardless of its own type (see docstring in `filter_accounts()` for a worked example) |

The report opens automatically in your default browser (HTML) or spreadsheet application (Excel).

### Account Summary Report

Balances for asset/liability/bank/mutual-fund accounts at a given date, compared against beginning-of-month and beginning-of-year snapshots.

```bash
# HTML report for today, 2 levels deep
gnucash-accounts-report

# Excel report for a specific date
gnucash-accounts-report excel 31/03/2025

# HTML report, 3 levels deep, including full account branches
gnucash-accounts-report html 30/06/2025 3 true
```

### Advanced Portfolio Report

Detailed position and performance metrics (cost basis, realized/unrealized gain, income, fees, returns) for investment accounts, with FIFO cost-basis tracking for mutual funds. Requires the holidays CSV (see below) to resolve business-day quote dates.

```bash
# HTML report for today
gnucash-portfolio-report

# Excel report for a specific date, 2 levels deep
gnucash-portfolio-report excel 31/03/2025 2
```

### Running without installing (development mode)

If you prefer not to install the package, you can run the modules directly from the project root using `-m`:

```bash
python -m gnucash_reports.accounts_report
python -m gnucash_reports.portfolio_report excel 31/03/2025
```

> Running `python gnucash_reports/accounts_report.py` directly (instead of `-m gnucash_reports.accounts_report` or the installed command) will fail with `ModuleNotFoundError`, because Python only adds the script's own folder — not the project root — to the import path.

---

## Project Structure

```
GnuCashTools/
├── pyproject.toml               # Package definition (pip install -e .)
├── requirements.txt              # Runtime dependencies
├── README.md
├── .gitignore
├── LICENSE
├── config_data/
│   ├── config.json.example       # Configuration template
│   ├── config.json               # Your local config (gitignored, not included)
│   ├── holidays.csv              # Holiday calendar sample (Argentina) — safe to version, public data
│   └── watch_list.csv            # Personal watch list — gitignored, not read by any script yet
├── common_functions/
│   ├── config.py                 # JSON config loader
│   ├── days_functions.py         # Business day and date utilities
│   ├── excel_functions.py        # Excel file helpers (open, lock check)
│   └── holidays.py               # Holiday list loader from CSV
├── gnucashxml/
│   ├── gnucashxml.py             # GnuCash XML parser (Book, Account, Transaction, Price…)
│   └── account_position.py       # Position and metrics calculator (FIFO cost basis, multi-date)
└── gnucash_reports/
    ├── report_parameters.py      # Shared CLI parsing and Excel format definitions
    ├── accounts_report.py        # Account Summary Report (Excel + HTML)
    └── portfolio_report.py       # Advanced Portfolio Report (Excel + HTML)
```

---

## Holidays File (`holidays.csv`)

Used by the Advanced Portfolio Report to resolve business-day quote dates. A plain CSV file with a single `Holiday` header column and one date per row, formatted `DD/MM/YYYY`:

```csv
Holiday
1/1/2026
25/12/2026
```

A working sample with Argentine public holidays for 2025–2026 ships in `config_data/holidays.csv`. If you're outside Argentina, replace it with your own market's holiday calendar (same format).

---

## Watch List (`watch_list.csv`)

`config_data/watch_list.csv` holds a personal list of tickers/instruments tracked outside this repository (used by an external quote-scraping script, not included here). **No script in this package currently reads this file** — it ships only because it happened to sit alongside `holidays.csv` locally. It's listed in `.gitignore` since it exposes personal portfolio composition; feel free to delete it if you don't need it, or stop ignoring it if you'd rather version it.

---

## Credits

- `gnucashxml.py` is based on the original work by  
  **Jorgen Schaefer** (Copyright © 2012, GNU GPL v3+),  
  extended in 2025 by **Mauro Leiva** to add price support and other improvements.

---

## License

GNU General Public License v3.0 — see [LICENSE](LICENSE) for details.
