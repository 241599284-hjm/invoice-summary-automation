# Invoice Summary Automation

![Python](https://img.shields.io/badge/python-3.10%2B-blue)
![Version](https://img.shields.io/badge/version-0.1.0-blue)
![License: MIT](https://img.shields.io/badge/license-MIT-green)

A small Python automation tool that turns an invoice CSV export into a
formatted Excel summary with outstanding balances and an overdue-invoice list.
This is a **portfolio sample project** built with fictional data to demonstrate
date handling, aggregation, and Excel reporting with pandas and openpyxl.

## The problem it solves

Freelancers and small businesses often track invoices in a spreadsheet or
export them from a billing tool, then manually work out who still owes what
and which invoices are overdue. This script computes balances and overdue
status as of any date and produces a ready-to-read workbook — useful for
month-end closing and payment follow-ups.

## What it does

- Reads invoices with issue/due dates, amounts, amounts paid, and status
- Tolerates the messy formatting real exports contain (see
  [Input format](#input-format)): mixed date formats, `$1,533.19`-style
  amounts, blank `amount_paid` cells, `PAID` / `paid` / `Partially paid`
  status spellings, stray whitespace, and blank lines
- Computes outstanding balance and days overdue per invoice
- Summarizes billed / paid / outstanding by client and by month
- Lists overdue invoices sorted by days overdue, highlighted in red
- Supports an explicit "as of" date so reports are reproducible

## Input / output

- **Input:** a CSV with columns `invoice_id, client, issue_date, due_date,
  amount, amount_paid, status` (see `sample_data/invoices.csv` — all data is
  fictional, and deliberately formatted the messy way real exports are)
- **Output:** `output/invoice_summary.xlsx` with five sheets:
  - `Summary` — totals, overdue count/amount, largest outstanding client
  - `By Client` — billed / paid / outstanding per client
  - `By Month` — billed / paid / outstanding per issue month
  - `Overdue Invoices` — unpaid past-due invoices, most overdue first
  - `All Invoices` — every invoice with balance and days overdue

### Example result (bundled sample data, as of 2026-12-31)

Actual output of
`python invoice_summary.py sample_data/invoices.csv output/invoice_summary.xlsx 2026-12-31`:

```
Input : sample_data/invoices.csv (48 invoices, as of 2026-12-31)
Output: output/invoice_summary.xlsx
Outstanding: $51,936.41 | Overdue: 19 invoices, $42,257.90
```

## Run it with Python

```bash
pip install -r requirements.txt
python invoice_summary.py                                  # sample data, as of today
python invoice_summary.py in.csv out.xlsx 2026-12-31       # explicit as-of date
python invoice_summary.py --version
```

## Configuration / parameters

All parameters are optional positional arguments:

| Argument | Default | Meaning |
|---|---|---|
| `input.csv` | `sample_data/invoices.csv` (next to the script/.exe first, then the bundled copy) | Invoice export to read |
| `output.xlsx` | `output/invoice_summary.xlsx` | Workbook to write; parent folders are created |
| `as_of_date` | today | `YYYY-MM-DD` date the overdue calculation is made as of |
| `--version` | — | Print the version and exit |

## Input format

One row per invoice, with these columns (extra columns are ignored):

| Column | Notes |
|---|---|
| `invoice_id` | Any unique ID, e.g. `INV-2026-1021` |
| `client` | Client name; surrounding whitespace is trimmed |
| `issue_date`, `due_date` | `2026-09-05`, `09/05/2026` (month first), `5 Sep 2026`, and `2026/09/05` are all accepted, even mixed in one file |
| `amount`, `amount_paid` | Plain numbers or strings like `$1,533.19`, `1,533.19 USD`; blank `amount_paid` means nothing paid yet; `(120.00)` is read as a negative (credit) |
| `status` | `Paid` / `Unpaid` / `Partially Paid` in any capitalisation |

Rows with a missing `invoice_id` or an unparseable date are skipped with a
`WARNING:` line on stderr instead of aborting the run; a file missing a
required column fails with a clear error. Note the `status` column is
displayed (normalised) but the overdue calculation itself is derived from
balance + due date, so a stale status in the export cannot hide an overdue
invoice.

## Project structure

```
invoice-summary-automation/
├── invoice_summary.py        # the whole tool (single file)
├── sample_data/
│   └── invoices.csv          # 48 fictional invoices, messy formatting included
├── output/
│   └── invoice_summary.xlsx  # generated example report (regenerable)
├── tests/
│   ├── conftest.py
│   └── test_invoice_summary.py
├── requirements.txt          # pandas, openpyxl
├── requirements-dev.txt      # + pytest
├── invoice_summary.spec      # PyInstaller packaging
├── build_exe.bat             # one-click Windows .exe build
├── .github/workflows/build-exe.yml
├── CHANGELOG.md
└── LICENSE
```

## Tests

```bash
pip install -r requirements-dev.txt
python -m pytest tests/ -q
```

The suite (25 tests) runs fully offline and never modifies `sample_data/` —
fixtures are written to pytest temp directories. It covers money/status
parsing, dirty-format loading, overdue edge cases (due today, overpayment,
unparseable dates), aggregation, workbook generation, and a check that the
bundled sample still produces the numbers in the example above.

## Run it as a Windows .exe (no Python needed)

If a prebuilt `InvoiceSummary.exe` is provided (for example from the GitHub
Actions artifact or a release download), just double-click it:

- With no setup, it runs on the bundled sample data (as of today) and writes
  `output/invoice_summary.xlsx` next to the .exe.
- To summarize your own invoices, create a `sample_data` folder next to the
  .exe and put your file in it as `invoices.csv`, then double-click again. A
  file next to the .exe always takes priority over the bundled sample.
- You can also run it from a terminal, e.g.
  `InvoiceSummary.exe in.csv out.xlsx 2026-12-31`
- The console window stays open when double-clicked so you can read the result
  or any error message.

## Build the .exe yourself (developers, Windows)

PyInstaller cannot cross-compile, so the .exe must be built on Windows:

- **Easiest:** double-click `build_exe.bat` (requires Python 3.10+). It
  installs dependencies and produces `dist\InvoiceSummary.exe`.
- **Manually:**
  ```bat
  pip install -r requirements.txt pyinstaller
  pyinstaller --clean --noconfirm invoice_summary.spec
  ```
- **GitHub Actions:** `.github/workflows/build-exe.yml` builds the .exe on a
  `windows-latest` runner and uploads it as a downloadable artifact. Note the
  workflow file must sit at the repository root, i.e. this project folder
  should be the root of its GitHub repository.

## FAQ / limitations

- **Which date format wins for `09/05/2026`?** Slash dates are read
  month-first (US style): September 5. If your export is day-first, convert
  it to ISO (`2026-09-05`) first — ISO dates are never ambiguous.
- **Multiple currencies?** Not supported. Currency symbols/codes are
  stripped, not converted, and everything is summed as one currency
  (displayed as `$`). Split multi-currency exports into one file per
  currency.
- **Tax, discounts, line items?** Out of scope — the input is one row per
  invoice with final amounts. Credit notes work if entered as negative
  amounts.
- **Excel input instead of CSV?** Not yet (see roadmap). Save the sheet as
  CSV first; most billing tools export CSV directly.
- **Why is an invoice "overdue" when its status says Paid?** Overdue is
  computed from balance and due date, not the status text — that usually
  means `amount_paid` in the export is incomplete.

## Roadmap

Not implemented yet, in rough priority order:

- [ ] Read `.xlsx` input directly, not just CSV
- [ ] Aging buckets (1–30 / 31–60 / 61–90 / 90+ days) on the Summary sheet
- [ ] Per-currency grouping instead of stripping symbols
- [ ] Optional reminder-email drafts for overdue invoices

## Tech

Python 3.10+, pandas, openpyxl. Single-file .exe packaging via PyInstaller
(`invoice_summary.spec`). See [CHANGELOG.md](CHANGELOG.md) for release
history.

## License

MIT — see [LICENSE](LICENSE).
