# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.1.0] - 2026-12-23

### Added

- Initial release as a portfolio sample project with fictional data.
- Reads an invoice CSV export and writes a formatted Excel workbook with
  Summary, By Client, By Month, Overdue Invoices, and All Invoices sheets.
- Computes outstanding balance and days overdue as of a configurable date,
  so month-end reports are reproducible.
- Tolerates messy real-world exports: mixed date formats, currency symbols
  and thousands separators in amounts, blank `amount_paid` cells,
  inconsistent status capitalisation, stray whitespace, and blank lines.
  Rows with unparseable dates are skipped with a warning.
- Bundled fictional sample data (48 invoices) and the generated example
  workbook under `output/`.
- Offline pytest suite covering parsing, overdue logic, aggregation, and
  workbook generation.
- Windows `.exe` packaging via PyInstaller (`invoice_summary.spec`,
  `build_exe.bat`, and a GitHub Actions build workflow).
