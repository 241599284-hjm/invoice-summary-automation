"""Summarize an invoice CSV export into a formatted Excel workbook.

What it does
------------
- Reads invoices with issue/due dates, amounts, amounts paid, and status
- Tolerates the messy formatting real exports often contain: mixed date
  formats (``2026-09-05``, ``09/05/2026``, ``5 Sep 2026``), currency
  symbols and thousands separators in amounts (``$1,533.19``,
  ``867.60 USD``), blank ``amount_paid`` cells, inconsistent status
  capitalisation (``PAID`` / ``paid`` / ``Partially paid``), stray
  whitespace, and blank lines
- Computes outstanding balance and days overdue per invoice
- Summarizes totals by client and by month
- Lists overdue invoices (unpaid past due date) sorted by days overdue,
  with conditional-style highlighting
- Writes a formatted .xlsx with Summary, By Client, By Month,
  Overdue Invoices, and All Invoices sheets

Usage
-----
    python invoice_summary.py [input.csv] [output.xlsx] [as_of_date]

Defaults: sample_data/invoices.csv -> output/invoice_summary.xlsx,
as-of date = today. Pass an explicit date (YYYY-MM-DD) for reproducible
reports, e.g. month-end closing.
"""

import logging
import re
import sys
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

__version__ = "0.1.0"

logger = logging.getLogger(__name__)

REQUIRED_COLUMNS = ["invoice_id", "client", "issue_date", "due_date",
                    "amount", "amount_paid", "status"]

# Canonical spellings for the status values seen in real exports.
_STATUS_ALIASES = {
    "paid": "Paid",
    "unpaid": "Unpaid",
    "partially paid": "Partially Paid",
    "partial": "Partially Paid",
    "overdue": "Overdue",
    "void": "Void",
    "cancelled": "Cancelled",
    "canceled": "Cancelled",
}

_MONEY_NOISE_RE = re.compile(r"[$€£,\s]|USD|EUR|GBP", re.IGNORECASE)


def _app_dir() -> Path:
    """Folder the program lives in (the .exe folder when frozen)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _resource_dir() -> Path:
    """Folder holding bundled files (PyInstaller one-file extraction dir)."""
    return Path(getattr(sys, "_MEIPASS", _app_dir()))


BASE_DIR = _app_dir()
HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
OVERDUE_FILL = PatternFill("solid", fgColor="FCE4E4")
MONEY = '"$"#,##0.00'


def default_input() -> Path:
    """Find the default CSV: next to the program first, then bundled sample.

    If neither exists (e.g. the .exe was moved on its own), ask the user
    to type or paste a path instead of crashing.
    """
    for candidate in (BASE_DIR / "sample_data" / "invoices.csv",
                      _resource_dir() / "sample_data" / "invoices.csv"):
        if candidate.exists():
            return candidate
    entered = input("Input CSV not found. Enter the path to your "
                    "invoices CSV file: ").strip().strip('"')
    return Path(entered)


def pause_if_double_clicked() -> None:
    """Keep the console open when run by double-clicking the .exe."""
    if getattr(sys, "frozen", False) and len(sys.argv) == 1:
        try:
            input("\nPress Enter to close...")
        except EOFError:
            pass


def parse_money(value: object) -> float:
    """Parse one amount cell into a float.

    Accepts plain numbers as well as the strings real exports produce:
    ``"$1,533.19"``, ``"867.60 USD"``, ``" 423.31 "``, accounting-style
    negatives ``"(120.00)"``, and empty cells (treated as 0). Anything
    unparseable also becomes 0.0; callers that care can compare against
    the raw column. Note: currency symbols are stripped, not converted —
    all amounts are assumed to be in one currency.
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text:
        return 0.0
    negative = text.startswith("(") and text.endswith(")")
    text = _MONEY_NOISE_RE.sub("", text.strip("()"))
    try:
        amount = float(text)
    except ValueError:
        return 0.0
    return -amount if negative else amount


def normalize_status(value: object) -> str:
    """Canonicalise a status cell, e.g. ``" PARTIALLY paid "`` -> Paid form."""
    text = " ".join(str(value or "").split())
    return _STATUS_ALIASES.get(text.lower(), text.title())


def load_invoices(path: Path, as_of: pd.Timestamp) -> pd.DataFrame:
    """Load and clean the invoice CSV, adding balance/overdue columns.

    Rows whose issue or due date cannot be parsed are dropped with a
    warning. Raises ``ValueError`` if required columns are missing or no
    usable rows remain.
    """
    df = pd.read_csv(path, dtype=str, keep_default_na=False)
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(
            f"{path.name} is missing required column(s): "
            f"{', '.join(missing)} (expected: {', '.join(REQUIRED_COLUMNS)})")

    df = df[REQUIRED_COLUMNS].copy()
    df["invoice_id"] = df["invoice_id"].str.strip()
    df["client"] = df["client"].str.replace(r"\s+", " ", regex=True).str.strip()
    df["status"] = df["status"].map(normalize_status)
    # format="mixed" lets each row use its own date format.
    df["issue_date"] = pd.to_datetime(df["issue_date"].str.strip(),
                                      errors="coerce", format="mixed")
    df["due_date"] = pd.to_datetime(df["due_date"].str.strip(),
                                    errors="coerce", format="mixed")
    for col in ["amount", "amount_paid"]:
        df[col] = df[col].map(parse_money)

    unusable = df["issue_date"].isna() | df["due_date"].isna() \
        | (df["invoice_id"] == "")
    if unusable.any():
        logger.warning("Skipping %d row(s) with a missing invoice_id or "
                       "unparseable issue/due date", int(unusable.sum()))
    df = df[~unusable].copy()
    if df.empty:
        raise ValueError(f"No usable invoice rows found in {path}")

    df["balance"] = (df["amount"] - df["amount_paid"]).round(2)
    df["days_overdue"] = (as_of - df["due_date"]).dt.days
    df.loc[df["balance"] <= 0, "days_overdue"] = 0
    df["days_overdue"] = df["days_overdue"].clip(lower=0)
    df["is_overdue"] = (df["balance"] > 0) & (df["due_date"] < as_of)
    df["month"] = df["issue_date"].dt.to_period("M").astype(str)
    return df.sort_values("due_date").reset_index(drop=True)


def summarize(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    """Aggregate billed/paid/outstanding by client and by month.

    Also returns the overdue subset, most overdue first.
    """
    by_client = (
        df.groupby("client")
        .agg(invoices=("invoice_id", "count"), billed=("amount", "sum"),
             paid=("amount_paid", "sum"), outstanding=("balance", "sum"))
        .reset_index()
        .rename(columns={"client": "Client", "invoices": "Invoices",
                         "billed": "Billed", "paid": "Paid",
                         "outstanding": "Outstanding"})
        .sort_values("Outstanding", ascending=False)
    )
    by_month = (
        df.groupby("month")
        .agg(invoices=("invoice_id", "count"), billed=("amount", "sum"),
             paid=("amount_paid", "sum"), outstanding=("balance", "sum"))
        .reset_index()
        .rename(columns={"month": "Month", "invoices": "Invoices",
                         "billed": "Billed", "paid": "Paid",
                         "outstanding": "Outstanding"})
    )
    overdue = df[df["is_overdue"]].sort_values("days_overdue", ascending=False)
    return {"by_client": by_client, "by_month": by_month, "overdue": overdue}


def invoice_table(df: pd.DataFrame) -> pd.DataFrame:
    """Shape invoice rows for display in the workbook."""
    table = df[["invoice_id", "client", "issue_date", "due_date", "amount",
                "amount_paid", "balance", "status", "days_overdue"]].copy()
    table.columns = ["Invoice ID", "Client", "Issue Date", "Due Date",
                     "Amount", "Paid", "Balance", "Status", "Days Overdue"]
    table["Issue Date"] = table["Issue Date"].dt.date
    table["Due Date"] = table["Due Date"].dt.date
    return table


def style_sheet(ws: Worksheet, money_cols: list[int]) -> None:
    """Apply header styling, filters, column widths, and money formats."""
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
    for col_idx, col_cells in enumerate(ws.columns, start=1):
        width = max(len(str(c.value or "")) for c in col_cells) + 2
        ws.column_dimensions[get_column_letter(col_idx)].width = \
            min(max(width, 13), 40)
    for col in money_cols:
        for row in range(2, ws.max_row + 1):
            ws.cell(row=row, column=col).number_format = MONEY


def write_workbook(df: pd.DataFrame, summaries: dict[str, pd.DataFrame],
                   as_of: pd.Timestamp, out_path: Path) -> None:
    """Write the five-sheet formatted workbook to ``out_path``."""
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        summaries["by_client"].to_excel(writer, sheet_name="By Client",
                                        index=False)
        summaries["by_month"].to_excel(writer, sheet_name="By Month",
                                       index=False)
        invoice_table(summaries["overdue"]).to_excel(
            writer, sheet_name="Overdue Invoices", index=False)
        invoice_table(df).to_excel(writer, sheet_name="All Invoices",
                                   index=False)

        wb = writer.book
        style_sheet(wb["By Client"], money_cols=[3, 4, 5])
        style_sheet(wb["By Month"], money_cols=[3, 4, 5])
        style_sheet(wb["Overdue Invoices"], money_cols=[5, 6, 7])
        style_sheet(wb["All Invoices"], money_cols=[5, 6, 7])

        # Highlight overdue rows in the full list too.
        ws = wb["All Invoices"]
        overdue_ids = set(summaries["overdue"]["invoice_id"])
        for row in range(2, ws.max_row + 1):
            if ws.cell(row=row, column=1).value in overdue_ids:
                for col in range(1, 10):
                    ws.cell(row=row, column=col).fill = OVERDUE_FILL

        ws = wb.create_sheet("Summary", 0)
        ws["A1"] = "Invoice Summary"
        ws["A1"].font = Font(size=16, bold=True, color="1F4E79")
        ws["A2"] = f"As of {as_of.date()}"
        stats: list[tuple[str, object]] = [
            ("Total invoices", len(df)),
            ("Total billed", round(df["amount"].sum(), 2)),
            ("Total paid", round(df["amount_paid"].sum(), 2)),
            ("Total outstanding", round(df["balance"].sum(), 2)),
            ("Overdue invoices", int(df["is_overdue"].sum())),
            ("Overdue amount",
             round(df.loc[df["is_overdue"], "balance"].sum(), 2)),
            ("Client with largest outstanding",
             summaries["by_client"]["Client"].iloc[0]),
        ]
        for i, (label, value) in enumerate(stats, start=4):
            ws.cell(row=i, column=1, value=label).font = Font(bold=True)
            cell = ws.cell(row=i, column=2, value=value)
            if isinstance(value, float):
                cell.number_format = MONEY
        ws.column_dimensions["A"].width = 38
        ws.column_dimensions["B"].width = 26


def main(argv: list[str] | None = None) -> None:
    """CLI entry point: ``[input.csv] [output.xlsx] [as_of_date]``."""
    args = sys.argv[1:] if argv is None else argv
    if args in (["--version"], ["-V"]):
        print(f"invoice_summary.py {__version__}")
        return
    in_path = Path(args[0]) if len(args) > 0 else default_input()
    out_path = Path(args[1]) if len(args) > 1 else \
        BASE_DIR / "output" / "invoice_summary.xlsx"
    as_of = pd.Timestamp(args[2]) if len(args) > 2 else \
        pd.Timestamp(date.today())
    out_path.parent.mkdir(parents=True, exist_ok=True)

    df = load_invoices(in_path, as_of)
    summaries = summarize(df)
    write_workbook(df, summaries, as_of, out_path)

    print(f"Input : {in_path} ({len(df)} invoices, as of {as_of.date()})")
    print(f"Output: {out_path}")
    print(f"Outstanding: ${df['balance'].sum():,.2f} | "
          f"Overdue: {int(df['is_overdue'].sum())} invoices, "
          f"${df.loc[df['is_overdue'], 'balance'].sum():,.2f}")


if __name__ == "__main__":
    logging.basicConfig(level=logging.WARNING, format="%(levelname)s: %(message)s")
    try:
        main()
    except Exception as exc:  # keep the error visible on double-click
        print(f"\nError: {exc}")
        pause_if_double_clicked()
        raise SystemExit(1)
    pause_if_double_clicked()
