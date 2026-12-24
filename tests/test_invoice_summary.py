"""Tests for invoice_summary. All fixtures are written to tmp_path;
the bundled sample_data is only read, never modified."""

from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

import invoice_summary as inv

AS_OF = pd.Timestamp("2026-12-31")
SAMPLE = Path(__file__).resolve().parent.parent / "sample_data" / "invoices.csv"

HEADER = "invoice_id,client,issue_date,due_date,amount,amount_paid,status\n"


def write_csv(tmp_path: Path, body: str) -> Path:
    path = tmp_path / "invoices.csv"
    path.write_text(HEADER + body, encoding="utf-8")
    return path


# ----------------------------------------------------------------------
# parse_money / normalize_status
# ----------------------------------------------------------------------

@pytest.mark.parametrize("raw,expected", [
    ("1533.19", 1533.19),
    ("$1,533.19", 1533.19),
    ("1,533.19 USD", 1533.19),
    (" 423.31 ", 423.31),
    ("", 0.0),
    (None, 0.0),
    ("(120.00)", -120.0),   # accounting-style negative / credit
    ("n/a", 0.0),
    (42, 42.0),
])
def test_parse_money(raw, expected):
    assert inv.parse_money(raw) == pytest.approx(expected)


@pytest.mark.parametrize("raw,expected", [
    ("Paid", "Paid"), ("PAID", "Paid"), (" paid ", "Paid"),
    ("PARTIALLY PAID", "Partially Paid"), ("partially paid", "Partially Paid"),
    ("unpaid", "Unpaid"),
])
def test_normalize_status(raw, expected):
    assert inv.normalize_status(raw) == expected


# ----------------------------------------------------------------------
# load_invoices: happy path and dirty real-world formatting
# ----------------------------------------------------------------------

def test_load_computes_balance_and_overdue(tmp_path):
    path = write_csv(tmp_path, (
        "INV-1,Acme,2026-11-01,2026-12-01,1000,250,Partially Paid\n"
        "INV-2,Acme,2026-11-05,2026-12-05,500,500,Paid\n"
        "INV-3,Beta,2026-12-20,2027-01-19,300,0,Unpaid\n"
    ))
    df = inv.load_invoices(path, AS_OF).set_index("invoice_id")
    assert df.loc["INV-1", "balance"] == 750.0
    assert df.loc["INV-1", "is_overdue"]
    assert df.loc["INV-1", "days_overdue"] == 30
    assert not df.loc["INV-2", "is_overdue"]      # paid in full
    assert df.loc["INV-2", "days_overdue"] == 0
    assert not df.loc["INV-3", "is_overdue"]      # not due yet


def test_load_tolerates_dirty_formatting(tmp_path):
    path = write_csv(tmp_path, (
        'INV-1, Atlas Fitness ,09/06/2026,2026/10/06,"$1,533.19",,UNPAID\n'
        "\n"  # blank line, as in hand-edited exports
        "INV-2,Atlas Fitness,07 Sep 2026,07 Oct 2026,423.31 USD,"
        " 269.71 ,partially paid\n"
    ))
    df = inv.load_invoices(path, AS_OF).set_index("invoice_id")
    assert len(df) == 2
    assert df.loc["INV-1", "client"] == "Atlas Fitness"
    assert df.loc["INV-1", "amount"] == pytest.approx(1533.19)
    assert df.loc["INV-1", "amount_paid"] == 0.0   # blank means nothing paid
    assert df.loc["INV-1", "status"] == "Unpaid"
    assert df.loc["INV-1", "issue_date"] == pd.Timestamp("2026-09-06")
    assert df.loc["INV-2", "status"] == "Partially Paid"
    assert df.loc["INV-2", "balance"] == pytest.approx(153.60)


def test_due_today_is_not_overdue_and_overpayment_is_safe(tmp_path):
    path = write_csv(tmp_path, (
        "INV-1,Acme,2026-12-01,2026-12-31,100,0,Unpaid\n"     # due today
        "INV-2,Acme,2026-11-01,2026-12-01,100,150,Paid\n"     # overpaid
    ))
    df = inv.load_invoices(path, AS_OF).set_index("invoice_id")
    assert not df.loc["INV-1", "is_overdue"]
    assert df.loc["INV-1", "days_overdue"] == 0
    assert df.loc["INV-2", "balance"] == -50.0
    assert not df.loc["INV-2", "is_overdue"]


def test_unparseable_date_row_is_skipped_with_warning(tmp_path, caplog):
    path = write_csv(tmp_path, (
        "INV-1,Acme,2026-11-01,2026-12-01,100,0,Unpaid\n"
        "INV-2,Acme,not-a-date,2026-12-01,100,0,Unpaid\n"
    ))
    with caplog.at_level("WARNING"):
        df = inv.load_invoices(path, AS_OF)
    assert list(df["invoice_id"]) == ["INV-1"]
    assert "Skipping 1 row" in caplog.text


def test_missing_column_raises_clear_error(tmp_path):
    path = tmp_path / "bad.csv"
    path.write_text("invoice_id,client,amount\nINV-1,Acme,100\n")
    with pytest.raises(ValueError, match="missing required column"):
        inv.load_invoices(path, AS_OF)


def test_no_usable_rows_raises(tmp_path):
    path = write_csv(tmp_path, "INV-1,Acme,,,100,0,Unpaid\n")
    with pytest.raises(ValueError, match="No usable invoice rows"):
        inv.load_invoices(path, AS_OF)


# ----------------------------------------------------------------------
# summarize / workbook / bundled sample
# ----------------------------------------------------------------------

def test_summarize_by_client_month_and_overdue_order(tmp_path):
    path = write_csv(tmp_path, (
        "INV-1,Acme,2026-10-01,2026-10-31,1000,0,Unpaid\n"
        "INV-2,Acme,2026-11-01,2026-12-01,500,100,Partially Paid\n"
        "INV-3,Beta,2026-11-15,2026-12-15,200,200,Paid\n"
    ))
    summaries = inv.summarize(inv.load_invoices(path, AS_OF))
    by_client = summaries["by_client"].set_index("Client")
    assert by_client.loc["Acme", "Outstanding"] == 1400.0
    assert by_client.loc["Beta", "Outstanding"] == 0.0
    assert summaries["by_client"].iloc[0]["Client"] == "Acme"  # sorted desc
    by_month = summaries["by_month"].set_index("Month")
    assert by_month.loc["2026-11", "Billed"] == 700.0
    # Most overdue first.
    assert list(summaries["overdue"]["invoice_id"]) == ["INV-1", "INV-2"]


def test_write_workbook_creates_all_sheets(tmp_path):
    path = write_csv(tmp_path,
                     "INV-1,Acme,2026-11-01,2026-12-01,100,0,Unpaid\n")
    df = inv.load_invoices(path, AS_OF)
    out = tmp_path / "out.xlsx"
    inv.write_workbook(df, inv.summarize(df), AS_OF, out)
    wb = load_workbook(out)
    assert wb.sheetnames == ["Summary", "By Client", "By Month",
                             "Overdue Invoices", "All Invoices"]
    assert wb["Summary"]["B4"].value == 1  # total invoices


def test_bundled_sample_matches_readme_numbers():
    """Locks the README example: sample data as of 2026-12-31."""
    df = inv.load_invoices(SAMPLE, AS_OF)
    assert len(df) == 48
    assert df["balance"].sum() == pytest.approx(51936.41)
    assert int(df["is_overdue"].sum()) == 19
    assert df.loc[df["is_overdue"], "balance"].sum() == pytest.approx(42257.90)


def test_main_end_to_end(tmp_path, capsys):
    path = write_csv(tmp_path,
                     "INV-1,Acme,2026-11-01,2026-12-01,100,40,Partially Paid\n")
    out = tmp_path / "report.xlsx"
    inv.main([str(path), str(out), "2026-12-31"])
    assert out.exists()
    printed = capsys.readouterr().out
    assert "1 invoices" in printed
    assert "Outstanding: $60.00" in printed
