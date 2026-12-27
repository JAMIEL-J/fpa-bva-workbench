#!/usr/bin/env python3
"""Generate invented ERPNext-style and Tally-style ledger fixtures and expected V1 CSVs.

All company, account, vendor, voucher, and amount values are invented.
Neither export format has been verified against a live ERPNext or Tally export.
Do not copy code or files from other repositories.
"""
import csv
from datetime import date
from decimal import Decimal
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

BASE = Path(__file__).resolve().parent
ERPNEXT_DIR = BASE / "erpnext_gl"
TALLY_DIR = BASE / "tally_ledger"


def write_csv(path, headers, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(headers)
        w.writerows(rows)


def build_erpnext_fixture():
    """Build invented ERPNext-style general ledger CSV (not verified against a real export)."""
    headers = [
        "Posting Date",
        "Account",
        "Debit (INR)",
        "Credit (INR)",
        "Voucher Type",
        "Voucher No",
        "Party",
        "Cost Center",
        "Remarks",
    ]
    rows = [
        # Non-transaction opening row (must NEVER become a transaction)
        ["2026-06-01", "4000 - Product Revenue - VSPL", "0.00", "10,00,000.00", "Opening Entry", "OPN-2026-0001", "", "Sales - VSPL", "Opening Balance"],
        # Transactions
        ["2026-06-03", "4000 - Product Revenue - VSPL", "0.00", "5,60,000.00", "Sales Invoice", "SINV-2026-0041", "Kaveri Retail Pvt Ltd", "Sales - VSPL", "June enterprise license"],
        ["2026-06-08", "4000 - Product Revenue - VSPL", "25,000.00", "0.00", "Sales Invoice", "SINV-2026-0042", "Kaveri Retail Pvt Ltd", "Sales - VSPL", "Credit note - SLA rebate"],
        ["2026-06-10", "5000 - Cloud Hosting - VSPL", "85,000.00", "0.00", "Purchase Invoice", "PINV-2026-0118", "Deccan Cloud Services", "Tech - VSPL", "Monthly compute"],
        ["2026-06-14", "6000 - SaaS Tools - VSPL", "20,000.00", "0.00", "Purchase Invoice", "PINV-2026-0124", "Sahyadri Office Systems", "Tech - VSPL", "Monitoring seats"],
        ["2026-06-17", "6000 - SaaS Tools - VSPL", "0.00", "1,200.00", "Journal Entry", "JV-2026-0009", "Sahyadri Office Systems", "Tech - VSPL", "Pro-rata refund"],
        ["2026-06-22", "6100 - Recruiting - VSPL", "90,000.00", "0.00", "Purchase Invoice", "PINV-2026-0131", "Narmada Talent Partners", "HR - VSPL", "Engineering hiring fee"],
        ["2026-06-26", "6100 - Recruiting - VSPL", "12,500.50", "0.00", "Purchase Invoice", "PINV-2026-0135", "Narmada Talent Partners", "HR - VSPL", "Background checks"],
        # Non-transaction total and closing rows (must NEVER become transactions)
        ["", "Total", "2,32,500.50", "15,61,200.00", "", "", "", "", ""],
        ["", "Closing (Opening + Movement)", "2,32,500.50", "15,61,200.00", "", "", "", "", ""],
    ]
    write_csv(ERPNEXT_DIR / "erpnext_general_ledger.csv", headers, rows)

    # Expected canonical V1 actuals.csv (revenue = Credit - Debit; expense = Debit - Credit)
    expected = [
        ["2026-06", "4000", "SALES", "Kaveri Retail Pvt Ltd", "560000.00"],
        ["2026-06", "4000", "SALES", "Kaveri Retail Pvt Ltd", "-25000.00"],
        ["2026-06", "5000", "TECH", "Deccan Cloud Services", "85000.00"],
        ["2026-06", "6000", "TECH", "Sahyadri Office Systems", "20000.00"],
        ["2026-06", "6000", "TECH", "Sahyadri Office Systems", "-1200.00"],
        ["2026-06", "6100", "HR", "Narmada Talent Partners", "90000.00"],
        ["2026-06", "6100", "HR", "Narmada Talent Partners", "12500.50"],
    ]
    write_csv(
        ERPNEXT_DIR / "expected_actuals.csv",
        ["period", "account", "cost_center", "vendor", "amount"],
        expected,
    )

    # Reference totals check
    total_dr = sum(Decimal(r[2].replace(",", "")) for r in rows[:8])
    total_cr = sum(Decimal(r[3].replace(",", "")) for r in rows[:8])
    assert total_dr == Decimal("232500.50"), f"DR mismatch: {total_dr}"
    assert total_cr == Decimal("1561200.00"), f"CR mismatch: {total_cr}"


def build_tally_fixture():
    """Build invented Tally-style ledger .xlsx with title rows, real Excel dates,
    Opening Balance, Closing Balance, Total row with closing balance text, and no cost centre.
    """
    TALLY_DIR.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Ledger"

    # Title block above header (typical Tally Excel export layout)
    ws.append(["Vindhya Systems Pvt. Ltd."])
    ws.append(["Cloud Hosting (5000)"])
    ws.append(["Ledger Account"])
    ws.append(["1-Jun-26 to 30-Jun-26"])
    ws.append([])
    for r in range(1, 5):
        ws.cell(r, 1).font = Font(name="Arial", bold=(r in (1, 2)), size=(13 if r == 1 else 10))
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        ws.cell(r, 1).alignment = Alignment(horizontal="center")

    # Header row (row 6) — intentionally NO cost centre column
    headers = ["Date", "Particulars", "Vch Type", "Vch No.", "Debit", "Credit"]
    ws.append(headers)
    for col in range(1, 7):
        ws.cell(6, col).font = Font(name="Arial", bold=True)

    def add_row(dt, particulars, vch_type, vch_no, debit, credit, bold=False):
        r = ws.max_row + 1
        c_dt = ws.cell(r, 1, dt)
        if isinstance(dt, date):
            c_dt.number_format = "dd-mmm-yy"
        ws.cell(r, 2, particulars)
        ws.cell(r, 3, vch_type)
        ws.cell(r, 4, vch_no)
        if debit is not None:
            c_dr = ws.cell(r, 5, float(debit))
            c_dr.number_format = "#,##,##0.00"
        if credit is not None:
            c_cr = ws.cell(r, 6, float(credit))
            c_cr.number_format = "#,##,##0.00"
        if bold:
            for col in range(1, 7):
                ws.cell(r, col).font = Font(name="Arial", bold=True)

    # Opening Balance row (must NEVER become a transaction)
    add_row(date(2026, 6, 1), "Opening Balance", None, None, Decimal("120000.00"), None)

    # Actual June transactions (real Excel dates)
    add_row(date(2026, 6, 4), "Megh Cloud Infra Pvt Ltd", "Purchase", "PUR/26-27/0101", Decimal("85000.00"), None)
    add_row(date(2026, 6, 11), "Megh Cloud Infra Pvt Ltd", "Purchase", "PUR/26-27/0118", Decimal("45000.00"), None)
    add_row(date(2026, 6, 15), "Konkan Data Centers LLP", "Journal", "JRN/26-27/0042", Decimal("60000.00"), None)
    add_row(date(2026, 6, 19), "Megh Cloud Infra Pvt Ltd", "Debit Note", "DN/26-27/0007", None, Decimal("15000.00"))
    add_row(date(2026, 6, 28), "Konkan Data Centers LLP", "Purchase", "PUR/26-27/0134", Decimal("30000.00"), None)

    # Closing balance row with real Excel date (must NEVER become a transaction)
    add_row(date(2026, 6, 30), "By Closing Balance", None, None, None, Decimal("325000.00"), bold=True)

    # Total row carrying closing balance text (must NEVER become a transaction)
    add_row(None, "Total (Closing Balance: 3,25,000.00 Dr)", None, None, Decimal("340000.00"), Decimal("340000.00"), bold=True)

    widths = [14, 42, 14, 18, 16, 16]
    for idx, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + idx)].width = w

    wb.save(TALLY_DIR / "tally_ledger.xlsx")

    # Verify double-entry tie-out: Opening (120k) + June Dr (220k) == June Cr (15k) + Closing (325k) == 340k
    assert Decimal("120000.00") + Decimal("85000.00") + Decimal("45000.00") + Decimal("60000.00") + Decimal("30000.00") == Decimal("340000.00")
    assert Decimal("15000.00") + Decimal("325000.00") == Decimal("340000.00")

    # Expected canonical V1 actuals.csv (cost_center mapped from recipe: account 5000 -> TECH)
    expected = [
        ["2026-06", "5000", "TECH", "Megh Cloud Infra Pvt Ltd", "85000.00"],
        ["2026-06", "5000", "TECH", "Megh Cloud Infra Pvt Ltd", "45000.00"],
        ["2026-06", "5000", "TECH", "Konkan Data Centers LLP", "60000.00"],
        ["2026-06", "5000", "TECH", "Megh Cloud Infra Pvt Ltd", "-15000.00"],
        ["2026-06", "5000", "TECH", "Konkan Data Centers LLP", "30000.00"],
    ]
    write_csv(
        TALLY_DIR / "expected_actuals.csv",
        ["period", "account", "cost_center", "vendor", "amount"],
        expected,
    )


if __name__ == "__main__":
    build_erpnext_fixture()
    build_tally_fixture()
    print("Generated recipe fixtures under", BASE)
