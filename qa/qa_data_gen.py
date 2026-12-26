#!/usr/bin/env python3
"""Generate isolated QA datasets (June, July, and messy export variants) in qa/fixtures/."""
import csv
from pathlib import Path
from openpyxl import Workbook

FIX = Path(__file__).resolve().parent / "fixtures"
CLEAN_JUN = FIX / "clean_june"
CLEAN_JUL = FIX / "clean_july"
MESSY = FIX / "messy"

MAP = [
    ("4000", "Product Revenue", "revenue"),
    ("5000", "Cloud Hosting", "cogs"),
    ("6000", "SaaS Tools", "opex"),
    ("6100", "Recruiting", "opex"),
]
OWNERS = [
    ("SALES", "Asha"),
    ("TECH", "Ravi"),
    ("HR", "Meena"),
]
FY_MONTHS = [f"2026-{m:02d}" for m in range(4, 13)] + [f"2027-{m:02d}" for m in range(1, 4)]
HIST_MONTHS = ["2026-03", "2026-04", "2026-05"]
PY_MONTHS = ["2025-04", "2025-05", "2025-06"]


def write_csv(path, headers, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(headers)
        w.writerows(rows)


def build_clean_june():
    act = []
    # Prior year rows (Apr-Jun 2025)
    for m in PY_MONTHS:
        act += [
            [m, "4000", "SALES", "", "480000.00"],
            [m, "5000", "TECH", "AWS", "75000.00"],
            [m, "6000", "TECH", "Datadog", "18000.00"],
            [m, "6100", "HR", "AgencyX", "28000.00"],
        ]
    # Mar-May 2026 history
    for m in HIST_MONTHS:
        act += [
            [m, "4000", "SALES", "", "500000.00"],
            [m, "5000", "TECH", "AWS", "80000.00"],
            [m, "6000", "TECH", "Datadog", "20000.00"],
            [m, "6100", "HR", "AgencyX", "30000.00"],
        ]
    # June 2026 close: Sales beat (+60k), AWS missing (0 -> prompt!), Recruiting overspend (+60k)
    act += [
        ["2026-06", "4000", "SALES", "", "560000.00"],
        ["2026-06", "6000", "TECH", "Datadog", "20000.00"],
        ["2026-06", "6100", "HR", "AgencyX", "90000.00"],
    ]

    bud = []
    for m in ["2026-03"] + FY_MONTHS:
        bud += [
            [m, "4000", "SALES", "500000.00"],
            [m, "5000", "TECH", "80000.00"],
            [m, "6000", "TECH", "20000.00"],
            [m, "6100", "HR", "30000.00"],
        ]

    tb_jun = [
        ["2026-06", "4000", "560000.00"],
        ["2026-06", "6000", "20000.00"],
        ["2026-06", "6100", "90000.00"],
    ]

    write_csv(CLEAN_JUN / "actuals.csv", ["period", "account", "cost_center", "vendor", "amount"], act)
    write_csv(CLEAN_JUN / "budget.csv", ["period", "account", "cost_center", "amount"], bud)
    write_csv(CLEAN_JUN / "mapping.csv", ["account", "pl_line", "type"], MAP)
    write_csv(CLEAN_JUN / "owners.csv", ["cost_center", "owner_name"], OWNERS)
    write_csv(CLEAN_JUN / "trial_balance.csv", ["period", "account", "amount"], tb_jun)
    return act, bud, tb_jun


def build_clean_july(act, bud, tb_jun):
    act_jul = list(act) + [
        ["2026-07", "4000", "SALES", "", "520000.00"],
        ["2026-07", "5000", "TECH", "AWS", "80000.00"],
        ["2026-07", "6000", "TECH", "Datadog", "20000.00"],
        ["2026-07", "6100", "HR", "AgencyX", "35000.00"],
    ]
    tb_jul = list(tb_jun) + [
        ["2026-07", "4000", "520000.00"],
        ["2026-07", "5000", "80000.00"],
        ["2026-07", "6000", "20000.00"],
        ["2026-07", "6100", "35000.00"],
    ]
    write_csv(CLEAN_JUL / "actuals.csv", ["period", "account", "cost_center", "vendor", "amount"], act_jul)
    write_csv(CLEAN_JUL / "budget.csv", ["period", "account", "cost_center", "amount"], bud)
    write_csv(CLEAN_JUL / "mapping.csv", ["account", "pl_line", "type"], MAP)
    write_csv(CLEAN_JUL / "owners.csv", ["cost_center", "owner_name"], OWNERS)
    write_csv(CLEAN_JUL / "trial_balance.csv", ["period", "account", "amount"], tb_jul)


def build_messy_variants():
    MESSY.mkdir(parents=True, exist_ok=True)
    # Base June actuals for variant creation
    base_rows = [
        ["2026-06", "4000", "SALES", "", "560000.00"],
        ["2026-06", "5000", "TECH", "AWS", "80000.00"],
        ["2026-06", "6000", "TECH", "Datadog", "20000.00"],
        ["2026-06", "6100", "HR", "AgencyX", "90000.00"],
    ]
    head = ["period", "account", "cost_center", "vendor", "amount"]

    # 1. Title rows above header
    p = MESSY / "01_title_rows.csv"
    with p.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["ACME Corp - General Ledger Export"])
        w.writerow(["Generated 2026-07-02"])
        w.writerow([])
        w.writerow(head)
        w.writerows(base_rows)

    # 2. Subtotal and grand total rows
    write_csv(MESSY / "02_subtotals.csv", head, base_rows + [
        ["2026-06", "", "TECH", "Subtotal TECH", "100000.00"],
        ["", "", "", "Grand Total", "750000.00"],
    ])

    # 3. Different column names
    write_csv(MESSY / "03_diff_columns.csv", ["Month", "GL_Account", "Dept", "Supplier", "Net_Amount"], base_rows)

    # 4. Parenthesized negatives (1,200)
    write_csv(MESSY / "04_paren_negatives.csv", head, base_rows + [
        ["2026-06", "6000", "TECH", "Datadog", "(1,200.00)"],
    ])

    # 5. dd-mm-yyyy dates
    ddmm = [["01-06-2026"] + r[1:] for r in base_rows]
    write_csv(MESSY / "05_ddmmyyyy.csv", head, ddmm)

    # 6. Indian number format (5,60,000.00)
    ind = [r[:4] + ["5,60,000.00" if r[1] == "4000" else r[4]] for r in base_rows]
    write_csv(MESSY / "06_indian_numbers.csv", head, ind)

    # 7. Separate debit and credit columns
    dc_rows = [
        ["2026-06", "4000", "SALES", "", "0.00", "560000.00"],
        ["2026-06", "5000", "TECH", "AWS", "80000.00", "0.00"],
        ["2026-06", "6000", "TECH", "Datadog", "20000.00", "0.00"],
        ["2026-06", "6100", "HR", "AgencyX", "90000.00", "0.00"],
    ]
    write_csv(MESSY / "07_debit_credit.csv", ["period", "account", "cost_center", "vendor", "debit", "credit"], dc_rows)

    # 8. Month columns side by side (wide matrix)
    wide_rows = [
        ["4000", "SALES", "500000.00", "500000.00", "560000.00"],
        ["5000", "TECH", "80000.00", "80000.00", "0.00"],
        ["6000", "TECH", "20000.00", "20000.00", "20000.00"],
        ["6100", "HR", "30000.00", "30000.00", "90000.00"],
    ]
    write_csv(MESSY / "08_wide_months.csv", ["account", "cost_center", "2026-04", "2026-05", "2026-06"], wide_rows)

    # 9. .xlsx with merged cells
    wb = Workbook()
    ws = wb.active
    ws.title = "GL Export"
    ws.merge_cells("A1:E1")
    ws["A1"] = "ACME Corp - June 2026 Actuals"
    ws.append(head)
    for r in base_rows:
        ws.append(r)
    wb.save(MESSY / "09_merged_cells.xlsx")

    # 10. All combined messy CSV
    p = MESSY / "10_all_combined.csv"
    with p.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["ACME Corp - Combined Messy Export"])
        w.writerow([])
        w.writerow(["Month", "GL_Account", "Dept", "Supplier", "Debit", "Credit", "2026-04", "2026-05", "2026-06"])
        w.writerow(["01-06-2026", "4000", "SALES", "", "", "5,60,000.00", "5,00,000.00", "5,00,000.00", "5,60,000.00"])
        w.writerow(["01-06-2026", "6000", "TECH", "Datadog", "(1,200.00)", "", "20,000.00", "20,000.00", "18,800.00"])
        w.writerow(["", "", "", "Grand Total", "", "", "", "", "5,78,800.00"])


if __name__ == "__main__":
    act, bud, tb_jun = build_clean_june()
    build_clean_july(act, bud, tb_jun)
    build_messy_variants()
    print("Generated QA fixtures in", FIX)
