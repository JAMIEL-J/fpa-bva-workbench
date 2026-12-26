#!/usr/bin/env python3
"""Independent verifier: recalculates every P&L, variance, margin, and outlook number
WITHOUT importing any bva* module, and compares to the cent against bva.py's Excel output.
"""
import csv
from collections import defaultdict
from decimal import Decimal
import json
from pathlib import Path
import subprocess
import sys
import tempfile
from openpyxl import load_workbook

FIX = Path(__file__).resolve().parent / "fixtures" / "clean_june"
PERIOD = "2026-06"
YTD = ["2026-04", "2026-05", "2026-06"]
REM = [f"2026-{m:02d}" for m in range(7, 13)] + [f"2027-{m:02d}" for m in range(1, 4)]
PY_YTD = ["2025-04", "2025-05", "2025-06"]
PY_MON = ["2025-06"]


def load_csv(name):
    with (FIX / f"{name}.csv").open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def main():
    out = Path(tempfile.mkdtemp(prefix="fpa_indep_"))
    res = subprocess.run(
        [sys.executable, "bva.py", str(FIX), str(out), "--period", PERIOD, "--fy-start", "4", "--amount", "10000", "--percent", "10"],
        capture_output=True, text=True,
    )
    print("CLI exit:", res.returncode, res.stdout.strip(), res.stderr.strip())

    act = load_csv("actuals")
    bud = load_csv("budget")
    mp = {r["account"]: (r["pl_line"], r["type"]) for r in load_csv("mapping")}

    def sum_by(rows, periods, group="line"):
        d = defaultdict(Decimal)
        for r in rows:
            if r["period"] in periods:
                line, _ = mp[r["account"]]
                key = (line, r["cost_center"]) if group == "cc" else line
                d[key] += Decimal(r["amount"])
        return d

    def op_profit(totals, by_cc=False):
        total = Decimal("0.00")
        for k, v in totals.items():
            line = k[0] if by_cc else k
            kind = next(t for l, t in mp.values() if l == line)
            total += v if kind == "revenue" else -v
        return total

    # Expected Month & YTD
    m_act, m_bud, m_py = sum_by(act, [PERIOD]), sum_by(bud, [PERIOD]), sum_by(act, PY_MON)
    y_act, y_bud, y_py = sum_by(act, YTD), sum_by(bud, YTD), sum_by(act, PY_YTD)
    rem_bud = sum_by(bud, REM)

    exp_m_op_act = op_profit(m_act)
    exp_m_op_bud = op_profit(m_bud)
    exp_y_op_act = op_profit(y_act)
    exp_y_op_bud = op_profit(y_bud)
    exp_outlook = exp_y_op_act + op_profit(rem_bud)

    exp_m_rev = sum((v for l, v in m_act.items() if next(t for ln, t in mp.values() if ln == l) == "revenue"), Decimal("0"))
    exp_m_cogs = sum((v for l, v in m_act.items() if next(t for ln, t in mp.values() if ln == l) == "cogs"), Decimal("0"))
    exp_m_gp = exp_m_rev - exp_m_cogs
    exp_m_gm_exact = (exp_m_gp * Decimal("100") / exp_m_rev)

    exp_y_rev = sum((v for l, v in y_act.items() if next(t for ln, t in mp.values() if ln == l) == "revenue"), Decimal("0"))
    exp_y_cogs = sum((v for l, v in y_act.items() if next(t for ln, t in mp.values() if ln == l) == "cogs"), Decimal("0"))
    exp_y_gp = exp_y_rev - exp_y_cogs
    exp_y_gm_exact = (exp_y_gp * Decimal("100") / exp_y_rev)

    # Compare against Excel output
    wb = load_workbook(out / f"review_{PERIOD}.xlsx", data_only=False)
    brief = list(wb["Brief"].iter_rows(values_only=True))
    pl = list(wb["P&L"].iter_rows(values_only=True))
    var = list(wb["Variances"].iter_rows(values_only=True))

    print("\n--- INDEPENDENT VS TOOL (to the cent) ---")
    def cmp(label, exp, got):
        exp_d = Decimal(str(exp)).quantize(Decimal("0.01"))
        got_d = Decimal(str(got)).quantize(Decimal("0.01"))
        diff = got_d - exp_d
        status = "MATCH" if diff == 0 else "DIFF"
        print(f"{status:5s} | {label:32s} | exp={exp_d:>12} | got={got_d:>12} | diff={diff}")

    cmp("Month Op Profit (Actual)", exp_m_op_act, brief[1][1])
    cmp("Month Op Profit (Budget)", exp_m_op_bud, brief[1][2])
    cmp("YTD Op Profit (Actual)", exp_y_op_act, brief[2][1])
    cmp("YTD Op Profit (Budget)", exp_y_op_bud, brief[2][2])
    cmp("Full-Year Outlook", exp_outlook, brief[3][1])

    def find_pl(view, line):
        return [r for r in pl if r[0] == view and r[1] == line][0]

    cmp("Month Gross Profit", exp_m_gp, find_pl("Month", "Gross profit")[3])
    print(f"INFO  | {'Month Gross Margin %':32s} | exact={exp_m_gm_exact:.4f}% | got={find_pl('Month', 'Gross margin %')[3]}")
    cmp("YTD Gross Profit", exp_y_gp, find_pl("YTD", "Gross profit")[3])
    print(f"INFO  | {'YTD Gross Margin %':32s} | exact={exp_y_gm_exact:.4f}% | got={find_pl('YTD', 'Gross margin %')[3]}")

    # Check every P&L line actual, budget, prior year
    for view, am, bm, pym in [("Month", m_act, m_bud, m_py), ("YTD", y_act, y_bud, y_py)]:
        for line in sorted(set(am) | set(bm)):
            row = find_pl(view, line)
            cmp(f"{view} {line} Actual", am[line], row[3])
            cmp(f"{view} {line} Budget", bm[line], row[4])
            cmp(f"{view} {line} Prior Year", pym[line], row[7])

    # Check Variances profit effect
    m_cc_a, m_cc_b = sum_by(act, [PERIOD], "cc"), sum_by(bud, [PERIOD], "cc")
    for r in var[1:]:
        line, cc, view, actual_v, _, budget_v, effect_v = r[:7]
        kind = next(t for l, t in mp.values() if l == line)
        exp_eff = (m_cc_a[(line, cc)] - m_cc_b[(line, cc)]) if kind == "revenue" else (m_cc_b[(line, cc)] - m_cc_a[(line, cc)])
        cmp(f"Variance effect {line}/{cc}", exp_eff, effect_v)

    print("\nrunlog:", json.loads((out / f"runlog_{PERIOD}.json").read_text())["failed_checks"])


if __name__ == "__main__":
    main()
