import csv
from decimal import Decimal
from pathlib import Path
import pytest
from openpyxl import load_workbook
from bva import run

P = "2026-06"
HIST = ["2026-03", "2026-04", "2026-05"]
MAP = [("4000", "Sales", "revenue"), ("5000", "Hosting", "cogs"), ("6000", "Software", "opex"), ("6100", "Recruiting", "opex")]

def write(folder, name, head, rows):
    with (folder / f"{name}.csv").open("w", newline="") as f:
        w = csv.writer(f); w.writerow(head); w.writerows(rows)

def sample(d, tb_error=0):
    d.mkdir(parents=True, exist_ok=True)
    head = ["period", "account", "cost_center", "vendor", "amount"]
    act, bud = [], []
    for m in HIST + [P]:
        bud += [[m, "4000", "SALES", 500000], [m, "5000", "TECH", 80000], [m, "6000", "TECH", 20000], [m, "6100", "HR", 30000]]
        act += [[m, "4000", "SALES", "", 500000 if m != P else 560000],
                [m, "6000", "TECH", "Datadog", 20000],
                [m, "6100", "HR", "=Agency", 30000 if m != P else 90000]]
        if m != P: act.append([m, "5000", "TECH", "AWS", 80000])   # planted: AWS missing in June
    write(d, "actuals", head, act)
    write(d, "budget", ["period", "account", "cost_center", "amount"], bud)
    write(d, "mapping", ["account", "pl_line", "type"], MAP)
    write(d, "owners", ["cost_center", "owner_name"], [["SALES", "Asha"], ["TECH", "Ravi"], ["HR", "Meena"]])
    write(d, "trial_balance", ["period", "account", "amount"],
          [[P, "4000", 560000 + tb_error], [P, "6000", 20000], [P, "6100", 90000]])

def test_variances_and_prompts(tmp_path):
    d = tmp_path / "d"
    sample(d)
    # Add remaining FY budget months (2026-07..2027-03) so full-year outlook is complete
    rem = [f"2026-{m:02d}" for m in range(7, 13)] + [f"2027-{m:02d}" for m in range(1, 4)]
    with (d / "budget.csv").open("a", newline="") as f:
        w = csv.writer(f)
        for m in rem:
            w.writerows([[m, "4000", "SALES", 500000], [m, "5000", "TECH", 80000], [m, "6000", "TECH", 20000], [m, "6100", "HR", 30000]])
    bud_sum = Decimal(13 * (500000 + 80000 + 20000 + 30000))
    r = run(d, tmp_path / "o", P, budget_total=bud_sum)
    assert not r["problems"]
    got = {f["pl_line"]: f["effect"] for f in r["flagged"]}
    assert got == {"Sales": 60000, "Hosting": 80000, "Recruiting": -60000}
    missing = [p for p in r["prompts"] if p[0] == "Possibly missing cost"]
    assert [(p[3], p[4]) for p in missing] == [("AWS", Decimal("80000.00"))]

    brief = load_workbook(tmp_path / "o" / f"review_{P}.xlsx")["Brief"]
    hosting = [row for row in brief.values if row[0] == "Hosting"][0]
    assert "missing cost" in hosting[5]

def test_unbalanced_is_draft(tmp_path):
    sample(tmp_path / "d", tb_error=1)
    r = run(tmp_path / "d", tmp_path / "o", P)
    assert any("4000" in p for p in r["problems"])
    assert load_workbook(tmp_path / "o" / f"review_{P}.xlsx")["Brief"]["C1"].value.startswith("DRAFT")

def test_owner_round_trip(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d); run(d, o, P)
    wb = load_workbook(o / "owners" / "HR.xlsx"); ws = wb.active
    head = [c.value for c in ws[1]]
    assert [r[1].value for r in ws.iter_rows(min_row=2)] == ["Recruiting"]   # only HR lines
    for k, v in {"reason": "=Two urgent hires", "nature": "permanent", "fy_impact": 100000, "accepted": "yes", "action": "Cap agency use"}.items():
        ws.cell(2, head.index(k) + 1, v).data_type = "s" if isinstance(v, str) else "n"
    (d / "answers").mkdir(); wb.save(d / "answers" / "HR.xlsx")
    r = run(d, o, P)
    assert not r["unmatched"]
    out = load_workbook(o / f"review_{P}.xlsx")
    rows = {row[0].value: row for row in out["Variances"].iter_rows(min_row=2)}
    assert rows["Recruiting"][8].value == "Answered"
    assert rows["Recruiting"][9].data_type == "s"          # not executed as a formula
    assert out["Follow-ups"].max_row == 2

def test_rejects_three_decimals(tmp_path):
    sample(tmp_path / "d")
    with (tmp_path / "d" / "actuals.csv").open("a") as f: f.write("2026-06,6000,TECH,x,1.005\n")
    with pytest.raises(SystemExit): run(tmp_path / "d", tmp_path / "o", P)

def test_duplicate_mapping_rejected(tmp_path):
    sample(tmp_path / "d")
    with (tmp_path / "d" / "mapping.csv").open("a") as f: f.write("4000,Sales,revenue\n")
    with pytest.raises(SystemExit): run(tmp_path / "d", tmp_path / "o", P)

def _answer(path, answers_by_line):
    wb = load_workbook(path); ws = wb.active
    head = [c.value for c in ws[1]]
    for row_idx in range(2, ws.max_row + 1):
        line = ws.cell(row_idx, head.index("pl_line") + 1).value
        if line in answers_by_line:
            for k, v in answers_by_line[line].items():
                ws.cell(row_idx, head.index(k) + 1, v).data_type = "s" if isinstance(v, str) else "n"
    return wb

def test_stale_owner_file_removed(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d); run(d, o, P)
    stale = o / "owners" / "STALE.xlsx"
    stale.write_bytes(b"old")
    r = run(d, o, P)
    assert not stale.exists()
    assert sorted(p.name for p in (o / "owners").glob("*.xlsx")) == ["HR.xlsx", "SALES.xlsx", "TECH.xlsx"]
    assert sorted(r["owner_files"]) == ["HR.xlsx", "SALES.xlsx", "TECH.xlsx"]

def test_punctuation_colliding_cost_centers(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    d.mkdir(parents=True, exist_ok=True)
    act = [[P, "6000", "OPS/A", "v1", 50000], [P, "6000", "OPS-A", "v2", 60000]]
    bud = [[P, "6000", "OPS/A", 10000], [P, "6000", "OPS-A", 10000]]
    write(d, "actuals", ["period", "account", "cost_center", "vendor", "amount"], act)
    write(d, "budget", ["period", "account", "cost_center", "amount"], bud)
    write(d, "mapping", ["account", "pl_line", "type"], MAP)
    write(d, "owners", ["cost_center", "owner_name"], [["OPS/A", "Alice"], ["OPS-A", "Bob"]])
    write(d, "trial_balance", ["period", "account", "amount"], [[P, "6000", 110000]])
    run(d, o, P)
    files = sorted((o / "owners").glob("*.xlsx"))
    assert len(files) == 2
    seen = []
    for f in files:
        ws = load_workbook(f).active
        ccs = {row[2].value for row in ws.iter_rows(min_row=2)}
        assert len(ccs) == 1
        seen.append(next(iter(ccs)))
    assert set(seen) == {"OPS/A", "OPS-A"}

def test_follow_ups_only_when_accepted(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d); run(d, o, P)
    (d / "answers").mkdir()
    _answer(o / "owners" / "HR.xlsx", {
        "Recruiting": {"reason": "timing", "nature": "timing", "expected_month": "2026-07", "action": "Reclass", "accepted": "no"}
    }).save(d / "answers" / "HR.xlsx")
    _answer(o / "owners" / "SALES.xlsx", {
        "Sales": {"reason": "pull-in", "nature": "timing", "expected_month": "2026-07", "action": "Confirm cutoff", "accepted": "yes"}
    }).save(d / "answers" / "SALES.xlsx")
    run(d, o, P)
    fu = list(load_workbook(o / f"review_{P}.xlsx")["Follow-ups"].iter_rows(min_row=2, values_only=True))
    assert len(fu) == 1
    assert fu[0][2] == "SALES"
    assert fu[0][4] == "Confirm cutoff"
    with (o / "open_items.csv").open(newline="") as fh:
        rows = list(csv.DictReader(fh))
    assert [r["cost_center"] for r in rows] == ["SALES"]

def test_forecast_and_in_forecast_no_double_count(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d)
    rem = [f"2026-{m:02d}" for m in range(7, 13)] + [f"2027-{m:02d}" for m in range(1, 4)]
    fc = []
    for m in rem:
        fc += [[m, "4000", "SALES", 600000], [m, "5000", "TECH", 80000], [m, "6000", "TECH", 20000], [m, "6100", "HR", 30000]]
    write(d, "forecast", ["period", "account", "cost_center", "amount"], fc)
    run(d, o, P)
    wb = load_workbook(o / f"review_{P}.xlsx")
    outlook_row = [row for row in wb["Brief"].values if row[0] == "Full-year operating profit outlook"][0]
    assert outlook_row[2] == "forecast"
    base_outlook = outlook_row[1]
    assert base_outlook == 1190000 + 9 * 470000  # YTD actual + 9 months forecast

    # Verify var_forecast formula populated on P&L tab
    pl_sales = [row for row in wb["P&L"].values if row[0] == "Month" and row[1] == "Sales"][0]
    assert pl_sales[6]

    # Accepted permanent fy_impact already in forecast -> no double-count
    (d / "answers").mkdir()
    _answer(o / "owners" / "HR.xlsx", {
        "Recruiting": {"reason": "Higher fees", "nature": "permanent", "fy_impact": 100000, "in_forecast": "yes", "accepted": "yes"}
    }).save(d / "answers" / "HR.xlsx")
    run(d, o, P)
    outlook_in = [row for row in load_workbook(o / f"review_{P}.xlsx")["Brief"].values
                  if row[0] == "Full-year operating profit outlook"][0][1]
    assert outlook_in == base_outlook

    # Same impact NOT in forecast -> subtracted from operating profit outlook
    _answer(o / "owners" / "HR.xlsx", {
        "Recruiting": {"reason": "Higher fees", "nature": "permanent", "fy_impact": 100000, "in_forecast": "no", "accepted": "yes"}
    }).save(d / "answers" / "HR.xlsx")
    run(d, o, P)
    outlook_out = [row for row in load_workbook(o / f"review_{P}.xlsx")["Brief"].values
                   if row[0] == "Full-year operating profit outlook"][0][1]
    assert outlook_out == base_outlook - 100000

def test_prior_year_comparison(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d)
    with (d / "actuals.csv").open("a", newline="") as f:
        w = csv.writer(f)
        for m in ["2025-04", "2025-05", "2025-06"]:
            w.writerow([m, "4000", "SALES", "", 400000])
    run(d, o, P)
    pl = list(load_workbook(o / f"review_{P}.xlsx")["P&L"].values)
    month_sales = [row for row in pl if row[0] == "Month" and row[1] == "Sales"][0]
    ytd_sales = [row for row in pl if row[0] == "YTD" and row[1] == "Sales"][0]
    assert month_sales[7] == 400000
    assert ytd_sales[7] == 1200000

def test_second_month_follow_ups_persist_and_replace(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d); run(d, o, P)
    (d / "answers").mkdir()
    _answer(o / "owners" / "HR.xlsx", {
        "Recruiting": {"reason": "temp", "nature": "timing", "expected_month": "2026-07", "action": "June HR action", "accepted": "yes"}
    }).save(d / "answers" / "HR.xlsx")
    run(d, o, P)

    # Re-run June replaces June's item rather than duplicating
    _answer(o / "owners" / "HR.xlsx", {
        "Recruiting": {"reason": "temp", "nature": "timing", "expected_month": "2026-07", "action": "Updated June HR action", "accepted": "yes"}
    }).save(d / "answers" / "HR.xlsx")
    run(d, o, P)

    # Add July data
    p2 = "2026-07"
    with (d / "actuals.csv").open("a", newline="") as f:
        csv.writer(f).writerows([[p2, "4000", "SALES", "", 500000], [p2, "6100", "HR", "=Agency", 80000]])
    with (d / "budget.csv").open("a", newline="") as f:
        csv.writer(f).writerows([[p2, "4000", "SALES", 500000], [p2, "6100", "HR", 30000]])
    with (d / "trial_balance.csv").open("a", newline="") as f:
        csv.writer(f).writerows([[p2, "4000", 500000], [p2, "6100", 80000]])
    (d / "answers" / "HR.xlsx").unlink()
    run(d, o, p2)
    _answer(o / "owners" / "HR.xlsx", {
        "Recruiting": {"reason": "temp2", "nature": "timing", "expected_month": "2026-08", "action": "July HR action", "accepted": "yes"}
    }).save(d / "answers" / "HR.xlsx")
    run(d, o, p2)

    fu = list(load_workbook(o / f"review_{p2}.xlsx")["Follow-ups"].iter_rows(min_row=2, values_only=True))
    assert {(r[0], r[2], r[4]) for r in fu} == {
        (P, "HR", "Updated June HR action"),
        (p2, "HR", "July HR action"),
    }
    with (o / "open_items.csv").open(newline="") as fh:
        rows = list(csv.DictReader(fh))
    assert {(r["opened"], r["cost_center"], r["action"]) for r in rows} == {
        (P, "HR", "Updated June HR action"),
        (p2, "HR", "July HR action"),
    }

def test_mapping_tab_exists(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d); run(d, o, P)
    wb = load_workbook(o / f"review_{P}.xlsx")
    assert "Mapping" in wb.sheetnames
    rows = list(wb["Mapping"].iter_rows(min_row=2, values_only=True))
    assert rows == [list(m) for m in MAP] or rows == list(MAP)

def test_incomplete_fy_outlook_is_draft_and_blocked(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d)  # only Mar-Jun budget; missing Jul-Mar (9 remaining FY months)
    r = run(d, o, P)
    assert any("outlook" in p.lower() for p in r["problems"])
    assert r["status"].startswith("DRAFT")
    assert r["brief"]["outlook"] is None
    brief_sheet = load_workbook(o / f"review_{P}.xlsx")["Brief"]
    assert str(brief_sheet["C1"].value).startswith("DRAFT")

def test_outlook_blocks_when_budgeted_line_missing_future_month(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d)
    # Plant just ONE row worth 1 for each remaining month (missing 5000/TECH, 6000/TECH, 6100/HR)
    rem = [f"2026-{m:02d}" for m in range(7, 13)] + [f"2027-{m:02d}" for m in range(1, 4)]
    with (d / "budget.csv").open("a", newline="") as f:
        csv.writer(f).writerows([[m, "4000", "SALES", 1] for m in rem])
    r = run(d, o, P)
    assert any("outlook" in p.lower() for p in r["problems"])
    assert r["status"].startswith("DRAFT")
    assert r["brief"]["outlook"] is None

@pytest.mark.parametrize("bad", ["12,50", "1,5", "1.200,00"])
def test_money_rejects_invalid_comma_grouping(tmp_path, bad):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d)
    with (d / "actuals.csv").open("a", newline="") as f:
        f.write(f'2026-06,6000,TECH,x,"{bad}"\n')
    with pytest.raises(SystemExit) as exc:
        run(d, o, P)
    msg = str(exc.value)
    assert "actuals.csv" in msg and "row" in msg.lower()

def test_money_accepts_valid_western_and_indian_grouping(tmp_path):
    from bva_load import money
    assert money("1,200.00", "t row 2") == Decimal("1200.00")
    assert money("5,60,000.00", "t row 2") == Decimal("560000.00")
    assert money("-1,23,456.78", "t row 2") == Decimal("-123456.78")
    assert money("1200.00", "t row 2") == Decimal("1200.00")

def test_put_uses_current_row_and_cell_without_max_row():
    import inspect
    import bva_output
    src = inspect.getsource(bva_output.put)
    assert "_current_row" in src
    assert ".cell(" in src
    assert "max_row" not in src
    assert "ws[" not in src

def test_control_totals_required_and_duplicate_rows_warn(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d)
    # Add remaining FY budget months so outlook is complete
    rem = [f"2026-{m:02d}" for m in range(7, 13)] + [f"2027-{m:02d}" for m in range(1, 4)]
    with (d / "budget.csv").open("a", newline="") as f:
        w = csv.writer(f)
        for m in rem:
            w.writerows([[m, "4000", "SALES", 500000], [m, "5000", "TECH", 80000], [m, "6000", "TECH", 20000], [m, "6100", "HR", 30000]])

    # 1. Missing budget control total -> DRAFT
    r_miss = run(d, o, P)
    assert r_miss["status"].startswith("DRAFT")
    assert any("budget control total" in p.lower() for p in r_miss["problems"])

    # 2. Mismatched budget control total -> DRAFT
    bud_sum = Decimal(13 * (500000 + 80000 + 20000 + 30000))
    r_bad = run(d, o, P, budget_total=bud_sum + 1)
    assert r_bad["status"].startswith("DRAFT")
    assert any("budget control total" in p.lower() for p in r_bad["problems"])

    # 3. Matching budget control total -> passes
    r_ok = run(d, o, P, budget_total=bud_sum)
    assert not r_ok["problems"]

    # 4. Forecast loaded without forecast control total -> DRAFT
    fc = [[m, "4000", "SALES", 500000] for m in rem] + [[m, "5000", "TECH", 80000] for m in rem] + [[m, "6000", "TECH", 20000] for m in rem] + [[m, "6100", "HR", 30000] for m in rem]
    write(d, "forecast", ["period", "account", "cost_center", "amount"], fc)
    r_fc_miss = run(d, o, P, budget_total=bud_sum)
    assert r_fc_miss["status"].startswith("DRAFT")
    assert any("forecast control total" in p.lower() for p in r_fc_miss["problems"])

    # 5. Identical duplicate row in budget warns (does NOT reject) when control total matches
    with (d / "budget.csv").open("a", newline="") as f:
        csv.writer(f).writerow(["2026-06", "4000", "SALES", 500000])
    fc_sum = Decimal(9 * (500000 + 80000 + 20000 + 30000))
    r_dup = run(d, o, P, budget_total=bud_sum + 500000, forecast_total=fc_sum)
    assert not r_dup["problems"]
    assert any("duplicate" in w.lower() for w in r_dup["warnings"])

def test_formula_cells_have_number_format(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d)
    run(d, o, P)
    wb = load_workbook(o / f"review_{P}.xlsx")
    assert wb["P&L"]["F2"].number_format == "#,##0.00;(#,##0.00)"
    assert wb["Variances"]["E2"].number_format == "#,##0.00;(#,##0.00)"

def test_open_items_kept_without_answers_and_removed_only_when_rejected(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d)
    run(d, o, P)
    (d / "answers").mkdir()

    # Seed two accepted follow-ups in June: HR (Recruiting) and SALES (Sales)
    _answer(o / "owners" / "HR.xlsx", {
        "Recruiting": {"reason": "r1", "nature": "timing", "expected_month": "2026-07", "action": "HR keep action", "accepted": "yes"}
    }).save(d / "answers" / "HR.xlsx")
    _answer(o / "owners" / "SALES.xlsx", {
        "Sales": {"reason": "r2", "nature": "timing", "expected_month": "2026-07", "action": "Sales remove action", "accepted": "yes"}
    }).save(d / "answers" / "SALES.xlsx")
    run(d, o, P)

    # 1. Re-run with NO answer files at all -> BOTH items kept
    for f in (d / "answers").glob("*.xlsx"):
        f.unlink()
    r_no_ans = run(d, o, P)
    assert {(i["opened"], i["pl_line"], i["cost_center"], i["action"]) for i in r_no_ans["follow_ups"]} == {
        (P, "Recruiting", "HR", "HR keep action"),
        (P, "Sales", "SALES", "Sales remove action"),
    }

    # 2. Blank accepted on HR -> HR kept; accepted=no on SALES -> ONLY SALES removed
    _answer(o / "owners" / "HR.xlsx", {
        "Recruiting": {"reason": "updated", "nature": "timing", "expected_month": "2026-07", "action": "blank acc", "accepted": ""}
    }).save(d / "answers" / "HR.xlsx")
    _answer(o / "owners" / "SALES.xlsx", {
        "Sales": {"reason": "rejected", "nature": "timing", "expected_month": "2026-07", "action": "Sales remove action", "accepted": "no"}
    }).save(d / "answers" / "SALES.xlsx")
    r_rej = run(d, o, P)
    assert {(i["opened"], i["pl_line"], i["cost_center"], i["action"]) for i in r_rej["follow_ups"]} == {
        (P, "Recruiting", "HR", "HR keep action"),
    }

    # 3. July run without answers still shows June's HR item
    p2 = "2026-07"
    with (d / "actuals.csv").open("a", newline="") as f:
        csv.writer(f).writerows([[p2, "4000", "SALES", "", 500000]])
    with (d / "budget.csv").open("a", newline="") as f:
        csv.writer(f).writerows([[p2, "4000", "SALES", 500000]])
    with (d / "trial_balance.csv").open("a", newline="") as f:
        csv.writer(f).writerows([[p2, "4000", 500000]])
    for f in (d / "answers").glob("*.xlsx"):
        f.unlink()
    r_jul = run(d, o, p2)
    assert {(i["opened"], i["pl_line"], i["cost_center"], i["action"]) for i in r_jul["follow_ups"]} == {
        (P, "Recruiting", "HR", "HR keep action"),
    }

def test_accepted_non_timing_blank_action_removes_open_item(tmp_path):
    d, o = tmp_path / "d", tmp_path / "o"
    sample(d)
    run(d, o, P)
    (d / "answers").mkdir()
    _answer(o / "owners" / "HR.xlsx", {
        "Recruiting": {"reason": "r1", "nature": "timing", "expected_month": "2026-07", "action": "Follow up", "accepted": "yes"}
    }).save(d / "answers" / "HR.xlsx")
    assert len(run(d, o, P)["follow_ups"]) == 1

    # Now reclassify as accepted=yes, nature=permanent, blank action -> must remove open item
    _answer(o / "owners" / "HR.xlsx", {
        "Recruiting": {"reason": "r2", "nature": "permanent", "expected_month": "", "action": "", "accepted": "yes"}
    }).save(d / "answers" / "HR.xlsx")
    r = run(d, o, P)
    assert r["follow_ups"] == []
