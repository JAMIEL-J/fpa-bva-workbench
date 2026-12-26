#!/usr/bin/env python3
"""Local variance review. Usage: python bva.py DATA_DIR OUT_DIR --period 2026-06"""
import argparse
import sys
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from bva_load import load_answers, load_inputs, load_mapping, load_owners
from bva_output import update_open_items, write_owner_files, write_review_workbook, write_runlog
from bva_rules import (
    check_control_totals,
    check_inputs,
    compute_brief,
    compute_pl_rows,
    compute_prompts,
    compute_variances,
    duplicate_warnings,
    filter_follow_ups,
    fiscal_year,
    missing_outlook_months,
    missing_owners_for,
    months,
    rejected_follow_up_keys,
    total_by_key,
)


def run(data, out, period, amt=Decimal(10000), pct=Decimal(10), fy_start=4, state_dir=None, budget_total=None, forecast_total=None):
    act, bud, fc, mp, own, tb, hashes = load_inputs(data)
    amap, kind = load_mapping(mp)
    owners = load_owners(own)
    problems = check_inputs(act, bud, fc, tb, period, amap, owners)
    problems.extend(check_control_totals(bud, fc, budget_total, forecast_total))
    warnings = (
        duplicate_warnings("actuals.csv", act)
        + duplicate_warnings("budget.csv", bud)
        + duplicate_warnings("forecast.csv", fc)
    )

    fy, elapsed = fiscal_year(period, fy_start)
    missing_fy = missing_outlook_months(fc, bud, fy, elapsed)
    if missing_fy:
        source_name = "forecast" if fc else "budget"
        problems.append(
            f"Incomplete full-year outlook: missing {source_name} months {', '.join(missing_fy)}"
        )
    ytd = fy[:elapsed]
    views = {"Month": [period], "YTD": ytd}
    A = {v: total_by_key(act, p, amap) for v, p in views.items()}
    B = {v: total_by_key(bud, p, amap) for v, p in views.items()}
    PY = {v: total_by_key(act, [months(x, 12) for x in p], amap) for v, p in views.items()}
    F = {v: total_by_key(fc, p, amap) for v, p in views.items()}

    flagged = compute_variances(views, A, B, kind, owners, amt, pct)
    prompts = compute_prompts(act, A, B, amap, period, amt)

    out_dir = Path(out)
    out_dir.mkdir(parents=True, exist_ok=True)
    # Read returned owner files before replacing owner files on disk.
    answers, problems_answers = load_answers(data, period, flagged, hashes)
    owner_files = write_owner_files(out_dir, period, flagged)

    status = "DRAFT: checks failed" if problems else "Checks passed"
    brief = compute_brief(A, B, fc, bud, fy, elapsed, amap, kind, flagged, answers, prompts)
    pl_rows = compute_pl_rows(views, A, B, F, PY, bool(fc), kind)
    follow_ups = update_open_items(
        state_dir or out_dir,
        period,
        filter_follow_ups(answers, period),
        remove_keys=rejected_follow_up_keys(answers, period),
    )
    missing_owners = missing_owners_for(flagged, answers)

    runlog = {
        "run_time": datetime.now().isoformat(timespec="seconds"),
        "version": "0.1",
        "period": period,
        "amount_limit": str(amt),
        "percent_limit": str(pct),
        "fy_start_month": fy_start,
        "actual_rows": len(act),
        "budget_rows": len(bud),
        "files": hashes,
        "failed_checks": problems,
        "warnings": warnings,
        "unmatched_answers": problems_answers,
    }
    review_file = write_review_workbook(
        out_dir, period, status, brief, pl_rows, flagged, answers, follow_ups, prompts, act, mp, runlog
    )
    write_runlog(out_dir, period, runlog)

    return dict(
        problems=problems,
        warnings=warnings,
        flagged=flagged,
        prompts=prompts,
        unmatched=problems_answers,
        period=period,
        status=status,
        brief=brief,
        pl_rows=pl_rows,
        follow_ups=follow_ups,
        missing_owners=missing_owners,
        owner_files=owner_files,
        review_file=review_file,
        runlog=runlog,
        answers=answers,
    )


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("data")
    ap.add_argument("out")
    ap.add_argument("--period", required=True)
    ap.add_argument("--amount", type=Decimal, default=Decimal(10000))
    ap.add_argument("--percent", type=Decimal, default=Decimal(10))
    ap.add_argument("--fy-start", type=int, default=4)
    ap.add_argument("--budget-total", type=Decimal, default=None)
    ap.add_argument("--forecast-total", type=Decimal, default=None)
    a = ap.parse_args()
    r = run(a.data, a.out, a.period, a.amount, a.percent, a.fy_start, budget_total=a.budget_total, forecast_total=a.forecast_total)
    print(f"{len(r['flagged'])} variances, {len(r['prompts'])} prompts")
    for w in r["warnings"]:
        print("WARN:", w)
    for p in r["problems"] + r["unmatched"]:
        print("CHECK:", p)
    sys.exit(1 if r["problems"] else 0)
