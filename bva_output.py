#!/usr/bin/env python3
"""Excel, open-items CSV, and run-log writers for local variance review."""
import csv
import hashlib
import json
import re
from collections import Counter
from decimal import Decimal
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from bva_load import ASK

FOLLOW_UP_COLS = ["opened", "pl_line", "cost_center", "expected_month", "action"]
FONT_HEADER = Font(name="Arial", bold=True)
FONT_BODY = Font(name="Arial", bold=False)
MONEY_FMT = "#,##0.00;(#,##0.00)"


def put(ws, row):
    r = ws._current_row + 1
    ws._current_row = r
    font = FONT_HEADER if r == 1 else FONT_BODY
    is_formula_sheet = ws.title in ("P&L", "Variances")
    for col_idx, v in enumerate(row, 1):
        val = float(v) if isinstance(v, Decimal) else v
        c = ws.cell(row=r, column=col_idx, value=val)
        c.font = font
        if isinstance(v, Decimal):
            c.number_format = MONEY_FMT
        elif isinstance(v, str):
            if is_formula_sheet and v.startswith("=") and col_idx in (5, 6, 7):
                c.number_format = MONEY_FMT
            else:
                c.data_type = "s"
                c.quotePrefix = v[:1] in "=+-@"  # block formula injection


def widths(wb):
    for ws in wb:
        for col_idx in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col_idx)].width = 18


def owner_filenames(flagged):
    cost_centers = sorted({f["cost_center"] for f in flagged})
    sanitized = {cc: re.sub(r"[^\w-]", "_", cc) for cc in cost_centers}
    counts = Counter(sanitized.values())
    mapping = {}
    for cc in cost_centers:
        stem = sanitized[cc]
        if counts[stem] > 1:
            suffix = hashlib.sha1(cc.encode("utf-8")).hexdigest()[:6]
            stem = f"{stem}_{suffix}"
        mapping[cc] = f"{stem}.xlsx"
    return mapping


def write_owner_files(out_dir, period, flagged):
    owners_dir = Path(out_dir) / "owners"
    owners_dir.mkdir(parents=True, exist_ok=True)
    # Remove stale owner files from prior runs before writing this run's set.
    for stale in owners_dir.glob("*.xlsx"):
        stale.unlink()

    names = owner_filenames(flagged)
    written = []
    for cc, filename in names.items():
        wb = Workbook()
        ws = wb.active
        ws.title = "Questions"
        put(ws, ["period", "pl_line", "cost_center", "view", "actual", "budget"] + ASK)
        for f in flagged:
            if f["cost_center"] == cc:
                put(ws, [period, f["pl_line"], cc, f["view"], f["actual"], f["budget"]] + [""] * len(ASK))
        widths(wb)
        wb.save(owners_dir / filename)
        written.append(filename)
    return sorted(written)


def update_open_items(out_dir, period, new_items, remove_keys=()):
    # ponytail: single flat CSV for open follow-ups; migrate to SQLite if concurrent users ever appear.
    state = Path(out_dir) / "open_items.csv"
    items_by_key = {}
    if state.exists():
        with state.open(encoding="utf-8-sig", newline="") as fh:
            for row in csv.DictReader(fh):
                k = (row.get("opened", ""), row.get("pl_line", ""), row.get("cost_center", ""))
                items_by_key[k] = row

    for k in remove_keys:
        items_by_key.pop(k, None)
    for item in new_items:
        k = (item["opened"], item["pl_line"], item["cost_center"])
        items_by_key[k] = item

    items = list(items_by_key.values())
    with state.open("w", encoding="utf-8", newline="") as fh:
        w = csv.DictWriter(fh, FOLLOW_UP_COLS)
        w.writeheader()
        w.writerows(items)
    return items


def write_review_workbook(out_dir, period, status, brief, pl_rows, flagged, answers, follow_ups, prompts, act, mp, runlog):
    wb = Workbook()

    ws_brief = wb.active
    ws_brief.title = "Brief"
    put(ws_brief, ["Variance brief", period, status])
    put(ws_brief, ["Month operating profit: actual / budget", brief["month_actual"], brief["month_budget"]])
    put(ws_brief, ["YTD operating profit: actual / budget", brief["ytd_actual"], brief["ytd_budget"]])
    outlook_cell = brief["outlook"] if brief["outlook"] is not None else "DRAFT: incomplete remaining FY months"
    put(ws_brief, ["Full-year operating profit outlook", outlook_cell, brief["outlook_basis"]])
    put(ws_brief, ["Top drivers", "Cost center", "Profit effect", "Owner", "Reason"])
    for d in brief["top_drivers"]:
        put(ws_brief, [d["pl_line"], d["cost_center"], d["effect"], d["owner"], d["reason"], d["warning"]])
    put(ws_brief, ["Decisions needed", ""])

    ws_pl = wb.create_sheet("P&L")
    put(ws_pl, ["view", "pl_line", "type", "actual", "budget", "var_budget", "var_forecast", "prior_year"])
    for r in pl_rows:
        n = ws_pl.max_row + 1
        if r["type"]:
            var_bud_cell = f"=D{n}-E{n}"
            var_fc_cell = f"=D{n}-{r['actual'] - r['var_forecast']}" if r["var_forecast"] != "" else ""
            put(ws_pl, [r["view"], r["pl_line"], r["type"], r["actual"], r["budget"], var_bud_cell, var_fc_cell, r["prior_year"]])
        elif r["pl_line"] == "Operating profit":
            put(ws_pl, [r["view"], r["pl_line"], "", r["actual"], r["budget"]])
        else:
            put(ws_pl, [r["view"], r["pl_line"], "", r["actual"]])

    ws_var = wb.create_sheet("Variances")
    put(ws_var, ["pl_line", "cost_center", "view", "actual", "variance", "budget", "profit_effect", "owner", "status"] + ASK)
    for f in flagged:
        a = answers.get((f["pl_line"], f["cost_center"]))
        n = ws_var.max_row + 1
        put(
            ws_var,
            [
                f["pl_line"],
                f["cost_center"],
                f["view"],
                f["actual"],
                f"=D{n}-F{n}",
                f["budget"],
                f["effect"],
                f["owner"],
                "Answered" if a and a["reason"] else "Awaiting",
            ]
            + [str(a[c]) if a else "" for c in ASK],
        )

    ws_fu = wb.create_sheet("Follow-ups")
    put(ws_fu, FOLLOW_UP_COLS)
    for item in follow_ups:
        put(ws_fu, [item[c] for c in FOLLOW_UP_COLS])

    ws_pr = wb.create_sheet("Prompts")
    put(ws_pr, ["prompt", "account_or_line", "cost_center", "vendor", "amount"])
    for p in prompts:
        put(ws_pr, p)

    ws_dt = wb.create_sheet("Data")
    put(ws_dt, ["period", "account", "cost_center", "vendor", "amount"])
    for r in act:
        put(ws_dt, [r["period"], r["account"], r["cost_center"], r.get("vendor", ""), r["amount"]])

    ws_mp = wb.create_sheet("Mapping")
    put(ws_mp, ["account", "pl_line", "type"])
    for r in mp:
        put(ws_mp, [r["account"], r["pl_line"], r["type"]])

    ws_log = wb.create_sheet("Run log")
    for k, v in runlog.items():
        put(ws_log, [k, json.dumps(v)])

    widths(wb)
    review_file = f"review_{period}.xlsx"
    wb.save(Path(out_dir) / review_file)
    return review_file


def write_runlog(out_dir, period, info):
    (Path(out_dir) / f"runlog_{period}.json").write_text(json.dumps(info, indent=2), encoding="utf-8")
