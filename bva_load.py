#!/usr/bin/env python3
"""Input loading and validation for local variance review."""
import csv
import hashlib
import re
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path
from openpyxl import load_workbook

D0 = Decimal(0)
ASK = ["reason", "driver", "nature", "expected_month", "fy_impact", "in_forecast", "action", "accepted"]
BASE_COLS = ["period", "account", "cost_center", "amount"]
VALID_TYPES = ("revenue", "cogs", "opex")
PERIOD_RE = re.compile(r"\d{4}-(0[1-9]|1[0-2])")
MONEY_RE = re.compile(
    r"^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+|\d{1,2}(?:,\d{2})*,\d{3})(?:\.\d{1,2})?$"
)


def money(s, where):
    text = str(s).strip()
    if not MONEY_RE.fullmatch(text):
        sys.exit(f"{where}: bad amount {s!r}")
    try:
        d = Decimal(text.replace(",", ""))
    except InvalidOperation:
        sys.exit(f"{where}: unreadable amount {s!r}")
    if not d.is_finite() or d != d.quantize(Decimal("0.01")):
        sys.exit(f"{where}: bad amount {s!r}")
    return d


def read(folder, name, cols, required=True, hashes=None):
    p = Path(folder) / f"{name}.csv"
    if not p.exists():
        if required:
            sys.exit(f"Missing file: {p.name}")
        return []
    if hashes is not None:
        hashes[p.name] = hashlib.sha256(p.read_bytes()).hexdigest()
    # ponytail: reads entire CSV into memory; switch to streaming/chunked load above ~200k rows.
    with p.open(encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.DictReader(fh))
    if rows and set(cols) - set(rows[0]):
        sys.exit(f"{p.name}: missing columns {sorted(set(cols) - set(rows[0]))}")
    for n, r in enumerate(rows, 2):
        for k in r:
            r[k] = (r[k] or "").strip()
        if "amount" in cols:
            r["amount"] = money(r["amount"], f"{p.name} row {n}")
        if "period" in cols and not PERIOD_RE.fullmatch(r["period"]):
            sys.exit(f"{p.name} row {n}: period must be YYYY-MM")
    return rows


def load_inputs(data):
    hashes = {}
    act = read(data, "actuals", BASE_COLS, hashes=hashes)
    bud = read(data, "budget", BASE_COLS, hashes=hashes)
    fc = read(data, "forecast", BASE_COLS, required=False, hashes=hashes)
    mp = read(data, "mapping", ["account", "pl_line", "type"], hashes=hashes)
    own = read(data, "owners", ["cost_center", "owner_name"], hashes=hashes)
    tb = read(data, "trial_balance", ["period", "account", "amount"], hashes=hashes)
    return act, bud, fc, mp, own, tb, hashes


def load_mapping(mp):
    amap = {}
    for r in mp:
        if r["account"] in amap:
            sys.exit(f"mapping.csv: duplicate account {r['account']}")
        if r["type"] not in VALID_TYPES:
            sys.exit(f"mapping.csv: bad type {r['type']!r}")
        amap[r["account"]] = r
    kind = {r["pl_line"]: r["type"] for r in mp}
    kind["UNMAPPED"] = "opex"
    if any(kind[r["pl_line"]] != r["type"] for r in mp):
        sys.exit("mapping.csv: one P&L line has two types")
    return amap, kind


def load_owners(own):
    return {r["cost_center"]: r["owner_name"] for r in own}


def load_answers(data, period, flagged, hashes):
    answers, unknown = {}, []
    keys = {(f["pl_line"], f["cost_center"]) for f in flagged}
    answers_dir = Path(data) / "answers"
    for p in sorted(answers_dir.glob("*.xlsx")):
        hashes[f"answers/{p.name}"] = hashlib.sha256(p.read_bytes()).hexdigest()
        wb = load_workbook(p, data_only=True)
        try:
            rows = wb.active.iter_rows(values_only=True)
            head = next(rows, None)
            if not head:
                continue
            for row in rows:
                r = dict(zip(head, row))
                k = (str(r.get("pl_line")), str(r.get("cost_center")))
                if r.get("period") != period or k not in keys or k in answers:
                    unknown.append(f"{p.name}: {k}")
                else:
                    answers[k] = {c: ("" if r.get(c) is None else r.get(c)) for c in ASK}
        finally:
            wb.close()
    return answers, [f"Answer not matched: {u}" for u in unknown]
