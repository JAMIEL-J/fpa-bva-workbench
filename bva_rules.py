#!/usr/bin/env python3
"""Business rules and calculations for local variance review."""
from collections import Counter, defaultdict
from decimal import Decimal
from bva_load import D0, money

ORDER = {"revenue": 0, "cogs": 1, "opex": 2}


def check_control_totals(bud, fc, budget_total, forecast_total):
    problems = []
    bud_sum = sum((r["amount"] for r in bud), D0)
    if budget_total is None:
        problems.append("Missing budget control total")
    elif bud_sum != budget_total:
        problems.append(
            f"Budget control total mismatch: expected {budget_total}, got {bud_sum} (diff {bud_sum - budget_total})"
        )
    if fc:
        fc_sum = sum((r["amount"] for r in fc), D0)
        if forecast_total is None:
            problems.append("Missing forecast control total")
        elif fc_sum != forecast_total:
            problems.append(
                f"Forecast control total mismatch: expected {forecast_total}, got {fc_sum} (diff {fc_sum - forecast_total})"
            )
    return problems


def duplicate_warnings(name, rows):
    counts = Counter(
        (r.get("period", ""), r.get("account", ""), r.get("cost_center", ""), r.get("vendor", ""), r.get("amount"))
        for r in rows
    )
    return [
        f"Duplicate row in {name}: {k[0]} {k[1]} {k[2]} {k[4]} appears {n} times"
        for k, n in sorted(counts.items())
        if n > 1
    ]


def months(period, back):
    y, m = map(int, period.split("-"))
    i = y * 12 + m - 1 - back
    return f"{i // 12:04d}-{i % 12 + 1:02d}"


def fiscal_year(period, start):
    m = int(period[5:])
    n = (m - start) % 12
    first = months(period, n)
    return [months(first, -i) for i in range(12)], n + 1


def check_inputs(act, bud, fc, tb, period, amap, owners):
    problems = []
    for a in sorted({r["account"] for r in act + bud + fc} - set(amap)):
        problems.append(f"Unmapped account {a}")
    for c in sorted({r["cost_center"] for r in act + bud} - set(owners)):
        problems.append(f"No owner for cost center {c}")
    diff = defaultdict(Decimal)
    for r in act:
        if r["period"] == period:
            diff[r["account"]] += r["amount"]
    for r in tb:
        if r["period"] == period:
            diff[r["account"]] -= r["amount"]
    problems += [f"Trial balance mismatch {a}: {v}" for a, v in sorted(diff.items()) if v]
    if not any(r["period"] == period for r in tb):
        problems.append("No trial balance for close month")
    return problems


def total_by_key(rows, periods, amap):
    t = defaultdict(Decimal)
    for r in rows:
        if r["period"] in periods:
            pl_line = amap[r["account"]]["pl_line"] if r["account"] in amap else "UNMAPPED"
            t[(pl_line, r["cost_center"])] += r["amount"]
    return t


def profit_for(totals, kind):
    return sum((x if kind[k[0]] == "revenue" else -x for k, x in totals.items()), D0)


def compute_variances(views, A, B, kind, owners, amt, pct):
    flagged = []
    for key in sorted(set().union(*A.values(), *B.values())):
        hit = []
        for v in views:
            a, b = A[v].get(key, D0), B[v].get(key, D0)
            d = a - b
            if abs(d) >= amt and (b == 0 or abs(d) * 100 >= pct * abs(b)):
                hit.append(v)
        if hit:
            v = hit[0]
            a, b = A[v].get(key, D0), B[v].get(key, D0)
            effect = a - b if kind[key[0]] == "revenue" else b - a
            flagged.append(
                dict(
                    pl_line=key[0],
                    cost_center=key[1],
                    view=v,
                    actual=a,
                    budget=b,
                    effect=effect,
                    owner=owners.get(key[1], "UNASSIGNED"),
                )
            )
    return flagged


def compute_prompts(act, A, B, amap, period, amt):
    prompts = []
    hist = [months(period, i) for i in (1, 2, 3)]
    by = defaultdict(lambda: defaultdict(Decimal))
    for r in act:
        by[(r["account"], r["cost_center"], r.get("vendor", ""))][r["period"]] += r["amount"]
    for k, p in sorted(by.items()):
        now = p.get(period, D0)
        old = [p.get(x, D0) for x in hist]
        cost = amap.get(k[0], {}).get("type") in ("cogs", "opex")
        if cost and k[2] and all(o > 0 for o in old) and now * 10 < sum(old) / 3:
            prompts.append(("Possibly missing cost", *k, (sum(old) / 3).quantize(Decimal("0.01"))))
        if now and abs(now) >= amt and not any(v for x, v in p.items() if x < period):
            prompts.append(("New spend or revenue", *k, now))
    am, bm = A["Month"], B["Month"]
    for key in sorted(set(am) | set(bm)):
        if am.get(key, D0) and not bm.get(key, D0):
            prompts.append(("Unbudgeted", key[0], key[1], "", am[key]))
        if bm.get(key, D0) and not am.get(key, D0):
            prompts.append(("Unspent budget", key[0], key[1], "", bm[key]))
    return prompts


def missing_outlook_months(fc, bud, fy, elapsed):
    """Return sorted future FY months missing any budgeted (account, cost_center) row.

    Real zeros must be supplied as explicit 0 rows.
    """
    source_rows = fc or bud
    expected_keys = {(r["account"], r["cost_center"]) for r in bud}
    present = {(r["period"], r["account"], r["cost_center"]) for r in source_rows}
    if not expected_keys:
        present_periods = {r["period"] for r in source_rows}
        return [m for m in fy[elapsed:] if m not in present_periods]
    return [
        m for m in fy[elapsed:]
        if any((m, acct, cc) not in present for acct, cc in expected_keys)
    ]


def compute_brief(A, B, fc, bud, fy, elapsed, amap, kind, flagged, answers, prompts):
    remaining = fy[elapsed:]
    missing = missing_outlook_months(fc, bud, fy, elapsed)
    source_name = "forecast" if fc else "budget"
    if missing:
        outlook = None
        outlook_basis = f"Blocked: incomplete {source_name} coverage for months ({', '.join(missing)})"
    else:
        rest = profit_for(total_by_key(fc or bud, remaining, amap), kind)
        adj = D0
        for f in flagged:
            a = answers.get((f["pl_line"], f["cost_center"]), {})
            if (
                str(a.get("accepted", "")).lower() == "yes"
                and str(a.get("nature", "")).lower() == "permanent"
                and str(a.get("in_forecast", "")).lower() != "yes"
                and a.get("fy_impact") not in ("", None)
            ):
                x = money(a["fy_impact"], "fy_impact")
                adj += x if kind[f["pl_line"]] == "revenue" else -x
        outlook = profit_for(A["YTD"], kind) + rest + adj
        outlook_basis = "forecast" if fc else "budget for remaining months"

    top_drivers = []
    for f in sorted(flagged, key=lambda item: -abs(item["effect"]))[:3]:
        a = answers.get((f["pl_line"], f["cost_center"]), {})
        ok = str(a.get("accepted", "")).lower() == "yes"
        warn = any(
            x[0] == "Possibly missing cost"
            and x[2] == f["cost_center"]
            and amap.get(x[1], {}).get("pl_line") == f["pl_line"]
            for x in prompts
        )
        top_drivers.append(
            dict(
                pl_line=f["pl_line"],
                cost_center=f["cost_center"],
                effect=f["effect"],
                owner=f["owner"],
                reason=str(a["reason"]) if ok else "Awaiting accepted answer",
                warning="CHECK: possibly missing cost, may not be a real saving" if warn else "",
            )
        )

    return dict(
        month_actual=profit_for(A["Month"], kind),
        month_budget=profit_for(B["Month"], kind),
        ytd_actual=profit_for(A["YTD"], kind),
        ytd_budget=profit_for(B["YTD"], kind),
        outlook=outlook,
        outlook_basis=outlook_basis,
        top_drivers=top_drivers,
    )


def compute_pl_rows(views, A, B, F, PY, has_forecast, kind):
    rows = []
    for v in views:
        lines = sorted({k[0] for k in set(A[v]) | set(B[v])}, key=lambda l: (ORDER[kind[l]], l))
        has_py = any(PY[v].values())
        s = lambda src, line: sum((x for k, x in src[v].items() if k[0] == line), D0)
        for line in lines:
            a_val = s(A, line)
            b_val = s(B, line)
            f_val = s(F, line)
            py_val = s(PY, line)
            rows.append(
                dict(
                    view=v,
                    pl_line=line,
                    type=kind[line],
                    actual=a_val,
                    budget=b_val,
                    var_budget=a_val - b_val,
                    var_forecast=(a_val - f_val) if has_forecast else "",
                    prior_year=py_val if has_py else "",
                )
            )
        rev = sum((s(A, line) for line in lines if kind[line] == "revenue"), D0)
        gp = rev - sum((s(A, line) for line in lines if kind[line] == "cogs"), D0)
        gm = (gp * 100 / rev).quantize(Decimal("0.1")) if rev else "n/a"
        rows.append(dict(view=v, pl_line="Gross profit", type="", actual=gp, budget="", var_budget="", var_forecast="", prior_year=""))
        rows.append(dict(view=v, pl_line="Gross margin %", type="", actual=gm, budget="", var_budget="", var_forecast="", prior_year=""))
        rows.append(
            dict(
                view=v,
                pl_line="Operating profit",
                type="",
                actual=profit_for(A[v], kind),
                budget=profit_for(B[v], kind),
                var_budget="",
                var_forecast="",
                prior_year="",
            )
        )
    return rows


def filter_follow_ups(answers, period):
    items = []
    for (pl_line, cost_center), a in answers.items():
        if str(a.get("accepted", "")).lower() == "yes" and (
            str(a.get("nature", "")).lower() == "timing" or a.get("action")
        ):
            items.append(
                dict(
                    opened=period,
                    pl_line=pl_line,
                    cost_center=cost_center,
                    expected_month=str(a.get("expected_month", "")),
                    action=str(a.get("action", "")),
                )
            )
    return items


def rejected_follow_up_keys(answers, period):
    keys = set()
    for (pl_line, cost_center), a in answers.items():
        accepted = str(a.get("accepted", "")).strip().lower()
        nature = str(a.get("nature", "")).strip().lower()
        action = str(a.get("action", "")).strip()
        if accepted == "no" or (accepted == "yes" and nature != "timing" and not action):
            keys.add((period, pl_line, cost_center))
    return keys


def missing_owners_for(flagged, answers):
    return sorted({f["cost_center"] for f in flagged if (f["pl_line"], f["cost_center"]) not in answers})
