#!/usr/bin/env python3
"""Config-driven recipe converter: turns an ERP Excel export into canonical actuals.csv.

All layout settings, header names, delimiters, and skip markers live in recipe.json.
No source column names or column positions are hardcoded here.
"""
import csv
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
import json
from pathlib import Path
import re
from openpyxl import load_workbook

D0 = Decimal("0.00")
Q2 = Decimal("0.01")
NUM_GROUP_RE = re.compile(
    r"^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+|\d{1,2}(?:,\d{2})*,\d{3})(?:\.\d{1,2})?$"
)


class RecipeError(ValueError):
    """Raised when a recipe run cannot safely produce output."""


def _text(value):
    return "" if value is None else str(value).strip()


def _parse_amount(raw, row_num, negative_parens=True):
    if raw is None:
        return D0
    if isinstance(raw, (int, float, Decimal)) and not isinstance(raw, bool):
        d = Decimal(str(raw))
        if not d.is_finite():
            raise RecipeError(f"Row {row_num}: invalid amount {raw!r}")
        return d.quantize(Q2)

    s = _text(raw)
    if not s:
        return D0
    neg = False
    if negative_parens and s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
    if not NUM_GROUP_RE.fullmatch(s):
        raise RecipeError(f"Row {row_num}: unreadable amount {raw!r}")
    try:
        d = Decimal(s.replace(",", ""))
    except InvalidOperation:
        raise RecipeError(f"Row {row_num}: unreadable amount {raw!r}")
    if neg:
        d = -d
    return d.quantize(Q2)


def _parse_period(raw, date_format, row_num):
    if isinstance(raw, datetime):
        return f"{raw.year:04d}-{raw.month:02d}"
    if isinstance(raw, date):
        return f"{raw.year:04d}-{raw.month:02d}"
    s = _text(raw)
    try:
        dt = datetime.strptime(s, date_format)
    except ValueError:
        raise RecipeError(f"Row {row_num}: date {raw!r} does not match format {date_format}")
    return f"{dt.year:04d}-{dt.month:02d}"


def _load_mapping(mapping_path, map_cols):
    acct_col = map_cols["account"]
    type_col = map_cols["type"]
    mapping = {}
    with Path(mapping_path).open(encoding="utf-8-sig", newline="") as fh:
        reader = csv.DictReader(fh)
        for row in reader:
            acct = _text(row.get(acct_col))
            kind = _text(row.get(type_col)).lower()
            if not acct:
                continue
            if acct in mapping:
                raise RecipeError(f"Duplicate account in mapping file: {acct}")
            mapping[acct] = kind
    return mapping


def _find_header_row(rows, required_headers):
    """Locate the first row containing every required header name (matched by name, not position)."""
    best_match = None
    best_missing = list(required_headers.values())
    for idx, row in enumerate(rows):
        cells = [_text(v) for v in row]
        col_map = {}
        missing = []
        for role, header_name in required_headers.items():
            if header_name in cells:
                col_map[role] = cells.index(header_name)
            else:
                missing.append(header_name)
        if not missing:
            return idx, col_map
        if len(missing) < len(best_missing):
            best_missing = missing
            best_match = idx
    if best_match is not None:
        raise RecipeError(
            f"Missing required header(s) on row {best_match + 1}: {', '.join(best_missing)}"
        )
    raise RecipeError(f"Missing required header(s): {', '.join(required_headers.values())}")


def run_recipe(export_path, recipe_path, mapping_path, output_path):
    """Transform an Excel export using recipe.json and write canonical output CSV only if all checks pass."""
    recipe = json.loads(Path(recipe_path).read_text(encoding="utf-8"))
    columns = recipe["columns"]
    date_format = recipe["date_format"]
    acct_delim = recipe.get("account_code_delimiter", "")
    acct_idx = recipe.get("account_code_index", 0)
    cc_map = recipe.get("cost_center_map", {})
    subtotal_prefixes = tuple(recipe.get("subtotal_prefixes", []))
    grand_total_labels = set(recipe.get("grand_total_labels", []))
    footer_markers = set(recipe.get("footer_markers", []))
    negative_parens = bool(recipe.get("negative_parens", True))
    revenue_types = {t.lower() for t in recipe.get("revenue_types", ["revenue"])}
    out_cols = recipe["output_columns"]
    map_types = _load_mapping(mapping_path, recipe["mapping_columns"])

    wb = load_workbook(export_path, data_only=True, read_only=True)
    try:
        sheet_name = recipe.get("sheet")
        ws = wb[sheet_name] if sheet_name else wb.active
        all_rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    header_idx, col_pos = _find_header_row(all_rows, columns)

    output_rows = []
    sum_dr = D0
    sum_cr = D0
    grand_total = None

    for offset, row in enumerate(all_rows[header_idx + 1:], start=header_idx + 2):
        texts = [_text(v) for v in row]
        if not any(texts):
            continue
        if footer_markers and any(t in footer_markers for t in texts):
            break

        if grand_total_labels and any(t in grand_total_labels for t in texts):
            gt_dr = _parse_amount(row[col_pos["debit"]], offset, negative_parens)
            gt_cr = _parse_amount(row[col_pos["credit"]], offset, negative_parens)
            grand_total = (gt_dr, gt_cr)
            continue

        raw_acct = _text(row[col_pos["account"]])
        if subtotal_prefixes and raw_acct.startswith(subtotal_prefixes):
            continue

        period = _parse_period(row[col_pos["date"]], date_format, offset)
        acct_code = raw_acct.split(acct_delim)[acct_idx].strip() if acct_delim else raw_acct
        if acct_code not in map_types:
            raise RecipeError(f"Row {offset}: unknown account {acct_code!r} (add it to the mapping file)")

        raw_cc = _text(row[col_pos["cost_center"]])
        if raw_cc not in cc_map:
            raise RecipeError(f"Row {offset}: unknown department {raw_cc!r} (add it to recipe cost_center_map)")
        cost_center = cc_map[raw_cc]

        vendor = _text(row[col_pos["vendor"]])
        dr = _parse_amount(row[col_pos["debit"]], offset, negative_parens)
        cr = _parse_amount(row[col_pos["credit"]], offset, negative_parens)
        sum_dr += dr
        sum_cr += cr

        acct_type = map_types[acct_code]
        amount = (cr - dr) if acct_type in revenue_types else (dr - cr)

        record = {
            "period": period,
            "account": acct_code,
            "cost_center": cost_center,
            "vendor": vendor,
            "amount": f"{amount.quantize(Q2):.2f}",
        }
        output_rows.append([record[c] for c in out_cols])

    if grand_total is None:
        raise RecipeError("Missing Grand Total row in export")
    gt_dr, gt_cr = grand_total
    if sum_dr != gt_dr or sum_cr != gt_cr:
        raise RecipeError(
            f"Grand Total mismatch: computed Debit={sum_dr:.2f}, Credit={sum_cr:.2f} "
            f"vs Grand Total Debit={gt_dr:.2f}, Credit={gt_cr:.2f}"
        )

    out_path = Path(output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with out_path.open("w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(out_cols)
        w.writerows(output_rows)

    return {
        "rows": len(output_rows),
        "debit_total": sum_dr,
        "credit_total": sum_cr,
        "output_path": str(out_path),
    }
