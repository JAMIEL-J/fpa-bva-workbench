#!/usr/bin/env python3
"""Local Flask + Waitress analyst screen for the Monthly Variance Review tool.

Bound strictly to 127.0.0.1. No external requests, CDNs, or telemetry.
"""
import csv
from decimal import Decimal, InvalidOperation
import hmac
import io
import os
from pathlib import Path
import re
import secrets
import shutil
import threading
import webbrowser
import zipfile

from flask import Flask, abort, render_template, request, send_file, session
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from werkzeug.utils import secure_filename

import bva

PERIOD_RE = re.compile(r"^\d{4}-(0[1-9]|1[0-2])$")
DEFAULT_WORK_DIR = Path(__file__).resolve().parent / "work"
SAMPLE_DATA_DIR = Path(__file__).resolve().parent / "sample_data"
SAMPLE_BUDGET_TOTAL = "2520000"
DEFAULT_SETTINGS = {
    "period": "2026-06",
    "amount": "10000",
    "percent": "10",
    "fy_start": "4",
    "budget_total": "",
    "forecast_total": "",
}

CSV_FIELDS = [
    ("actuals", "Actuals", True),
    ("budget", "Budget", True),
    ("forecast", "Forecast", False),
    ("mapping", "Account Mapping", True),
    ("owners", "Owners", True),
    ("trial_balance", "Trial Balance", True),
]

CSV_GUIDE = {
    "actuals": {
        "columns": "period, account, cost_center, amount (+ optional vendor)",
        "example": "2026-06, 5000, TECH, 80000.00, AWS",
        "note": "Include prior months (and prior year if available) for prompts & YoY.",
    },
    "budget": {
        "columns": "period, account, cost_center, amount",
        "example": "2026-06, 5000, TECH, 80000.00",
        "note": "Full fiscal year rows for YTD and full-year outlook.",
    },
    "forecast": {
        "columns": "period, account, cost_center, amount",
        "example": "2026-07, 5000, TECH, 82000.00",
        "note": "Optional. If blank, budget is used for remaining months.",
    },
    "mapping": {
        "columns": "account, pl_line, type",
        "example": "5000, Hosting, cogs",
        "note": "type must be revenue, cogs, or opex. No duplicate accounts.",
    },
    "owners": {
        "columns": "cost_center, owner_name",
        "example": "TECH, Ravi",
        "note": "Maps each cost center to the person who explains variances.",
    },
    "trial_balance": {
        "columns": "period, account, amount",
        "example": "2026-06, 4000, 560000.00",
        "note": "Tied by account against actuals for the close month.",
    },
}

MAX_PREVIEW_ROWS = 200


def _validate_period(period):
    p = (period or "").strip()
    if not PERIOD_RE.fullmatch(p):
        raise ValueError("Close period must be in YYYY-MM format (for example, 2026-06).")
    return p


def _parse_decimal(raw, label):
    text = (raw or "").strip().replace(",", "")
    try:
        val = Decimal(text)
    except InvalidOperation:
        raise ValueError(f"{label} must be a valid number (got {raw!r}).")
    if not val.is_finite() or val < 0:
        raise ValueError(f"{label} must be a non-negative number (got {raw!r}).")
    return val


def _parse_optional_total(raw, label):
    text = (raw or "").strip().replace(",", "")
    if not text:
        return None
    try:
        val = Decimal(text)
    except InvalidOperation:
        raise ValueError(f"{label} must be a valid number (got {raw!r}).")
    if not val.is_finite():
        raise ValueError(f"{label} must be a finite number (got {raw!r}).")
    return val


def _parse_fy_start(raw):
    try:
        val = int((raw or "").strip())
    except ValueError:
        raise ValueError(f"Fiscal year start month must be a whole number from 1 to 12 (got {raw!r}).")
    if not 1 <= val <= 12:
        raise ValueError(f"Fiscal year start month must be between 1 and 12 (got {val}).")
    return val


def _resolve_work_dir(raw, fallback):
    text = (raw or "").strip()
    if not text:
        return Path(fallback).resolve()
    return Path(text).expanduser().resolve()


def _period_dirs(work_dir, period):
    """Build inputs/outputs paths for a validated YYYY-MM period."""
    p = _validate_period(period)
    base = Path(work_dir).resolve() / p
    return base / "inputs", base / "outputs"


def _list_saved(inputs_dir):
    saved_csvs = {
        key for key, _, _ in CSV_FIELDS if (inputs_dir / f"{key}.csv").is_file()
    }
    answers_dir = inputs_dir / "answers"
    saved_answers = sorted(p.name for p in answers_dir.glob("*.xlsx")) if answers_dir.is_dir() else []
    return saved_csvs, saved_answers


def _detect_csv_slot(filename, raw_bytes):
    """Match an uploaded CSV to its canonical slot by filename or header columns."""
    lower = secure_filename(filename).lower()
    exact = {f"{key}.csv": key for key, _, _ in CSV_FIELDS}
    if lower in exact:
        return exact[lower]

    try:
        first_line = raw_bytes.decode("utf-8-sig", errors="ignore").splitlines()[0]
        headers = {h.strip().lower() for h in next(csv.reader([first_line])) if h.strip()}
    except (IndexError, StopIteration):
        headers = set()

    if {"account", "pl_line", "type"} <= headers:
        return "mapping"
    if {"cost_center", "owner_name"} <= headers:
        return "owners"
    if {"period", "account", "amount"} <= headers and "cost_center" not in headers:
        return "trial_balance"
    if {"period", "account", "cost_center", "amount"} <= headers:
        if any(tok in lower for tok in ("forecast", "fcst")):
            return "forecast"
        if any(tok in lower for tok in ("budget", "bud", "plan")):
            return "budget"
        if "vendor" in headers or any(tok in lower for tok in ("actual", "act", "gl", "ledger")):
            return "actuals"
    return None


ALLOWED_HOSTS = {"127.0.0.1", "localhost", "::1"}


def _host_without_port(host_header):
    raw = (host_header or "").strip().lower()
    if raw.startswith("["):
        end = raw.find("]")
        return raw[1:end] if end != -1 else raw
    return raw.rsplit(":", 1)[0] if ":" in raw else raw


def _stage_or_save_uploads(files, inputs_dir, staging_dir):
    """Save canonical CSVs directly; stage non-canonical dropzone CSVs for user confirmation."""
    inputs_dir.mkdir(parents=True, exist_ok=True)
    exact = {f"{key}.csv": key for key, _, _ in CSV_FIELDS}
    pending = []

    for idx, f in enumerate(files.getlist("csv_files")):
        if f and f.filename:
            safe = secure_filename(f.filename)
            if not safe or not safe.lower().endswith(".csv"):
                raise ValueError(f"Expected a .csv file (got {f.filename!r}).")
            raw = f.read()
            if safe.lower() in exact:
                (inputs_dir / f"{exact[safe.lower()]}.csv").write_bytes(raw)
            else:
                staging_dir.mkdir(parents=True, exist_ok=True)
                staged_name = f"{idx}_{safe}"
                (staging_dir / staged_name).write_bytes(raw)
                pending.append({
                    "staged": staged_name,
                    "original": f.filename,
                    "guess": _detect_csv_slot(safe, raw) or "",
                })

    # Individual explicit file slots (user explicitly chose the slot)
    for key, label, _ in CSV_FIELDS:
        f = files.get(key)
        if f and f.filename:
            safe = secure_filename(f.filename)
            if not safe or not safe.lower().endswith(".csv"):
                raise ValueError(f"{label}: please upload a .csv file (got {f.filename!r}).")
            f.save(inputs_dir / f"{key}.csv")

    for f in files.getlist("answers"):
        if f and f.filename:
            safe = secure_filename(f.filename)
            if not safe or not safe.lower().endswith(".xlsx"):
                raise ValueError(f"Owner answer file must be .xlsx (got {f.filename!r}).")
            answers_dir = inputs_dir / "answers"
            answers_dir.mkdir(parents=True, exist_ok=True)
            f.save(answers_dir / safe)
    return pending


def _fmt_money(val):
    if val is None or val == "":
        return ""
    if isinstance(val, Decimal):
        num = val
    elif isinstance(val, (int, float)) and not isinstance(val, bool):
        num = Decimal(str(val))
    else:
        return str(val)
    if num < 0:
        return f"({abs(num):,.2f})"
    return f"{num:,.2f}"


def _fmt_cell(val):
    if val is None:
        return ""
    if isinstance(val, (Decimal, float)):
        return _fmt_money(val)
    if isinstance(val, int) and not isinstance(val, bool):
        return f"{val:,}"
    return str(val)


def _read_workbook_preview(xlsx_path, max_rows=MAX_PREVIEW_ROWS):
    """Read an .xlsx file into a list of sheet dicts for the spreadsheet preview grid.

    ponytail: caps each sheet at max_rows in the HTML view so huge Data tabs stay fast;
    full file is always available via the Download button.
    """
    p = Path(xlsx_path)
    if not p.is_file():
        return []
    wb = load_workbook(io.BytesIO(p.read_bytes()), data_only=False, read_only=True)
    sheets = []
    try:
        for name in wb.sheetnames:
            ws = wb[name]
            rows = []
            max_cols = 0
            truncated = False
            for idx, row in enumerate(ws.iter_rows(values_only=False), 1):
                if idx > max_rows:
                    truncated = True
                    break
                cells = []
                for c in row:
                    v = c.value
                    is_num = isinstance(v, (int, float, Decimal)) and not isinstance(v, bool)
                    # Check actual Excel data_type so escaped text like '=Agency' is NOT styled as a formula
                    is_formula = getattr(c, "data_type", None) == "f"
                    cells.append({
                        "text": _fmt_cell(v) if is_num else ("" if v is None else str(v)),
                        "is_num": is_num,
                        "is_formula": is_formula,
                        "is_neg": is_num and Decimal(str(v)) < 0,
                    })
                if len(cells) > max_cols:
                    max_cols = len(cells)
                rows.append({"num": idx, "cells": cells})
            # Pad shorter rows so the grid stays rectangular like Excel
            for r in rows:
                pad = max_cols - len(r["cells"])
                if pad > 0:
                    r["cells"].extend({"text": "", "is_num": False, "is_formula": False, "is_neg": False} for _ in range(pad))
            sheets.append({
                "name": name,
                "cols": [get_column_letter(i) for i in range(1, max_cols + 1)],
                "rows": rows,
                "truncated": truncated,
                "max_rows": max_rows,
            })
    finally:
        wb.close()
    return sheets


def _normalize_result(result, outputs_dir, period):
    result.setdefault("period", period)
    result.setdefault("problems", [])
    result.setdefault("flagged", [])
    result.setdefault("prompts", [])
    result.setdefault("unmatched", [])
    result.setdefault("brief", {})
    result.setdefault("pl_rows", [])
    result.setdefault("follow_ups", [])
    result.setdefault("missing_owners", [])
    result.setdefault("owner_files", [])
    result.setdefault("review_file", str(outputs_dir / f"review_{period}.xlsx"))
    result.setdefault("runlog", {})
    result.setdefault("answers", {})
    result.setdefault("status", "DRAFT: checks failed" if result["problems"] else "Checks passed")
    return result


def create_app(work_dir=None):
    app = Flask(__name__)
    # ponytail: single-user local tool keeps latest run metadata in process memory
    app.secret_key = secrets.token_hex(32)
    app.config["WORK_DIR"] = str(Path(work_dir or DEFAULT_WORK_DIR).resolve())
    app.config["RUN_STATE"] = {}
    app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024
    app.config["PROPAGATE_EXCEPTIONS"] = False

    def _get_csrf_token():
        token = session.get("_csrf")
        if not token:
            token = secrets.token_urlsafe(32)
            session["_csrf"] = token
        return token

    @app.context_processor
    def _inject_csrf():
        return {"csrf_token": _get_csrf_token()}

    @app.before_request
    def _security_checks():
        if _host_without_port(request.host) not in ALLOWED_HOSTS:
            abort(403)
        if request.method == "POST":
            expected = session.get("_csrf", "")
            supplied = request.form.get("csrf_token", "")
            if not expected or not supplied or not hmac.compare_digest(expected, supplied):
                abort(403)

    app.jinja_env.filters["fmt_money"] = _fmt_money
    app.jinja_env.filters["fmt_cell"] = _fmt_cell

    def _base_context(form=None, result=None, excel_sheets=None, pending_files=None, error=None, notice=None):
        current_form = dict(DEFAULT_SETTINGS)
        current_form["work_dir"] = app.config["WORK_DIR"]
        if form:
            current_form.update(form)
        try:
            in_dir, _ = _period_dirs(current_form["work_dir"], current_form["period"])
            saved_csvs, saved_answers = _list_saved(in_dir)
        except ValueError:
            saved_csvs, saved_answers = set(), []
        return dict(
            form=current_form,
            csv_fields=CSV_FIELDS,
            csv_guide=CSV_GUIDE,
            saved_csvs=saved_csvs,
            saved_answers=saved_answers,
            sample_available=SAMPLE_DATA_DIR.is_dir(),
            result=result,
            excel_sheets=excel_sheets or [],
            pending_files=pending_files or [],
            error=error,
            notice=notice,
        )

    def _execute_and_render(
        form, inputs_dir, outputs_dir, period, amt, pct, fy_start,
        budget_total=None, forecast_total=None, notice=None,
    ):
        outputs_dir.mkdir(parents=True, exist_ok=True)
        work_root = Path(form["work_dir"]).resolve()
        result = bva.run(
            inputs_dir, outputs_dir, period,
            amt=amt, pct=pct, fy_start=fy_start,
            state_dir=work_root,
            budget_total=budget_total, forecast_total=forecast_total,
        )
        result = _normalize_result(result, outputs_dir, period)

        rf = Path(result["review_file"])
        review_path = (rf if rf.is_absolute() else outputs_dir / rf.name).resolve()
        excel_sheets = _read_workbook_preview(review_path)

        app.config["RUN_STATE"][period] = {
            "work_dir": str(Path(form["work_dir"]).resolve()),
            "outputs_dir": str(outputs_dir),
            "owner_files": list(result["owner_files"]),
            "review_file": str(review_path),
            "form": dict(form),
            "result": result,
            "excel_sheets": excel_sheets,
        }
        app.config["LAST_PERIOD"] = period
        return render_template(
            "index.html",
            **_base_context(form=form, result=result, excel_sheets=excel_sheets, notice=notice),
        )

    @app.get("/")
    def index():
        last_period = app.config.get("LAST_PERIOD")
        state = app.config["RUN_STATE"].get(last_period) if last_period else None
        if state and state.get("result") is not None:
            return render_template(
                "index.html",
                **_base_context(
                    form=state.get("form"),
                    result=state.get("result"),
                    excel_sheets=state.get("excel_sheets"),
                ),
            )
        return render_template("index.html", **_base_context())

    @app.post("/load-sample")
    def load_sample():
        if not SAMPLE_DATA_DIR.is_dir():
            return render_template("index.html", **_base_context(error="sample_data folder not found.")), 404
        form = dict(DEFAULT_SETTINGS)
        form["work_dir"] = (request.form.get("work_dir") or app.config["WORK_DIR"]).strip()
        form["budget_total"] = SAMPLE_BUDGET_TOTAL
        try:
            work_root = _resolve_work_dir(form["work_dir"], app.config["WORK_DIR"])
            form["work_dir"] = str(work_root)
            period = form["period"]
            inputs_dir, outputs_dir = _period_dirs(work_root, period)
            inputs_dir.mkdir(parents=True, exist_ok=True)
            for csv_file in SAMPLE_DATA_DIR.glob("*.csv"):
                shutil.copy2(csv_file, inputs_dir / csv_file.name)
            return _execute_and_render(
                form, inputs_dir, outputs_dir, period,
                amt=Decimal(DEFAULT_SETTINGS["amount"]),
                pct=Decimal(DEFAULT_SETTINGS["percent"]),
                fy_start=int(DEFAULT_SETTINGS["fy_start"]),
                budget_total=Decimal(SAMPLE_BUDGET_TOTAL),
                notice="Loaded sample_data CSVs for 2026-06 and ran the variance review.",
            )
        except (ValueError, SystemExit) as exc:
            msg = str(exc.code if isinstance(exc, SystemExit) else exc).strip()
            return render_template("index.html", **_base_context(form=form, error=msg)), 400

    @app.post("/run")
    def run_review():
        form = {
            "work_dir": (request.form.get("work_dir") or app.config["WORK_DIR"]).strip(),
            "period": (request.form.get("period") or DEFAULT_SETTINGS["period"]).strip(),
            "amount": (request.form.get("amount") or DEFAULT_SETTINGS["amount"]).strip(),
            "percent": (request.form.get("percent") or DEFAULT_SETTINGS["percent"]).strip(),
            "fy_start": (request.form.get("fy_start") or DEFAULT_SETTINGS["fy_start"]).strip(),
            "budget_total": (request.form.get("budget_total") or "").strip(),
            "forecast_total": (request.form.get("forecast_total") or "").strip(),
        }
        try:
            period = _validate_period(form["period"])
            amt = _parse_decimal(form["amount"], "Amount limit")
            pct = _parse_decimal(form["percent"], "Percent limit")
            fy_start = _parse_fy_start(form["fy_start"])
            budget_total = _parse_optional_total(form["budget_total"], "Budget total")
            forecast_total = _parse_optional_total(form["forecast_total"], "Forecast total")
            work_root = _resolve_work_dir(form["work_dir"], app.config["WORK_DIR"])
            inputs_dir, outputs_dir = _period_dirs(work_root, period)

            staging_dir = (work_root / period / "staging").resolve()
            if staging_dir.exists():
                shutil.rmtree(staging_dir)
            pending = _stage_or_save_uploads(request.files, inputs_dir, staging_dir)
            form["work_dir"] = str(work_root)
            if pending:
                return render_template(
                    "index.html",
                    **_base_context(
                        form=form,
                        pending_files=pending,
                        notice="Please confirm which file is which before running the review.",
                    ),
                )
            return _execute_and_render(
                form, inputs_dir, outputs_dir, period, amt, pct, fy_start,
                budget_total=budget_total, forecast_total=forecast_total,
            )
        except (ValueError, SystemExit) as exc:
            msg = str(exc.code if isinstance(exc, SystemExit) else exc).strip()
            if not msg:
                msg = "Run stopped due to an input validation error."
            return render_template("index.html", **_base_context(form=form, error=msg)), 400

    @app.post("/confirm-upload")
    def confirm_upload():
        form = {
            "work_dir": (request.form.get("work_dir") or app.config["WORK_DIR"]).strip(),
            "period": (request.form.get("period") or DEFAULT_SETTINGS["period"]).strip(),
            "amount": (request.form.get("amount") or DEFAULT_SETTINGS["amount"]).strip(),
            "percent": (request.form.get("percent") or DEFAULT_SETTINGS["percent"]).strip(),
            "fy_start": (request.form.get("fy_start") or DEFAULT_SETTINGS["fy_start"]).strip(),
            "budget_total": (request.form.get("budget_total") or "").strip(),
            "forecast_total": (request.form.get("forecast_total") or "").strip(),
        }
        try:
            period = _validate_period(form["period"])
            amt = _parse_decimal(form["amount"], "Amount limit")
            pct = _parse_decimal(form["percent"], "Percent limit")
            fy_start = _parse_fy_start(form["fy_start"])
            budget_total = _parse_optional_total(form["budget_total"], "Budget total")
            forecast_total = _parse_optional_total(form["forecast_total"], "Forecast total")
            work_root = _resolve_work_dir(form["work_dir"], app.config["WORK_DIR"])
            inputs_dir, outputs_dir = _period_dirs(work_root, period)
            staging_dir = (work_root / period / "staging").resolve()
            valid_slots = {key for key, _, _ in CSV_FIELDS}

            staged_names = request.form.getlist("staged_name")
            slots = request.form.getlist("slot")
            used = set()
            for staged_name, slot in zip(staged_names, slots):
                if not slot:
                    continue
                if slot not in valid_slots:
                    raise ValueError(f"Invalid target slot: {slot!r}")
                if slot in used:
                    raise ValueError(f"Two uploaded files were both assigned to '{slot}'. Choose unique roles.")
                used.add(slot)
                src = (staging_dir / secure_filename(staged_name)).resolve()
                if src.parent != staging_dir or not src.is_file():
                    raise ValueError(f"Staged file missing: {staged_name!r}. Please upload again.")
                inputs_dir.mkdir(parents=True, exist_ok=True)
                shutil.copy2(src, inputs_dir / f"{slot}.csv")

            if staging_dir.exists():
                shutil.rmtree(staging_dir)
            form["work_dir"] = str(work_root)
            return _execute_and_render(
                form, inputs_dir, outputs_dir, period, amt, pct, fy_start,
                budget_total=budget_total, forecast_total=forecast_total,
            )
        except (ValueError, SystemExit) as exc:
            msg = str(exc.code if isinstance(exc, SystemExit) else exc).strip()
            if not msg:
                msg = "Run stopped due to an input validation error."
            return render_template("index.html", **_base_context(form=form, error=msg)), 400

    @app.post("/reset")
    def reset_period():
        form = {
            "work_dir": (request.form.get("work_dir") or app.config["WORK_DIR"]).strip(),
            "period": (request.form.get("period") or DEFAULT_SETTINGS["period"]).strip(),
            "amount": DEFAULT_SETTINGS["amount"],
            "percent": DEFAULT_SETTINGS["percent"],
            "fy_start": DEFAULT_SETTINGS["fy_start"],
        }
        try:
            period = _validate_period(form["period"])
            work_root = _resolve_work_dir(form["work_dir"], app.config["WORK_DIR"])
            period_dir = (work_root / period).resolve()
            if period_dir.parent == work_root and period_dir.is_dir():
                shutil.rmtree(period_dir)
            app.config["RUN_STATE"].pop(period, None)
            if app.config.get("LAST_PERIOD") == period:
                app.config["LAST_PERIOD"] = None
            form["work_dir"] = str(work_root)
            return render_template(
                "index.html",
                **_base_context(form=form, notice=f"Cleared saved files and results for period {period}. Ready for a fresh upload."),
            )
        except ValueError as exc:
            return render_template("index.html", **_base_context(form=form, error=str(exc))), 400

    @app.get("/preview/owner/<period>/<filename>")
    def preview_owner(period, filename):
        try:
            valid_period = _validate_period(period)
        except ValueError as exc:
            return render_template("index.html", **_base_context(error=str(exc))), 400

        state = app.config["RUN_STATE"].get(valid_period)
        if state:
            owners_dir = (Path(state["outputs_dir"]) / "owners").resolve()
        else:
            _, outputs_dir = _period_dirs(app.config["WORK_DIR"], valid_period)
            owners_dir = (outputs_dir / "owners").resolve()

        safe_name = secure_filename(filename)
        target = (owners_dir / safe_name).resolve()
        if target.parent != owners_dir or not target.is_file() or target.suffix.lower() != ".xlsx":
            return render_template(
                "index.html",
                **_base_context(error=f"Owner file {safe_name!r} not found for period {valid_period}."),
            ), 404

        sheets = _read_workbook_preview(target)
        return render_template(
            "preview.html",
            title=safe_name,
            period=valid_period,
            sheets=sheets,
        )

    @app.get("/download/review/<period>")
    def download_review(period):
        try:
            valid_period = _validate_period(period)
        except ValueError as exc:
            return render_template("index.html", **_base_context(error=str(exc))), 400

        state = app.config["RUN_STATE"].get(valid_period)
        if state:
            outputs_dir = Path(state["outputs_dir"]).resolve()
            rf = Path(state["review_file"])
            review_path = (rf if rf.is_absolute() else outputs_dir / rf.name).resolve()
        else:
            _, outputs_dir = _period_dirs(app.config["WORK_DIR"], valid_period)
            outputs_dir = outputs_dir.resolve()
            review_path = (outputs_dir / f"review_{valid_period}.xlsx").resolve()

        if review_path.parent != outputs_dir or not review_path.is_file():
            return render_template(
                "index.html",
                **_base_context(error=f"No review workbook found for period {valid_period}. Run the review first."),
            ), 404

        return send_file(
            io.BytesIO(review_path.read_bytes()),
            as_attachment=True,
            download_name=f"review_{valid_period}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    @app.get("/download/owners/<period>")
    def download_owners(period):
        try:
            valid_period = _validate_period(period)
        except ValueError as exc:
            return render_template("index.html", **_base_context(error=str(exc))), 400

        state = app.config["RUN_STATE"].get(valid_period)
        if not state:
            return render_template(
                "index.html",
                **_base_context(error=f"No owner files recorded for period {valid_period}. Run the review first."),
            ), 404

        owners_dir = (Path(state["outputs_dir"]) / "owners").resolve()
        buf = io.BytesIO()
        added = 0
        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for item in state["owner_files"]:
                p = Path(item)
                if not p.is_absolute():
                    p = owners_dir / p.name
                p = p.resolve()
                if p.parent == owners_dir and p.is_file() and p.suffix.lower() == ".xlsx":
                    zf.write(p, arcname=p.name)
                    added += 1

        if added == 0:
            return render_template(
                "index.html",
                **_base_context(error=f"No owner Excel files were generated for period {valid_period}."),
            ), 404

        buf.seek(0)
        return send_file(
            buf,
            as_attachment=True,
            download_name=f"owners_{valid_period}.zip",
            mimetype="application/zip",
        )

    @app.errorhandler(413)
    def too_large(_exc):
        return render_template(
            "index.html",
            **_base_context(error="Uploaded files exceed the 50 MB size limit."),
        ), 413

    @app.errorhandler(500)
    def internal_error(_exc):
        return render_template(
            "index.html",
            **_base_context(error="An unexpected local error occurred. Check the input files and try again."),
        ), 500

    return app


app = create_app()


if __name__ == "__main__":
    import socket
    host = "127.0.0.1"
    port = int(os.environ.get("PORT", "5000"))
    url = f"http://{host}:{port}"
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        if s.connect_ex((host, port)) == 0:
            print(f"ERROR: Port {port} is already in use by an earlier server instance.")
            print("Close the other 'Monthly Variance Review' window (or stop the old python.exe) and run start.bat again.")
            raise SystemExit(1)
    if os.environ.get("BVA_NO_BROWSER") != "1":
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    print(f"Monthly Variance Review running at {url} (Ctrl+C to stop)")
    try:
        from waitress import serve
    except ImportError:
        # ponytail: fallback for environments where waitress is not yet installed
        print("Waitress not installed; using Flask local server. Run: pip install waitress")
        app.run(host=host, port=port, debug=False)
    else:
        serve(app, host=host, port=port)
