#!/usr/bin/env python3
"""Break-it, security, scale (50k rows), and messy-export QA suite.
Does NOT modify any source code, tests, templates, or docs.
"""
import csv
from decimal import Decimal
import io
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import time
import tracemalloc
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

FIX = Path(__file__).resolve().parent / "fixtures"
CLEAN_JUN = FIX / "clean_june"
MESSY = FIX / "messy"

from bva import run as bva_run
from web import create_app


def copy_clean(dst):
    if dst.exists():
        shutil.rmtree(dst)
    shutil.copytree(CLEAN_JUN, dst)
    return dst


def run_case(label, fn):
    try:
        res = fn()
        print(f"[{label}] -> {res}")
    except SystemExit as exc:
        print(f"[{label}] -> SystemExit: {exc}")
    except Exception as exc:
        print(f"[{label}] -> EXCEPTION {type(exc).__name__}: {exc}")


def get_csrf(client):
    html = client.get("/").get_data(as_text=True)
    m = re.search(r'name="csrf_token"\s+value="([^"]+)"', html)
    return m.group(1) if m else ""


def section_4():
    print("=== SECTION 4: BREAK-IT & SECURITY TESTS ===")
    tmp = Path(tempfile.mkdtemp(prefix="fpa_break_"))

    # 1. Unbalanced TB
    def t_unbal():
        d, o = copy_clean(tmp / "unbal_d"), tmp / "unbal_o"
        p = d / "trial_balance.csv"
        p.write_text(p.read_text().replace("560000.00", "560001.00"))
        r = bva_run(d, o, "2026-06")
        return f"status={r['status']!r}, problems={r['problems']}"
    run_case("Unbalanced TB (+1)", t_unbal)

    # 2. Unmapped account
    def t_unmapped():
        d, o = copy_clean(tmp / "unmap_d"), tmp / "unmap_o"
        with (d / "actuals.csv").open("a", newline="") as f:
            csv.writer(f).writerow(["2026-06", "9999", "TECH", "X", "500.00"])
        with (d / "trial_balance.csv").open("a", newline="") as f:
            csv.writer(f).writerow(["2026-06", "9999", "500.00"])
        r = bva_run(d, o, "2026-06")
        return f"status={r['status']!r}, problems={r['problems']}"
    run_case("Unmapped account 9999", t_unmapped)

    # 3. Missing owner
    def t_missing_owner():
        d, o = copy_clean(tmp / "noown_d"), tmp / "noown_o"
        with (d / "actuals.csv").open("a", newline="") as f:
            csv.writer(f).writerow(["2026-06", "6000", "NEW_CC", "Vendor", "100.00"])
        p = d / "trial_balance.csv"
        p.write_text(p.read_text().replace("2026-06,6000,20000.00", "2026-06,6000,20100.00"))
        r = bva_run(d, o, "2026-06")
        return f"status={r['status']!r}, problems={r['problems']}"
    run_case("Missing owner NEW_CC", t_missing_owner)

    # 4. Missing future budget months for one account only
    def t_missing_one_acct():
        d, o = copy_clean(tmp / "miss1_d"), tmp / "miss1_o"
        rows = list(csv.DictReader((d / "budget.csv").open()))
        rows = [r for r in rows if not (r["account"] == "6100" and r["period"] == "2026-12")]
        with (d / "budget.csv").open("w", newline="") as f:
            w = csv.DictWriter(f, ["period", "account", "cost_center", "amount"])
            w.writeheader(); w.writerows(rows)
        r = bva_run(d, o, "2026-06")
        return f"status={r['status']!r}, outlook={r['brief']['outlook']!r}, problems={r['problems']}"
    run_case("Missing 2026-12 budget for 6100 only", t_missing_one_acct)

    # 5. Duplicate rows in actuals
    def t_dup_rows():
        d, o = copy_clean(tmp / "dup_d"), tmp / "dup_o"
        with (d / "actuals.csv").open("a", newline="") as f:
            csv.writer(f).writerow(["2026-06", "6000", "TECH", "Datadog", "20000.00"])
        r = bva_run(d, o, "2026-06")
        return f"status={r['status']!r}, problems={r['problems']} (TB catches doubled actuals)"
    run_case("Duplicate row in actuals.csv", t_dup_rows)

    # 6. Duplicate rows in budget (NO TB check on budget!)
    def t_dup_budget():
        d, o = copy_clean(tmp / "dupb_d"), tmp / "dupb_o"
        with (d / "budget.csv").open("a", newline="") as f:
            csv.writer(f).writerow(["2026-06", "4000", "SALES", "500000.00"])
        r = bva_run(d, o, "2026-06")
        return f"status={r['status']!r}, month_budget={r['brief']['month_budget']} (SILENTLY DOUBLED if Checks passed!)"
    run_case("Duplicate row in budget.csv", t_dup_budget)

    # 7. Same file uploaded twice in dropzone (web)
    def t_same_twice():
        app = create_app(work_dir=tmp / "w_twice")
        c = app.test_client()
        tok = get_csrf(c)
        raw = (CLEAN_JUN / "actuals.csv").read_bytes()
        resp = c.post("/run", data={
            "csrf_token": tok, "period": "2026-06", "amount": "10000", "percent": "10", "fy_start": "4",
            "csv_files": [(io.BytesIO(raw), "a1.csv"), (io.BytesIO(raw), "a2.csv")],
        }, content_type="multipart/form-data")
        body = resp.get_data(as_text=True)
        return f"HTTP {resp.status_code}, confirm_shown={'Confirm Uploaded Files' in body}"
    run_case("Same non-canonical file uploaded twice", t_same_twice)

    # 8. Wrong file in wrong slot (budget.csv into mapping slot)
    def t_wrong_slot():
        app = create_app(work_dir=tmp / "w_wrong")
        c = app.test_client()
        tok = get_csrf(c)
        data = {"csrf_token": tok, "period": "2026-06", "amount": "10000", "percent": "10", "fy_start": "4"}
        for name in ("actuals", "budget", "owners", "trial_balance"):
            data[name] = (io.BytesIO((CLEAN_JUN / f"{name}.csv").read_bytes()), f"{name}.csv")
        data["mapping"] = (io.BytesIO((CLEAN_JUN / "budget.csv").read_bytes()), "budget.csv")
        resp = c.post("/run", data=data, content_type="multipart/form-data")
        body = resp.get_data(as_text=True)
        m = re.search(r'role="alert"[^>]*>(.*?)</div>', body, re.S)
        err = re.sub(r"<[^>]+>", " ", m.group(1)).strip() if m else "NO ALERT"
        return f"HTTP {resp.status_code}, error={err[:140]!r}"
    run_case("Wrong file in mapping slot", t_wrong_slot)

    # 9. Answer file: wrong month
    def t_ans_wrong_month():
        d, o = copy_clean(tmp / "ans_m_d"), tmp / "ans_m_o"
        bva_run(d, o, "2026-06")
        wb = load_workbook(o / "owners" / "HR.xlsx")
        ws = wb.active
        ws.cell(2, 1, "2026-05")
        (d / "answers").mkdir()
        wb.save(d / "answers" / "HR.xlsx")
        r = bva_run(d, o, "2026-06")
        return f"unmatched={r['unmatched']}"
    run_case("Answer file from wrong month", t_ans_wrong_month)

    # 10. Answer file: edited key column
    def t_ans_edited_key():
        d, o = copy_clean(tmp / "ans_k_d"), tmp / "ans_k_o"
        bva_run(d, o, "2026-06")
        wb = load_workbook(o / "owners" / "HR.xlsx")
        ws = wb.active
        ws.cell(2, 2, "Recruiting Typo")
        (d / "answers").mkdir()
        wb.save(d / "answers" / "HR.xlsx")
        r = bva_run(d, o, "2026-06")
        return f"unmatched={r['unmatched']}, missing_owners={r['missing_owners']}"
    run_case("Answer file edited key column", t_ans_edited_key)

    # 11. Answer file: deleted data row (header only)
    def t_ans_deleted_row():
        d, o = copy_clean(tmp / "ans_d_d"), tmp / "ans_d_o"
        bva_run(d, o, "2026-06")
        wb = load_workbook(o / "owners" / "HR.xlsx")
        ws = wb.active
        ws.delete_rows(2, 1)
        (d / "answers").mkdir()
        wb.save(d / "answers" / "HR.xlsx")
        r = bva_run(d, o, "2026-06")
        return f"unmatched={r['unmatched']}, missing_owners={r['missing_owners']}"
    run_case("Answer file deleted row", t_ans_deleted_row)

    # 12. Security: no CSRF, wrong Host, path traversal
    def t_sec():
        app = create_app(work_dir=tmp / "w_sec")
        c = app.test_client()
        tok = get_csrf(c)
        c1 = c.post("/reset", data={"period": "2026-06"}).status_code
        c2 = c.post("/load-sample").status_code
        c3 = c.get("/", headers={"Host": "attacker.example.com"}).status_code
        c4 = c.post("/run", data={"csrf_token": tok, "period": "../../etc"}).status_code
        c5 = c.get("/download/review/..%2F..%2Fsecret").status_code
        return f"reset_no_csrf={c1}, sample_no_csrf={c2}, bad_host={c3}, trav_post={c4}, trav_dl={c5}"
    run_case("Security (CSRF/Host/Traversal)", t_sec)

    # 13. Scale test: 50,000 rows in actuals.csv (isolated subprocess with 60s timeout)
    def t_50k():
        d, o = copy_clean(tmp / "s50k_d"), tmp / "s50k_o"
        with (d / "actuals.csv").open("a", newline="") as f:
            w = csv.writer(f)
            for i in range(50000):
                w.writerow(["2025-01", "6000", "TECH", f"V{i % 200}", "1.00"])
        code = (
            "import time, tracemalloc; from pathlib import Path; "
            "from bva import run; "
            "tracemalloc.start(); t0=time.perf_counter(); "
            f"r=run(r'{d}', r'{o}', '2026-06'); "
            "dt=time.perf_counter()-t0; _,pk=tracemalloc.get_traced_memory(); "
            "print(f'rows=50027, time={dt:.2f}s, peak_mem={pk/(1024*1024):.1f} MB, status={r[\"status\"]!r}')"
        )
        t0 = time.perf_counter()
        try:
            res = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, timeout=60)
            return res.stdout.strip() or res.stderr.strip()
        except subprocess.TimeoutExpired:
            return f"TIMEOUT (>60s, took >{time.perf_counter()-t0:.0f}s) writing 50,000 rows"
    run_case("Scale 50,000 rows", t_50k)


def section_5():
    print("\n=== SECTION 5: MESSY EXPORT TESTS ===")
    tmp = Path(tempfile.mkdtemp(prefix="fpa_messy_"))
    variants = sorted(MESSY.iterdir())
    for vf in variants:
        def run_v(p=vf):
            d, o = copy_clean(tmp / p.stem), tmp / (p.stem + "_out")
            target = d / ("actuals.xlsx" if p.suffix == ".xlsx" else "actuals.csv")
            if p.suffix == ".xlsx":
                # Upload through web UI since CLI expects actuals.csv
                app = create_app(work_dir=tmp / (p.stem + "_w"))
                c = app.test_client()
                tok = get_csrf(c)
                data = {"csrf_token": tok, "period": "2026-06", "amount": "10000", "percent": "10", "fy_start": "4"}
                for n in ("budget", "mapping", "owners", "trial_balance"):
                    data[n] = (io.BytesIO((CLEAN_JUN / f"{n}.csv").read_bytes()), f"{n}.csv")
                data["actuals"] = (io.BytesIO(p.read_bytes()), p.name)
                resp = c.post("/run", data=data, content_type="multipart/form-data")
                body = resp.get_data(as_text=True)
                m = re.search(r'role="alert"[^>]*>(.*?)</div>', body, re.S)
                err = re.sub(r"<[^>]+>", " ", m.group(1)).strip() if m else "NO ALERT"
                return f"WEB HTTP {resp.status_code}: {err[:160]}"
            shutil.copy2(p, target)
            r = bva_run(d, o, "2026-06")
            return f"ACCEPTED! status={r['status']!r}, month_op={r['brief']['month_actual']}, problems={r['problems'][:1]}"
        run_case(vf.name, run_v)


if __name__ == "__main__":
    section_4()
    section_5()
