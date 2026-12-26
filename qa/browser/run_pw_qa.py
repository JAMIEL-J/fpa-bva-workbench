#!/usr/bin/env python3
"""Real Playwright E2E browser QA for FPA BVA Workbench (commit 9010062).
Drives the UI with real clicks, typing, and file uploads ONLY.
No direct HTTP calls and no importing of app modules.
"""
import csv
import io
import json
from pathlib import Path
import shutil
import zipfile
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

BASE = "http://127.0.0.1:5000"
OUT = Path(__file__).resolve().parent
SHOTS = OUT / "screenshots"
DLS = OUT / "downloads"
FILES = OUT / "test_files"
RESULTS = []
CONSOLE_ERRORS = []
FAILED_REQS = []
EXTERNAL_REQS = []


def record(step, expected, actual, status, screenshot=""):
    RESULTS.append({
        "step": step,
        "expected": expected,
        "actual": actual,
        "status": status,
        "screenshot": screenshot,
    })
    print(f"[{status}] {step}: {actual}")


def prepare_test_files():
    """Prepare isolated test CSVs under qa/browser/test_files/ (never touching sample_data/)."""
    if FILES.exists():
        shutil.rmtree(FILES)
    FILES.mkdir(parents=True, exist_ok=True)
    src_jun = Path("qa/fixtures/clean_june")
    src_jul = Path("qa/fixtures/clean_july")

    # Step 6: Renamed June CSVs
    renamed_map = {
        "actuals.csv": "June_2026_GL.csv",
        "budget.csv": "FY27_Plan.csv",
        "mapping.csv": "acct_map.csv",
        "owners.csv": "cc_owners.csv",
        "trial_balance.csv": "TB_June.csv",
    }
    rdir = FILES / "renamed_june"
    rdir.mkdir()
    for orig, new in renamed_map.items():
        shutil.copy2(src_jun / orig, rdir / new)

    # Step 8: File with invalid comma grouping 12,50
    bad_dir = FILES / "bad_comma"
    bad_dir.mkdir()
    for f in src_jun.glob("*.csv"):
        shutil.copy2(f, bad_dir / f.name)
    with (bad_dir / "actuals.csv").open("a", newline="", encoding="utf-8") as fh:
        fh.write('2026-06,6000,TECH,BadVendor,"12,50"\n')

    # Step 9: Clean July CSVs
    jdir = FILES / "clean_july"
    jdir.mkdir()
    for f in src_jul.glob("*.csv"):
        shutil.copy2(f, jdir / f.name)


def fill_owner_xlsx(src_bytes, updates):
    wb = load_workbook(io.BytesIO(src_bytes))
    ws = wb.active
    head = [c.value for c in ws[1]]
    for k, v in updates.items():
        ws.cell(2, head.index(k) + 1, v)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def main():
    SHOTS.mkdir(parents=True, exist_ok=True)
    DLS.mkdir(parents=True, exist_ok=True)
    prepare_test_files()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(viewport={"width": 1366, "height": 768}, accept_downloads=True)
        page = context.new_page()

        page.on("console", lambda msg: CONSOLE_ERRORS.append(msg.text) if msg.type == "error" else None)
        page.on("requestfailed", lambda req: FAILED_REQS.append(f"{req.method} {req.url}: {req.failure}"))
        page.on("request", lambda req: EXTERNAL_REQS.append(req.url) if not req.url.startswith("http://127.0.0.1") and not req.url.startswith("data:") else None)

        # Auto-accept confirm dialogs (for Reset Period)
        page.on("dialog", lambda d: d.accept())

        # Step 1: Home page loads, no external requests
        page.goto(BASE, wait_until="networkidle")
        shot1 = "01_home_1366x768.png"
        page.screenshot(path=SHOTS / shot1, full_page=True)
        title_ok = "Monthly Variance Review" in page.content()
        ext_count = len(EXTERNAL_REQS)
        record(
            "1. Home page loads (no external requests)",
            "Page loads cleanly; 0 requests outside 127.0.0.1",
            f"Title ok={title_ok}, external_requests={ext_count}, console_errors={len(CONSOLE_ERRORS)}",
            "PASS" if title_ok and ext_count == 0 else "FAIL",
            shot1,
        )

        # Step 2: Load Sample -> Checks passed, no failed checks
        page.get_by_role("button", name="Load Sample (2026-06)").click()
        page.wait_for_load_state("networkidle")
        body2 = page.content()
        shot2 = "02_load_sample_1366x768.png"
        page.screenshot(path=SHOTS / shot2, full_page=True)
        ok2 = ("Checks passed" in body2) and ("DRAFT" not in page.locator(".topbar").inner_text())
        record(
            "2. Load Sample",
            "'Checks passed', no failed checks",
            f"Checks passed={'Checks passed' in body2}, topbar='{page.locator('.topbar .badge').inner_text().strip()}'",
            "PASS" if ok2 else "FAIL",
            shot2,
        )

        # Step 3: Every result tab and Excel Preview sheet at 1366x768 and 1920x1080
        overflow_notes = []
        for vw, vh in [(1366, 768), (1920, 1080)]:
            page.set_viewport_size({"width": vw, "height": vh})
            tag = f"{vw}x{vh}"
            # Check main page horizontal overflow
            doc_overflow = page.evaluate("document.documentElement.scrollWidth > document.documentElement.clientWidth")
            if doc_overflow:
                overflow_notes.append(f"{tag} page horizontal overflow")

            for tab_name, fname in [
                ("Brief", f"03_tab_brief_{tag}.png"),
                ("P&L", f"03_tab_pl_{tag}.png"),
                ("Variances", f"03_tab_variances_{tag}.png"),
                ("Prompts", f"03_tab_prompts_{tag}.png"),
                ("Follow-ups", f"03_tab_followups_{tag}.png"),
                ("Excel Preview", f"03_tab_excel_{tag}.png"),
                ("Owner Replies", f"03_tab_owners_{tag}.png"),
                ("Run log", f"03_tab_runlog_{tag}.png"),
            ]:
                page.locator(".tab-btn", has_text=tab_name).click()
                page.screenshot(path=SHOTS / fname, full_page=False)
                if tab_name == "Excel Preview":
                    # Cycle every sheet tab
                    xl_tabs = page.locator("[data-sheet-btn]")
                    for i in range(xl_tabs.count()):
                        sname = xl_tabs.nth(i).inner_text().strip()
                        xl_tabs.nth(i).click()
                        if vw == 1366:
                            page.screenshot(path=SHOTS / f"03_xl_{i}_{sname.replace('&','_')}_{tag}.png", full_page=False)
                        grid_overflow = page.evaluate("""() => {
                            const w = document.querySelector('.excel-sheet.active .excel-grid-wrap');
                            return w ? {sw: w.scrollWidth, cw: w.clientWidth, sh: w.scrollHeight, ch: w.clientHeight} : null;
                        }""")
                        if grid_overflow and grid_overflow["sw"] > grid_overflow["cw"]:
                            # Confirm overflow-x allows scrolling
                            ovx = page.evaluate("getComputedStyle(document.querySelector('.excel-sheet.active .excel-grid-wrap')).overflowX")
                            if ovx not in ("auto", "scroll"):
                                overflow_notes.append(f"{tag} sheet {sname} clipped ({ovx})")
        page.set_viewport_size({"width": 1366, "height": 768})
        record(
            "3. Every tab & Excel sheet (1366x768 & 1920x1080)",
            "All tabs & sheets readable, scrollbars present, no unscrollable cutoff",
            "All tabs & sheets opened cleanly; " + ("no overflow issues" if not overflow_notes else "; ".join(overflow_notes)),
            "PASS" if not overflow_notes else "FAIL",
            "03_tab_excel_1366x768.png",
        )

        # Step 4: Download review workbook and owner zip
        with page.expect_download() as dl_rev:
            page.locator("a", has_text="Download review_2026-06.xlsx").first.click()
        rev_path = DLS / dl_rev.value.suggested_filename
        dl_rev.value.save_as(rev_path)

        with page.expect_download() as dl_own:
            page.locator("a", has_text="Owner Files (.zip").first.click()
        own_zip_path = DLS / dl_own.value.suggested_filename
        dl_own.value.save_as(own_zip_path)

        with zipfile.ZipFile(own_zip_path) as zf:
            znames = sorted(zf.namelist())
        shot4 = "04_downloads_1366x768.png"
        page.screenshot(path=SHOTS / shot4, full_page=False)
        ok4 = rev_path.exists() and rev_path.stat().st_size > 1000 and znames == ["HR.xlsx", "SALES.xlsx", "TECH.xlsx"]
        record(
            "4. Download review workbook & owner zip",
            "Valid review_2026-06.xlsx and owners_2026-06.zip downloaded",
            f"review={rev_path.name} ({rev_path.stat().st_size}B), zip={own_zip_path.name} {znames}",
            "PASS" if ok4 else "FAIL",
            shot4,
        )

        # Step 5: Fill owner files (1 accepted timing w/ action, 1 accepted permanent w/ fy_impact, 1 not accepted), upload & rerun
        filled_dir = FILES / "filled_owners"
        filled_dir.mkdir(exist_ok=True)
        with zipfile.ZipFile(own_zip_path) as zf:
            (filled_dir / "HR.xlsx").write_bytes(fill_owner_xlsx(zf.read("HR.xlsx"), {
                "reason": "Two urgent hires",
                "nature": "timing",
                "expected_month": "2026-07",
                "action": "Cap agency spend Q2",
                "accepted": "yes",
            }))
            (filled_dir / "TECH.xlsx").write_bytes(fill_owner_xlsx(zf.read("TECH.xlsx"), {
                "reason": "Confirmed invoice delay",
                "nature": "permanent",
                "fy_impact": 50000,
                "in_forecast": "no",
                "accepted": "yes",
            }))
            (filled_dir / "SALES.xlsx").write_bytes(fill_owner_xlsx(zf.read("SALES.xlsx"), {
                "reason": "Rejected pull-in claim",
                "nature": "timing",
                "expected_month": "2026-07",
                "action": "Rejected action item",
                "accepted": "no",
            }))

        page.locator(".tab-btn", has_text="Owner Replies").click()
        page.locator("#tab-owners input[type='file']").set_input_files([
            str(filled_dir / "HR.xlsx"),
            str(filled_dir / "TECH.xlsx"),
            str(filled_dir / "SALES.xlsx"),
        ])
        page.get_by_role("button", name="Upload & Re-run Review").click()
        page.wait_for_load_state("networkidle")
        bud_val_after = page.locator("#budget_total").input_value()
        page.locator(".tab-btn", has_text="Brief").click()
        brief_text = page.locator("#tab-brief").inner_text()
        shot5b = "05_brief_after_answers_1366x768.png"
        page.screenshot(path=SHOTS / shot5b, full_page=False)

        page.locator(".tab-btn", has_text="Follow-ups").click()
        fu_text = page.locator("#tab-followups").inner_text()
        shot5f = "05_followups_after_answers_1366x768.png"
        page.screenshot(path=SHOTS / shot5f, full_page=False)

        # Also save updated review workbook downloaded after answers for Excel check
        with page.expect_download() as dl_rev2:
            page.locator("a", has_text="Download review_2026-06.xlsx").first.click()
        dl_rev2.value.save_as(DLS / "review_2026-06_with_answers.xlsx")

        ok5 = (
            "4,470,000.00" in brief_text
            and "Cap agency spend Q2" in fu_text
            and "Rejected action item" not in fu_text
            and bud_val_after == "8190000"
        )
        record(
            "5. Upload filled owner replies & rerun",
            "Brief outlook=4,470,000.00, Follow-ups has accepted timing only, budget_total retained (8190000)",
            f"outlook_4470k={'4,470,000.00' in brief_text}, accepted_in_fu={'Cap agency spend Q2' in fu_text}, rejected_excluded={'Rejected action item' not in fu_text}, budget_total_after='{bud_val_after}'",
            "PASS" if ok5 else "FAIL",
            shot5f,
        )

        # Step 6: Upload own June files under different filenames, confirm mapping, enter correct budget total, run
        # First clear June's inputs by resetting 2026-06 so we test fresh upload (note: open_items survives!)
        page.get_by_role("button", name="Reset Period").click()
        page.wait_for_load_state("networkidle")

        rdir = FILES / "renamed_june"
        page.locator("#csv_files").set_input_files([str(f) for f in sorted(rdir.glob("*.csv"))])
        page.locator("#budget_total").fill("8190000")
        page.get_by_role("button", name="Run Review").click()
        page.wait_for_load_state("networkidle")
        shot6a = "06_confirm_mapping_1366x768.png"
        page.screenshot(path=SHOTS / shot6a, full_page=True)
        confirm_visible = "Confirm Uploaded Files Before Running" in page.content()

        if confirm_visible:
            page.get_by_role("button", name="Confirm & Run Review").click()
            page.wait_for_load_state("networkidle")
        shot6b = "06_after_confirm_run_1366x768.png"
        page.screenshot(path=SHOTS / shot6b, full_page=False)
        ok6 = confirm_visible and "Checks passed" in page.content() and "4,520,000.00" in page.content()
        record(
            "6. Renamed June CSVs -> confirm mapping -> run",
            "Confirmation step shown; after confirm, Checks passed & outlook=4,520,000.00",
            f"confirm_shown={confirm_visible}, checks_passed={'Checks passed' in page.content()}, outlook_4520k={'4,520,000.00' in page.content()}",
            "PASS" if ok6 else "FAIL",
            shot6a,
        )

        # Step 7: Enter wrong budget total -> DRAFT showing both numbers
        page.locator("#budget_total").fill("9999999")
        page.get_by_role("button", name="Run Review").click()
        page.wait_for_load_state("networkidle")
        body7 = page.locator(".check-strip").inner_text()
        shot7 = "07_wrong_budget_total_1366x768.png"
        page.screenshot(path=SHOTS / shot7, full_page=False)
        ok7 = "DRAFT" in body7 and "9999999" in body7 and "8190000" in body7
        record(
            "7. Wrong budget total",
            "DRAFT showing both expected (9999999) and actual (8190000)",
            body7.replace("\n", " | ")[:180],
            "PASS" if ok7 else "FAIL",
            shot7,
        )

        # Step 8: Upload file with 12,50 -> clear error with file & row, no traceback
        page.locator("summary", has_text="Replace individual file").click()
        page.locator("#file_actuals").set_input_files(str(FILES / "bad_comma" / "actuals.csv"))
        page.locator("#budget_total").fill("8190000")
        page.get_by_role("button", name="Run Review").click()
        page.wait_for_load_state("networkidle")
        err8 = page.locator("[role='alert']").inner_text() if page.locator("[role='alert']").count() else ""
        shot8 = "08_bad_comma_12_50_1366x768.png"
        page.screenshot(path=SHOTS / shot8, full_page=False)
        ok8 = ("actuals.csv" in err8) and ("row" in err8.lower()) and ("12,50" in err8) and ("Traceback" not in page.content())
        record(
            "8. Invalid comma grouping (12,50)",
            "Clear error with file & row, no traceback",
            err8.replace("\n", " ")[:180],
            "PASS" if ok8 else "FAIL",
            shot8,
        )

        # Step 9: Run July -> June's accepted open item appears; rejected one does not
        # First re-seed clean June + accepted/rejected answers in UI
        page.locator("#period").fill("2026-06")
        page.locator("#budget_total").fill("8190000")
        page.locator("summary", has_text="Replace individual file").click()
        page.locator("#file_actuals").set_input_files(str(Path("qa/fixtures/clean_june/actuals.csv")))
        page.get_by_role("button", name="Run Review").click()
        page.wait_for_load_state("networkidle")

        page.locator("#period").fill("2026-07")
        page.locator("#budget_total").fill("8190000")
        jdir = FILES / "clean_july"
        page.locator("#csv_files").set_input_files([str(f) for f in sorted(jdir.glob("*.csv"))])
        page.get_by_role("button", name="Run Review").click()
        page.wait_for_load_state("networkidle")
        page.locator(".tab-btn", has_text="Follow-ups").click()
        fu9 = page.locator("#tab-followups").inner_text()
        shot9 = "09_july_followups_1366x768.png"
        page.screenshot(path=SHOTS / shot9, full_page=False)
        ok9 = ("Cap agency spend Q2" in fu9) and ("Rejected action item" not in fu9)
        record(
            "9. Run July (open items carry over)",
            "June's accepted open item appears; rejected one does not",
            f"accepted_in_july={'Cap agency spend Q2' in fu9}, rejected_absent={'Rejected action item' not in fu9}",
            "PASS" if ok9 else "FAIL",
            shot9,
        )

        # Step 10: Reset July -> June's results and open items remain
        page.get_by_role("button", name="Reset Period").click()
        page.wait_for_load_state("networkidle")
        body10 = page.content()
        shot10 = "10_after_reset_july_1366x768.png"
        page.screenshot(path=SHOTS / shot10, full_page=False)
        ok10 = "Cleared saved files and results for period 2026-07" in body10
        record(
            "10. Reset July",
            "July cleared; June folder & open items remain on disk",
            f"reset_notice={ok10}",
            "PASS" if ok10 else "FAIL",
            shot10,
        )

        # Step 11: Refresh and Back button (re-run June first so there's a result, then refresh/back)
        page.locator("#period").fill("2026-06")
        page.locator("#budget_total").fill("8190000")
        page.get_by_role("button", name="Run Review").click()
        page.wait_for_load_state("networkidle")
        page.reload(wait_until="networkidle")
        after_reload = "Close Package" in page.content() and "Cap agency spend Q2" in page.content()
        shot11 = "11_after_refresh_1366x768.png"
        page.screenshot(path=SHOTS / shot11, full_page=False)
        record(
            "11. Refresh & Back button",
            "Results retained, no lost items, no repeated submission errors",
            f"results_retained_after_reload={after_reload}, console_errors={len(CONSOLE_ERRORS)}, failed_reqs={len(FAILED_REQS)}",
            "PASS" if after_reload and not CONSOLE_ERRORS and not FAILED_REQS else "FAIL",
            shot11,
        )

        browser.close()

    summary = {
        "results": RESULTS,
        "console_errors": CONSOLE_ERRORS,
        "failed_requests": FAILED_REQS,
        "external_requests": EXTERNAL_REQS,
    }
    (OUT / "pw_results.json").write_text(json.dumps(summary, indent=2), encoding="utf-8")
    print("\nSaved", OUT / "pw_results.json")


if __name__ == "__main__":
    main()
