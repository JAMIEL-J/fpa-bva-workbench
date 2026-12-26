#!/usr/bin/env python3
"""Redo Playwright browser steps 9, 10, and 11 with real checks against start.bat."""
import io
from pathlib import Path
import zipfile
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

BASE = "http://127.0.0.1:5000"
SHOTS = Path(__file__).resolve().parent / "screenshots"
TEST_DIR = Path(__file__).resolve().parent / "test_files"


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
    filled = TEST_DIR / "redo_filled"
    filled.mkdir(parents=True, exist_ok=True)

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(viewport={"width": 1366, "height": 768}, accept_downloads=True)
        page = context.new_page()

        post_urls = []
        console_errors = []
        page.on("request", lambda r: post_urls.append(r.url) if r.method == "POST" else None)
        page.on("console", lambda m: console_errors.append(m.text) if m.type == "error" else None)
        page.on("dialog", lambda d: d.accept())

        # Seed June with Load Sample
        page.goto(BASE, wait_until="networkidle")
        page.get_by_role("button", name="Load Sample (2026-06)").click()
        page.wait_for_load_state("networkidle")

        # Download owners zip, fill HR (accepted=yes) & SALES (accepted=no), upload & rerun June
        with page.expect_download() as dl:
            page.locator("a", has_text="Owner Files (.zip").first.click()
        zbytes = Path(dl.value.path()).read_bytes()
        with zipfile.ZipFile(io.BytesIO(zbytes)) as zf:
            (filled / "HR.xlsx").write_bytes(fill_owner_xlsx(zf.read("HR.xlsx"), {
                "reason": "Two urgent hires", "nature": "timing", "expected_month": "2026-07",
                "action": "Cap agency spend Q2", "accepted": "yes",
            }))
            (filled / "SALES.xlsx").write_bytes(fill_owner_xlsx(zf.read("SALES.xlsx"), {
                "reason": "Rejected pull-in", "nature": "timing", "expected_month": "2026-07",
                "action": "Rejected action item", "accepted": "no",
            }))

        page.locator(".tab-btn", has_text="Owner Replies").click()
        page.locator("#tab-owners input[type='file']").set_input_files([str(filled / "HR.xlsx"), str(filled / "SALES.xlsx")])
        page.get_by_role("button", name="Upload & Re-run Review").click()
        page.wait_for_load_state("networkidle")

        # Reset June & rerun June WITHOUT answers -> Cap agency spend Q2 MUST survive!
        page.get_by_role("button", name="Reset Period").click()
        page.wait_for_load_state("networkidle")
        page.get_by_role("button", name="Load Sample (2026-06)").click()
        page.wait_for_load_state("networkidle")
        page.locator(".tab-btn", has_text="Follow-ups").click()
        fu_jun = page.locator("#tab-followups").inner_text()
        assert "Cap agency spend Q2" in fu_jun, f"Expected June item after Reset+rerun: {fu_jun}"
        assert "Rejected action item" not in fu_jun
        print("[PASS] Reset June + rerun without answers kept 'Cap agency spend Q2' and excluded rejected item")

        # Step 9: Run July -> June's accepted item appears; rejected one does not
        page.locator("#period").fill("2026-07")
        page.locator("#budget_total").fill("8190000")
        page.locator("#csv_files").set_input_files([str(f) for f in sorted((TEST_DIR / "clean_july").glob("*.csv"))])
        page.get_by_role("button", name="Run Review").click()
        page.wait_for_load_state("networkidle")
        page.locator(".tab-btn", has_text="Follow-ups").click()
        fu_jul = page.locator("#tab-followups").inner_text()
        page.screenshot(path=SHOTS / "redo_09_july_followups.png", full_page=False)
        assert "Cap agency spend Q2" in fu_jul, f"Expected June item in July: {fu_jul}"
        assert "Rejected action item" not in fu_jul
        print("[PASS] Step 9: July shows 'Cap agency spend Q2' and excludes rejected item")

        # Step 10: Reset July -> June's results and open items remain on disk and visible
        page.get_by_role("button", name="Reset Period").click()
        page.wait_for_load_state("networkidle")
        notice = page.content()
        page.screenshot(path=SHOTS / "redo_10_after_reset_july.png", full_page=False)
        assert "Cleared saved files and results for period 2026-07" in notice
        assert Path("work/2026-06/outputs/review_2026-06.xlsx").exists()
        assert not Path("work/2026-07").exists()
        open_csv = Path("work/open_items.csv").read_text(encoding="utf-8")
        assert "Cap agency spend Q2" in open_csv and "Rejected action item" not in open_csv
        print("[PASS] Step 10: Reset July kept June outputs and open_items.csv intact")

        # Step 11: Refresh retains June's item; Back then Forward does NOT repeat a POST submission
        page.locator("#period").fill("2026-06")
        page.locator("#budget_total").fill("8190000")
        page.get_by_role("button", name="Run Review").click()
        page.wait_for_load_state("networkidle")
        page.reload(wait_until="networkidle")
        page.locator(".tab-btn", has_text="Follow-ups").click()
        fu_reload = page.locator("#tab-followups").inner_text()
        page.screenshot(path=SHOTS / "redo_11_after_reload.png", full_page=False)
        assert "Cap agency spend Q2" in fu_reload, f"Lost item on reload: {fu_reload}"

        # Navigate via GET to owner preview, then Back -> Forward, confirming zero extra POSTs!
        post_count_before = len(post_urls)
        page.goto(f"{BASE}/preview/owner/2026-06/HR.xlsx", wait_until="networkidle")
        page.go_back(wait_until="networkidle")
        page.go_forward(wait_until="networkidle")
        post_count_after = len(post_urls)
        assert post_count_after == post_count_before, f"Unexpected repeated POSTs: {post_urls[post_count_before:]}"
        assert not console_errors, f"Console errors: {console_errors}"
        print(f"[PASS] Step 11: Item survived refresh; Back->Forward sent 0 extra POSTs; 0 console errors")

        browser.close()


if __name__ == "__main__":
    main()
