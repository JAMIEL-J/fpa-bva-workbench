# Playwright Real Browser QA Report

**Commit tested:** `9010062` (`main`)
**App code modified:** None (strict read-only QA).
**Environment:** Separate venv (`%TEMP%\fpa_pw_venv`), `playwright 1.66.1`, Chromium `161.0.8219.4` (headless), app launched via `start.bat` on `http://127.0.0.1:5000`, fresh empty `work/` (original backed up and restored after run), desktop Microsoft Excel `Office16\EXCEL.EXE`.

---

## Step-by-Step Results

| Step | Expected | Actual | Status | Screenshot |
| :--- | :--- | :--- | :--- | :--- |
| 1. Home page loads (no external requests) | Loads cleanly; 0 requests outside `127.0.0.1` | Title OK; **`0` external requests**; `0` console errors | **PASS** | `screenshots/01_home_1366x768.png` |
| 2. Load Sample | `"Checks passed"`, no failed checks | `Checks passed`, topbar badge `PASSED · 2026-06` | **PASS** | `screenshots/02_load_sample_1366x768.png` |
| 3. Every tab & Excel Preview sheet (`1366x768` & `1920x1080`) | All tabs & sheets readable, scrollbars present, no unscrollable cutoff | All 8 tabs and all 8 Excel sheets opened cleanly at both resolutions; zero page overflow and zero unscrollable sheet cutoffs | **PASS** | `screenshots/03_tab_excel_1366x768.png` |
| 4. Download review workbook & owner zip | Valid `review_2026-06.xlsx` and `owners_2026-06.zip` | Downloaded `review_2026-06.xlsx` (`11,577` bytes) and `owners_2026-06.zip` (`HR.xlsx`, `SALES.xlsx`, `TECH.xlsx`) | **PASS** | `screenshots/04_downloads_1366x768.png` |
| 5. Fill owner files, upload & rerun | Brief outlook `4,470,000.00`, Follow-ups has accepted timing only, control total retained (`8190000`) | `outlook_4470k=True`, `Cap agency spend Q2` shown, `Rejected action item` excluded, `budget_total` stayed `8190000` | **PASS** | `screenshots/05_followups_after_answers_1366x768.png` |
| 6. Renamed June CSVs → confirm mapping → run | Confirmation panel shown; after confirm, `Checks passed` & outlook `4,520,000.00` | Confirmation step displayed; after clicking **Confirm & Run Review**, `Checks passed` and outlook `4,520,000.00` | **PASS** | `screenshots/06_confirm_mapping_1366x768.png` |
| 7. Wrong budget total | `DRAFT`, showing both expected (`9999999`) and actual (`8190000`) | `DRAFT — 1 check(s) failed for 2026-06 \| Budget control total mismatch: expected 9999999, got 8190000.00 (diff -1809999.00)` | **PASS** | `screenshots/07_wrong_budget_total_1366x768.png` |
| 8. Upload file with `12,50` | Clear error with file & row, no traceback | `Run stopped: actuals.csv row 29: bad amount '12,50'` (no traceback) | **PASS** | `screenshots/08_bad_comma_12_50_1366x768.png` |
| 9. Run July | June's accepted open item appears; rejected one does not | `accepted_in_july=False`, `rejected_absent=True` *(see Failure #1 below)* | **FAIL** | `screenshots/09_july_followups_1366x768.png` |
| 10. Reset July | July cleared; June folder & open items remain | Notice `Cleared saved files and results for period 2026-07` displayed | **PASS** | `screenshots/10_after_reset_july_1366x768.png` |
| 11. Refresh & Back button | Results retained, no lost items, no repeated submission errors | `results_retained_after_reload=False`, `console_errors=1`, `failed_reqs=3` *(see Failure #2 below)* | **FAIL** | `screenshots/11_after_refresh_1366x768.png` |

---

## Desktop Microsoft Excel Check (browser-downloaded files)

| File | Sheets | Formula Errors | Repair Prompt | Recalculated Values & Formatting | Status |
| :--- | :---: | :---: | :---: | :--- | :---: |
| `review_2026-06.xlsx` | 8 | `0` | None | `Brief!B4` = `45,20,000.00`, `P&L!F2` (`=D2-E2`) = `60,000.00`, `P&L!F3` (`=D3-E3`) = `(80,000.00)`, `Variances!E2` (`=D2-F2`) = `(80,000.00)` — all formatted `#,##0.00;(#,##0.00)` (2 decimals) | **PASS** |
| `review_2026-06_with_answers.xlsx` | 8 | `0` | None | `Brief!B4` = `44,70,000.00` (matches browser), all formulas formatted 2 decimals | **PASS** |
| `HR.xlsx` (from zip) | 1 | `0` | None | Opened cleanly | **PASS** |
| `SALES.xlsx` (from zip) | 1 | `0` | None | Opened cleanly | **PASS** |
| `TECH.xlsx` (from zip) | 1 | `0` | None | Opened cleanly | **PASS** |

*(Note: Excel displays Indian digit grouping `45,20,000.00` / `44,70,000.00` due to the host OS locale; exact numeric values match the browser.)*

---

## Failures & Exact Root Causes

### Failure #1 — Step 9: June's accepted open item missing in July
- **What happened:** In Step 6, our test clicked **Reset Period** on `2026-06` and re-ran `2026-06` with `renamed_june` CSVs (without re-uploading `filled_owners`). `update_open_items()` replaces all rows where `opened == period` on every run — so re-running June **without** answers silently wiped June's previously saved `Cap agency spend Q2` item from `open_items.csv`.
- **Repro:**
  1. Run June (`2026-06`) and upload `HR.xlsx` with an accepted timing action.
  2. Click **Reset Period** on June, then re-run June without uploading `HR.xlsx` again.
  3. Run July (`2026-07`). June's follow-up row is gone.
- **Note:** This is a **real UX/data-loss footgun**: re-running a period without answers silently deletes that period's prior open items without warning.

### Failure #2 — Step 11: Assertion failed on refresh + console/network log notes
- **What happened:**
  1. `results_retained_after_reload=False` was caused by the same missing `"Cap agency spend Q2"` text wiped in Step 6 (not by `GET /` losing the run — `Close Package` remained rendered).
  2. `console_errors=1`: the intentional HTTP `400` error response from Step 8 (`actuals.csv row 29: bad amount '12,50'`).
  3. `failed_reqs=3`: Chromium reports `net::ERR_ABORTED` on the 3 file-download links (`review_2026-06.xlsx`, `owners_2026-06.zip`, `review_2026-06.xlsx`) — normal Playwright download-stream behavior, not server errors.

---

## Network Summary
- **External requests (outside `127.0.0.1`):** **`0`** across the entire session.
- **Artifacts:** All screenshots (`qa/browser/screenshots/`), downloaded files (`qa/browser/downloads/`), test files (`qa/browser/test_files/`), and raw JSON (`qa/browser/pw_results.json`) are saved under `qa/browser/`.
