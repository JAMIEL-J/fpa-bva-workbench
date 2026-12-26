# QA Test Report — FPA BVA Workbench

**Repo commit tested:** `8a8fce3` (`main`)
**Source code modified:** None (read-only QA; all fixtures/scripts live in `qa/` and temp directories).
**Python / Excel environment:** Python `3.14.3` (fresh venv `%TEMP%\fpa_qa_venv`), `flask 3.1.3`, `waitress 3.0.2`, `openpyxl 3.1.5`, `pytest 9.2.0`, Microsoft Excel `Office16\EXCEL.EXE`.

---

## Summary Table

| # | Area | Test | Expected | Actual | Status | Evidence |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| 1.1 | Setup | Fresh venv + `pip install -r requirements.txt` | Clean install | Installed cleanly (`flask 3.1.3`, `waitress 3.0.2`, `openpyxl 3.1.5`, `pytest 9.2.0`) | **PASS** | Command exit 0 |
| 1.2 | Setup | `pytest -v` in fresh venv | All tests pass | `27 passed in 6.64s` | **PASS** | pytest output |
| 1.3 | Setup | Start via `start.bat` | Starts server on `127.0.0.1:5000` | Started cleanly; **caveat:** `start.bat` calls global `python`, not a venv | **PASS** (with caveat) | Server responded `200 OK` on `/` |
| 2.1 | Journey | Interactive browser click-through (June → Owner replies → July → Reset July) | Full browser UX verified | Chrome DevTools MCP unavailable (`DevToolsActivePort` missing / 403) | **NOT TESTED** | Browser subagent error |
| 2.2 | Journey (HTTP) | Live HTTP end-to-end against `start.bat` server: June CSVs → owner zip → mixed replies → July → Reset July | June checks pass, outlook adjusts `-50,000`, rejected row excluded from `open_items.csv`, July inherits June's item, Reset July preserves June | June `Checks passed`, outlook `4,520,000.00` → rerun with accepted permanent `TECH` `-50,000` → outlook `4,470,000.00`; `open_items.csv` contains only `HR` (`Cap agency spend`); July shows `Cap agency spend`; Reset July removes `2026-07/` while keeping `2026-06/` and `open_items.csv` | **PASS** | Live HTTP script against `127.0.0.1:5000` |
| 3.1 | Math | Independent recalculation (no `bva*` imports) vs `review_2026-06.xlsx` | `0.00` diff on all amounts | All 30+ checks matched with `diff=0.00` (Op Profit, YTD, FY Outlook `4,520,000.00`, Gross Profit, Actual/Budget/PY lines, Variance effects). Gross Margin % rounded to 1 decimal (`89.7` vs `89.7436%`). | **PASS** | `qa/independent_check.py` |
| 4.1 | Break-it | Unbalanced TB (`+1.00` on `4000`) | Marked `DRAFT` | `status='DRAFT: checks failed'`, `['Trial balance mismatch 4000: -1.00']` | **PASS** | `qa/break_tests.py` |
| 4.2 | Break-it | Unmapped account `9999` | Marked `DRAFT` | `status='DRAFT: checks failed'`, `['Unmapped account 9999']` | **PASS** | `qa/break_tests.py` |
| 4.3 | Break-it | Missing owner `NEW_CC` | Marked `DRAFT` | `status='DRAFT: checks failed'`, `['No owner for cost center NEW_CC']` | **PASS** | `qa/break_tests.py` |
| 4.4 | Break-it | Missing future budget month (`2026-12`) for account `6100` only | Marked `DRAFT`, outlook blocked | `status='DRAFT: checks failed'`, `outlook=None`, `['Incomplete full-year outlook: missing budget months 2026-12']` | **PASS** | `qa/break_tests.py` |
| 4.5 | Break-it | Duplicate row in `actuals.csv` | Caught by TB tie-out | `status='DRAFT: checks failed'`, `['Trial balance mismatch 6000: 20000.00']` | **PASS** | `qa/break_tests.py` |
| 4.6 | Break-it | **Duplicate row in `budget.csv`** | Should warn or reject duplicate budget key | **`status='Checks passed'`, `month_budget=870000.00` (silently doubled +$500,000)** | **FAIL** | `qa/break_tests.py` |
| 4.7 | Break-it | Same non-canonical file uploaded twice in dropzone | Requires user confirmation | HTTP `200`, confirmation panel displayed | **PASS** | `qa/break_tests.py` |
| 4.8 | Break-it | Wrong file (`budget.csv`) in `mapping` slot | Rejected clearly | HTTP `400`, `mapping.csv: missing columns ['pl_line', 'type']` | **PASS** | `qa/break_tests.py` |
| 4.9 | Break-it | Answer file from wrong month (`2026-05`) | Reported unmatched | `unmatched=["Answer not matched: HR.xlsx: ('Recruiting', 'HR')"]` | **PASS** | `qa/break_tests.py` |
| 4.10 | Break-it | Answer file with edited key (`Recruiting Typo`) | Reported unmatched & owner missing | `unmatched=["Answer not matched: HR.xlsx: ('Recruiting Typo', 'HR')"]`, `missing_owners=['HR', 'SALES', 'TECH']` | **PASS** | `qa/break_tests.py` |
| 4.11 | Break-it | Answer file with deleted row | Owner stays missing | `unmatched=[]`, `missing_owners=['HR', 'SALES', 'TECH']` | **PASS** | `qa/break_tests.py` |
| 4.12 | Security | POST without CSRF token (`/reset`, `/load-sample`) | HTTP `403` | `reset_no_csrf=403`, `sample_no_csrf=403` | **PASS** | `qa/break_tests.py` |
| 4.13 | Security | Wrong `Host` header (`attacker.example.com`) | HTTP `403` | `bad_host=403` | **PASS** | `qa/break_tests.py` |
| 4.14 | Security | Path traversal (`../../etc`, `..%2F..%2Fsecret`) | Rejected (`400`/`404`) | `trav_post=400`, `trav_dl=404` | **PASS** | `qa/break_tests.py` |
| 4.15 | Scale | **50,000 rows in `actuals.csv`** | Complete promptly with reasonable memory | **Timed out (>60s)**; earlier un-capped run hung >13 minutes before manual cancellation | **FAIL** | `qa/break_tests.py` |
| 6.1 | Excel | Open `review_2026-06.xlsx` in desktop Microsoft Excel | No repair prompt, 0 formula errors | 8 sheets, **0 repair prompts, 0 formula errors**; `P&L!F2` (`=D2-E2`) → `60000`, `P&L!F3` (`=D3-E3`) → `-80000`, `Variances!E2` (`=D2-F2`) → `-80000`. Note: formula cells lack `#,##0.00` number formatting. | **PASS** (minor formatting note) | Excel COM check |
| 6.2 | Excel | Open `HR.xlsx`, `SALES.xlsx`, `TECH.xlsx` in desktop Microsoft Excel | No repair prompt, 0 errors | All 3 opened cleanly, 1 sheet each, **0 repair prompts, 0 formula errors** | **PASS** | Excel COM check |

---

## Failures Ordered by Severity

### 1. Wrong numbers (HIGH) — Duplicate rows in `budget.csv` silently pass and double the budget
- **Observed:** Adding a duplicate `2026-06,4000,SALES,500000.00` row to `budget.csv` produces `status='Checks passed'` and `month_budget=870,000.00` instead of `370,000.00`.
- **Why:** Actuals have a Trial Balance tie-out; budget and forecast have no duplicate `(period, account, cost_center)` check.
- **Repro:**
  1. Copy `qa/fixtures/clean_june/` to a temp folder.
  2. Append `2026-06,4000,SALES,500000.00` to `budget.csv`.
  3. Run `python bva.py <dir> <out> --period 2026-06`.
  4. Observe exit code `0`, `Checks passed`, and `month_budget = 870000.00`.

### 2. Data loss / privacy
- **None observed** in tested paths (`Reset Period` deletes only `<work>/<period>/`, leaving `<work>/open_items.csv` and other periods intact; CSRF, `Host`, and path-traversal checks all returned `403`/`400`/`404`).

### 3. Crashes / hangs (MEDIUM) — 50,000-row run times out (>60s)
- **Observed:** Writing 50,027 rows in `actuals.csv` timed out past `60s` (and an earlier un-timed run hung >13 minutes).
- **Likely cause:** `bva_output.py`'s `put()` appends each row to an in-memory standard `openpyxl` worksheet and applies `Font` / `number_format` / `data_type` cell-by-cell across all 50k × 5 cells.
- **Repro:** Append 50,000 historical rows (`2025-01,6000,TECH,V0,1.00`) to `qa/fixtures/clean_june/actuals.csv` and run `python bva.py <dir> <out> --period 2026-06`.

### 4. Usability (LOW)
- **Interactive browser journey `NOT TESTED`** (Chrome remote debugging was unavailable in this session).
- **Formula cells in Excel lack number formatting:** `P&L!F2` / `Variances!E2` display `60000` / `-80000` rather than `60,000.00` / `(80,000.00)`.
- **Gross Margin % rounded to 1 decimal place:** `89.7` instead of `89.74%`.
- **`start.bat` uses global `python`:** does not auto-detect or activate a virtual environment.
- **No error shown if an uploaded `budget.csv` / `forecast.csv` row has missing/blank amounts:** untested beyond messy suite below.

---

## Section 5 — Messy Export Test Matrix

| Variant | Result | Exact message / behavior | Manual edits needed to load |
| :--- | :--- | :--- | :--- |
| `01_title_rows.csv` | Rejected (clear) | `actuals.csv: missing columns ['account', 'amount', 'cost_center', 'period']` | **1** (delete 3 title/blank rows above header) |
| `02_subtotals.csv` | Rejected (clear) | `actuals.csv row 7: period must be YYYY-MM` | **1** (delete subtotal & grand total rows) |
| `03_diff_columns.csv` | Rejected (clear) | `actuals.csv: missing columns ['account', 'amount', 'cost_center', 'period']` | **5** (rename all 5 headers) |
| `04_paren_negatives.csv` | Rejected (clear) | `actuals.csv row 6: unreadable amount '(1,200.00)'` | **1** (convert `(1,200.00)` → `-1200.00` per row) |
| `05_ddmmyyyy.csv` | Rejected (clear) | `actuals.csv row 2: period must be YYYY-MM` | **1** (reformat date column `dd-mm-yyyy` → `YYYY-MM`) |
| `06_indian_numbers.csv` | **Accepted** (numbers parsed accurately) | `5,60,000.00` parsed to `560000.00` (fixture's `DRAFT` was solely missing `5000` in TB tie-out, not number parsing) | **0** for comma format |
| `07_debit_credit.csv` | Rejected (clear) | `actuals.csv: missing columns ['amount']` | **2** (add `amount = debit - credit`, drop extra columns) |
| `08_wide_months.csv` | Rejected (clear) | `actuals.csv: missing columns ['amount', 'period']` | **1** (unpivot/melt wide month columns to long format) |
| `09_merged_cells.xlsx` | Rejected (clear) | HTTP `400`: `Actuals: please upload a .csv file (got '09_merged_cells.xlsx')` | **3** (export as CSV, unmerge/delete title row) |
| `10_all_combined.csv` | Rejected (clear) | `actuals.csv: missing columns ['account', 'amount', 'cost_center', 'period']` | **6+** (all edits above combined) |

*(Good news: zero messy formats caused `ACCEPTED WITH WRONG NUMBERS`.)*

---

## QA Artifacts Generated (all in `qa/`)
- `qa/qa_data_gen.py` — reproducible fixture generator
- `qa/independent_check.py` — zero-`bva*`-import math verifier
- `qa/break_tests.py` — Section 4 & 5 runner
- `qa/fixtures/clean_june/`, `qa/fixtures/clean_july/`, `qa/fixtures/messy/`
- `qa/TEST_REPORT.md` — this report
