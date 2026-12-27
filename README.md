# fpa-bva-workbench

**Local-first FP&A monthly Budget vs. Actuals (BVA) variance review workbench.**

Runs entirely on your machine (`127.0.0.1`), uses exact `Decimal` arithmetic, ties out trial balance and independent budget/forecast control totals, flags potentially missing recurring vendor accruals, generates per-owner Excel reply templates, and produces an auditable 8-tab Excel review workbook with a SHA-256 JSON run log.

No database · No outbound network requests · No telemetry · No AI services

> **Scope note:** This is a V1 local utility and portfolio project. It does **not** claim bank or regulatory compliance. Outputs are unencrypted local files; IT and risk teams decide on organizational use.

---

## How it works

```mermaid
flowchart LR
    A["Monthly CSV exports<br/>(Actuals, Budget, Mapping, Owners, TB)"] --> B["Validate & Tie Out<br/>(TB, control totals, FY coverage)"]
    B --> C["Calculate Variances & Prompts<br/>(Decimal math, accrual checks)"]
    C --> D["Owner Reply Files<br/>(one .xlsx per cost center)"]
    D --> E["Match Returned Answers<br/>(Outlook & follow-ups)"]
    E --> F["Review Workbook & Run Log<br/>(8-tab .xlsx + SHA-256 JSON)"]
```

---

## Quickstart

### Windows (recommended)
1. Create a virtual environment and install dependencies once:
   ```powershell
   py -3 -m venv .venv
   .venv\Scripts\python.exe -m pip install -r requirements.txt
   ```
2. Double-click `start.bat`.  
   The launcher automatically detects `.venv`, `venv`, `py -3`, or `python`, verifies required packages, starts Waitress on `http://127.0.0.1:5000`, and opens your browser.
3. Click **Load Sample (2026-06)** to run a full passing close immediately.

### macOS / Linux
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python3 web.py
```

Open `http://127.0.0.1:5000`.

### Command line (CLI)
```powershell
python bva.py sample_data sample_out `
  --period 2026-06 `
  --fy-start 4 `
  --amount 10000 `
  --percent 10 `
  --budget-total 8190000
```
Pass `--forecast-total <amount>` whenever a forecast file is included in the input folder.

---

## Input datasets

In the **web UI**, uploaded files can have **any filename** (for example, `June_GL_Export.csv` or `FY27_Plan.csv`). Non-canonical filenames stop at a confirmation screen so you assign each file's role explicitly before anything runs.

In **CLI mode**, place CSV files in the input directory using the canonical names shown below.

| Dataset | Required columns | CLI filename | Notes |
| :--- | :--- | :--- | :--- |
| **Actuals** | `period`, `account`, `cost_center`, `amount` *(optional: `vendor`)* | `actuals.csv` | Include 3+ prior months for missing-cost prompts and 12+ for prior-year comparisons |
| **Budget** | `period`, `account`, `cost_center`, `amount` | `budget.csv` | Full fiscal year required for outlook; represent zero months with explicit `0` rows |
| **Forecast** *(optional)* | `period`, `account`, `cost_center`, `amount` | `forecast.csv` | When provided, used for remaining FY months in the outlook |
| **Account Mapping** | `account`, `pl_line`, `type` | `mapping.csv` | `type` must be `revenue`, `cogs`, or `opex`; duplicate accounts are rejected |
| **Cost Center Owners** | `cost_center`, `owner_name` | `owners.csv` | Assigns a budget owner to each cost center |
| **Trial Balance** | `period`, `account`, `amount` | `trial_balance.csv` | Tied by account against actuals for the close month |

**Formatting rules**
- **Period:** `YYYY-MM`
- **Signs:** revenue and costs are positive; credits/refunds are negative (at most 2 decimal places)
- **Separators:** plain numbers, Western grouping (`1,200.00`), or Indian grouping (`5,60,000.00`). Malformed grouping (`12,50`, `1,5`, `1.200,00`) is rejected with file and row.

---

## Controls & auditability

- **Independent control totals:** missing or mismatched budget total (or forecast total when a forecast is loaded) marks the run **`DRAFT: checks failed`**. Totals are never auto-computed from the uploaded file.
- **Full-year outlook gate:** if any budgeted `(account, cost_center)` is missing a future fiscal-year month, the outlook is blocked and the run is marked **`DRAFT`**.
- **Validation checks:** unmapped accounts, missing owners, and close-month trial balance mismatches mark the run **`DRAFT`**.
- **Duplicate detection:** identical rows emit warnings in the run log without silently rejecting intentional repeats.
- **Spreadsheet safety:** untrusted text starting with `=`, `+`, `-`, or `@` is written as plain text with `quotePrefix=True` to prevent formula injection. Allowed formula cells are formatted `#,##0.00;(#,##0.00)`.
- **Local web hardening:** binds strictly to `127.0.0.1`, enforces a `Host` allowlist (`127.0.0.1`, `localhost`, `::1`), requires a per-session CSRF token on every `POST`, uses Post/Redirect/Get (`302 -> /`), and never exposes Python tracebacks.
- **Data hygiene:** `work/` is ignored by Git so local company data is never accidentally committed.

---

## Outputs

| Artifact | Purpose |
| :--- | :--- |
| `review_<period>.xlsx` | 8-tab workbook: `Brief`, `P&L`, `Variances`, `Follow-ups`, `Prompts`, `Data`, `Mapping`, `Run log` |
| `owners/*.xlsx` | One reply template per cost center (stale files cleared every run; colliding punctuation gets distinct hashed filenames) |
| `runlog_<period>.json` | Timestamp, version, settings, SHA-256 input file hashes, failed checks, warnings, and unmatched answers |
| `open_items.csv` | Stored outside period folders (`<work>/open_items.csv`) so accepted follow-ups persist across months and survive `Reset Period` |

**Follow-up update rule** (keyed by `period`, `pl_line`, `cost_center`):
- `accepted=yes` with `timing` or an `action` adds or replaces that item.
- `accepted=no`, or `accepted=yes` with non-timing nature and blank `action`, removes that item.
- No answer file, missing row, or blank `accepted` preserves the existing item.
- To close a follow-up item, re-run its original month with the updated owner answers.

---

## Current scope & roadmap

**V1 limits**
- Single entity, single currency, P&L only (no FX conversion, Balance Sheet, Cash Flow, or price/volume/mix).
- Single-user local storage (no logins or database).
- Exact column header names are required by V1 directly (see `recipe/` below for WIP conversion).

**Planned next**
- Wire the config-driven `recipe/` converter into the web UI so messy ERP exports convert directly without manual header edits.
- Add `Var %`, explicit Favorable / Unfavorable labels, and P&L subtotal variances (`Gross profit`, `Gross margin %`, `Operating profit`).
- Verify recipes against real anonymized ERP/Tally exports.

---

## Project structure

```text
bva.py                  # Thin orchestrator & CLI entrypoint
bva_load.py             # CSV/Excel loading & strict money/period validation
bva_rules.py            # Fiscal year, checks, variances, prompts, outlook, follow-ups
bva_output.py           # Excel workbook, owner templates, open_items.csv, run log
web.py                  # Local Flask + Waitress web app (127.0.0.1)
start.bat               # Windows launcher (.venv / venv / py -3 / python aware)
templates/              # Jinja2 HTML templates (no external CDNs)
static/                 # Plain corporate CSS (system fonts only)
sample_data/            # Full-FY synthetic sample dataset (budget total: 8,190,000)
synthetic_data/         # Synthetic dataset anchored to public FY24/FY25 10-K totals
recipe/                 # WIP config-driven ERP export converter (not yet wired to UI)
tests/                  # Automated pytest suite
docs/                   # Design specification
qa/                     # Independent verification scripts, reports, and screenshots
.github/workflows/      # GitHub Actions CI running pytest on Python 3.11 & 3.12
```

---

## Testing

```powershell
python -m pytest -v
```

CI runs the full suite automatically on pushes and pull requests to `main` (Python 3.11 and 3.12).

---

## License

[MIT](LICENSE) — Copyright (c) 2026 J.JAMIEL.
