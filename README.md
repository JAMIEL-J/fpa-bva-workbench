# fpa-bva-workbench

Local-first FP&A monthly Budget vs. Actuals (BVA) variance review tool. Runs entirely on your machine (`127.0.0.1`), uses exact `Decimal` arithmetic, checks trial balance and full-year budget/forecast control totals, flags missing recurring vendor costs, generates per-owner Excel reply files, and produces an auditable 8-tab Excel review pack with a SHA-256 JSON run log.

No database, no outbound network requests, no telemetry, and no AI services.

> **Disclaimer:** This is a V1 local utility and portfolio project. It does **not** claim bank or regulatory compliance. Outputs are unencrypted local files; IT and risk teams decide on company use.

---

## Quickstart

### Windows (double-click)
1. Create a virtual environment (recommended) and install dependencies once:
   ```powershell
   py -3 -m venv .venv
   .venv\Scripts\python.exe -m pip install -r requirements.txt
   ```
2. Double-click `start.bat` (automatically detects `.venv`, `venv`, `py -3`, or `python`, checks required packages, starts Waitress on `http://127.0.0.1:5000`, and opens your browser).
3. Click **Load Sample (2026-06)** to see a full passing run immediately.

### macOS / Linux (or manual launch)
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python3 web.py
```

Open `http://127.0.0.1:5000`.

### Command line (CLI)
```powershell
python bva.py sample_data sample_out --period 2026-06 --fy-start 4 --amount 10000 --percent 10 --budget-total 8190000
```
Optional flag: `--forecast-total <total>` (required when `forecast.csv` is present).

---

## Input CSV schema

| File | Columns | Notes |
| :--- | :--- | :--- |
| `actuals.csv` | `period`, `account`, `cost_center`, `amount` (+ optional `vendor`) | Include 3+ prior months for missing-cost prompts, 12+ for YoY |
| `budget.csv` | `period`, `account`, `cost_center`, `amount` | Full fiscal year required for outlook (explicit `0` rows for zero months) |
| `forecast.csv` | Same as `budget.csv` | Optional; used for remaining months in outlook when present |
| `mapping.csv` | `account`, `pl_line`, `type` | `type` must be `revenue`, `cogs`, or `opex`; no duplicate accounts |
| `owners.csv` | `cost_center`, `owner_name` | Assigns a budget owner to each cost center |
| `trial_balance.csv` | `period`, `account`, `amount` | Tied by account against actuals for the close month |

- Periods are `YYYY-MM`.
- Revenue and costs are positive; credits/refunds are negative (max 2 decimals).
- Accepts plain numbers, Western grouping (`1,200.00`), or Indian grouping (`5,60,000.00`). Rejects malformed grouping (`12,50`, `1,5`, `1.200,00`).
- Uploaded filenames in the web dropzone do not need to match canonical names; non-canonical files stop for explicit user confirmation before running.

---

## Outputs

- **`review_<period>.xlsx`** — 8 tabs: `Brief`, `P&L`, `Variances`, `Follow-ups`, `Prompts`, `Data`, `Mapping`, `Run log`. Formula cells carry `#,##0.00;(#,##0.00)` formatting, and untrusted text starting with `=`, `+`, `-`, or `@` is stored as text to block formula injection.
- **`owners/*.xlsx`** — one file per cost center containing only its flagged variances (stale files cleared every run; punctuation collisions get distinct hashed names).
- **`runlog_<period>.json`** — settings, run time, tool version, SHA-256 input hashes, failed checks, warnings, and unmatched answers.
- **`open_items.csv`** — stored at `<work>/open_items.csv` outside period folders so open items carry across months and survive `Reset Period`.

---

## Controls & security

- Missing or mismatched **budget control total** (and **forecast control total** when forecast is loaded) marks the output **`DRAFT: checks failed`**.
- Unmapped accounts, missing owners, close-month trial balance mismatches, or missing future-month `(account, cost_center)` rows mark the output **`DRAFT`**.
- Duplicate identical rows produce warnings in the run log without rejecting valid intentional repeats.
- Web app binds strictly to `127.0.0.1`, enforces a `Host` header allowlist (`127.0.0.1`, `localhost`, `::1`), requires a per-session CSRF token on every `POST`, uses Post/Redirect/Get (`302 -> /`), and never leaks Python tracebacks.
- `work/` is listed in `.gitignore` so local company uploads and outputs are not committed.

---

## Known V1 scope & limits

- Single entity, single currency, P&L only (no FX conversion, Balance Sheet, Cash Flow, or price/volume/mix).
- Single-user local files (no logins or database).
- To close a follow-up item, re-run its original month with the updated owner answers.
- `recipe/` is an experimental, config-driven export converter (in progress; not yet wired into the web UI).

---

## Project layout

```text
bva.py            # Thin orchestrator & CLI entrypoint
bva_load.py       # CSV/Excel loading & strict money/period validation
bva_rules.py      # Fiscal year, checks, variances, prompts, outlook, follow-ups
bva_output.py     # Excel workbook, owner files, open_items.csv, JSON run log
web.py            # Local Flask + Waitress web app (127.0.0.1)
start.bat         # Windows launcher (.venv/venv/py -3/python aware)
templates/        # Jinja2 HTML templates (no external CDNs)
static/           # Plain corporate CSS (system fonts only)
sample_data/      # Full-FY synthetic sample dataset (budget total: 8,190,000)
synthetic_data/   # Synthetic dataset anchored to public FY24/FY25 10-K totals
recipe/           # Experimental config-driven ERP export converter (WIP)
tests/            # Automated pytest suite
docs/             # Design specification
qa/               # QA test reports, scripts, and browser screenshots
```

---

## Running tests

```powershell
python -m pytest -v
```

---

## License

[MIT](LICENSE) — Copyright (c) 2026 J.JAMIEL.
