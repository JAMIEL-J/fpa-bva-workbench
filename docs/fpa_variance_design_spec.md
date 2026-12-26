# Design Specification: Local Monthly Variance Review Tool (V1)

**Status:** Draft. Based on published descriptions of the FP&A cycle, not observed users.
**Build marks:** [Built] exists in `bva.py`. [Planned] does not.

## 1. Problem and users

After close, an analyst loads exports, finds material variances, asks budget owners why, and briefs leadership. The tool automates the repetitive parts and keeps data on the analyst's computer.

**Question it answers:** where did we miss or beat budget (month and year to date), why, is it timing or permanent, who owns it, and what does it do to the full year?

**Users:** the analyst runs it. Budget owners only fill in an Excel file. Leadership reads the Brief tab.

## 2. Design principles

1. Code calculates. People give reasons.
2. Failed checks are visible on the first page.
3. Same input files and settings give the same numbers.
4. No outbound network calls and no AI services.

## 3. Architecture

```
CSV files + returned owner files
        |
   load and validate  ->  checks (mapping, owners, trial balance)
        |
   calculate          ->  variances, investigation prompts
        |
   match answers      ->  full-year outlook, follow-ups
        |
   write              ->  review workbook, owner files, run log
```

| Part | Choice | Status |
| :--- | :--- | :--- |
| Language | Python | [Built] |
| Money | `Decimal`, at most 2 decimal places | [Built] |
| Excel read/write | `openpyxl` | [Built] |
| Storage | Files only, no database | [Built] |
| Interface | Command line | [Built] |
| Analyst screen | Local Flask + Waitress web app with Jinja2 templates and plain HTML/CSS (traditional corporate UI): upload, check results, preview, download. Bound to `127.0.0.1`, no usage statistics or telemetry | [Planned] |

V1 is one file, `bva.py`. Split it into load, rules and output modules when the screen is added.

## 3A. Analyst screen and launch [Planned]

The analyst never types a command. Double-clicking `start.bat` (Windows) starts the local Flask + Waitress server bound to `127.0.0.1` and opens it in the browser. The screen calls the same calculation code as the command line.

**UI approach:** plain server-rendered HTML/CSS (Jinja2) in a traditional corporate internal-finance style — dense bordered tables, muted header bar, tab strip, and standard form controls. No Streamlit, no Node/npm build step, and no external assets or outbound requests.

| Step on screen | What the analyst does | What the app does |
| :--- | :--- | :--- |
| 1. Load | Uploads the CSV files (forecast optional) | Names any missing file or column |
| 2. Settings | Picks close month, limits, fiscal year start | Fills in defaults |
| 3. Run | Presses **Run** | Shows passed and failed checks first; marks output DRAFT if any fail |
| 4. Review | Reads variances and prompts | Shows them in tables, read-only |
| 5. Ask | Downloads owner files (zip) and sends them through the company's approved channel | Creates only this run's files |
| 6. Answers | Uploads returned files and runs again | Matches answers, lists unmatched rows and missing owners |
| 7. Finish | Downloads the review workbook | Includes the run log |

**Keeping the work between visits:** the analyst picks a working folder on their computer. The app saves inputs, outputs and open items there, one subfolder per period. Temporary upload copies are deleted.

**Errors:** shown in plain words with the file and row. The analyst never sees a Python traceback.

**Launch limits:** V1 needs Python and the packages installed once. A packaged `.exe` would remove that step, but company computers may block unapproved programs. V1 is a portfolio demo; use at a company needs IT approval.

**Acceptance test:** a person who did not build it completes steps 1 to 7 with the sample data, using only the on-screen instructions.

## 4. Data model

| File | Columns |
| :--- | :--- |
| `actuals.csv` | period, account, cost_center, amount; optional vendor |
| `budget.csv` | period, account, cost_center, amount (full year) |
| `forecast.csv` (optional) | same as budget |
| `mapping.csv` | account, pl_line, type (`revenue`, `cogs`, `opex`) |
| `owners.csv` | cost_center, owner_name |
| `trial_balance.csv` | period, account, amount |

Period is `YYYY-MM`. Revenue and costs are positive; credits are negative. Prior year comes from older rows in `actuals.csv`. One company and one currency per run. There is no currency column, so the tool cannot check this.

## 5. Processing rules

### 5.1 Validation

| Condition | Result |
| :--- | :--- |
| Missing file or column, bad period or amount, duplicate mapping account | Run stops |
| Unmapped account, missing owner, trial balance mismatch | Output marked DRAFT |

The trial balance is tied by account for the close month only.

### 5.2 Variances

- Grain: P&L line by cost center.
- Variance = actual minus budget. For costs, a positive variance is unfavorable.
- Flagged when the amount limit (10,000) **and** percentage limit (10%) are both met, in the month or year to date. Zero budget uses the amount only.
- Limits are set per run [Built]. Per-line limits [Planned].
- Fiscal year starts in April, configurable.

### 5.3 Prompts

| Prompt | Rule |
| :--- | :--- |
| Possibly missing cost | Vendor had cost in each of the last 3 months; this month is under 10% of the average |
| New spend or revenue | No earlier activity and over the amount limit |
| Unbudgeted | Actual with no budget |
| Unspent budget | Budget with no actual |

A favorable driver with a missing-cost prompt carries a warning in the Brief.

### 5.4 Owner answers

Fields: reason, driver, nature, expected_month, fy_impact, in_forecast, action, accepted.

- One file per cost center, containing only its lines.
- Answers match on period, P&L line and cost center. Unmatched rows are listed.
- Only `accepted = yes` reasons and impacts reach the Brief and outlook.
- Return-to-owner tracking [Planned]. Top transactions in owner files [Planned].

### 5.5 Full-year outlook

Actual operating profit to date + remaining forecast (or budget) + accepted permanent impacts not already in the forecast.

## 6. Output

| Tab | Content |
| :--- | :--- |
| Brief | Check status, operating profit, outlook, top 3 drivers |
| P&L | Month and year to date, gross margin, comparisons |
| Variances | Flagged lines, owner, status, answers |
| Follow-ups | Timing items and actions |
| Prompts | Items to investigate |
| Data | Actual rows. Mapping copy [Planned] |
| Run log | Settings, file hashes, row counts, failed checks |

The run log is also saved as JSON.

## 7. Auditability and privacy

- [Built] Input hashes, settings, run time, tool version.
- [Built] Text is written as text, so it cannot run as an Excel formula.
- [Planned] Old and new values for mapping and limit changes, with user name.
- The log is not tamper-proof. Outputs are not encrypted.
- No bank or regulatory compliance is claimed. IT and risk decide on use.

## 8. Testing

**Covered by 5 tests:** expected variances, missing vendor warning, unbalanced draft, owner file round trip, 3-decimal and duplicate-mapping rejection.

**Not tested:** forecast, prior year, second-month follow-ups, large files, opening in Microsoft Excel.

## 9. Known issues

- Old owner files stay in the output folder between runs. An analyst could send a stale one.
- Cost center names that differ only in punctuation can produce the same owner file name.
- Follow-ups are recorded even if the answer is not accepted.

## 10. Out of scope

Price/volume/mix, currency conversion, multiple companies, ERP connections, accrual booking, logins, AI commentary.

## 11. Next order of work

1. Fix the three known issues.
2. Test forecast, prior year and a second month.
3. Add the analyst screen and `start.bat` launcher (section 3A).
4. Add owner-file transactions and the change log.
