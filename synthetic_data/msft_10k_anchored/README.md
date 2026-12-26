# Synthetic Dataset Anchored to Microsoft FY2024/FY2025 Form 10-K (USD Millions)

> **Important:** This is a **synthetic** monthly close dataset, **not** internal Microsoft records. Only the consolidated annual P&L totals come from public SEC filings. All monthly splits, budget, forecast, cost centers, owners, vendor names, and close-month variances are **invented** for testing.

## Anchored Annual Totals (SEC Form 10-K, FY ended June 30, USD millions)

| Account | P&L Line | Type | FY2024 ($M) | FY2025 ($M) |
| :--- | :--- | :--- | ---: | ---: |
| `4010` | Product Revenue | `revenue` | 64,773 | 63,946 |
| `4020` | Service & Other Revenue | `revenue` | 180,349 | 217,778 |
| `5010` | Product Cost of Revenue | `cogs` | 15,272 | 13,501 |
| `5020` | Service & Other Cost of Revenue | `cogs` | 58,842 | 74,330 |
| `6100` | Research & Development | `opex` | 29,510 | 32,488 |
| `6200` | Sales & Marketing | `opex` | 24,456 | 25,654 |
| `6300` | General & Administrative | `opex` | 7,609 | 7,223 |

## Invented Test Data (NOT real Microsoft data)
- **Monthly allocation:** 12-month seasonality weights summing exactly to the annual totals above.
- **Budget & Forecast:** invented FY25 plan and mid-year forecast (`budget.csv`, `forecast.csv`).
- **Cost centers & owners:** invented departments (`CLOUD`, `DEVICES`, `AI_RND`, `GTM_SALES`, `CORP_GA`).
- **Invented vendors (planted `2025-06` prompts):**
  - `Synthetic_DC_Vendor_A` ($420M/mo for 11 months, $0 in `2025-06`) → triggers **Possibly missing cost**.
  - `Synthetic_GPU_Vendor_B` ($650M first-time spend in `2025-06`) → triggers **New spend or revenue**.
- **Trial balance:** `trial_balance.csv` ties exactly to `2025-06` actuals.

## How to run it
**Web UI (`http://127.0.0.1:5000`):**
1. Set **Close Period:** `2025-06`, **FY Start Month:** `7`, **Materiality ($):** `100`, **Materiality (%):** `5`
2. Upload all 6 CSV files from `synthetic_data/msft_10k_anchored/` and click **Run Review**.

**CLI:**
```powershell
python bva.py synthetic_data\msft_10k_anchored synthetic_out\msft_10k_anchored --period 2025-06 --fy-start 7 --amount 100 --percent 5
```
