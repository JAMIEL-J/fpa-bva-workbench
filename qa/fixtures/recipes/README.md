# Recipe Design Fixtures (Invented Data)

These fixtures exist to design the upcoming **import recipe** feature (post-V1). All entities, vouchers, parties, and amounts are **invented**. Nothing is copied from other repositories.

---

## 1. ERPNext-style General Ledger (`erpnext_gl/`)

> **Status: not verified against a real export.**

- **Raw input:** `erpnext_gl/erpnext_general_ledger.csv`
- **Expected output:** `erpnext_gl/expected_actuals.csv`
- **Headers:** `Posting Date, Account, Debit (INR), Credit (INR), Voucher Type, Voucher No, Party, Cost Center, Remarks`
- **What the recipe must do:**
  1. Skip non-transaction rows:
     - `Opening Entry` / `Opening Balance` (`OPN-2026-0001`, `10,00,000.00` credit — deliberately non-zero so a broken filter fails loudly).
     - `Total` and `Closing (Opening + Movement)` summary rows.
  2. Parse Indian digit grouping (`5,60,000.00`, `1,200.00`, `2,32,500.50`, `15,61,200.00`).
  3. Normalize `Posting Date` (`YYYY-MM-DD`) → `period` (`YYYY-MM`).
  4. Map `Account` labels (`4000 - Product Revenue - VSPL`, etc.) → canonical account codes (`4000`, `5000`, `6000`, `6100`).
  5. Map `Cost Center` labels (`Sales - VSPL` → `SALES`, `Tech - VSPL` → `TECH`, `HR - VSPL` → `HR`). If a row has no cost center, fall back to an account→cost-center map from the recipe, or stop and ask.
  6. Convert Debit/Credit to V1's sign convention (**revenue and costs are positive; credits/refunds are negative**):
     - **Revenue** (`4000`): `Credit - Debit` (`SINV-2026-0041` → `560000.00`; credit note `SINV-2026-0042` → `-25000.00`).
     - **COGS / OpEx** (`5000`, `6000`, `6100`): `Debit - Credit` (refund `JV-2026-0009` → `-1200.00`).
  7. Copy `Party` → `vendor`.
- **Expected row count:** `7` transactions (0 opening, 0 total, 0 closing).
- **Expected net sums by account:**
  - `4000` (`SALES`): `535000.00`
  - `5000` (`TECH`): `85000.00`
  - `6000` (`TECH`): `18800.00`
  - `6100` (`HR`): `102500.50`

---

## 2. Tally-style Ledger (`tally_ledger/`)

> **Status: invented layout, not verified against a live TallyPrime export.**

- **Raw input:** `tally_ledger/tally_ledger.xlsx` (sheet `Ledger`)
- **Expected output:** `tally_ledger/expected_actuals.csv`
- **Layout:**
  - Rows 1–4: merged title block (`Vindhya Systems Pvt. Ltd.`, `Cloud Hosting (5000)`, `Ledger Account`, `1-Jun-26 to 30-Jun-26`), row 5 blank.
  - Row 6: header `Date, Particulars, Vch Type, Vch No., Debit, Credit` — **no cost centre column**.
  - Column A (`Date`): **real Excel `date` cells** (formatted `dd-mmm-yy`), NOT strings.
  - Row 7: `Opening Balance` (`2026-06-01`, Dr `120,000.00`) — **must be skipped**.
  - Rows 8–12: 5 actual June transactions (including a `Debit Note` credit of `15,000.00`).
  - Row 13: `By Closing Balance` (`2026-06-30`, Cr `325,000.00`, deliberately carrying a real Excel date!) — **must be skipped**.
  - Row 14: `Total (Closing Balance: 3,25,000.00 Dr)` (`Dr 340,000.00`, `Cr 340,000.00`) — **must be skipped**.
- **Cost center rule (absent column):**
  - Recipe maps account `5000` (`Cloud Hosting`) → `TECH`.
  - If an account has no cost center mapping in the recipe, the importer must **stop and ask** the user (never silently assign a default or write blank).
- **Double-entry check:**
  - Opening (`120,000.00`) + June Debits (`220,000.00`) = `340,000.00`
  - June Credits (`15,000.00`) + Closing (`325,000.00`) = `340,000.00`
- **Expected row count:** `5` transactions (0 opening, 0 closing, 0 total).
- **Expected net sum:** `5000` (`TECH`) = `205000.00`.

---

## Regenerating

```powershell
python qa\fixtures\recipes\generate_recipe_fixtures.py
```
