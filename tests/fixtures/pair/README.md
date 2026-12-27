# Synthetic export pair (invented data, not a real ERP layout)

`*_export.xlsx` is the input. `*_expected.csv` is what the recipe must produce, line for line.

## Month 1: June (guided setup, saved as the recipe)
1. Find the header row below the merged titles.
2. Drop subtotal, blank, grand total and footer rows.
3. Period comes from Posting Date (dd-mm-yyyy text).
4. Account is the code before " - " in GL Account.
5. Department to cost center: Sales Dept=SALES, Technology=TECH, Human Resources=HR.
6. Read Indian digit grouping; (x) means negative.
7. Revenue amount = Credit - Debit. Cost amount = Debit - Credit. Account type comes from the mapping.

## Month 2: July (run the saved recipe)
The layout changed: one more title row, a new Voucher No column, moved columns.
The recipe must cope with that by matching header names, not positions.
Account 6200 is new: it must STOP and ask. Expected output assumes the user maps
6200 to P&L line "Travel", type opex.

## Checks
| Month | Rows | Debit total | Credit total | Revenue | Cost |
|---|---|---|---|---|---|
| June | 7 | 1,20,000.00 | 5,70,000.00 | 5,60,000.00 | 1,10,000.00 |
| July | 6 | 1,44,500.00 | 5,10,000.00 | 5,10,000.00 | 1,44,500.00 |

The tool must tie its output to the export's Grand Total row before accepting it.
