# Home Money Dashboard for Google Sheets

The same dashboard tabs as the app, as a spreadsheet fed by year tabs of transactions. No connections, no code: paste Monarch's export in and the tabs fill.

| File | Use |
| --- | --- |
| `Home Money Dashboard (sample data).xlsx` | Made-up numbers, to see how it looks |
| `Home Money Dashboard (blank).xlsx` | The one to use. Monarch's default category names are already in the lists |

## Getting it into Google Sheets

1. In Google Drive: New → File upload, pick the blank file.
2. Open it, then File → Save as Google Sheets.

## Tabs

Laid out to follow the template screenshots the dashboard was designed from.

| Tab | What it is |
| --- | --- |
| Start Here | Pick the year (every tab follows), see how many rows each year tab has and whether any use a category that isn't in your lists |
| Financial Snapshot | Phase 1: cash, debt and investment accounts with balances from Net Worth. Phase 2: paycheck breakdown and recurring bills. Bills at a glance, four months across |
| Categories + Goals | Income, investments (qualified and non-qualified), savings, essential and non-essential expenses, debt payoff, each with monthly amounts and annual goals, plus the budget allocation donut |
| Annual Spending Plan | Plan / Actual / +/− for every line and month, grouped into collapsible sections, totals and monthly average, amount remaining, percent of income summary |
| Income + Expense | The chosen year's transactions shown in the template's log columns (first 2,500 rows) |
| Savings + Investments, Debt Payoff Log | Annual goal, year-to-date progress and remaining for each goal |
| Net Worth | Month-end balances you type in, with month-over-month % change for every account and group |
| Jan ... Dec | Month in Review: nine snapshot tiles, breakdown charts, spending and goals summaries, rates, and the three-step reflection you fill in |
| Dashboard Summary | Income, Savings, Investments, Expense, Debt and Net Worth reports. The month dropdown in the Net Worth Report also sets the month for Financial Snapshot |
| 2025, 2026 ... | One tab per year, in Monarch's export columns: Date, Merchant, Category, Account, Original Statement, Notes, Amount, Tags |
| Chart Data | Helper numbers for the charts; nothing to type |

## Good to know

- A transaction only counts if its category is typed into one of the lists on Categories + Goals. The Check column on each year tab flags the ones that aren't.
- Anything in the "Not counted" list (transfers, card payments) is left out on purpose.
- Savings, investments and debt count only money going out in those categories. If Monarch calls a move to savings "Transfer", give it its own category there (for example "Emergency Fund") or it stays uncounted.
- Each year tab's Check column is filled for 6,000 rows and the formulas read 10,000 (`LAST_ROW` in the builder).
- Checked by recalculating in LibreOffice. Charts and fonts can shift a little when Google Sheets converts the file.

## Filling it from Monarch's exports in one go

Instead of pasting, a script can build the workbook already filled: one tab per year of transactions, month-end balances on Net Worth, and a starting monthly plan (the latest year's average, rounded to $5).

```bash
python3 sheets/fill_from_monarch.py Transactions.csv Balances.csv mapping.json "Home Money Dashboard.xlsx"
```

`mapping.json` says which list each Monarch category goes in and which group each account belongs to; the format is at the top of the script. The script stops and names any category or account the mapping misses. Keep the exports, the mapping and the filled workbook out of this repository.

## Rebuilding

```bash
python3 sheets/build_sheet.py "sheets/Home Money Dashboard (blank).xlsx" --blank
```

```bash
python3 sheets/verify_sheet.py
```

The second command recalculates the workbook with LibreOffice and compares the formulas with totals computed separately in Python.
