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

| Tab | What it is |
| --- | --- |
| Start Here | Pick the year and month (every tab follows), see how many rows each year tab has and whether any use a category that isn't in your lists |
| Financial Snapshot | Balances at the end of the chosen month (from Net Worth) and the bills-at-a-glance grid |
| Categories & Goals | Your categories in four lists with a monthly plan each, "left to assign", yearly goals with progress |
| Annual Spending Plan | Plan / actual / difference for every category and month |
| Month in Review | Snapshot numbers, planned vs. actual, spending summary, top three, reflection boxes |
| Net Worth | Month-end balances you type in, totals, change, chart |
| Dashboard Summary | Year to date, month by month, income by type, top threes, charts |
| 2025, 2026 ... | One tab per year, in Monarch's export columns: Date, Merchant, Category, Account, Original Statement, Notes, Amount, Tags |

## Good to know

- A transaction only counts if its category is in one of the lists on Categories & Goals. The Check column on each year tab flags the ones that aren't.
- Anything in the "Not counted" list (transfers, card payments) is left out on purpose.
- Money sent to savings only shows under Financial goals if Monarch has it in a category from list 3. If Monarch calls it "Transfer", re-categorize it there or it stays uncounted.
- Each year tab's Check column is filled for 6,000 rows and the formulas read 10,000 (`LAST_ROW` in the builder).

## Rebuilding

```bash
python3 sheets/build_sheet.py "sheets/Home Money Dashboard (blank).xlsx" --blank
```

```bash
python3 sheets/verify_sheet.py
```

The second command recalculates the workbook with LibreOffice and compares the formulas with totals computed separately in Python.
