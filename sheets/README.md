# Home Money Dashboard for Google Sheets

A household money workbook fed by year tabs of transactions. You bring the transactions (from Monarch or most other programs); the tabs do the adding up and say what stands out in plain sentences.

| File | Use |
| --- | --- |
| `Home Money Dashboard (sample data).xlsx` | Made-up numbers, to see how it looks |
| `Home Money Dashboard (blank).xlsx` | The one to use. Monarch's default category names are already in the lists |
| `HomeMoney.gs` | The optional Home Money menu for Google Sheets |

## Getting it into Google Sheets

1. In Google Drive: New → File upload, pick the workbook.
2. Open it, then File → Save as Google Sheets. Use that new copy from now on.
3. For the Home Money menu: Extensions → Apps Script, delete what is there, paste all of `HomeMoney.gs`, press Save, and reload the spreadsheet. The first time you use the menu, Google asks you to allow the script to edit this spreadsheet.

Everything except the menu works without step 3.

## The Home Money menu

| Menu item | What it does |
| --- | --- |
| Import transactions | Opens an Import tab to paste an export into, recognises the program from the column names, shows what it found, and adds the rows to the right year tabs. Rows already there are not added twice |
| Add a new year | Makes the year tab and lists it on Start Here. If you choose to start the year now, it keeps the finished year's Net Worth as its own tab, carries December forward, and switches the workbook to the new year |
| Sort transactions, newest first | Sorts every year tab. Nothing depends on the order; this is only for reading |
| Find recurring charges | Adds merchants that charge about the same amount most months to the Recurring Charges tab |
| Loan payoff sliders | A side panel with sliders for the three extra-payment amounts on Loan Payoff |
| Show cents or whole dollars | Applies the "Show numbers as" choice from Start Here (it also runs by itself when you change that cell) |

Import recognises Monarch, YNAB, Rocket Money, Copilot, Quicken Simplifi and Tiller, and any bank file with a date, a description and an amount. Only the Monarch layout has been tried against a real export. The others are written from each program's published column names, so the import shows how many rows are money in and money out and lets you swap them before anything is saved.

## Tabs

| Tab | What it is |
| --- | --- |
| Start Here | Year, month and number style for the whole workbook. How it works in steps. Each year tab's row count, with red where a category still needs a home |
| My Details | Pay stub lines for two incomes, household facts, and the home loan, typed once and read by other tabs |
| Simple View | Five numbers for the month, each with a status word and one sentence |
| Financial Snapshot | Accounts and balances, paychecks (from My Details), recurring bills, and Bills at a Glance for costs that only come some months: essential and non-essential blocks, a total under every month, and a year box |
| Categories + Goals | The budget: income, essential and non-essential spending, savings (with what each goal is for), investing and debt, with monthly amounts and yearly goals |
| Annual Spending Plan | Plan, actual and difference for every line and month. ▲ went your way, ▼ needs a look. Type over a month's plan cell to change that month only |
| Income + Expense | The chosen year's transactions with merchant and notes (first 2,500 rows) |
| Savings + Investments, Debt Payoff Log | Each goal's progress, with an in-cell progress bar |
| Loan Payoff | Extra monthly, yearly or one-time payments and what they save; or work backwards from "done N years sooner" or "pay $N less interest". Three charts |
| Net Worth | Month-end balances you type in. The home and its loan come from My Details once the home's value is filled in |
| Jan ... Dec | Month in Review: tiles, charts, spending and goals summaries, and a short reflection to fill in |
| Dashboard Summary | Income, Savings, Investments, Expense, Debt and Net Worth reports |
| Insights | Sentences about categories above or below your usual month, over plan, where the year's spending went, and your split next to the 50/30/20 rule of thumb |
| Recurring Charges | Bills and subscriptions with yearly cost, last charge, and a keep-or-cancel column |
| Wishlist | Things to save for, and what to set aside each month to have them by a date |
| Tax Check | A rough federal refund-or-owe estimate from My Details, with the year's figures in editable cells |
| Money Habits | An order for spare money and ten common mistakes, tied to your numbers where possible |
| 2025, 2026 ... | One tab per year: Date, Merchant, Category, Account, Original Statement, Notes, Amount, Tags |
| Chart Data | Helper numbers for the charts |

## Design rules the tabs follow

Written with AuDHD and autistic readers in mind, and they help everyone:

- Yellow means "you type here", on every tab. Nothing else needs typing.
- The year, month and number style are chosen in one place (Start Here).
- Status is given in words and with ▲ or ▼, never by colour alone.
- Important numbers come with one plain sentence saying what they mean.
- Workings sit to the right of a page, labelled as such, and are never mixed in with what you read.

## Good to know

- A transaction only counts if its category is typed into one of the lists on Categories + Goals. Start Here shows red and names the next category to add.
- Anything in the "Not counted" list (transfers, card payments) is left out on purpose.
- Savings, investing and debt count only money going out in those categories. If your program calls a move to savings "Transfer", give it its own category (for example "Emergency fund") or it stays uncounted.
- "Show numbers as" rounds what the summary tabs show: whole dollars, exact, or nearest $10. Transactions, the Annual Spending Plan and Net Worth always stay exact, so rounded lines may not add up to a rounded total. Switching to cents needs the menu script, because a spreadsheet formula cannot change a number format.
- The Tax Check figures (brackets, standard deduction, limits) are the 2026 values as best known when this was written and were not checked against irs.gov. Check them before relying on the result. The tab is an estimate, not tax advice.
- Each year tab's Check column is filled for 6,000 rows and the formulas read 10,000 (`LAST_ROW` in the builder).
- The workbook's formulas are checked by recalculating in LibreOffice. `HomeMoney.gs` has not been run inside Google Sheets: only its import, recurring-charge and number-format logic is tested (with Node). Charts and fonts can shift a little when Google Sheets converts the file.

## Filling it from Monarch's exports in one go

Instead of pasting, a script can build the workbook already filled: one tab per year, month-end balances on Net Worth, a starting monthly plan, and first guesses for recurring bills, Bills at a Glance and Recurring Charges.

```bash
python3 sheets/fill_from_monarch.py Transactions.csv Balances.csv mapping.json "Home Money Dashboard.xlsx"
```

`mapping.json` says which list each Monarch category goes in and which group each account belongs to. It can also carry My Details, plan amounts, goals and a wishlist; the format is at the top of the script. The script stops and names any category or account the mapping misses. Keep the exports, the mapping and the filled workbook out of this repository.

## Rebuilding

```bash
python3 sheets/build_sheet.py "sheets/Home Money Dashboard (blank).xlsx" --blank
```

```bash
python3 sheets/verify_sheet.py
```

The second command recalculates the workbook with LibreOffice for several year, month and number-style choices and compares the formulas with totals, a loan schedule and a tax estimate computed separately in Python. It also runs `test_script.js` and checks that the cell addresses in `HomeMoney.gs` match the layout.
