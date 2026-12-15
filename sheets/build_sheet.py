"""Builds the Home Money Dashboard workbook (.xlsx) that opens in Google Sheets.

    python3 sheets/build_sheet.py [output.xlsx] [--blank]

Everything is driven by plain formulas over the year tabs ("2025", "2026", ...), whose columns match
Monarch's transaction export: Date, Merchant, Category, Account, Original Statement, Notes, Amount, Tags.
Only classic functions are used (SUMIFS, INDEX, INDIRECT ...) so it behaves the same in Sheets and Excel.
--blank leaves out the made-up sample rows.
"""
from __future__ import annotations

import random
import sys
from datetime import date

from openpyxl import Workbook
from openpyxl.chart import (
    AreaChart,
    BarChart,
    DoughnutChart,
    LineChart,
    PieChart,
    Reference,
)
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string as CI
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

# One calm palette. NAVY is the heading colour (a deep teal now; the name is kept from the first version).
NAVY, SUB, ZEBRA, LINE, INK, MUTED = "1F4B4F", "E1EDEB", "F6F9F8", "CFDAD8", "1E2A2E", "5B6B6E"
GOOD, GOOD_BG, BAD, BAD_BG, WARN, WARN_BG = "2E7D4F", "DCF0E3", "B23B3B", "F8E1DF", "9A6A10", "FBEFD6"
MID, PALE = "3F8A86", "9CCBC4"
INPUT = "FFF6D1"                       # every cell you type in has this background, on every tab
SLICES = ["1F4B4F", "3F8A86", "9CCBC4", "E2B04A", "D9795D", "7A6FA8", "5B6B6E", "C7DAD7", "8FB35B", "F1D08A", "2B6F8F", "B9A7D9"]
BODY = "Lexend"
MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
MON = [m[:3] for m in MONTHS]
MONEY = '"$"#,##0;-"$"#,##0;"–"'
MONEY2 = '"$"#,##0.00;-"$"#,##0.00'
MONEY0 = '"$"#,##0;-"$"#,##0'           # whole dollars, zero shown as $0
DIFF = '"▲ $"#,##0;"▼ $"#,##0;"–"'      # ▲ went your way, ▼ did not (so it does not rely on colour)
PCT, PCT1 = "0%", "0.0%"
LAST_ROW = 10000                       # how far down a year tab the formulas look
YEAR_SLOTS = 12                        # year tabs listed on Start Here
LOG_ROWS = 2500                        # rows shown on the Income + Expense tab

S, SNAP, CAT, ANN, LOG = "Start Here", "Financial Snapshot", "Categories + Goals", "Annual Spending Plan", "Income + Expense"
SAVT, DEBT, NW, DASH, DATA = "Savings + Investments", "Debt Payoff Log", "Net Worth", "Dashboard Summary", "Chart Data"
SETUP, SIMPLE, LOAN, INSIGHTS, RECUR, WISH, TAX, HABITS = ("My Details", "Simple View", "Loan Payoff", "Insights", "Recurring Charges", "Wishlist", "Tax Check",
                                                           "Money Habits")
q = lambda name: f"'{name}'"
YEAR = f"{q(S)}!$C$4"
MNAME = f"{q(S)}!$C$5"                 # the month every tab looks at
STYLE = f"{q(S)}!$C$6"                 # Whole dollars / Exact (with cents) / Nearest $10
RD = f"{q(S)}!$C$7"                    # digits for ROUND that go with the style: 0, 2 or -1
STYLES = ["Whole dollars", "Exact (with cents)", "Nearest $10"]
MNUM = f"{q(DATA)}!$N$1"
ROUND_TABS = {SNAP, SAVT, DEBT, DASH, SIMPLE, INSIGHTS, RECUR, WISH, *MON}

# My Details: the one place for pay, household and home loan facts. label -> row (income #1 in C, income #2 in D)
SD = {"name": 6, "paid": 7, "periods": 8, "gross": 9, "fed": 10, "ss": 11, "medicare": 12, "state": 13, "sdi": 14, "medical": 15, "dental": 16, "vision": 17,
      "hsa": 18, "retire": 19, "other": 20, "net": 21, "stub": 22, "check": 23,
      "status": 26, "kids": 27, "home": 31, "bal": 32, "asof": 33, "rate": 34, "end": 35, "pay_typed": 36, "pay": 37, "escrow": 38, "proptax": 39}
PAID = ["Employee (tax taken out)", "Self-employed (no tax taken out)"]


# cells on the Loan Payoff tab that other tabs and the Sheets script read
LOAN_IN = {"bal": "$C$5", "rate": "$C$6", "asof": "$C$7", "end": "$C$8", "pay": "$C$9", "monthly": "$C$12", "start": "$C$13", "yearly": "$C$14", "ymonth": "$C$15",
           "lump": "$C$16", "lump_date": "$C$17", "sooner_years": "$C$21", "less_interest": "$C$25"}
LOAN_OUT = {"bal": "$C$5", "saved": "$E$6", "sooner": "$G$6", "end1": "$I$6", "newpay": "$K$6", "end0": "$E$10", "int0": "$G$10", "int1": "$I$10", "months": "$K$10"}


def sd(key, col="C"):
    return f"{q(SETUP)}!${col}${SD[key]}"

# The lists on Categories + Goals: key, label on the Annual tab, slots, starter names (Monarch's default categories)
SECTIONS = [
    ("income", "Total Income (Net)", 10, ["Paychecks", "Business Income", "Interest", "Dividends & Capital Gains", "Other Income"]),
    ("ess", "Essential Expenses", 24, ["Mortgage", "Rent", "Gas & Electric", "Water", "Garbage", "Internet & Cable", "Phone", "Groceries", "Insurance", "Gas",
                                       "Auto Payment", "Auto Maintenance", "Parking & Tolls", "Medical", "Dentist", "Child Care", "Taxes", "Home Improvement"]),
    ("non", "Non-Essential Expenses", 36, ["Restaurants & Bars", "Coffee Shops", "Shopping", "Clothing", "Furniture & Housewares", "Electronics",
                                           "Entertainment & Recreation", "Travel & Vacation", "Personal", "Fitness", "Pets", "Gifts", "Charity", "Child Activities",
                                           "Education", "Taxi & Ride Shares", "Public Transit", "Financial Fees", "Financial & Legal Services", "Cash & ATM",
                                           "Miscellaneous", "Uncategorized", "Check"]),
    ("debt", "Debt Payoff", 10, ["Student Loans", "Loan Repayment"]),
    ("cc", "Credit Card Debt", 8, []),
    ("sav", "Cash Savings", 10, ["Emergency Fund", "Trip Fund"]),
    ("qual", "Qualified Investments", 10, ["Roth IRA"]),
    ("nonq", "Non-Qualified Investments", 10, ["Brokerage"]),
]
ORDER = [s[0] for s in SECTIONS]
LABEL = {s[0]: s[1] for s in SECTIONS}
SLOTS = {s[0]: s[2] for s in SECTIONS}
STARTERS = {s[0]: s[3] for s in SECTIONS}
SAMPLE_ONLY = {"cc": ["Visa Payoff"]}
GOALS = ("debt", "cc", "sav", "qual", "nonq")          # only money going out counts for these
SKIP = ["Transfer", "Credit Card Payment", "Balance Adjustments"]
SKIP_SLOTS = 8
# where each list sits on Categories + Goals: name column, first row
CP = {"income": ("B", 7), "qual": ("B", 21), "nonq": ("F", 21), "sav": ("J", 21), "ess": ("B", 35), "non": ("F", 35), "debt": ("J", 35), "cc": ("J", 48)}
# sample values in the order of each list's columns
SAMPLE = {"Paychecks": ("Income", 7400, 3700), "Business Income": ("Income", 4500, None),
          "Mortgage": (2400,), "Gas & Electric": (190,), "Water": (75,), "Internet & Cable": (80,), "Phone": (95,), "Groceries": (900,), "Insurance": (280,), "Gas": (240,),
          "Medical": (120,), "Home Improvement": (450,), "Restaurants & Bars": (350,), "Coffee Shops": (60,), "Shopping": (250,), "Clothing": (150,),
          "Entertainment & Recreation": (150,), "Travel & Vacation": (300,), "Personal": (120,), "Gifts": (150,), "Miscellaneous": (105,),
          "Emergency Fund": (1000, 12000, "Six months of bills"), "Trip Fund": (650, 6000, "Italy in June"), "Roth IRA": (1166, 14000), "Brokerage": (1300, 15600),
          "Student Loans": (14500, .055, 400, 134, 6400), "Loan Repayment": (18500, .049, 485, 0, 5820), "Visa Payoff": (3200, .229, 100, 200, 3200)}

thin = Side(style="thin", color=LINE)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)


def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


def put(ws, ref, value=None, *, bold=False, color=INK, bg=None, fmt=None, align=None, size=10, italic=False, border=True, wrap=False, font=BODY, valign="center",
        inp=False, exact=False):
    """inp marks a cell the person types in. On the display tabs money formulas follow the number style chosen on Start Here."""
    c = ws[ref]
    if inp:
        bg = INPUT
    if ws.title in ROUND_TABS and fmt in (MONEY, MONEY2) and not exact:
        if isinstance(value, str) and value.startswith("="):
            value = f"=IFERROR(ROUND({value[1:]},{RD}),{value[1:]})"
        if fmt == MONEY2:
            fmt = MONEY0
    if value is not None:
        c.value = value
    c.font = Font(name=font, bold=bold, color=color, size=max(size, 9), italic=italic)
    if bg:
        c.fill = fill(bg)
    if fmt:
        c.number_format = fmt
    c.alignment = Alignment(horizontal=align, vertical=valign, wrap_text=wrap)
    if border:
        c.border = BOX
    return c


def mput(ws, rng, value=None, **kw):
    """Style the top-left cell, then merge (so the border runs round the whole merged block)."""
    c = put(ws, rng.split(":")[0], value, **kw)
    ws.merge_cells(rng)
    return c


def bar(ws, rng, text, sub=False, size=None):
    """A header bar like the template's navy section titles (or the pale sub-bar)."""
    first = rng.split(":")[0]
    kw = dict(bold=True, color=NAVY if sub else "FFFFFF", bg=SUB if sub else NAVY, align="center", size=size or (10 if sub else 12))
    (mput if ":" in rng else put)(ws, rng, text, **kw)
    ws.row_dimensions[ws[first].row].height = max(ws.row_dimensions[ws[first].row].height or 0, 20 if sub else 24)


def head(ws, ref, text, align="center", size=9):
    return put(ws, ref, text, bold=True, bg=SUB, color=NAVY, align=align, wrap=True, size=size)


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def yr(col):
    """A column of the selected year's tab, e.g. '2026'!$G$2:$G$10000."""
    return f'INDIRECT("\'"&{YEAR}&"\'!${col}$2:${col}${LAST_ROW}")'


# --------------------------------------------------------------------------- layout maps
def crow(key, i):
    return CP[key][1] + i


def cname(key, i):
    return f"{q(CAT)}!${CP[key][0]}${crow(key, i)}"


def _off(key, n):
    return L(CI(CP[key][0]) + n)


def cplan(key, i):
    """Formula text for a line's monthly plan on Categories + Goals."""
    r = crow(key, i)
    if key == "income":
        return f"N({q(CAT)}!${_off(key, 2)}${r})"
    if key in ("debt", "cc"):
        return f"(N({q(CAT)}!${_off(key, 3)}${r})+N({q(CAT)}!${_off(key, 4)}${r}))"
    return f"N({q(CAT)}!${_off(key, 1)}${r})"


def cgoal(key, i):
    """Formula text for a line's goal for the year."""
    return f"N({q(CAT)}!${_off(key, 5 if key in ('debt', 'cc') else 2)}${crow(key, i)})"


def crange(key):
    c, first = CP[key]
    return f"{q(CAT)}!${c}${first}:${c}${first + SLOTS[key] - 1}"


SKIP_RANGE = f"{q(CAT)}!$Q$7:$Q${6 + SKIP_SLOTS}"


def annual_rows():
    """Rows on the Annual tab: each list's total row followed by its lines, plus the summary rows."""
    rows, r = {}, 5
    for key in ORDER:
        if key == "ess":
            rows["exp"] = r
            r += 1
        rows[key] = {"total": r, "rows": list(range(r + 1, r + 1 + SLOTS[key]))}
        r += SLOTS[key] + 1
    rows["rem"] = r
    rows["pct"] = r + 2
    return rows


AR = annual_rows()
PCOL = [2 + 3 * m for m in range(12)]       # plan column of month m on the Annual tab (B, E, H ...)
YT = 38                                      # AL: totals (plan), AM: totals (actual), AN: monthly average
YP, YA, YAVG = L(YT), L(YT + 1), L(YT + 2)


def ann(off, m, r):
    """A cell on the Annual tab: month m, off 0 plan / 1 actual / 2 difference."""
    return f"{q(ANN)}!${L(PCOL[m] + off)}${r}"


def flag(m):
    """How many transactions the selected year has in month m (0 means the month hasn't happened yet)."""
    return f"{q(ANN)}!${L(PCOL[m] + 2)}$2"


NW_GROUPS = [  # key, title, slots, asset?, sample accounts (name, purpose, start, monthly drift, noise)
    ("cash", "Cash Accounts", 8, True, [("Home Checking", "Bills & everyday spending", 7200, -60, 300), ("Ally Savings", "Emergency fund + trip fund", 9800, 1650, 150)]),
    ("qual", "Qualified Accounts", 6, True, [("Roth IRA (you)", "Retirement", 33500, 780, 500), ("Roth IRA (her)", "Retirement", 17700, 520, 400), ("401(k)", "Retirement", 70500, 1800, 1400)]),
    ("nonq", "Non-Qualified Accounts", 6, True, [("Brokerage", "Long-term", 21600, 1500, 800)]),
    # the first slot of these two groups is the home and its mortgage, fed from My Details
    ("phys", "Physical Assets", 4, True, [None, ("Car", "Your estimate", 21000, -250, 0)]),
    ("debt", "Non-Credit Card Debt", 6, False, [None, ("Car loan", .049, 18500, -420, 0), ("Student loan", .055, 14500, -470, 0)]),
    ("ccd", "Credit Card Debt", 5, False, [("Chase Visa", .229, 3200, -300, 0)]),
]


def networth_rows():
    rows, r = {"assets": 4}, 5
    for key, _t, slots, asset, _s in NW_GROUPS:
        if not asset and "liab" not in rows:
            rows["liab"] = r
            r += 1
        rows[key] = {"total": r, "rows": list(range(r + 1, r + 1 + slots))}
        r += slots + 1
    rows["net"] = r + 1
    return rows


NR = networth_rows()


def vc(m):
    """Balance column of month m on the Net Worth tab (m = -1 is December of the prior year)."""
    return "B" if m < 0 else L(3 + 2 * m)


def nw_month(r):
    """Formula text: row r of the Net Worth tab for the month chosen on the dashboard."""
    return f"INDEX({q(NW)}!$C${r}:$Z${r},1,2*{MNUM}-1)"


# --------------------------------------------------------------------------- charts
def _finish(ch, ws, anchor, title, w, h, legend="b"):
    ch.title, ch.width, ch.height = title, w, h
    if legend:
        ch.legend.position = legend
    else:
        ch.legend = None
    ws.add_chart(ch, anchor)
    return ch


def _axes(ch, fmt=None):
    ch.x_axis.delete = ch.y_axis.delete = False
    if fmt:
        ch.y_axis.number_format = fmt
    ch.y_axis.majorGridlines = None


def bars(ws, anchor, title, series, cats, w, h, colors, horizontal=False, stacked=None, fmt=None, legend="b"):
    ch = BarChart()
    ch.type = "bar" if horizontal else "col"
    for ref in series:
        ch.add_data(ref, titles_from_data=True)
    ch.set_categories(cats)
    if stacked:
        ch.grouping, ch.overlap = stacked, 100
    if horizontal:
        ch.x_axis.scaling.orientation = "maxMin"     # first line on top
    for s, c in zip(ch.series, colors):
        s.graphicalProperties.solidFill = c
        s.graphicalProperties.line.solidFill = c
    _axes(ch, fmt)
    return _finish(ch, ws, anchor, title, w, h, legend)


def donut(ws, anchor, title, data, cats, w, h, from_rows=False, pct=False, pie=False, legend="r"):
    ch = PieChart() if pie else DoughnutChart()
    if not pie:
        ch.holeSize = 55
    ch.add_data(data, from_rows=from_rows, titles_from_data=False)
    ch.set_categories(cats)
    n = max(data.max_row - data.min_row, data.max_col - data.min_col) + 1
    for i in range(n):
        pt = DataPoint(idx=i)
        pt.graphicalProperties.solidFill = SLICES[i % len(SLICES)]
        pt.graphicalProperties.line.solidFill = "FFFFFF"
        ch.series[0].dPt.append(pt)
    if pct:
        ch.dataLabels = DataLabelList()
        ch.dataLabels.showPercent = True
        ch.dataLabels.showVal = ch.dataLabels.showSerName = ch.dataLabels.showCatName = ch.dataLabels.showLeaderLines = False
    return _finish(ch, ws, anchor, title, w, h, legend)


def col_ref(ws, col, r0, r1):
    c = CI(col) if isinstance(col, str) else col
    return Reference(ws, min_col=c, max_col=c, min_row=r0, max_row=r1)


# --------------------------------------------------------------------------- Start Here
TAB_GUIDE = [
    (S, "This page. Pick the year and month, and see whether anything needs fixing."),
    (SETUP, "Type your pay, household and home loan facts once. Other tabs read them from here."),
    (SIMPLE, "Five numbers for the month, each with one plain sentence. Start here if the other tabs feel like a lot."),
    (SNAP, "What you own and owe right now, your paychecks and regular bills, and the bills that only come some months."),
    (CAT, "Your budget. Every category goes in one list, with the amount you plan for a month."),
    (ANN, "The whole year, month by month: plan, actual, and the difference. Calculated for you."),
    (LOG, "Every transaction of the chosen year in one list. Calculated for you."),
    (SAVT, "How far along each savings and investing goal is."),
    (DEBT, "How far along each debt payoff goal is."),
    (LOAN, "What happens to a loan if you pay extra, and how much extra it takes to finish sooner."),
    (NW, "Each account's balance at the end of every month. This is what net worth is worked out from."),
    ("Jan to Dec", "One page per month: totals, charts, and a short review to fill in."),
    (DASH, "Charts for the year: income, spending, savings, investing, debt and net worth."),
    (INSIGHTS, "Plain sentences about what stands out: categories higher than usual, and how your split compares with a common guideline."),
    (RECUR, "Charges that come back again and again, with what each costs in a year."),
    (WISH, "Things you want to buy, and how much to set aside each month to get them by a date."),
    (TAX, "A rough guess at whether you will get a federal refund or owe at tax time."),
    (HABITS, "A short checklist of money habits, tied to your own numbers where possible."),
    ("2026, 2025 ...", "Your transactions, one tab per year. Paste or import them here."),
    (DATA, "Workings for the charts. Nothing to type."),
]


def build_start(wb, years):
    ws = wb.active
    ws.title = S
    ws.sheet_view.showGridLines = False
    mput(ws, "B1:H1", "Home Money Dashboard", bold=True, color=NAVY, size=22, border=False)
    ws.row_dimensions[1].height = 40
    widths(ws, {"A": 2, "B": 24, "C": 22, "D": 4, "E": 14, "F": 16, "G": 18, "H": 62})
    bar(ws, "B3:C3", "What to look at")
    put(ws, "B4", "Year", bold=True)
    put(ws, "C4", max(years), bold=True, inp=True, align="center", size=12)
    put(ws, "B5", "Month", bold=True)
    put(ws, "C5", "January", bold=True, inp=True, align="center", size=12)
    put(ws, "B6", "Show numbers as", bold=True)
    put(ws, "C6", STYLES[0], bold=True, inp=True, align="center")
    put(ws, "B7", "(rounding digits, calculated)", color=MUTED, size=9)
    put(ws, "C7", f'=IF(C6="{STYLES[1]}",2,IF(C6="{STYLES[2]}",-1,0))', color=MUTED, size=9, align="center")
    mput(ws, "B8:C11", "Change a yellow cell and every tab follows. Rounding only changes what you see on the summary tabs. Your transactions, the Annual Spending Plan "
         "and Net Worth always stay exact, so rounded lines may not add up to the rounded total.", color=MUTED, wrap=True, size=9, valign="top")
    for kind, f1, cell in (("list", f"=$E$5:$E${4 + YEAR_SLOTS}", "C4"), ("list", '"' + ",".join(MONTHS) + '"', "C5"), ("list", '"' + ",".join(STYLES) + '"', "C6")):
        dv = DataValidation(type=kind, formula1=f1, allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(cell)

    bar(ws, "E3:H3", "Your year tabs")
    for c, t in zip("EFGH", ["Year tab", "Transactions", "Need a category", "What to do"]):
        head(ws, f"{c}4", t)
    for i in range(YEAR_SLOTS):
        r = 5 + i
        put(ws, f"E{r}", years[i] if i < len(years) else None, align="center", bold=True, inp=True)
        tab = f'INDIRECT("\'"&$E{r}&"\'!'
        put(ws, f"F{r}", f'=IF($E{r}="","",IFERROR(COUNTA({tab}$A$2:$A${LAST_ROW}")),"no tab with this name"))', align="center")
        put(ws, f"G{r}", f'=IF($E{r}="","",IFERROR(COUNTIF({tab}$I$2:$I${LAST_ROW}"),"?*"),""))', align="center")
        first = f'INDEX({tab}$C$2:$C${LAST_ROW}"),MATCH("add*",{tab}$I$2:$I${LAST_ROW}"),0))'
        put(ws, f"H{r}", f'=IF(OR($E{r}="",G{r}=""),"",IF(G{r}=0,"All sorted ✓",IFERROR("Not counted yet. Next one to add on Categories + Goals:  "&{first},"")))', wrap=True, size=9)
    rng = f"G5:H{4 + YEAR_SLOTS}"
    ws.conditional_formatting.add(rng, FormulaRule(formula=["N($G5)>0"], fill=fill(BAD_BG), font=Font(color=BAD, bold=True)))
    ws.conditional_formatting.add(f"F5:F{4 + YEAR_SLOTS}", FormulaRule(formula=['ISTEXT($F5)*($F5<>"")'], fill=fill(BAD_BG), font=Font(color=BAD, bold=True)))

    r = 6 + YEAR_SLOTS

    def section(title):
        nonlocal r
        r += 1
        bar(ws, f"B{r}:H{r}", title)
        r += 1

    def line(text, bold=False, h=20, bg=None):
        nonlocal r
        mput(ws, f"B{r}:H{r}", text, wrap=True, border=False, bold=bold, bg=bg)
        ws.row_dimensions[r].height = h
        r += 1

    section("What this is for")
    line("To show where your money went, whether it matched your plan, and what you own and owe. You bring the transactions. The tabs do the adding up.", h=22)
    section("The colours mean the same thing on every tab")
    put(ws, f"B{r}", "Yellow", inp=True, bold=True, align="center")
    mput(ws, f"C{r}:H{r}", "You type here. Nothing else needs typing.", border=False)
    r += 1
    put(ws, f"B{r}", "White or grey", bg=ZEBRA, bold=True, align="center")
    mput(ws, f"C{r}:H{r}", "Calculated for you. Leave these alone.", border=False)
    r += 1
    put(ws, f"B{r}", "▲ green", bg=GOOD_BG, color=GOOD, bold=True, align="center")
    mput(ws, f"C{r}:H{r}", "Went your way: spent less than planned, or earned or saved more than planned.", border=False)
    r += 1
    put(ws, f"B{r}", "▼ red", bg=BAD_BG, color=BAD, bold=True, align="center")
    mput(ws, f"C{r}:H{r}", "Needs a look: spent more than planned, earned or saved less, or something is missing.", border=False)
    r += 1
    section("First time: set it up (about 20 minutes)")
    for t in ["1.  Open My Details. Fill in the yellow cells from a pay stub and your mortgage statement. Skip anything you don't have.",
              "2.  Bring in your transactions. In Google Sheets use the menu Home Money → Import transactions. Or paste rows straight into a year tab (see the columns below).",
              "3.  Open Categories + Goals. Put every category your transactions use into one list: income, essential, non-essential, savings, investing or debt.",
              "4.  Come back to this page. If a year shows red under 'Need a category', add the named category to a list. Repeat until it says All sorted ✓.",
              "5.  On Categories + Goals, type the amount you plan for each category in a normal month.",
              "6.  Open Net Worth. Type each account's balance for the end of each month."]:
        line(t)
    section("Every month (about 10 minutes)")
    for t in ["1.  Import or paste the new transactions.",
              "2.  Type the month-end balances on Net Worth.",
              "3.  Set the Month above. Read Simple View first, then that month's tab, and answer its review questions if you like."]:
        line(t)
    section("Every new year")
    line("In Google Sheets use the menu Home Money → Add a new year. It makes the year tab, lists it above, and keeps last year's Net Worth as its own tab.")
    line("Without the menu: right-click a year tab → Duplicate, rename it to the year (just 2027), clear rows 2 down in columns A to H, and type 2027 in the yellow list above.")
    section("Where your transactions can come from")
    line("Home Money → Import transactions reads exports from Monarch, YNAB, Rocket Money, Copilot, Quicken Simplifi and Tiller, and any bank file that has a date, "
         "a description and an amount. It recognises the file from its column names.", h=34)
    line("Pasting by hand: a year tab's columns are Date, Merchant, Category, Account, Original Statement, Notes, Amount, Tags. That is Monarch's order. "
         "Money coming in is a positive amount and money going out is negative. Order doesn't matter: nothing depends on how the rows are sorted.", h=34)
    line("Your budget does not come from Monarch or any other program. Categories and planned amounts live on Categories + Goals. "
         "A transaction counts when its category name matches a name in one of those lists.", h=34)
    section("What each tab is for")
    for name, what in TAB_GUIDE:
        put(ws, f"B{r}", name, bold=True, size=9, bg=ZEBRA)
        mput(ws, f"C{r}:H{r}", what, size=9, wrap=True)
        r += 1
    section("Good to know")
    for t in ["Savings, investing and debt lists only count money going out in those categories. If your bank program calls a move to savings 'Transfer', "
              "give that move its own category (for example 'Emergency fund').",
              "Categories in the Not Counted list on Categories + Goals are ignored on purpose: moves between your own accounts and credit card payments.",
              "The Home Money menu only exists in Google Sheets, after the one-time script paste described in the README. Everything else works without it."]:
        line(t, h=30)
    return ws


# --------------------------------------------------------------------------- Categories + Goals
def listblock(ws, key, heads, fmts, sample, total_cols=()):
    col, first = CP[key]
    cols = [L(CI(col) + i) for i in range(len(heads))]
    for c, h in zip(cols, heads):
        head(ws, f"{c}{first - 1}", h)
    ws.row_dimensions[first - 1].height = 32
    names = STARTERS[key] + (SAMPLE_ONLY.get(key, []) if sample else [])
    for i in range(SLOTS[key]):
        r = first + i
        nm = names[i] if i < len(names) else None
        put(ws, f"{cols[0]}{r}", nm, bold=True, size=9, inp=True)
        vals = SAMPLE.get(nm, ()) if sample else ()
        for j, c in enumerate(cols[1:]):
            put(ws, f"{c}{r}", vals[j] if j < len(vals) else None, fmt=fmts[j], align="right" if fmts[j] else "left", size=9, inp=True)
    t = first + SLOTS[key]
    put(ws, f"{cols[0]}{t}", "Total", bold=True, bg=SUB, color=NAVY, size=9)
    for j, c in enumerate(cols[1:]):
        put(ws, f"{c}{t}", f"=SUM({c}{first}:{c}{t - 1})" if j in total_cols else None, bold=True, bg=SUB, color=NAVY, fmt=fmts[j], align="right", size=9)
    return t


def build_categories(wb, sample):
    ws = wb.create_sheet(CAT)
    ws.sheet_view.showGridLines = False
    widths(ws, {"A": 2, "B": 28, "C": 15, "D": 15, "E": 15, "F": 28, "G": 15, "H": 15, "I": 2, "J": 28, "K": 14, "L": 14, "M": 26, "N": 14, "O": 14, "P": 2, "Q": 28, "R": 30})
    mput(ws, "B2:C2", "CURRENT YEAR", bold=True, color=NAVY, align="center", size=12)
    mput(ws, "B3:C3", f"={YEAR}", bold=True, color=NAVY, align="center", size=14, bg=ZEBRA)
    mput(ws, "D2:E3", "What would you like your net worth to be at the end of this calendar year?", bold=True, italic=True, color=NAVY, align="center", wrap=True, size=9)
    mput(ws, "F2:F3", 380000 if sample else None, bold=True, color=NAVY, align="center", size=13, fmt=MONEY, inp=True)
    ws.row_dimensions[2].height = ws.row_dimensions[3].height = 24

    bar(ws, "B5:E5", "INCOME")
    listblock(ws, "income", ["Income type (net), as Monarch names it", "Purpose", "Monthly amount", "(If paycheck) net amount per paycheck"], [None, MONEY, MONEY], sample, (1,))
    bar(ws, "B19:H19", "INVESTMENTS")
    listblock(ws, "qual", ["QUALIFIED investment account (retirement)", "Monthly contribution", "Annual goal amount"], [MONEY, MONEY], sample, (0, 1))
    put(ws, "E20", None, bg=SUB)
    listblock(ws, "nonq", ["NON-QUALIFIED investment account", "Monthly contribution", "Annual goal amount"], [MONEY, MONEY], sample, (0, 1))
    bar(ws, "J19:M19", "SAVINGS")
    listblock(ws, "sav", ["Cash savings goal", "Monthly contribution", "Annual goal amount", "What it's for"], [MONEY, MONEY, None], sample, (0, 1))
    bar(ws, "B33:G33", "MONTHLY EXPENSES")
    te = listblock(ws, "ess", ["Essential expenses", "Monthly spend target"], [MONEY], sample, (0,))
    listblock(ws, "non", ["Non-essential expenses", "Monthly spend target"], [MONEY], sample, (0,))
    for r in range(34, te + 1):
        for c in "DE":
            ws[f"{c}{r}"].fill = fill(SUB)
    bar(ws, "J33:O33", "DEBT PAYOFF")
    dh = ["Current balance", "Interest rate", "Monthly minimum payment", "Additional principal payment", "Annual goal amount"]
    df = [MONEY, PCT1, MONEY, MONEY, MONEY]
    listblock(ws, "debt", ["Non-credit card debt payments"] + dh, df, sample, (0, 2, 3, 4))
    listblock(ws, "cc", ["Credit card debt"] + dh, df, sample, (0, 2, 3, 4))

    # monthly budget allocation (feeds the donut) and the zero-based check
    T = {k: CP[k][1] + SLOTS[k] for k in CP}
    bar(ws, "F5:H5", "MONTHLY BUDGET ALLOCATION")
    for c, t in zip("FGH", ["Bucket", "Monthly plan", "% of income"]):
        head(ws, f"{c}6", t)
    alloc = [("Essentials", f"=C{T['ess']}"), ("Non-Essentials", f"=G{T['non']}"), ("Savings", f"=K{T['sav']}"), ("Investments", f"=C{T['qual']}+G{T['nonq']}"),
             ("Debt Payoff", f"=M{T['debt']}+N{T['debt']}+M{T['cc']}+N{T['cc']}")]
    for i, (lab, f) in enumerate(alloc):
        r = 7 + i
        put(ws, f"F{r}", lab, bold=True, size=9)
        put(ws, f"G{r}", f, fmt=MONEY, align="right", bg=ZEBRA, size=9)
        put(ws, f"H{r}", f'=IF($D${T["income"]}=0,"",G{r}/$D${T["income"]})', fmt=PCT1, align="right", bg=ZEBRA, size=9)
    put(ws, "F12", "Income", bold=True, bg=SUB, color=NAVY, size=9)
    put(ws, "G12", f"=D{T['income']}", bold=True, bg=SUB, color=NAVY, fmt=MONEY, align="right", size=9)
    put(ws, "H12", None, bg=SUB)
    put(ws, "F13", "Left to assign", bold=True, bg=GOOD_BG, color=GOOD)
    put(ws, "G13", "=G12-SUM(G7:G11)", bold=True, bg=GOOD_BG, color=GOOD, fmt=MONEY, align="right")
    put(ws, "H13", '=IF(G13=0,"✓ all assigned",IF(G13>0,"still to assign","over-planned"))', bold=True, bg=GOOD_BG, color=GOOD, size=9)
    ws.conditional_formatting.add("F13:H13", FormulaRule(formula=["$G$13<0"], fill=fill(BAD_BG), font=Font(color=BAD, bold=True)))
    ws.conditional_formatting.add("F13:H13", FormulaRule(formula=["$G$13>0"], fill=fill(WARN_BG), font=Font(color=WARN, bold=True)))
    donut(ws, "J2", "Monthly Budget Allocation (% of Income)", col_ref(ws, "G", 7, 11), col_ref(ws, "F", 7, 11), 15.5, 8.4, pct=True)

    bar(ws, "Q5:R5", "NOT COUNTED")
    head(ws, "Q6", "Category (moves between your own accounts)")
    head(ws, "R6", "Note")
    for i in range(SKIP_SLOTS):
        put(ws, f"Q{7 + i}", SKIP[i] if i < len(SKIP) else None, bold=True, size=9, inp=True)
        put(ws, f"R{7 + i}", None, size=9, inp=True)
    return ws


# --------------------------------------------------------------------------- Annual Spending Plan
def build_annual(wb):
    ws = wb.create_sheet(ANN)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.sheet_properties.outlinePr.summaryRight = False
    mput(ws, "A1:H1", f'="Annual Spending Plan · "&{YEAR}', bold=True, color=NAVY, size=20, border=False)
    mput(ws, "I1:AK1", "Plan comes from Categories + Goals. To change one month only, type over that month's Plan cell.   ▲ went your way   ▼ needs a look",
         color=MUTED, size=9, border=False)
    ws.row_dimensions[1].height = 36
    ws.column_dimensions["A"].width = 30
    put(ws, "A2", "helper row (month start, next month, rows found)", color=MUTED, size=8, border=False)
    put(ws, "A3", None, bg=NAVY)
    put(ws, "A4", None, bg=NAVY)
    for m in range(12):
        p, a, d = L(PCOL[m]), L(PCOL[m] + 1), L(PCOL[m] + 2)
        ws[f"{p}2"] = f"=DATE({YEAR},{m + 1},1)"
        ws[f"{a}2"] = f"=DATE({YEAR},{m + 2},1)"
        ws[f"{d}2"] = f'=COUNTIFS({yr("A")},">="&{p}2,{yr("A")},"<"&{a}2)'
        for c in (p, a, d):
            ws.column_dimensions[c].width = 11.5
        bar(ws, f"{p}3:{d}3", MONTHS[m], size=10)
        for c, t in zip((p, a, d), ("Plan", "Actual", "+/−")):
            put(ws, f"{c}4", t, bold=True, bg=NAVY, color="FFFFFF", align="center", size=9)
        ws.column_dimensions.group(a, d, outline_level=1, hidden=False)
    for c, t in zip((YP, YA, YAVG), ("Totals (Plan)", "Totals (Actual)", "Monthly Average")):
        mput(ws, f"{c}3:{c}4", t, bold=True, bg=NAVY, color="FFFFFF", align="center", wrap=True, size=9)
        ws.column_dimensions[c].width = 13
    ws[f"{YAVG}2"] = "=" + "+".join(f"({L(PCOL[m] + 2)}2>0)" for m in range(12))      # months with transactions
    ws.row_dimensions[2].hidden = True

    def cells(r, off):
        return ",".join(f"{L(PCOL[m] + off)}{r}" for m in range(12))

    def year_cols(r, strong, guard=False, bg=None, fmt=MONEY):
        g, e = (f'IF($A{r}="","",', ")") if guard else ("", "")
        kw = dict(fmt=fmt, bg=bg, bold=strong, color=NAVY if strong else INK, size=9)
        put(ws, f"{YP}{r}", f"={g}SUM({cells(r, 0)}){e}", **kw)
        put(ws, f"{YA}{r}", f"={g}SUM({cells(r, 1)}){e}", **kw)
        put(ws, f"{YAVG}{r}", f'={g}IF(${YAVG}$2=0,"",{YA}{r}/${YAVG}$2){e}', **kw)

    for key in ORDER:
        info = AR[key]
        t, first, last = info["total"], info["rows"][0], info["rows"][-1]
        spend = key in ("ess", "non")
        put(ws, f"A{t}", LABEL[key], bold=True, bg=SUB, color=NAVY)
        for i, r in enumerate(info["rows"]):
            put(ws, f"A{r}", f'=IF({cname(key, i)}="","",{cname(key, i)})', size=9)
            ws.row_dimensions[r].outlineLevel = 1
        for m in range(12):
            p, a, d = L(PCOL[m]), L(PCOL[m] + 1), L(PCOL[m] + 2)
            kw = dict(bold=True, bg=SUB, color=NAVY, fmt=MONEY, size=9)
            put(ws, f"{p}{t}", f"=SUM({p}{first}:{p}{last})", **kw)
            put(ws, f"{a}{t}", f'=IF({d}$2=0,"",SUM({a}{first}:{a}{last}))', **kw)
            put(ws, f"{d}{t}", f'=IF({a}{t}="","",{p}{t}-{a}{t})' if spend else f'=IF({a}{t}="","",{a}{t}-{p}{t})', **{**kw, "fmt": DIFF})
            when = f'{yr("A")},">="&{p}$2,{yr("A")},"<"&{a}$2'
            for i, r in enumerate(info["rows"]):
                if key == "income":
                    act = f'SUMIFS({yr("G")},{yr("C")},$A{r},{when})'
                elif spend:
                    act = f'-SUMIFS({yr("G")},{yr("C")},$A{r},{when})'
                else:
                    act = f'-SUMIFS({yr("G")},{yr("C")},$A{r},{when},{yr("G")},"<0")'
                put(ws, f"{p}{r}", f'=IF($A{r}="","",{cplan(key, i)})', fmt=MONEY, size=9)
                put(ws, f"{a}{r}", f'=IF(OR($A{r}="",{d}$2=0),"",{act})', fmt=MONEY, size=9, bg=ZEBRA)
                put(ws, f"{d}{r}", f'=IF({a}{r}="","",{p}{r}-{a}{r})' if spend else f'=IF({a}{r}="","",{a}{r}-{p}{r})', fmt=DIFF, size=9)
            rng = f"{d}{t}:{d}{last}"                # green when it went your way: under on spending, over on income and goals
            ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0.5"], fill=fill(GOOD_BG), font=Font(color=GOOD)))
            ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["-0.5"], fill=fill(BAD_BG), font=Font(color=BAD)))
        year_cols(t, True, bg=SUB)
        for r in info["rows"]:
            year_cols(r, False, guard=True)

    x, e, n, rem = AR["exp"], AR["ess"]["total"], AR["non"]["total"], AR["rem"]
    inc = AR["income"]["total"]
    put(ws, f"A{x}", "Total Expenses (Essential + Non)", bold=True, bg=SUB, color=NAVY)
    mput(ws, f"A{rem}:A{rem + 1}", "Amount Remaining", bold=True, bg=NAVY, color="FFFFFF", align="center", size=12)
    for m in range(12):
        p, a, d = L(PCOL[m]), L(PCOL[m] + 1), L(PCOL[m] + 2)
        kw = dict(bold=True, bg=SUB, color=NAVY, fmt=MONEY, size=9)
        put(ws, f"{p}{x}", f"={p}{e}+{p}{n}", **kw)
        put(ws, f"{a}{x}", f'=IF({d}$2=0,"",N({a}{e})+N({a}{n}))', **kw)
        put(ws, f"{d}{x}", f'=IF({a}{x}="","",{p}{x}-{a}{x})', **{**kw, "fmt": DIFF})
        ws.conditional_formatting.add(f"{d}{x}", CellIsRule(operator="greaterThan", formula=["0.5"], fill=fill(GOOD_BG), font=Font(color=GOOD, bold=True)))
        ws.conditional_formatting.add(f"{d}{x}", CellIsRule(operator="lessThan", formula=["-0.5"], fill=fill(BAD_BG), font=Font(color=BAD, bold=True)))
        out_p = "-".join(f"{p}{AR[k]['total']}" for k in ORDER[1:])
        out_a = "-".join(f"N({a}{AR[k]['total']})" for k in ORDER[1:])
        kw = dict(bold=True, fmt=MONEY, align="center", size=11, bg=GOOD_BG, color=GOOD)
        mput(ws, f"{p}{rem}:{p}{rem + 1}", f"={p}{inc}-{out_p}", **kw)
        mput(ws, f"{a}{rem}:{a}{rem + 1}", f'=IF({d}$2=0,"",N({a}{inc})-{out_a})', **kw)
        mput(ws, f"{d}{rem}:{d}{rem + 1}", None, bg=NAVY)
        for c in (p, a):
            ws.conditional_formatting.add(f"{c}{rem}", CellIsRule(operator="lessThan", formula=["-0.5"], fill=fill(BAD_BG), font=Font(color=BAD, bold=True)))
            ws.conditional_formatting.add(f"{c}{rem}", CellIsRule(operator="greaterThan", formula=["0.5"], fill=fill(WARN_BG), font=Font(color=WARN, bold=True)))
    year_cols(x, True, bg=SUB)
    for c in (YP, YA, YAVG):
        mput(ws, f"{c}{rem}:{c}{rem + 1}", None, bg=NAVY)

    pr = AR["pct"]
    mput(ws, f"A{pr}:A{pr + 1}", "Percent of Income Summary", bold=True, bg=NAVY, color="FFFFFF", align="center", size=11)
    lines = [("Essential Expenses", ["ess"]), ("Non-Essential Expenses", ["non"]), ("Total Expenses", ["ess", "non"]), ("Savings", ["sav"]),
             ("Investments", ["qual", "nonq"]), ("Debt Payoff", ["debt", "cc"])]
    for m in range(12):
        p, a, d = L(PCOL[m]), L(PCOL[m] + 1), L(PCOL[m] + 2)
        mput(ws, f"{p}{pr}:{a}{pr}", MONTHS[m], bold=True, bg=NAVY, color="FFFFFF", align="center", size=9)
        put(ws, f"{p}{pr + 1}", "Plan", bold=True, bg=NAVY, color="FFFFFF", align="center", size=9)
        put(ws, f"{a}{pr + 1}", "Actual", bold=True, bg=NAVY, color="FFFFFF", align="center", size=9)
        for i, (lab, keys) in enumerate(lines):
            r = pr + 2 + i
            strong = lab == "Total Expenses"
            kw = dict(fmt="0.00%", size=9, bold=strong, bg=SUB if strong else None)
            put(ws, f"{p}{r}", f'=IF(N({p}{inc})=0,"",({"+".join(f"{p}{AR[k]['total']}" for k in keys)})/{p}{inc})', **kw)
            put(ws, f"{a}{r}", f'=IF(N({a}{inc})=0,"",({"+".join(f"N({a}{AR[k]['total']})" for k in keys)})/{a}{inc})', **kw)
    for i, (lab, _k) in enumerate(lines):
        put(ws, f"A{pr + 2 + i}", lab, bold=lab == "Total Expenses", bg=SUB if lab == "Total Expenses" else None, size=9)
    ws.freeze_panes = "B5"
    return ws


# --------------------------------------------------------------------------- Net Worth
def build_networth(wb, sample):
    ws = wb.create_sheet(NW)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 14
    mput(ws, "A1:Z1", "Type each account's balance on the last day of the month, in the yellow cells (debts as positive numbers). "
         "The home and its mortgage come from My Details and appear once the home's value is filled in there.", color=MUTED, border=False, size=9)
    mput(ws, "A2:Z2", f'=IF(AND({sd("bal")}<>"",{sd("home")}=""),"▼ Your home loan is on My Details but the home\'s value is not. Add the value there and both will be counted here.","")',
         color=BAD, bold=True, border=False, size=9)
    put(ws, "A3", None, bg=NAVY)
    put(ws, "B3", "December of Prior Year", bold=True, bg=NAVY, color="FFFFFF", align="center", wrap=True, size=9)
    ws.row_dimensions[3].height = 32
    for m in range(12):
        v, c = vc(m), L(4 + 2 * m)
        put(ws, f"{v}3", MONTHS[m], bold=True, bg=NAVY, color="FFFFFF", align="center", size=11)
        put(ws, f"{c}3", "change", bold=True, bg="B9C4D0", color="FFFFFF", align="center", wrap=True, size=9, italic=True)
        ws.column_dimensions[v].width = 15
        ws.column_dimensions[c].width = 7

    def row(r, label, formula, strong, bg, size=10, typed=False):
        put(ws, f"A{r}", label, bold=strong, bg=bg, color=NAVY if strong else INK, size=size, inp=typed)
        for m in range(-1, 12):
            v = vc(m)
            put(ws, f"{v}{r}", formula(v, m) if formula else None, bold=strong, bg=bg, color=NAVY if strong else INK, fmt=MONEY, size=size if strong else 9, inp=typed)
            if m >= 0:
                c, prev = L(4 + 2 * m), vc(m - 1)
                put(ws, f"{c}{r}", f'=IF(OR({v}{r}="",{prev}{r}="",N({prev}{r})=0),"",{v}{r}/{prev}{r}-1)', fmt=PCT, italic=True, size=9, bg="EEF1F5", color=MUTED, align="center")

    # a month "has happened" on this tab once any cash or investment balance is typed for it
    lo, hi = NR["cash"]["total"], NR["nonq"]["rows"][-1]
    typed_in = lambda v: f"COUNT({v}{lo}:{v}{hi})>0"
    home_r, mort_r = NR["phys"]["rows"][0], NR["debt"]["rows"][0]
    home, bal, rate, pay, asof = sd("home"), sd("bal"), sd("rate"), sd("pay"), sd("asof")

    def home_value(v, _m):
        return f'=IF(AND({home}<>"",{typed_in(v)}),{home},"")'

    def mortgage(v, m):
        k = f"(({YEAR}{'-1' if m < 0 else ''}-YEAR({asof}))*12+{12 if m < 0 else m + 1}-MONTH({asof}))"       # months from the "as of" date to this month end
        i = f"({rate}/12)"
        est = f"IF({rate}=0,{bal}-{pay}*{k},{bal}*(1+{i})^{k}-{pay}*((1+{i})^{k}-1)/{i})"
        return f'=IF(AND($A{mort_r}<>"",{typed_in(v)}),MAX(0,ROUND({est},2)),"")'

    rnd = random.Random(5)
    for side, top_key, label in ((True, "assets", "TOTAL ASSETS"), (False, "liab", "TOTAL LIABILITIES")):
        groups = [g for g in NW_GROUPS if g[3] == side]
        glo, ghi = NR[groups[0][0]]["total"], NR[groups[-1][0]]["rows"][-1]
        tot = ",".join("{v}" + str(NR[g[0]]["total"]) for g in groups)
        row(NR[top_key], label, lambda v, _m, lo=glo, hi=ghi, tot=tot: f'=IF(COUNT({v}{lo}:{v}{hi})=0,"",SUM({tot.replace("{v}", v)}))', True, PALE, 10)
        for key, title, slots, _a, accounts in groups:
            info = NR[key]
            a, b = info["rows"][0], info["rows"][-1]
            row(info["total"], title, lambda v, _m, a=a, b=b: f'=IF(COUNT({v}{a}:{v}{b})=0,"",SUM({v}{a}:{v}{b}))', True, SUB)
            for i, r in enumerate(info["rows"]):
                ws.row_dimensions[r].outlineLevel = 1
                if r == home_r:
                    row(r, f'=IF({home}="","","Home (from My Details)")', home_value, False, ZEBRA)
                    continue
                if r == mort_r:
                    row(r, f'=IF(OR({home}="",{bal}="",{asof}=""),"","Mortgage (estimated from My Details)")', mortgage, False, ZEBRA)
                    continue
                acct = accounts[i] if sample and i < len(accounts) else None
                row(r, acct[0] if acct else None, None, False, None, typed=True)
                if acct:
                    bal_ = acct[2]
                    ws[f"B{r}"] = bal_
                    for m in range(10):
                        bal_ = max(bal_ + acct[3] + (rnd.randint(-acct[4], acct[4]) if acct[4] else 0), 0)
                        ws[f"{vc(m)}{r}"] = bal_
    ta, tl, net = NR["assets"], NR["liab"], NR["net"]
    row(net, "NET WORTH", lambda v, _m: f'=IF(AND({v}{ta}="",{v}{tl}=""),"",N({v}{ta})-N({v}{tl}))', True, PALE, 10)
    ws.row_dimensions[net].height = 24
    ws.freeze_panes = "B4"
    return ws


# --------------------------------------------------------------------------- Financial Snapshot
BILLS = []                              # first row of each Recurring Bills block on the snapshot
SNAP_ROWS = {}                          # Net Worth row -> the snapshot row that shows it
GLANCE_LINES = 6
GLANCE_TOP = {"ess": 5, "non": 5 + 3 * (GLANCE_LINES + 4) + 3}


def glance_at(kind, m):
    """Bills at a Glance: first column and header row of month m (0-11) in the essential or non-essential block."""
    return "GKOS"[m % 4], GLANCE_TOP[kind] + (m // 4) * (GLANCE_LINES + 4)


def build_snapshot(wb, sample):
    ws = wb.create_sheet(SNAP)
    ws.sheet_view.showGridLines = False
    widths(ws, {"A": 2, "B": 30, "C": 26, "D": 18, "E": 34, "F": 3, "J": 2, "N": 2, "R": 2, "V": 3})
    for c in "GKOS":
        ws.column_dimensions[c].width = 20
        ws.column_dimensions[L(CI(c) + 1)].width = 11
        ws.column_dimensions[L(CI(c) + 2)].width = 11
    mput(ws, "B1:C1", "FINANCIAL SNAPSHOT AS OF:", bold=True, bg=NAVY, color="FFFFFF", align="center", size=13)
    mput(ws, "D1:E1", f'="end of "&{MNAME}&" "&{YEAR}', bold=True, bg=NAVY, color="FFFFFF", align="center", size=13)
    ws.row_dimensions[1].height = 30
    bar(ws, "B3:E3", "PHASE 1: CURRENT SITUATION")
    r = 4
    purposes = {g[0]: [a[1] if a else None for a in g[4]] for g in NW_GROUPS}

    def group(key, heads, note=None, pct=False):
        nonlocal r
        if note:
            mput(ws, f"B{r}:E{r}", note, italic=True, bold=True, color=NAVY, size=9)
            r += 1
        for c, t in zip("BCDE", heads):
            head(ws, f"{c}{r}", t)
        r += 1
        for i, nr in enumerate(NR[key]["rows"]):
            put(ws, f"B{r}", f'=IF({q(NW)}!$A{nr}="","",{q(NW)}!$A{nr})', bold=True, size=9, bg=ZEBRA)
            v = purposes[key][i] if sample and i < len(purposes[key]) else None
            if nr == NR["debt"]["rows"][0]:
                v = f'=IF($B{r}="","",{sd("rate")})'                # the mortgage's rate comes from My Details
            if nr == NR["phys"]["rows"][0]:
                v = f'=IF($B{r}="","","Your estimate")'
            auto = isinstance(v, str) and v.startswith("=")
            put(ws, f"C{r}", v, size=9, fmt=("0.000%" if auto else PCT1) if pct else None, align="center" if pct else None, inp=not auto, bg=ZEBRA if auto else None)
            put(ws, f"D{r}", f'=IF($B{r}="","",N({nw_month(nr)}))', fmt=MONEY, size=9, bg=ZEBRA)
            put(ws, f"E{r}", None, size=9, inp=True)
            SNAP_ROWS[nr] = r
            r += 1

    bar(ws, f"B{r}:E{r}", "CASH ACCOUNTS", sub=True)
    r += 1
    group("cash", ["Account", "Purpose", "Balance", "Notes"])
    bar(ws, f"B{r}:E{r}", "DEBT ACCOUNTS", sub=True)
    r += 1
    group("debt", ["Debt type", "Interest rate", "Balance owed", "Notes"], "Non-credit card debt, including mortgage", pct=True)
    group("ccd", ["Card", "Interest rate", "Balance owed", "Annual fee · rewards"], "Credit card debt (list the cards even if you pay them off every month)", pct=True)
    bar(ws, f"B{r}:E{r}", "INVESTMENT ACCOUNTS", sub=True)
    r += 1
    group("qual", ["Account", "Purpose", "Balance", "Notes"], "Qualified accounts (retirement)")
    group("nonq", ["Account", "Purpose", "Balance", "Notes"], "Non-qualified accounts")
    group("phys", ["Asset", "Purpose", "Value", "Notes"], "Physical assets")
    put(ws, f"B{r}", "NET WORTH", bold=True, bg=PALE, color=NAVY, size=11)
    put(ws, f"C{r}", "Balances come from the Net Worth tab", bg=PALE, color=NAVY, size=9, italic=True)
    put(ws, f"D{r}", f"=IFERROR(N({nw_month(NR['net'])}),0)", bold=True, bg=PALE, color=NAVY, fmt=MONEY, size=11)
    put(ws, f"E{r}", None, bg=PALE)
    net_row = r

    r += 2
    bar(ws, f"B{r}:E{r}", "PHASE 2: ASSESS YOUR CASH FLOW")
    r += 1
    mput(ws, f"B{r}:E{r}", "Pay comes from My Details. Type your regular monthly bills in the yellow cells.", color=MUTED, size=9, border=False)
    r += 1
    pay = [("Gross pay", "gross"), ("Take-home pay", "net"), ("Federal income tax", "fed"), ("Social Security", "ss"), ("Medicare", "medicare"), ("State income tax", "state"),
           ("State disability / other state", "sdi"), ("Medical", "medical"), ("Dental", "dental"), ("Vision", "vision"), ("HSA", "hsa"), ("Retirement", "retire"),
           ("Other deductions", "other")]
    bills = [("Mortgage", 2400, "1st", "Home Checking"), ("Electric", 190, "6th", "Home Checking"), ("Internet", 80, "10th", "Amex Gold"), ("Phones", 95, "17th", "Amex Gold"),
             ("Car insurance", 280, "9th", "Home Checking")]
    BILLS.clear()
    for n, col in ((1, "C"), (2, "D")):
        mput(ws, f"B{r}:C{r}", f'="INCOME #{n}"&IF({sd("name", col)}="","","  ·  "&{sd("name", col)})', bold=True, color=NAVY, bg=SUB, align="center")
        put(ws, f"D{r}", "Paychecks per year", bold=True, color=NAVY, bg=SUB, size=9, wrap=True, align="center")
        put(ws, f"E{r}", f'=IF({sd("periods", col)}="","",{sd("periods", col)})', align="center", bold=True, bg=ZEBRA)
        periods = f"$E${r}"
        ws.row_dimensions[r].height = 26
        r += 1
        for c, t in zip("BCDE", ["Paycheck", "Per paycheck", "Monthly (average)", "Yearly"]):
            head(ws, f"{c}{r}", t)
        r += 1
        for lab, key in pay:
            src = sd(key, col)
            put(ws, f"B{r}", lab, bold=True, size=9)
            put(ws, f"C{r}", f'=IF({src}="","",{src})', fmt=MONEY2, size=9, bg=ZEBRA)
            put(ws, f"D{r}", f'=IF(OR({src}="",{periods}=""),"",{src}*{periods}/12)', fmt=MONEY2, size=9, bg=ZEBRA)
            put(ws, f"E{r}", f'=IF(OR({src}="",{periods}=""),"",{src}*{periods})', fmt=MONEY2, size=9, bg=ZEBRA)
            r += 1
        mput(ws, f"B{r}:E{r}", "RECURRING BILLS", bold=True, color=NAVY, bg=SUB, align="center", size=9)
        r += 1
        for c, t in zip("BCDE", ["Expense type", "Monthly amount", "Bill due", "Paid from · notes"]):
            head(ws, f"{c}{r}", t)
        r += 1
        first = r
        for i in range(10):
            b = bills[i] if sample and n == 1 and i < len(bills) else (None,) * 4
            put(ws, f"B{r}", b[0], size=9, inp=True)
            put(ws, f"C{r}", b[1], fmt=MONEY, size=9, inp=True)
            put(ws, f"D{r}", b[2], size=9, align="center", inp=True)
            put(ws, f"E{r}", b[3], size=9, inp=True)
            r += 1
        BILLS.append(first)
        put(ws, f"B{r}", "Total", bold=True, bg=SUB, color=NAVY, size=9)
        put(ws, f"C{r}", f"=SUM(C{first}:C{r - 1})", bold=True, bg=SUB, color=NAVY, fmt=MONEY, size=9)
        mput(ws, f"D{r}:E{r}", None, bg=SUB)
        r += 2

    # bills at a glance: the things that do not come every month. Essential on top, non-essential below. Four months across, three down.
    mput(ws, "G1:U1", "Bills at a Glance is for costs that only come some months: renewals, holidays, gifts, events, travel. Write them down so nothing sneaks up on you.",
         color=MUTED, size=9, border=False)
    glance = {"ess": {1: [("Car registration", 165, "1/20")], 4: [("Tax filing", 250, "4/15")], 7: [("Car insurance (6 mo)", 840, "7/9")], 8: [("Costco membership", 65, "8/2")],
                      12: [("Car insurance (6 mo)", 840, "12/9")]},
              "non": {2: [("Anniversary dinner", 200, "2/14")], 3: [("Amazon Prime", 139, "3/3")], 5: [("Mother's Day", 120, "5/10")], 6: [("Italy trip", 4200, "6/9")],
                      9: [("Back-to-school", 150, "9/1")], 10: [("Halloween", 80, "10/31")], 11: [("Holiday travel", 600, "11/20"), ("Thanksgiving", 150, "11/26")],
                      12: [("Holiday gifts", 800, "12/10")]}}
    for kind, title in (("ess", "BILLS AT A GLANCE  ·  ESSENTIAL"), ("non", "BILLS AT A GLANCE  ·  NON-ESSENTIAL")):
        bar(ws, f"G{GLANCE_TOP[kind] - 2}:U{GLANCE_TOP[kind] - 2}", title)
        for m in range(12):
            c1, top = glance_at(kind, m)
            c2, c3 = L(CI(c1) + 1), L(CI(c1) + 2)
            bar(ws, f"{c1}{top}:{c3}{top}", MONTHS[m].upper(), sub=True, size=9)
            for c, t in zip((c1, c2, c3), ("Item / Event", "Amount", "Date due")):
                put(ws, f"{c}{top + 1}", t, bold=True, color=NAVY, size=9, align="center")
            items = glance[kind].get(m + 1, []) if sample else []
            for i in range(GLANCE_LINES):
                item = items[i] if i < len(items) else (None, None, None)
                put(ws, f"{c1}{top + 2 + i}", item[0], size=9, inp=True)
                put(ws, f"{c2}{top + 2 + i}", item[1], fmt=MONEY, size=9, inp=True)
                put(ws, f"{c3}{top + 2 + i}", item[2], size=9, align="center", inp=True)
            t = top + 2 + GLANCE_LINES
            put(ws, f"{c1}{t}", "Total", bold=True, bg=SUB, color=NAVY, size=9)
            put(ws, f"{c2}{t}", f"=SUM({c2}{top + 2}:{c2}{t - 1})", bold=True, bg=SUB, color=NAVY, fmt=MONEY, size=9)
            put(ws, f"{c3}{t}", None, bg=SUB)
            ws.conditional_formatting.add(f"{c1}{top}:{c3}{top}", FormulaRule(formula=[f"{MNUM}={m + 1}"], fill=fill(NAVY), font=Font(color="FFFFFF", bold=True)))
    # the year's totals in one box
    widths(ws, {"W": 16, "X": 13, "Y": 13, "Z": 13})
    bar(ws, "W3:Z3", "YEAR TOTALS")
    for c, t in zip("WXYZ", ("Month", "Essential", "Non-essential", "Both")):
        head(ws, f"{c}4", t)
    for m in range(12):
        r2 = 5 + m
        put(ws, f"W{r2}", MONTHS[m], bold=True, size=9, bg=ZEBRA if m % 2 else None)
        for c, kind in (("X", "ess"), ("Y", "non")):
            c1, top = glance_at(kind, m)
            put(ws, f"{c}{r2}", f"={L(CI(c1) + 1)}{top + 2 + GLANCE_LINES}", fmt=MONEY, size=9, bg=ZEBRA if m % 2 else None)
        put(ws, f"Z{r2}", f"=X{r2}+Y{r2}", fmt=MONEY, size=9, bold=True, bg=ZEBRA if m % 2 else None)
    put(ws, "W17", "Whole year", bold=True, bg=SUB, color=NAVY, size=9)
    for c in "XYZ":
        put(ws, f"{c}17", f"=SUM({c}5:{c}16)", bold=True, bg=SUB, color=NAVY, fmt=MONEY, size=9)
    put(ws, "W18", "Per month, if you set it aside evenly", size=9, color=MUTED, wrap=True)
    ws.row_dimensions[18].height = 26
    for c in "XYZ":
        put(ws, f"{c}18", f"={c}17/12", fmt=MONEY, size=9, color=MUTED)
    put(ws, "W20", "THINGS TO THINK OF", bold=True, color=NAVY, size=9, border=False)
    for i, t in enumerate(["Insurance renewals", "Car registration", "Property tax", "Birthdays", "Anniversaries", "Weddings", "Travel", "Yearly subscriptions",
                           "Life events", "Credit card fees"]):
        put(ws, f"W{21 + i}", t, color=MUTED, size=9, border=False)
    ws.freeze_panes = "A2"
    return ws, net_row


# --------------------------------------------------------------------------- Income + Expense (a view of the chosen year)
def build_log(wb):
    ws = wb.create_sheet(LOG)
    widths(ws, {"A": 2, "B": 16, "C": 22, "D": 15, "E": 1.5, "F": 24, "G": 26, "H": 15, "I": 28, "J": 30, "K": 30, "L": 4, "M": 4})
    heads = {"B": "Date", "C": "Income", "D": "Income Amount", "F": "Essential Expense", "G": "Non-Essential Expense", "H": "Expense Amount", "I": "Merchant",
             "J": "Notes", "K": "Savings · investing · debt · not counted"}
    for c, t in heads.items():
        put(ws, f"{c}1", t, bold=True, bg=NAVY, color="FFFFFF", align="center", size=11)
    put(ws, "E1", None, bg=NAVY)
    ws.row_dimensions[1].height = 28
    font, small = Font(name=BODY, size=9), Font(name=BODY, size=9, color=MUTED)
    navy = fill(NAVY)
    inc, ess, non = crange("income"), crange("ess"), crange("non")
    for r in range(2, LOG_ROWS + 2):
        n = r - 1
        f = {"B": f'=IFERROR(IF(INDEX({yr("A")},{n})="","",INDEX({yr("A")},{n})),"")',
             "L": f'=IF($B{r}="","",INDEX({yr("C")},{n}))', "M": f'=IF($B{r}="","",INDEX({yr("G")},{n}))',
             "C": f'=IF($L{r}="","",IF(COUNTIF({inc},$L{r})>0,$L{r},""))', "D": f'=IF($C{r}="","",$M{r})',
             "F": f'=IF($L{r}="","",IF(COUNTIF({ess},$L{r})>0,$L{r},""))', "G": f'=IF($L{r}="","",IF(COUNTIF({non},$L{r})>0,$L{r},""))',
             "H": f'=IF(AND($F{r}="",$G{r}=""),"",-$M{r})', "I": f'=IF($B{r}="","",INDEX({yr("B")},{n}))',
             "J": f'=IF($B{r}="","",INDEX({yr("F")},{n})&"")',
             "K": f'=IF(OR($L{r}="",$C{r}<>"",$F{r}<>"",$G{r}<>""),"",$L{r}&"  "&TEXT(-$M{r},"$#,##0.00"))'}
        for c, formula in f.items():
            cell = ws[f"{c}{r}"]
            cell.value, cell.font, cell.border = formula, (small if c in "JK" else font), BOX
        ws[f"B{r}"].number_format = "mmmm d, yyyy"
        ws[f"D{r}"].number_format = ws[f"H{r}"].number_format = MONEY2
        ws[f"E{r}"].fill = navy
    ws.column_dimensions["L"].hidden = ws.column_dimensions["M"].hidden = True
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"B1:K{LOG_ROWS + 1}"
    return ws


# --------------------------------------------------------------------------- Savings + Investments, Debt Payoff Log
PROG = {}
BAR_LEN = 20


def progress_bar(share):
    """An in-cell bar for a share between 0 and 1, built from block characters so it works without charts."""
    n = f"ROUND(MAX(0,MIN(1,{share}))*{BAR_LEN},0)"
    return f'REPT("█",{n})&REPT("░",{BAR_LEN}-{n})'


def progress_table(ws, key, r0, title, first_head, why=False):
    """One goal table: title on row r0, headings below it, a row per goal, then the total."""
    cols = [L(2 + i) for i in range(8)]
    n, g, y, rem, pg, pr, br, wy = cols
    bar(ws, f"{n}{r0}:{wy if why else br}{r0}", title)
    heads = [first_head, "Goal for the year", "Done so far this year", "Still to go", "Progress", "Left", "Progress bar"] + (["What it's for"] if why else [])
    for c, t in zip(cols, heads):
        head(ws, f"{c}{r0 + 1}", t)
    ws.row_dimensions[r0 + 1].height = 32
    first, last = r0 + 2, r0 + 1 + SLOTS[key]
    for i, ar in enumerate(AR[key]["rows"]):
        r = first + i
        put(ws, f"{n}{r}", f"={q(ANN)}!$A${ar}", bold=True, size=9)
        put(ws, f"{g}{r}", f'=IF(${n}{r}="","",{cgoal(key, i)})', fmt=MONEY, size=9, bold=True)
        put(ws, f"{y}{r}", f'=IF(${n}{r}="","",{q(ANN)}!${YA}${ar})', fmt=MONEY, size=9, bg=ZEBRA)
        put(ws, f"{rem}{r}", f'=IF(${n}{r}="","",MAX({g}{r}-{y}{r},0))', fmt=MONEY, size=9, bg=ZEBRA)
        put(ws, f"{pg}{r}", f'=IF(OR(${n}{r}="",N({g}{r})=0),"",MIN({y}{r}/{g}{r},1))', fmt=PCT, size=9, bg=ZEBRA)
        put(ws, f"{pr}{r}", f'=IF({pg}{r}="","",1-{pg}{r})', fmt=PCT, size=9, bg=ZEBRA, color=MUTED)
        put(ws, f"{br}{r}", f'=IF({pg}{r}="","",{progress_bar(f"{pg}{r}")})', size=9, color=MID)
        if why:
            src = f"{q(CAT)}!${_off(key, 3)}${crow(key, i)}"
            put(ws, f"{wy}{r}", f'=IF(OR(${n}{r}="",{src}=""),"",{src})', size=9, wrap=True)
    put(ws, f"{n}{last + 1}", "Total", bold=True, bg=SUB, color=NAVY, size=9)
    for c in (g, y, rem):
        put(ws, f"{c}{last + 1}", f"=SUM({c}{first}:{c}{last})", bold=True, bg=SUB, color=NAVY, fmt=MONEY, size=9)
    put(ws, f"{pg}{last + 1}", f'=IF(N({g}{last + 1})=0,"",MIN({y}{last + 1}/{g}{last + 1},1))', bold=True, bg=SUB, color=NAVY, fmt=PCT, size=9)
    put(ws, f"{pr}{last + 1}", None, bg=SUB)
    put(ws, f"{br}{last + 1}", f'=IF({pg}{last + 1}="","",{progress_bar(f"{pg}{last + 1}")})', bold=True, bg=SUB, color=NAVY, size=9)
    if why:
        put(ws, f"{wy}{last + 1}", None, bg=SUB)
    PROG[key] = dict(sheet=ws.title, c0=2, head=r0 + 1, first=first, last=last, total=last + 1)
    return last + 1


def build_progress(wb):
    note = "Money going out in each of these categories this year counts as a contribution. Set the goals on Categories + Goals."
    for name, tables in ((SAVT, [("sav", "SAVINGS", "Savings goal", True), ("qual", "QUALIFIED INVESTMENTS (RETIREMENT)", "Account", False),
                                 ("nonq", "NON-QUALIFIED INVESTMENTS", "Account", False)]),
                         (DEBT, [("debt", "NON-CREDIT CARD DEBT", "Debt", False), ("cc", "CREDIT CARD DEBT", "Card", False)])):
        ws = wb.create_sheet(name)
        ws.sheet_view.showGridLines = False
        widths(ws, {"A": 2, "B": 30, "C": 15, "D": 15, "E": 15, "F": 11, "G": 9, "H": 30, "I": 34})
        mput(ws, "B1:I1", note if name == SAVT else note.replace("contribution", "payment"), color=MUTED, size=9, border=False)
        r0 = 3
        for key, title, first_head, why in tables:
            r0 = progress_table(ws, key, r0, title, first_head, why) + 3
    ws = wb[DEBT]
    # pointer to the loan calculator
    widths(ws, {"K": 30, "L": 22})
    bar(ws, "K3:L3", "HOME LOAN, FROM THE LOAN PAYOFF TAB")
    for i, (lab, src, fmt) in enumerate((("Balance", LOAN_OUT["bal"], MONEY), ("Paid off without extra", LOAN_OUT["end0"], "mmm yyyy"),
                                         ("Paid off with your extra", LOAN_OUT["end1"], "mmm yyyy"), ("Interest saved", LOAN_OUT["saved"], MONEY),
                                         ("Finished sooner by", LOAN_OUT["sooner"], None))):
        put(ws, f"K{4 + i}", lab, bold=True, size=9)
        put(ws, f"L{4 + i}", f'=IF(N({q(LOAN)}!{LOAN_OUT["bal"]})=0,"",{q(LOAN)}!{src})', fmt=fmt, size=9, bg=ZEBRA, align="right")
    mput(ws, "K9:L9", "Try other extra payments on the Loan Payoff tab.", color=MUTED, size=9, border=False)


# --------------------------------------------------------------------------- Chart Data (helper tab)
def build_data(wb, sample):
    ws = wb.create_sheet(DATA)
    heads = ["Month", "Income", "Expenses", "Planned expenses", "Savings", "Investments", "Non-CC Debt", "CC Debt", "Assets", "Liabilities", "Net Worth"]
    for i, h in enumerate(heads):
        head(ws, f"{L(i + 1)}1", h)
        ws.column_dimensions[L(i + 1)].width = 14
    T = {k: AR[k]["total"] for k in ORDER}
    for m in range(12):
        r, fl = 2 + m, flag(m)
        act = lambda *keys: f'=IF({fl}=0,"",' + "+".join(f"N({ann(1, m, T[k])})" for k in keys) + ")"
        vals = [MONTHS[m], act("income"), act("ess", "non"), f"={ann(0, m, T['ess'])}+{ann(0, m, T['non'])}", act("sav"), act("qual", "nonq"), act("debt"), act("cc"),
                f"={q(NW)}!${vc(m)}${NR['assets']}", f"={q(NW)}!${vc(m)}${NR['liab']}", f"={q(NW)}!${vc(m)}${NR['net']}"]
        for i, v in enumerate(vals):
            put(ws, f"{L(i + 1)}{r}", v, fmt=MONEY if i else None, size=9)
    put(ws, "M1", "Month number chosen on the dashboard", size=9, color=MUTED, border=False)
    ws.column_dimensions["M"].width = 34
    put(ws, "N1", f"=IFERROR(MATCH({MNAME},$A$2:$A$13,0),1)", bold=True)
    put(ws, "A15", "Year in review", bold=True, border=False)
    typ = [("Total Spent", ["ess", "non"]), ("Total Saved", ["sav"]), ("Total Invested", ["qual", "nonq"]), ("Total Debt Paid", ["debt", "cc"])]
    for i, (lab, keys) in enumerate(typ):
        put(ws, f"A{16 + i}", lab, size=9)
        put(ws, f"B{16 + i}", "=" + "+".join(f"{q(ANN)}!${YA}${T[k]}" for k in keys), fmt=MONEY, size=9)
    mput(ws, "A22:K22", "This tab only feeds the charts. Nothing here needs typing.", italic=True, color=MUTED, border=False)
    return ws


# --------------------------------------------------------------------------- the twelve month tabs
STEP1 = ["Income", "Expenses", "Savings transfers", "Investments", "Debt payments", "Net worth (all accounts)"]
STEP2 = ["What were my top three spending categories this month?", "Which purchases felt worth it, and why?", "Which ones would I skip next time? What set them off?",
         "Did my spending line up with what matters to us?", "What went better than last month?", "What surprised me?"]
STEP3 = ["What will I change in next month's plan?", "Is any category's target unrealistic?", "One thing I want to do differently"]


def build_month(wb, m):
    ws = wb.create_sheet(MON[m])
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    widths(ws, {"A": 2, "B": 24, "C": 11, "D": 8, "E": 2, "F": 24, "G": 11, "H": 8, "I": 2, "T": 2, "U": 14, "AA": 3, "AB": 26, "AC": 12, "AD": 12, "AE": 3, "AF": 26, "AG": 12})
    for i in range(5):
        ws.column_dimensions[L(10 + 2 * i)].width = 18
        ws.column_dimensions[L(11 + 2 * i)].width = 10
    for c in "VWXYZ":
        ws.column_dimensions[c].width = 20
    mput(ws, "B1:Z1", f'="{MONTHS[m].upper()} "&{YEAR}&" MONTH IN REVIEW"', bold=True, bg=NAVY, color="FFFFFF", align="center", size=14)
    ws.row_dimensions[1].height = 28
    bar(ws, "B2:S2", "Monthly Snapshot")
    bar(ws, "U2:Z2", "Monthly Reflection")
    T = {k: AR[k]["total"] for k in ORDER}
    act = lambda k: f"N({ann(1, m, T[k])})"
    plan = lambda k: f"N({ann(0, m, T[k])})"

    # nine tiles
    tiles = [("Income", "=" + act("income")), ("Essentials", "=" + act("ess")), ("Non-Essentials", "=" + act("non")),
             ("Savings", "=" + act("sav")), ("Qualified Investments", "=" + act("qual")), ("Non-Qualified Investments", "=" + act("nonq")),
             ("Non-CC Debt", "=" + act("debt")), ("Credit Card Debt", "=" + act("cc")), ("Net Worth", f"={q(NW)}!${vc(m)}${NR['net']}")]
    spans = [("B", "B"), ("C", "E"), ("F", "F")]

    def tile(row, i, label, formula, fmt):
        a, b = spans[i]
        for r, v, kw in ((row, label, dict(bold=True, color=NAVY, size=8, align="center")), (row + 1, formula, dict(bold=True, size=13, align="center", fmt=fmt))):
            (mput if a != b else put)(ws, f"{a}{r}:{b}{r}" if a != b else f"{a}{r}", v, **kw)
        ws.row_dimensions[row].height, ws.row_dimensions[row + 1].height = 16, 30
    for i, (lab, f) in enumerate(tiles):
        tile(4 + 3 * (i // 3), i % 3, lab, f, MONEY2)
    for r in (3, 6, 9, 12):
        ws.row_dimensions[r].height = 12

    # helper block for the charts
    put(ws, "AB2", "Feeds the charts", italic=True, color=MUTED, size=8, border=False)
    for c, t in zip(("AB", "AC", "AD"), ("", "Planned", "Actual")):
        head(ws, f"{c}3", t)
    seven = [("Essential Expenses", "ess"), ("Non-Essential Expenses", "non"), ("Savings", "sav"), ("Qualified Investments", "qual"),
             ("Non-Qualified Investments", "nonq"), ("Non-Credit Card Debt", "debt"), ("Credit Card Debt", "cc")]
    for i, (lab, k) in enumerate(seven):
        put(ws, f"AB{4 + i}", lab, size=8)
        put(ws, f"AC{4 + i}", "=" + plan(k), fmt=MONEY, size=8)
        put(ws, f"AD{4 + i}", "=" + act(k), fmt=MONEY, size=8)
    donut(ws, "J3", f"{MONTHS[m]} Total Breakdown", col_ref(ws, "AD", 4, 10), col_ref(ws, "AB", 4, 10), 10.6, 6.6, pie=True)
    bars(ws, "N3", "Planned (LEFT) vs. Actuals (RIGHT)", [col_ref(ws, "AC", 3, 10), col_ref(ws, "AD", 3, 10)], col_ref(ws, "AB", 4, 10), 15.8, 6.6, (NAVY, PALE), legend=None)

    # spending summary
    bar(ws, "B13:H13", "Spending Summary", size=10)
    for key, c1, c2, c3, lab in (("ess", "B", "C", "D", "Essential Spending"), ("non", "F", "G", "H", "Non-Essential Spending")):
        bar(ws, f"{c1}14:{c3}14", lab, sub=True, size=9)
        for c, t in zip((c1, c2, c3), ("Expense Type", "Amount", "% of Total")):
            put(ws, f"{c}15", t, bold=True, color=NAVY, size=8, align="center", italic=True)
        rows = AR[key]["rows"]
        a, b = 16, 15 + len(rows)
        for i, r in enumerate(rows):
            rr = 16 + i
            z = ZEBRA if i % 2 else None
            put(ws, f"{c1}{rr}", f"={q(ANN)}!$A${r}", bg=z, size=8, bold=True)
            put(ws, f"{c2}{rr}", f'=IF(${c1}{rr}="","",N({ann(1, m, r)}))', fmt=MONEY2, bg=z, size=8)
            put(ws, f"{c3}{rr}", f'=IF(OR(${c1}{rr}="",{c2}${b + 1}=0),"",{c2}{rr}/{c2}${b + 1})', fmt=PCT1, bg=z, size=8, italic=True)
        put(ws, f"{c1}{b + 1}", "Total", bold=True, bg=SUB, color=NAVY, size=8)
        put(ws, f"{c2}{b + 1}", f"=SUM({c2}{a}:{c2}{b})", bold=True, bg=SUB, color=NAVY, fmt=MONEY2, size=8)
        put(ws, f"{c3}{b + 1}", f'=IF(N($B$5)=0,"",{c2}{b + 1}/$B$5)', bold=True, bg=SUB, color=NAVY, fmt=PCT1, size=8)
    end, end_non = 16 + SLOTS["ess"], 16 + SLOTS["non"]

    # financial goals summary: five small tables
    bar(ws, "J13:S13", "Financial Goals Summary", size=10)
    five = [("sav", "Saving Overview"), ("qual", "Qualified Investments"), ("nonq", "Non-Qualified Investments"), ("debt", "Debt Payoff"), ("cc", "Credit Card Debt Payoff")]
    for i, (key, lab) in enumerate(five):
        c1, c2 = L(10 + 2 * i), L(11 + 2 * i)
        bar(ws, f"{c1}14:{c2}14", lab, sub=True, size=9)
        put(ws, f"{c1}15", "Goal", bold=True, color=NAVY, size=8, align="center", italic=True)
        put(ws, f"{c2}15", "Amount", bold=True, color=NAVY, size=8, align="center", italic=True)
        for j in range(10):
            rr = 16 + j
            z = ZEBRA if j % 2 else None
            if j < SLOTS[key]:
                r = AR[key]["rows"][j]
                put(ws, f"{c1}{rr}", f"={q(ANN)}!$A${r}", bg=z, size=8, bold=True)
                put(ws, f"{c2}{rr}", f'=IF(${c1}{rr}="","",N({ann(1, m, r)}))', fmt=MONEY2, bg=z, size=8)
            else:
                put(ws, f"{c1}{rr}", None, bg=z)
                put(ws, f"{c2}{rr}", None, bg=z)
        put(ws, f"{c1}26", "Total", bold=True, bg=SUB, color=NAVY, size=8)
        put(ws, f"{c2}26", f"=SUM({c2}16:{c2}25)", bold=True, bg=SUB, color=NAVY, fmt=MONEY2, size=8)
    bars(ws, "J28", "Financial Goal Contributions", [col_ref(ws, "AD", 5, 10)], col_ref(ws, "AB", 6, 10), 26.5, 6.3, (NAVY,), horizontal=True, legend=None)
    ws["AD5"].number_format = MONEY                    # AD5 doubles as that chart's series title cell

    # three rate tiles
    rates = [("Spend Rate", "=IF(N($B$5)=0,\"\",(N($C$5)+N($F$5))/$B$5)"), ("Save Rate (incl. investments)", "=IF(N($B$5)=0,\"\",(N($B$8)+N($C$8)+N($F$8))/$B$5)"),
             ("Payoff Rate", "=IF(N($B$5)=0,\"\",(N($B$11)+N($C$11))/$B$5)")]
    for i, (lab, f) in enumerate(rates):
        tile(max(end, end_non) + 2, i, lab, f, "0.00%")

    # reflection: three breakouts, then the money review
    donut(ws, "U3", "Essential Expense Breakout", col_ref(ws, "C", 16, end - 1), col_ref(ws, "B", 16, end - 1), 6.6, 6.6, legend=None)
    donut(ws, "W3", "Non-Essential Expense Breakout", col_ref(ws, "G", 16, end_non - 1), col_ref(ws, "F", 16, end_non - 1), 7.6, 6.6, legend=None)
    donut(ws, "Y3", "Financial Goals Breakout", col_ref(ws, "AD", 6, 10), col_ref(ws, "AB", 6, 10), 7.6, 6.6)
    bar(ws, "U13:Z13", "Money Review", size=10)
    lab = dict(bold=True, color=NAVY, size=8, align="center", wrap=True, bg=SUB)
    hd = dict(bold=True, color=NAVY, size=8, italic=True)
    mput(ws, "U14:U17", "MONTHLY GOALS", **lab)
    mput(ws, "V14:X14", "Financial goals (specific, measurable, in line with the year's goals)", **hd)
    mput(ws, "Y14:Z14", "Personal goals (worth setting too)", **hd)
    for r in (15, 16, 17):
        mput(ws, f"V{r}:X{r}", None, size=9, wrap=True, inp=True)
        mput(ws, f"Y{r}:Z{r}", None, size=9, wrap=True, inp=True)
    r = 18
    put(ws, f"U{r}", "STEP 1: UPDATE", **lab)
    mput(ws, f"V{r}:X{r}", "Have you updated the following for the month?", **hd)
    mput(ws, f"Y{r}:Z{r}", "Notes", **hd)
    tick = DataValidation(type="list", formula1='"☐,☑"', allow_blank=True)
    ws.add_data_validation(tick)
    for i, t in enumerate(STEP1):
        rr = r + 1 + i
        put(ws, f"U{rr}", "☐", align="center", size=11, inp=True)
        tick.add(f"U{rr}")
        mput(ws, f"V{rr}:X{rr}", t, size=9)
    mput(ws, f"Y{r + 1}:Z{r + len(STEP1)}", None, size=9, wrap=True, valign="top", inp=True)
    r += 1 + len(STEP1)
    # every spending line this month in one list, so the top three can be picked with LARGE
    for i in range(SLOTS["ess"] + SLOTS["non"]):
        src = ("B", "C", 16 + i) if i < SLOTS["ess"] else ("F", "G", 16 + i - SLOTS["ess"])
        ws[f"AF{4 + i}"] = f"={src[0]}{src[2]}"
        ws[f"AG{4 + i}"] = f'=IF({src[1]}{src[2]}="",0,{src[1]}{src[2]})'
    h0, h1 = 4, 3 + SLOTS["ess"] + SLOTS["non"]
    put(ws, "AF3", "Every spending line (for the top three)", italic=True, color=MUTED, size=8, border=False)
    top = []
    for i in range(3):
        big = f"LARGE($AG${h0}:$AG${h1},{i + 1})"
        top.append(f'IF({big}>0,"{i + 1}. "&INDEX($AF${h0}:$AF${h1},MATCH({big},$AG${h0}:$AG${h1},0))&" "&TEXT({big},"$#,##0")&"   ","")')
    for title, sub, questions in (("STEP 2: SELF-REFLECT", "Answer the following questions", STEP2), ("STEP 3: ADJUST", "Looking ahead", STEP3)):
        put(ws, f"U{r}", title, **lab)
        mput(ws, f"V{r}:X{r}", sub, **hd)
        mput(ws, f"Y{r}:Z{r}", "Answer", **hd)
        for i, t in enumerate(questions):
            rr = r + 1 + 2 * i
            auto = questions is STEP2 and i == 0
            mput(ws, f"U{rr}:U{rr + 1}", None, bg=SUB)
            mput(ws, f"V{rr}:X{rr + 1}", t, size=9, wrap=True)
            mput(ws, f"Y{rr}:Z{rr + 1}", ("=" + "&".join(top)) if auto else None, size=9, wrap=True, bg=ZEBRA if auto else None, valign="top", inp=not auto)
        r += 1 + 2 * len(questions)
    return ws


# --------------------------------------------------------------------------- Dashboard Summary
def build_dashboard(wb, sample):
    ws = wb.create_sheet(DASH)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    data = wb[DATA]
    for c in range(1, 41):
        ws.column_dimensions[L(c)].width = 9.5
    for c in ("A", "N", "AA", "AN"):
        ws.column_dimensions[c].width = 2
    for c in ("AJ", "AM"):
        ws.column_dimensions[c].width = 13
    P = (2, 15, 28)                                    # first column of the three panels (B, O, AB)
    col = lambda p, i: L(P[p] + i)
    T = {k: AR[k]["total"] for k in ORDER}
    ytd = lambda *keys: "+".join(f"{q(ANN)}!${YA}${T[k]}" for k in keys)

    def panel(p, row, text):
        mput(ws, f"{col(p, 0)}{row}:{col(p, 11)}{row}", text, bold=True, bg=NAVY, color="FFFFFF", align="center", size=13)
        ws.row_dimensions[row].height = 26

    def stat(p, row, i0, label, formula, fmt, wl=3, wv=2):
        mput(ws, f"{col(p, i0)}{row}:{col(p, i0 + wl - 1)}{row}", label, bold=True, color=NAVY, size=9, align="center", bg=SUB)
        mput(ws, f"{col(p, i0 + wl)}{row}:{col(p, i0 + wl + wv - 1)}{row}", formula, bold=True, size=11, align="center", fmt=fmt)
        ws.row_dimensions[row].height = 24

    def dref(c, r0=1, r1=13):
        return col_ref(data, c, r0, r1)
    months = dref("A", 2)

    # ---- Income Report
    panel(0, 1, "Income Report")
    stat(0, 3, 0, "Year To Date:", "=" + ytd("income"), MONEY)
    stat(0, 3, 6, "Average per month:", f"={q(ANN)}!${YAVG}${T['income']}", MONEY)
    bar(ws, "B5:M5", "WHAT I EARNED THIS YEAR", sub=True, size=9)
    put(ws, "B6", "Month", bold=True, bg=NAVY, color="FFFFFF", size=8, align="center")
    put(ws, "M6", "Total", bold=True, bg=NAVY, color="FFFFFF", size=8, align="center")
    ws.row_dimensions[6].height = 26
    irows = AR["income"]["rows"]
    for i, r in enumerate(irows):
        c = L(3 + i)
        put(ws, f"{c}6", f"={q(ANN)}!$A${r}", bold=True, bg=NAVY, color="FFFFFF", size=7, align="center", wrap=True)
        for m in range(12):
            put(ws, f"{c}{7 + m}", f'=IF(OR({c}$6="",{flag(m)}=0),"",N({ann(1, m, r)}))', fmt=MONEY, size=8, bg=ZEBRA if m % 2 else None)
        put(ws, f"{c}19", f'=IF({c}$6="","",SUM({c}7:{c}18))', fmt=MONEY, size=8, bold=True, bg=SUB, color=NAVY)
        put(ws, f"{c}20", f'=IF(OR({c}19="",N($M$19)=0),"",{c}19/$M$19)', fmt=PCT, size=8, italic=True, align="center")
    for m in range(12):
        put(ws, f"B{7 + m}", MONTHS[m], size=8, bold=True, bg=ZEBRA if m % 2 else None)
        put(ws, f"M{7 + m}", f'=IF({flag(m)}=0,"",N({ann(1, m, T["income"])}))', fmt=MONEY, size=8, bold=True, bg=ZEBRA if m % 2 else None)
    put(ws, "B19", "Total", bold=True, bg=SUB, color=NAVY, size=8)
    put(ws, "M19", "=SUM(M7:M18)", fmt=MONEY, size=8, bold=True, bg=SUB, color=NAVY)
    put(ws, "B20", "% of total", italic=True, size=8)
    put(ws, "M20", None)
    bars(ws, "B22", "Income vs. Total Expenses", [dref("B"), dref("C")], months, 10.6, 7, (NAVY, PALE), fmt='"$"#,##0')
    donut(ws, "H22", "Income by Type (YTD)", Reference(ws, min_col=3, max_col=12, min_row=19, max_row=19), Reference(ws, min_col=3, max_col=12, min_row=6, max_row=6),
          10.6, 7, from_rows=True)

    # ---- Savings Report
    panel(1, 1, "Savings Report")
    stat(1, 3, 0, "YTD Savings Rate", f'=IF(N({ytd("income")})=0,"",({ytd("sav")})/({ytd("income")}))', PCT1)
    stat(1, 3, 6, "YTD Total Saved", "=" + ytd("sav"), MONEY)

    def progress(key, anchor, title, w=10.6, h=7.4):
        p = PROG[key]
        pws = wb[p["sheet"]]
        bars(ws, anchor, title, [col_ref(pws, p["c0"] + 4, p["head"], p["last"]), col_ref(pws, p["c0"] + 5, p["head"], p["last"])], col_ref(pws, p["c0"], p["first"], p["last"]),
             w, h, (PALE, NAVY), horizontal=True, stacked="percentStacked")

    def breakdown(key, anchor, title, w=10.6, h=7.4):
        p = PROG[key]
        pws = wb[p["sheet"]]
        donut(ws, anchor, title, col_ref(pws, p["c0"] + 2, p["first"], p["last"]), col_ref(pws, p["c0"], p["first"], p["last"]), w, h)

    progress("sav", "O5", "Savings Goal Progress")
    breakdown("sav", "U5", "Savings Breakdown (YTD)")
    combo = BarChart()
    combo.type = "col"
    for c in ("E", "F"):
        combo.add_data(dref(c), titles_from_data=True)
    combo.set_categories(months)
    combo.series[0].graphicalProperties.solidFill, combo.series[1].graphicalProperties.solidFill = PALE, "B9C4D0"
    line = LineChart()
    line.add_data(dref("B"), titles_from_data=True)
    line.series[0].graphicalProperties.line.solidFill = NAVY
    line.series[0].graphicalProperties.line.width = 22000
    combo += line
    _axes(combo, '"$"#,##0')
    _finish(combo, ws, "O21", "Income vs. Savings & Investments", 22, 7.2)

    # ---- Investments Report
    panel(2, 1, "Investments Report")
    stat(2, 3, 0, "QUALIFIED · TOTAL YTD", "=" + ytd("qual"), MONEY)
    stat(2, 3, 6, "NON-QUALIFIED · TOTAL YTD", "=" + ytd("nonq"), MONEY)
    progress("qual", "AB5", "Qualified Account Contribution Progress")
    progress("nonq", "AH5", "Non-Qualified Account Contribution Progress", 10.6)
    breakdown("qual", "AB21", "Qualified Account Contributions", 10.6, 7.2)
    breakdown("nonq", "AH21", "Non-Qualified Account Contributions", 10.6, 7.2)

    # ---- Expense Report
    panel(0, 38, "Expense Report")
    stat(0, 40, 0, "Total YTD Expenses", "=" + ytd("ess", "non"), MONEY2)
    stat(0, 40, 6, "YTD Expense Rate", f'=IF(N({ytd("income")})=0,"",({ytd("ess", "non")})/({ytd("income")}))', "0.00%")
    bars(ws, "B42", "Planned vs. Actual Expenses (Total)", [dref("D"), dref("C")], months, 10.6, 7, (NAVY, PALE), fmt='"$"#,##0')
    for key, c0, lab in (("ess", 8, "Essential"), ("non", 11, "Non-Essential")):       # top three, right of the chart
        c1, c2, c3 = L(c0), L(c0 + 1), L(c0 + 2)
        bar(ws, f"{c1}42:{c3}42", f"Top 3 {lab} Categories", sub=True, size=8)
        a, b = AR[key]["rows"][0], AR[key]["rows"][-1]
        vals, names = f"{q(ANN)}!${YA}${a}:${YA}${b}", f"{q(ANN)}!$A${a}:$A${b}"
        for i in range(3):
            r = 43 + i
            mput(ws, f"{c1}{r}:{c2}{r}", f'=IFERROR(IF(LARGE({vals},{i + 1})>0,INDEX({names},MATCH(LARGE({vals},{i + 1}),{vals},0)),""),"")', size=8, bold=True)
            put(ws, f"{c3}{r}", f'=IFERROR(IF(LARGE({vals},{i + 1})>0,LARGE({vals},{i + 1}),""),"")', fmt=MONEY, size=8)
    for key, c0, lab in (("ess", 2, "Essential Expense Summary"), ("non", 6, "Non-Essential Expense Summary")):
        c1, c2, c3, c4 = (L(c0 + i) for i in range(4))
        bar(ws, f"{c1}57:{c4}57", lab, sub=True, size=9)
        mput(ws, f"{c1}58:{c2}58", "Expense Category", bold=True, color=NAVY, size=8, align="center", italic=True)
        put(ws, f"{c3}58", "Annual YTD", bold=True, color=NAVY, size=8, align="center", italic=True)
        put(ws, f"{c4}58", "% of Total", bold=True, color=NAVY, size=8, align="center", italic=True)
        rows = AR[key]["rows"]
        last = 58 + len(rows)
        for i, r in enumerate(rows):
            rr = 59 + i
            z = ZEBRA if i % 2 else None
            mput(ws, f"{c1}{rr}:{c2}{rr}", f"={q(ANN)}!$A${r}", size=8, bold=True, bg=z)
            put(ws, f"{c3}{rr}", f'=IF(${c1}{rr}="","",{q(ANN)}!${YA}${r})', fmt=MONEY, size=8, bg=z)
            put(ws, f"{c4}{rr}", f'=IF(OR(${c1}{rr}="",N({c3}${last + 1})=0),"",{c3}{rr}/{c3}${last + 1})', fmt=PCT, size=8, bg=z, align="center")
        mput(ws, f"{c1}{last + 1}:{c2}{last + 1}", "TOTAL", bold=True, bg=SUB, color=NAVY, size=8)
        put(ws, f"{c3}{last + 1}", f"=SUM({c3}59:{c3}{last})", bold=True, bg=SUB, color=NAVY, fmt=MONEY, size=8)
        put(ws, f"{c4}{last + 1}", None, bg=SUB)
        donut(ws, "J57" if key == "ess" else "J72", f"{lab.replace(' Summary', 's')} by Type", col_ref(ws, c3, 59, last), col_ref(ws, c1, 59, last), 7.4, 7, legend=None)

    # ---- Debt Report
    panel(1, 38, "Debt Report")
    progress("debt", "O40", "Non-CC Debt Goal Progress", 10.6, 7.4)
    progress("cc", "O56", "CC Debt Goal Progress", 10.6, 7.4)
    bar(ws, "U40:Z40", "YTD Debt Payments", sub=True, size=9)
    mput(ws, "U41:X41", "Debt Type", bold=True, color=NAVY, size=8, align="center", italic=True)
    mput(ws, "Y41:Z41", "Total Paid YTD", bold=True, color=NAVY, size=8, align="center", italic=True)
    r, subs = 42, []
    for key, lab in (("debt", "Non-Credit Card Debt"), ("cc", "Credit Card Debt")):
        first = r
        for ar in AR[key]["rows"]:
            mput(ws, f"U{r}:X{r}", f"={q(ANN)}!$A${ar}", size=8, bold=True)
            mput(ws, f"Y{r}:Z{r}", f'=IF($U{r}="","",{q(ANN)}!${YA}${ar})', fmt=MONEY2, size=8)
            r += 1
        mput(ws, f"U{r}:X{r}", lab, size=8, bold=True, bg=SUB, color=NAVY)
        mput(ws, f"Y{r}:Z{r}", f"=SUM(Y{first}:Y{r - 1})", fmt=MONEY2, size=8, bold=True, bg=SUB, color=NAVY)
        subs.append(f"Y{r}")
        r += 1
    mput(ws, f"U{r}:X{r}", "GRAND TOTAL", size=8, bold=True, bg=NAVY, color="FFFFFF")
    mput(ws, f"Y{r}:Z{r}", "=" + "+".join(subs), fmt=MONEY2, size=8, bold=True, bg=NAVY, color="FFFFFF")
    area = AreaChart()
    area.grouping = "stacked"
    for c in ("H", "G"):
        area.add_data(dref(c), titles_from_data=True)
    area.set_categories(months)
    area.series[0].graphicalProperties.solidFill, area.series[1].graphicalProperties.solidFill = PALE, MID
    _axes(area, '"$"#,##0')
    _finish(area, ws, f"U{r + 2}", "Debt Payoff by Month", 10.6, 6.8)

    # ---- Net Worth Report
    panel(2, 38, "Net Worth Report")
    bar(ws, "AB40:AF40", "Year In Review (YTD)", sub=True, size=11)
    yir = [("Total Income", ytd("income"), True), ("Total Spent", ytd("ess", "non"), True), ("Essentials", ytd("ess"), False), ("Non-Essentials", ytd("non"), False),
           ("Total Saved", ytd("sav"), True), ("Total Invested", ytd("qual", "nonq"), True), ("Non-Qualified", ytd("nonq"), False), ("Qualified", ytd("qual"), False),
           ("Total Debt Paid", ytd("debt", "cc"), True), ("Non-Credit Card", ytd("debt"), False), ("Credit Card", ytd("cc"), False)]
    for i, (lab, f, strong) in enumerate(yir):
        r = 41 + i
        mput(ws, f"AB{r}:AD{r}", lab, bold=strong, italic=not strong, size=10 if strong else 9)
        mput(ws, f"AE{r}:AF{r}", "=" + f, bold=strong, italic=True, fmt=MONEY2, size=10 if strong else 9, align="center")
    mput(ws, "AH40:AM40", f'={MNAME}&"  (change the month on Start Here)"', bold=True, bg=SUB, color=NAVY, align="center", size=10)
    mput(ws, "AH41:AJ41", "Monthly Net Worth Break Out", bold=True, color=NAVY, size=9, align="center")
    mput(ws, "AK41:AM41", "Monthly Net Worth Stats", bold=True, color=NAVY, size=9, align="center")
    net = f"N({nw_month(NR['net'])})"
    prev = f"IF({MNUM}=1,N({q(NW)}!$B${NR['net']}),N(INDEX({q(NW)}!$C${NR['net']}:$Z${NR['net']},1,MAX(2*{MNUM}-3,1))))"
    dec = f"N({q(NW)}!$B${NR['net']})"
    goal = f"N({q(CAT)}!$F$2)"
    brk = [("Cash Accounts", "cash", GOOD_BG), ("Qualified Accounts", "qual", GOOD_BG), ("Non Qualified Accounts", "nonq", GOOD_BG), ("Physical Assets", "phys", GOOD_BG),
           ("Non-Credit Card Debt", "debt", BAD_BG), ("Credit Card Debt", "ccd", BAD_BG)]
    stats = [("MoM Growth %", f'=IF({prev}=0,"",{net}/{prev}-1)', "0.00%"), ("YTD Growth %", f'=IF({dec}=0,"",{net}/{dec}-1)', "0.00%"),
             ("MoM Growth $", f"={net}-{prev}", MONEY2), ("YTD Growth $", f"={net}-{dec}", MONEY2),
             ("Progress To NW Goal %", f'=IF({goal}=0,"",{net}/{goal})', "0.00%"), ("Dollars Remaining to Goal", f'=IF({goal}=0,"",MAX({goal}-{net},0))', MONEY2)]
    for i in range(6):
        r = 42 + i
        mput(ws, f"AH{r}:AI{r}", brk[i][0], bold=True, size=8)
        put(ws, f"AJ{r}", f"=N({nw_month(NR[brk[i][1]]['total'])})", fmt=MONEY, size=8, bg=brk[i][2])
        mput(ws, f"AK{r}:AL{r}", stats[i][0], bold=True, size=8)
        put(ws, f"AM{r}", stats[i][1], fmt=stats[i][2], size=8, bg=GOOD_BG)
    ws.conditional_formatting.add("AM42:AM45", CellIsRule(operator="lessThan", formula=["0"], fill=fill(BAD_BG), font=Font(color=BAD)))
    mput(ws, "AH48:AJ48", "Monthly Net Worth", bold=True, color=NAVY, size=11, align="center")
    mput(ws, "AK48:AM48", "=" + net, bold=True, fmt=MONEY2, size=11, align="center", bg=GOOD_BG)
    ws.row_dimensions[48].height = 24
    donut(ws, "AB53", "Year in Review (YTD)", col_ref(data, "B", 16, 19), col_ref(data, "A", 16, 19), 9.4, 7, pct=True, legend="b")
    donut(ws, "AH50", "Monthly Net Worth Breakout", col_ref(ws, "AJ", 42, 47), col_ref(ws, "AH", 42, 47), 11.4, 7.6, legend="b")
    nwc = BarChart()
    nwc.type = "col"
    for c in ("I", "J"):
        nwc.add_data(dref(c), titles_from_data=True)
    nwc.set_categories(months)
    nwc.series[0].graphicalProperties.solidFill, nwc.series[1].graphicalProperties.solidFill = PALE, "B9C4D0"
    ln = LineChart()
    ln.add_data(dref("K"), titles_from_data=True)
    ln.series[0].graphicalProperties.line.solidFill = NAVY
    ln.series[0].graphicalProperties.line.width = 28000
    nwc += ln
    _axes(nwc, '"$"#,##0')
    _finish(nwc, ws, "AB67", "Net Worth Progress", 22, 7.4)
    return ws


# --------------------------------------------------------------------------- year tabs
def sample_rows(year, through_month):
    """Made-up household transactions in Monarch's export layout."""
    rnd = random.Random(year)
    out = []
    spec = [  # merchant, statement text, category, account, dollars, spread, times a month, fixed day
        ("Acme Corp", "PAYROLL DEPOSIT ACME CORP", "Paychecks", "Home Checking", 3700, 0, 2, 0),
        ("Studio owner's pay", "TRANSFER FROM STUDIO CHK", "Business Income", "Home Checking", 4500, 0, 1, 1),
        ("Wells Fargo Mortgage", "MORTGAGE AUTOPAY WELLS", "Mortgage", "Home Checking", -2400, 0, 1, 1),
        ("SoCal Edison", "SO CAL EDISON BILL PAY", "Gas & Electric", "Home Checking", -185, .25, 1, 6),
        ("City Water", "CITY OF RIVERSIDE WATER", "Water", "Home Checking", -72, .2, 1, 12),
        ("Spectrum", "SPECTRUM INTERNET", "Internet & Cable", "Amex Gold", -80, 0, 1, 10),
        ("Verizon", "VERIZON WIRELESS PAYMENTS", "Phone", "Amex Gold", -95, 0, 1, 17),
        ("Trader Joe's", "TRADER JOE'S #552 RIVERSIDE CA", "Groceries", "Amex Gold", -105, .35, 4, 0),
        ("Costco", "COSTCO WHSE #0478", "Groceries", "Amex Gold", -210, .3, 2, 0),
        ("State Farm", "STATE FARM INSURANCE", "Insurance", "Home Checking", -280, 0, 1, 9),
        ("Shell", "SHELL OIL 57444121", "Gas", "Amex Gold", -58, .25, 4, 0),
        ("CVS", "CVS/PHARMACY #08821", "Medical", "Amex Gold", -34, .6, 2, 0),
        ("Home Depot", "THE HOME DEPOT #6612", "Home Improvement", "Amex Gold", -90, .7, 1, 0),
        ("Olive & Vine", "TST* OLIVE & VINE", "Restaurants & Bars", "Amex Gold", -92, .35, 2, 0),
        ("Chipotle", "CHIPOTLE 2291", "Restaurants & Bars", "Amex Gold", -31, .3, 3, 0),
        ("Blue Bottle Coffee", "SQ *BLUE BOTTLE COFFEE", "Coffee Shops", "Amex Gold", -11, .4, 5, 0),
        ("Target", "TARGET 00012345", "Shopping", "Amex Gold", -84, .5, 2, 0),
        ("Nordstrom", "NORDSTROM #0341", "Clothing", "Amex Gold", -120, .6, 1, 0),
        ("AMC Theatres", "AMC 0562 ONLINE", "Entertainment & Recreation", "Amex Gold", -42, .5, 2, 0),
        ("Sephora", "SEPHORA #1182", "Personal", "Amex Gold", -64, .4, 1, 0),
        ("Etsy", "ETSY.COM", "Gifts", "Amex Gold", -38, .6, 1, 0),
        ("Ally Savings", "TRANSFER TO ALLY SAVINGS", "Emergency Fund", "Home Checking", -1000, 0, 1, 14),
        ("Ally Trip Fund", "TRANSFER TO ALLY TRIP FUND", "Trip Fund", "Home Checking", -650, 0, 1, 14),
        ("Vanguard Roth", "VANGUARD ROTH CONTRIB", "Roth IRA", "Home Checking", -1166, 0, 1, 21),
        ("Vanguard", "VANGUARD BUY", "Brokerage", "Home Checking", -1300, 0, 1, 20),
        ("Nelnet", "NELNET STUDENT LOAN", "Student Loans", "Home Checking", -534, 0, 1, 20),
        ("Honda Financial", "HONDA FINANCIAL PMT", "Loan Repayment", "Home Checking", -485, 0, 1, 25),
        ("Chase Visa", "CHASE CARD PAYOFF", "Visa Payoff", "Home Checking", -300, 0, 1, 18),
        ("Amex", "AMEX EPAYMENT ACH PMT", "Credit Card Payment", "Home Checking", -1640, .1, 1, 22),
    ]
    for m in range(1, through_month + 1):
        for name, raw, cat, acct, dollars, spread, times, day in spec:
            for k in range(times):
                d = day or rnd.randint(1, 28)
                if name == "Acme Corp":
                    d = 1 if k == 0 else 15
                out.append((date(year, m, d), name, cat, acct, raw, "", round(dollars * (1 + rnd.uniform(-spread, spread)), 2), ""))
        if m == 6:
            out.append((date(year, 6, 9), "Delta", "Travel & Vacation", "Amex Gold", "DELTA AIR 0062341", "Italy", -1840.0, "trip"))
            out.append((date(year, 6, 18), "Airbnb", "Travel & Vacation", "Amex Gold", "AIRBNB HMXK2", "Italy", -1320.0, "trip"))
    out.append((date(year, 3, 8), "Rover", "Pet Sitting", "Amex Gold", "ROVER.COM 8881234", "not in the lists on purpose", -60.0, ""))
    out.sort(key=lambda r: r[0], reverse=True)
    return out


def build_year(wb, year, rows):
    ws = wb.create_sheet(str(year))
    heads = ["Date", "Merchant", "Category", "Account", "Original Statement", "Notes", "Amount", "Tags", "Check"]
    for i, h in enumerate(heads):
        put(ws, f"{L(i + 1)}1", h, bold=True, color="FFFFFF", bg=NAVY if i < 8 else MUTED)
    widths(ws, {"A": 12, "B": 26, "C": 26, "D": 18, "E": 36, "F": 22, "G": 12, "H": 12, "I": 24})
    known = "+".join(f"COUNTIF({rng},$C{{r}})" for rng in [crange(k) for k in ORDER] + [SKIP_RANGE])
    for r in range(2, 6002):               # the Check column is ready for 6,000 rows a year
        ws[f"I{r}"] = f'=IF($C{r}="","",IF({known.replace("{r}", str(r))}=0,"add to Categories + Goals",""))'
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            ws.cell(row=2 + i, column=1 + j, value=v)
        ws.cell(row=2 + i, column=1).number_format = "yyyy-mm-dd"
        ws.cell(row=2 + i, column=7).number_format = MONEY2
    ws.conditional_formatting.add("I2:I6001", CellIsRule(operator="notEqual", formula=['""'], fill=fill(WARN_BG), font=Font(color=WARN, bold=True)))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:I6001"
    return ws


def build(path, sample=True, data=None, after=None):
    """data: {year: rows in Monarch's column order}; after(wb): last touches before saving (plans, balances)."""
    import more_tabs as T

    if data is None:
        data = {2026: sample_rows(2026, 10) if sample else [], 2025: sample_rows(2025, 12) if sample else []}
    years = sorted(data, reverse=True)
    wb = Workbook()
    build_start(wb, years)
    if sample:
        wb[S]["C5"] = "October"
    T.build_details(wb, sample)
    build_categories(wb, sample)
    build_annual(wb)
    build_networth(wb, sample)
    build_snapshot(wb, sample)
    build_log(wb)
    build_progress(wb)
    build_data(wb, sample)
    for m in range(12):
        build_month(wb, m)
    build_dashboard(wb, sample)
    T.build_loan(wb, sample)
    T.build_simple(wb)
    T.build_insights(wb)
    T.build_recurring(wb, sample)
    T.build_wishlist(wb, sample)
    T.build_tax(wb, sample)
    T.build_habits(wb)
    for y in years:
        build_year(wb, y, data[y])
    order = ([S, SETUP, SIMPLE, SNAP, CAT, ANN, LOG, SAVT, DEBT, LOAN, NW] + MON + [DASH, INSIGHTS, RECUR, WISH, TAX, HABITS]
             + [str(y) for y in years] + [DATA])
    wb._sheets = [wb[n] for n in order]
    for name in order:
        if name in MON:
            wb[name].sheet_properties.tabColor = PALE
        elif name in (S, SETUP):
            wb[name].sheet_properties.tabColor = "E2B04A"
        elif name == DATA or name.isdigit():
            wb[name].sheet_properties.tabColor = "B9C4D0"
        elif name in (INSIGHTS, RECUR, WISH, TAX, HABITS, LOAN, SIMPLE):
            wb[name].sheet_properties.tabColor = MID
        else:
            wb[name].sheet_properties.tabColor = NAVY
        if not name.isdigit() and name not in (DATA, LOG):          # prints one page wide
            wb[name].page_setup.orientation = "landscape"
            wb[name].page_setup.fitToWidth, wb[name].page_setup.fitToHeight = 1, 0
            wb[name].sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    wb[LOAN].print_area, wb[INSIGHTS].print_area = "B1:L58", "B1:G42"      # leave the workings off the printed page
    wb.active = 0
    if after:
        after(wb)
    wb.save(path)
    return data


if __name__ == "__main__":
    from pathlib import Path

    sys.path.insert(0, str(Path(__file__).parent))
    import build_sheet  # so more_tabs and this file share one copy of the layout

    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    build_sheet.build(args[0] if args else "Home Money Dashboard.xlsx", sample="--blank" not in sys.argv)
