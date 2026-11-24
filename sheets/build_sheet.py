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
from openpyxl.chart import BarChart, DoughnutChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

NAVY, SUB, ZEBRA, LINE, INK, MUTED = "1F3B5C", "DBE7F3", "F6F8FB", "D3DCE7", "1B2533", "5A6878"
GOOD, GOOD_BG, BAD, BAD_BG, WARN, WARN_BG = "2E7D4F", "DCF0E3", "B23B3B", "F8E1DF", "9A6A10", "FBEFD6"
BODY = "Figtree"
MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
MON = [m[:3] for m in MONTHS]
MONEY = '"$"#,##0;-"$"#,##0;"–"'
MONEY2 = '"$"#,##0.00;-"$"#,##0.00'
PCT = "0%"
LAST_ROW = 10000                       # how far down a year tab the formulas look

S, CAT, ANN, REV, NW, DASH, SNAP = "Start Here", "Categories & Goals", "Annual Spending Plan", "Month in Review", "Net Worth", "Dashboard Summary", "Financial Snapshot"
q = lambda name: f"'{name}'"           # noqa: E731  sheet name as it appears in a formula
YEAR, MNAME, MNUM = f"{q(S)}!$C$4", f"{q(S)}!$C$5", f"{q(S)}!$C$6"

# Sections of the category list: key, title, hint, number of slots, starter names (Monarch's default categories)
SECTIONS = [
    ("income", "Income", "Money coming in", 8, ["Paychecks", "Business Income", "Interest", "Dividends & Capital Gains", "Other Income"]),
    ("ess", "1. Essentials", "Bills and needs", 22, ["Mortgage", "Rent", "Gas & Electric", "Water", "Garbage", "Internet & Cable", "Phone", "Groceries", "Insurance",
                                                     "Gas", "Auto Payment", "Auto Maintenance", "Parking & Tolls", "Medical", "Dentist", "Child Care", "Taxes", "Home Improvement"]),
    ("non", "2. Non-essentials", "Wants and fun", 26, ["Restaurants & Bars", "Coffee Shops", "Shopping", "Clothing", "Furniture & Housewares", "Electronics",
                                                       "Entertainment & Recreation", "Travel & Vacation", "Personal", "Fitness", "Pets", "Gifts", "Charity", "Child Activities",
                                                       "Education", "Taxi & Ride Shares", "Public Transit", "Financial Fees", "Financial & Legal Services", "Cash & ATM",
                                                       "Miscellaneous", "Uncategorized", "Check"]),
    ("goal", "3. Financial goals", "Savings, investing, debt payoff", 12, ["Emergency Fund", "Trip Fund", "Roth IRA", "Brokerage", "Student Loans", "Loan Repayment"]),
    ("skip", "Not counted", "Moves between your own accounts", 8, ["Transfer", "Credit Card Payment", "Balance Adjustments"]),
]
GOAL_TYPE = {"Emergency Fund": "Savings", "Trip Fund": "Savings", "Roth IRA": "Investing", "Brokerage": "Investing", "Student Loans": "Debt", "Loan Repayment": "Debt"}
SAMPLE_PLAN = {"Paychecks": 7400, "Business Income": 4500, "Mortgage": 2400, "Gas & Electric": 190, "Water": 75, "Internet & Cable": 80, "Phone": 95, "Groceries": 900,
               "Insurance": 280, "Gas": 240, "Medical": 120, "Home Improvement": 450, "Restaurants & Bars": 350, "Coffee Shops": 60, "Shopping": 400, "Clothing": 150,
               "Entertainment & Recreation": 150, "Travel & Vacation": 300, "Personal": 120, "Gifts": 150, "Miscellaneous": 255,
               "Emergency Fund": 1000, "Trip Fund": 650, "Roth IRA": 1166, "Brokerage": 1300, "Student Loans": 534, "Loan Repayment": 485}

thin = Side(style="thin", color=LINE)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)


def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


def put(ws, ref, value=None, *, bold=False, color=INK, bg=None, fmt=None, align=None, size=10, italic=False, border=True, wrap=False, font=BODY):
    c = ws[ref]
    if value is not None:
        c.value = value
    c.font = Font(name=font, bold=bold, color=color, size=size, italic=italic)
    if bg:
        c.fill = fill(bg)
    if fmt:
        c.number_format = fmt
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if border:
        c.border = BOX
    return c


def bar(ws, ref, text, span=None, sub=False):
    """A header bar like the template's navy section titles (or the pale sub-bar)."""
    if span:
        ws.merge_cells(span)
    put(ws, ref, text, bold=True, color=NAVY if sub else "FFFFFF", bg=SUB if sub else NAVY, align="center", size=10 if sub else 11)
    ws.row_dimensions[ws[ref].row].height = 20 if sub else 24


def title(ws, text, span):
    ws.merge_cells(span)
    put(ws, span.split(":")[0], text, bold=True, italic=True, color=NAVY, size=22, border=False, font="Playfair Display")
    ws.row_dimensions[1].height = 40
    ws.sheet_view.showGridLines = False


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def yr(col):
    """A column of the selected year's tab, e.g. '2026'!$G$2:$G$20000."""
    return f'INDIRECT("\'"&{YEAR}&"\'!${col}$2:${col}${LAST_ROW}")'


# --------------------------------------------------------------------------- layout maps
def category_rows():
    """Row of every slot on the Categories tab: {section: [rows]} plus the header/total rows."""
    rows, r = {}, 4
    for key, _t, _h, slots, _names in SECTIONS:
        head = r
        first = r + 2
        rows[key] = {"head": head, "rows": list(range(first, first + slots)), "total": first + slots}
        r = first + slots + 2
    return rows


CR = category_rows()


def annual_rows():
    """Row of every line on the Annual tab: bucket total row followed by its category rows."""
    rows, r = {}, 5
    for key, *_ in SECTIONS[:4]:
        n = len(CR[key]["rows"])
        rows[key] = {"total": r, "rows": list(range(r + 1, r + 1 + n))}
        r += n + 1
    return rows


AR = annual_rows()
PCOL = [2 + 3 * m for m in range(12)]       # plan column of month m on the Annual tab (B, E, H ...)
YT = 38                                      # AL: year plan, AM: year actual, AN: +/- vs plan to date, AO: goal type


def build_start(wb):
    ws = wb.active
    ws.title = S
    title(ws, "Home Money Dashboard", "B1:H1")
    widths(ws, {"A": 2, "B": 22, "C": 16, "D": 4, "E": 14, "F": 18, "G": 26, "H": 40})
    bar(ws, "B3", "What to look at", "B3:C3")
    put(ws, "B4", "Year", bold=True)
    put(ws, "C4", 2026, bold=True, bg=WARN_BG, align="center", size=12)
    put(ws, "B5", "Month", bold=True)
    put(ws, "C5", "October", bold=True, bg=WARN_BG, align="center", size=12)
    put(ws, "B6", "Month number", color=MUTED)
    put(ws, "C6", "=MATCH(C5,$J$4:$J$15,0)", color=MUTED, align="center")
    put(ws, "B7", "Change the two yellow cells. Every tab follows them.", color=MUTED, border=False, italic=True)
    for i, m in enumerate(MONTHS):          # month list the dropdown and MATCH use (parked off to the right)
        put(ws, f"J{4 + i}", m, color=MUTED, border=False)
    put(ws, "J3", "Months", color=MUTED, border=False, bold=True)
    ws.column_dimensions["J"].width = 12
    dv = DataValidation(type="list", formula1="=$J$4:$J$15", allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("C5")

    bar(ws, "E3", "Your year tabs", "E3:H3")
    for c, t in zip("EFGH", ["Year tab", "Transactions", "Not in Categories", ""]):
        put(ws, f"{c}4", t, bold=True, bg=SUB, color=NAVY)
    for i in range(8):
        r = 5 + i
        put(ws, f"E{r}", [2026, 2025][i] if i < 2 else None, align="center", bold=True)
        tab = f'INDIRECT("\'"&$E{r}&"\'!'
        put(ws, f"F{r}", f'=IF($E{r}="","",IFERROR(COUNTA({tab}$A$2:$A${LAST_ROW}")),"no tab with this name"))', align="center")
        put(ws, f"G{r}", f'=IF($E{r}="","",IFERROR(COUNTIF({tab}$I$2:$I${LAST_ROW}"),"?*"),""))', align="center")
        put(ws, f"H{r}", f'=IF(OR($E{r}="",G{r}=""),"",IF(G{r}=0,"All sorted ✓","Filter column I on that tab to see which, then add those names to Categories & Goals"))', color=MUTED, wrap=True)
    ws.conditional_formatting.add("G5:G12", CellIsRule(operator="greaterThan", formula=["0"], fill=fill(WARN_BG), font=Font(color=WARN, bold=True)))
    ydv = DataValidation(type="list", formula1="=$E$5:$E$12", allow_blank=False)
    ws.add_data_validation(ydv)
    ydv.add("C4")

    bar(ws, "B15", "How to use it", "B15:H15")
    steps = [
        "1.  In Monarch: Transactions → the download arrow → Download CSV. Open the file.",
        "2.  Copy that year's rows (not the header) and paste them into cell A2 of the matching year tab (2025, 2026 ...). The columns already match Monarch's file.",
        "3.  For a new year: right-click a year tab → Duplicate, rename it to the year (just 2027), clear rows 2 down in columns A–H, and type 2027 in the Year tab list above.",
        "4.  On Categories & Goals, make sure every category you use in Monarch appears in one of the lists, and type a monthly plan next to it.",
        "5.  If the 'Not in Categories' count above is more than 0, some transactions use a category that isn't in the lists yet, so they aren't being counted.",
        "6.  Net Worth and the bills on Financial Snapshot are typed in by hand; Monarch's transaction file doesn't carry balances.",
        "Only type in cells with a white background on the tabs. Everything shaded is a formula.",
    ]
    for i, t in enumerate(steps):
        ws.merge_cells(f"B{16 + i}:H{16 + i}")
        put(ws, f"B{16 + i}", t, wrap=True, border=False, bold=(i == len(steps) - 1))
        ws.row_dimensions[16 + i].height = 30
    return ws


def build_categories(wb):
    ws = wb.create_sheet(CAT)
    title(ws, "Categories & Goals", "A1:I1")
    widths(ws, {"A": 30, "B": 16, "C": 14, "D": 14, "E": 3, "F": 28, "G": 16, "H": 16, "I": 16, "J": 26})
    ws.merge_cells("A2:I2")
    put(ws, "A2", "Type each category exactly as Monarch names it. Put it in the list where it belongs and give it a monthly plan. White cells are yours to edit.", color=MUTED, border=False, italic=True)
    types = DataValidation(type="list", formula1='"Savings,Investing,Debt"', allow_blank=True)
    ws.add_data_validation(types)
    for key, name, hint, _slots, names in SECTIONS:
        info = CR[key]
        h = info["head"]
        bar(ws, f"A{h}", name.upper(), f"A{h}:D{h}")
        heads = ["Category", "Monthly plan", "Type" if key == "goal" else "", f"=\"Actual in \"&{MNAME}"]
        for c, t in zip("ABCD", heads):
            put(ws, f"{c}{h + 1}", t if key != "skip" or c == "A" else (hint if c == "B" else ""), bold=True, bg=SUB, color=NAVY, align="left" if c == "A" else "right")
        if key == "skip":
            ws[f"B{h + 1}"].alignment = Alignment(horizontal="left")
        for i, r in enumerate(info["rows"]):
            nm = names[i] if i < len(names) else None
            put(ws, f"A{r}", nm)
            if key != "skip":
                put(ws, f"B{r}", SAMPLE_PLAN.get(nm) if nm else None, fmt=MONEY, align="right")
                put(ws, f"C{r}", GOAL_TYPE.get(nm) if key == "goal" else None, align="center", color=MUTED)
                if key == "goal":
                    types.add(f"C{r}")
                ar = AR[key]["rows"][i]
                put(ws, f"D{r}", f"=IF($A{r}=\"\",\"\",INDEX({q(ANN)}!$B{ar}:$AK{ar},1,3*{MNUM}-1))", fmt=MONEY, align="right", bg=ZEBRA, color=MUTED)
            else:
                for c in "BCD":
                    put(ws, f"{c}{r}", None, bg=ZEBRA)
        t = info["total"]
        if key != "skip":
            a, b = info["rows"][0], info["rows"][-1]
            put(ws, f"A{t}", "Total", bold=True, bg=SUB, color=NAVY)
            put(ws, f"B{t}", f"=SUM(B{a}:B{b})", bold=True, bg=SUB, color=NAVY, fmt=MONEY, align="right")
            put(ws, f"C{t}", None, bg=SUB)
            put(ws, f"D{t}", f"=SUM(D{a}:D{b})", bold=True, bg=SUB, color=NAVY, fmt=MONEY, align="right")

    # right-hand side: where every dollar goes + goals
    bar(ws, "F4", "WHERE EVERY DOLLAR GOES", "F4:I4")
    for c, t in zip("FGH", ["Bucket", "Monthly plan", "% of income"]):
        put(ws, f"{c}5", t, bold=True, bg=SUB, color=NAVY, align="left" if c == "F" else "right")
    put(ws, "I5", None, bg=SUB)
    inc = f"$B${CR['income']['total']}"
    for i, (key, name) in enumerate([("income", "Income"), ("ess", "Essentials"), ("non", "Non-essentials"), ("goal", "Financial goals")]):
        r = 6 + i
        put(ws, f"F{r}", name, bold=(key == "income"))
        put(ws, f"G{r}", f"=B{CR[key]['total']}", fmt=MONEY, align="right", bg=ZEBRA)
        put(ws, f"H{r}", f"=IF({inc}=0,\"\",G{r}/{inc})", fmt=PCT, align="right", bg=ZEBRA)
        put(ws, f"I{r}", f'=IF(H{r}="","",REPT("█",ROUND(MIN(H{r},1)*12,0)))', color="3D78B0", bg=ZEBRA)
    put(ws, "F10", "Left to assign", bold=True, bg=GOOD_BG, color=GOOD, size=11)
    put(ws, "G10", "=G6-G7-G8-G9", bold=True, bg=GOOD_BG, color=GOOD, fmt=MONEY, align="right", size=11)
    ws.merge_cells("H10:I10")
    put(ws, "H10", '=IF(G10=0,"✓ Every dollar has a job",IF(G10>0,"still to give a job","more planned than comes in"))', bold=True, bg=GOOD_BG, color=GOOD)
    put(ws, "I10", None, bg=GOOD_BG)
    ws.conditional_formatting.add("F10:I10", FormulaRule(formula=["$G$10<0"], fill=fill(BAD_BG), font=Font(color=BAD, bold=True)))
    ws.conditional_formatting.add("F10:I10", FormulaRule(formula=["$G$10>0"], fill=fill(WARN_BG), font=Font(color=WARN, bold=True)))

    bar(ws, "F13", "=\"SAVINGS, INVESTING & DEBT GOALS FOR \"&" + YEAR, "F13:J13")
    for c, t in zip("FGHIJ", ["Goal (a category from list 3)", "Goal for the year", "So far", "Remaining", "Progress"]):
        put(ws, f"{c}14", t, bold=True, bg=SUB, color=NAVY, align="left" if c in "FJ" else "right")
    sample_goals = [("Emergency Fund", 12000), ("Trip Fund", 6000), ("Roth IRA", 14000), ("Brokerage", 15600), ("Student Loans", 6400)]
    g0, g1 = AR["goal"]["rows"][0], AR["goal"]["rows"][-1]
    for i in range(8):
        r = 15 + i
        put(ws, f"F{r}", sample_goals[i][0] if i < len(sample_goals) else None)
        put(ws, f"G{r}", sample_goals[i][1] if i < len(sample_goals) else None, fmt=MONEY, align="right")
        put(ws, f"H{r}", f'=IF($F{r}="","",SUMIF({q(ANN)}!$A${g0}:$A${g1},$F{r},{q(ANN)}!${L(YT + 1)}${g0}:${L(YT + 1)}${g1}))', fmt=MONEY, align="right", bg=ZEBRA)
        put(ws, f"I{r}", f'=IF(OR($F{r}="",G{r}=""),"",MAX(G{r}-H{r},0))', fmt=MONEY, align="right", bg=ZEBRA)
        put(ws, f"J{r}", f'=IF(OR($F{r}="",G{r}="",G{r}=0),"",REPT("█",ROUND(MIN(H{r}/G{r},1)*15,0))&" "&TEXT(H{r}/G{r},"0%"))', color=GOOD, bg=ZEBRA)
    ws.freeze_panes = "A4"
    return ws


def build_annual(wb):
    ws = wb.create_sheet(ANN)
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:H1")
    put(ws, "A1", f'="Annual Spending Plan · "&{YEAR}', bold=True, italic=True, color=NAVY, size=22, border=False, font="Playfair Display")
    ws.row_dimensions[1].height = 40
    ws.column_dimensions["A"].width = 30
    put(ws, "A2", "helper row (month start, next month, rows found)", color=MUTED, size=8, border=False)
    put(ws, "A3", "Category", bold=True, color="FFFFFF", bg=NAVY)
    put(ws, "A4", None, bg=NAVY)
    for m in range(12):
        p, a, d = L(PCOL[m]), L(PCOL[m] + 1), L(PCOL[m] + 2)
        ws[f"{p}2"] = f"=DATE({YEAR},{m + 1},1)"
        ws[f"{a}2"] = f"=DATE({YEAR},{m + 2},1)"
        ws[f"{d}2"] = f'=COUNTIFS({yr("A")},">="&{p}2,{yr("A")},"<"&{a}2)'
        for c in (p, a, d):
            ws[f"{c}2"].font = Font(size=8, color=MUTED)
            ws.column_dimensions[c].width = 11
        ws[f"{p}2"].number_format = ws[f"{a}2"].number_format = "m/d/yy"
        bar(ws, f"{p}3", MON[m], f"{p}3:{d}3")
        for c, t in zip((p, a, d), ("Plan", "Actual", "+/−")):
            put(ws, f"{c}4", t, bold=True, bg=SUB, color=NAVY, align="right")
    yp, ya, yd, ytype = L(YT), L(YT + 1), L(YT + 2), L(YT + 3)
    bar(ws, f"{yp}3", "YEAR", f"{yp}3:{yd}3")
    for c, t in zip((yp, ya, yd), ("Plan", "Actual", "vs plan to date")):
        put(ws, f"{c}4", t, bold=True, bg=SUB, color=NAVY, align="right")
        ws.column_dimensions[c].width = 14
    ws.column_dimensions[ytype].hidden = True
    ws.row_dimensions[2].hidden = True

    def month_cells(r, offset):
        return ",".join(f"{L(PCOL[m] + offset)}{r}" for m in range(12))

    for key, name, *_ in SECTIONS[:4]:
        info, cat = AR[key], CR[key]
        t, first, last = info["total"], info["rows"][0], info["rows"][-1]
        sign = "" if key == "income" else "-"
        label = {"income": "Total income", "ess": "Essentials", "non": "Non-essentials", "goal": "Financial goals"}[key]
        put(ws, f"A{t}", label, bold=True, bg=SUB, color=NAVY)
        for i, r in enumerate(info["rows"]):
            cr = cat["rows"][i]
            put(ws, f"A{r}", f"=IF({q(CAT)}!$A{cr}=\"\",\"\",{q(CAT)}!$A{cr})", bg=ZEBRA if i % 2 else None)
            ws[f"{ytype}{r}"] = f"=IF({q(CAT)}!$C{cr}=\"\",\"\",{q(CAT)}!$C{cr})" if key == "goal" else None
        for m in range(12):
            p, a, d = L(PCOL[m]), L(PCOL[m] + 1), L(PCOL[m] + 2)
            put(ws, f"{p}{t}", f"=SUM({p}{first}:{p}{last})", bold=True, bg=SUB, color=NAVY, fmt=MONEY)
            put(ws, f"{a}{t}", f'=IF({d}$2=0,"",SUM({a}{first}:{a}{last}))', bold=True, bg=SUB, color=NAVY, fmt=MONEY)
            put(ws, f"{d}{t}", f'=IF({a}{t}="","",{a}{t}-{p}{t})', bold=True, bg=SUB, color=NAVY, fmt=MONEY)
            for i, r in enumerate(info["rows"]):
                z = ZEBRA if i % 2 else None
                put(ws, f"{p}{r}", f'=IF($A{r}="","",N({q(CAT)}!$B{cat["rows"][i]}))', fmt=MONEY, bg=z)
                put(ws, f"{a}{r}", f'=IF(OR($A{r}="",{d}$2=0),"",{sign}SUMIFS({yr("G")},{yr("C")},$A{r},{yr("A")},">="&{p}$2,{yr("A")},"<"&{a}$2))', fmt=MONEY, bg=z)
                put(ws, f"{d}{r}", f'=IF({a}{r}="","",{a}{r}-{p}{r})', fmt=MONEY, bg=z)
        to_date = lambda r: "+".join(f"({L(PCOL[m] + 2)}$2>0)*N({L(PCOL[m])}{r})" for m in range(12))  # noqa: E731
        for i, r in enumerate([t] + info["rows"]):
            top = r == t
            z = SUB if top else (ZEBRA if i % 2 == 0 else None)
            guard = "" if top else f'IF($A{r}="","",'
            close = "" if top else ")"
            put(ws, f"{yp}{r}", f"={guard}SUM({month_cells(r, 0)}){close}", fmt=MONEY, bg=z, bold=top, color=NAVY if top else INK)
            put(ws, f"{ya}{r}", f"={guard}SUM({month_cells(r, 1)}){close}", fmt=MONEY, bg=z, bold=top, color=NAVY if top else INK)
            put(ws, f"{yd}{r}", f"={guard}{ya}{r}-({to_date(r)}){close}", fmt=MONEY, bg=z, bold=top, color=NAVY if top else INK)
        # colour the differences: for income and goals more is good, for spending less is good
        good_when_positive = key in ("income", "goal")
        for m in list(range(12)) + [12]:
            d = L(PCOL[m] + 2) if m < 12 else yd
            rng = f"{d}{t}:{d}{last}"
            pos, neg = (GOOD, GOOD_BG), (BAD, BAD_BG)
            hi, lo = (pos, neg) if good_when_positive else (neg, pos)
            ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0.5"], fill=fill(hi[1]), font=Font(color=hi[0])))
            ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["-0.5"], fill=fill(lo[1]), font=Font(color=lo[0])))
    ws.freeze_panes = "B5"
    return ws


def from_annual(r, which):
    """Formula text: the selected month's plan (which=2) or actual (which=1) from row r of the Annual tab."""
    return f"INDEX({q(ANN)}!$B{r}:$AK{r},1,3*{MNUM}-{which})"


def build_review(wb):
    ws = wb.create_sheet(REV)
    ws.sheet_view.showGridLines = False
    widths(ws, {"A": 26, "B": 14, "C": 14, "D": 14, "E": 3, "F": 26, "G": 14, "H": 14, "I": 14, "J": 3, "K": 26, "L": 14, "M": 12})
    ws.merge_cells("A1:I1")
    put(ws, "A1", f'={MNAME}&" "&{YEAR}&" in Review"', bold=True, italic=True, color=NAVY, size=22, border=False, font="Playfair Display")
    ws.row_dimensions[1].height = 40
    T = {k: AR[k]["total"] for k in AR}
    act = lambda k: f"N({from_annual(T[k], 1)})"       # noqa: E731
    plan = lambda k: f"N({from_annual(T[k], 2)})"      # noqa: E731
    bar(ws, "A3", "MONTHLY SNAPSHOT", "A3:D3")
    # helper block (K:M): every goal line this month with its type
    bar(ws, "K3", "FINANCIAL GOALS CONTRIBUTIONS", "K3:M3")
    for c, t in zip("KLM", ["Goal", "This month", "Type"]):
        put(ws, f"{c}4", t, bold=True, bg=SUB, color=NAVY, align="left" if c == "K" else "right")
    grows = AR["goal"]["rows"]
    for i, r in enumerate(grows):
        rr = 5 + i
        put(ws, f"K{rr}", f"={q(ANN)}!$A{r}", bg=ZEBRA if i % 2 else None)
        put(ws, f"L{rr}", f'=IF($K{rr}="","",N({from_annual(r, 1)}))', fmt=MONEY, bg=ZEBRA if i % 2 else None)
        put(ws, f"M{rr}", f'=IF({q(ANN)}!${L(YT + 3)}{r}="","",{q(ANN)}!${L(YT + 3)}{r})', color=MUTED, align="right", bg=ZEBRA if i % 2 else None)
    gl0, gl1 = 5, 4 + len(grows)
    put(ws, f"K{gl1 + 1}", "Total", bold=True, bg=SUB, color=NAVY)
    put(ws, f"L{gl1 + 1}", f"=SUM(L{gl0}:L{gl1})", bold=True, bg=SUB, color=NAVY, fmt=MONEY)
    put(ws, f"M{gl1 + 1}", None, bg=SUB)
    by = lambda t: f'SUMIF($M${gl0}:$M${gl1},"{t}",$L${gl0}:$L${gl1})'  # noqa: E731

    kp = [("Income", "=" + act("income"), MONEY), ("Essentials", "=" + act("ess"), MONEY), ("Non-essentials", "=" + act("non"), MONEY),
          ("Savings", "=" + by("Savings"), MONEY), ("Investments", "=" + by("Investing"), MONEY), ("Debt paid", "=" + by("Debt"), MONEY),
          ("Spend rate", '=IF(B4=0,"",(B5+B6)/B4)', PCT), ("Save + invest rate", '=IF(B4=0,"",(B7+B8)/B4)', PCT),
          ("Left over", f"=B4-B5-B6-{act('goal')}", MONEY)]
    for i, (lab, f, fmt) in enumerate(kp):
        r = 4 + i
        put(ws, f"A{r}", lab, bold=True)
        ws.merge_cells(f"B{r}:D{r}")
        put(ws, f"B{r}", f, bold=True, size=12, fmt=fmt, align="right", bg=ZEBRA)
    ws.conditional_formatting.add("B12", CellIsRule(operator="lessThan", formula=["0"], fill=fill(BAD_BG), font=Font(color=BAD, bold=True)))

    bar(ws, "F3", "PLANNED VS. ACTUAL", "F3:I3")
    for c, t in zip("FGHI", ["Bucket", "Planned", "Actual", "+/−"]):
        put(ws, f"{c}4", t, bold=True, bg=SUB, color=NAVY, align="left" if c == "F" else "right")
    for i, (k, lab) in enumerate([("income", "Income"), ("ess", "Essentials"), ("non", "Non-essentials"), ("goal", "Financial goals")]):
        r = 5 + i
        put(ws, f"F{r}", lab, bold=True)
        put(ws, f"G{r}", "=" + plan(k), fmt=MONEY, bg=ZEBRA)
        put(ws, f"H{r}", "=" + act(k), fmt=MONEY, bg=ZEBRA)
        put(ws, f"I{r}", f"=H{r}-G{r}", fmt=MONEY, bg=ZEBRA)
    for rng, good_pos in (("I5", True), ("I6:I7", False), ("I8", True)):
        hi, lo = ((GOOD, GOOD_BG), (BAD, BAD_BG)) if good_pos else ((BAD, BAD_BG), (GOOD, GOOD_BG))
        ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0.5"], fill=fill(hi[1]), font=Font(color=hi[0])))
        ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["-0.5"], fill=fill(lo[1]), font=Font(color=lo[0])))
    ch = BarChart()
    ch.type, ch.title, ch.height, ch.width = "col", None, 6.2, 12.5
    ch.add_data(Reference(ws, min_col=7, max_col=8, min_row=4, max_row=8), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=6, min_row=5, max_row=8))
    ch.legend.position = "b"
    ch.series[0].graphicalProperties.solidFill, ch.series[1].graphicalProperties.solidFill = "8FB6DC", NAVY
    ws.add_chart(ch, "F10")

    # spending summary: essentials and non-essentials side by side
    top = 24
    bar(ws, f"A{top}", "SPENDING SUMMARY", f"A{top}:I{top}")
    blocks = [("ess", "Essentials", "A", "B", "C", "D"), ("non", "Non-essentials", "F", "G", "H", "I")]
    for key, lab, c1, c2, c3, c4 in blocks:
        for c, t in zip((c1, c2, c3, c4), (lab, "Amount", "Plan", "% of total")):
            put(ws, f"{c}{top + 1}", t, bold=True, bg=SUB, color=NAVY, align="left" if c == c1 else "right")
        rows = AR[key]["rows"]
        a, b = top + 2, top + 1 + len(rows)
        for i, r in enumerate(rows):
            rr = top + 2 + i
            z = ZEBRA if i % 2 else None
            put(ws, f"{c1}{rr}", f"={q(ANN)}!$A{r}", bg=z)
            put(ws, f"{c2}{rr}", f'=IF(${c1}{rr}="","",N({from_annual(r, 1)}))', fmt=MONEY, bg=z)
            put(ws, f"{c3}{rr}", f'=IF(${c1}{rr}="","",N({from_annual(r, 2)}))', fmt=MONEY, bg=z, color=MUTED)
            put(ws, f"{c4}{rr}", f'=IF(OR(${c1}{rr}="",SUM({c2}${a}:{c2}${b})=0),"",{c2}{rr}/SUM({c2}${a}:{c2}${b}))', fmt=PCT, bg=z)
        put(ws, f"{c1}{b + 1}", "Total", bold=True, bg=SUB, color=NAVY)
        put(ws, f"{c2}{b + 1}", f"=SUM({c2}{a}:{c2}{b})", bold=True, bg=SUB, color=NAVY, fmt=MONEY)
        put(ws, f"{c3}{b + 1}", f"=SUM({c3}{a}:{c3}{b})", bold=True, bg=SUB, color=NAVY, fmt=MONEY)
        put(ws, f"{c4}{b + 1}", None, bg=SUB)
        # over plan by more than 10%: tint the amount
        ws.conditional_formatting.add(f"{c2}{a}:{c2}{b}", FormulaRule(formula=[f'AND(ISNUMBER({c2}{a}),{c2}{a}>{c3}{a}*1.1,{c2}{a}-{c3}{a}>40)'], fill=fill(BAD_BG), font=Font(color=BAD, bold=True)))
    e0, e1 = top + 2, top + 1 + len(AR["ess"]["rows"])
    n0, n1 = top + 2, top + 1 + len(AR["non"]["rows"])

    # reflection
    rt = 3 + 2 + len(grows) + 3
    bar(ws, f"K{rt}", "MONTHLY REFLECTION", f"K{rt}:M{rt}")
    bar(ws, f"K{rt + 1}", "Step 1 · Update", f"K{rt + 1}:M{rt + 1}", sub=True)
    ws.merge_cells(f"K{rt + 2}:M{rt + 2}")
    put(ws, f"K{rt + 2}", f'=IF(SUMIF({q(S)}!$E$5:$E$12,{YEAR},{q(S)}!$G$5:$G$12)>0,"⚠ Some transactions this year use a category that isn\'t in your lists (see Start Here).","✓ Every transaction this year is in a category you track.")', wrap=True)
    ws.row_dimensions[rt + 2].height = 32
    bar(ws, f"K{rt + 3}", "Step 2 · Reflect", f"K{rt + 3}:M{rt + 3}", sub=True)
    put(ws, f"K{rt + 4}", "My top three spending categories this month", bold=True, border=False)
    # one hidden list of every spending line this month, so the top three can be picked with LARGE
    both = [(f"A{r}", f"B{r}") for r in range(e0, e1 + 1)] + [(f"F{r}", f"G{r}") for r in range(n0, n1 + 1)]
    for i, (nm, amt) in enumerate(both):
        ws[f"O{5 + i}"] = f"={nm}"
        ws[f"P{5 + i}"] = f'=IF({amt}="",0,{amt})'
    ws.column_dimensions["O"].hidden = ws.column_dimensions["P"].hidden = True
    h0, h1 = 5, 4 + len(both)
    for i in range(3):
        r = rt + 5 + i
        big = f"LARGE($P${h0}:$P${h1},{i + 1})"
        name = f"INDEX($O${h0}:$O${h1},MATCH({big},$P${h0}:$P${h1},0))"
        ws.merge_cells(f"K{r}:L{r}")
        put(ws, f"K{r}", f'=IF({big}>0,"{i + 1}. "&{name},"")')
        put(ws, f"L{r}", None)
        put(ws, f"M{r}", f'=IF({big}>0,{big},"")', fmt=MONEY)
    qs = ["Which purchases felt worth it, and why?", "Anything I’d do differently? What triggered it?", "Step 3 · Adjust: what changes in next month’s plan?"]
    r = rt + 9
    for t in qs:
        put(ws, f"K{r}", t, bold=True, border=False)
        ws.merge_cells(f"K{r + 1}:M{r + 3}")
        put(ws, f"K{r + 1}", None, wrap=True, align="left")
        ws[f"K{r + 1}"].alignment = Alignment(vertical="top", wrap_text=True)
        for rr in range(r + 1, r + 4):
            for c in "KLM":
                ws[f"{c}{rr}"].border = BOX
        r += 5
    put(ws, f"K{r}", "Tip: copy your answers into a notes column before you change the month; these boxes don’t change with it.", color=MUTED, italic=True, border=False)
    return ws


NW_GROUPS = [("ASSETS", [("Cash accounts", 5, [("Home Checking", "Bills & everyday spending", 7200), ("Ally Savings", "Emergency fund + trip fund", 9800)]),
                         ("Investments", 6, [("Roth IRA (you)", "Retirement", 33500), ("Roth IRA (her)", "Retirement", 17700), ("401(k)", "Retirement", 70500), ("Brokerage", "Long-term", 21600)]),
                         ("Property (your estimates)", 3, [("Home", "Estimate", 456000), ("Car", "Estimate", 21000)])]),
             ("DEBTS (type what you owe as a positive number)", [("Credit cards", 4, [("Amex Gold", "Everyday spending", 1650)]),
                                                                 ("Loans", 5, [("Mortgage", "6.1% · 2051", 318000), ("Car loan", "4.9% · 2029", 18500), ("Student loan", "5.5% · 2031", 14500)])])]
NW_DRIFT = {"Home Checking": (-60, 300), "Ally Savings": (1650, 150), "Roth IRA (you)": (780, 500), "Roth IRA (her)": (520, 400), "401(k)": (1800, 1400), "Brokerage": (1500, 800),
            "Home": (700, 0), "Car": (-250, 0), "Amex Gold": (0, 420), "Mortgage": (-520, 0), "Car loan": (-420, 0), "Student loan": (-470, 0)}


def build_networth(wb, sample):
    ws = wb.create_sheet(NW)
    title(ws, "Net Worth", "A1:F1")
    widths(ws, {"A": 26, "B": 26})
    ws.merge_cells("A2:N2")
    put(ws, "A2", "Type each account’s balance on the last day of the month. One tab per year: duplicate this tab for a new year and clear the white cells.", color=MUTED, italic=True, border=False)
    put(ws, "A3", "Account", bold=True, color="FFFFFF", bg=NAVY)
    put(ws, "B3", "Purpose", bold=True, color="FFFFFF", bg=NAVY)
    for m in range(12):
        put(ws, f"{L(3 + m)}3", MON[m], bold=True, color="FFFFFF", bg=NAVY, align="center")
        ws.column_dimensions[L(3 + m)].width = 12.5
    rnd = random.Random(5)
    r, accounts, totals = 4, [], {}
    for side, groups in NW_GROUPS:
        bar(ws, f"A{r}", side, f"A{r}:N{r}")
        side_rows, r = [], r + 1
        for gname, slots, names in groups:
            bar(ws, f"A{r}", gname, f"A{r}:N{r}", sub=True)
            r += 1
            for i in range(slots):
                nm = names[i] if i < len(names) and sample else None
                put(ws, f"A{r}", nm[0] if nm else None)
                put(ws, f"B{r}", nm[1] if nm else None, color=MUTED)
                bal = nm[2] if nm else None
                for m in range(12):
                    v = None
                    if nm and m <= 9:
                        step, noise = NW_DRIFT[nm[0]]
                        bal = bal + step + (rnd.randint(-noise, noise) if noise else 0)
                        v = max(bal, 0)
                    put(ws, f"{L(3 + m)}{r}", v, fmt=MONEY)
                accounts.append((r, gname, side.startswith("ASSETS")))
                side_rows.append(r)
                r += 1
        totals[side[:6]] = (side_rows[0], side_rows[-1])
        r += 0
    (a0, a1), (d0, d1) = totals["ASSETS"], totals["DEBTS "]
    r += 1
    rows = {"assets": r, "debts": r + 1, "net": r + 2, "chg": r + 3}
    for key, lab in (("assets", "Total assets"), ("debts", "Total debts"), ("net", "Net worth"), ("chg", "Change from the month before")):
        rr = rows[key]
        ws.merge_cells(f"A{rr}:B{rr}")
        put(ws, f"A{rr}", lab, bold=True, bg=SUB, color=NAVY, size=11 if key == "net" else 10)
        put(ws, f"B{rr}", None, bg=SUB)
        for m in range(12):
            c, prev = L(3 + m), L(2 + m)
            has = f"COUNT({c}{a0}:{c}{d1})=0"
            f = {"assets": f'=IF({has},"",SUM({c}{a0}:{c}{a1}))', "debts": f'=IF({has},"",SUM({c}{d0}:{c}{d1}))',
                 "net": f'=IF({has},"",{c}{rows["assets"]}-{c}{rows["debts"]})',
                 "chg": "" if m == 0 else f'=IF(OR({c}{rows["net"]}="",{prev}{rows["net"]}=""),"",{c}{rows["net"]}-{prev}{rows["net"]})'}[key]
            put(ws, f"{c}{rr}", f or None, bold=True, bg=SUB, color=NAVY, fmt=MONEY, size=11 if key == "net" else 10)
    cr = rows["chg"]
    ws.conditional_formatting.add(f"C{cr}:N{cr}", CellIsRule(operator="greaterThan", formula=["0"], fill=fill(GOOD_BG), font=Font(color=GOOD, bold=True)))
    ws.conditional_formatting.add(f"C{cr}:N{cr}", CellIsRule(operator="lessThan", formula=["0"], fill=fill(BAD_BG), font=Font(color=BAD, bold=True)))
    ch = LineChart()
    ch.title, ch.height, ch.width = "Net worth progress", 7.5, 22
    ch.add_data(Reference(ws, min_col=3, max_col=14, min_row=rows["net"], max_row=rows["net"]), from_rows=True, titles_from_data=False)
    ch.set_categories(Reference(ws, min_col=3, max_col=14, min_row=3, max_row=3))
    ch.legend = None
    ch.series[0].graphicalProperties.line.solidFill = "3D78B0"
    ch.series[0].graphicalProperties.line.width = 28000
    ws.add_chart(ch, f"A{cr + 2}")
    ws.freeze_panes = "C4"
    return ws, accounts, rows


def build_snapshot(wb, accounts, nwrows, sample):
    ws = wb.create_sheet(SNAP, 1)
    title(ws, "Financial Snapshot", "A1:D1")
    widths(ws, {"A": 26, "B": 28, "C": 16, "D": 3, "E": 20, "F": 11, "G": 20, "H": 11, "I": 20, "J": 11})
    bar(ws, "A3", f'="FINANCIAL SNAPSHOT AS OF THE END OF "&UPPER({MNAME})&" "&{YEAR}', "A3:C3")
    r, last_group = 4, None
    first_of = {}
    for row, gname, is_asset in accounts:
        if gname != last_group:
            bar(ws, f"A{r}", gname.replace(" (your estimates)", ""), f"A{r}:C{r}", sub=True)
            last_group, r = gname, r + 1
        put(ws, f"A{r}", f'=IF({q(NW)}!$A{row}="","",{q(NW)}!$A{row})', bold=True)
        put(ws, f"B{r}", f'=IF({q(NW)}!$B{row}="","",{q(NW)}!$B{row})', color=MUTED)
        put(ws, f"C{r}", f'=IF({q(NW)}!$A{row}="","",N(INDEX({q(NW)}!$C{row}:$N{row},1,{MNUM}))*{1 if is_asset else -1})', fmt=MONEY)
        first_of.setdefault(is_asset, r)
        r += 1
    r += 1
    put(ws, f"A{r}", "Net worth", bold=True, bg=SUB, color=NAVY, size=11)
    put(ws, f"B{r}", "From the Net Worth tab. Debts show as negative.", bg=SUB, color=NAVY)
    put(ws, f"C{r}", f'=IFERROR(N(INDEX({q(NW)}!$C{nwrows["net"]}:$N{nwrows["net"]},1,{MNUM})),0)', bold=True, bg=SUB, color=NAVY, fmt=MONEY, size=11)

    bar(ws, "E3", "BILLS AT A GLANCE · yearly and once-a-year costs, so nothing sneaks up on you", "E3:J3")
    bills = {1: [("Car registration", 165)], 2: [("Anniversary dinner", 200)], 3: [("Amazon Prime", 139)], 4: [("Tax filing", None)], 5: [("Mother's Day", 120)],
             6: [("Italy trip", 4200)], 7: [("Car insurance (6 mo)", 840)], 8: [("Costco membership", 65)], 9: [("Back-to-school", 150)], 10: [("Halloween", 80)],
             11: [("Holiday travel", 600), ("Thanksgiving", 150)], 12: [("Holiday gifts", 800), ("Car insurance (6 mo)", 840)]}
    LINES = 5
    for m in range(12):
        col, row = "EGI"[m % 3], 4 + (m // 3) * (LINES + 2)
        c2 = L(ws[f"{col}1"].column + 1)
        bar(ws, f"{col}{row}", MONTHS[m], f"{col}{row}:{c2}{row}", sub=True)
        for i in range(LINES):
            item = bills.get(m + 1, [])[i] if sample and i < len(bills.get(m + 1, [])) else (None, None)
            put(ws, f"{col}{row + 1 + i}", item[0])
            put(ws, f"{c2}{row + 1 + i}", item[1], fmt=MONEY)
        # outline the selected month
        ws.conditional_formatting.add(f"{col}{row}:{c2}{row}", FormulaRule(formula=[f"{MNUM}={m + 1}"], fill=fill(NAVY), font=Font(color="FFFFFF", bold=True)))
    end = 4 + 4 * (LINES + 2)
    put(ws, f"E{end}", "All yearly bills", bold=True, bg=SUB, color=NAVY)
    put(ws, f"F{end}", f"=SUM(F4:F{end - 1})+SUM(H4:H{end - 1})+SUM(J4:J{end - 1})", bold=True, bg=SUB, color=NAVY, fmt=MONEY)
    put(ws, f"G{end}", "Set aside each month", bold=True, bg=SUB, color=NAVY)
    put(ws, f"H{end}", f"=F{end}/12", bold=True, bg=SUB, color=NAVY, fmt=MONEY)
    return ws


def build_dashboard(wb):
    ws = wb.create_sheet(DASH)
    ws.sheet_view.showGridLines = False
    widths(ws, {"A": 26, "B": 15, "C": 3, "D": 12, "E": 14, "F": 14, "G": 16, "H": 14, "I": 14, "J": 3, "K": 26, "L": 15})
    ws.merge_cells("A1:I1")
    put(ws, "A1", f'="Dashboard Summary · "&{YEAR}', bold=True, italic=True, color=NAVY, size=22, border=False, font="Playfair Display")
    ws.row_dimensions[1].height = 40
    ya, yp = L(YT + 1), L(YT)
    T = {k: AR[k]["total"] for k in AR}
    g0, g1 = AR["goal"]["rows"][0], AR["goal"]["rows"][-1]
    typ = lambda t: f'SUMIF({q(ANN)}!${L(YT + 3)}${g0}:${L(YT + 3)}${g1},"{t}",{q(ANN)}!${ya}${g0}:${ya}${g1})'  # noqa: E731
    tot = lambda k: f"{q(ANN)}!${ya}${T[k]}"                                                                    # noqa: E731

    bar(ws, "A3", "YEAR IN REVIEW (TO DATE)", "A3:B3")
    lines = [("Total income", "=" + tot("income"), MONEY, True), ("Total spent", f"={tot('ess')}+{tot('non')}", MONEY, True),
             ("   Essentials", "=" + tot("ess"), MONEY, False), ("   Non-essentials", "=" + tot("non"), MONEY, False),
             ("Total saved", "=" + typ("Savings"), MONEY, True), ("Total invested", "=" + typ("Investing"), MONEY, True), ("Total debt paid", "=" + typ("Debt"), MONEY, True),
             ("Savings rate", '=IF(B4=0,"",(B8+B9)/B4)', PCT, True), ("Left over", f"=B4-B5-{tot('goal')}", MONEY, True)]
    for i, (lab, f, fmt, strong) in enumerate(lines):
        put(ws, f"A{4 + i}", lab, bold=strong, italic=not strong, bg=ZEBRA if strong else None)
        put(ws, f"B{4 + i}", f, bold=strong, fmt=fmt, bg=ZEBRA if strong else None)

    bar(ws, "D3", "MONTH BY MONTH", "D3:I3")
    for c, t in zip("DEFGHI", ["Month", "Income", "Spending", "Planned spending", "To goals", "Left over"]):
        put(ws, f"{c}4", t, bold=True, bg=SUB, color=NAVY, align="left" if c == "D" else "right")
    for m in range(12):
        r, p, a, flag = 5 + m, L(PCOL[m]), L(PCOL[m] + 1), f"{q(ANN)}!${L(PCOL[m] + 2)}$2"
        z = ZEBRA if m % 2 else None
        put(ws, f"D{r}", MON[m], bold=True, bg=z)
        put(ws, f"E{r}", f'=IF({flag}=0,"",N({q(ANN)}!{a}{T["income"]}))', fmt=MONEY, bg=z)
        put(ws, f"F{r}", f'=IF({flag}=0,"",N({q(ANN)}!{a}{T["ess"]})+N({q(ANN)}!{a}{T["non"]}))', fmt=MONEY, bg=z)
        put(ws, f"G{r}", f'={q(ANN)}!{p}{T["ess"]}+{q(ANN)}!{p}{T["non"]}', fmt=MONEY, bg=z, color=MUTED)
        put(ws, f"H{r}", f'=IF({flag}=0,"",N({q(ANN)}!{a}{T["goal"]}))', fmt=MONEY, bg=z)
        put(ws, f"I{r}", f'=IF({flag}=0,"",E{r}-F{r}-H{r})', fmt=MONEY, bg=z)
    put(ws, "D17", "Total", bold=True, bg=SUB, color=NAVY)
    for c in "EFGHI":
        put(ws, f"{c}17", f"=SUM({c}5:{c}16)", bold=True, bg=SUB, color=NAVY, fmt=MONEY)
    ws.conditional_formatting.add("I5:I16", CellIsRule(operator="lessThan", formula=["0"], fill=fill(BAD_BG), font=Font(color=BAD)))
    ws.conditional_formatting.add("I5:I16", CellIsRule(operator="greaterThan", formula=["0"], fill=fill(GOOD_BG), font=Font(color=GOOD)))

    bar(ws, "K3", "INCOME BY TYPE", "K3:L3")
    irows = AR["income"]["rows"]
    for i, r in enumerate(irows):
        put(ws, f"K{4 + i}", f"={q(ANN)}!$A{r}", bg=ZEBRA if i % 2 else None)
        put(ws, f"L{4 + i}", f'=IF($K{4 + i}="","",{q(ANN)}!${ya}{r})', fmt=MONEY, bg=ZEBRA if i % 2 else None)

    def top3(anchor_row, key, label):
        bar(ws, f"K{anchor_row}", f"TOP 3 · {label.upper()}", f"K{anchor_row}:L{anchor_row}")
        a, b = AR[key]["rows"][0], AR[key]["rows"][-1]
        vals, names = f"{q(ANN)}!${ya}${a}:${ya}${b}", f"{q(ANN)}!$A${a}:$A${b}"
        for i in range(3):
            r = anchor_row + 1 + i
            put(ws, f"K{r}", f'=IFERROR("{i + 1}. "&INDEX({names},MATCH(LARGE({vals},{i + 1}),{vals},0)),"")')
            put(ws, f"L{r}", f'=IFERROR(LARGE({vals},{i + 1}),"")', fmt=MONEY)
    top3(13, "ess", "Essentials")
    top3(18, "non", "Non-essentials")
    bar(ws, "K23", "FINANCIAL GOALS SO FAR", "K23:L23")
    for i, r in enumerate(AR["goal"]["rows"]):
        put(ws, f"K{24 + i}", f"={q(ANN)}!$A{r}", bg=ZEBRA if i % 2 else None)
        put(ws, f"L{24 + i}", f'=IF($K{24 + i}="","",{q(ANN)}!${ya}{r})', fmt=MONEY, bg=ZEBRA if i % 2 else None)

    def chart(anchor, heading, cols, colors):
        ch = BarChart()
        ch.type, ch.title, ch.height, ch.width = "col", heading, 7, 17.5
        for c in cols:
            ch.add_data(Reference(ws, min_col=c, min_row=4, max_row=16), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=4, min_row=5, max_row=16))
        ch.legend.position = "b"
        for s, color in zip(ch.series, colors):
            s.graphicalProperties.solidFill = color
        ws.add_chart(ch, anchor)
    chart("A19", "Income vs. total expenses", (5, 6), (NAVY, "8FB6DC"))
    chart("A34", "Planned vs. actual spending by month", (7, 6), ("8FB6DC", NAVY))
    pie = DoughnutChart()
    pie.title, pie.height, pie.width, pie.holeSize = "Where spending went (year to date)", 7, 9, 55
    pie.add_data(Reference(ws, min_col=2, min_row=6, max_row=7))
    pie.set_categories(Reference(ws, min_col=1, min_row=6, max_row=7))
    ws.add_chart(pie, "A49")
    del yp
    return ws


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
        ("Amex", "AMEX EPAYMENT ACH PMT", "Credit Card Payment", "Home Checking", -1640, .1, 1, 22),
    ]
    for m in range(1, through_month + 1):
        dim = 28
        for name, raw, cat, acct, dollars, spread, times, day in spec:
            for k in range(times):
                d = day or rnd.randint(1, dim)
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
    cats = f"{q(CAT)}!$A$4:$A${CR['skip']['total']}"
    for r in range(2, 6002):               # the Check column is ready for 6,000 rows a year
        ws[f"I{r}"] = f'=IF($C{r}="","",IF(COUNTIF({cats},$C{r})=0,"add to Categories & Goals",""))'
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            ws.cell(row=2 + i, column=1 + j, value=v)
        ws.cell(row=2 + i, column=1).number_format = "yyyy-mm-dd"
        ws.cell(row=2 + i, column=7).number_format = MONEY2
    ws.conditional_formatting.add("I2:I6001", CellIsRule(operator="notEqual", formula=['""'], fill=fill(WARN_BG), font=Font(color=WARN, bold=True)))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:I6001"
    ws.sheet_properties.tabColor = "8FB6DC"
    return ws


def build(path, sample=True):
    wb = Workbook()
    build_start(wb)
    build_categories(wb)
    build_annual(wb)
    build_review(wb)
    _, accounts, nwrows = build_networth(wb, sample)
    build_dashboard(wb)
    build_snapshot(wb, accounts, nwrows, sample)
    data = {2026: sample_rows(2026, 10) if sample else [], 2025: sample_rows(2025, 12) if sample else []}
    for y, rows in data.items():
        build_year(wb, y, rows)
    if not sample:                          # a blank copy keeps the category names but drops the made-up plan and goals
        ws = wb[CAT]
        for key in ("income", "ess", "non", "goal"):
            for r in CR[key]["rows"]:
                ws[f"B{r}"].value = None
        for r in range(15, 23):
            ws[f"F{r}"].value = ws[f"G{r}"].value = None
    for name, color in ((S, WARN), (SNAP, NAVY), (CAT, NAVY), (ANN, NAVY), (REV, NAVY), (NW, NAVY), (DASH, NAVY)):
        wb[name].sheet_properties.tabColor = color
    wb.save(path)
    return data


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    build(args[0] if args else "Home Money Dashboard.xlsx", sample="--blank" not in sys.argv)
