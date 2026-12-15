"""The tabs added after the first version: My Details, Loan Payoff, Simple View, Insights,
Recurring Charges, Wishlist, Tax Check and Money Habits. build_sheet.build() calls these."""
from __future__ import annotations

from datetime import date

from openpyxl.chart import BarChart, LineChart
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation

import build_sheet as B
from build_sheet import (
    ANN,
    AR,
    BAD,
    BAD_BG,
    DATA,
    GOOD,
    GOOD_BG,
    INK,
    LOAN,
    LOAN_IN,
    MID,
    MNAME,
    MNUM,
    MONEY,
    MONEY2,
    MONTHS,
    MUTED,
    NAVY,
    NR,
    NW,
    PAID,
    PCT,
    RD,
    SD,
    SETUP,
    SUB,
    WARN,
    WARN_BG,
    YA,
    YAVG,
    YEAR,
    ZEBRA,
    L,
    bar,
    col_ref,
    fill,
    head,
    mput,
    progress_bar,
    put,
    q,
    sd,
    widths,
    yr,
)

TICK = '"☐,☑"'


def money_text(x):
    """Dollars as text inside a sentence, following the number style chosen on Start Here."""
    return f'TEXT(ROUND({x},{RD}),"$#,##0")'


def ann_sel(off, r):
    """The Annual tab's row r for the chosen month: off 0 plan, 1 actual."""
    return f"INDEX({q(ANN)}!$B${r}:$AK${r},1,3*{MNUM}-{2 - off})"


def page(wb, name, title, note, cols):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    widths(ws, cols)
    last = list(cols)[-1]
    mput(ws, f"B1:{last}1", title, bold=True, color=NAVY, size=18, border=False)
    ws.row_dimensions[1].height = 34
    mput(ws, f"B2:{last}2", note, color=MUTED, size=9, border=False, wrap=True)
    ws.row_dimensions[2].height = 28
    return ws


def dropdown(ws, cell, options):
    dv = DataValidation(type="list", formula1=options if options.startswith("=") else '"' + options + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(cell)


# --------------------------------------------------------------------------- My Details
DETAIL_ROWS = [  # key, label, what it is, number format
    ("name", "Name", "Shown on the Financial Snapshot.", None),
    ("paid", "How are you paid?", "Employee: tax comes out of each paycheck. Self-employed: nothing is taken out.", None),
    ("periods", "Paychecks per year", "Every two weeks is 26. Twice a month is 24. Monthly is 12.", "0"),
    ("gross", "Gross pay, per paycheck", "The amount before anything is taken out. For self-employed: what you usually pay yourself.", MONEY2),
    ("fed", "Federal income tax", "Per paycheck. Often shown as 'Federal withholding' or 'FIT'.", MONEY2),
    ("ss", "Social Security", "Per paycheck. Often 'OASDI' or 'FICA SS'. Usually 6.2% of gross.", MONEY2),
    ("medicare", "Medicare", "Per paycheck. Usually 1.45% of gross.", MONEY2),
    ("state", "State income tax", "Per paycheck.", MONEY2),
    ("sdi", "State disability or other state tax", "Per paycheck. In California this is 'CA SDI'.", MONEY2),
    ("medical", "Medical insurance", "Per paycheck.", MONEY2),
    ("dental", "Dental insurance", "Per paycheck.", MONEY2),
    ("vision", "Vision insurance", "Per paycheck.", MONEY2),
    ("hsa", "HSA", "Per paycheck.", MONEY2),
    ("retire", "Retirement (401k, TSP, 403b)", "Per paycheck, your own contribution.", MONEY2),
    ("other", "Other deductions", "Per paycheck. Anything not listed above.", MONEY2),
]
SAMPLE_PAY = {"C": {"name": "Alex", "paid": PAID[0], "periods": 24, "gross": 4625, "fed": 520, "ss": 286.75, "medicare": 67.06, "state": 160, "medical": 140, "dental": 22,
                    "vision": 8, "hsa": 75, "retire": 0},
              "D": {"name": "Sam", "paid": PAID[1], "periods": 12, "gross": 4500}}
SAMPLE_HOME = {"status": "Married filing jointly", "kids": 0, "home": 456000, "bal": 318000, "asof": date(2026, 10, 31), "rate": .061, "end": date(2051, 10, 1),
               "escrow": 520, "proptax": 4800}


def loan_months(asof, end):
    return f"((YEAR({end})-YEAR({asof}))*12+MONTH({end})-MONTH({asof}))"


def build_details(wb, sample):
    ws = page(wb, SETUP, "My Details", "Fill in the yellow cells once, from a pay stub and your mortgage statement. Skip what you don't have. "
              "The Financial Snapshot, Loan Payoff, Net Worth and Tax Check tabs all read from here.", {"A": 2, "B": 52, "C": 32, "D": 32, "E": 78})
    bar(ws, "B4:E4", "PEOPLE AND PAY")
    for c, t in zip("BCDE", ["From one paycheck", "Income #1", "Income #2", "What this is"]):
        head(ws, f"{c}5", t)
    for key, label, what, fmt in DETAIL_ROWS:
        r = SD[key]
        put(ws, f"B{r}", label, bold=True, size=9)
        for col in "CD":
            put(ws, f"{col}{r}", SAMPLE_PAY[col].get(key) if sample else None, fmt=fmt, inp=True, size=10, align="right" if fmt else "left")
        put(ws, f"E{r}", what, color=MUTED, size=9, wrap=True)
    for col in "CD":
        dropdown(ws, f"{col}{SD['paid']}", ",".join(PAID))
    g, a, b, net, stub = SD["gross"], SD["fed"], SD["other"], SD["net"], SD["stub"]
    put(ws, f"B{net}", "Take-home pay (calculated)", bold=True, size=9, bg=SUB, color=NAVY)
    put(ws, f"B{stub}", "Take-home pay on the stub (optional)", bold=True, size=9)
    put(ws, f"B{SD['check']}", "Do they match?", bold=True, size=9)
    for col in "CD":
        put(ws, f"{col}{net}", f'=IF({col}{g}="","",{col}{g}-SUM({col}{a}:{col}{b}))', fmt=MONEY2, bold=True, bg=SUB, color=NAVY)
        put(ws, f"{col}{stub}", None, fmt=MONEY2, inp=True)
        put(ws, f"{col}{SD['check']}", f'=IF(OR({col}{net}="",{col}{stub}=""),"",IF(ABS({col}{net}-{col}{stub})<0.01,"Matches ✓",'
            f'"Off by "&TEXT(ABS({col}{net}-{col}{stub}),"$#,##0.00")))', size=9, bold=True)
    put(ws, f"E{net}", "Gross pay minus every line above.", color=MUTED, size=9)
    put(ws, f"E{stub}", "Often 'Net pay'. Typing it lets the row below check your entries.", color=MUTED, size=9)
    put(ws, f"E{SD['check']}", "If it says 'Off by', a deduction above is missing or mistyped.", color=MUTED, size=9)
    ck = f"C{SD['check']}:D{SD['check']}"
    ws.conditional_formatting.add(ck, FormulaRule(formula=[f'LEFT(C{SD["check"]},3)="Off"'], fill=fill(BAD_BG), font=Font(color=BAD, bold=True)))
    ws.conditional_formatting.add(ck, FormulaRule(formula=[f'LEFT(C{SD["check"]},3)="Mat"'], fill=fill(GOOD_BG), font=Font(color=GOOD, bold=True)))

    bar(ws, "B25:E25", "HOUSEHOLD (FOR THE TAX CHECK TAB)")
    for key, label, what, fmt in (("status", "Tax filing status", "How you file your federal return.", None),
                                  ("kids", "Children under 17", "For the child tax credit.", "0")):
        r = SD[key]
        put(ws, f"B{r}", label, bold=True, size=9)
        put(ws, f"C{r}", SAMPLE_HOME.get(key) if sample else None, fmt=fmt, inp=True, align="right" if fmt else "left")
        put(ws, f"E{r}", what, color=MUTED, size=9)
    dropdown(ws, f"C{SD['status']}", ",".join(TAX_STATUS))

    bar(ws, "B30:E30", "HOME AND HOME LOAN")
    home_rows = [("home", "Home value (your estimate)", "What it would sell for today. A recent estimate from a property site is fine.", MONEY),
                 ("bal", "Loan balance", "The principal balance on your latest statement.", MONEY2),
                 ("asof", "Balance as of", "The date of that statement.", "mmm d, yyyy"),
                 ("rate", "Interest rate", "The loan's yearly rate, for example 6.5%.", "0.000%"),
                 ("end", "Loan end date", "The month of the last payment. Often called the maturity date.", "mmm yyyy"),
                 ("pay_typed", "Monthly payment, principal and interest only", "Optional. Leave blank and it is worked out from the four cells above.", MONEY2),
                 ("escrow", "Taxes and insurance paid with the mortgage, per month", "Optional. The escrow part of your payment.", MONEY2),
                 ("proptax", "Property tax per year", "Optional. Used by the Tax Check tab.", MONEY)]
    for key, label, what, fmt in home_rows:
        r = SD[key]
        put(ws, f"B{r}", label, bold=True, size=9)
        put(ws, f"C{r}", SAMPLE_HOME.get(key) if sample else None, fmt=fmt, inp=True, align="right")
        put(ws, f"E{r}", what, color=MUTED, size=9)
    r = SD["pay"]
    bal, rate, asof, end, typed = (f"C{SD[k]}" for k in ("bal", "rate", "asof", "end", "pay_typed"))
    n = loan_months(asof, end)
    put(ws, f"B{r}", "Payment used in the calculations", bold=True, size=9, bg=SUB, color=NAVY)
    put(ws, f"C{r}", f'=IF({typed}<>"",{typed},IF(OR({bal}="",{rate}="",{asof}="",{end}=""),"",IF({n}<=0,"",IF({rate}=0,{bal}/{n},-PMT({rate}/12,{n},{bal})))))',
        fmt=MONEY2, bold=True, bg=SUB, color=NAVY, align="right")
    put(ws, f"E{r}", "Your typed payment, or the payment that clears the balance by the end date.", color=MUTED, size=9)
    ws.freeze_panes = "A4"
    return ws


# --------------------------------------------------------------------------- Loan Payoff
SCHED = 480                                    # months the schedule covers (40 years)
GRID = 240                                     # steps in the two "work backwards" lookups
YEARS = SCHED // 12
# workings: the yearly table, the month-by-month schedule, and the two lookup grids
LY = dict(year="N", bal0="O", bal1="P", cum0="Q", cum1="R", int_y="S", prin_y="T")
LS = dict(k="V", date="W", int0="X", pay0="Y", bal0="Z", cum0="AA", extra="AB", int1="AC", pay1="AD", bal1="AE", cum1="AF")
LG = dict(e="AH", int_e="AI", saved_e="AJ", lump="AL", int_l="AM", saved_l="AN")
S0, S1 = 5, 4 + SCHED                          # first and last schedule row


def build_loan(wb, sample):
    ws = page(wb, LOAN, "Loan Payoff", "", {"A": 2, "B": 44, "C": 20, "D": 3, **{c: 12 for c in "EFGHIJKL"}})
    I = LOAN_IN
    bal, rate, asof, end, pay = (I[k] for k in ("bal", "rate", "asof", "end", "pay"))
    sc = lambda k: f"${LS[k]}${S0}:${LS[k]}${S1}"
    n0, n1, okc = "$O$2", "$Q$2", "$S$2"

    # ---- inputs
    bar(ws, "B4:C4", "YOUR LOAN")
    s_bal, s_rate, s_asof, s_end, s_typed = sd("bal"), sd("rate"), sd("asof"), sd("end"), sd("pay_typed")
    n = loan_months(asof, end)
    rows = [("Loan balance", 5, f'=IF({s_bal}="","",{s_bal})', MONEY2), ("Interest rate", 6, f'=IF({s_rate}="","",{s_rate})', "0.000%"),
            ("Balance as of", 7, f'=IF({s_asof}="","",{s_asof})', "mmm d, yyyy"), ("Loan end date", 8, f'=IF({s_end}="","",{s_end})', "mmm yyyy"),
            ("Monthly payment (principal and interest)", 9,
             f'=IF(OR({bal}="",{rate}="",{asof}="",{end}=""),"",IF(AND({s_typed}<>"",{bal}={s_bal},{rate}={s_rate}),{s_typed},IF({n}<=0,"",IF({rate}=0,{bal}/{n},-PMT({rate}/12,{n},{bal})))))',
             MONEY2)]
    for label, r, f, fmt in rows:
        put(ws, f"B{r}", label, bold=True, size=9)
        put(ws, f"C{r}", f, fmt=fmt, inp=True, align="right")
    mput(ws, "B10:C10", "These start as your home loan from My Details. Type over a yellow cell to try any other loan.", color=MUTED, size=9, border=False, wrap=True)
    ws.row_dimensions[10].height = 28
    bar(ws, "B11:C11", "ADD EXTRA MONEY")
    first_pay = f'=IF({asof}="","",DATE(YEAR({asof}),MONTH({asof})+1,1))'
    extra = [("Extra every month", 12, 200 if sample else 0, MONEY), ("…starting in", 13, first_pay, "mmm yyyy"), ("Extra once a year", 14, 0, MONEY),
             ("…in which month", 15, "December", None), ("One lump sum", 16, 0, MONEY), ("…paid in", 17, first_pay, "mmm yyyy")]
    for label, r, v, fmt in extra:
        put(ws, f"B{r}", label, bold=True, size=9)
        put(ws, f"C{r}", v, fmt=fmt, inp=True, align="right")
    dropdown(ws, "C15", ",".join(MONTHS))
    mput(ws, "B18:C18", "In Google Sheets, Home Money → Loan payoff sliders lets you drag these three amounts.", color=MUTED, size=9, border=False, wrap=True)
    ws.row_dimensions[18].height = 28

    # ---- results
    ok = f"{okc}=1"
    saved = f"(${LS['cum0']}${S1}-${LS['cum1']}${S1})"
    gap = f"({n0}-{n1})"
    span = lambda months: f'IF({months}=0,"no time",IF(INT({months}/12)>0,INT({months}/12)&IF(INT({months}/12)=1," year "," years "),"")&MOD({months},12)&IF(MOD({months},12)=1," month"," months"))'
    tiles = [("E", 5, "Interest saved", f'=IF({ok},{saved},"")', MONEY), ("G", 5, "Finished sooner by", f'=IF({ok},{span(gap)},"")', None),
             ("I", 5, "New payoff date", f'=IF({ok},INDEX({sc("date")},{n1}),"")', "mmm yyyy"),
             ("K", 5, "New monthly payment", f'=IF({ok},{pay}+N({I["monthly"]}),"")', MONEY2),
             ("E", 9, "Payoff date with no extra", f'=IF({ok},INDEX({sc("date")},{n0}),"")', "mmm yyyy"),
             ("G", 9, "Interest with no extra", f'=IF({ok},${LS["cum0"]}${S1},"")', MONEY),
             ("I", 9, "Interest with your extra", f'=IF({ok},${LS["cum1"]}${S1},"")', MONEY), ("K", 9, "Payments left", f'=IF({ok},{n1},"")', "0")]
    bar(ws, "E4:L4", "WHAT YOUR EXTRA MONEY DOES")
    for c, r, label, f, fmt in tiles:
        c2 = L(B.CI(c) + 1)
        mput(ws, f"{c}{r}:{c2}{r}", label, bold=True, color=NAVY, size=9, align="center", bg=SUB)
        mput(ws, f"{c}{r + 1}:{c2}{r + 1}", f, bold=True, size=13 if r == 5 else 11, align="center", fmt=fmt)
        ws.row_dimensions[r + 1].height = 30 if r == 5 else 24
    esc = sd("escrow")
    mput(ws, "E7:L7", f'=IF(AND({ok},N({esc})>0),"With the taxes and insurance from My Details, the full payment would be "&TEXT({pay}+N({I["monthly"]})+{esc},"$#,##0.00")&" a month.","")',
         color=MUTED, size=9, border=False)
    first_int = f"ROUND(N({bal})*N({rate})/12,2)"
    words = (f'=IF(N({bal})=0,"Fill in the loan on the left, or on My Details, to begin.",'
             f'IF(N({pay})<={first_int},"This payment does not cover the interest, so the balance would never go down. Check the numbers on the left.",'
             f'IF(${LS["bal0"]}${S1}>0,"This loan is not paid off within {YEARS} years, which is as far as this page looks.",'
             f'IF({gap}=0,"With no extra payments this loan ends in "&TEXT(INDEX({sc("date")},{n0}),"mmmm yyyy")&" and costs "&TEXT(${LS["cum0"]}${S1},"$#,##0")&" in interest from here. '
             f'Type an extra amount on the left to see what changes.",'
             f'"Your extra payments save about "&TEXT({saved},"$#,##0")&" in interest and finish the loan "&{span(gap)}&" sooner, in "&TEXT(INDEX({sc("date")},{n1}),"mmmm yyyy")&"."))))')
    ws["B2"] = words
    ws["B2"].font = Font(name=B.BODY, size=11, bold=True, color=NAVY)

    # ---- work backwards
    bar(ws, "B19:C19", "WORK BACKWARDS FROM A GOAL")
    put(ws, "B20", "Goal 1: finish sooner", bold=True, color=NAVY, bg=SUB, size=9)
    put(ws, "C20", None, bg=SUB)
    put(ws, "B21", "I want to be done this many years sooner", bold=True, size=9)
    put(ws, "C21", 5 if sample else None, inp=True, align="right", fmt="0.0")
    nt = f"({n0}-ROUND(12*{I['sooner_years']},0))"
    guard = lambda inner: f'=IF(OR(NOT({ok}),{I["sooner_years"]}=""),"",IF({nt}<1,"sooner than it can end",{inner}))'
    put(ws, "B22", "→ extra needed every month", size=9)
    put(ws, "C22", guard(f"MAX(0,IF({rate}=0,{bal}/{nt},-PMT({rate}/12,{nt},{bal}))-{pay})"), fmt=MONEY, bold=True, align="right", bg=ZEBRA)
    put(ws, "B23", "→ or one lump sum paid now instead", size=9)
    put(ws, "C23", guard(f"MAX(0,{bal}-IF({rate}=0,{pay}*{nt},PV({rate}/12,{nt},-{pay})))"), fmt=MONEY, bold=True, align="right", bg=ZEBRA)
    put(ws, "B24", "Goal 2: pay less interest", bold=True, color=NAVY, bg=SUB, size=9)
    put(ws, "C24", None, bg=SUB)
    put(ws, "B25", "I want to pay this much less interest", bold=True, size=9)
    put(ws, "C25", 50000 if sample else None, inp=True, align="right", fmt=MONEY)
    g0, g1 = 5, 5 + GRID
    grid = lambda k: f"${LG[k]}${g0}:${LG[k]}${g1}"
    want = I["less_interest"]

    def look(amt, saved_k, word):
        """Find the two grid lines the goal falls between and take the point between them."""
        m = f"MATCH({want},{grid(saved_k)},1)"
        lo, hi, s_lo, s_hi = (f"INDEX({grid(k)},{m}{plus})" for k, plus in ((amt, ""), (amt, "+1"), (saved_k, ""), (saved_k, "+1")))
        return (f'=IF(OR(NOT({ok}),{want}=""),"",IF({want}>MAX({grid(saved_k)}),"{word}",'
                f'IFERROR({lo}+({hi}-{lo})*({want}-{s_lo})/({s_hi}-{s_lo}),"{word}")))')

    put(ws, "B26", "→ extra needed every month (about)", size=9)
    put(ws, "C26", look("e", "saved_e", "more than this page can work out"), fmt=MONEY, bold=True, align="right", bg=ZEBRA)
    put(ws, "B27", "→ or one lump sum paid now instead (about)", size=9)
    put(ws, "C27", look("lump", "saved_l", "more interest than the loan has left"), fmt=MONEY, bold=True, align="right", bg=ZEBRA)
    mput(ws, "B28:C28", "Each goal answer stands alone. It assumes no other extra payments.", color=MUTED, size=9, border=False)

    # ---- workings: status, yearly table
    put(ws, "N1", "Workings for this page. Nothing to type from here to the right.", color=MUTED, size=9, border=False)
    put(ws, "N2", "payments left, no extra", size=9, color=MUTED, border=False)
    put(ws, "O2", f'=COUNTIF({sc("pay0")},">0")', size=9)
    put(ws, "P2", "with extra", size=9, color=MUTED, border=False)
    put(ws, "Q2", f'=COUNTIF({sc("pay1")},">0")', size=9)
    put(ws, "R2", "all good (1)", size=9, color=MUTED, border=False)
    put(ws, "S2", f'=IF(AND(N({bal})>0,N({pay})>{first_int},{asof}<>"",${LS["bal0"]}${S1}<=0),1,0)', size=9)
    put(ws, "T2", f"=IFERROR(MATCH({I['ymonth']},{q(DATA)}!$A$2:$A$13,0),12)", size=9)            # month number of the yearly extra
    ymonth = "$T$2"
    for k, t in (("year", "Year"), ("bal0", "Balance, no extra"), ("bal1", "Balance, with your extra"), ("cum0", "Interest paid, no extra"),
                 ("cum1", "Interest paid, with your extra"), ("int_y", "Interest that year"), ("prin_y", "Loan paid down that year")):
        head(ws, f"{LY[k]}4", t)
        ws.column_dimensions[LY[k]].width = 15
    ws.row_dimensions[4].height = 44
    for y in range(YEARS + 1):
        r = 5 + y
        at = lambda k: f"INDEX({sc(k)},{12 * y})"
        put(ws, f"{LY['year']}{r}", f'=IF({asof}="","",YEAR({asof})+{y})', fmt="0", size=9)
        put(ws, f"{LY['bal0']}{r}", f"=N({bal})" if y == 0 else f"={at('bal0')}", fmt=MONEY, size=9)
        put(ws, f"{LY['bal1']}{r}", f"=N({bal})" if y == 0 else f"={at('bal1')}", fmt=MONEY, size=9)
        put(ws, f"{LY['cum0']}{r}", 0 if y == 0 else f"={at('cum0')}", fmt=MONEY, size=9)
        put(ws, f"{LY['cum1']}{r}", 0 if y == 0 else f"={at('cum1')}", fmt=MONEY, size=9)
        if y:
            put(ws, f"{LY['int_y']}{r}", f"={LY['cum1']}{r}-{LY['cum1']}{r - 1}", fmt=MONEY, size=9)
            put(ws, f"{LY['prin_y']}{r}", f"={LY['bal1']}{r - 1}-{LY['bal1']}{r}", fmt=MONEY, size=9)

    # ---- workings: month-by-month schedule
    for k, t in (("k", "Payment"), ("date", "Month"), ("int0", "Interest"), ("pay0", "Paid"), ("bal0", "Balance"), ("cum0", "Interest so far"), ("extra", "Extra"),
                 ("int1", "Interest"), ("pay1", "Paid"), ("bal1", "Balance"), ("cum1", "Interest so far")):
        head(ws, f"{LS[k]}4", t)
        ws.column_dimensions[LS[k]].width = 12
    mput(ws, f"{LS['int0']}3:{LS['cum0']}3", "No extra", bold=True, bg=NAVY, color="FFFFFF", align="center", size=9)
    mput(ws, f"{LS['extra']}3:{LS['cum1']}3", "With your extra", bold=True, bg=NAVY, color="FFFFFF", align="center", size=9)
    c = LS
    for k in range(1, SCHED + 1):
        r = 4 + k
        p0 = f"N({bal})" if k == 1 else f"{c['bal0']}{r - 1}"
        p1 = f"N({bal})" if k == 1 else f"{c['bal1']}{r - 1}"
        cells = {
            "k": k,
            "date": f'=IF({asof}="","",EDATE(DATE(YEAR({asof}),MONTH({asof}),1),{k}))',
            "int0": f"=ROUND({p0}*N({rate})/12,2)",
            "pay0": f"=MIN(N({pay}),{p0}+{c['int0']}{r})",
            "bal0": f"=ROUND({p0}+{c['int0']}{r}-{c['pay0']}{r},2)",
            "cum0": f"={c['int0']}{r}" + ("" if k == 1 else f"+{c['cum0']}{r - 1}"),
            "extra": (f'=IF(OR({asof}="",{p1}<=0),0,IF({c["date"]}{r}>=N({I["start"]}),N({I["monthly"]}),0)+IF(MONTH({c["date"]}{r})={ymonth},N({I["yearly"]}),0)'
                      f'+IF(N({I["lump"]})>0,IF(AND(YEAR({c["date"]}{r})=YEAR({I["lump_date"]}),MONTH({c["date"]}{r})=MONTH({I["lump_date"]})),{I["lump"]},0),0))'),
            "int1": f"=ROUND({p1}*N({rate})/12,2)",
            "pay1": f"=MIN(N({pay})+{c['extra']}{r},{p1}+{c['int1']}{r})",
            "bal1": f"=ROUND({p1}+{c['int1']}{r}-{c['pay1']}{r},2)",
            "cum1": f"={c['int1']}{r}" + ("" if k == 1 else f"+{c['cum1']}{r - 1}"),
        }
        for key, v in cells.items():
            cell = ws[f"{c[key]}{r}"]
            cell.value = v
            cell.number_format = "mmm yyyy" if key == "date" else ("0" if key == "k" else MONEY2)
            cell.font = Font(name=B.BODY, size=9, color=INK)

    # ---- workings: the two lookups for "pay less interest"
    for k, t in (("e", "Extra a month"), ("int_e", "Interest"), ("saved_e", "Saved"), ("lump", "Lump sum now"), ("int_l", "Interest"), ("saved_l", "Saved")):
        head(ws, f"{LG[k]}4", t)
        ws.column_dimensions[LG[k]].width = 12
    step = f"MAX(5,ROUND(N({pay})/40,-1))"                    # the monthly grid reaches about six times the payment
    for j in range(GRID + 1):
        r = g0 + j
        e, lump = f"{LG['e']}{r}", f"{LG['lump']}{r}"
        vals = {"e": f"={j}*{step}",
                "int_e": f'=IFERROR(IF(N({rate})=0,0,(N({pay})+{e})*NPER({rate}/12,-(N({pay})+{e}),N({bal}))-N({bal})),"")',
                "saved_e": f'=IF(OR({LG["int_e"]}{r}="",${LG["int_e"]}${g0}=""),"",${LG["int_e"]}${g0}-{LG["int_e"]}{r})',
                "lump": f"=N({bal})*{j}/{GRID}",
                "int_l": f'=IFERROR(IF(OR(N({rate})=0,{j}={GRID}),0,N({pay})*NPER({rate}/12,-N({pay}),N({bal})-{lump})-(N({bal})-{lump})),"")',
                "saved_l": f'=IF(OR({LG["int_l"]}{r}="",${LG["int_l"]}${g0}=""),"",${LG["int_l"]}${g0}-{LG["int_l"]}{r})'}
        for key, v in vals.items():
            cell = ws[f"{LG[key]}{r}"]
            cell.value, cell.number_format = v, MONEY2
            cell.font = Font(name=B.BODY, size=9, color=INK)

    # ---- charts
    def lines(anchor, title, keys, colors):
        ch = LineChart()
        for k in keys:
            ch.add_data(col_ref(ws, LY[k], 4, 5 + YEARS), titles_from_data=True)
        ch.set_categories(col_ref(ws, LY["year"], 5, 5 + YEARS))
        for s, (color, dash) in zip(ch.series, colors):
            s.graphicalProperties.line.solidFill = color
            s.graphicalProperties.line.width = 28000
            s.smooth = False
            if dash:
                s.graphicalProperties.line.dashStyle = "dash"
        B._axes(ch, '"$"#,##0')
        ch.x_axis.tickLblSkip = 5
        return B._finish(ch, ws, anchor, title, 17.6, 7.4)

    lines("E12", "What you still owe", ("bal0", "bal1"), (("B9C4D0", True), (NAVY, False)))
    lines("E27", "Interest paid from today", ("cum0", "cum1"), (("E2B04A", True), ("D9795D", False)))
    ch = BarChart()
    ch.type, ch.grouping, ch.overlap = "col", "stacked", 100
    for k in ("int_y", "prin_y"):
        ch.add_data(col_ref(ws, LY[k], 4, 5 + YEARS), titles_from_data=True)
    ch.set_categories(col_ref(ws, LY["year"], 5, 5 + YEARS))
    ch.series[0].graphicalProperties.solidFill, ch.series[1].graphicalProperties.solidFill = "E2B04A", MID
    B._axes(ch, '"$"#,##0')
    ch.x_axis.tickLblSkip = 5
    B._finish(ch, ws, "E42", "Where each year's payments go (with your extra)", 17.6, 7.4)
    ws.freeze_panes = "A4"
    return ws


# --------------------------------------------------------------------------- Simple View
def build_simple(wb):
    ws = page(wb, B.SIMPLE, "", "Five numbers for the month. Change the month on Start Here.", {"A": 2, "B": 30, "C": 20, "D": 22, "E": 84})
    ws["B1"] = f'={MNAME}&" "&{YEAR}&" in five numbers"'
    T = {k: AR[k]["total"] for k in B.ORDER}
    act = lambda *keys: "(" + "+".join(f"N({ann_sel(1, T[k])})" for k in keys) + ")"
    plan = lambda *keys: "(" + "+".join(f"N({ann_sel(0, T[k])})" for k in keys) + ")"
    has = f"INDEX({q(ANN)}!$B$2:$AK$2,1,3*{MNUM})>0"
    goals = ("sav", "qual", "nonq", "debt", "cc")
    everything = ("ess", "non") + goals
    net = f"N({B.nw_month(NR['net'])})"
    prev = f"IF({MNUM}=1,N({q(NW)}!$B${NR['net']}),N(INDEX({q(NW)}!$C${NR['net']}:$Z${NR['net']},1,MAX(2*{MNUM}-3,1))))"
    for c, t in zip("BCDE", ["", "Amount", "In a word", "In a sentence"]):
        head(ws, f"{c}4", t)

    def card(r, label, value, word, sentence):
        put(ws, f"B{r}", label, bold=True, size=12, color=NAVY, bg=SUB)
        put(ws, f"C{r}", f'=IF({has},{value},"")', fmt=MONEY, bold=True, size=16, align="center")
        put(ws, f"D{r}", f'=IF({has},{word},"")', bold=True, size=10, align="center")
        put(ws, f"E{r}", f'=IF({has},{sentence},"No transactions for this month yet.")', size=10, wrap=True)
        ws.row_dimensions[r].height = 44

    mt = money_text
    d_in = f"({act('income')}-{plan('income')})"
    card(5, "1. Money in", act("income"), f'IF({d_in}>=-1,"▲ On track","▼ Below plan")',
         f'IF(ABS({d_in})<1,"Right on your plan of "&{mt(plan("income"))}&".",IF({d_in}>0,"That is "&{mt(d_in)}&" more than the "&{mt(plan("income"))}&" you planned.",'
         f'"That is "&{mt("-" + d_in)}&" less than the "&{mt(plan("income"))}&" you planned."))')
    d_out = f"({plan('ess', 'non')}-{act('ess', 'non')})"
    card(6, "2. Money out (spending)", act("ess", "non"), f'IF({d_out}>=-1,"▲ On track","▼ Over plan")',
         f'IF(ABS({d_out})<1,"Right on your plan of "&{mt(plan("ess", "non"))}&".",IF({d_out}>0,"You planned "&{mt(plan("ess", "non"))}&", so you are under by "&{mt(d_out)}&".",'
         f'"You planned "&{mt(plan("ess", "non"))}&", so you are over by "&{mt("-" + d_out)}&"."))')
    d_goal = f"({act(*goals)}-{plan(*goals)})"
    card(7, "3. Put toward goals", act(*goals), f'IF({d_goal}>=-1,"▲ On track","▼ Below plan")',
         f'"Savings, investing and debt payments. You planned "&{mt(plan(*goals))}&IF({act("income")}>0,". This is "&TEXT({act(*goals)}/{act("income")},"0%")&" of the money that came in.",".")')
    left = f"({act('income')}-{act(*everything)})"
    card(8, "4. Left over", left, f'IF({left}>=0,"▲ In the black","▼ Spent more than came in")',
         f'IF({left}>=0,"After spending and goals, "&{mt(left)}&" is still unassigned. You could give it a job.","Spending and goals came to "&{mt("-" + left)}&" more than the money that came in.")')
    put(ws, "B9", "5. Net worth", bold=True, size=12, color=NAVY, bg=SUB)
    put(ws, "C9", f'=IF({net}=0,"",{net})', fmt=MONEY, bold=True, size=16, align="center")
    put(ws, "D9", f'=IF(OR({net}=0,{prev}=0),"",IF({net}>={prev},"▲ Up","▼ Down"))', bold=True, size=10, align="center")
    put(ws, "E9", f'=IF({net}=0,"Type this month\'s balances on the Net Worth tab to see this.",IF({prev}=0,"Everything you own minus everything you owe.",'
        f'IF({net}>={prev},"Up "&{mt(f"{net}-{prev}")}&" from the month before.","Down "&{mt(f"{prev}-{net}")}&" from the month before.")))', size=10, wrap=True)
    ws.row_dimensions[9].height = 44
    ws.conditional_formatting.add("D5:D9", FormulaRule(formula=['LEFT($D5,1)="▲"'], fill=fill(GOOD_BG), font=Font(color=GOOD, bold=True)))
    ws.conditional_formatting.add("D5:D9", FormulaRule(formula=['LEFT($D5,1)="▼"'], fill=fill(BAD_BG), font=Font(color=BAD, bold=True)))

    bar(ws, "B11:E11", "WHERE EACH DOLLAR THAT CAME IN WENT")
    for i, (label, keys) in enumerate((("Essentials", ("ess",)), ("Non-essentials", ("non",)), ("Goals", goals))):
        r = 12 + i
        share = f"IF({act('income')}>0,{act(*keys)}/{act('income')},0)"
        put(ws, f"B{r}", label, bold=True)
        put(ws, f"C{r}", f'=IF(AND({has},{act("income")}>0),{share},"")', fmt=PCT, align="center", bold=True)
        mput(ws, f"D{r}:E{r}", f'=IF(AND({has},{act("income")}>0),{progress_bar(share)},"")', color=MID)
    bar(ws, "B16:E16", "ONE THING TO LOOK AT")
    mput(ws, "B17:E17", f"={q(B.INSIGHTS)}!$C$5", wrap=True, size=10)
    ws.row_dimensions[17].height = 36
    mput(ws, "B18:E18", "More like this on the Insights tab.", color=MUTED, size=9, border=False)
    return ws


# --------------------------------------------------------------------------- Insights
def build_insights(wb):
    ws = page(wb, B.INSIGHTS, "", "Plain sentences about what stands out in the month chosen on Start Here. Nothing to type on this tab.",
              {"A": 2, "B": 4, "C": 30, "D": 14, "E": 14, "F": 14, "G": 48, "H": 3})
    ws["B1"] = f'="Insights · "&{MNAME}&" "&{YEAR}'
    lines = AR["ess"]["rows"] + AR["non"]["rows"]
    w0, w1 = 5, 4 + len(lines)
    K = dict(name="K", now="L", usual="M", plan="N", high="O", low="P", over="Q", ytd="R")
    wr = lambda k: f"${K[k]}${w0}:${K[k]}${w1}"
    put(ws, "K3", "Workings. Nothing to type.", color=MUTED, size=9, border=False)
    for k, t in (("name", "Category"), ("now", "This month"), ("usual", "Usual month"), ("plan", "Plan"), ("high", "Above usual"), ("low", "Below usual"), ("over", "Over plan"),
                 ("ytd", "This year")):
        head(ws, f"{K[k]}4", t)
        ws.column_dimensions[K[k]].width = 24 if k == "name" else 12
    for i, ar in enumerate(lines):
        r = w0 + i
        nm, now, usual, pl = (f"${K[k]}{r}" for k in ("name", "now", "usual", "plan"))
        tie = "ROW()/1000000"
        vals = {"name": f"={q(ANN)}!$A${ar}", "now": f'=IF({nm}="",0,N({ann_sel(1, ar)}))', "usual": f'=IF({nm}="",0,N({q(ANN)}!${YAVG}${ar}))',
                "plan": f'=IF({nm}="",0,N({ann_sel(0, ar)}))',
                "high": f'=IF(AND({nm}<>"",{usual}>=0,{now}-{usual}>25,{now}>1.25*{usual}),{now}-{usual}+{tie},0)',
                "low": f'=IF(AND({nm}<>"",{now}>=0,{usual}-{now}>25,{now}<0.75*{usual}),{usual}-{now}+{tie},0)',
                "over": f'=IF(AND({nm}<>"",{pl}>0,{now}-{pl}>10),{now}-{pl}+{tie},0)',
                "ytd": f'=IF({nm}="",0,N({q(ANN)}!${YA}${ar})+{tie})'}
        for k, v in vals.items():
            cell = ws[f"{K[k]}{r}"]
            cell.value, cell.font = v, Font(name=B.BODY, size=9, color=INK)
            if k != "name":
                cell.number_format = MONEY2
    mt = money_text
    pick = lambda score, j, col: f"INDEX({wr(col)},MATCH(LARGE({wr(score)},{j}),{wr(score)},0))"
    r = 4

    def block(title, score, count, none, sentence):
        nonlocal r
        bar(ws, f"B{r}:G{r}", title)
        r += 1
        for j in range(1, count + 1):
            put(ws, f"B{r}", j, align="center", color=MUTED, size=9)
            blank = f'"{none}"' if j == 1 else '""'
            mput(ws, f"C{r}:G{r}", f"=IF(LARGE({wr(score)},{j})<=0,{blank},{sentence(j)})", wrap=True, size=10)
            ws.row_dimensions[r].height = 22
            r += 1
        r += 1

    block("HIGHER THAN YOUR USUAL THIS MONTH", "high", 5, "Nothing stands out. Every category is close to your usual month.",
          lambda j: f'{pick("high", j, "name")}&":  "&{mt(pick("high", j, "now"))}&" this month. Your usual month is "&{mt(pick("high", j, "usual"))}&". That is "'
                    f'&{mt(pick("high", j, "now") + "-" + pick("high", j, "usual"))}&" more."')
    block("LOWER THAN YOUR USUAL THIS MONTH", "low", 3, "Nothing is much lower than usual.",
          lambda j: f'{pick("low", j, "name")}&":  "&{mt(pick("low", j, "now"))}&" this month. Your usual month is "&{mt(pick("low", j, "usual"))}&". That is "'
                    f'&{mt(pick("low", j, "usual") + "-" + pick("low", j, "now"))}&" less."')
    block("OVER PLAN THIS MONTH", "over", 5, "No category is over its plan this month.",
          lambda j: f'{pick("over", j, "name")}&":  planned "&{mt(pick("over", j, "plan"))}&", spent "&{mt(pick("over", j, "now"))}&". Over by "'
                    f'&{mt(pick("over", j, "now") + "-" + pick("over", j, "plan"))}&"."')
    spent_ytd = f"({q(ANN)}!${YA}${AR['ess']['total']}+{q(ANN)}!${YA}${AR['non']['total']})"
    block("WHERE MOST OF THIS YEAR'S SPENDING WENT", "ytd", 5, "No spending recorded yet this year.",
          lambda j: f'{pick("ytd", j, "name")}&":  "&{mt(f"LARGE({wr('ytd')},{j})")}&" so far this year. That is "&TEXT(IF({spent_ytd}=0,0,LARGE({wr("ytd")},{j})/{spent_ytd}),"0%")'
                    f'&" of everything you spent."')

    # the split against a common rule of thumb
    bar(ws, f"B{r}:G{r}", "YOUR SPLIT, NEXT TO THE 50 / 30 / 20 RULE OF THUMB")
    r += 1
    for c, t in zip("CDEFG", ["Share of income", "This month", "This year", "Rule of thumb", "In words (this year)"]):
        head(ws, f"{c}{r}", t)
    put(ws, f"B{r}", None, bg=SUB)
    r += 1
    T = {k: AR[k]["total"] for k in B.ORDER}
    inc_m, inc_y = f"N({ann_sel(1, T['income'])})", f"N({q(ANN)}!${YA}${T['income']})"
    first_split = r
    for label, keys, guide, more_is_good in (("Essentials", ("ess",), .5, False), ("Non-essentials", ("non",), .3, False),
                                             ("Saving, investing, paying down debt", ("sav", "qual", "nonq", "debt", "cc"), .2, True)):
        m = "(" + "+".join(f"N({ann_sel(1, T[k])})" for k in keys) + ")"
        y = "(" + "+".join(f"N({q(ANN)}!${YA}${T[k]})" for k in keys) + ")"
        put(ws, f"B{r}", None)
        put(ws, f"C{r}", label, bold=True, size=9)
        put(ws, f"D{r}", f'=IF({inc_m}<=0,"",{m}/{inc_m})', fmt=PCT, align="center")
        put(ws, f"E{r}", f'=IF({inc_y}<=0,"",{y}/{inc_y})', fmt=PCT, align="center", bold=True)
        put(ws, f"F{r}", guide, fmt=PCT, align="center", color=MUTED)
        up, down = ("▲", "▼") if more_is_good else ("▼", "▲")
        put(ws, f"G{r}", f'=IF(E{r}="","",IF(ABS(E{r}-F{r})<=0.03,"▲ About at the rule of thumb",IF(E{r}>F{r},"{up} "&ROUND((E{r}-F{r})*100,0)&" points above it",'
            f'"{down} "&ROUND((F{r}-E{r})*100,0)&" points below it")))', size=9, bold=True)
        r += 1
    rng = f"G{first_split}:G{r - 1}"
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT($G{first_split},1)="▲"'], fill=fill(GOOD_BG), font=Font(color=GOOD, bold=True)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT($G{first_split},1)="▼"'], fill=fill(WARN_BG), font=Font(color=WARN, bold=True)))
    mput(ws, f"B{r}:G{r + 1}", "50 / 30 / 20 is a starting point, not a rule. Housing costs alone can push essentials past 50% in an expensive area. "
         "What matters more is that the third line is not zero and grows over time.", color=MUTED, size=9, wrap=True, border=False, valign="top")
    return ws


# --------------------------------------------------------------------------- Recurring Charges
RECUR_FIRST, RECUR_ROWS = 7, 40


def build_recurring(wb, sample):
    ws = page(wb, B.RECUR, "Recurring Charges", "Bills and subscriptions that come back again and again. Type a merchant's name exactly as it appears in the Merchant column of "
              "your year tab. In Google Sheets, Home Money → Find recurring charges adds the ones that look like bills or subscriptions.",
              {"A": 2, "B": 34, "C": 13, "D": 15, "E": 15, "F": 15, "G": 15, "H": 16, "I": 40})
    a, z = RECUR_FIRST, RECUR_FIRST + RECUR_ROWS - 1
    months = f"{q(ANN)}!${YAVG}$2"
    mt = money_text
    mput(ws, "B4:I4", f'="All together these cost about "&{mt(f"SUM(F{a}:F{z})")}&" a year, which is "&{mt(f"SUM(F{a}:F{z})/12")}&" a month.   Marked Cancel: "'
         f'&{mt(f"SUMIF(H{a}:H{z},{chr(34)}Cancel{chr(34)},F{a}:F{z})")}&" a year you would get back."', bold=True, color=NAVY, size=11, bg=SUB, wrap=True)
    ws.row_dimensions[4].height = 30
    for c, t in zip("BCDEFGHI", ["Merchant", "Times charged this year", "Total this year", "Typical charge", "About per year", "Last charged", "Keep or cancel?", "Notes"]):
        head(ws, f"{c}{a - 1}", t)
    ws.row_dimensions[a - 1].height = 32
    samples = ["Wells Fargo Mortgage", "State Farm", "SoCal Edison", "Verizon", "Spectrum", "City Water", "Nelnet"] if sample else []
    out = f'{yr("G")},"<0"'
    for i in range(RECUR_ROWS):
        r = a + i
        z_ = ZEBRA if i % 2 else None
        put(ws, f"B{r}", samples[i] if i < len(samples) else None, inp=True, bold=True, size=9)
        put(ws, f"C{r}", f'=IF($B{r}="","",COUNTIFS({yr("B")},$B{r},{out}))', fmt="0", align="center", size=9, bg=z_)
        put(ws, f"D{r}", f'=IF($B{r}="","",-SUMIFS({yr("G")},{yr("B")},$B{r},{out}))', fmt=MONEY, size=9, bg=z_)
        put(ws, f"E{r}", f'=IF(N($C{r})=0,"",D{r}/C{r})', fmt=MONEY, size=9, bg=z_)
        put(ws, f"F{r}", f'=IF(OR($B{r}="",N({months})=0),"",D{r}/{months}*12)', fmt=MONEY, size=9, bold=True, bg=z_)
        put(ws, f"G{r}", f'=IF(N($C{r})=0,"",SUMPRODUCT(MAX(({yr("B")}=$B{r})*({yr("G")}<0)*{yr("A")})))', fmt="mmm d, yyyy", size=9, align="center", bg=z_)
        put(ws, f"H{r}", None, inp=True, size=9, align="center")
        put(ws, f"I{r}", None, inp=True, size=9)
    dropdown(ws, f"H{a}:H{z}", "Keep,Cancel,Look into")
    ws.conditional_formatting.add(f"H{a}:H{z}", FormulaRule(formula=[f'$H{a}="Cancel"'], fill=fill(BAD_BG), font=Font(color=BAD, bold=True)))
    ws.conditional_formatting.add(f"H{a}:H{z}", FormulaRule(formula=[f'$H{a}="Look into"'], fill=fill(WARN_BG), font=Font(color=WARN, bold=True)))
    ws.freeze_panes = f"A{a}"
    return ws


# --------------------------------------------------------------------------- Wishlist
WISH_FIRST, WISH_ROWS = 7, 20


def build_wishlist(wb, sample):
    ws = page(wb, B.WISH, "Wishlist", "Things you want to buy or pay for. Give each a cost and, if you can, a date. The tab works out what to set aside each month.",
              {"A": 2, "B": 32, "C": 14, "D": 16, "E": 14, "F": 14, "G": 12, "H": 16, "I": 30, "J": 34})
    a, z = WISH_FIRST, WISH_FIRST + WISH_ROWS - 1
    mt = money_text
    mput(ws, "B4:J4", f'=IF(COUNTA(B{a}:B{z})=0,"Add your first item below.",IF(SUM(H{a}:H{z})=0,"Give an item a date to see what to set aside for it each month.   ","To get every dated item by its date, set aside "&{mt(f"SUM(H{a}:H{z})")}&" a month in total.   ")&"'
         f'Items with no date yet add up to "&{mt(f"SUMIF(D{a}:D{z},{chr(34)}{chr(34)},F{a}:F{z})")}&".")', bold=True, color=NAVY, size=11, bg=SUB, wrap=True)
    ws.row_dimensions[4].height = 30
    for c, t in zip("BCDEFGHIJ", ["Item", "Cost", "Date wanted", "Saved so far", "Still needed", "Months left", "Set aside per month", "Progress", "Notes"]):
        head(ws, f"{c}{a - 1}", t)
    ws.row_dimensions[a - 1].height = 32
    samples = [("New couch", 1800, date(2027, 6, 1), 600), ("Fence repair", 4000, date(2027, 9, 1), 0), ("Espresso machine", 800, None, 150)] if sample else []
    for i in range(WISH_ROWS):
        r = a + i
        s = samples[i] if i < len(samples) else (None,) * 4
        put(ws, f"B{r}", s[0], inp=True, bold=True, size=9)
        put(ws, f"C{r}", s[1], inp=True, fmt=MONEY, size=9, exact=True)
        put(ws, f"D{r}", s[2], inp=True, fmt="mmm yyyy", size=9, align="center")
        put(ws, f"E{r}", s[3], inp=True, fmt=MONEY, size=9, exact=True)
        put(ws, f"F{r}", f'=IF($B{r}="","",MAX(0,N(C{r})-N(E{r})))', fmt=MONEY, size=9, bg=ZEBRA)
        put(ws, f"G{r}", f'=IF(OR($B{r}="",D{r}=""),"",MAX(1,(YEAR(D{r})-YEAR(TODAY()))*12+MONTH(D{r})-MONTH(TODAY())))', fmt="0", size=9, align="center", bg=ZEBRA)
        put(ws, f"H{r}", f'=IF(G{r}="","",F{r}/G{r})', fmt=MONEY, size=9, bold=True, bg=ZEBRA)
        put(ws, f"I{r}", f'=IF(OR($B{r}="",N(C{r})=0),"",{progress_bar(f"N(E{r})/C{r}")})', size=9, color=MID)
        put(ws, f"J{r}", None, inp=True, size=9)
    put(ws, f"B{z + 1}", "Total", bold=True, bg=SUB, color=NAVY, size=9)
    for c in "CEFH":
        put(ws, f"{c}{z + 1}", f"=SUM({c}{a}:{c}{z})", fmt=MONEY, bold=True, bg=SUB, color=NAVY, size=9)
    for c in "DGIJ":
        put(ws, f"{c}{z + 1}", None, bg=SUB)
    ws.freeze_panes = f"A{a}"
    return ws


# --------------------------------------------------------------------------- Tax Check
TAX_STATUS = ["Married filing jointly", "Single", "Head of household"]
# 2026 federal figures as best known when this was written. They change every year: check them against irs.gov each January.
TAX_YEAR = 2026
TAX_STD = [32200, 16100, 24150]
TAX_RATES = [.10, .12, .22, .24, .32, .35, .37]
TAX_FROM = [[0, 24800, 100800, 211400, 403550, 512450, 768700], [0, 12400, 50400, 105700, 201775, 256225, 640600], [0, 17700, 67450, 105700, 201750, 256200, 640600]]
TAX_MISC = [("Social Security wage limit", 184500, MONEY), ("Most state and local tax you can deduct", 40400, MONEY), ("Child tax credit, per child", 2200, MONEY)]
TX = {"status": 5, "kids": 6, "wages": 7, "pretax": 8, "profit": 9, "other": 10, "withheld": 11, "est": 12, "mortint": 15, "charity": 16, "salt": 17, "item": 18, "std": 19,
      "ded": 20, "se": 23, "agi": 24, "qbi_on": 25, "qbi": 26, "taxable": 27, "tax": 28, "credit": 29, "total": 30, "paid": 31, "result": 33}


def build_tax(wb, sample):
    ws = page(wb, B.TAX, "Tax Check", "A rough guess at your federal income tax for the year, so April holds no surprise. It is not tax advice. It leaves out state tax, "
              "investment income rates, other credits and many special rules. Use it to decide whether to look closer, not to file.",
              {"A": 2, "B": 50, "C": 22, "D": 78, "E": 3, "F": 40, "G": 14, "H": 14, "I": 14, "J": 14, "K": 14})
    c = lambda k: f"$C${TX[k]}"
    per = lambda key, col: f"N({sd(key, col)})*N({sd('periods', col)})"
    emp = lambda col: f'({sd("paid", col)}<>"{PAID[1]}")'
    both = lambda expr: "(" + "+".join(expr(col) for col in "CD") + ")"

    # ---- year figures (right side)
    bar(ws, "F4:K4", "YEAR FIGURES. CHECK THESE EACH JANUARY")
    put(ws, "F5", "Tax year these are for", bold=True, size=9)
    put(ws, "G5", TAX_YEAR, inp=True, fmt="0", align="center")
    for i, t in enumerate(["", "Tax rate"] + TAX_STATUS + ["Used"]):
        head(ws, f"{L(6 + i)}7", t)
    ws.row_dimensions[7].height = 32
    idx = "$K$17"
    put(ws, "F8", "Standard deduction", bold=True, size=9)
    put(ws, "G8", None, bg=SUB)
    for j, v in enumerate(TAX_STD):
        put(ws, f"{L(8 + j)}8", v, inp=True, fmt=MONEY)
    put(ws, "K8", f"=INDEX($H8:$J8,1,{idx})", fmt=MONEY, bg=ZEBRA, bold=True)
    for i, rate in enumerate(TAX_RATES):
        r = 9 + i
        put(ws, f"F{r}", "Taxable income from" if i == 0 else None, bold=True, size=9)
        put(ws, f"G{r}", rate, inp=True, fmt=PCT, align="center")
        for j in range(3):
            put(ws, f"{L(8 + j)}{r}", TAX_FROM[j][i], inp=True, fmt=MONEY)
        put(ws, f"K{r}", f"=INDEX($H{r}:$J{r},1,{idx})", fmt=MONEY, bg=ZEBRA)
        ws[f"L{r}"] = f"=G{r}" if i == 0 else f"=G{r}-G{r - 1}"        # the step up in rate at this line
    b0, b1 = 9, 8 + len(TAX_RATES)
    put(ws, "F17", "Column used for your filing status", size=9, color=MUTED)
    put(ws, "K17", f"=IFERROR(MATCH({c('status')},$H$7:$J$7,0),1)", fmt="0", align="center", color=MUTED)
    misc = {}
    for i, (label, v, fmt) in enumerate(TAX_MISC):
        put(ws, f"F{19 + i}", label, bold=True, size=9)
        put(ws, f"G{19 + i}", v, inp=True, fmt=fmt)
        misc[i] = f"$G${19 + i}"
    ss_cap, salt_cap, child = misc[0], misc[1], misc[2]
    mput(ws, "F23:K25", "These are the 2026 figures as best known when this workbook was made. The IRS changes them every year, so check them against irs.gov "
         "before relying on the result.", color=MUTED, size=9, wrap=True, border=False, valign="top")
    ws.column_dimensions["L"].hidden = True

    def line(key, label, formula, note, fmt=MONEY, typed=False, strong=False):
        r = TX[key]
        put(ws, f"B{r}", label, bold=True, size=9, bg=SUB if strong else None, color=NAVY if strong else INK)
        put(ws, f"C{r}", formula, fmt=fmt, inp=typed, align="right", bold=strong, bg=None if typed else (SUB if strong else ZEBRA), color=NAVY if strong else INK)
        put(ws, f"D{r}", note, color=MUTED, size=9, wrap=True)

    bar(ws, "B4:D4", "1. WHAT COMES IN AND WHAT HAS BEEN PAID")
    line("status", "Filing status", f'=IF({sd("status")}="","{TAX_STATUS[0]}",{sd("status")})', "From My Details.", fmt=None)
    line("kids", "Children under 17", f"=N({sd('kids')})", "From My Details.", fmt="0")
    line("wages", "Wages for the year", "=" + both(lambda col: f"{emp(col)}*{per('gross', col)}"), "Gross pay × paychecks per year, for everyone paid as an employee.")
    line("pretax", "Taken out before tax (insurance, HSA, retirement)",
         "=" + both(lambda col: f"{emp(col)}*(" + "+".join(per(k, col) for k in ("medical", "dental", "vision", "hsa", "retire")) + ")"),
         "Assumes these come out before tax, which is the usual case. A Roth 401k does not.")
    line("profit", "Business profit for the year (self-employed)", "=" + both(lambda col: f"(1-{emp(col)})*{per('gross', col)}"),
         "Starts as the self-employed pay from My Details. Type over it with income minus business expenses if you know it.", typed=True)
    line("other", "Other income (interest and similar)", 0, "Type a yearly amount if it matters.", typed=True)
    line("withheld", "Federal tax taken out of paychecks", "=" + both(lambda col: per("fed", col)), "Federal income tax per paycheck × paychecks per year.")
    line("est", "Estimated tax payments made this year", 0, "Quarterly payments sent to the IRS, if any.", typed=True)

    bar(ws, "B14:D14", "2. DEDUCTIONS")
    bal, rate, pay, asof = sd("bal"), sd("rate"), sd("pay"), sd("asof")
    i12 = f"({rate}/12)"
    bal12 = f"IF({rate}=0,{bal}-{pay}*12,{bal}*(1+{i12})^12-{pay}*((1+{i12})^12-1)/{i12})"
    line("mortint", "Home loan interest, next 12 months", f'=IF(OR({bal}="",{rate}="",{pay}=""),0,MAX(0,ROUND(12*{pay}-({bal}-MAX(0,{bal12})),0)))',
         "Worked out from the loan on My Details. Type over it with the figure from your lender's Form 1098 if you have it.", typed=True)
    line("charity", "Charity given this year", f'=SUMIF({q(ANN)}!$A$5:$A${AR["rem"]},"Charity",{q(ANN)}!${YA}$5:${YA}${AR["rem"]})',
         "So far this year, from a category named Charity. Type over it to include the rest of the year.", typed=True)
    line("salt", "State and local taxes (limited)",
         "=MIN(" + salt_cap + "," + both(lambda col: per("state", col) + "+" + per("sdi", col)) + f"+N({sd('proptax')}))", "State tax from paychecks plus property tax, up to the yearly limit.")
    line("item", "Itemised deductions, added up", f"={c('mortint')}+{c('charity')}+{c('salt')}", "")
    line("std", "Standard deduction", "=$K$8", "For your filing status.")
    line("ded", "Deduction used (the larger one)", f"=MAX({c('item')},{c('std')})",
         f'=IF({c("item")}>{c("std")},"Itemising beats the standard deduction by "&TEXT({c("item")}-{c("std")},"$#,##0")&". Keep your receipts and Form 1098.",'
         f'"The standard deduction is larger by "&TEXT({c("std")}-{c("item")},"$#,##0")&", so itemising would not help.")', strong=True)

    bar(ws, "B22:D22", "3. THE ESTIMATE")
    se_base = f"(0.9235*{c('profit')})"
    line("se", "Self-employment tax", f"=IF({c('profit')}<=0,0,ROUND(0.124*MIN({se_base},{ss_cap})+0.029*{se_base},0))",
         "Social Security and Medicare on business profit, since no employer pays them for you.")
    line("agi", "Income before deductions", f"={c('wages')}-{c('pretax')}+{c('profit')}+{c('other')}-{c('se')}/2", "Wages minus pre-tax items, plus profit and other income, minus half the line above.")
    line("qbi_on", "Use the 20% business income deduction?", "Yes", "Most self-employed people under a high income limit qualify. Say No if a tax preparer told you otherwise.", fmt=None, typed=True)
    dropdown(ws, f"C{TX['qbi_on']}", "Yes,No")
    line("qbi", "Business income deduction", f'=IF(OR({c("qbi_on")}<>"Yes",{c("profit")}<=0),0,ROUND(MIN(0.2*({c("profit")}-{c("se")}/2),0.2*MAX(0,{c("agi")}-{c("ded")})),0))', "")
    line("taxable", "Taxable income", f"=MAX(0,{c('agi')}-{c('ded')}-{c('qbi')})", "")
    t = c("taxable")
    line("tax", "Income tax", f"=ROUND(SUMPRODUCT(({t}>$K${b0}:$K${b1})*({t}-$K${b0}:$K${b1})*$L${b0}:$L${b1}),0)", "From the rate table on the right.")
    line("credit", "Child tax credit", f"=MIN({c('tax')},{c('kids')}*{child})", "Simplified: it ignores the income limits and the refundable part.")
    line("total", "Total federal tax for the year", f"={c('tax')}-{c('credit')}+{c('se')}", "", strong=True)
    line("paid", "Already paid", f"={c('withheld')}+{c('est')}", "Taken from paychecks plus estimated payments.", strong=True)
    r = TX["result"]
    res = f"({c('paid')}-{c('total')})"
    put(ws, f"B{r}", f'=IF({c("wages")}+{c("profit")}=0,"Fill in My Details to see an estimate",IF({res}>=0,"Likely refund, about","You may owe, about"))', bold=True, size=13, color=NAVY, bg=SUB)
    put(ws, f"C{r}", f'=IF({c("wages")}+{c("profit")}=0,"",ABS({res}))', fmt=MONEY, bold=True, size=16, align="center")
    put(ws, f"D{r}", f'=IF({c("wages")}+{c("profit")}=0,"",IF({res}>=0,"▲ Refund","▼ Owe"))', bold=True, size=11)
    ws.row_dimensions[r].height = 40
    ws.conditional_formatting.add(f"C{r}:D{r}", FormulaRule(formula=[f'LEFT($D${r},1)="▲"'], fill=fill(GOOD_BG), font=Font(color=GOOD, bold=True)))
    ws.conditional_formatting.add(f"C{r}:D{r}", FormulaRule(formula=[f'LEFT($D${r},1)="▼"'], fill=fill(BAD_BG), font=Font(color=BAD, bold=True)))

    bar(ws, f"B{r + 2}:D{r + 2}", "4. WHAT YOU COULD DO ABOUT IT")
    checks = "MAX(1," + both(lambda col: f"{emp(col)}*N({sd('periods', col)})") + ")"
    income = f"({c('wages')}+{c('profit')}+{c('other')})"
    advice = [
        f'=IF({income}=0,"",IF({res}>600,"A refund of "&TEXT({res},"$#,##0")&" means about "&TEXT({res}/12,"$#,##0")&" a month was held back from your pay all year. '
        f'You could give your employer a new W-4 so each paycheck is about "&TEXT({res}/{checks},"$#,##0")&" bigger, and send that to savings or debt as it arrives. '
        f'Aim for a small refund rather than zero, to leave room for error.",'
        f'IF({res}<-1000,"Owing more than $1,000 can bring an IRS underpayment penalty. Two ways to avoid it: have about "&TEXT(-{res}/{checks},"$#,##0")'
        f'&" more held back from each paycheck, or send the IRS about "&TEXT(-{res}/4,"$#,##0")&" each quarter as an estimated payment.",'
        f'"You are close to even. No change needed.")))',
        f'=IF({c("profit")}<=0,"","Business income has no tax taken out. Your federal tax comes to about "&TEXT({c("total")}/{income},"0%")&" of your income, '
        f'so moving that share of each business deposit into a separate savings account keeps tax time calm. This does not include state tax.")',
        f'=IF({income}=0,"","This estimate is only as good as the yellow cells here and on My Details. If the result is large either way, a tax preparer or the IRS '
        f'Tax Withholding Estimator can confirm it before you change anything.")']
    for i, f in enumerate(advice):
        rr = r + 3 + i
        mput(ws, f"B{rr}:D{rr}", f, wrap=True, size=10, valign="top")
        ws.row_dimensions[rr].height = 52
    ws.freeze_panes = "A4"
    return ws


# --------------------------------------------------------------------------- Money Habits
ORDER_OF_MONEY = [
    ("A starter cushion", "One month of essentials in a savings account, so a surprise bill does not go on a card."),
    ("The full employer match", "If your job matches retirement contributions, contribute enough to get all of it. It is part of your pay."),
    ("High-interest debt", "Pay off credit cards and anything above roughly 8% interest, highest rate first. See Debt Payoff Log."),
    ("A full emergency fund", "Three to six months of spending in savings. Closer to six if income is uneven or one person earns it all."),
    ("Retirement", "Work toward about 15% of income going into retirement accounts, counting any match."),
    ("Known big costs", "Set money aside monthly for the Wishlist and for Bills at a Glance, so they are paid for before they arrive."),
    ("Everything after that", "Extra on the mortgage, other investing, or goals of your own. The Loan Payoff tab shows what extra payments do."),
]
MISTAKES = [
    ("Not knowing where the money goes", "Small charges add up unseen.", "Read Simple View once a month. It takes two minutes."),
    ("Budgeting for a perfect month", "A plan with no room for birthdays or car repairs fails by week three.", "List the irregular costs in Bills at a Glance and plan for them monthly."),
    ("Carrying a credit card balance", "At 20% or more, interest outruns almost any investment.", "Put spare money on the highest-rate card first. Debt Payoff Log tracks it."),
    ("No emergency fund", "Every surprise becomes new debt.", "Start with one month of essentials. Add a savings goal on Categories + Goals."),
    ("Leaving the employer match unclaimed", "It is free money that most people never get back later.", "Raise your contribution to the match level. Record it on My Details."),
    ("Waiting to invest", "Money invested in your twenties and thirties has the longest time to grow.", "Start small and automatic. Raise the amount with each pay rise."),
    ("Spending every raise", "Costs rise to meet income, so saving never starts.", "When pay goes up, send half of the increase to goals before you see it."),
    ("Subscriptions on autopilot", "Unused services quietly cost hundreds a year.", "Go through Recurring Charges twice a year and mark what to cancel."),
    ("A large tax refund every year", "It is your own money, lent to the government at no interest.", "Tax Check shows how much more each paycheck could be."),
    ("Buying more house or car than the budget holds", "Large fixed payments leave no room for anything else.", "Insights shows your essentials share. Keep it from creeping up."),
]


def build_habits(wb):
    ws = page(wb, B.HABITS, "Money Habits", "General good practice that fits most households. It is not advice for your exact situation. Tick things off as they become true for you.",
              {"A": 2, "B": 5, "C": 36, "D": 52, "E": 60})
    T = {k: AR[k]["total"] for k in B.ORDER}
    spend = f"(N({q(ANN)}!${YAVG}${T['ess']})+N({q(ANN)}!${YAVG}${T['non']}))"
    cash = f"N({B.nw_month(NR['cash']['total'])})"
    inc = f"N({q(ANN)}!${YA}${T['income']})"
    goals = "(" + "+".join(f"N({q(ANN)}!${YA}${T[k]})" for k in ("sav", "qual", "nonq", "debt", "cc")) + ")"
    cards = f"N({B.nw_month(NR['ccd']['total'])})"
    bar(ws, "B4:E4", "YOUR NUMBERS RIGHT NOW")
    facts = [("Months of spending you could cover from cash",
              f'=IF(OR({spend}=0,{cash}=0),"",{cash}/{spend})', "0.0",
              f'=IF(OR({spend}=0,{cash}=0),"Needs balances on Net Worth and a few months of transactions.",IF({cash}/{spend}>=3,"▲ At or above the three-month mark.",'
              f'"▼ Below three months. Building this is usually the first goal."))'),
             ("Share of this year's income that went to goals", f'=IF({inc}<=0,"",{goals}/{inc})', PCT,
              f'=IF({inc}<=0,"",IF({goals}/{inc}>=0.2,"▲ At or above 20%.",IF({goals}=0,"▼ Nothing is recorded as savings, investing or debt payoff. If you do save, give those moves their own category.",'
              f'"▼ Below the 20% rule of thumb.")))'),
             ("Credit card balances at the end of the month", f'=IF({cards}=0,"",{cards})', MONEY,
              f'=IF({cards}=0,"▲ None recorded.","If this is paid in full each month it costs nothing. If any of it carries over, it is the first debt to clear.")')]
    for i, (label, f, fmt, words) in enumerate(facts):
        r = 5 + i
        mput(ws, f"B{r}:C{r}", label, bold=True, size=9)
        put(ws, f"D{r}", f, fmt=fmt, bold=True, size=12, align="center")
        put(ws, f"E{r}", words, size=9, wrap=True)
        ws.row_dimensions[r].height = 34
    ws.conditional_formatting.add("E5:E7", FormulaRule(formula=['LEFT($E5,1)="▲"'], font=Font(color=GOOD, bold=True)))
    ws.conditional_formatting.add("E5:E7", FormulaRule(formula=['LEFT($E5,1)="▼"'], font=Font(color=BAD, bold=True)))

    r = 9
    bar(ws, f"B{r}:E{r}", "A SENSIBLE ORDER FOR SPARE MONEY")
    r += 1
    for c, t in zip("BCDE", ["Done", "Step", "What it means", "Your notes"]):
        head(ws, f"{c}{r}", t)
    for i, (step, what) in enumerate(ORDER_OF_MONEY):
        rr = r + 1 + i
        put(ws, f"B{rr}", "☐", inp=True, align="center", size=11)
        dropdown(ws, f"B{rr}", "☐,☑")
        put(ws, f"C{rr}", f"{i + 1}.  {step}", bold=True, size=10)
        put(ws, f"D{rr}", what, size=9, wrap=True)
        put(ws, f"E{rr}", None, inp=True, size=9, wrap=True)
        ws.row_dimensions[rr].height = 40
    r += len(ORDER_OF_MONEY) + 2
    bar(ws, f"B{r}:E{r}", "TEN COMMON MONEY MISTAKES, AND THE FIX")
    r += 1
    for c, t in zip("BCDE", ["", "The mistake", "Why it hurts", "The fix, and where this workbook helps"]):
        head(ws, f"{c}{r}", t)
    for i, (mistake, why, fix) in enumerate(MISTAKES):
        rr = r + 1 + i
        z = ZEBRA if i % 2 else None
        put(ws, f"B{rr}", i + 1, align="center", color=MUTED, size=9, bg=z)
        put(ws, f"C{rr}", mistake, bold=True, size=10, wrap=True, bg=z)
        put(ws, f"D{rr}", why, size=9, wrap=True, bg=z)
        put(ws, f"E{rr}", fix, size=9, wrap=True, bg=z)
        ws.row_dimensions[rr].height = 34
    return ws
