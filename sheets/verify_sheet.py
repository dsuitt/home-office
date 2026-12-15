"""Checks the workbook's formulas against totals computed independently in Python.

    python3 sheets/verify_sheet.py

Builds the sample workbook for several year/month selections, recalculates each with LibreOffice
(headless), and compares what the formulas show with sums taken straight from the sample rows.
"""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).parent))
import build_sheet as B
import more_tabs as T


def recalc(src: Path, outdir: Path) -> Path:
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(outdir), str(src)],
                   check=True, capture_output=True, timeout=600)
    return outdir / src.name


def expected(rows, year):
    """{(category, month): signed sum} for one year of sample rows."""
    out = defaultdict(float)
    for d, _m, cat, _a, _raw, _n, amt, _t in rows:
        if d.year == year:
            out[(cat, d.month)] += amt
    return out


def errors(wb, tag):
    """No formula anywhere may end in an error."""
    return [f"{tag} {ws.title}!{c.coordinate} = {c.value}" for ws in wb for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]


def schedule(bal, rate, pay, extra=0.0, lump=0.0):
    """Months to pay off and total interest, month by month, the way the Loan Payoff tab does it."""
    n = interest = 0
    while bal > 0 and n < 480:
        i = round(bal * rate / 12, 2)
        paid = min(pay + extra + (lump if n == 0 else 0), bal + i)
        bal = round(bal + i - paid, 2)
        interest += i
        n += 1
    return n, interest


def check_loan(wb, near, problems):
    h = T.SAMPLE_HOME
    n = (h["end"].year - h["asof"].year) * 12 + h["end"].month - h["asof"].month
    r = h["rate"] / 12
    pay = h["bal"] * r / (1 - (1 + r) ** -n)
    loan = wb[B.LOAN]
    near("Loan payment", loan["C9"].value, pay)
    (n0, i0), (n1, i1) = schedule(h["bal"], h["rate"], pay), schedule(h["bal"], h["rate"], pay, 200)
    near("Loan interest saved", loan["E6"].value, i0 - i1)
    near("Loan payments left", loan["K10"].value, n1)
    near("Loan interest, no extra", loan["G10"].value, i0)
    if loan["G6"].value != f"{(n0 - n1) // 12} years {(n0 - n1) % 12} months":
        problems.append(f"Loan sooner-by text is {loan['G6'].value!r} for {n0 - n1} months")
    # work backwards: each answer, fed back in, must reach its goal
    months, _ = schedule(h["bal"], h["rate"], pay, extra=loan["C22"].value)
    if abs(months - (n0 - 60)) > 1:
        problems.append(f"Loan: extra {loan['C22'].value} a month ends in {months} months, wanted {n0 - 60}")
    months, _ = schedule(h["bal"], h["rate"], pay, lump=loan["C23"].value)
    if abs(months - (n0 - 60)) > 1:
        problems.append(f"Loan: lump {loan['C23'].value} ends in {months} months, wanted {n0 - 60}")
    for cell, kw in (("C26", "extra"), ("C27", "lump")):
        got = i0 - schedule(h["bal"], h["rate"], pay, **{kw: loan[cell].value})[1]
        if not 50000 * 0.98 <= got <= 50000 * 1.03:          # "about": the lookup uses a formula, the check goes month by month
            problems.append(f"Loan: {kw} {loan[cell].value} saves {got:.0f} interest, wanted a little over 50,000")
    # Net Worth's mortgage estimate for the month after the "as of" date
    k = 1
    est = h["bal"] * (1 + r) ** k - pay * ((1 + r) ** k - 1) / r
    near("Net Worth mortgage estimate (Nov)", wb[B.NW][f"{B.vc(10)}{B.NR['debt']['rows'][0]}"].value or est, est)
    return pay


def check_tax(wb, near, pay):
    p, h = T.SAMPLE_PAY["C"], T.SAMPLE_HOME
    wages, pretax = p["gross"] * p["periods"], sum(p[k] for k in ("medical", "dental", "vision", "hsa", "retire")) * p["periods"]
    profit = T.SAMPLE_PAY["D"]["gross"] * T.SAMPLE_PAY["D"]["periods"]
    r = h["rate"] / 12
    bal12 = h["bal"] * (1 + r) ** 12 - pay * ((1 + r) ** 12 - 1) / r
    mortint = round(12 * pay - (h["bal"] - bal12))
    item = mortint + min(T.TAX_MISC[1][1], p["state"] * p["periods"] + h["proptax"])
    ded = max(item, T.TAX_STD[0])
    se = round(.124 * min(.9235 * profit, T.TAX_MISC[0][1]) + .029 * .9235 * profit)
    agi = wages - pretax + profit - se / 2
    qbi = round(min(.2 * (profit - se / 2), .2 * max(0, agi - ded)))
    taxable = max(0, agi - ded - qbi)
    lows, tax, prev = T.TAX_FROM[0], 0.0, 0.0
    for low, rate in zip(lows, T.TAX_RATES):
        tax += max(0, taxable - low) * (rate - prev)
        prev = rate
    total = round(tax) + se
    tx = wb[B.TAX]
    near("Tax: deduction used", tx[f"C{T.TX['ded']}"].value, ded)
    near("Tax: taxable income", tx[f"C{T.TX['taxable']}"].value, taxable)
    near("Tax: total", tx[f"C{T.TX['total']}"].value, total)
    near("Tax: result", tx[f"C{T.TX['result']}"].value, abs(p["fed"] * p["periods"] - total))


def check(year: int, month: int, tmp: Path, style: str = B.STYLES[1]) -> list[str]:
    src = tmp / f"y{year}m{month}{style[:1]}.xlsx"
    data = B.build(src)
    wb = load_workbook(src)
    wb[B.S]["C4"], wb[B.S]["C5"], wb[B.S]["C6"] = year, B.MONTHS[month - 1], style
    wb.save(src)
    wb = load_workbook(recalc(src, tmp / "out"), data_only=True)
    exp, problems = expected(data[year], year), errors(wb, f"{year}-{month:02d}")
    if style != B.STYLES[1]:                           # rounded display: the summary tabs round, the Annual tab stays exact
        income = sum(v for (c, m), v in exp.items() if m == month and c in B.STARTERS["income"])
        digits = -1 if style == B.STYLES[2] else 0
        for name, cell in ((B.MON[month - 1], "B5"), (B.SIMPLE, "C5")):
            got = wb[name][cell].value
            if got != round(income, digits):
                problems.append(f"{style}: {name}!{cell} shows {got!r}, expected {round(income, digits)}")
        return problems

    def near(label, got, want):
        if got in (None, ""):
            got = 0
        if not isinstance(got, (int, float)) or abs(got - want) > 0.011:
            problems.append(f"{year}-{month:02d} {label}: sheet shows {got!r}, expected {want:.2f}")

    ann, cat = wb[B.ANN], wb[B.CAT]
    months_with_data = {m for (_c, m) in exp}
    tot = defaultdict(float)                       # (list, month) -> actual
    for key in B.ORDER:
        sign = 1 if key == "income" else -1
        for i, r in enumerate(B.AR[key]["rows"]):
            name = cat[f"{B.CP[key][0]}{B.crow(key, i)}"].value
            if not name:
                continue
            ytd = 0.0
            for m in range(1, 13):
                want = sign * exp.get((name, m), 0.0)
                got = ann[f"{B.L(B.PCOL[m - 1] + 1)}{r}"].value
                if m in months_with_data:
                    near(f"Annual {name} {B.MON[m - 1]}", got, want)
                    tot[(key, m)] += want
                    ytd += want
                elif got not in (None, ""):
                    problems.append(f"{year} Annual {name} {B.MON[m - 1]} should be blank, shows {got!r}")
            near(f"Annual {name} year", ann[f"{B.YA}{r}"].value, ytd)
        for m in months_with_data:
            near(f"Annual {key} total {B.MON[m - 1]}", ann[f"{B.L(B.PCOL[m - 1] + 1)}{B.AR[key]['total']}"].value, tot[(key, m)])
    year_tot = lambda *keys: sum(v for (k, _m), v in tot.items() if k in keys)
    for m in months_with_data:
        a = B.L(B.PCOL[m - 1] + 1)
        near(f"Annual total expenses {B.MON[m - 1]}", ann[f"{a}{B.AR['exp']}"].value, tot[("ess", m)] + tot[("non", m)])
        near(f"Annual amount remaining {B.MON[m - 1]}", ann[f"{a}{B.AR['rem']}"].value, tot[("income", m)] - sum(tot[(k, m)] for k in B.ORDER[1:]))

    # the month tab for the chosen month
    rev = wb[B.MON[month - 1]]
    v = {k: tot[(k, month)] for k in B.ORDER}
    for cell, k in (("B5", "income"), ("C5", "ess"), ("F5", "non"), ("B8", "sav"), ("C8", "qual"), ("F8", "nonq"), ("B11", "debt"), ("C11", "cc")):
        near(f"{rev.title} tile {k}", rev[cell].value, v[k])
    end = 16 + B.SLOTS["ess"]
    rate = 16 + max(B.SLOTS["ess"], B.SLOTS["non"]) + 3
    near(f"{rev.title} essentials table", rev[f"C{end}"].value, v["ess"])
    near(f"{rev.title} non-essentials table", rev[f"G{16 + B.SLOTS['non']}"].value, v["non"])
    for i, k in enumerate(("sav", "qual", "nonq", "debt", "cc")):
        near(f"{rev.title} goals table {k}", rev[f"{B.L(11 + 2 * i)}26"].value, v[k])
    if v["income"]:
        near(f"{rev.title} spend rate", rev[f"B{rate}"].value, (v["ess"] + v["non"]) / v["income"])
        near(f"{rev.title} save rate", rev[f"C{rate}"].value, (v["sav"] + v["qual"] + v["nonq"]) / v["income"])
    spend = sorted((-exp.get((n, month), 0.0) for k in ("ess", "non") for n in B.STARTERS[k]), reverse=True)
    answer = str(rev[f"Y{20 + len(B.STEP1)}"].value or "")
    for i in range(3):
        if spend[i] > 0 and f"${spend[i]:,.0f}" not in answer:
            problems.append(f"{rev.title} top three: {answer!r} lacks ${spend[i]:,.0f}")
    net_worth = wb[B.NW][f"{B.vc(month - 1)}{B.NR['net']}"].value or 0
    near(f"{rev.title} net worth tile", rev["F11"].value, net_worth)

    # Dashboard Summary
    dash = wb[B.DASH]
    near("Dashboard income YTD", dash["E3"].value, year_tot("income"))
    near("Dashboard income table total", dash["M19"].value, year_tot("income"))
    near("Dashboard expenses YTD", dash["E40"].value, year_tot("ess", "non"))
    near("Dashboard saved YTD", dash["X3"].value, year_tot("sav"))
    near("Dashboard essentials table", dash[f"D{59 + B.SLOTS['ess']}"].value, year_tot("ess"))
    near("Dashboard non-essentials table", dash[f"H{59 + B.SLOTS['non']}"].value, year_tot("non"))
    near("Dashboard debt paid", dash[f"Y{42 + B.SLOTS['debt'] + 1 + B.SLOTS['cc'] + 1}"].value, year_tot("debt", "cc"))
    near("Dashboard year in review: invested", dash["AE46"].value, year_tot("qual", "nonq"))
    near("Dashboard monthly net worth", dash["AK48"].value, net_worth)
    for m in months_with_data:
        near(f"Dashboard {B.MON[m - 1]} income", dash[f"M{6 + m}"].value, tot[("income", m)])
        near(f"Chart data {B.MON[m - 1]} expenses", wb[B.DATA][f"C{1 + m}"].value, tot[("ess", m)] + tot[("non", m)])

    # goal progress tabs
    near("Savings YTD", wb[B.SAVT][f"D{B.PROG['sav']['total']}"].value, year_tot("sav"))
    near("Debt YTD", wb[B.DEBT][f"D{B.PROG['debt']['total']}"].value, year_tot("debt"))

    # Simple View: the five numbers for the chosen month
    simple = wb[B.SIMPLE]
    if month in months_with_data:
        goals = sum(v[k] for k in ("sav", "qual", "nonq", "debt", "cc"))
        near("Simple money in", simple["C5"].value, v["income"])
        near("Simple money out", simple["C6"].value, v["ess"] + v["non"])
        near("Simple goals", simple["C7"].value, goals)
        near("Simple left over", simple["C8"].value, v["income"] - v["ess"] - v["non"] - goals)
    near("Simple net worth", simple["C9"].value, net_worth)

    # Bills at a Glance: the year box adds up both blocks
    snap = wb[B.SNAP]
    near("Bills at a Glance year total", snap["Z17"].value, 165 + 250 + 840 + 65 + 840 + 200 + 139 + 120 + 4200 + 150 + 80 + 600 + 150 + 800)

    # Recurring Charges: one merchant against the rows
    rec = wb[B.RECUR]
    want = -sum(a for d, m_, _c, _a, _r, _n, a, _t in data[year] if d.year == year and m_ == rec[f"B{T.RECUR_FIRST}"].value and a < 0)
    near("Recurring total, first merchant", rec[f"D{T.RECUR_FIRST}"].value, want)

    pay = check_loan(wb, near, problems)
    check_tax(wb, near, pay)

    # Income + Expense view: every income and spending row of the year, once
    log = wb[B.LOG]
    num = lambda c: sum(x for (x,) in log.iter_rows(min_row=2, min_col=c, max_col=c, values_only=True) if isinstance(x, (int, float)))
    near("Log income", num(4), year_tot("income"))
    near("Log expenses", num(8), year_tot("ess", "non"))

    # Start Here: row counts and the one deliberately unknown category ("Pet Sitting")
    start = wb[B.S]
    for r in (5, 6):
        y = start[f"E{r}"].value
        near(f"Start rows {y}", start[f"F{r}"].value, len(data[y]))
        near(f"Start unmapped {y}", start[f"G{r}"].value, 1)

    # snapshot agrees with the Net Worth tab for the chosen month
    snap_row = next(r for r in range(1, snap.max_row + 1) if snap[f"B{r}"].value == "NET WORTH")
    near("Snapshot net worth", snap[f"D{snap_row}"].value, net_worth)
    return problems


def check_script() -> list[str]:
    """The cell addresses in HomeMoney.gs must be the ones this layout uses; its own tests must pass."""
    run = subprocess.run(["node", str(Path(__file__).parent / "test_script.js")], capture_output=True, text=True, check=False)
    if run.returncode:
        return ["HomeMoney.gs tests failed: " + run.stderr.strip()[-400:]]
    cfg = json.loads(run.stdout)
    a1 = lambda ref: ref.split("!")[-1].replace("$", "")
    want = {"start": B.S, "year": a1(B.YEAR), "month": a1(B.MNAME), "style": a1(B.STYLE), "yearList": f"E5:E{4 + B.YEAR_SLOTS}",
            "categories": B.CAT, "notCounted": a1(B.SKIP_RANGE), "netWorth": B.NW, "nwFirstRow": B.NR["assets"] + 1, "nwPriorCol": B.CI(B.vc(-1)),
            "nwMonthCols": [B.CI(B.vc(m)) for m in range(12)], "loan": B.LOAN, "loanMonthly": a1(B.LOAN_IN["monthly"]), "loanYearly": a1(B.LOAN_IN["yearly"]),
            "loanLump": a1(B.LOAN_IN["lump"]), "loanPayment": a1(B.LOAN_IN["pay"]), "loanBalance": a1(B.LOAN_IN["bal"]), "loanSentence": "B2",
            "loanSaved": a1(B.LOAN_OUT["saved"]), "loanSooner": a1(B.LOAN_OUT["sooner"]), "loanPayoff": a1(B.LOAN_OUT["end1"]), "recurring": B.RECUR,
            "recurringNames": f"B{T.RECUR_FIRST}:B{T.RECUR_FIRST + T.RECUR_ROWS - 1}", "inputColour": "#" + B.INPUT.lower(), "exactStyle": B.STYLES[1]}
    out = [f"HomeMoney.gs CONFIG.{k} is {cfg.get(k)!r}, the workbook uses {v!r}" for k, v in want.items() if cfg.get(k) != v]
    if set(cfg["roundedTabs"]) != B.ROUND_TABS:
        out.append("HomeMoney.gs CONFIG.roundedTabs does not match the tabs that follow the number style")
    return out


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        (tmp / "out").mkdir()
        problems = check_script()
        for year, month in ((2026, 10), (2026, 6), (2025, 12), (2025, 3)):
            problems += check(year, month, tmp)
        for style in (B.STYLES[0], B.STYLES[2]):
            problems += check(2026, 10, tmp, style)
    print("\n".join(problems[:60]) or "All formulas match the independent totals.")
    sys.exit(1 if problems else 0)
