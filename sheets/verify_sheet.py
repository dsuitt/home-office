"""Checks the workbook's formulas against totals computed independently in Python.

    python3 sheets/verify_sheet.py

Builds the sample workbook for several year/month selections, recalculates each with LibreOffice
(headless), and compares what the formulas show with sums taken straight from the sample rows.
"""
from __future__ import annotations

import subprocess
import sys
import tempfile
from collections import defaultdict
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).parent))
import build_sheet as B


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


def check(year: int, month: int, tmp: Path) -> list[str]:
    src = tmp / f"y{year}m{month}.xlsx"
    data = B.build(src)
    wb = load_workbook(src)
    wb[B.S]["C4"], wb[B.DASH]["AH40"] = year, B.MONTHS[month - 1]
    wb.save(src)
    wb = load_workbook(recalc(src, tmp / "out"), data_only=True)
    exp, problems = expected(data[year], year), []

    def near(label, got, want):
        if got in (None, ""):
            got = 0
        if not isinstance(got, (int, float)) or abs(got - want) > 0.011:
            problems.append(f"{year}-{month:02d} {label}: sheet shows {got!r}, expected {want:.2f}")

    # no formula anywhere may end in an error
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:")):
                    problems.append(f"{year}-{month:02d} {ws.title}!{c.coordinate} = {c.value}")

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
    near("Savings YTD", wb[B.SAVT][f"D{4 + B.SLOTS['sav']}"].value, year_tot("sav"))
    near("Debt YTD", wb[B.DEBT][f"D{4 + B.SLOTS['debt']}"].value, year_tot("debt"))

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
    snap = wb[B.SNAP]
    snap_row = next(r for r in range(1, snap.max_row + 1) if snap[f"B{r}"].value == "NET WORTH")
    near("Snapshot net worth", snap[f"D{snap_row}"].value, net_worth)
    return problems


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        (tmp / "out").mkdir()
        problems = []
        for year, month in ((2026, 10), (2026, 6), (2025, 12), (2025, 3)):
            problems += check(year, month, tmp)
    print("\n".join(problems[:60]) or "All formulas match the independent totals.")
    sys.exit(1 if problems else 0)
