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
import build_sheet as B  # noqa: E402


def recalc(src: Path, outdir: Path) -> Path:
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(outdir), str(src)],
                   check=True, capture_output=True, timeout=300)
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
    wb[B.S]["C4"], wb[B.S]["C5"] = year, B.MONTHS[month - 1]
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
    bucket_month = defaultdict(float)
    for key in ("income", "ess", "non", "goal"):
        sign = 1 if key == "income" else -1
        for i, r in enumerate(B.AR[key]["rows"]):
            name = cat[f"A{B.CR[key]['rows'][i]}"].value
            if not name:
                continue
            ytd = 0.0
            for m in range(1, 13):
                want = sign * exp.get((name, m), 0.0)
                got = ann[f"{B.L(B.PCOL[m - 1] + 1)}{r}"].value
                if m in months_with_data:
                    near(f"Annual {name} {B.MON[m - 1]}", got, want)
                    bucket_month[(key, m)] += want
                    ytd += want
                elif got not in (None, ""):
                    problems.append(f"{year} Annual {name} {B.MON[m - 1]} should be blank, shows {got!r}")
            near(f"Annual {name} year", ann[f"{B.L(B.YT + 1)}{r}"].value, ytd)
        for m in months_with_data:
            near(f"Annual {key} total {B.MON[m - 1]}", ann[f"{B.L(B.PCOL[m - 1] + 1)}{B.AR[key]['total']}"].value, bucket_month[(key, m)])

    # Month in Review
    rev = wb[B.REV]
    inc, ess, non, goal = (bucket_month[(k, month)] for k in ("income", "ess", "non", "goal"))
    kinds = defaultdict(float)
    for name, kind in B.GOAL_TYPE.items():
        kinds[kind] += -exp.get((name, month), 0.0)
    for cell, label, want in (("B4", "income", inc), ("B5", "essentials", ess), ("B6", "non-essentials", non), ("B7", "savings", kinds["Savings"]),
                              ("B8", "investments", kinds["Investing"]), ("B9", "debt", kinds["Debt"]), ("B12", "left over", inc - ess - non - goal),
                              ("H5", "pva income", inc), ("H6", "pva ess", ess), ("H7", "pva non", non), ("H8", "pva goals", goal)):
        near(f"Review {label}", rev[cell].value, want)
    if inc:
        near("Review spend rate", rev["B10"].value, (ess + non) / inc)
    spend = sorted((-exp.get((n, month), 0.0) for k in ("ess", "non") for n in next(s[4] for s in B.SECTIONS if s[0] == k)), reverse=True)
    rt = 3 + 2 + len(B.AR["goal"]["rows"]) + 3
    for i in range(3):
        if spend[i] > 0:
            near(f"Review top {i + 1}", rev[f"M{rt + 5 + i}"].value, spend[i])

    # Dashboard Summary
    dash = wb[B.DASH]
    tot = lambda k: sum(v for (kk, _m), v in bucket_month.items() if kk == k)  # noqa: E731
    near("Dashboard income", dash["B4"].value, tot("income"))
    near("Dashboard spent", dash["B5"].value, tot("ess") + tot("non"))
    near("Dashboard left over", dash["B12"].value, tot("income") - tot("ess") - tot("non") - tot("goal"))
    for m in months_with_data:
        near(f"Dashboard {B.MON[m - 1]} income", dash[f"E{4 + m}"].value, bucket_month[("income", m)])
        near(f"Dashboard {B.MON[m - 1]} spending", dash[f"F{4 + m}"].value, bucket_month[("ess", m)] + bucket_month[("non", m)])

    # Start Here: row counts and the one deliberately unknown category ("Pet Sitting")
    start = wb[B.S]
    for r in (5, 6):
        y = start[f"E{r}"].value
        near(f"Start rows {y}", start[f"F{r}"].value, len(data[y]))
        near(f"Start unmapped {y}", start[f"G{r}"].value, 1)

    # Net worth and snapshot agree for the selected month
    nw, snap = wb[B.NW], wb[B.SNAP]
    net_row = next(r for r in range(1, nw.max_row + 1) if nw[f"A{r}"].value == "Net worth")
    snap_row = next(r for r in range(1, snap.max_row + 1) if snap[f"A{r}"].value == "Net worth")
    near("Snapshot net worth", snap[f"C{snap_row}"].value, nw[f"{B.L(2 + month)}{net_row}"].value or 0)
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
