"""Fills the Home Money Dashboard from Monarch's two exports.

    python3 sheets/fill_from_monarch.py Transactions.csv Balances.csv mapping.json output.xlsx

mapping.json says which list each Monarch category belongs in and which group each account is in:

    {"categories": {"income": [...], "ess": [...], "non": [...], "debt": [...], "cc": [...], "sav": [...], "qual": [...], "nonq": [...], "skip": [...]},
     "accounts": {"<account name in Balances.csv>": ["cash" | "qual" | "nonq" | "phys" | "debt" | "ccd", "<name to show>"]}}

and may also carry things the exports do not hold:

    "details":  {"C": {...}, "D": {...}, "home": {...}}   My Details, keyed as build_sheet.SD (dates as YYYY-MM-DD)
    "plans":    {"<category>": monthly amount}            used instead of the worked-out average
    "goals":    {"<goal name>": amount for the year},  "reasons": {"<savings goal>": "what it's for"}
    "purposes": {"<account name shown>": "purpose"},   "balances": {"<account name shown>": {"YYYY-MM": balance}}
    "wishlist": [["item", cost, "YYYY-MM-DD" or null, saved so far or null], ...]
    "loan_extra": extra monthly payment to show on the Loan Payoff tab

Every year in the transactions file gets its own tab. A category's monthly plan starts as the latest year's
average over its complete months (rounded to $5). An income category only gets a plan if it arrives most
months, so a one-off deposit or refund does not become monthly income. Month-end balances come from Balances.csv.
The snapshot's recurring bills, Bills at a Glance and the Recurring Charges list are prefilled from the
transactions as a starting point. The output holds personal data: keep it and the mapping out of the repository.
"""
from __future__ import annotations

import csv
import json
import statistics
import sys
from collections import Counter, defaultdict
from datetime import date, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import build_sheet as B
import more_tabs as T

REGULAR = 0.6                              # income counts as regular when it arrives in this share of the months


def ordinal(n):
    return f"{n}{'th' if 10 <= n % 100 <= 20 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')}"


def main(tx_path, bal_path, map_path, out_path):
    mapping = json.loads(Path(map_path).read_text())
    cats, accounts = mapping["categories"], mapping["accounts"]
    data, by_cat_month, seen = defaultdict(list), defaultdict(float), set()
    with open(tx_path, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            d, amt = date.fromisoformat(r["Date"]), float(r["Amount"])
            data[d.year].append((d, r["Merchant"], r["Category"], r["Account"], r["Original Statement"], r["Notes"], amt, r["Tags"]))
            by_cat_month[(r["Category"], d.year, d.month)] += amt
            seen.add(r["Category"])
    listed = {c for names in cats.values() for c in names}
    if seen - listed:
        sys.exit("Not in mapping.json: " + ", ".join(sorted(seen - listed)))
    for key in B.ORDER:
        if len(cats.get(key, [])) > B.SLOTS[key]:
            sys.exit(f"{key}: {len(cats[key])} categories but only {B.SLOTS[key]} slots")
        B.STARTERS[key] = list(cats.get(key, []))
    B.SKIP[:] = cats.get("skip", [])
    if len(B.SKIP) > B.SKIP_SLOTS or len(data) > B.YEAR_SLOTS:
        sys.exit("too many uncounted categories or years for the layout")
    kind_of = {c: k for k in ("ess", "non") for c in cats.get(k, [])}

    year = max(data)
    latest = max(d for d, *_ in data[year])
    next_month = date(latest.year + (latest.month == 12), latest.month % 12 + 1, 1)
    done = latest.month if latest == next_month - timedelta(days=1) else latest.month - 1     # complete months this year
    plan_year, plan_months = (year, done) if done else (year - 1, 12)
    recent = [r for r in data[plan_year] if r[0].month <= plan_months]

    balances = defaultdict(dict)
    with open(bal_path, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            balances[r["Account"]][date.fromisoformat(r["Date"])] = float(r["Balance"])
    missing = set(balances) - set(accounts)
    if missing:
        sys.exit("Accounts not in mapping.json: " + ", ".join(sorted(missing)))

    def month_end(acct, y, m):
        """Balance on the last day of the month (or up to five days before it); None if the account has no reading then."""
        end = date(y + (m == 12), m % 12 + 1, 1) - timedelta(days=1)
        for back in range(6):
            v = balances[acct].get(end - timedelta(days=back))
            if v is not None:
                return v
        return None

    def by_merchant(rows, wanted):
        """{merchant: [(date, dollars out, account)]} for money going out in the wanted categories."""
        out = defaultdict(list)
        for d, merchant, cat, acct, _raw, _n, amt, _t in rows:
            if amt < 0 and cat in wanted and merchant:
                out[merchant].append((d, -amt, acct))
        return out

    def bill_like(hits):
        """True for a merchant that charges about the same amount once or twice a month (a bill or subscription, not a shop)."""
        per_month = defaultdict(float)
        for d, amt, _a in hits:
            per_month[(d.year, d.month)] += amt
        totals = list(per_month.values())
        return len(hits) <= 2 * len(totals) and (len(totals) < 2 or statistics.pstdev(totals) <= 0.5 * statistics.mean(totals))

    def monthly_bills():
        """Essential bills that come most months: (name, usual monthly amount, usual day, usual account), biggest first."""
        out = []
        for merchant, hits in by_merchant(recent, set(cats.get("ess", []))).items():
            per_month = defaultdict(float)
            for d, amt, _a in hits:
                per_month[d.month] += amt
            if len(per_month) >= max(3, round(plan_months * 0.7)) and bill_like(hits):
                day = round(statistics.median(d.day for d, *_ in hits))
                out.append((merchant, round(statistics.median(per_month.values())), ordinal(day), Counter(a for *_x, a in hits).most_common(1)[0][0]))
        return sorted(out, key=lambda b: -b[1])

    def some_months():
        """Costs that only come some months, by category. A category counts when it shows up in at most four months of each
        recent year. Each month it appeared in over the last twelve months is listed, with what it cost then (or the
        average, when the same month came up in more than one year). {(kind, month): [(name, amount, "m/d")]}"""
        years = [y for y in (year, year - 1, year - 2) if y in data]
        seen_in = defaultdict(lambda: defaultdict(lambda: defaultdict(list)))            # category -> year -> month -> [(day, amount)]
        for y in years:
            for d, _merchant, cat, _a, _raw, _n, amt, _t in data[y]:
                if amt < 0 and cat in kind_of:
                    seen_in[cat][y][d.month].append((d.day, -amt))
        found = defaultdict(list)
        for cat, per_year in seen_in.items():
            if any(len(months) > 4 for months in per_year.values()):
                continue                                       # comes most months somewhere: a regular cost, not an occasional one
            for m in range(1, 13):
                last = year if m <= latest.month else year - 1    # the most recent time this calendar month happened
                hits = [per_year[y][m] for y in per_year if m in per_year[y]]
                if not hits or (m not in per_year.get(last, {}) and len(hits) < 2):
                    continue
                amount = statistics.mean(sum(a for _d, a in h) for h in hits)
                if amount >= 75:
                    day = round(statistics.median(d for h in hits for d, _a in h))
                    found[(kind_of[cat], m)].append((cat, round(amount), f"{m}/{day}"))
        return {k: sorted(v, key=lambda x: -x[1])[:B.GLANCE_LINES] for k, v in found.items()}

    def recurring_merchants():
        counted = listed - set(B.SKIP)
        months_seen = len({d.month for d, *_ in data[year]})
        out = []
        for merchant, hits in by_merchant(data[year], counted).items():
            if len({d.month for d, *_ in hits}) >= max(3, -(-months_seen * 6 // 10)) and bill_like(hits):
                out.append((sum(a for _d, a, _x in hits), merchant))
        return [m for _t, m in sorted(out, reverse=True)][:T.RECUR_ROWS]

    plans, goals, reasons = mapping.get("plans", {}), mapping.get("goals", {}), mapping.get("reasons", {})

    def after(wb):
        cat = wb[B.CAT]
        for key in B.ORDER:
            sign = 1 if key == "income" else -1
            col = B._off(key, {"income": 2, "debt": 3, "cc": 3}.get(key, 1))
            for i, name in enumerate(B.STARTERS[key]):
                r = B.crow(key, i)
                months = [sign * by_cat_month.get((name, plan_year, m), 0.0) for m in range(1, plan_months + 1)]
                avg = sum(months) / plan_months
                if name in plans:
                    cat[f"{col}{r}"] = plans[name]
                elif avg >= 2.5 and (key != "income" or sum(1 for v in months if v > 0) >= REGULAR * plan_months):
                    cat[f"{col}{r}"] = round(avg / 5) * 5
                if name in goals and key != "income":
                    cat[f"{B._off(key, 5 if key in ('debt', 'cc') else 2)}{r}"] = goals[name]
                if key == "sav" and name in reasons:
                    cat[f"{B._off(key, 3)}{r}"] = reasons[name]

        nw, snap, used = wb[B.NW], wb[B.SNAP], defaultdict(int)
        used["phys"] = used["debt"] = 1                    # the first slot of each is the home and its loan, from My Details
        fixes = mapping.get("balances", {})
        for acct, (group, label) in accounts.items():
            if acct not in balances:
                continue
            values = [month_end(acct, year - 1, 12)] + [month_end(acct, year, m) for m in range(1, done + 1)]
            if all(v is None for v in values):
                continue                                   # closed before this year
            rows = B.NR[group]["rows"]
            if used[group] >= len(rows):
                sys.exit(f"more {group} accounts than slots")
            r = rows[used[group]]
            used[group] += 1
            nw[f"A{r}"] = label
            flip = -1 if group in ("debt", "ccd") else 1   # Monarch shows what you owe as negative; the tab wants it positive
            for m, v in enumerate(values, start=-1):
                fixed = fixes.get(label, {}).get(f"{year - 1}-12" if m < 0 else f"{year}-{m + 1:02d}")
                if fixed is not None:
                    v, sign = fixed, 1
                else:
                    sign = flip
                if v is not None:
                    nw[f"{B.vc(m)}{r}"] = round(sign * v, 2) + 0.0
            if label in mapping.get("purposes", {}) and group not in ("debt", "ccd"):
                snap[f"C{B.SNAP_ROWS[r]}"] = mapping["purposes"][label]
        wb[B.S]["C5"] = B.MONTHS[max(done, 1) - 1]

        details = wb[B.SETUP]
        for col in "CD":
            for k, v in mapping.get("details", {}).get(col, {}).items():
                details[f"{col}{B.SD[k]}"] = v
        for k, v in mapping.get("details", {}).get("home", {}).items():
            details[f"C{B.SD[k]}"] = date.fromisoformat(v) if k in ("asof", "end") else v
        if "loan_extra" in mapping:
            wb[B.LOAN][B.LOAN_IN["monthly"].replace("$", "")] = mapping["loan_extra"]

        for i, (name, amount, day, acct) in enumerate(monthly_bills()[:10]):
            r = B.BILLS[0] + i
            snap[f"B{r}"], snap[f"C{r}"], snap[f"D{r}"], snap[f"E{r}"] = name, amount, day, acct
        for (kind, m), items in some_months().items():
            c1, top = B.glance_at(kind, m - 1)
            for i, (name, amount, due) in enumerate(items):
                r = top + 2 + i
                snap[f"{c1}{r}"], snap[f"{B.L(B.CI(c1) + 1)}{r}"], snap[f"{B.L(B.CI(c1) + 2)}{r}"] = name, amount, due
        for i, name in enumerate(recurring_merchants()):
            wb[B.RECUR][f"B{T.RECUR_FIRST + i}"] = name
        for i, (item, cost, wanted, saved) in enumerate(mapping.get("wishlist", [])[:T.WISH_ROWS]):
            r = T.WISH_FIRST + i
            ws = wb[B.WISH]
            ws[f"B{r}"], ws[f"C{r}"], ws[f"E{r}"] = item, cost, saved
            if wanted:
                ws[f"D{r}"] = date.fromisoformat(wanted)

    B.build(out_path, sample=False, data=dict(data), after=after)
    print(f"{sum(len(v) for v in data.values())} transactions, {len(data)} year tabs, plan from {plan_months} months of {plan_year}, balances through {B.MONTHS[max(done, 1) - 1]} {year}")


if __name__ == "__main__":
    if len(sys.argv) != 5:
        sys.exit(__doc__)
    main(*sys.argv[1:])
