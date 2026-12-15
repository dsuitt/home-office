"""Fills the Home Money Dashboard from Monarch's two exports.

    python3 sheets/fill_from_monarch.py Transactions.csv Balances.csv mapping.json output.xlsx

mapping.json says which list each Monarch category belongs in and which group each account is in:

    {"categories": {"income": [...], "ess": [...], "non": [...], "debt": [...], "cc": [...], "sav": [...], "qual": [...], "nonq": [...], "skip": [...]},
     "accounts": {"<account name in Balances.csv>": ["cash" | "qual" | "nonq" | "phys" | "debt" | "ccd", "<name to show>"]}}

Every year in the transactions file gets its own tab. Monthly plan amounts start as the latest year's
average over its complete months (rounded to $5) and month-end balances come from Balances.csv.
The output holds personal data: keep it and the mapping out of the repository.
"""
from __future__ import annotations

import csv
import json
import sys
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import build_sheet as B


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

    year = max(data)
    latest = max(d for d, *_ in data[year])
    next_month = date(latest.year + (latest.month == 12), latest.month % 12 + 1, 1)
    done = latest.month if latest == next_month - timedelta(days=1) else latest.month - 1     # complete months this year
    plan_year, plan_months = (year, done) if done else (year - 1, 12)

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

    def after(wb):
        cat = wb[B.CAT]
        for key in ("income", "ess", "non", "debt", "cc", "sav", "qual", "nonq"):
            sign = 1 if key == "income" else -1
            col = B._off(key, {"income": 2, "debt": 3, "cc": 3}.get(key, 1))
            for i, name in enumerate(B.STARTERS[key]):
                avg = sign * sum(by_cat_month.get((name, plan_year, m), 0.0) for m in range(1, plan_months + 1)) / plan_months
                if avg >= 2.5:
                    cat[f"{col}{B.crow(key, i)}"] = round(avg / 5) * 5
        nw, used = wb[B.NW], defaultdict(int)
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
                if v is not None:
                    nw[f"{B.vc(m)}{r}"] = round(flip * v, 2) + 0.0
        wb[B.DASH]["AH40"] = B.MONTHS[max(done, 1) - 1]

    B.build(out_path, sample=False, data=dict(data), after=after)
    print(f"{sum(len(v) for v in data.values())} transactions, {len(data)} year tabs, plan from {plan_months} months of {plan_year}, balances through {B.MONTHS[max(done, 1) - 1]} {year}")


if __name__ == "__main__":
    if len(sys.argv) != 5:
        sys.exit(__doc__)
    main(*sys.argv[1:])
