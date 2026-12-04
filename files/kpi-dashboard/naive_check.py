"""What the dashboard would show if the CSV files were simply stacked, with no cleaning.
Plain Python (csv module): no pandas, no spreadsheet."""
import csv
import re
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path

folder = Path(sys.argv[1] if len(sys.argv) > 1 else "exports")
files = sorted(folder.glob("orders_*-W*.csv"), key=lambda p: int(re.search(r"-W(\d+)", p.name).group(1)))
rows = []
for f in files:
    with open(f, newline="", encoding="utf-8") as fh:
        rows += list(csv.DictReader(fh))


def week(row):
    return datetime.strptime(row["order_date"], "%Y-%m-%d %H:%M").isocalendar()[1]


def by_week(data):
    n, rev = defaultdict(int), defaultdict(float)
    for r in data:
        n[week(r)] += 1
        rev[week(r)] += float(r["revenue"])
    return n, rev


naive_n, naive_rev = by_week(rows)
clean = list({r["order_id"]: r for r in rows}.values())
last_file_week = int(re.search(r"-W(\d+)", files[-1].name).group(1))
clean_n, clean_rev = by_week([r for r in clean if week(r) <= last_file_week])
latest_naive = max(naive_n)
shown = max(clean_n)
print("Stacking the files with no cleaning:")
print(f"  Latest week would be W{latest_naive} with only {naive_n[latest_naive]} orders")
print(f"  W{shown} revenue with duplicates: {naive_rev[shown]:,.2f}")
print(f"  W{shown} revenue, cleaned:        {clean_rev[shown]:,.2f}")
print(f"  Overstated by:              {naive_rev[shown] / clean_rev[shown] - 1:.1%}")
