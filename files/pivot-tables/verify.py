"""Checks the four pivot tables against an independent calculation: plain Python (csv module and dictionaries),
with no spreadsheet and no pivot code. It reads the numbers the pivot tables show from the saved workbook."""
import csv
import sys
import zipfile
from collections import defaultdict

import openpyxl

xlsx = sys.argv[1] if len(sys.argv) > 1 else "sales_pivots.xlsx"
with open("sales.csv", newline="", encoding="utf-8") as f:
    orders = list(csv.DictReader(f))
for o in orders:
    o["Revenue"] = float(o["Revenue"])

pivots = [n for n in zipfile.ZipFile(xlsx).namelist() if n.startswith("xl/pivotTables/pivotTable")]
wb = openpyxl.load_workbook(xlsx, data_only=True)
compared = bad = 0


def check(label, shown, expected):
    global compared, bad
    compared += 1
    if shown is None or abs(shown - expected) > 0.005:
        bad += 1
        print(f"  DIFFERENT  {label}: pivot {shown}, Python {expected:.2f}")


def rows(sheet):
    return [list(r) for r in wb[sheet].iter_rows(values_only=True)]


def total(key_fn, value_fn=lambda o: o["Revenue"], where=lambda o: True):
    d = defaultdict(float)
    for o in orders:
        if where(o):
            d[key_fn(o)] += value_fn(o)
    return d


# Q1: revenue by region
by_region = total(lambda o: o["Region"])
for r in rows("Q1 Region"):
    if r[0] in by_region:
        check("Q1 " + r[0], r[1], by_region[r[0]])
    elif r[0] == "Total Result":
        check("Q1 total", r[1], sum(by_region.values()))
print("Q1 region: checked")

# Q2: order count and average order by category
count = total(lambda o: o["Category"], lambda o: 1)
revenue = total(lambda o: o["Category"])
for r in rows("Q2 Category"):
    if r[0] in count:
        check(f"Q2 {r[0]} count", r[1], count[r[0]])
        check(f"Q2 {r[0]} average", r[2], revenue[r[0]] / count[r[0]])
    elif r[0] == "Total Result":
        check("Q2 total count", r[1], len(orders))
        check("Q2 overall average", r[2], sum(revenue.values()) / len(orders))
print("Q2 category: checked")

# Q3: region x category
cross = total(lambda o: (o["Region"], o["Category"]))
cats = None
for r in rows("Q3 Region x Category"):
    if r[0] == "Region":
        cats = r[1:4]
    elif r[0] in by_region and cats:
        for c, v in zip(cats, r[1:4]):
            check(f"Q3 {r[0]} {c}", v, cross[(r[0], c)])
        check(f"Q3 {r[0]} total", r[4], by_region[r[0]])
print("Q3 region x category: checked")

# Q4: months in the West (the sheet must say the filter is West)
west = total(lambda o: o["Month"], where=lambda o: o["Region"] == "West")
grid = rows("Q4 Months West")
filter_ok = any(r[0] == "Region" and r[1] == "West" for r in grid)
for r in grid:
    if r[0] in west:
        check("Q4 " + r[0], r[1], west[r[0]])
    elif r[0] == "Total Result":
        check("Q4 total", r[1], sum(west.values()))
if not filter_ok:
    bad += 1
    print("  The Region filter of Q4 is not West")
print("Q4 months in the West: checked")

print()
print(f"Orders in sales.csv:     {len(orders)}")
print(f"Pivot tables in the file: {len(pivots)}")
print(f"Numbers compared:        {compared}")
print(f"Different:               {bad}")
print("MATCH" if bad == 0 else "MISMATCH")
sys.exit(0 if bad == 0 else 1)
