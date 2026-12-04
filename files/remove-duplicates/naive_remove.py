"""Models the rule Microsoft documents for Excel's Remove Duplicates button, then counts what it destroys.
Rule: compare only the selected columns (exact stored text), keep the FIRST row of each match, delete the WHOLE row of every later match.
This is a model in Python. The button itself was not run (this PC has no desktop Excel).
Usage: python naive_remove.py all            -> every column selected (the default in Excel)
       python naive_remove.py email,product,date"""
import csv
import sys

import openpyxl

COLS = {"id": 0, "email": 1, "name": 2, "product": 3, "date": 4, "units": 5, "amount": 6}
arg = sys.argv[1] if len(sys.argv) > 1 else "all"
chosen = list(COLS.values()) if arg == "all" else [COLS[c] for c in arg.split(",")]

ws = openpyxl.load_workbook("orders.xlsx", read_only=True)["Orders"]
rows = [r[:7] for r in ws.iter_rows(min_row=2, values_only=True)]
truth = [(r[1], r[2]) for r in list(csv.reader(open("truth.csv", encoding="utf-8")))[1:]]   # (label, true order id)

seen, kept = set(), []
for i, r in enumerate(rows):
    key = tuple(r[c] for c in chosen)
    if key not in seen:
        seen.add(key)
        kept.append(i)

all_orders = {t[1] for t in truth}
kept_orders = {truth[i][1] for i in kept}
lost = all_orders - kept_orders
amount_of = {}
for i, r in enumerate(rows):
    if truth[i][0] in ("original", "repeat_order"):
        amount_of[truth[i][1]] = r[6]
lost_value = sum(amount_of[o] for o in lost)
extra = len(kept) - len(kept_orders)

print(f"Columns selected: {arg}")
print(f"Rows before:                     {len(rows):>6,}")
print(f"Rows after:                      {len(kept):>6,}")
print(f"Rows removed:                    {len(rows) - len(kept):>6,}")
print(f"Real orders lost:                {len(lost):>6,}  (worth {lost_value:,.2f})")
print(f"Duplicate rows still there:      {extra:>6,}")
