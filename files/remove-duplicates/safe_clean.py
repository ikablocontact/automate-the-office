"""Applies the Status column that the sheet formulas computed: writes orders_clean.csv and leaves orders.xlsx untouched."""
import csv
from collections import Counter

import openpyxl

from recalc import recalculated

ws = recalculated("orders.xlsx")["Orders"]
rows = list(ws.iter_rows(min_row=2, values_only=True))
status = Counter(r[9] for r in rows)
clean = [r[:7] for r in rows if r[9] != "DELETE"]
with open("orders_clean.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["Order ID", "Customer e-mail", "Customer name", "Product", "Order date", "Units", "Amount"])
    for r in clean:
        w.writerow([r[0], r[1], r[2], r[3], r[4].strftime("%Y-%m-%d"), r[5], r[6]])
original_rows = openpyxl.load_workbook("orders.xlsx", read_only=True)["Orders"].max_row - 1

print(f"KEEP:    {status['KEEP']:>6,}   first row of each order")
print(f"DELETE:  {status['DELETE']:>6,}   same order, same content")
print(f"REVIEW:  {status['REVIEW']:>6,}   same order ID, different content")
print()
print(f"orders.xlsx still has:  {original_rows:>6,} rows (never edited)")
print(f"orders_clean.csv has:   {len(clean):>6,} rows (KEEP + REVIEW)")
