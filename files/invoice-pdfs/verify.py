"""Independent check of invoices.xlsx: reads the finished workbook and compares it with truth.csv (the generation data)."""
import csv
from decimal import Decimal

import openpyxl

truth = {r["file"]: r for r in csv.DictReader(open("truth.csv", encoding="utf-8"))}
ws = openpyxl.load_workbook("invoices.xlsx")["Invoices"]
rows = [dict(zip(["file", "vendor", "no", "date", "total", "status", "note"], [c.value for c in r]))
        for r in ws.iter_rows(min_row=2)]
ok = [r for r in rows if r["status"] == "OK"]
xl_sum = sum(Decimal(str(r["total"])) for r in ok)
tr_sum = sum(Decimal(truth[r["file"]]["total"]) for r in ok)
differ = sum(1 for r in ok if (r["no"], r["date"].date().isoformat(), f"{r['total']:.2f}") !=
             (truth[r["file"]]["invoice_no"], truth[r["file"]]["date"], truth[r["file"]]["total"]))
print(f"Rows in invoices.xlsx:      {len(rows)}")
print(f"Rows with status OK:        {len(ok)}")
print(f"Sum of OK totals, Excel:    {xl_sum:>12,.2f}")
print(f"Sum of OK totals, truth:    {tr_sum:>12,.2f}")
print(f"OK rows that differ:        {differ}")
print(f"Not OK (a person looks):    {len(rows) - len(ok)}")
for r in rows:
    if r["status"] != "OK":
        print(f"  {r['file']}  {r['status']:<8} {r['note'] or ''}")
