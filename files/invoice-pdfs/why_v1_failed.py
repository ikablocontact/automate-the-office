"""Where did the first script go wrong? Per supplier, and the wrong totals next to what the PDF really says."""
import csv
import re
from collections import defaultdict

import pdfplumber

truth = {r["file"]: r for r in csv.DictReader(open("truth.csv", encoding="utf-8"))}
res = {r["file"]: r for r in csv.DictReader(open("results_v1.csv", encoding="utf-8"))}
n, good = defaultdict(int), defaultdict(int)
wrong_totals = []
for fn, t in truth.items():
    r = res[fn]
    n[t["vendor"]] += 1
    if all(r[f] == t[f] for f in ("invoice_no", "date", "total", "vendor")):
        good[t["vendor"]] += 1
    if r["total"] and r["total"] != t["total"]:
        wrong_totals.append(fn)
print(f"{'Supplier':<24}{'Invoices':>9}{'All right':>10}")
for v in sorted(n, key=lambda v: -good[v]):
    print(f"{v:<24}{n[v]:>9}{good[v]:>10}")
print()
print(f"Total read, but wrong: {len(wrong_totals)}")
for fn in wrong_totals[:3]:
    with pdfplumber.open("invoices/" + fn) as pdf:
        text = pdf.pages[-1].extract_text()
    line = [l for l in text.split("\n") if l.startswith("Total")][-1]
    print(f"  {fn}  PDF: {line:<14} script read: {res[fn]['total']}")
