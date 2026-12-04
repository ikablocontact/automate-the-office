"""Compares an extraction result with truth.csv (the data the PDFs were generated from)."""
import csv
import sys
from collections import Counter

res_file = sys.argv[1]
truth = {r["file"]: r for r in csv.DictReader(open("truth.csv", encoding="utf-8"))}
res = {r["file"]: r for r in csv.DictReader(open(res_file, encoding="utf-8"))}
fields = ["invoice_no", "date", "total", "vendor"]
has_status = "status" in next(iter(res.values()))
stat = {f: Counter() for f in fields}
all_ok = 0
by_status = Counter()
silent = []   # status OK but something is wrong
for fn, t in truth.items():
    r = res[fn]
    ok = True
    for f in fields:
        if r[f] == "":
            stat[f]["empty"] += 1
            ok = False
        elif r[f] == t[f]:
            stat[f]["right"] += 1
        else:
            stat[f]["wrong"] += 1
            ok = False
    all_ok += ok
    if has_status:
        by_status[r["status"]] += 1
        if r["status"] == "OK" and not ok:
            silent.append(fn)
print(f"Checked against truth.csv: {len(truth)} invoices")
print(f"{'Field':<12}{'Right':>7}{'Empty':>7}{'Wrong':>7}")
for f in fields:
    s = stat[f]
    print(f"{f:<12}{s['right']:>7}{s['empty']:>7}{s['wrong']:>7}")
print(f"All four fields right: {all_ok} of {len(truth)}")
if has_status:
    print(f"Status OK: {by_status['OK']}   REVIEW: {by_status['REVIEW']}   NO TEXT: {by_status['NO TEXT']}")
    print(f"Wrong values marked OK: {len(silent)}")
    for fn in silent[:10]:
        print("  silent error:", fn)
