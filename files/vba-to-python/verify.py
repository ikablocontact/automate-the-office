"""Compares the workbook written by consolidate.py with expected.json (computed from the clean shifts, never from the CSV files)."""
import json
import re
import sys

import openpyxl

expected = json.load(open("expected.json", encoding="utf-8"))
log = open(sys.argv[1] if len(sys.argv) > 1 else "salidas/ejecucion.txt", encoding="utf-8").read()
ws = openpyxl.load_workbook("out/hours_report.xlsx")["Summary"]
rows = {r[0]: r for r in ws.iter_rows(min_row=2, values_only=True) if r[0] != "Total"}

same = diff = 0
for eid, e in expected["employees"].items():
    r = rows.get(eid)
    ok = (r is not None and round(r[3] * 60) == e["regular_min"] and round(r[4] * 60) == e["overtime_min"]
          and round(r[5] * 100) == e["cost_cents"])
    same, diff = (same + 1, diff) if ok else (same, diff + 1)
    if not ok:
        print("DIFFERENT:", eid, r, e)


def number(label):
    return int(re.search(label + r":\s+(\d+)", log).group(1))


counts = {"Rows read": expected["rows_read"], "Blank rows ignored": expected["blank_rows"], "Duplicates removed": expected["duplicates"],
          "Rows rejected": expected["bad_time"] + expected["unknown_employee"], "Shifts counted": expected["shifts"]}
bad_counts = [k for k, v in counts.items() if number(k) != v]
rejected = openpyxl.load_workbook("out/hours_report.xlsx")["Rejected"]
reasons = [r[5] for r in rejected.iter_rows(min_row=2, values_only=True)]

print(f"Employees compared:      {same + diff}")
print(f"Same hours and cost:     {same}")
print(f"Different:               {diff}")
print(f"Counts compared:         {len(counts)}  (different: {len(bad_counts)})")
print(f"Rejected, bad time:      {reasons.count('bad or missing time')}  (expected {expected['bad_time']})")
print(f"Rejected, unknown ID:    {reasons.count('unknown employee')}  (expected {expected['unknown_employee']})")
good = diff == 0 and not bad_counts and reasons.count("bad or missing time") == expected["bad_time"] \
    and reasons.count("unknown employee") == expected["unknown_employee"]
print("MATCH" if good else "MISMATCH")
sys.exit(0 if good else 1)
