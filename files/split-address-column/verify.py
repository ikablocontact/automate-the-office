"""Independent check: no pandas. Reads the original with openpyxl, parses it with a regular expression and compares everything
with leads_clean.xlsx and with the answer key saved by build_case.py."""
import json
import re

import openpyxl

key = json.load(open("expected.json"))["key"]
orig = list(openpyxl.load_workbook("leads_export.xlsx").active.iter_rows(min_row=2, values_only=True))
clean = list(openpyxl.load_workbook("leads_clean.xlsx").active.iter_rows(min_row=2, values_only=True))

parsed = []
for lead_id, company, address in orig:
    street, city, zipc = re.fullmatch(r"(.*),\s*([^,]+),\s*(\d{5})", address).groups()
    parsed.append((lead_id, street, city, zipc))

from_file = [(r[0], r[2], r[3], r[4]) for r in clean]
checks = [("rows", len(clean) == len(key) == 40),
          ("against the answer key", parsed == [(k["id"], k["street"], k["city"], k["zip"]) for k in key]),
          ("against the clean file", parsed == from_file),
          ("ZIPs stored as text", all(isinstance(r[4], str) and len(r[4]) == 5 for r in clean))]
for name, ok in checks:
    print("%-24s %s" % (name, "OK" if ok else "DIFFERENT"))
print("All checks passed" if all(ok for _, ok in checks) else "SOMETHING DOES NOT MATCH")
