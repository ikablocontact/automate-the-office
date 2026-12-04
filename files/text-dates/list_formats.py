"""Groups the raw Date cells by format with plain Python regular expressions (no spreadsheet program involved)."""
import datetime as dt
import re
import sys

import openpyxl

xlsx = sys.argv[1] if len(sys.argv) > 1 else "dates_export.xlsx"
ws = openpyxl.load_workbook(xlsx)["Orders"]
values = [ws.cell(r, 3).value for r in range(2, ws.max_row + 1)]

PATTERNS = [
    ("dd/mm/yyyy or mm/dd/yyyy", r"\d\d/\d\d/\d{4}"),
    ("yyyy-mm-dd", r"\d{4}-\d\d-\d\d"),
    ("day Mon yyyy", r"\d{1,2} [A-Z][a-z]{2} \d{4}"),
    ("Month day, yyyy", r"[A-Z][a-z]+ \d{1,2}, \d{4}"),
    ("serial number", r"\d{5}"),
]
groups = {name: [] for name, _ in PATTERNS}
for v in values:
    if isinstance(v, dt.datetime):          # a real date: stored as a number (serial number)
        v = (v.date() - dt.date(1899, 12, 30)).days
    text = str(v).replace(chr(160), " ").strip()
    for name, pat in PATTERNS:
        if re.fullmatch(pat, text):
            groups[name].append(text)
            break
    else:
        sys.exit("Unknown format: " + repr(v))

print(f"Cells in the Date column:  {len(values)}")
print()
print(f"{'Format':<26}{'Cells':>5}   Example")
for name, items in groups.items():
    print(f"{name:<26}{len(items):>5}   {items[0]}")
print()
print(f"Extra normal spaces:       {sum(1 for v in values if isinstance(v, str) and v != v.strip(' ') and chr(160) not in v):>2}")
print(f"Non-breaking spaces (160): {sum(1 for v in values if isinstance(v, str) and chr(160) in v):>2}")
slash = groups["dd/mm/yyyy or mm/dd/yyyy"]
both = [s for s in slash if int(s[:2]) <= 12 and int(s[3:5]) <= 12]
print(f"Slash dates that read both ways: {len(both)} of {len(slash)}")
