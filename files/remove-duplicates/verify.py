"""Independent check. Does NOT use the spreadsheet formulas to decide anything: it re-reads the raw cells, normalises them with
plain Python (regex + unicodedata), classifies every row, and compares with (a) the Status the sheet computed and (b) the answer key."""
import csv
import re
import sys
import unicodedata

import openpyxl

from recalc import recalculated


def norm(s):
    return re.sub(r"\s+", " ", str(s)).strip().casefold()          # \s also matches the non-breaking space


def plain(s):
    return "".join(c for c in unicodedata.normalize("NFD", norm(s)) if unicodedata.category(c) != "Mn")


raw = [r[:7] for r in openpyxl.load_workbook("orders.xlsx", read_only=True)["Orders"].iter_rows(min_row=2, values_only=True)]
sheet_status = [r[9] for r in recalculated("orders.xlsx")["Orders"].iter_rows(min_row=2, values_only=True)]
truth = [(r[1], r[2]) for r in list(csv.reader(open("truth.csv", encoding="utf-8")))[1:]]

first_row, first_content, first_name = {}, {}, {}
mine = []
for r in raw:
    key = norm(r[0])
    content = (norm(r[1]), norm(r[3]), r[4], r[5], round(float(r[6]), 2))
    if key not in first_row:
        first_row[key], first_content[key], first_name[key] = r, content, plain(r[2])
        mine.append("KEEP")
    elif content == first_content[key]:
        mine.append("DELETE")
    else:
        mine.append("REVIEW")

expected = {"original": "KEEP", "repeat_order": "KEEP", "exact_copy": "DELETE", "near_copy": "DELETE", "conflict": "REVIEW"}
same_sheet = sum(a == b for a, b in zip(mine, sheet_status))
same_key = sum(m == expected[t[0]] for m, t in zip(mine, truth))
name_ok = sum(plain(r[2]) == first_name[norm(r[0])] for r, m in zip(raw, mine) if m == "DELETE")
n_delete = mine.count("DELETE")

clean = list(csv.reader(open("orders_clean.csv", encoding="utf-8")))[1:]
clean_ids = {norm(r[0]) for r in clean}
lost = {t[1].casefold() for t in truth} - clean_ids

print(f"Rows compared:                   {len(raw):>6,}")
print(f"Same status as the sheet:        {same_sheet:>6,}")
print(f"Same label as the answer key:    {same_key:>6,}")
print(f"Different:                       {len(raw) - same_sheet:>6,}")
print(f"Names agree after accents:       {name_ok:>6,} of {n_delete:,} deleted rows")
print(f"Real orders missing in clean:    {len(lost):>6,}")
ok = same_sheet == len(raw) and same_key == len(raw) and not lost and name_ok == n_delete
print("MATCH" if ok else "MISMATCH")
sys.exit(0 if ok else 1)
