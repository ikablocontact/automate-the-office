"""Independent check. Plain Python on the ground-truth data (in cents, no spreadsheet functions) is compared with
(1) the cleaned table in expenses_after.xlsx, (2) the Summary grid recalculated by LibreOffice,
(3) every 'before' number that measure.py reported, rebuilt here from the raw data."""
import json
import sys
from pathlib import Path

import datetime as dt
import openpyxl

from data import CATEGORIES, MONTHS, RAW, TRUTH
from measure import recalculated

HERE = Path(__file__).parent
m = json.loads((HERE / "measurements.json").read_text(encoding="utf-8"))
cents = lambda x: int(round(x * 100))
fail = []


def check(label, got, want):
    ok = got == want
    if not ok:
        fail.append(label)
    return ok


# 1. The cleaned table equals the ground truth, row by row
ws = openpyxl.load_workbook(HERE / "expenses_after.xlsx")["Expenses"]
rows = list(ws.iter_rows(min_row=2, max_col=5, values_only=True))
same = sum(1 for r, t in zip(rows, TRUTH)
           if r[0].date() == t["date"] and r[1] == t["desc"] and r[2] == t["cat"] and cents(r[3]) == t["cents"])
check("table", (len(rows), same), (45, 45))

# 2. Summary grid (LibreOffice values) against a plain Python sum per category and month
sm = recalculated(HERE / "expenses_after.xlsx")["Summary"]
cells_ok = 0
for i, cat in enumerate(CATEGORIES, start=2):
    for j, (year, month, _l, _s) in enumerate(MONTHS):
        want = sum(t["cents"] for t in TRUTH if t["cat"] == cat and t["date"].month == month)
        cells_ok += check(f"{cat}{month}", cents(sm.cell(i, 2 + j).value), want)
true_total = sum(t["cents"] for t in TRUTH)
check("summary total", cents(sm["E8"].value), true_total)

# 3. Every 'before' number rebuilt from the raw data
numeric = [cents(r["amount"]) for r in RAW if not isinstance(r["amount"], str)]
text_amt = [r for r in RAW if isinstance(r["amount"], str)]
check("start total", cents(m["0"]["sheet_own_total"]), 2 * sum(numeric))          # subtotals double the numeric amounts
check("step1 total", cents(m["1"]["total"]), sum(numeric))
check("text amounts", m["1"]["text_amounts"], len(text_amt))
check("step2 total", cents(m["2"]["total"]), true_total)
check("july before", cents(m["2"]["july_total"]), sum(
    t["cents"] for t, r in zip(TRUTH, RAW) if isinstance(r["date"], dt.date) and r["month"] == 7))
check("july after", cents(m["3"]["july_total"]), sum(t["cents"] for t in TRUTH if t["date"].month == 7))
check("groceries before", cents(m["3"]["groceries_total"]), sum(
    t["cents"] for t, r in zip(TRUTH, RAW) if r["cat"].lower() == "groceries"))
check("groceries after", cents(m["4"]["groceries_total"]), sum(t["cents"] for t in TRUTH if t["cat"] == "Groceries"))
check("spellings", m["3"]["spellings"], len({r["cat"] for r in RAW}))
check("not on list", m["3"]["not_on_list"], sum(1 for r in RAW if r["cat"] not in CATEGORIES))
check("plus row", cents(m["5"]["plus_row_summary_total"]), true_total + 1850)

# 4. The drop-down rule is in the file
wb = openpyxl.load_workbook(HERE / "expenses_after.xlsx")
dv = wb["Expenses"].data_validations.dataValidation[0]
listed = [wb["Lists"].cell(r, 1).value for r in range(2, 8)]
check("validation", (dv.type, str(dv.sqref), dv.formula1, listed, dv.errorStyle), ("list", "C2:C500", "=Lists!$A$2:$A$7", CATEGORIES, "stop"))

print(f"Table rows compared:      {len(rows)}")
print(f"Identical to the truth:   {same}")
print(f"Summary cells compared:   {cells_ok + 1}")
print(f"True total (Python):      {true_total / 100:,.2f}")
print(f"Summary total (sheet):    {sm['E8'].value:,.2f}")
print(f"Drop-down rule in file:   {dv.type} on {dv.sqref}, source {dv.formula1}, alert {dv.errorStyle}")
print("MATCH" if not fail else "MISMATCH: " + ", ".join(fail))
sys.exit(1 if fail else 0)
