"""Independent check of the Date (clean) column.
A second parser written in plain Python (datetime.strptime, no spreadsheet functions) reads the raw text with the same stated rule,
and its answer is compared with the formulas, in two LibreOffice regional settings, and with the true dates in truth.csv.
It also checks that the formulas shown on screen (formulas.txt) are the ones in the workbook."""
import csv
import datetime as dt
import re
import sys

import openpyxl

from lo import recalculated

EPOCH = dt.date(1899, 12, 30)
xlsx = sys.argv[1] if len(sys.argv) > 1 else "date_fix.xlsx"
truth = {r["order_id"]: dt.date.fromisoformat(r["true_date"]) for r in csv.DictReader(open("truth.csv", encoding="utf-8"))}


def parse(raw, source):
    """Rule: slash dates follow the Source (EU shop = dd/mm/yyyy, US shop = mm/dd/yyyy). A contradiction gives 'CHECK'."""
    if isinstance(raw, dt.datetime):
        return raw.date()
    text = str(raw).replace(chr(160), " ").strip()
    if re.fullmatch(r"\d{5}", text):
        return EPOCH + dt.timedelta(days=int(text))
    if "/" in text:
        try:
            return dt.datetime.strptime(text, "%d/%m/%Y" if source == "EU shop" else "%m/%d/%Y").date()
        except ValueError:
            return "CHECK"
    for fmt in ("%Y-%m-%d", "%d %b %Y", "%B %d, %Y"):
        try:
            return dt.datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise SystemExit("Cannot parse " + repr(raw))


raw_rows = list(openpyxl.load_workbook(xlsx)["Orders"].iter_rows(min_row=2, values_only=True))
results = {}
for loc in ("en-US", "es-ES"):
    results[loc] = [r[8].date() if isinstance(r[8], dt.datetime) else r[8]
                    for r in recalculated(xlsx, loc)["Orders"].iter_rows(min_row=2, values_only=True)]

same = flagged = other = true_ok = 0
for raw, got in zip(raw_rows, results["en-US"]):
    expected = parse(raw[2], raw[1])
    if expected == got == "CHECK":
        flagged += 1
    elif expected == got:
        same += 1
    else:
        other += 1
    if expected != "CHECK" and expected == truth[raw[0]]:
        true_ok += 1

# the formulas on screen: same text as in the workbook once spaces, line breaks and the _xlfn. prefix are removed
squash = lambda s: re.sub(r"\s+", "", s).replace("_xlfn.", "")
shown = squash(open("formulas.txt", encoding="utf-8").read())
wb_formulas = [squash(openpyxl.load_workbook(xlsx)["Orders"][f"{c}2"].value) for c in "DEFGHI"]
formulas_ok = all(f.lstrip("=") in shown for f in wb_formulas)

print(f"Rows compared:                 {len(raw_rows)}")
print(f"Same date as Python:           {same}")
print(f"Flagged CHECK by both:         {flagged}")
print(f"Different:                     {other}")
print(f"Equal to the true date:        {true_ok} of {len(raw_rows) - flagged}")
print(f"Same result in en-US / es-ES:  {'yes' if results['en-US'] == results['es-ES'] else 'NO'}")
print(f"Formulas on screen = workbook: {'yes' if formulas_ok else 'NO'}")
ok = other == 0 and results["en-US"] == results["es-ES"] and formulas_ok and true_ok == len(raw_rows) - flagged
print("MATCH" if ok else "MISMATCH")
sys.exit(0 if ok else 1)
