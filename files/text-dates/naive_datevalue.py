"""Tries the textbook fix, =DATEVALUE(cell), on the raw Date column under two regional settings in LibreOffice (en-US and es-ES),
and compares every result with the true date (truth.csv). Nothing is cleaned first, on purpose."""
import csv
import datetime as dt
import os
import tempfile

import openpyxl

from lo import recalculated

EPOCH = dt.date(1899, 12, 30)
truth = {r["order_id"]: dt.date.fromisoformat(r["true_date"]) for r in csv.DictReader(open("truth.csv", encoding="utf-8"))}

wb = openpyxl.load_workbook("dates_export.xlsx")
ws = wb["Orders"]
for r in range(2, ws.max_row + 1):
    ws[f"D{r}"] = f"=IF(ISNUMBER(C{r}),C{r},DATEVALUE(C{r}))"
tmp = os.path.join(tempfile.mkdtemp(), "naive.xlsx")
wb.save(tmp)

print("=DATEVALUE(C2), LibreOffice, 27 text cells, not cleaned")
print()
print(f"{'Regional setting':<17}{'Right':>6}{'Wrong date':>12}{'#VALUE!':>9}{'April orders':>14}")
raw = list(openpyxl.load_workbook("dates_export.xlsx")["Orders"].iter_rows(min_row=2, values_only=True))
text_ids = {r[0] for r in raw if isinstance(r[2], str)}      # the 3 real dates need no DATEVALUE
april_true = sum(1 for i in text_ids if truth[i].month == 4)
example = {}
for loc in ("en-US", "es-ES"):
    right = wrong = error = april = 0
    for row in recalculated(tmp, loc)["Orders"].iter_rows(min_row=2, values_only=True):
        if row[0] not in text_ids:
            continue
        got = row[3]
        if isinstance(got, dt.datetime):
            got = got.date()
        elif isinstance(got, (int, float)):
            got = EPOCH + dt.timedelta(days=int(got))
        if row[0] == "A-2014":                  # the EU-shop order whose text is 03/04/2026 (really 3 April)
            example[loc] = got.isoformat() if isinstance(got, dt.date) else got
        if not isinstance(got, dt.date):
            error += 1
            continue
        if got == truth[row[0]]:
            right += 1
        else:
            wrong += 1
        april += got.month == 4
    print(f"{loc:<17}{right:>6}{wrong:>12}{error:>9}{april:>14}")
print()
print(f"April orders among those 27, really: {april_true}")
print()
print("Text 03/04/2026, really 3 April:")
print(f"  en-US gives {example['en-US']}, es-ES gives {example['es-ES']}")
