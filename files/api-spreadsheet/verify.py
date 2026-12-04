"""Independent check. Reads the saved raw API answer with plain json and Decimal (no spreadsheet functions),
computes every converted price, and compares with what LibreOffice calculated in the workbook."""
import json
import sys
from decimal import ROUND_HALF_UP, Decimal

import openpyxl

from recalc import recalculated
from sheet_tools import latest_raw

xlsx = sys.argv[1] if len(sys.argv) > 1 else "price_list.xlsx"
raw = latest_raw()
rates = {row["quote"]: Decimal(str(row["rate"])) for row in json.loads(raw.read_text(encoding="utf-8"))}
eur = {r[0]: Decimal(str(r[1])) for r in openpyxl.load_workbook(xlsx)["Prices"].iter_rows(min_row=5, max_row=10, values_only=True)}
ws = recalculated(xlsx)["Prices"]

same = different = 0
for r in range(5, 11):
    name = ws.cell(r, 1).value
    for col, cur, places in ((3, "USD", "0.01"), (4, "GBP", "0.01"), (5, "JPY", "1")):
        expected = (eur[name] * rates[cur]).quantize(Decimal(places), rounding=ROUND_HALF_UP)
        if abs(Decimal(str(ws.cell(r, col).value)) - expected) < Decimal("0.005"):
            same += 1
        else:
            different += 1
            print("DIFFERENT: " + name + " " + cur + " sheet " + str(ws.cell(r, col).value) + " expected " + str(expected))
rate_cells = [Decimal(str(ws.cell(5 + i, 8).value)) for i in range(3)]
rates_ok = rate_cells == [rates["USD"], rates["GBP"], rates["JPY"]]
first = next(iter(eur))
print("Example: " + first + " " + str(eur[first].quantize(Decimal("0.01"))) + " EUR = " + str((eur[first] * rates["USD"]).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)) + " USD")
print("Raw answer used:      " + raw.name)
print("Rates in sheet match raw answer: " + ("yes" if rates_ok else "NO"))
print("Prices compared:      " + str(same + different))
print("Same price:           " + str(same))
print("Different:            " + str(different))
good = different == 0 and rates_ok
print("MATCH" if good else "MISMATCH")
sys.exit(0 if good else 1)
