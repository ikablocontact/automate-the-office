"""Shows how the clean formulas read the same text, 03/04/2026, for two sources, and what they do with a contradiction."""
import datetime as dt
import sys

from lo import recalculated

xlsx = sys.argv[1] if len(sys.argv) > 1 else "date_fix.xlsx"
rows = list(recalculated(xlsx)["Orders"].iter_rows(min_row=2, values_only=True))


def show(r):
    day = r[8].strftime("%Y-%m-%d") if isinstance(r[8], dt.datetime) else r[8]
    print(f"{r[0]:<8}{r[1]:<9}{r[3]:<12}{r[5]:>4}{r[6]:>7}  {day}")


print("The same text, 03/04/2026, from two sources")
print()
print(f"{'Order':<8}{'Source':<9}{'Text':<12}{'Day':>4}{'Month':>7}  Date")
for r in rows:
    if r[3] == "03/04/2026":
        show(r)
print()
print("Rule: EU shop = dd/mm/yyyy, US shop = mm/dd/yyyy")
print("A month above 12 is a contradiction:")
for r in rows:
    if r[8] == "CHECK":
        show(r)
