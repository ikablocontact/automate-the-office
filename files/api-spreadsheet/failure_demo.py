"""Three ways the API call can go wrong, run against a copy of the refreshed workbook.
Case 1 uses an address where nothing listens (a dead server). Cases 2 and 3 are real answers from the live API."""
import shutil

from refresh_sheet import refresh

shutil.copy("price_list.xlsx", "price_list_stale.xlsx")
cases = [
    ("1. Server not reachable (dead address 127.0.0.1:9)", dict(base_url="http://127.0.0.1:9/v2/rates")),
    ("2. Unknown currency XXX (the live API refuses it)", dict(quotes=["USD", "XXX"])),
    ("3. Date 1900-01-01: the live API answers with an empty list", dict(date="1900-01-01")),
]
for title, request in cases:
    print(title)
    refresh("price_list_stale.xlsx", name_prefix="failed_", **request)
    print()
