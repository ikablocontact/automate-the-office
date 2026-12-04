"""Looks at the raw Date column and counts how each cell is really stored: as a number (a real date) or as text.
Reads the file directly with openpyxl, so it does not depend on any spreadsheet program."""
import datetime as dt
import sys

import openpyxl

xlsx = sys.argv[1] if len(sys.argv) > 1 else "dates_export.xlsx"
ws = openpyxl.load_workbook(xlsx)["Orders"]
cells = [ws.cell(r, 3) for r in range(2, ws.max_row + 1)]
numbers = [c for c in cells if isinstance(c.value, (int, float, dt.datetime))]  # openpyxl returns numbers with a date format as datetime
texts = [c for c in cells if isinstance(c.value, str)]
print(f"Date column, cells:    {len(cells)}")
print(f"Number format on all:  {ws['C2'].number_format}")
print()
print(f"Stored as a number:    {len(numbers):>2}   (the format works)")
print(f"Stored as text:        {len(texts):>2}   (the format does nothing)")
