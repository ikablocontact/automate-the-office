"""Builds expenses_before.xlsx: the messy sheet. 45 fictional expenses in three month blocks, with subtotal rows in the
middle of the data, amounts stored as text, mixed dates (some real, some text) and inconsistent category spellings."""
import datetime as dt

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from data import MONTHS, RAW

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Expenses"

ws["A1"] = "MY EXPENSES 2026 (Jul - Sep)"
ws.merge_cells("A1:E1")
ws["A1"].font = Font(bold=True, size=14)
ws["A1"].alignment = Alignment(horizontal="center")
for col, h in zip("ABCDE", ["Date", "Description", "Category", "Amount", "Method"]):
    c = ws[f"{col}3"]
    c.value = h
    c.font = Font(bold=True)
    c.fill = PatternFill("solid", fgColor="D9D9D9")

row = 4
first = row
for year, month, label, short in MONTHS:
    ws.cell(row, 1, label).font = Font(bold=True, color="FFFFFF")
    for col in range(1, 6):
        ws.cell(row, col).fill = PatternFill("solid", fgColor="2F5597")
    row += 1
    start = row
    for r in [x for x in RAW if x["month"] == month]:
        d = ws.cell(row, 1, r["date"])
        if isinstance(r["date"], dt.date):
            d.number_format = "yyyy-mm-dd"
        ws.cell(row, 2, r["desc"])
        ws.cell(row, 3, r["cat"])
        a = ws.cell(row, 4, r["amount"])
        if not isinstance(r["amount"], str):
            a.number_format = "#,##0.00"
        ws.cell(row, 5, r["method"])
        row += 1
    ws.cell(row, 3, f"Subtotal {short}").font = Font(bold=True)
    s = ws.cell(row, 4, f"=SUM(D{start}:D{row - 1})")
    s.number_format = "#,##0.00"
    s.font = Font(bold=True)
    for col in range(1, 6):
        ws.cell(row, col).fill = PatternFill("solid", fgColor="FFF2CC")
    row += 2   # one blank row between months

last = row - 2
ws.cell(row, 3, "TOTAL").font = Font(bold=True, size=12)
t = ws.cell(row, 4, f"=SUM(D{first}:D{last})")
t.number_format = "#,##0.00"
t.font = Font(bold=True, size=12)
for col, w in zip("ABCDE", [14, 18, 16, 12, 11]):
    ws.column_dimensions[col].width = w
ws.sheet_view.showGridLines = True
wb.save("expenses_before.xlsx")
print("expenses_before.xlsx: total row", row, "- data rows", first, "to", last)
