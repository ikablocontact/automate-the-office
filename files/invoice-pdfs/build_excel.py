"""Writes results_v2.csv to invoices.xlsx: problem rows first, one colour per status."""
import csv
from datetime import date
from decimal import Decimal

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.properties import PageSetupProperties

rows = list(csv.DictReader(open("results_v2.csv", encoding="utf-8")))
rank = {"REVIEW": 0, "NO TEXT": 1, "OK": 2}
rows.sort(key=lambda r: (rank[r["status"]], r["file"]))

wb = Workbook()
ws = wb.active
ws.title = "Invoices"
head = ["File", "Supplier", "Invoice no.", "Date", "Total", "Status", "Note"]
ws.append(head)
fills = {"OK": "DFF5E8", "REVIEW": "FFF1C2", "NO TEXT": "FFD9D9"}
for r in rows:
    d = date.fromisoformat(r["date"]) if r["date"] else None
    t = float(Decimal(r["total"])) if r["total"] else None
    ws.append([r["file"], r["vendor"] or None, r["invoice_no"] or None, d, t, r["status"], r["note"] or None])
for c in ws[1]:
    c.font = Font(bold=True, color="FFFFFF", size=12)
    c.fill = PatternFill("solid", fgColor="1F3A5F")
for row in ws.iter_rows(min_row=2):
    row[5].fill = PatternFill("solid", fgColor=fills[row[5].value])
    row[3].number_format = "yyyy-mm-dd"
    row[4].number_format = "#,##0.00"
    row[4].alignment = Alignment(horizontal="right")
for col, w in zip("ABCDEFG", [14, 26, 14, 13, 13, 12, 30]):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A2"
ws.page_setup.orientation = "landscape"
ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
wb.save("invoices.xlsx")
print("invoices.xlsx written:", len(rows), "rows")
