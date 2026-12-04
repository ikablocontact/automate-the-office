"""Builds price_list.xlsx in its 'before' state: six fictional products priced in EUR, and exchange rates
TYPED BY HAND from 12 October 2026 (the real rates of that day, taken from the same API history)."""
import shutil

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.properties import PageSetupProperties

from api_client import get_rates
from sheet_tools import AMBER, CURRENCIES, save_raw

PRODUCTS = [("Desk Lamp", 21.50), ("Ergonomic Mouse", 24.90), ("Laptop Stand", 29.00),
            ("Webcam HD", 39.90), ("Monitor Arm", 52.00), ("Headset", 34.90)]
OLD_DATE = "2026-10-12"

old = get_rates(date=OLD_DATE)
save_raw(old, "frankfurter_typed_by_hand_" + OLD_DATE)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Prices"
ws["A1"] = "Shop price list (fictional shop and prices)"
ws["A1"].font = Font(bold=True, size=14)
ws["A2"] = "Rates typed in by hand · rate date " + OLD_DATE + " · not connected to anything"
ws.merge_cells("A2:J2")
ws["A2"].fill = AMBER
head = PatternFill("solid", fgColor="1F3A5F")
for col, text in zip("ABCDE", ["Product", "EUR", "USD", "GBP", "JPY"]):
    ws[col + "4"] = text
for col, text in zip("GHIJ", ["Currency", "Rate per 1 EUR", "Rate date", "Fetched (UTC)"]):
    ws[col + "4"] = text
for c in list(ws[4][0:5]) + list(ws[4][6:10]):
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = head
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[4].height = 32
for r, (name, eur) in enumerate(PRODUCTS, start=5):
    ws.cell(r, 1, name)
    ws.cell(r, 2, eur).number_format = "0.00"
    ws.cell(r, 3, "=ROUND($B%d*$H$5,2)" % r).number_format = "0.00"
    ws.cell(r, 4, "=ROUND($B%d*$H$6,2)" % r).number_format = "0.00"
    ws.cell(r, 5, "=ROUND($B%d*$H$7,0)" % r).number_format = "#,##0"
for i, cur in enumerate(CURRENCIES):
    r = 5 + i
    ws.cell(r, 7, cur)
    ws.cell(r, 8, old["rates"][cur]).number_format = "General"
    ws.cell(r, 9, OLD_DATE)
    ws.cell(r, 10, "typed by hand")
for col, w in zip("ABCDEFGHIJ", (18, 9, 10, 10, 10, 4, 11, 16, 13, 20)):
    ws.column_dimensions[col].width = w
for row in ws["A5:J10"]:
    for c in row:
        c.alignment = Alignment(horizontal="right" if c.column in (2, 3, 4, 5, 8) else "left")
ws.print_area = "A1:J10"
ws.page_setup.orientation = "landscape"
ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 1
wb.save("price_list.xlsx")
shutil.copy("price_list.xlsx", "price_list_before.xlsx")
print("price_list.xlsx built with the rates of " + OLD_DATE + " typed by hand")
