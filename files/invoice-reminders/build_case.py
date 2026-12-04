"""Builds invoices_start.xlsx: 16 fictional invoices for the overdue-reminder case.
Everything is fictional. Addresses use the reserved '.example' domain, which can never be a real mailbox.
The report date is a fixed cell (not TODAY()) so the sheet shows the same result every time."""
import shutil
from datetime import date

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.properties import PageSetupProperties

REPORT_DATE = date(2026, 11, 17)

# invoice, client, email, amount, due, paid_on, last_stage_sent, last_sent_on
INVOICES = [
    ("INV-2001", "Bluebird Bakery",    "billing@bluebird.example",     1240.00, date(2026, 10, 5),  None, None, None),   # 43 days -> 3
    ("INV-2002", "Harbor Print Shop",  "accounts@harborprint.example",  860.50, date(2026, 10, 30), None, None, None),   # 18 days -> 2
    ("INV-2003", "Pine & Oak Studio",  "office@pineoak.example",       2100.00, date(2026, 11, 12), None, None, None),   # 5 days  -> 1
    ("INV-2004", "Greenfield Clinic",  "admin@greenfield.example",      540.00, date(2026, 11, 17), None, None, None),   # due today: not overdue
    ("INV-2005", "Lumen Photo",        "hello@lumenphoto.example",      315.75, date(2026, 11, 25), None, None, None),   # not due yet
    ("INV-2006", "Cedar Hill Garage",  "billing@cedarhill.example",    1780.00, date(2026, 10, 15), date(2026, 10, 20), None, None),  # paid
    ("INV-2007", "Maple Street Books", "shop@maplebooks.example",       429.90, date(2026, 11, 10), None, None, None),   # 7 days  -> 2 (boundary)
    ("INV-2008", "Sunrise Yoga",       "team@sunriseyoga.example",      150.00, date(2026, 11, 16), None, None, None),   # 1 day   -> 1 (boundary)
    ("INV-2009", "Delta Tile Works",   "accounts@deltatile.example",   3420.00, date(2026, 10, 18), None, None, None),   # 30 days -> 3 (boundary)
    ("INV-2010", "Orchard Cafe",       "orchardcafe.example",            96.40, date(2026, 11, 1),  None, None, None),   # bad email
    ("INV-2011", "Nova Dental",        "frontdesk@novadental.example",  725.00, date(2026, 11, 3),  None, 2, date(2026, 11, 10)),  # 14 days, stage 2 already sent
    ("INV-2012", "Riverbend Tours",    "bookings@riverbend.example",   1150.00, date(2026, 11, 14), None, None, None),   # 3 days  -> 1
    ("INV-2013", "Kite & Co",          "finance@kiteco.example",        275.00, date(2026, 9, 28),  None, None, None),   # 50 days -> 3
    ("INV-2014", "Summit Gym",         "billing@summitgym.example",    2640.00, date(2026, 11, 30), None, None, None),   # not due yet
    ("INV-2015", "Willow Tea",         "orders@willowtea.example",       88.00, date(2026, 11, 9),  date(2026, 11, 11), None, None),  # paid
    ("INV-2016", "Ferris Hardware",    "accounts@ferris.example",      1905.20, date(2026, 11, 5),  None, 1, date(2026, 11, 8)),  # 12 days, stage 1 sent -> 2
]

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Invoices"
headers = ["Invoice", "Client", "Email", "Amount (EUR)", "Due date", "Paid on", "Last stage sent", "Last sent on",
           "Days overdue", "Stage now", "Action"]
ws.append(headers)
for r, (inv, client, email, amount, due, paid, stage, sent_on) in enumerate(INVOICES, start=2):
    ws.append([inv, client, email, amount, due, paid, stage, sent_on,
               f'=IF(F{r}<>"",0,MAX(0,$N$1-E{r}))',
               f"=IF(I{r}=0,0,IF(I{r}>=30,3,IF(I{r}>=7,2,1)))",
               f'=IF(J{r}=0,"none",IF(ISERROR(SEARCH("@",C{r})),"BAD EMAIL",IF(J{r}>N(G{r}),"SEND stage "&J{r},"already sent")))'])
    ws.cell(r, 4).number_format = "#,##0.00"
    for c in (5, 6, 8):
        ws.cell(r, c).number_format = "yyyy-mm-dd"
        ws.cell(r, c).alignment = Alignment(horizontal="center")
    for c in (7, 9, 10):
        ws.cell(r, c).alignment = Alignment(horizontal="center")

ws["M1"] = "Report date"
ws["N1"] = REPORT_DATE
ws["N1"].number_format = "yyyy-mm-dd"
ws["M1"].font = Font(bold=True)
ws["M2"] = "Fixed, not =TODAY()"
ws["M2"].font = Font(italic=True, color="666666", size=9)

head_fill = PatternFill("solid", fgColor="1F3A5F")
for c in ws[1][:11]:
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = head_fill
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[1].height = 32
for col, w in zip("ABCDEFGHIJKLMN", (10, 19, 28, 13, 12, 12, 10, 12, 9, 8, 15, 3, 12, 12)):
    ws.column_dimensions[col].width = w

green = PatternFill("solid", bgColor="CDEFD3", fgColor="CDEFD3")
red = PatternFill("solid", bgColor="F8B4B4", fgColor="F8B4B4")
amber = PatternFill("solid", bgColor="FCE8B2", fgColor="FCE8B2")
ws.conditional_formatting.add("K2:K17", FormulaRule(formula=['LEFT(K2,4)="SEND"'], fill=green))
ws.conditional_formatting.add("K2:K17", FormulaRule(formula=['K2="BAD EMAIL"'], fill=red))
ws.conditional_formatting.add("K2:K17", FormulaRule(formula=['K2="already sent"'], fill=amber))
ws.freeze_panes = "A2"
ws.print_area = "A1:N17"
ws.page_setup.orientation = "landscape"
ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 1

wb.save("invoices_start.xlsx")
shutil.copy("invoices_start.xlsx", "invoices.xlsx")
print(f"invoices_start.xlsx: {len(INVOICES)} invoices")
