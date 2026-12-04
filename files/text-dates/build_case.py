"""Builds the case files for the date video (all data is fictional):
  dates_export.xlsx  the raw export: 30 orders, the Date column in several different formats (what the viewer starts with)
  date_fix.xlsx      the same export plus the formula columns that clean the dates
  truth.csv          the real date of each order, known because we generated the text from it
The mess is on purpose: every format below is one reason why 'change the format' does nothing."""
import csv
import datetime as dt

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.properties import PageSetupProperties

NBSP = chr(160)
EPOCH = dt.date(1899, 12, 30)  # serial number 0 in Excel and LibreOffice (for modern dates)


def d(y, m, day):
    return dt.date(y, m, day)


def serial(x):
    return (x - EPOCH).days


# (true date, source, kind, value as exported)
EU, US, WEB = "EU shop", "US shop", "Web"
ROWS = [
    # dd/mm/yyyy from the EU shop (4 of 7 are ambiguous: both parts are 12 or less)
    (d(2026, 3, 25), EU, "slash", "25/03/2026"),
    (d(2026, 4, 3), EU, "slash", "03/04/2026"),
    (d(2026, 5, 7), EU, "slash", "07/05/2026"),
    (d(2026, 4, 14), EU, "slash", "14/04/2026"),
    (d(2026, 3, 9), EU, "slash", "09/03/2026"),
    (d(2026, 5, 21), EU, "slash", "21/05/2026"),
    (d(2026, 4, 11), EU, "slash", " 11/04/2026 "),
    # mm/dd/yyyy from the US shop (3 ambiguous) + one row whose Source label is wrong
    (d(2026, 3, 4), US, "slash", "03/04/2026"),
    (d(2026, 4, 22), US, "slash", "04/22/2026"),
    (d(2026, 5, 6), US, "slash", "05/06/2026"),
    (d(2026, 3, 18), US, "slash", "03/18/2026"),
    (d(2026, 4, 8), US, "slash", "04/08/2026"),
    (d(2026, 5, 27), US, "slash", "05/27/2026"),
    (d(2026, 3, 25), US, "slash", "25/03/2026"),      # labelled US but written day first: the formula must flag it
    # ISO yyyy-mm-dd
    (d(2026, 3, 12), WEB, "iso", "2026-03-12"),
    (d(2026, 4, 2), WEB, "iso", "2026-04-02"),
    (d(2026, 4, 29), WEB, "iso", "2026-04-29 "),
    (d(2026, 5, 13), WEB, "iso", "2026-05-13"),
    (d(2026, 5, 19), WEB, "iso", NBSP + "2026-05-19"),
    # month names
    (d(2026, 3, 18), WEB, "name", "18 Mar 2026"),
    (d(2026, 4, 5), WEB, "name", "5 Apr 2026"),
    (d(2026, 4, 30), WEB, "name", "30 Apr 2026" + NBSP),
    (d(2026, 3, 31), WEB, "name", "March 31, 2026"),
    (d(2026, 5, 4), WEB, "name", "May 4, 2026"),
    (d(2026, 4, 16), WEB, "name", "April 16, 2026"),
    # serial numbers: three real numbers, two text
    (d(2026, 3, 20), WEB, "num", serial(d(2026, 3, 20))),
    (d(2026, 4, 9), WEB, "num", serial(d(2026, 4, 9))),
    (d(2026, 5, 15), WEB, "num", serial(d(2026, 5, 15))),
    (d(2026, 4, 24), WEB, "numtext", str(serial(d(2026, 4, 24)))),
    (d(2026, 5, 11), WEB, "numtext", str(serial(d(2026, 5, 11))) + " "),
]
assert len(ROWS) == 30
# deterministic shuffle so the formats are mixed, not grouped (7 and 30 share no factor)
ORDER = [ROWS[(i * 7) % 30] for i in range(30)]
assert len({(i * 7) % 30 for i in range(30)}) == 30

MONTHS = "JanFebMarAprMayJunJulAugSepOctNovDec"
# the month-name lookup must match only at positions 1, 4, 7 ... (never across two names)
for k, name in enumerate(["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]):
    assert MONTHS.upper().find(name.upper()) == 3 * k and MONTHS.upper().count(name.upper()) == 1, name

HEAD_FILL = PatternFill("solid", fgColor="1F3A5F")
RED = PatternFill("solid", bgColor="F8B4B4", fgColor="F8B4B4")


def style_header(ws, ncols):
    for c in ws[1][:ncols]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEAD_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1


def write_export(ws):
    ws.title = "Orders"
    ws.append(["Order ID", "Source", "Date (as exported)"])
    for i, (truth, source, kind, value) in enumerate(ORDER):
        ws.append([f"A-{2001 + i}", source, value])
        ws.cell(i + 2, 3).number_format = "yyyy-mm-dd"   # the "fix" everybody tries first: a date format on the whole column
    for col, w in zip("ABC", (11, 11, 22)):
        ws.column_dimensions[col].width = w


# ---------------------------------------------------------------- the raw export
wb = openpyxl.Workbook()
write_export(wb.active)
style_header(wb.active, 3)
for col, w in zip("ABC", (16, 16, 40)):   # wider than in the full workbook, so the picture of the raw export is not a thin strip
    wb.active.column_dimensions[col].width = w
wb.active.print_area = "A1:C31"
wb.save("dates_export.xlsx")

# ---------------------------------------------------------------- the workbook with the formulas
wb = openpyxl.Workbook()
ws = wb.active
write_export(ws)
for j, h in enumerate(["Cleaned text", "Format", "Day", "Month", "Year", "Date (clean)"]):
    ws.cell(1, 4 + j, h)
style_header(ws, 9)
for r in range(2, 32):
    ws[f"D{r}"] = f'=TRIM(SUBSTITUTE(C{r},_xlfn.UNICHAR(160)," "))'
    ws[f"E{r}"] = (f'=IF(LEN(D{r})=5,"serial",IF(MID(D{r},5,1)="-","ISO",IF(MID(D{r},3,1)="/","slash",'
                   f'IF(ISNUMBER(-LEFT(D{r},1)),"day-month-name","month-name"))))')
    ws[f"F{r}"] = (f'=IF(E{r}="ISO",VALUE(MID(D{r},9,2)),IF(E{r}="slash",VALUE(IF(B{r}="EU shop",LEFT(D{r},2),MID(D{r},4,2))),'
                   f'IF(E{r}="day-month-name",VALUE(LEFT(D{r},FIND(" ",D{r})-1)),'
                   f'IF(E{r}="month-name",VALUE(MID(D{r},FIND(" ",D{r})+1,FIND(",",D{r})-FIND(" ",D{r})-1)),""))))')
    ws[f"G{r}"] = (f'=IF(E{r}="ISO",VALUE(MID(D{r},6,2)),IF(E{r}="slash",VALUE(IF(B{r}="EU shop",MID(D{r},4,2),LEFT(D{r},2))),'
                   f'IF(E{r}="day-month-name",(SEARCH(MID(D{r},FIND(" ",D{r})+1,3),"{MONTHS}")+2)/3,'
                   f'IF(E{r}="month-name",(SEARCH(LEFT(D{r},3),"{MONTHS}")+2)/3,""))))')
    ws[f"H{r}"] = f'=IF(E{r}="serial","",IF(E{r}="ISO",VALUE(LEFT(D{r},4)),VALUE(RIGHT(D{r},4))))'
    ws[f"I{r}"] = f'=IF(E{r}="serial",VALUE(D{r}),IF(G{r}>12,"CHECK",DATE(H{r},G{r},F{r})))'
    ws[f"I{r}"].number_format = "yyyy-mm-dd"
    ws[f"I{r}"].alignment = Alignment(horizontal="right")
    for col in "DE":
        ws[f"{col}{r}"].alignment = Alignment(horizontal="left")
    for col in "FGH":
        ws[f"{col}{r}"].alignment = Alignment(horizontal="center")
for col, w in zip("DEFGHI", (18, 16, 6, 8, 7, 13)):
    ws.column_dimensions[col].width = w
ws.conditional_formatting.add("I2:I31", FormulaRule(formula=['I2="CHECK"'], fill=RED))
ws.print_area = "A1:I31"
wb.save("date_fix.xlsx")

with open("truth.csv", "w", newline="", encoding="utf-8") as fh:
    w = csv.writer(fh)
    w.writerow(["order_id", "source", "true_date"])
    for i, (truth, source, kind, value) in enumerate(ORDER):
        w.writerow([f"A-{2001 + i}", source, truth.isoformat()])
print("dates_export.xlsx, date_fix.xlsx, truth.csv written:", len(ORDER), "orders")
