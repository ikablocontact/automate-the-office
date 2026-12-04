"""Builds kpi_dashboard.xlsx from every weekly CSV in a folder.

The script only loads and cleans the data. All the numbers on the dashboard are spreadsheet formulas
(COUNTIFS, SUMIFS, INDEX/MATCH), and the charts read those formulas.

usage: python build_dashboard.py exports [kpi_dashboard.xlsx]"""
import re
import sys
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

folder = Path(sys.argv[1] if len(sys.argv) > 1 else "exports")
out = sys.argv[2] if len(sys.argv) > 2 else "kpi_dashboard.xlsx"
REGIONS = ["North", "South", "East", "West"]

# ---------------------------------------------------------------- 1. load every CSV
files = sorted(folder.glob("orders_*-W*.csv"), key=lambda p: int(re.search(r"-W(\d+)", p.name).group(1)))
frames = []
for f in files:
    df = pd.read_csv(f)                      # columns are read by NAME, so their order does not matter
    df["source_file"] = f.name
    frames.append(df)
raw = pd.concat(frames, ignore_index=True)
raw["order_date"] = pd.to_datetime(raw["order_date"])
week_of = lambda p: int(re.search(r"-W(\d+)", p.name).group(1))
first_week, last_week = week_of(files[0]), week_of(files[-1])

# ---------------------------------------------------------------- 2. clean: duplicates and next-week orders
dups = int(raw.duplicated("order_id").sum())
same_rows = int(raw.drop_duplicates(["order_id", "order_date", "region", "units", "revenue", "refunded"]).shape[0])
if same_rows != raw["order_id"].nunique():
    sys.exit("Same order_id with different values in two files: stop and look at the files")
data = raw.drop_duplicates("order_id", keep="first").copy()
week = data["order_date"].dt.isocalendar().week.astype(int)
held = int((week > last_week).sum())
data = data[week <= last_week].sort_values("order_date").reset_index(drop=True)

def show(label, value, note=""):
    print(f"{label:<19}{value:>5}" + (f"  ({note})" if note else ""))


show("Files read:", len(files), f"W{first_week} to W{last_week}")
show("Rows read:", len(raw))
show("Duplicate orders:", dups, "the same order is in two files")
show("Held back:", held, f"dated after W{last_week}, they come in the next file")
show("Orders kept:", len(data))

# ---------------------------------------------------------------- 3. workbook: Dashboard | Weekly | Data
wb = openpyxl.Workbook()
wd = wb.active
wd.title = "Dashboard"
ww = wb.create_sheet("Weekly")
wdata = wb.create_sheet("Data")

NAVY, INK, GREY, LIGHT = "1F3A5F", "1B2733", "6B7B8C", "EEF3F8"
head_font = Font(bold=True, color="FFFFFF")
head_fill = PatternFill("solid", fgColor=NAVY)

# ---- Data: one row per order; the week number is a formula on the date (ISO weeks)
cols = ["order_id", "order_date", "region", "units", "revenue", "refunded", "week", "source_file"]
wdata.append(cols)
for i, r in enumerate(data.itertuples(index=False), start=2):
    wdata.append([r.order_id, r.order_date.to_pydatetime(), r.region, int(r.units), float(r.revenue), r.refunded,
                  f"=WEEKNUM(B{i},21)", r.source_file])
    wdata.cell(i, 2).number_format = "yyyy-mm-dd hh:mm"
    wdata.cell(i, 5).number_format = "#,##0.00"
    for c in (3, 4, 6, 7):
        wdata.cell(i, c).alignment = Alignment(horizontal="center")
for c in wdata[1]:
    c.font, c.fill = head_font, head_fill
    c.alignment = Alignment(horizontal="center")
for col, w in zip("ABCDEFGH", (11, 18, 10, 8, 11, 11, 8, 22)):
    wdata.column_dimensions[col].width = w
wdata.freeze_panes = "A2"
wdata.print_area = "A1:H24"
wdata.page_setup.orientation = "landscape"
wdata.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
wdata.page_setup.fitToHeight = 1

# ---- Weekly: one row per week, plus the regions of the week shown on the dashboard
weeks = sorted(set(int(x) for x in data["order_date"].dt.isocalendar().week))
n = len(weeks)
last = n + 1
ww.append(["Week", "Orders", "Revenue", "Avg order value", "Refunded orders", "Refund rate"])
for i, w in enumerate(weeks, start=2):
    ww.append([w,
               f"=COUNTIFS(Data!$G:$G,A{i})",
               f"=SUMIFS(Data!$E:$E,Data!$G:$G,A{i})",
               f"=C{i}/B{i}",
               f'=COUNTIFS(Data!$G:$G,A{i},Data!$F:$F,"Yes")',
               f"=E{i}/B{i}"])
    ww.cell(i, 3).number_format = "#,##0.00"
    ww.cell(i, 4).number_format = "#,##0.00"
    ww.cell(i, 6).number_format = "0.0%"
    ww.cell(i, 1).alignment = Alignment(horizontal="center")
ww["H1"], ww["I1"] = "Regions, week shown", "Revenue"
for j, reg in enumerate(REGIONS, start=2):
    ww.cell(j, 8, reg)
    ww.cell(j, 9, f"=SUMIFS(Data!$E:$E,Data!$G:$G,Dashboard!$C$4,Data!$C:$C,H{j})")
    ww.cell(j, 9).number_format = "#,##0.00"
for c in list(ww[1][:6]) + list(ww[1][7:9]):
    c.font, c.fill = head_font, head_fill
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ww.row_dimensions[1].height = 32
for col, w in zip("ABCDEFGHI", (8, 9, 12, 12, 12, 11, 3, 20, 12)):
    ww.column_dimensions[col].width = w
ww.print_area = f"A1:I{max(last, 5) + 1}"
ww.page_setup.orientation = "landscape"
ww.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
ww.page_setup.fitToHeight = 1

# ---- Dashboard: the week shown, four KPI tiles, four charts
wd.sheet_view.showGridLines = False
wd.column_dimensions["A"].width = 2
for col in "BCDEFGHIJKLM":
    wd.column_dimensions[col].width = 14
wd.row_dimensions[1].height = 34
wd.row_dimensions[2].height = 20
wd.row_dimensions[3].height = 8
wd.row_dimensions[4].height = 24
wd.row_dimensions[5].height = 10
wd.row_dimensions[6].height = 20
wd.row_dimensions[7].height = 42
wd.row_dimensions[8].height = 22
wd.row_dimensions[9].height = 12
for r in range(1, 40):
    for c in range(1, 15):
        wd.cell(r, c).fill = PatternFill("solid", fgColor="FFFFFF")

wd.merge_cells("B1:M1")
wd["B1"] = "Weekly KPI Dashboard"
wd["B1"].font = Font(size=22, bold=True, color=NAVY)
wd["B1"].alignment = Alignment(vertical="center")
wd.merge_cells("B2:M2")
wd["B2"] = f'="Fictional online shop · weeks "&MIN(Weekly!$A$2:$A${last})&" to "&MAX(Weekly!$A$2:$A${last})&" · built from weekly CSV exports"'
wd["B2"].font = Font(size=11, color=GREY)

wd["B4"] = "Week shown"
wd["B4"].font = Font(size=12, bold=True, color=INK)
wd["B4"].alignment = Alignment(vertical="center")
wd["C4"] = f"=MAX(Weekly!$A$2:$A${last})"
wd["C4"].font = Font(size=14, bold=True, color=NAVY)
wd["C4"].alignment = Alignment(horizontal="center", vertical="center")
wd["C4"].fill = PatternFill("solid", fgColor="FFF3C4")
wd["C4"].border = Border(*(Side(style="thin", color="C9A400"),) * 4)
wd.merge_cells("D4:H4")
wd["D4"] = "Latest week by default. Type another week number to look back."
wd["D4"].font = Font(size=10, italic=True, color=GREY)
wd["D4"].alignment = Alignment(vertical="center", indent=1)
dv = DataValidation(type="list", formula1=f"=Weekly!$A$2:$A${last}", allow_blank=False)
wd.add_data_validation(dv)
dv.add("C4")

WK, ROW = f"Weekly!$A$2:$A${last}", lambda col: f"Weekly!${col}$2:${col}${last}"
tiles = [  # (first column, label, Weekly column, value format, delta formula kind, delta format)
    ("B", "Revenue", "C", "#,##0.00", "pct", '+0.0%" vs previous week";-0.0%" vs previous week"'),
    ("E", "Orders", "B", "#,##0", "pct", '+0.0%" vs previous week";-0.0%" vs previous week"'),
    ("H", "Average order value", "D", "#,##0.00", "pct", '+0.0%" vs previous week";-0.0%" vs previous week"'),
    ("K", "Refund rate", "F", "0.0%", "pp", '+0.0" pp vs previous week";-0.0" pp vs previous week"'),
]
card = PatternFill("solid", fgColor=LIGHT)
for first, label, wcol, vfmt, kind, dfmt in tiles:
    c0 = openpyxl.utils.column_index_from_string(first)
    last_col = openpyxl.utils.get_column_letter(c0 + 2)
    for r in (6, 7, 8):
        wd.merge_cells(f"{first}{r}:{last_col}{r}")
        for c in range(c0, c0 + 3):
            wd.cell(r, c).fill = card
    wd[f"{first}6"] = label
    wd[f"{first}6"].font = Font(size=11, bold=True, color=GREY)
    now = f"INDEX({ROW(wcol)},MATCH($C$4,{WK},0))"
    prev = f"INDEX({ROW(wcol)},MATCH($C$4-1,{WK},0))"
    wd[f"{first}7"] = "=" + now
    wd[f"{first}7"].number_format = vfmt
    wd[f"{first}7"].font = Font(size=26, bold=True, color=INK)
    wd[f"{first}8"] = f"={first}7/{prev}-1" if kind == "pct" else f"=({first}7-{prev})*100"
    wd[f"{first}8"].number_format = dfmt
    wd[f"{first}8"].font = Font(size=11, bold=True, color=GREY)
    for r in (6, 7, 8):
        wd[f"{first}{r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    good, bad = ("<0", ">0") if kind == "pp" else (">0", "<0")   # a rising refund rate is bad news
    wd.conditional_formatting.add(f"{first}8", FormulaRule(formula=[f"{first}8{good}"], font=Font(bold=True, color="1E8E5A")))
    wd.conditional_formatting.add(f"{first}8", FormulaRule(formula=[f"{first}8{bad}"], font=Font(bold=True, color="C0392B")))


def style_chart(ch, title, color, yfmt):
    ch.title = title
    ch.legend = None
    ch.width, ch.height = 16.3, 6.8
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.y_axis.number_format = yfmt
    ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="DDE3EA"))
    for s in ch.series:
        s.graphicalProperties.line.solidFill = color
        s.graphicalProperties.solidFill = color


def line_chart(title, col, color, yfmt):
    ch = LineChart()
    ch.add_data(Reference(ww, min_col=col, min_row=1, max_row=last), titles_from_data=True)
    ch.set_categories(Reference(ww, min_col=1, min_row=2, max_row=last))
    style_chart(ch, title, color, yfmt)
    s = ch.series[0]
    s.marker.symbol, s.marker.size = "circle", 7
    s.marker.graphicalProperties.solidFill = color
    s.marker.graphicalProperties.line.solidFill = color
    s.graphicalProperties.line.width = 28000
    s.smooth = False
    ch.x_axis.title = "ISO week"
    return ch


rev = line_chart("Revenue per week", 3, NAVY, "#,##0")
wd.add_chart(rev, "B10")

reg = BarChart()
reg.type = "col"
reg.add_data(Reference(ww, min_col=9, min_row=1, max_row=5), titles_from_data=True)
reg.set_categories(Reference(ww, min_col=8, min_row=2, max_row=5))
style_chart(reg, "Revenue by region, week shown", "2A9D8F", "#,##0")
reg.gapWidth = 60
reg.dataLabels = DataLabelList()
reg.dataLabels.showVal = True
reg.dataLabels.showSerName = reg.dataLabels.showCatName = reg.dataLabels.showLegendKey = False
wd.add_chart(reg, "H10")

orders_ch = BarChart()
orders_ch.type = "col"
orders_ch.add_data(Reference(ww, min_col=2, min_row=1, max_row=last), titles_from_data=True)
orders_ch.set_categories(Reference(ww, min_col=1, min_row=2, max_row=last))
style_chart(orders_ch, "Orders per week", "5B8DEF", "0")
orders_ch.gapWidth = 60
orders_ch.x_axis.title = "ISO week"
wd.add_chart(orders_ch, "B24")

rr = line_chart("Refund rate per week", 6, "C0392B", "0%")
rr.y_axis.scaling.min = 0
wd.add_chart(rr, "H24")

wd.print_area = "A1:N38"
wd.page_setup.orientation = "landscape"
wd.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
wd.page_setup.fitToWidth = 1
wd.page_setup.fitToHeight = 1
wd.page_margins.left = wd.page_margins.right = wd.page_margins.top = wd.page_margins.bottom = 0.2

wb.calculation.fullCalcOnLoad = True
wb.save(out)
print(f"Saved: {out}")
