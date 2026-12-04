"""Builds four real pivot tables (LibreOffice calls them DataPilot) over sales.csv, driving LibreOffice through UNO.
Run it with the Python that ships with LibreOffice (plain Python cannot import `uno`):
    "C:\\Program Files\\LibreOffice\\program\\python.exe" build_pivots.py
Writes sales_pivots.xlsx, layout.txt (the field layout of each pivot table) and prints what each pivot table shows."""
import csv
import json
import subprocess
import sys
import time
from pathlib import Path

import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.sheet.DataPilotFieldOrientation import COLUMN, DATA, PAGE, ROW
from com.sun.star.sheet.GeneralFunction import AVERAGE, COUNT, SUM
from com.sun.star.table import CellAddress

HERE = Path(__file__).resolve().parent
PORT = 2093
PROFILE = Path("C:/Temp/lo_profile_3")

# One entry per question: which field goes where. The same list also writes layout.txt, so the video shows what was really used.
QUESTIONS = [
    {"name": "Q1", "sheet": "Q1 Region", "question": "Which region sells the most?",
     "rows": ["Region"], "columns": [], "values": [("Revenue", "Sum")], "filter": None},
    {"name": "Q2", "sheet": "Q2 Category", "question": "How big is the average order in each category?",
     "rows": ["Category"], "columns": [], "values": [("Order ID", "Count"), ("Revenue", "Average")], "filter": None},
    {"name": "Q3", "sheet": "Q3 Region x Category", "question": "Which category sells best in each region?",
     "rows": ["Region"], "columns": ["Category"], "values": [("Revenue", "Sum")], "filter": None},
    {"name": "Q4", "sheet": "Q4 Months West", "question": "How does revenue change by month in the West?",
     "rows": ["Month"], "columns": [], "values": [("Revenue", "Sum")], "filter": ("Region", "West")},
]
FUNCS = {"Sum": SUM, "Count": COUNT, "Average": AVERAGE}


def prop(name, value):
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


def start_office():
    PROFILE.mkdir(parents=True, exist_ok=True)
    user = PROFILE / "user"
    user.mkdir(exist_ok=True)
    # English interface and en-US locale: labels must read "Total Result" and numbers 1,234.56
    (user / "registrymodifications.xcu").write_text(
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
        '<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooSetupSystemLocale" oor:op="fuse"><value>en-US</value></prop></item>\n'
        '<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooLocale" oor:op="fuse"><value>en-US</value></prop></item>\n'
        '<item oor:path="/org.openoffice.Office.Linguistic/General"><prop oor:name="UILocale" oor:op="fuse"><value>en-US</value></prop></item>\n'
        '</oor:items>\n', encoding="utf-8")
    proc = subprocess.Popen(["soffice", "-env:UserInstallation=" + PROFILE.as_uri(), "--headless", "--norestore", "--nologo",
                             f"--accept=socket,host=localhost,port={PORT};urp;"],
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    for _ in range(60):
        try:
            ctx = resolver.resolve(f"uno:socket,host=localhost,port={PORT};urp;StarOffice.ComponentContext")
            return proc, ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        except Exception:
            time.sleep(1)
    proc.kill()
    sys.exit("Could not connect to LibreOffice")


def load_csv(doc):
    sheet = doc.Sheets.getByIndex(0)
    sheet.Name = "Data"
    with open(HERE / "sales.csv", newline="", encoding="utf-8") as f:
        rows = list(csv.reader(f))
    data = [rows[0]] + [[r[0], r[1], r[2], r[3], r[4], float(r[5]), float(r[6])] for r in rows[1:]]
    last_col = len(rows[0]) - 1
    sheet.getCellRangeByPosition(0, 0, last_col, len(data) - 1).setDataArray(tuple(tuple(r) for r in data))
    sheet.getColumns().OptimalWidth = True
    sheet.getCellRangeByPosition(6, 1, 6, len(data) - 1).NumberFormat = 4        # #,##0.00
    head = sheet.getCellRangeByPosition(0, 0, last_col, 0)
    head.CharWeight = 150
    return sheet, uno.createUnoStruct("com.sun.star.table.CellRangeAddress", sheet.RangeAddress.Sheet, 0, 0, last_col, len(data) - 1)


def add_pivot(doc, source_sheet, source_range, q):
    doc.Sheets.insertNewByName(q["sheet"], doc.Sheets.Count)
    sheet = doc.Sheets.getByName(q["sheet"])
    tables = sheet.getDataPilotTables()
    desc = tables.createDataPilotDescriptor()
    desc.setSourceRange(source_range)
    fields = desc.getDataPilotFields()
    for name in q["rows"]:
        fields.getByName(name).Orientation = ROW
    for name in q["columns"]:
        fields.getByName(name).Orientation = COLUMN
    for name, func in q["values"]:
        f = fields.getByName(name)
        f.Orientation = DATA
        f.Function = FUNCS[func]
    if len(q["values"]) > 1:       # several value fields: put them side by side (columns) instead of stacked
        fields.getByName("Data").Orientation = COLUMN
    if q["filter"]:
        fields.getByName(q["filter"][0]).Orientation = PAGE
    tables.insertNewByName(q["name"], CellAddress(sheet.RangeAddress.Sheet, 0, 2), desc)
    table = tables.getByName(q["name"])
    if q["filter"]:       # the page-field selection is set on the live table, then the table is refreshed
        f = table.getDataPilotFields().getByName(q["filter"][0])
        for i in range(f.Items.Count):
            it = f.Items.getByIndex(i)
            it.IsHidden = it.Name != q["filter"][1]
        table.refresh()
    sheet.getColumns().OptimalWidth = True
    sheet.getCellByPosition(0, 0).String = q["question"]      # written after the widths, so the long title does not widen column A
    sheet.getCellByPosition(0, 0).CharWeight = 150
    return sheet, table


def read_pivot(sheet, table):
    a = table.getOutputRange()
    grid = [list(r) for r in sheet.getCellRangeByPosition(a.StartColumn, a.StartRow, a.EndColumn, a.EndRow).getDataArray()]
    grid = [[round(v, 2) if isinstance(v, float) else v for v in r] for r in grid]
    return [r for r in grid if any(v not in ("", None) for v in r) and r[0] not in (None, "Filter")]   # drop empty rows and the Filter button


PIVOT_OUT, REFRESH_OUT = [], []      # what is printed, kept for salidas/pivots.txt and salidas/refresh.txt


def say(buf, text=""):
    print(text)
    buf.append(text)


def show(title, grid):
    say(PIVOT_OUT, title)
    widths = [max(len(str(r[i])) for r in grid) for i in range(len(grid[0]))]
    for r in grid:
        cells = []
        for i, v in enumerate(r):
            v = f"{v:,.2f}" if isinstance(v, float) else str(v)
            cells.append(v.rjust(widths[i] + 2) if i else v.ljust(widths[i] + 2))
        say(PIVOT_OUT, "  " + "".join(cells).rstrip())
    say(PIVOT_OUT)


def layout_text():
    lines = []
    for n, q in enumerate(QUESTIONS, 1):
        lines.append(f"Question {n}: {q['question']}")
        lines.append(f"  Rows:    {', '.join(q['rows'])}")
        if q["columns"]:
            lines.append(f"  Columns: {', '.join(q['columns'])}")
        lines.append("  Values:  " + ", ".join(f"{fn} of {fld}" for fld, fn in q["values"]))
        if q["filter"]:
            lines.append(f"  Filter:  {q['filter'][0]} = {q['filter'][1]}")
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def main():
    (HERE / "layout.txt").write_text(layout_text(), encoding="utf-8")
    proc, desktop = start_office()
    try:
        doc = desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, (prop("Hidden", True),))
        styles = doc.StyleFamilies
        default = styles.getByName("CellStyles").getByName("Default")
        default.CharHeight = 16                      # big text: the video zooms into these sheets
        page = styles.getByName("PageStyles").getByName("Default")
        page.IsLandscape = True
        page.Width, page.Height = 29700, 21000       # A4 landscape (1/100 mm)
        page.HeaderIsOn = page.FooterIsOn = False
        page.PrintGrid = True
        data_sheet, rng = load_csv(doc)
        results = {}
        for q in QUESTIONS:
            sheet, table = add_pivot(doc, data_sheet, rng, q)
            results[q["name"]] = (sheet, table)
            if len(q["values"]) > 1:        # show the count as a whole number
                a = table.getOutputRange()
                sheet.getCellRangeByPosition(a.StartColumn + 1, a.StartRow + 2, a.StartColumn + 1, a.EndRow).NumberFormat = 3
            show(f"{q['name']}  {q['question']}", read_pivot(sheet, table))
        out = HERE / "sales_pivots.xlsx"
        doc.storeToURL(out.as_uri(), (prop("FilterName", "Calc MS Excel 2007 XML"),))
        doc.storeToURL((HERE / "sales_pivots.ods").as_uri(), (prop("FilterName", "calc8"),))   # the sheets in the video are rendered from this one
        (HERE / "pivot_values.json").write_text(json.dumps({k: read_pivot(*v) for k, v in results.items()}), encoding="utf-8")

        # Refresh test (done after saving, so the saved file is not changed)
        sheet, table = results["Q1"]
        a = table.getOutputRange()
        grid = sheet.getCellRangeByPosition(a.StartColumn, a.StartRow, a.EndColumn, a.EndRow).getDataArray()
        west_row = next(i for i, r in enumerate(grid) if r[0] == "West")

        def west_total():
            return sheet.getCellByPosition(a.StartColumn + 1, a.StartRow + west_row).Value
        rows_col = [r[3] for r in data_sheet.getCellRangeByPosition(0, 0, 6, 160).getDataArray()]
        order = rows_col.index("West")                                       # first West order
        cell = data_sheet.getCellByPosition(6, order)
        old_cell = cell.Value
        before = west_total()
        cell.Value = old_cell + 1000
        say(REFRESH_OUT, "Refresh test: add 1,000.00 to the revenue of one West order in the Data sheet")
        say(REFRESH_OUT, f"  Source cell G{order + 1}:         {old_cell:,.2f} -> {cell.Value:,.2f}")
        say(REFRESH_OUT, f"  West total before the edit:     {before:,.2f}")
        say(REFRESH_OUT, f"  West total after the edit:      {west_total():,.2f}   (pivot table not refreshed)")
        table.refresh()
        say(REFRESH_OUT, f"  West total after Refresh:       {west_total():,.2f}")
        doc.close(True)
        salidas = HERE / "salidas"
        salidas.mkdir(exist_ok=True)
        (salidas / "pivots.txt").write_text(chr(10).join(PIVOT_OUT).rstrip() + chr(10), encoding="utf-8")
        (salidas / "refresh.txt").write_text(chr(10).join(REFRESH_OUT) + chr(10), encoding="utf-8")
    finally:
        try:
            desktop.terminate()
        except Exception:
            pass
        time.sleep(1)
        proc.kill()


if __name__ == "__main__":
    main()
