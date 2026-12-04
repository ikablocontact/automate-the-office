"""Cleans expenses_before.xlsx in five steps. Every step saves its own workbook (stages/stageN.xlsx),
so the effect of each change can be measured on its own. The last stage is saved as expenses_after.xlsx."""
import datetime as dt
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

CATEGORIES = ["Groceries", "Transport", "Utilities", "Rent", "Entertainment", "Health"]
CATEGORY_MAP = {"food": "Groceries", "grocery": "Groceries", "groceries": "Groceries", "transport": "Transport",
                "transpor": "Transport", "utility": "Utilities", "utilities": "Utilities", "rent": "Rent",
                "fun": "Entertainment", "entertainment": "Entertainment", "health": "Health"}


def step1_flat_table(ws):
    """One header row, one expense per row. No title, month labels, subtotals or blank rows."""
    ws.unmerge_cells("A1:E1")
    expenses = [r for r in ws.iter_rows(min_row=4, max_col=5, values_only=True) if r[1] is not None]
    ws.delete_rows(1, ws.max_row)
    ws.append(["Date", "Description", "Category", "Amount", "Method"])
    for r in expenses:
        ws.append(list(r))


def step2_numbers(ws):
    """Amounts stored as text ('34.90', '$12.00') become real numbers."""
    for (cell,) in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        if isinstance(cell.value, str):
            cell.value = round(float(cell.value.replace("$", "").replace(",", "").strip()), 2)


def step3_dates(ws):
    """Dates stored as text ('2026-07-03', '3 Jul 2026') become real dates."""
    for (cell,) in ws.iter_rows(min_row=2, max_col=1):
        if isinstance(cell.value, str):
            for fmt in ("%Y-%m-%d", "%d %b %Y"):
                try:
                    cell.value = dt.datetime.strptime(cell.value.strip(), fmt)
                    break
                except ValueError:
                    pass
            else:
                raise ValueError("Unknown date format: " + cell.value)
        cell.number_format = "yyyy-mm-dd"


def step4_categories(wb, ws):
    """One spelling per category, and a drop-down list so new rows cannot drift again."""
    for (cell,) in ws.iter_rows(min_row=2, min_col=3, max_col=3):
        cell.value = CATEGORY_MAP[cell.value.strip().lower()]    # an unknown spelling stops the script
    lists = wb.create_sheet("Lists")
    lists["A1"] = "Category"
    for i, name in enumerate(CATEGORIES, start=2):
        lists.cell(i, 1, name)
    dv = DataValidation(type="list", formula1="=Lists!$A$2:$A$7", allow_blank=False, showErrorMessage=True, errorStyle="stop",
                        errorTitle="Unknown category", error="Pick a category from the list.")
    dv.add("C2:C500")
    ws.add_data_validation(dv)


def step5_summary(wb, ws):
    """An Excel table named tblExpenses, and a summary that reads from it with SUMIFS."""
    last = ws.max_row
    for (cell,) in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        cell.number_format = "#,##0.00"
    tab = Table(displayName="tblExpenses", ref=f"A1:E{last}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tab)
    ws.freeze_panes = "A2"
    for col, w in zip("ABCDE", [13, 18, 16, 12, 11]):
        ws.column_dimensions[col].width = w

    sm = wb.create_sheet("Summary", 0)
    sm["A1"] = "Category"
    for i, month in enumerate((7, 8, 9)):
        c = sm.cell(1, 2 + i, dt.datetime(2026, month, 1))
        c.number_format = "mmm yyyy"
    sm["E1"] = "Total"
    for r, name in enumerate(CATEGORIES, start=2):
        sm.cell(r, 1, name)
        for col in "BCD":
            sm[f"{col}{r}"] = (f'=SUMIFS(tblExpenses[Amount],tblExpenses[Category],$A{r},'
                               f'tblExpenses[Date],">="&{col}$1,tblExpenses[Date],"<"&EDATE({col}$1,1))')
        sm[f"E{r}"] = f"=SUM(B{r}:D{r})"
    sm["A8"] = "Total"
    for col in "BCDE":
        sm[f"{col}8"] = f"=SUM({col}2:{col}7)"
    sm["A10"] = "Check: summary minus table"
    sm["E10"] = "=E8-SUM(tblExpenses[Amount])"
    for row in sm.iter_rows(min_row=2, max_row=10, min_col=2, max_col=5):
        for c in row:
            c.number_format = "#,##0.00"
    for cell in list(sm[1]) + list(sm[8]) + [sm["A10"], sm["E10"]]:
        cell.font = Font(bold=True)
    for col, w in zip("ABCDE", [28, 12, 12, 12, 12]):
        sm.column_dimensions[col].width = w


def run(src="expenses_before.xlsx"):
    out = Path("stages")
    out.mkdir(exist_ok=True)
    wb = openpyxl.load_workbook(src)
    ws = wb["Expenses"]
    steps = [lambda: step1_flat_table(ws), lambda: step2_numbers(ws), lambda: step3_dates(ws),
             lambda: step4_categories(wb, ws), lambda: step5_summary(wb, ws)]
    for n, step in enumerate(steps, start=1):
        step()
        wb.save(out / f"stage{n}.xlsx")
        print(f"stage{n}.xlsx saved")
    wb.save("expenses_after.xlsx")
    print("expenses_after.xlsx saved")


if __name__ == "__main__":
    run()
