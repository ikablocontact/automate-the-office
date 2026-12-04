"""Shared helpers: write the rates block and the status banner of the workbook."""
from pathlib import Path

import openpyxl
from openpyxl.styles import PatternFill

HERE = Path(__file__).resolve().parent
SALIDAS = HERE / "salidas"
GREEN = PatternFill("solid", fgColor="CDEFD5")
AMBER = PatternFill("solid", fgColor="FCE8B2")
CURRENCIES = ["USD", "GBP", "JPY"]   # rows 5, 6, 7 of columns G:J


def write_state(xlsx, rates, rate_date, fetched, banner, ok):
    """rates: dict currency -> rate, or None to keep the rates that are already in the sheet."""
    wb = openpyxl.load_workbook(xlsx)
    ws = wb["Prices"]
    if rates is not None:
        for i, cur in enumerate(CURRENCIES):
            ws.cell(5 + i, 8).value = rates[cur]
            ws.cell(5 + i, 9).value = rate_date
            ws.cell(5 + i, 10).value = fetched
    ws["A2"].value = banner
    ws["A2"].fill = GREEN if ok else AMBER
    wb.save(xlsx)


def read_rates(xlsx):
    ws = openpyxl.load_workbook(xlsx)["Prices"]
    return {cur: ws.cell(5 + i, 8).value for i, cur in enumerate(CURRENCIES)}, ws["I5"].value


def save_raw(result, name):
    """Saves the API answer exactly as received, plus a small .meta.txt with the request and the time."""
    SALIDAS.mkdir(exist_ok=True)
    path = SALIDAS / (name + ".json")
    path.write_text(result["raw"], encoding="utf-8")
    meta = "GET " + result["url"] + "\nHTTP " + str(result["status"]) + "\nAnswered: " + result["server_date"] + "\n"
    path.with_suffix(".meta.txt").write_text(meta, encoding="utf-8")
    return path


def latest_raw(prefix="frankfurter_latest_"):
    files = sorted(SALIDAS.glob(prefix + "*.json"))
    if not files:
        raise SystemExit("No saved API response yet: run refresh_sheet.py first")
    return files[-1]
