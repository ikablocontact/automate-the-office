"""Checks the dashboard against an independent calculation in plain Python (csv module and dicts: no pandas,
no spreadsheet functions, and the week is taken from the date with datetime.isocalendar).
It also types an older week in the "week shown" cell and checks the tiles and the regions again.

usage: python verify.py exports [kpi_dashboard.xlsx]"""
import csv
import re
import sys
import tempfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl

from lo import recalculated

folder = Path(sys.argv[1] if len(sys.argv) > 1 else "exports")
xlsx = sys.argv[2] if len(sys.argv) > 2 else "kpi_dashboard.xlsx"
files = sorted(folder.glob("orders_*-W*.csv"), key=lambda p: int(re.search(r"-W(\d+)", p.name).group(1)))
last_file_week = int(re.search(r"-W(\d+)", files[-1].name).group(1))

# --- independent calculation
seen = {}
for f in files:
    with open(f, newline="", encoding="utf-8") as fh:
        for row in csv.DictReader(fh):
            seen.setdefault(row["order_id"], row)          # first copy wins; the copies are identical
orders = defaultdict(int)
revenue = defaultdict(float)
refunds = defaultdict(int)
region_rev = defaultdict(lambda: defaultdict(float))
for row in seen.values():
    wk = datetime.strptime(row["order_date"], "%Y-%m-%d %H:%M").isocalendar()[1]
    if wk > last_file_week:
        continue
    orders[wk] += 1
    revenue[wk] += float(row["revenue"])
    refunds[wk] += row["refunded"] == "Yes"
    region_rev[wk][row["region"]] += float(row["revenue"])
weeks = sorted(orders)
exp = {wk: (orders[wk], revenue[wk], revenue[wk] / orders[wk], refunds[wk], refunds[wk] / orders[wk]) for wk in weeks}

checked = bad = 0


def compare(what, got, want, tol):
    global checked, bad
    checked += 1
    if got is None or abs(got - want) > tol:
        bad += 1
        print(f"  DIFFERENT {what}: workbook {got} vs Python {want}")


tiles = {"B": 1, "E": 0, "H": 2, "K": 4}      # tile column -> index in the tuple above


def check_dashboard(wb, w, lines=None):
    """Compares the four tiles, their change against the previous week and the regions, for the week shown."""
    wd, ww = wb["Dashboard"], wb["Weekly"]
    p = w - 1
    if wd["C4"].value != w:
        sys.exit(f"Week shown is {wd['C4'].value}, expected {w}")
    if lines is not None:
        lines.append(f"{'KPI, week ' + str(w):<22}{'Workbook':>10}{'Python':>10}{'vs W' + str(p):>11}")
    for col, i in tiles.items():
        cur, prev = exp[w][i], exp[p][i]
        label = wd[col + "6"].value
        compare(f"W{w} tile {label}", wd[col + "7"].value, cur, 0.005 if i != 4 else 1e-9)
        change = (cur - prev) * 100 if i == 4 else cur / prev - 1
        compare(f"W{w} change {label}", wd[col + "8"].value, change, 1e-9)
        if lines is not None:
            fmt = (lambda x: f"{x:.1%}") if i == 4 else (lambda x: f"{x:,.0f}") if i == 0 else (lambda x: f"{x:,.2f}")
            chg = f"{change:+.1f} pp" if i == 4 else f"{change:+.1%}"
            lines.append(f"{label:<22}{fmt(wd[col + '7'].value):>10}{fmt(cur):>10}{chg:>11}")
    for r in ww.iter_rows(min_row=2, max_row=5, min_col=8, max_col=9, values_only=True):
        compare(f"W{w} region {r[0]}", r[1], region_rev[w][r[0]], 0.005)


# --- 1. the workbook as it is built (latest week shown)
wb = recalculated(xlsx)
ww = wb["Weekly"]
table = [r for r in ww.iter_rows(min_row=2, max_col=6, values_only=True) if r[0] is not None]
if [int(r[0]) for r in table] != weeks:
    sys.exit("Different list of weeks")
for r in table:
    o, rv, aov, rf, rate = exp[int(r[0])]
    compare(f"W{r[0]} orders", r[1], o, 0)
    compare(f"W{r[0]} revenue", r[2], rv, 0.005)
    compare(f"W{r[0]} avg order value", r[3], aov, 0.005)
    compare(f"W{r[0]} refunded", r[4], rf, 0)
    compare(f"W{r[0]} refund rate", r[5], rate, 1e-9)
weekly_cells = checked
table_lines = []
check_dashboard(wb, weeks[-1], table_lines)
dashboard_cells = checked - weekly_cells

# --- 2. the same workbook with an older week typed in the "week shown" cell
older = weeks[-3]
tmp = Path(tempfile.mkdtemp()) / Path(xlsx).name
wf = openpyxl.load_workbook(xlsx)
wf["Dashboard"]["C4"] = older
wf.save(tmp)
check_dashboard(recalculated(tmp), older)
older_cells = checked - weekly_cells - dashboard_cells

print(chr(10).join(table_lines))
print()
print(f"Orders in Python:       {sum(orders.values())}")
print(f"Orders in workbook:     {sum(r[1] for r in table)}")
print(f"Weekly table cells:     {weekly_cells}")
print(f"Dashboard cells:        {dashboard_cells}")
print(f"Week {older} selected:       {older_cells} cells")
print(f"Total cells compared:   {checked}")
print(f"Different:              {bad}")
print("MATCH" if bad == 0 else "MISMATCH")
sys.exit(0 if bad == 0 else 1)
