"""Measures what each cleaning step changes.
  python measure.py --recalc   recalculates every stage with LibreOffice and saves measurements.json
  python measure.py N          prints the before/after table for step N (1-5)
  python measure.py all        prints the headline number of every step
The formulas are written into a copy of each stage (sheet 'Probe') and recalculated by LibreOffice; counts of
spellings and text cells are read from the files with openpyxl."""
import json
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl

from clean import CATEGORIES

HERE = Path(__file__).parent
PROFILE = Path("C:/Temp/lo_profile_5")
STAGES = [HERE / "expenses_before.xlsx"] + [HERE / "stages" / f"stage{n}.xlsx" for n in range(1, 6)]
MEAS = HERE / "measurements.json"


def ensure_profile():
    user = PROFILE / "user"
    user.mkdir(parents=True, exist_ok=True)
    (user / "registrymodifications.xcu").write_text(
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">\n'
        '<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooSetupSystemLocale" oor:op="fuse"><value>en-US</value></prop></item>\n'
        '<item oor:path="/org.openoffice.Setup/L10N"><prop oor:name="ooLocale" oor:op="fuse"><value>en-US</value></prop></item>\n'
        '<item oor:path="/org.openoffice.Office.Linguistic/General"><prop oor:name="UILocale" oor:op="fuse"><value>en-US</value></prop></item>\n'
        '</oor:items>\n', encoding="utf-8")


def recalculated(xlsx):
    ensure_profile()
    tmp = tempfile.mkdtemp()
    subprocess.run(["soffice", "-env:UserInstallation=" + PROFILE.as_uri(), "--headless", "--convert-to",
                    "xlsx:Calc MS Excel 2007 XML", "--outdir", tmp, str(xlsx)], check=True, capture_output=True)
    return openpyxl.load_workbook(Path(tmp) / Path(xlsx).name, data_only=True)


def spellings(ws, first, last):
    """Category cells of the expense rows (rows that have a description), as typed."""
    return [ws.cell(r, 3).value for r in range(first, last + 1) if ws.cell(r, 2).value is not None]


def measure_stage(n, path):
    wb = openpyxl.load_workbook(path)
    ws = wb["Expenses"]
    first, last = (4, 56) if n == 0 else (2, 46)
    rng = lambda col: f"Expenses!${col}${first}:${col}${last}"
    probe = wb.create_sheet("Probe")
    probe["A1"] = f"=SUM({rng('D')})"
    probe["A2"] = f'=SUMIFS({rng("D")},{rng("A")},">="&DATE(2026,7,1),{rng("A")},"<"&DATE(2026,8,1))'
    probe["A3"] = f'=SUMIFS({rng("D")},{rng("C")},"Groceries")'
    probe["A4"] = f"=SUMPRODUCT(--ISTEXT({rng('D')}))"
    probe["A5"] = f"=COUNT({rng('A')})"
    tmp = Path(tempfile.mkdtemp()) / path.name
    wb.save(tmp)
    values = recalculated(tmp)
    p = values["Probe"]
    cats = spellings(ws, first, last)
    m = {
        "rows_in_range": last - first + 1,
        "expense_rows": len(cats),
        "total": p["A1"].value,
        "july_total": p["A2"].value,
        "groceries_total": p["A3"].value,
        "text_amounts": p["A4"].value,
        "real_dates": p["A5"].value,
        "spellings": len(set(cats)),
        "not_on_list": sum(1 for c in cats if c not in CATEGORIES),
    }
    if n == 0:
        m["sheet_own_total"] = values["Expenses"]["D58"].value
    if n == 5:
        m["summary_total"] = values["Summary"]["E8"].value
        m["check"] = values["Summary"]["E10"].value
        m["table_total"] = m["total"]
        # Add one expense under the table and extend the table range, as Excel does when you type under a table
        wb2 = openpyxl.load_workbook(path)
        ws2 = wb2["Expenses"]
        ws2.append([__import__("datetime").datetime(2026, 9, 29), "Taxi", "Transport", 18.50, "Card"])
        ws2.tables["tblExpenses"].ref = "A1:E47"
        tmp2 = Path(tempfile.mkdtemp()) / "stage5_plus_row.xlsx"
        wb2.save(tmp2)
        v2 = recalculated(tmp2)
        m["plus_row_summary_total"] = v2["Summary"]["E8"].value
        m["plus_row_check"] = v2["Summary"]["E10"].value
    return m


def money(x):
    return f"{x:,.2f}"


def table(title, rows):
    out = [title, ""]
    w = max(len(r[0]) for r in rows) + 2
    out.append(" " * w + f"{'before':>10}{'after':>11}")
    for label, b, a in rows:
        out.append(f"{label:<{w}}{b:>10}{a:>11}")
    return "\n".join(out)


def report(n, m):
    s0, s1 = m[str(n - 1)], m[str(n)]
    if n == 1:
        own = s0["sheet_own_total"]
        assert abs(own - s0["total"]) < 0.005    # the sheet's own TOTAL cell equals our probe
        return table("Step 1: one flat table", [
            ("Rows in the data range", s0["rows_in_range"], s1["rows_in_range"]),
            ("Rows that are not expenses", s0["rows_in_range"] - s0["expense_rows"], s1["rows_in_range"] - s1["expense_rows"]),
            ("Total the sheet reports", money(own), money(s1["total"]))])
    if n == 2:
        return table("Step 2: real numbers", [
            ("Amounts stored as text", s0["text_amounts"], s1["text_amounts"]),
            ("Total the sheet reports", money(s0["total"]), money(s1["total"]))])
    if n == 3:
        return table("Step 3: real dates", [
            ("Rows with a real date", s0["real_dates"], s1["real_dates"]),
            ("July total, found by date", money(s0["july_total"]), money(s1["july_total"]))])
    if n == 4:
        return table("Step 4: one spelling per category, plus a drop-down list", [
            ("Different category spellings", s0["spellings"], s1["spellings"]),
            ("Rows not on the category list", s0["not_on_list"], s1["not_on_list"]),
            ("Groceries total", money(s0["groceries_total"]), money(s1["groceries_total"]))])
    lines = ["Step 5: a summary that reads from the table", "",
             f"Summary total:  {money(s1['summary_total'])}",
             f"Table total:    {money(s1['table_total'])}",
             f"Check:          {money(s1['check'])}", "",
             "Add one row under the table: Taxi, Transport, 18.50, 2026-09-29",
             f"Summary total:  {money(s1['plus_row_summary_total'])}",
             f"Check:          {money(s1['plus_row_check'])}"]
    return "\n".join(lines)


def main():
    arg = sys.argv[1] if len(sys.argv) > 1 else "all"
    if arg == "--recalc":
        m = {str(n): measure_stage(n, p) for n, p in enumerate(STAGES)}
        MEAS.write_text(json.dumps(m, indent=1), encoding="utf-8")
        print("measurements.json saved")
        return
    m = json.loads(MEAS.read_text(encoding="utf-8"))
    if arg == "all":
        z = m["0"]
        print("Total the sheet reports, after each step\n")
        print(f"{'Start':<22}{money(z['sheet_own_total']):>10}")
        print(f"{'1 Flat table':<22}{money(m['1']['total']):>10}")
        print(f"{'2 Real numbers':<22}{money(m['2']['total']):>10}")
        print(f"{'3 Real dates':<22}{money(m['3']['total']):>10}")
        print(f"{'4 Categories':<22}{money(m['4']['total']):>10}")
        print(f"{'5 Summary':<22}{money(m['5']['summary_total']):>10}")
    else:
        print(report(int(arg), m))


if __name__ == "__main__":
    main()
