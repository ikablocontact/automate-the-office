"""Monthly hours report: reads the clock CSV files and writes out/hours_report.xlsx."""
import time

t0 = time.perf_counter()
import glob
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font

emp = pd.read_csv("data/employees.csv", sep=";", decimal=",", index_col="emp_id")
files = sorted(glob.glob("data/clock_*.csv"))
raw = pd.concat([pd.read_csv(f, sep=";", dtype=str).assign(file=Path(f).name) for f in files], ignore_index=True)
df = raw.dropna(subset=["emp"]).assign(emp_id=lambda d: d["emp"].str.strip().str.upper()).drop(columns="emp")
blank, n = len(raw) - len(df), len(df)
df = df.drop_duplicates()
dups = n - len(df)

fmt = "%d/%m/%Y %H:%M"
df["start"] = pd.to_datetime(df["date"] + " " + df["clock_in"], format=fmt, errors="coerce")
df["end"] = pd.to_datetime(df["date"] + " " + df["clock_out"], format=fmt, errors="coerce")
df.loc[df["end"] < df["start"], "end"] += pd.Timedelta(days=1)  # night shift
df["minutes"] = (df["end"] - df["start"]).dt.total_seconds() // 60 - df["break_min"].astype(int)
df["reason"] = ""
df.loc[df["minutes"].isna() | (df["minutes"] <= 0), "reason"] = "bad or missing time"
df.loc[~df["emp_id"].isin(emp.index), "reason"] = "unknown employee"
ok, rejected = df[df["reason"] == ""], df[df["reason"] != ""]

week = ok.groupby(["emp_id", ok["start"].dt.isocalendar().week])["minutes"].sum()
over = (week - 2400).clip(lower=0)
per = pd.DataFrame({"reg": (week - over).groupby("emp_id").sum(), "ot": over.groupby("emp_id").sum()})
per = per.reindex(emp.index, fill_value=0).astype(int)
rate = (emp["hourly_rate"] * 100).round().astype(int)
per["cost"] = ((per["reg"] * 2 + per["ot"] * 3) * rate + 60) // 120 / 100  # integer cents, rounded half up

report = pd.DataFrame({"Employee": emp["name"], "Site": emp["site"], "Regular hours": per["reg"] / 60,
                       "Overtime hours": per["ot"] / 60, "Cost (EUR)": per["cost"]}).sort_index().reset_index(names="ID")
report.loc[len(report)] = ["Total", "", "", *report[["Regular hours", "Overtime hours", "Cost (EUR)"]].sum()]
Path("out").mkdir(exist_ok=True)
with pd.ExcelWriter("out/hours_report.xlsx") as xl:
    report.to_excel(xl, sheet_name="Summary", index=False)
    rejected[["file", "emp_id", "date", "clock_in", "clock_out", "reason"]].to_excel(xl, sheet_name="Rejected", index=False)
    for ws in xl.book.worksheets:
        ws.freeze_panes = "A2"
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = 18
            col[0].font = Font(bold=True)
    for row in xl.book["Summary"].iter_rows(min_row=2, min_col=4, max_col=6):
        for cell in row:
            cell.number_format = "#,##0.00"
    for cell in xl.book["Summary"][len(report) + 1]:
        cell.font = Font(bold=True)

print(f"Files read:           {len(files)}")
print(f"Rows read:            {len(raw)}")
print(f"Blank rows ignored:   {blank}")
print(f"Duplicates removed:   {dups}")
print(f"Rows rejected:        {len(rejected)}")
print(f"Shifts counted:       {len(ok)}")
print(f"Regular hours:        {per['reg'].sum() / 60:,.2f}")
print(f"Overtime hours:       {per['ot'].sum() / 60:,.2f}")
print(f"Total cost (EUR):     {per['cost'].sum():,.2f}")
print(f"Done in {time.perf_counter() - t0:.2f} s (whole script, including loading pandas)")
