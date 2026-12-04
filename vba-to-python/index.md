# VBA to Python: A 299-Line Macro Rewritten in 55 Lines (Result Checked)

<div class="video"><iframe src="https://www.youtube-nocookie.com/embed/GSgM5y8iNpc" title="VBA to Python: A 299-Line Macro Rewritten in 55 Lines (Result Checked)" loading="lazy" allow="accelerometer; encrypted-media; picture-in-picture" allowfullscreen></iframe></div>

A long VBA macro rewritten as a short Python script, with the result checked. The job is a monthly hours report: three messy clock files, duplicates, blank rows, night shifts, weekly overtime above 40 hours and a cost per employee. We count the lines with one rule for both files (299 lines of VBA against 55 lines of Python), run the Python for real and compare its numbers with expected values worked out in a different way: 24 of 24 employees match, hours and cost to the cent. Important: the VBA macro is shown but it was NOT run. The PC used for this video has no desktop Excel, and VBA needs it. So we do not claim that the macro works, and we do not compare speed. The macro and the data are fictional and were written with an AI assistant for this video. Counting lines is a crude measure, and the Python needs pandas and openpyxl installed. Python 3.11, pandas 3.0, openpyxl 3.1; the workbook was rendered with LibreOffice.

Watch the video on YouTube: [https://youtu.be/GSgM5y8iNpc](https://youtu.be/GSgM5y8iNpc). Spanish audio track available in the video's settings (gear icon, Audio track).

## In this video

- [0:00 The task](https://youtu.be/GSgM5y8iNpc?t=0)
- [0:17 What was run, and what was not](https://youtu.be/GSgM5y8iNpc?t=17)
- [0:43 The data and the rules](https://youtu.be/GSgM5y8iNpc?t=43)
- [1:22 The VBA macro](https://youtu.be/GSgM5y8iNpc?t=82)
- [2:03 The count](https://youtu.be/GSgM5y8iNpc?t=123)
- [2:20 The Python rewrite](https://youtu.be/GSgM5y8iNpc?t=140)
- [3:02 Running it](https://youtu.be/GSgM5y8iNpc?t=182)
- [3:36 Checking the result](https://youtu.be/GSgM5y8iNpc?t=216)
- [4:11 Limits](https://youtu.be/GSgM5y8iNpc?t=251)
- [4:35 Next video](https://youtu.be/GSgM5y8iNpc?t=275)

## The task

A long VBA macro does a job. Can a short Python script do the same job, with the same result? In this video we rewrite one macro in Python, we count the lines, and we check the numbers. But first, an honest warning.

## What was run, and what was not

Here is the warning. The VBA macro in this video was not run. This computer has no desktop Excel, and VBA needs it. We show the macro and we count its lines, but we cannot say that it works. The Python script was run for real, and we check its result against numbers worked out in a different way. The macro and the data are fictional. An AI assistant wrote them for this video.

**What was run, and what was not**

- The VBA macro is shown, but it was NOT run
- This PC has no desktop Excel, and VBA needs Excel
- The Python script was run, and its result is checked
- Macro and data are fictional, written with an AI assistant

## The data and the rules

The job is a monthly hours report. There are three clock files, one for each site, and a list of employees. Look at some raw rows. Some codes are in lower case, some have a space, there is a row with only semicolons, and there are employees that do not exist.

```console
$ grep -n -m 12 -E "^( |e[0-9])|;;;;|--|^E9" data/clock_north.csv
8:e003;02/09/2026;07:05;16:20;60
34:E903;09/09/2026;09:00;17:00;30
36:e003;06/09/2026;07:40;15:55;30
39: E008;06/09/2026;13:25;22:45;15
41:;;;;
45:e006;07/09/2026;06:50;14:10;30
46: E003;08/09/2026;12:30;20:30;0
49: E007;08/09/2026;13:20;21:50;15
53: E007;09/09/2026;09:35;18:05;60
55:E900;06/09/2026;09:00;17:00;30
56:e002;10/09/2026;08:50;18:05;60
61: E003;11/09/2026;08:10;17:45;30
```

The rules are simple. Overtime is every minute above forty hours in one week, paid at one and a half times the rate. A shift that ends before it starts is a night shift, so it ends the next day. Duplicate rows are dropped, blank rows are ignored, and bad rows go to a separate sheet.

**The rules of the report**

- Overtime: minutes above 40 hours in a week (Monday to Sunday)
- Overtime is paid at 1.5 times the hourly rate
- A shift that ends before it starts is a night shift
- Duplicates dropped, blank rows ignored, bad rows rejected

## The VBA macro

Here is the VBA macro, in pieces. This part reads one row. It cleans the code, checks for a blank row, builds a key to find duplicates, and tests that the employee exists. Every step is written out by hand.

`HoursReport.bas`, lines 166 to 191:

```vb
Private Sub ProcessRow(ByRef parts() As String, ByVal shortName As String)
    Dim empId As String
    Dim key As String
    Dim startDt As Date
    Dim endDt As Date
    Dim breakMin As Long
    Dim minutes As Long
    Dim weekKey As String

    empId = UCase$(Trim$(parts(0)))
    If Len(empId) = 0 Then
        mBlank = mBlank + 1
        Exit Sub
    End If

    key = shortName & "|" & empId & "|" & parts(1) & "|" & parts(2) & "|" & parts(3) & "|" & parts(4)
    If mSeen.Exists(key) Then
        mDups = mDups + 1
        Exit Sub
    End If
    mSeen.Add key, True

    If Not mEmp.Exists(empId) Then
        RejectRow shortName, empId, parts(1), parts(2), parts(3), "unknown employee"
        Exit Sub
    End If
```

Dates and times are read by hand too. The text is split at the slashes and the colons, every part is tested, and only then the date is built. All that, only to read one date and one time.

`HoursReport.bas`, lines 217 to 233:

```vb
Private Function TryParseStamp(ByVal dateText As String, ByVal timeText As String, ByRef result As Date) As Boolean
    Dim d() As String
    Dim t() As String

    TryParseStamp = False
    d = Split(Trim$(dateText), "/")
    t = Split(Trim$(timeText), ":")
    If UBound(d) <> 2 Or UBound(t) <> 1 Then Exit Function
    If Not IsNumeric(d(0)) Or Not IsNumeric(d(1)) Or Not IsNumeric(d(2)) Then Exit Function
    If Not IsNumeric(t(0)) Or Not IsNumeric(t(1)) Then Exit Function
    If CLng(d(0)) < 1 Or CLng(d(0)) > 31 Then Exit Function
    If CLng(d(1)) < 1 Or CLng(d(1)) > 12 Then Exit Function
    If CLng(t(0)) < 0 Or CLng(t(0)) > 23 Then Exit Function
    If CLng(t(1)) < 0 Or CLng(t(1)) > 59 Then Exit Function
    result = DateSerial(CLng(d(2)), CLng(d(1)), CLng(d(0))) + TimeSerial(CLng(t(0)), CLng(t(1)), 0)
    TryParseStamp = True
End Function
```

Later, the macro copies the employee codes into an array and sorts them with a bubble sort. Then it writes the sheet one cell at a time.

`HoursReport.bas`, lines 282 to 305:

```vb
    n = mEmp.Count
    ReDim ids(1 To n)
    i = 0
    For Each k In mEmp.Keys
        i = i + 1
        ids(i) = CStr(k)
    Next k

    ' sort the ids (bubble sort)
    For i = 1 To n - 1
        For j = 1 To n - i
            If ids(j) > ids(j + 1) Then
                tmp = ids(j)
                ids(j) = ids(j + 1)
                ids(j + 1) = tmp
            End If
        Next j
    Next i

    ws.Cells(1, 1).Value = "ID"
    ws.Cells(1, 2).Value = "Employee"
    ws.Cells(1, 3).Value = "Site"
    ws.Cells(1, 4).Value = "Regular hours"
    ws.Cells(1, 5).Value = "Overtime hours"
```

## The count

Now we count. We use one rule for both files: a line counts if it is not blank and not only a comment. The macro has 299 lines of code. The Python script has 55. That is a little more than five to one.

```console
$ python count_lines.py
                       All lines  Code lines
VBA macro (.bas)             346         299
Python script (.py)           63          55
Ratio (code lines): 5.4 to 1
```

## The Python rewrite

Now the Python. The first part reads the three files at once, ignores empty rows, cleans the codes, and drops duplicates. Dates and times are read with one call each. A night shift needs one line. Bad rows get a reason, and they go to their own table.

`consolidate.py`, lines 11 to 27:

```python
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
```

Next, the overtime. We add up the minutes by employee and week, take what is above forty hours, and work out the cost in whole cents, so there are no rounding surprises.

`consolidate.py`, lines 29 to 38:

```python
week = ok.groupby(["emp_id", ok["start"].dt.isocalendar().week])["minutes"].sum()
over = (week - 2400).clip(lower=0)
per = pd.DataFrame({"reg": (week - over).groupby("emp_id").sum(), "ot": over.groupby("emp_id").sum()})
per = per.reindex(emp.index, fill_value=0).astype(int)
rate = (emp["hourly_rate"] * 100).round().astype(int)
per["cost"] = ((per["reg"] * 2 + per["ot"] * 3) * rate + 60) // 120 / 100  # integer cents, rounded half up

report = pd.DataFrame({"Employee": emp["name"], "Site": emp["site"], "Regular hours": per["reg"] / 60,
                       "Overtime hours": per["ot"] / 60, "Cost (EUR)": per["cost"]}).sort_index().reset_index(names="ID")
report.loc[len(report)] = ["Total", "", "", *report[["Regular hours", "Overtime hours", "Cost (EUR)"]].sum()]
```

Last, the workbook. Two sheets, bold headers, column widths and number formats. The script ends by printing the counts and the time it took.

`consolidate.py`, lines 39 to 63:

```python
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
```

## Running it

We run it. It reads 537 rows from the three files. It ignores 6 blank rows, removes 12 duplicates and rejects 11 rows. That leaves 508 shifts. The whole script, including loading pandas, took 0.58 seconds.

```console
$ python consolidate.py
Files read:           3
Rows read:            537
Blank rows ignored:   6
Duplicates removed:   12
Rows rejected:        11
Shifts counted:       508
Regular hours:        3,853.42
Overtime hours:       173.67
Total cost (EUR):     59,146.75
Done in 0.58 s (whole script, including loading pandas)
```

And here is the summary sheet that the script wrote: one row per employee, with regular hours, overtime hours and cost. The totals are in the last row. The rejected rows are on a second sheet.

*On screen: hours_report.xlsx · Summary, see it at [3:21](https://youtu.be/GSgM5y8iNpc?t=201).*

## Checking the result

Is it right? The expected numbers were worked out before any mess was added to the files, from the clean list of shifts, with plain loops and exact fractions. They never touched the CSV files or pandas. The check compares them with the workbook. All 24 employees have the same hours and the same cost, to the cent, and the counts match too.

```console
$ python verify.py
Employees compared:      24
Same hours and cost:     24
Different:               0
Counts compared:         5  (different: 0)
Rejected, bad time:      7  (expected 7)
Rejected, unknown ID:    4  (expected 4)
MATCH
```

So: 299 lines of VBA, shown but not run, against 55 lines of Python, run and checked. But what does that prove?

| | Result | Note |
|---|---|---|
| VBA macro | **299** | lines of code · shown, not run |
| Python script | **55** | lines of code · run, 24 of 24 results match |

## Limits

Be honest about the limits. We did not run the macro, so we do not know if it gives the same result, and we did not compare speed. Fewer lines is a crude measure: Python needs pandas, and short code can be hard to read. This macro was written for the video, not taken from a real company. And the overtime rule is simplified: weeks are counted only inside the month.

**What this does not show**

- The macro was not run: same result and speed are not tested
- Fewer lines is a crude measure; Python needs pandas
- The macro was written for this video, not taken from a real company
- Simplified rules: weeks are counted only inside the month

## Next video

Next time, combining multiple Excel files: formulas, Power Query and Python.

## Download the files

The scripts and small data files used in this video (the data is fictional). Folder: [`files/vba-to-python/`](https://ikablocontact.github.io/automate-the-office/files/vba-to-python/).

- [build_case.py](https://ikablocontact.github.io/automate-the-office/files/vba-to-python/build_case.py)
- [consolidate.py](https://ikablocontact.github.io/automate-the-office/files/vba-to-python/consolidate.py)
- [count_lines.py](https://ikablocontact.github.io/automate-the-office/files/vba-to-python/count_lines.py)
- [expected.json](https://ikablocontact.github.io/automate-the-office/files/vba-to-python/expected.json)
- [HoursReport.bas](https://ikablocontact.github.io/automate-the-office/files/vba-to-python/HoursReport.bas)
- [verify.py](https://ikablocontact.github.io/automate-the-office/files/vba-to-python/verify.py)
- [outputs/ejecucion.txt](https://ikablocontact.github.io/automate-the-office/files/vba-to-python/outputs/ejecucion.txt)
- [outputs/entrada.txt](https://ikablocontact.github.io/automate-the-office/files/vba-to-python/outputs/entrada.txt)
- [outputs/lineas.txt](https://ikablocontact.github.io/automate-the-office/files/vba-to-python/outputs/lineas.txt)
- [outputs/verificacion.txt](https://ikablocontact.github.io/automate-the-office/files/vba-to-python/outputs/verificacion.txt)

## More

- Video: [VBA to Python: A 299-Line Macro Rewritten in 55 Lines (Result Checked)](https://youtu.be/GSgM5y8iNpc)
- Channel: [Automate the Office](https://www.youtube.com/@AutomateTheOffice)
- All tutorials: [https://ikablocontact.github.io/automate-the-office/](https://ikablocontact.github.io/automate-the-office/)

*The data in these tutorials is fictional. Every number quoted comes from code that was actually run.*
