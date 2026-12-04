# Excel Expense Tracker: Turn a Messy Sheet Into a Clean One

<div class="video"><iframe src="https://www.youtube-nocookie.com/embed/MQgj4x6xmNY" title="Excel Expense Tracker: Turn a Messy Sheet Into a Clean One" loading="lazy" allow="accelerometer; encrypted-media; picture-in-picture" allowfullscreen></iframe></div>

An expense sheet can look fine and still report the wrong total. We take a messy sheet of 45 fictional expenses, with subtotal rows in the middle of the data, amounts stored as text, dates in two shapes and the same category spelled 19 ways, and clean it in five changes: a flat table, real numbers, real dates, one spelling per category with a drop-down list, and a summary that reads from an Excel table. After each change we measure what improved, and at the end we check the result against a plain Python calculation. Tested in LibreOffice, not in desktop Excel.

Watch the video on YouTube: [https://youtu.be/MQgj4x6xmNY](https://youtu.be/MQgj4x6xmNY). Spanish audio track available in the video's settings (gear icon, Audio track).

## In this video

- [0:00 The messy sheet](https://youtu.be/MQgj4x6xmNY?t=0)
- [0:44 1: One flat table](https://youtu.be/MQgj4x6xmNY?t=44)
- [1:19 2: Real numbers](https://youtu.be/MQgj4x6xmNY?t=79)
- [1:47 3: Real dates](https://youtu.be/MQgj4x6xmNY?t=107)
- [2:19 4: One spelling per category](https://youtu.be/MQgj4x6xmNY?t=139)
- [2:59 5: A summary from the table](https://youtu.be/MQgj4x6xmNY?t=179)
- [3:41 Checking the result](https://youtu.be/MQgj4x6xmNY?t=221)
- [4:01 Limits](https://youtu.be/MQgj4x6xmNY?t=241)
- [4:22 Next video](https://youtu.be/MQgj4x6xmNY?t=262)

## The messy sheet

This expense sheet looks fine. But its total is wrong, and nothing warns you. In this video we clean it in five changes. After each change, we measure what got better.

The data is fictional: 45 expenses, from July to September. Look closely. Some amounts are text, and sit on the left. Some dates are text too. The same category is spelled many ways: Food, food, Grocery, Groceries. And a subtotal row sits in the middle of the data.

*On screen: expenses_before.xlsx · Expenses, see it at [0:12](https://youtu.be/MQgj4x6xmNY?t=12).*

At the bottom, there is a total: 8,474. Remember this number. It is not the real total, and we will check it against Python at the end.

*On screen: expenses_before.xlsx · Expenses, see it at [0:33](https://youtu.be/MQgj4x6xmNY?t=33).*

## 1: One flat table

Change one: a flat table. One header row, and one expense per row. The script keeps only the rows that have a description. That removes the title, the month labels, the blank rows and the subtotals.

`clean.py`, lines 18 to 25:

```python
def step1_flat_table(ws):
    """One header row, one expense per row. No title, month labels, subtotals or blank rows."""
    ws.unmerge_cells("A1:E1")
    expenses = [r for r in ws.iter_rows(min_row=4, max_col=5, values_only=True) if r[1] is not None]
    ws.delete_rows(1, ws.max_row)
    ws.append(["Date", "Description", "Category", "Amount", "Method"])
    for r in expenses:
        ws.append(list(r))
```

Eight rows in the range were not expenses. Now there are none. And the total drops from 8,474 to 4,237. Exactly half, because the old total added each subtotal on top of the expenses it already summed.

```console
$ python measure.py 1
Step 1: one flat table

                                before      after
Rows in the data range              53         45
Rows that are not expenses           8          0
Total the sheet reports       8,473.94   4,236.97
```

## 2: Real numbers

Change two: real numbers. Eight amounts were stored as text, some with a dollar sign. The SUM function ignores text, and Microsoft says so. So those eight expenses never reached the total. The script turns each one into a number.

`clean.py`, lines 28 to 32:

```python
def step2_numbers(ws):
    """Amounts stored as text ('34.90', '$12.00') become real numbers."""
    for (cell,) in ws.iter_rows(min_row=2, min_col=4, max_col=4):
        if isinstance(cell.value, str):
            cell.value = round(float(cell.value.replace("$", "").replace(",", "").strip()), 2)
```

Amounts stored as text: eight, now zero. And the total grows from 4,237 to 4,753.

```console
$ python measure.py 2
Step 2: real numbers

                             before      after
Amounts stored as text            8          0
Total the sheet reports    4,236.97   4,753.31
```

## 3: Real dates

Change three: real dates. Some dates were real, and some were text, in two different shapes. A date stored as text cannot be filtered by month. The script reads both shapes and stores true dates. If it meets a shape it does not know, it stops.

`clean.py`, lines 35 to 47:

```python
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
```

Rows with a real date: from 15 to 45. And look at July. A formula that adds July by date found 1,091. The real July total is 1,573.

```console
$ python measure.py 3
Step 3: real dates

                               before      after
Rows with a real date              15         45
July total, found by date    1,090.99   1,573.29
```

## 4: One spelling per category

Change four: one spelling for each category. A small map turns Food, food, Grocery and the others into Groceries. Then a list on its own sheet feeds a drop-down on the Category column. Its alert style is Stop, which blocks anything not on the list.

`clean.py`, lines 50 to 61:

```python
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
```

19 spellings become six. And 27 rows were not on the list; now none. A SUMIFS on Groceries found only 247. Now it finds 799.

```console
$ python measure.py 4
Step 4: one spelling per category, plus a drop-down list

                                   before      after
Different category spellings           19          6
Rows not on the category list          27          0
Groceries total                    247.21     798.72
```

This is the clean table: one spelling per category, real dates, real numbers.

*On screen: expenses_after.xlsx · Expenses, see it at [2:52](https://youtu.be/MQgj4x6xmNY?t=172).*

## 5: A summary from the table

Change five: a summary. First we turn the range into an Excel table. Then the summary uses SUMIFS on that table, by category and by month. The last line is a check: the summary total minus the table total.

`clean.py`, lines 69 to 92:

```python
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
```

Here is the summary: six categories, three months. And the check cell shows zero.

*On screen: expenses_after.xlsx · Summary, see it at [3:15](https://youtu.be/MQgj4x6xmNY?t=195).*

The summary total is 4,753, the same as the table. Now we add one expense under the table: a taxi, 18.50. We did not touch a formula, and the summary total is 4,772. The check is still zero.

```console
$ python measure.py 5
Step 5: a summary that reads from the table

Summary total:  4,753.31
Table total:    4,753.31
Check:          0.00

Add one row under the table: Taxi, Transport, 18.50, 2026-09-29
Summary total:  4,771.81
Check:          0.00
```

## Checking the result

As always, we check the check. A plain Python script holds the true data, in cents, with no spreadsheet functions. The clean table matches it in all 45 rows. The summary matches in all 19 cells, and the true total is 4,753.

```console
$ python verify.py
Table rows compared:      45
Identical to the truth:   45
Summary cells compared:   19
True total (Python):      4,753.31
Summary total (sheet):    4,753.31
Drop-down rule in file:   list on C2:C500, source =Lists!$A$2:$A$7, alert stop
MATCH
```

## Limits

Be clear about the limits. We ran all this in LibreOffice, not in desktop Excel. We did not try the drop-down in Excel: we only checked that the rule is in the file. We simulated typing under the table by growing its range in the script. And which spellings mean which category is your choice, not a rule.

**What this does not cover**

- Tested in LibreOffice, not in desktop Excel
- Drop-down: the rule is in the file, not tried in Excel
- Typing under the table was simulated in the script
- Which spelling maps to which category is your choice

## Next video

Next time: remove duplicates safely, and clean ten thousand rows without losing data.

## Download the files

The scripts and small data files used in this video (the data is fictional). Folder: [`files/expense-tracker/`](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/).

- [build_before.py](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/build_before.py)
- [clean.py](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/clean.py)
- [data.py](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/data.py)
- [expenses_after.xlsx](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/expenses_after.xlsx)
- [expenses_before.xlsx](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/expenses_before.xlsx)
- [measure.py](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/measure.py)
- [measurements.json](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/measurements.json)
- [verify.py](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/verify.py)
- [outputs/paso1.txt](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/outputs/paso1.txt)
- [outputs/paso2.txt](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/outputs/paso2.txt)
- [outputs/paso3.txt](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/outputs/paso3.txt)
- [outputs/paso4.txt](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/outputs/paso4.txt)
- [outputs/paso5.txt](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/outputs/paso5.txt)
- [outputs/verificacion.txt](https://ikablocontact.github.io/automate-the-office/files/expense-tracker/outputs/verificacion.txt)

## More

- Video: [Excel Expense Tracker: Turn a Messy Sheet Into a Clean One](https://youtu.be/MQgj4x6xmNY)
- Channel: [Automate the Office](https://www.youtube.com/@AutomateTheOffice)
- All tutorials: [https://ikablocontact.github.io/automate-the-office/](https://ikablocontact.github.io/automate-the-office/)

*The data in these tutorials is fictional. Every number quoted comes from code that was actually run.*
