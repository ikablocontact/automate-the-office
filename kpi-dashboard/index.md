# Excel Dashboard Tutorial: Weekly KPI Dashboard From CSV Files

<div class="video"><iframe src="https://www.youtube-nocookie.com/embed/B1xgq8loPVs" title="Excel Dashboard Tutorial: Weekly KPI Dashboard From CSV Files" loading="lazy" allow="accelerometer; encrypted-media; picture-in-picture" allowfullscreen></iframe></div>

How do you build a weekly KPI dashboard when a new CSV file arrives every Monday? We load eight weekly exports of a fictional shop with a short pandas script, remove the duplicate orders that overlapping exports create, and hold back next week's orders until their own file arrives. Then the workbook does the maths with formulas (WEEKNUM, COUNTIFS, SUMIFS, INDEX and MATCH) and draws four charts and four KPI tiles. We check every number against an independent calculation in plain Python, and then add a ninth file to see the dashboard update. Built and drawn in LibreOffice, not in desktop Excel, so charts may look a little different in Excel.

Watch the video on YouTube: [https://youtu.be/B1xgq8loPVs](https://youtu.be/B1xgq8loPVs). Spanish audio track available in the video's settings (gear icon, Audio track).

## In this video

- [0:00 The problem](https://youtu.be/B1xgq8loPVs?t=0)
- [0:18 Load the files](https://youtu.be/B1xgq8loPVs?t=18)
- [1:19 The formulas](https://youtu.be/B1xgq8loPVs?t=79)
- [1:52 The dashboard](https://youtu.be/B1xgq8loPVs?t=112)
- [2:45 Check the numbers](https://youtu.be/B1xgq8loPVs?t=165)
- [3:09 Next Monday](https://youtu.be/B1xgq8loPVs?t=189)
- [3:45 Limits](https://youtu.be/B1xgq8loPVs?t=225)
- [4:12 Next video](https://youtu.be/B1xgq8loPVs?t=252)

## The problem

Every Monday, a new CSV file arrives. Pasting it into last week's dashboard works, until the day it silently does not. In this video we build a weekly KPI dashboard straight from the CSV files, and we check every number on it.

## Load the files

Here are eight weekly exports from a fictional shop, weeks 34 to 41. One script reads them all. It reads 683 rows, but only 650 are real orders. 28 are duplicates, and 5 belong to the next week. The export runs on Monday morning, so each file also holds the first hours of the new week, and the next file repeats them.

```console
$ python build_dashboard.py exports
Files read:            8  (W34 to W41)
Rows read:           683
Duplicate orders:     28  (the same order is in two files)
Held back:             5  (dated after W41, they come in the next file)
Orders kept:         650
Saved: kpi_dashboard.xlsx
```

What if we skip the cleaning? Week 41 revenue would be 5.6 percent too high. And the dashboard would show week 42 as the latest week, with only 5 orders. No error, just wrong numbers.

```console
$ python naive_check.py exports
Stacking the files with no cleaning:
  Latest week would be W42 with only 5 orders
  W41 revenue with duplicates: 3,475.80
  W41 revenue, cleaned:        3,290.90
  Overstated by:              5.6%
```

The cleaning is a few lines of pandas. Columns are read by name, because one file has them in a different order. Repeated order IDs are dropped, after checking that the copies are identical. And orders dated after the last file are held back, until their own file arrives.

`build_dashboard.py`, lines 27 to 46:

```python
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
```

## The formulas

The script does not calculate the KPIs. The workbook does, with formulas. The week comes from each order date, with WEEKNUM and type 21, which is the ISO week. Then COUNTIFS counts the orders of each week, and SUMIFS adds up the revenue. The rest are simple divisions.

`formulas.txt`, lines 1 to 12:

```text
Data sheet, column G (copied down)

G2   =WEEKNUM(B2,21)

Weekly sheet, row 2 (copied down)

B2   =COUNTIFS(Data!$G:$G,A2)
C2   =SUMIFS(Data!$E:$E,Data!$G:$G,A2)
D2   =C2/B2
E2   =COUNTIFS(Data!$G:$G,A2,Data!$F:$F,"Yes")
F2   =E2/B2

```

That gives one row per week: orders, revenue, average order value, refunded orders, and refund rate. On the right, the revenue by region for the week shown.

*On screen: kpi_dashboard.xlsx · Weekly, see it at [1:40](https://youtu.be/B1xgq8loPVs?t=100).*

## The dashboard

The dashboard has one input cell: the week shown, the latest one by default. Each KPI tile uses INDEX and MATCH to find that week's row, and the change compares it with the week before. Type another week, and the whole dashboard moves.

`formulas_dashboard.txt`, lines 1 to 11:

```text
Dashboard sheet

C4   =MAX(Weekly!$A$2:$A$9)
     week shown: the latest week by default

B7   =INDEX(Weekly!$C$2:$C$9,MATCH($C$4,Weekly!$A$2:$A$9,0))
     revenue of the week shown

B8   =B7/INDEX(Weekly!$C$2:$C$9,MATCH($C$4-1,Weekly!$A$2:$A$9,0))-1
     change against the previous week

```

Here is week 41. Revenue is up 25.9 percent on the week before. Orders are down 1.1 percent. Average order value is up 27.3 percent. The refund rate is 4.5 percent, down 4.4 points. Good news is green and bad news is red. For the refund rate, a rise is bad, so the colors are reversed.

*On screen: kpi_dashboard.xlsx · Dashboard, see it at [2:09](https://youtu.be/B1xgq8loPVs?t=129).*

Below, four charts read the Weekly sheet: revenue and orders per week, revenue by region for the week shown, and the refund rate on its own line.

*On screen: kpi_dashboard.xlsx · Dashboard, see it at [2:34](https://youtu.be/B1xgq8loPVs?t=154).*

## Check the numbers

Now the part that matters: checking the dashboard. A separate Python script uses only the csv module. No pandas, no spreadsheet. It calculates the same KPIs from the raw files and compares them with the recalculated workbook. They are the same. We also type week 39 in the week cell and check again. All 64 cells match.

```console
$ python verify.py exports
KPI, week 41            Workbook    Python     vs W40
Revenue                 3,290.90  3,290.90     +25.9%
Orders                        89        89      -1.1%
Average order value        36.98     36.98     +27.3%
Refund rate                 4.5%      4.5%    -4.4 pp

Orders in Python:       650
Orders in workbook:     650
Weekly table cells:     40
Dashboard cells:        12
Week 39 selected:       12 cells
Total cells compared:   64
Different:              0
MATCH
```

## Next Monday

Next Monday, a ninth file arrives. We drop it in the folder and run the same command. Now it reads 9 files, 33 duplicates and 743 orders.

```console
$ python build_dashboard.py exports
Files read:            9  (W34 to W42)
Rows read:           776
Duplicate orders:     33  (the same order is in two files)
Held back:             0  (dated after W42, they come in the next file)
Orders kept:         743
Saved: kpi_dashboard.xlsx
```

The dashboard now shows week 42. Revenue is down 9.7 percent. The script rebuilt the workbook, so the charts have one more point. Nobody touched a chart or a formula by hand.

*On screen: kpi_dashboard.xlsx · Dashboard, see it at [3:23](https://youtu.be/B1xgq8loPVs?t=203).*

And we run the check again. The same independent calculation agrees with the new dashboard.

```console
$ python verify.py exports
KPI, week 42            Workbook    Python     vs W41
Revenue                 2,970.40  2,970.40      -9.7%
Orders                        93        93      +4.5%
Average order value        31.94     31.94     -13.6%
Refund rate                 5.4%      5.4%    +0.9 pp

Orders in Python:       743
Orders in workbook:     743
Weekly table cells:     45
Dashboard cells:        12
Week 40 selected:       12 cells
Total cells compared:   69
Different:              0
MATCH
```

## Limits

Some limits. We built and drew this in LibreOffice, not in desktop Excel, so the charts can look a little different there. The formulas are standard, and Microsoft documents the ISO option of WEEKNUM, but we did not run them in Excel. The data is fictional: your own files will have their own surprises. So check the first run by hand. Power Query is another way to load CSV files. We did not test it here.

**What this does not cover**

- Built and drawn in LibreOffice, not in desktop Excel
- Charts can look different in Excel; formulas not run there
- Fictional data: check your own files by hand on the first run
- Power Query is another way to load CSV files: not tested here

## Next video

Next time, a VBA macro of 299 lines becomes 55 lines of Python, and we check that the result is the same.

## Download the files

The scripts and small data files used in this video (the data is fictional). Folder: [`files/kpi-dashboard/`](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/).

- [build_dashboard.py](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/build_dashboard.py)
- [formulas.txt](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/formulas.txt)
- [formulas_dashboard.txt](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/formulas_dashboard.txt)
- [kpi_dashboard.xlsx](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/kpi_dashboard.xlsx)
- [kpi_dashboard_w42.xlsx](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/kpi_dashboard_w42.xlsx)
- [lo.py](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/lo.py)
- [make_data.py](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/make_data.py)
- [naive_check.py](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/naive_check.py)
- [run_case.py](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/run_case.py)
- [verify.py](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/verify.py)
- [outputs/carga.txt](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/outputs/carga.txt)
- [outputs/lunes.txt](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/outputs/lunes.txt)
- [outputs/sin_limpiar.txt](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/outputs/sin_limpiar.txt)
- [outputs/verificacion.txt](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/outputs/verificacion.txt)
- [outputs/verificacion_w42.txt](https://ikablocontact.github.io/automate-the-office/files/kpi-dashboard/outputs/verificacion_w42.txt)

## More

- Video: [Excel Dashboard Tutorial: Weekly KPI Dashboard From CSV Files](https://youtu.be/B1xgq8loPVs)
- Channel: [Automate the Office](https://www.youtube.com/@AutomateTheOffice)
- All tutorials: [https://ikablocontact.github.io/automate-the-office/](https://ikablocontact.github.io/automate-the-office/)

*The data in these tutorials is fictional. Every number quoted comes from code that was actually run.*
