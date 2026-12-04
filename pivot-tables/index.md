# Pivot Tables Explained: One Dataset, Four Answers

<div class="video"><iframe src="https://www.youtube-nocookie.com/embed/dlUhxC8pBMY" title="Pivot Tables Explained: One Dataset, Four Answers" loading="lazy" allow="accelerometer; encrypted-media; picture-in-picture" allowfullscreen></iframe></div>

What is a pivot table, and how do you use it? We take one table of 160 fictional sales orders and answer four different questions by only changing which fields go in Rows, Columns, Values and Filter: total by region, count and average by category, a region-by-category grid, and a monthly view of one region. Every number is checked with a separate calculation in plain Python. We also show the trap that catches most beginners: a pivot table does not update until you refresh it. Built in LibreOffice Calc, not in desktop Excel: the idea is the same, but menus and some labels differ.

Watch the video on YouTube: [https://youtu.be/dlUhxC8pBMY](https://youtu.be/dlUhxC8pBMY). Spanish audio track available in the video's settings (gear icon, Audio track).

## In this video

- [0:00 The idea](https://youtu.be/dlUhxC8pBMY?t=0)
- [0:34 Question 1: by region](https://youtu.be/dlUhxC8pBMY?t=34)
- [1:06 Question 2: count and average](https://youtu.be/dlUhxC8pBMY?t=66)
- [1:47 Question 3: rows and columns](https://youtu.be/dlUhxC8pBMY?t=107)
- [2:24 Question 4: a filter](https://youtu.be/dlUhxC8pBMY?t=144)
- [2:58 The trap: refresh](https://youtu.be/dlUhxC8pBMY?t=178)
- [3:23 Checking the numbers](https://youtu.be/dlUhxC8pBMY?t=203)
- [3:41 Limits](https://youtu.be/dlUhxC8pBMY?t=221)
- [4:03 Next video](https://youtu.be/dlUhxC8pBMY?t=243)

## The idea

You have a long table of sales. Four people ask you four different questions. You do not need four reports. You need one pivot table, arranged four ways. In this video we build four of them from one dataset, and we check every number.

Here is the data: 160 orders from a fictional shop. One row per order, with region, category, month, units and revenue. A pivot table does not change these rows. It groups them, and then it calculates one number for each group.

*On screen: sales.csv · Data, see it at [0:17](https://youtu.be/dlUhxC8pBMY?t=17).*

## Question 1: by region

Question one: which region sells the most? A pivot table has areas where you drop fields. Put the region in Rows. Put the revenue in Values, and choose Sum. That is the whole recipe: what to group by, and what to calculate.

`layout.txt`, lines 1 to 17:

```text
Question 1: Which region sells the most?
  Rows:    Region
  Values:  Sum of Revenue

Question 2: How big is the average order in each category?
  Rows:    Category
  Values:  Count of Order ID, Average of Revenue

Question 3: Which category sells best in each region?
  Rows:    Region
  Columns: Category
  Values:  Sum of Revenue

Question 4: How does revenue change by month in the West?
  Rows:    Month
  Values:  Sum of Revenue
  Filter:  Region = West
```

Four rows, one per region, and a total. Each number is the sum of many order rows. The West is first with 10,291. The South is very close, with 10,188.

*On screen: sales_pivots · Q1 Region, see it at [0:50](https://youtu.be/dlUhxC8pBMY?t=50).*

## Question 2: count and average

Same data, new question: how big is the average order in each category? We group by category, but now we calculate two things: a count of orders and an average of revenue. The calculation is not always a sum. Microsoft says Excel sums number fields by default, and counts text fields. You can change it.

`layout.txt`, lines 1 to 17:

```text
Question 1: Which region sells the most?
  Rows:    Region
  Values:  Sum of Revenue

Question 2: How big is the average order in each category?
  Rows:    Category
  Values:  Count of Order ID, Average of Revenue

Question 3: Which category sells best in each region?
  Rows:    Region
  Columns: Category
  Values:  Sum of Revenue

Question 4: How does revenue change by month in the West?
  Rows:    Month
  Values:  Sum of Revenue
  Filter:  Region = West
```

Furniture has the fewest orders, 39, but the biggest average order, about 385. Paper has 60 orders, and an average of only 71. So the count and the average tell different stories. A total alone would hide that.

*On screen: sales_pivots · Q2 Category, see it at [1:29](https://youtu.be/dlUhxC8pBMY?t=89).*

## Question 3: rows and columns

Question three: which category sells best in each region? Now there are two things to group by. The region goes in Rows, and the category goes in Columns. Values stay the same. Rows and columns together make a grid.

`layout.txt`, lines 1 to 17:

```text
Question 1: Which region sells the most?
  Rows:    Region
  Values:  Sum of Revenue

Question 2: How big is the average order in each category?
  Rows:    Category
  Values:  Count of Order ID, Average of Revenue

Question 3: Which category sells best in each region?
  Rows:    Region
  Columns: Category
  Values:  Sum of Revenue

Question 4: How does revenue change by month in the West?
  Rows:    Month
  Values:  Sum of Revenue
  Filter:  Region = West
```

Each region has its own winner. In the South, furniture leads with 6,977. In the West, tech leads with 6,362. So the best category depends on where you look. The first table, the total by region, could not show this. Same rows, just a different arrangement.

*On screen: sales_pivots · Q3 Region x Category, see it at [2:03](https://youtu.be/dlUhxC8pBMY?t=123).*

## Question 4: a filter

Question four: how does revenue change by month, only in the West? The month goes in Rows. The region goes into a filter, and we set it to West. Now the table only counts West orders.

`layout.txt`, lines 1 to 17:

```text
Question 1: Which region sells the most?
  Rows:    Region
  Values:  Sum of Revenue

Question 2: How big is the average order in each category?
  Rows:    Category
  Values:  Count of Order ID, Average of Revenue

Question 3: Which category sells best in each region?
  Rows:    Region
  Columns: Category
  Values:  Sum of Revenue

Question 4: How does revenue change by month in the West?
  Rows:    Month
  Values:  Sum of Revenue
  Filter:  Region = West
```

The best month in the West was May, with 2,782. The weakest was March, with 791. The total of 10,291 is the same West number as in the first table. Same data, same answer, different view.

*On screen: sales_pivots · Q4 Months West, see it at [2:38](https://youtu.be/dlUhxC8pBMY?t=158).*

## The trap: refresh

Now the trap. A pivot table works on a snapshot of your data. Microsoft says you must refresh it after the data changes. Here we add 1,000 to one West order. The pivot table still shows 10,291. After a refresh, it shows 11,291. LibreOffice behaves the same way here. So refresh first, then trust the numbers.

```console
$ python build_pivots.py   # LibreOffice's own Python
Refresh test: add 1,000.00 to the revenue of one West order in the Data sheet
  Source cell G10:         604.56 -> 1,604.56
  West total before the edit:     10,291.42
  West total after the edit:      10,291.42   (pivot table not refreshed)
  West total after Refresh:       11,291.42
```

## Checking the numbers

As always, we check the check. A separate Python script reads the same C S V file and does the grouping with plain dictionaries. No spreadsheet, no pivot code. It compares 36 numbers from the four tables, and finds zero differences.

```console
$ python verify.py
Q1 region: checked
Q2 category: checked
Q3 region x category: checked
Q4 months in the West: checked

Orders in sales.csv:     160
Pivot tables in the file: 4
Numbers compared:        36
Different:               0
MATCH
```

## Limits

Be honest about the limits. We built everything in LibreOffice, not in desktop Excel. The idea is the same, but menus and some labels differ. The saved file holds four pivot tables, but we did not open it in Excel. The data is fictional, and the Month column is plain text that we added ourselves.

**What this does not cover**

- Built in LibreOffice, not in desktop Excel
- Saved file not opened in Excel
- Fictional data; Month is a plain-text column
- A pivot table needs a Refresh after the data changes

## Next video

Next time, we send email from Excel automatically, with overdue invoice reminders and a Python script.

## Download the files

The scripts and small data files used in this video (the data is fictional). Folder: [`files/pivot-tables/`](https://ikablocontact.github.io/automate-the-office/files/pivot-tables/).

- [build_pivots.py](https://ikablocontact.github.io/automate-the-office/files/pivot-tables/build_pivots.py)
- [layout.txt](https://ikablocontact.github.io/automate-the-office/files/pivot-tables/layout.txt)
- [make_data.py](https://ikablocontact.github.io/automate-the-office/files/pivot-tables/make_data.py)
- [pivot_values.json](https://ikablocontact.github.io/automate-the-office/files/pivot-tables/pivot_values.json)
- [sales.csv](https://ikablocontact.github.io/automate-the-office/files/pivot-tables/sales.csv)
- [sales_pivots.ods](https://ikablocontact.github.io/automate-the-office/files/pivot-tables/sales_pivots.ods)
- [sales_pivots.xlsx](https://ikablocontact.github.io/automate-the-office/files/pivot-tables/sales_pivots.xlsx)
- [verify.py](https://ikablocontact.github.io/automate-the-office/files/pivot-tables/verify.py)
- [outputs/pivots.txt](https://ikablocontact.github.io/automate-the-office/files/pivot-tables/outputs/pivots.txt)
- [outputs/refresh.txt](https://ikablocontact.github.io/automate-the-office/files/pivot-tables/outputs/refresh.txt)
- [outputs/verificacion.txt](https://ikablocontact.github.io/automate-the-office/files/pivot-tables/outputs/verificacion.txt)

## More

- Video: [Pivot Tables Explained: One Dataset, Four Answers](https://youtu.be/dlUhxC8pBMY)
- Channel: [Automate the Office](https://www.youtube.com/@AutomateTheOffice)
- All tutorials: [https://ikablocontact.github.io/automate-the-office/](https://ikablocontact.github.io/automate-the-office/)

*The data in these tutorials is fictional. Every number quoted comes from code that was actually run.*
