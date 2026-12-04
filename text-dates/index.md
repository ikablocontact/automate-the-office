# Excel Date Format Won't Change? Fix Text Dates for Good

<div class="video"><iframe src="https://www.youtube-nocookie.com/embed/nl1fugZUXAg" title="Excel Date Format Won&#x27;t Change? Fix Text Dates for Good" loading="lazy" allow="accelerometer; encrypted-media; picture-in-picture" allowfullscreen></iframe></div>

Excel date format won't change? Usually the cells are text, not dates. We take one messy export of 30 orders, with dates in five different formats (dd/mm/yyyy, mm/dd/yyyy, yyyy-mm-dd, month names and serial numbers) plus hidden spaces, and find out why changing the format does nothing. Then we see why the DATEVALUE function gives different answers under different regional settings, deal with the ambiguous text 03/04/2026 using an explicit rule, and build formulas that turn every date into a real date. The result is checked with a separate Python script. Tested in LibreOffice, not in desktop Excel.

Watch the video on YouTube: [https://youtu.be/nl1fugZUXAg](https://youtu.be/nl1fugZUXAg). Spanish audio track available in the video's settings (gear icon, Audio track).

## In this video

- [0:00 The problem](https://youtu.be/nl1fugZUXAg?t=0)
- [0:26 Why the format does nothing](https://youtu.be/nl1fugZUXAg?t=26)
- [0:47 Five formats in one column](https://youtu.be/nl1fugZUXAg?t=47)
- [1:08 Why DATEVALUE is not enough](https://youtu.be/nl1fugZUXAg?t=68)
- [1:41 The rule for 03/04/2026](https://youtu.be/nl1fugZUXAg?t=101)
- [2:08 The fix, step by step](https://youtu.be/nl1fugZUXAg?t=128)
- [3:18 Checking the result](https://youtu.be/nl1fugZUXAg?t=198)
- [4:01 Limits](https://youtu.be/nl1fugZUXAg?t=241)
- [4:34 Next video](https://youtu.be/nl1fugZUXAg?t=274)

## The problem

You select a column of dates and change the format. Nothing changes. In this video we take one messy export, find out why, fix every date with formulas, and check the result with Python.

Here are 30 orders from a fictional company, with dates from three sources. We set the date format, year, month, day, on the whole column. Most dates did not change.

*On screen: dates_export.xlsx · Orders, see it at [0:13](https://youtu.be/nl1fugZUXAg?t=13).*

## Why the format does nothing

The reason is in the file. We count how each cell is stored. Three cells are real dates, and their format worked. The other 27 are text. Excel stores dates as serial numbers, says Microsoft, and a date format only changes how a number is shown. Text has no number to change.

```console
$ python inspect_types.py
Date column, cells:    30
Number format on all:  yyyy-mm-dd

Stored as a number:     3   (the format works)
Stored as text:        27   (the format does nothing)
```

## Five formats in one column

The text is not consistent either. We group the cells by format. Slash dates are the biggest group, 14 cells, and seven of them can be read two ways. Then year first, two kinds of month names, and serial numbers. Some cells also hide extra spaces, two of them character 160.

```console
$ python list_formats.py
Cells in the Date column:  30

Format                    Cells   Example
dd/mm/yyyy or mm/dd/yyyy     14   25/03/2026
yyyy-mm-dd                    5   2026-03-12
day Mon yyyy                  3   30 Apr 2026
Month day, yyyy               3   April 16, 2026
serial number                 5   46136

Extra normal spaces:        3
Non-breaking spaces (160):  2
Slash dates that read both ways: 7 of 14
```

## Why DATEVALUE is not enough

The usual answer is DATEVALUE. We try it on the 27 text cells. With a US setting in LibreOffice, 14 dates are right, 4 are wrong with no error, and 9 are errors. With a Spanish setting the answers change: 03/04/2026 is March 4 in one and April 3 in the other. Microsoft says the result depends on the system date setting. Counting April orders this way gives 5 or 6. The real number is 11.

```console
$ python naive_datevalue.py
=DATEVALUE(C2), LibreOffice, 27 text cells, not cleaned

Regional setting  Right  Wrong date  #VALUE!  April orders
en-US                14           4        9             5
es-ES                14           3       10             6

April orders among those 27, really: 11

Text 03/04/2026, really 3 April:
  en-US gives 2026-03-04, es-ES gives 2026-04-03
```

## The rule for 03/04/2026

Now the hard part: 03/04/2026. April 3, or March 4? The text alone cannot say, so we need an explicit rule. In this made-up case the Source column gives it. The EU shop writes the day first. The US shop writes the month first. If the month comes out above 12, the row contradicts its source, and we mark it CHECK instead of guessing.

**The rule for slash dates**

- EU shop: dd/mm/yyyy
- US shop: mm/dd/yyyy
- Month above 12: CHECK, never guess
- No Source column? Ask who made the file

## The fix, step by step

First, clean the text. SUBSTITUTE swaps the non-breaking space for a normal one, and TRIM removes extra spaces. Microsoft says TRIM alone does not remove character 160. Then we detect the format from the shape of the text.

`formulas.txt`, lines 3 to 11:

```text
D  Cleaned text
=TRIM(SUBSTITUTE(C2,UNICHAR(160)," "))

E  Format
=IF(LEN(D2)=5,"serial",
 IF(MID(D2,5,1)="-","ISO",
 IF(MID(D2,3,1)="/","slash",
 IF(ISNUMBER(-LEFT(D2,1)),
  "day-month-name","month-name"))))
```

Then we take the date apart. The month formula shows the idea. For slash dates, the Source column decides which number is the month. For month names, SEARCH finds the name in a string of twelve abbreviations, and its position gives the month.

`formulas.txt`, lines 23 to 32:

```text
G  Month
=IF(E2="ISO",VALUE(MID(D2,6,2)),
 IF(E2="slash",VALUE(IF(B2="EU shop",
  MID(D2,4,2),LEFT(D2,2))),
 IF(E2="day-month-name",
  (SEARCH(MID(D2,FIND(" ",D2)+1,3),
  "JanFebMarAprMayJunJulAugSepOctNovDec")+2)/3,
 IF(E2="month-name",
  (SEARCH(LEFT(D2,3),
  "JanFebMarAprMayJunJulAugSepOctNovDec")+2)/3,""))))
```

Last, the date. A serial number just becomes a number. Everything else goes into DATE, which builds a date from three numbers and reads no text. One guard: if the month is above 12, we return CHECK. DATE would not complain. Microsoft says it adds the extra months to the year.

`formulas.txt`, lines 34 to 42:

```text
H  Year
=IF(E2="serial","",
 IF(E2="ISO",VALUE(LEFT(D2,4)),
 VALUE(RIGHT(D2,4))))

I  Date (clean)
=IF(E2="serial",VALUE(D2),
 IF(G2>12,"CHECK",
 DATE(H2,G2,F2)))
```

Here is the result. Every row now has a real date, in one format. One row says CHECK, in red. It says US shop, but its date has the day first. A person has to decide that one, not a formula.

*On screen: date_fix.xlsx · Orders, see it at [3:03](https://youtu.be/nl1fugZUXAg?t=183).*

## Checking the result

Here is the ambiguous text again. The same text, 03/04/2026, gives April 3 for the EU shop and March 4 for the US shop. The rule decides, and it is written down. The row that contradicts its source is flagged.

```console
$ python show_ambiguous.py
The same text, 03/04/2026, from two sources

Order   Source   Text         Day  Month  Date
A-2002  US shop  03/04/2026     4      3  2026-03-04
A-2014  EU shop  03/04/2026     3      4  2026-04-03

Rule: EU shop = dd/mm/yyyy, US shop = mm/dd/yyyy
A month above 12 is a contradiction:
A-2020  US shop  25/03/2026     3     25  CHECK
```

As always, we check the check. A separate Python script reads the raw text with the same rule, using the datetime module and no spreadsheet functions. It agrees in 29 rows and flags the same one row. All 29 match the true dates we used to build the text. The result is identical in both settings.

```console
$ python verify.py
Rows compared:                 30
Same date as Python:           29
Flagged CHECK by both:         1
Different:                     0
Equal to the true date:        29 of 29
Same result in en-US / es-ES:  yes
Formulas on screen = workbook: yes
MATCH
```

## Limits

Now the limits. We ran everything in LibreOffice, not desktop Excel, so check your own file. Microsoft says DATEVALUE can vary with the system date setting; we did not test Excel. Our formulas need four digit years, English month names and these five formats, and do not check impossible days like February 31. UNICHAR needs a recent Excel. And the Source rule is an assumption: in your data, ask who made the file.

**What this does not cover**

- Tested in LibreOffice; DATEVALUE and UNICHAR not tested in Excel
- Needs 4-digit years, English month names, these 5 formats
- Impossible days (February 31) are not checked
- The Source rule is an assumption: ask who made your file

## Next video

Next time, a weekly KPI dashboard, built from CSV files.

## Download the files

The scripts and small data files used in this video (the data is fictional). Folder: [`files/text-dates/`](https://ikablocontact.github.io/automate-the-office/files/text-dates/).

- [build_case.py](https://ikablocontact.github.io/automate-the-office/files/text-dates/build_case.py)
- [date_fix.xlsx](https://ikablocontact.github.io/automate-the-office/files/text-dates/date_fix.xlsx)
- [dates_export.xlsx](https://ikablocontact.github.io/automate-the-office/files/text-dates/dates_export.xlsx)
- [formulas.txt](https://ikablocontact.github.io/automate-the-office/files/text-dates/formulas.txt)
- [inspect_types.py](https://ikablocontact.github.io/automate-the-office/files/text-dates/inspect_types.py)
- [list_formats.py](https://ikablocontact.github.io/automate-the-office/files/text-dates/list_formats.py)
- [lo.py](https://ikablocontact.github.io/automate-the-office/files/text-dates/lo.py)
- [naive_datevalue.py](https://ikablocontact.github.io/automate-the-office/files/text-dates/naive_datevalue.py)
- [show_ambiguous.py](https://ikablocontact.github.io/automate-the-office/files/text-dates/show_ambiguous.py)
- [truth.csv](https://ikablocontact.github.io/automate-the-office/files/text-dates/truth.csv)
- [verify.py](https://ikablocontact.github.io/automate-the-office/files/text-dates/verify.py)
- [outputs/ambiguo.txt](https://ikablocontact.github.io/automate-the-office/files/text-dates/outputs/ambiguo.txt)
- [outputs/formatos.txt](https://ikablocontact.github.io/automate-the-office/files/text-dates/outputs/formatos.txt)
- [outputs/ingenuo.txt](https://ikablocontact.github.io/automate-the-office/files/text-dates/outputs/ingenuo.txt)
- [outputs/tipos.txt](https://ikablocontact.github.io/automate-the-office/files/text-dates/outputs/tipos.txt)
- [outputs/verificacion.txt](https://ikablocontact.github.io/automate-the-office/files/text-dates/outputs/verificacion.txt)

## More

- Video: [Excel Date Format Won't Change? Fix Text Dates for Good](https://youtu.be/nl1fugZUXAg)
- Channel: [Automate the Office](https://www.youtube.com/@AutomateTheOffice)
- All tutorials: [https://ikablocontact.github.io/automate-the-office/](https://ikablocontact.github.io/automate-the-office/)

*The data in these tutorials is fictional. Every number quoted comes from code that was actually run.*
