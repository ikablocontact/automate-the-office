# Excel Remove Duplicates Safely: Clean 10,000 Rows

<div class="video"><iframe src="https://www.youtube-nocookie.com/embed/VEVyA_rqH_E" title="Excel Remove Duplicates Safely: Clean 10,000 Rows" loading="lazy" allow="accelerometer; encrypted-media; picture-in-picture" allowfullscreen></iframe></div>

Excel's Remove Duplicates button deletes rows for good. We build a fictional list of 10,000 orders with exact copies, the same order typed in different ways (capitals, spaces, accents), and look-alike rows that are really different orders. A script that follows the rule Microsoft documents for the button first leaves 500 duplicates in the file, and with fewer columns selected it deletes 384 real orders. Then we use a safer method: helper columns with TRIM, SUBSTITUTE and COUNTIFS that mark KEEP, DELETE or REVIEW without touching the original, and we check every row with an independent Python count. Formulas tested in LibreOffice, not in desktop Excel.

Watch the video on YouTube: [https://youtu.be/VEVyA_rqH_E](https://youtu.be/VEVyA_rqH_E). Spanish audio track available in the video's settings (gear icon, Audio track).

## In this video

- [0:00 The problem](https://youtu.be/VEVyA_rqH_E?t=0)
- [0:46 What the button does](https://youtu.be/VEVyA_rqH_E?t=46)
- [1:40 A rule before any delete](https://youtu.be/VEVyA_rqH_E?t=100)
- [2:01 The safe method](https://youtu.be/VEVyA_rqH_E?t=121)
- [3:06 Applying it](https://youtu.be/VEVyA_rqH_E?t=186)
- [3:30 Checking the result](https://youtu.be/VEVyA_rqH_E?t=210)
- [3:48 Limits](https://youtu.be/VEVyA_rqH_E?t=228)
- [4:16 Next video](https://youtu.be/VEVyA_rqH_E?t=256)

## The problem

Remove Duplicates is one click in Excel. It deletes rows for real, and once you save, there is no way back. In this video we clean a list of 10,000 orders, see what the button can destroy, and then use a safer method that deletes nothing until you decide.

Here are the first rows of a fictional order list. It has 10,000 rows and four kinds of trouble. Some rows are exact copies. Some are the same order typed in a different way: capitals, extra spaces, no accents. Some look like copies but are real: the same customer bought the same product twice, with different order numbers. And a few share an order number but not the amount. You cannot tell them apart by eye.

*On screen: orders.xlsx · Orders, see it at [0:18](https://youtu.be/VEVyA_rqH_E?t=18).*

## What the button does

First, the default: every column selected. Microsoft says Excel compares the columns you select, keeps the first row, and deletes the others. This PC has no desktop Excel, so a Python script follows that rule. It removes 300 rows, the exact copies, and no real order is lost. But 500 duplicate rows are still in the file, because a space or an accent makes a row look different.

```console
$ python naive_remove.py all
Columns selected: all
Rows before:                     10,000
Rows after:                       9,700
Rows removed:                       300
Real orders lost:                     0  (worth 0.00)
Duplicate rows still there:         500
```

So you try fewer columns: e-mail, product and date. Now a second order from the same customer, for the same product on the same day, counts as a copy. And Microsoft says the whole row is deleted, even the columns you did not select. The result is worse. 384 real orders disappear, worth almost thirty-four thousand in sales. And 360 duplicates are still there.

```console
$ python naive_remove.py email,product,date
Columns selected: email,product,date
Rows before:                     10,000
Rows after:                       9,176
Rows removed:                       824
Real orders lost:                   384  (worth 33,891.80)
Duplicate rows still there:         360
```

## A rule before any delete

So we need a rule first. In this file the order number is the identity. After we clean capitals and spaces, the same number with the same content is a duplicate. A different number is a different order, even for the same customer. And the same number with different content needs a person, not a delete.

**What counts as a duplicate here**

- Same order ID, same content, after cleaning: DELETE
- Different order ID, same customer: KEEP (a real new order)
- Same order ID, different content: REVIEW
- Never edit the original: it stays as it is

## The safe method

The safe method adds helper columns and deletes nothing. The Key column cleans the order number. UNICHAR 160 is the non-breaking space, and TRIM does not remove it, so SUBSTITUTE swaps it for a normal space first. Then TRIM, and capitals. The Content column does the same for e-mail and product, and joins them with the date, units and amount. We leave the name out: accents change, but the order number does not.

`formulas.txt`, lines 1 to 6:

```text
Row 2 of each helper column, copied down to row 10001 (split to fit the screen)

H  Key      =UPPER(TRIM(SUBSTITUTE(A2,UNICHAR(160)," ")))
I  Content  =LOWER(TRIM(SUBSTITUTE(B2,UNICHAR(160)," ")))
              &"|"&LOWER(TRIM(SUBSTITUTE(D2,UNICHAR(160)," ")))
              &"|"&E2&"|"&F2&"|"&G2
```

Then the Status column. If the key has not appeared above, it says KEEP. If the key appeared above with the same content, it says DELETE. If the key appeared with different content, it says REVIEW. The ranges only look at the rows above, so the first row of each order is always the one kept.

`formulas.txt`, lines 1 to 8:

```text
Row 2 of each helper column, copied down to row 10001 (split to fit the screen)

H  Key      =UPPER(TRIM(SUBSTITUTE(A2,UNICHAR(160)," ")))
I  Content  =LOWER(TRIM(SUBSTITUTE(B2,UNICHAR(160)," ")))
              &"|"&LOWER(TRIM(SUBSTITUTE(D2,UNICHAR(160)," ")))
              &"|"&E2&"|"&F2&"|"&G2
J  Status   =IF(COUNTIF(H$2:H2,H2)=1,"KEEP",
              IF(COUNTIFS(H$2:H2,H2,I$2:I2,I2)>1,"DELETE","REVIEW"))
```

Here is the result in the sheet. The red rows are copies, even the ones typed in a different way. The yellow row has the same order number but different units, so it waits for you. And the two orders from the same customer for the same product are not touched.

*On screen: orders.xlsx · Orders, see it at [2:49](https://youtu.be/VEVyA_rqH_E?t=169).*

## Applying it

Now a script copies every row that is not marked DELETE into a new file. The original still has 10,000 rows. The clean file has 9,212: 9,200 orders, plus 12 rows that wait for review. 788 copies are gone, and every one was a copy of an order that is still in the file.

```console
$ python safe_clean.py
KEEP:     9,200   first row of each order
DELETE:     788   same order, same content
REVIEW:      12   same order ID, different content

orders.xlsx still has:  10,000 rows (never edited)
orders_clean.csv has:    9,212 rows (KEEP + REVIEW)
```

## Checking the result

As always, we check the check. A separate Python script ignores the formulas. It cleans the text with its own rules, classifies every row, and compares with the sheet. All 10,000 rows agree, and no real order is missing from the clean file.

```console
$ python verify.py
Rows compared:                   10,000
Same status as the sheet:        10,000
Same label as the answer key:    10,000
Different:                            0
Names agree after accents:          788 of 788 deleted rows
Real orders missing in clean:         0
MATCH
```

## Limits

Be honest about the limits. We did not run the button itself, because we have no desktop Excel. Our script follows Microsoft's description, and it compares exact text, so Excel may count capitals differently and your numbers may change. The formulas ran in LibreOffice. Microsoft lists UNICHAR for Excel 2016 and later. And the rule that the order number is the identity fits this file. Check yours before you delete anything.

**What this does not cover**

- The button itself was not run: no desktop Excel here
- Our script compares exact text; Excel may treat capitals differently
- Formulas tested in LibreOffice; UNICHAR is listed for Excel 2016+
- Your own file may need a different rule: test on a copy first

## Next video

Next time, we extract data from 200 invoice PDFs into Excel with Python.

## Download the files

The scripts and small data files used in this video (the data is fictional). Folder: [`files/remove-duplicates/`](https://ikablocontact.github.io/automate-the-office/files/remove-duplicates/).

- [build_case.py](https://ikablocontact.github.io/automate-the-office/files/remove-duplicates/build_case.py)
- [formulas.txt](https://ikablocontact.github.io/automate-the-office/files/remove-duplicates/formulas.txt)
- [naive_remove.py](https://ikablocontact.github.io/automate-the-office/files/remove-duplicates/naive_remove.py)
- [recalc.py](https://ikablocontact.github.io/automate-the-office/files/remove-duplicates/recalc.py)
- [safe_clean.py](https://ikablocontact.github.io/automate-the-office/files/remove-duplicates/safe_clean.py)
- [verify.py](https://ikablocontact.github.io/automate-the-office/files/remove-duplicates/verify.py)
- [outputs/ingenuo_todas.txt](https://ikablocontact.github.io/automate-the-office/files/remove-duplicates/outputs/ingenuo_todas.txt)
- [outputs/ingenuo_tres.txt](https://ikablocontact.github.io/automate-the-office/files/remove-duplicates/outputs/ingenuo_tres.txt)
- [outputs/limpieza.txt](https://ikablocontact.github.io/automate-the-office/files/remove-duplicates/outputs/limpieza.txt)
- [outputs/verificacion.txt](https://ikablocontact.github.io/automate-the-office/files/remove-duplicates/outputs/verificacion.txt)

## More

- Video: [Excel Remove Duplicates Safely: Clean 10,000 Rows](https://youtu.be/VEVyA_rqH_E)
- Channel: [Automate the Office](https://www.youtube.com/@AutomateTheOffice)
- All tutorials: [https://ikablocontact.github.io/automate-the-office/](https://ikablocontact.github.io/automate-the-office/)

*The data in these tutorials is fictional. Every number quoted comes from code that was actually run.*
