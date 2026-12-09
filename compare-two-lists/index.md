# Excel Compare Two Lists and Return Differences: Missing, New and Changed

<div class="video"><iframe src="https://www.youtube-nocookie.com/embed/yM9LS8V_0kE" title="Excel Compare Two Lists and Return Differences: Missing, New and Changed" loading="lazy" allow="accelerometer; encrypted-media; picture-in-picture" allowfullscreen></iframe></div>

How do you compare two lists in Excel and return the differences? We take two fictional customer lists, one for January and one for February, and answer three questions: who is gone, who is new, and who changed plan. A quick exact-text compare reports 9 and 10 differences. After cleaning the IDs and removing repeated rows, the real answer is 4 customers gone, 5 new and 6 plan changes. The comparison runs in Python with pandas, and a second script checks every result. We also name the Excel formulas for the same questions (COUNTIF, XLOOKUP, conditional formatting). The Excel formulas are not run in this video. All data is fictional. Follow-up to "Web Scraping to Excel vs an API: Same Data, One Breaks Silently".

Watch the video on YouTube: [https://youtu.be/yM9LS8V_0kE](https://youtu.be/yM9LS8V_0kE). Spanish audio track available in the video's settings (gear icon, Audio track).

## In this video

- [0:00 The question](https://youtu.be/yM9LS8V_0kE?t=0)
- [0:28 The quick way](https://youtu.be/yM9LS8V_0kE?t=28)
- [0:47 Clean the key](https://youtu.be/yM9LS8V_0kE?t=47)
- [1:05 The code](https://youtu.be/yM9LS8V_0kE?t=65)
- [1:23 Who left, who is new](https://youtu.be/yM9LS8V_0kE?t=83)
- [1:38 Who changed](https://youtu.be/yM9LS8V_0kE?t=98)
- [2:02 In Excel](https://youtu.be/yM9LS8V_0kE?t=122)
- [2:23 Check](https://youtu.be/yM9LS8V_0kE?t=143)
- [2:39 Limits](https://youtu.be/yM9LS8V_0kE?t=159)
- [2:58 Next video](https://youtu.be/yM9LS8V_0kE?t=178)

## The question

You have two lists of customers, last month and this month. Who left? Who is new? Who changed? Today we answer all three with a short script, and we check every number. All the data is fictional.

This is the February list, from a billing system. The January list has the same four columns. Look at row 8: the ID is in lower case. And row 12 has a space before it. Keep that in mind.

*On screen: billing_february.xlsx · February, see it at [0:13](https://youtu.be/yM9LS8V_0kE?t=13).*

## The quick way

The quick way is to compare the IDs exactly as they are. January has 40 rows, February has 44. The quick compare finds 9 IDs only in January, and 10 only in February. That looks like a lot of change. It is not.

```console
$ python lists.py 1
January rows: 40
February rows: 44
IDs only in January: 9
IDs only in February: 10
```

## Clean the key

Why? A computer sees a space or a capital letter as a different text. So we clean the key first. Five IDs were messy. Then we look for repeats. Three IDs appear twice in February. Without them, February has 41 rows.

```console
$ python lists.py 2
IDs with extra spaces or lower case: 5
Repeated IDs in February: 3
February rows after cleaning: 41
```

## The code

Here is the key part. Two lines build the clean key. Then one merge puts both lists side by side, using that key. An indicator column says where each row came from: only January, only February, or both. Three filters give us the three groups.

`lists.py`, lines 17 to 31:

```python
else:
    raw = feb["Customer ID"].copy()
    jan["key"] = jan["Customer ID"].str.strip().str.upper()
    feb["key"] = feb["Customer ID"].str.strip().str.upper()
    if step == "2":                                # clean the key, then look for repeated keys
        print("IDs with extra spaces or lower case:", int((raw != feb["key"]).sum()))
        print("Repeated IDs in February:", int(feb["key"].duplicated().sum()))
        feb = feb.drop_duplicates("key")
        print("February rows after cleaning:", len(feb))
    else:
        feb = feb.drop_duplicates("key")
        both = jan.merge(feb, on="key", how="outer", suffixes=(" Jan", " Feb"), indicator=True)
        gone = both[both["_merge"] == "left_only"]
        new = both[both["_merge"] == "right_only"]
        kept = both[both["_merge"] == "both"]
```

## Who left, who is new

Now the real answer. Four customers are only in January: they are gone. Five are only in February: they are new. And 36 are in both lists. So the real difference is nine, not nineteen.

```console
$ python lists.py 3
Only in January (gone): 4 -> C-1004, C-1012, C-1020, C-1028
Only in February (new): 5 -> C-1041, C-1042, C-1043, C-1044, C-1045
In both lists: 36
```

## Who changed

Last question: same customer, different value. We compare the plan of the customers who are in both lists. Six changed plan, and the table shows the old plan and the new one. The script also saves a report with three sheets.

```console
$ python lists.py 4
Same ID, different plan: 6
   key Plan Jan Plan Feb
C-1006      Pro    Basic
C-1010    Basic      Pro
C-1015    Basic Standard
C-1023    Basic      Pro
C-1031      Pro    Basic
C-1037      Pro Standard
Saved report.xlsx with 3 sheets: Gone, New, Changed
```

Here is the changed sheet of that report, ready to send to a colleague. The new plan is highlighted.

*On screen: report.xlsx · Changed, see it at [1:55](https://youtu.be/yM9LS8V_0kE?t=115).*

## In Excel

Do you prefer formulas? The same questions work in Excel. COUNTIF on the other list shows who is missing. XLOOKUP brings back the other plan, so you can compare it. And conditional formatting can color the rows. We do not run these formulas in this video. Clean the IDs first with TRIM.

**The same questions in Excel**

- Who is missing: COUNTIF of each ID in the other list
- Who changed: XLOOKUP the other plan, then compare
- Colors: conditional formatting with the same COUNTIF
- Clean the IDs first: TRIM removes extra spaces

## Check

Do not trust one script. A second script reads the files again, without pandas. It checks the gone, new and changed customers against the answer key we saved when we built the data, and against the report. All three match.

```console
$ python verify.py
gone     OK
new      OK
changed  OK
All checks passed
```

## Limits

Limits. The data is fictional and small. We need one clean key, the customer ID: if two customers share an ID, or an ID is typed wrong, no script can know. We did not run the Excel formulas here. And always check a few rows by eye before you act on a list.

**What this does not cover**

- Fictional data, 40 customers
- One clean key needed: the customer ID
- Excel formulas named, not run here
- Always check a few rows by eye

## Next video

If you have not seen it yet, the video about scraping a web page or using an API is on screen now. Thanks for watching.

## Download the files

The scripts and small data files used in this video (the data is fictional). Folder: [`files/compare-two-lists/`](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/).

- [billing_february.xlsx](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/billing_february.xlsx)
- [build_case.py](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/build_case.py)
- [crm_january.xlsx](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/crm_january.xlsx)
- [expected.json](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/expected.json)
- [lists.py](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/lists.py)
- [report.xlsx](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/report.xlsx)
- [verify.py](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/verify.py)
- [outputs/step1.txt](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/outputs/step1.txt)
- [outputs/step2.txt](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/outputs/step2.txt)
- [outputs/step3.txt](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/outputs/step3.txt)
- [outputs/step4.txt](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/outputs/step4.txt)
- [outputs/sugerencias_youtube.txt](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/outputs/sugerencias_youtube.txt)
- [outputs/verify.txt](https://ikablocontact.github.io/automate-the-office/files/compare-two-lists/outputs/verify.txt)

## More

- Video: [Excel Compare Two Lists and Return Differences: Missing, New and Changed](https://youtu.be/yM9LS8V_0kE)
- Channel: [Automate the Office](https://www.youtube.com/@AutomateTheOffice)
- All tutorials: [https://ikablocontact.github.io/automate-the-office/](https://ikablocontact.github.io/automate-the-office/)

*The data in these tutorials is fictional. Every number quoted comes from code that was actually run.*
