# Excel Split Column Into Multiple Columns: 2 Mistakes That Break 17 of 40 Rows

<div class="video"><iframe src="https://www.youtube-nocookie.com/embed/WHaBGlVw4Qk" title="Excel Split Column Into Multiple Columns: 2 Mistakes That Break 17 of 40 Rows" loading="lazy" allow="accelerometer; encrypted-media; picture-in-picture" allowfullscreen></iframe></div>

How do you split one column into multiple columns in Excel without breaking your data? We take a fictional lead list with the whole address in one cell and split it into street, city and ZIP. The quick split, with a comma and the General format, gets 17 of 40 rows wrong: 7 rows have an extra comma and 10 ZIP codes lose their leading zero. The fix is to split from the right and keep the ZIP as text. It runs in Python with pandas, and a second script checks every row. We also name the Excel options (Text to Columns step 3, TEXTAFTER, TEXTSPLIT). The Text to Columns wizard is simulated in Python and the Excel formulas are not run in this video. All data is fictional. Follow-up to "Excel Compare Two Lists and Return Differences: Missing, New and Changed".

Watch the video on YouTube: [https://youtu.be/WHaBGlVw4Qk](https://youtu.be/WHaBGlVw4Qk). Spanish audio track available in the video's settings (gear icon, Audio track).

## In this video

- [0:00 The problem](https://youtu.be/WHaBGlVw4Qk?t=0)
- [0:33 The quick way](https://youtu.be/WHaBGlVw4Qk?t=33)
- [0:56 The fix](https://youtu.be/WHaBGlVw4Qk?t=56)
- [1:44 In Excel](https://youtu.be/WHaBGlVw4Qk?t=104)
- [2:07 Check](https://youtu.be/WHaBGlVw4Qk?t=127)
- [2:26 Limits](https://youtu.be/WHaBGlVw4Qk?t=146)
- [2:48 Next video](https://youtu.be/WHaBGlVw4Qk?t=168)

## The problem

You have a lead list with the whole address in one cell. You split it into street, city and ZIP code, and it looks fine. It is not fine. Today we find what goes wrong, fix it, and check every row. All the data is fictional.

This is the export: 40 leads, and the address is all in column C. Look at row 5: there is a unit number, so that address has one comma too many. And row 7 has a ZIP code that starts with a zero. Keep both in mind.

*On screen: leads_export.xlsx · Leads, see it at [0:16](https://youtu.be/WHaBGlVw4Qk?t=16).*

## The quick way

The quick way is Text to Columns, with a comma as the separator. We simulate that in Python, so we can count. Seven rows split into four parts, not three: the city lands in the ZIP column. And ten ZIP codes lost their leading zero, because the General format turns them into numbers. In total, 17 rows out of 40 are wrong.

```console
$ python split.py quick
Rows: 40
Rows split into 4 parts, not 3: 7
ZIPs that lost a leading zero: 10
Rows with a wrong city or ZIP: 17
           Street      City    ZIP
0  32 Lake Street     Tampa  33601
3    76 Mill Lane    Unit 5  Boise
5  85 Lake Street  Hartford   6103
```

## The fix

Here is the fix. First, split from the right, with at most two splits. The last part is the ZIP, the one before is the city, and everything else is the street, comma included. Then we strip the spaces, and flag any ZIP that does not have five digits. The ZIP is never a number: it stays as text.

`split.py`, lines 21 to 32:

```python
else:                                              # fix: split from the right, keep the ZIP as text
    parts = leads["Address"].str.rsplit(",", n=2, expand=True)
    parts.columns = ["Street", "City", "ZIP"]
    parts = parts.apply(lambda col: col.str.strip())
    clean = pd.concat([leads[["Lead ID", "Company"]], parts], axis=1)
    bad = clean[~clean["ZIP"].str.fullmatch(r"\d{5}")]
    print("Rows:", len(clean))
    print("Rows with 3 parts:", int(parts.notna().all(axis=1).sum()))
    print("ZIPs with 5 digits:", len(clean) - len(bad))
    print("ZIPs that keep a leading zero:", int(clean["ZIP"].str.startswith("0").sum()))
    print("Streets that keep their comma:", int(clean["Street"].str.contains(",").sum()))
    print("Rows flagged for review:", len(bad))
```

We run it. All 40 rows have three parts. All 40 ZIP codes have five digits, and 11 keep their leading zero. The seven streets with a unit number keep their comma. No row needs review, and the clean file is saved.

```console
$ python split.py fix
Rows: 40
Rows with 3 parts: 40
ZIPs with 5 digits: 40
ZIPs that keep a leading zero: 11
Streets that keep their comma: 7
Rows flagged for review: 0
Saved leads_clean.xlsx
```

Here is the clean file. Street, city and ZIP, each in its own column. Row 5 keeps its unit number, and row 7 keeps its zero.

*On screen: leads_clean.xlsx · Clean, see it at [1:34](https://youtu.be/WHaBGlVw4Qk?t=94).*

## In Excel

Prefer Excel? In the Text to Columns wizard, step three lets you set the ZIP column to Text. Do it before you finish. In Microsoft 365, TEXTAFTER with minus one takes the last part, and TEXTSPLIT splits by a separator. We do not run these here. The idea that matters is the same: start from the right.

**The same fix in Excel**

- Wizard, step 3: set the ZIP column to Text
- Extra commas: work from the right, not the left
- Microsoft 365: TEXTAFTER with -1 takes the last part
- Named here, not run in this video

## Check

Do not trust one script. A second script reads the original file again, without pandas, and parses every address with a regular expression. It compares the result with the answer key from the day we built the data, and with the clean file. All the checks pass.

```console
$ python verify.py
rows                     OK
against the answer key   OK
against the clean file   OK
ZIPs stored as text      OK
All checks passed
```

## Limits

Limits. The data is fictional and small. We simulated Text to Columns in Python: we did not run the wizard in Excel. The fix assumes the address always ends with city and a five-digit ZIP, as in the United States. A row that breaks that rule is flagged, not guessed. And always check a few rows by eye.

**What this does not cover**

- Fictional data, 40 rows
- Text to Columns simulated, not run in Excel
- Assumes the US format: city, then a 5-digit ZIP
- Always check a few rows by eye

## Next video

If you have not seen it yet, the video about comparing two lists and returning the differences is on screen now. Thanks for watching.

## Download the files

The scripts and small data files used in this video (the data is fictional). Folder: [`files/split-address-column/`](https://ikablocontact.github.io/automate-the-office/files/split-address-column/).

- [build_case.py](https://ikablocontact.github.io/automate-the-office/files/split-address-column/build_case.py)
- [expected.json](https://ikablocontact.github.io/automate-the-office/files/split-address-column/expected.json)
- [leads_clean.xlsx](https://ikablocontact.github.io/automate-the-office/files/split-address-column/leads_clean.xlsx)
- [leads_export.xlsx](https://ikablocontact.github.io/automate-the-office/files/split-address-column/leads_export.xlsx)
- [split.py](https://ikablocontact.github.io/automate-the-office/files/split-address-column/split.py)
- [verify.py](https://ikablocontact.github.io/automate-the-office/files/split-address-column/verify.py)
- [outputs/fix.txt](https://ikablocontact.github.io/automate-the-office/files/split-address-column/outputs/fix.txt)
- [outputs/quick.txt](https://ikablocontact.github.io/automate-the-office/files/split-address-column/outputs/quick.txt)
- [outputs/sugerencias_youtube.txt](https://ikablocontact.github.io/automate-the-office/files/split-address-column/outputs/sugerencias_youtube.txt)
- [outputs/verify.txt](https://ikablocontact.github.io/automate-the-office/files/split-address-column/outputs/verify.txt)

## More

- Video: [Excel Split Column Into Multiple Columns: 2 Mistakes That Break 17 of 40 Rows](https://youtu.be/WHaBGlVw4Qk)
- Channel: [Automate the Office](https://www.youtube.com/@AutomateTheOffice)
- All tutorials: [https://ikablocontact.github.io/automate-the-office/](https://ikablocontact.github.io/automate-the-office/)

*The data in these tutorials is fictional. Every number quoted comes from code that was actually run.*
