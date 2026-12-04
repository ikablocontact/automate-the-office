# Extract Data From 200 Invoice PDFs Into Excel With Python

<div class="video"><iframe src="https://www.youtube-nocookie.com/embed/mg5NU3fHcL8" title="Extract Data From 200 Invoice PDFs Into Excel With Python" loading="lazy" allow="accelerometer; encrypted-media; picture-in-picture" allowfullscreen></iframe></div>

How do you get data out of invoice PDFs and into Excel with Python? We generate 200 fictional invoices from 9 made-up suppliers, with 8 different layouts, and read them with pdfplumber. A first script that works on one invoice gets only 36 of the 200 fully right, and it reads some European totals wrongly with no error. A second script gets 191 of the 200 right, sends the 9 it cannot read to review (6 scans and 3 unclear dates) and writes an Excel file. We then check the result against the data the PDFs were made from. Scanned PDFs need OCR, which this video does not cover.

Watch the video on YouTube: [https://youtu.be/mg5NU3fHcL8](https://youtu.be/mg5NU3fHcL8). Spanish audio track available in the video's settings (gear icon, Audio track).

## In this video

- [0:00 The problem](https://youtu.be/mg5NU3fHcL8?t=0)
- [0:18 The 200 PDFs](https://youtu.be/mg5NU3fHcL8?t=18)
- [0:55 Reading a PDF](https://youtu.be/mg5NU3fHcL8?t=55)
- [1:19 First attempt](https://youtu.be/mg5NU3fHcL8?t=79)
- [2:18 The second script](https://youtu.be/mg5NU3fHcL8?t=138)
- [2:57 Checking the result](https://youtu.be/mg5NU3fHcL8?t=177)
- [3:33 The Excel file](https://youtu.be/mg5NU3fHcL8?t=213)
- [3:49 A check from outside](https://youtu.be/mg5NU3fHcL8?t=229)
- [4:13 Limits](https://youtu.be/mg5NU3fHcL8?t=253)
- [4:41 Next video](https://youtu.be/mg5NU3fHcL8?t=281)

## The problem

You have 200 invoices as PDF files. You need the invoice number, the date and the total in one Excel sheet. Typing them by hand is slow. In this video we build a Python script that reads them, and then we count how many it reads correctly.

## The 200 PDFs

Here are four of the 200 invoices. They come from 9 made-up suppliers, with 8 different layouts. The invoice number moves around. Dates are written in different ways. One supplier writes money the European way. And 6 of the files are scans: only a picture of paper, with no text inside.

*On screen: invoices/ · 4 of the 8 layouts · fictional, made with reportlab, see it at [0:18](https://youtu.be/mg5NU3fHcL8?t=18).*

A script made all of them with the free reportlab library. The data is fictional. It also saved a truth table: the right answer for every invoice. Our extraction scripts never see it. We use it only to mark their work.

```console
$ python make_invoices.py
PDF files written:      200
Suppliers:              9
Different layouts:      8
Multi-page invoices:    13
Scanned (image only):   6
Total size:             0.7 MB
Truth table:            truth.csv
```

## Reading a PDF

First, how does Python see a PDF? We use the free pdfplumber library, and print the text of one invoice. It comes out line by line. But look at the third line. The labels, invoice number and date, are on one line. The values are on the next line. A pattern that looks for the words invoice number, and takes what follows, will fail here.

```console
$ python show_text.py
Kestrel Logistics
12 Example Street, Nowhere (fictional)
INVOICE # DATE CUSTOMER
KL-7446 10 Feb 2026 Pinecrest Law Office
Description Qty Unit price Amount
Hand soap refill 1 $6.50 $6.50
Backup storage, 1 TB 1 $79.00 $79.00
Cleaning service, 2 hours 5 $48.00 $240.00
...
```

## First attempt

Our first script is simple. We wrote it after looking at one invoice. It reads page one, and uses one pattern for each field. The invoice number comes after the label Invoice No. The date must be a year, a month and a day with dashes. The total comes after the word Total.

`extract_v1.py`, lines 9 to 21:

```python
for pdf_path in sorted(Path("invoices").glob("*.pdf")):
    with pdfplumber.open(pdf_path) as pdf:
        text = pdf.pages[0].extract_text() or ""
    inv = re.search(r"Invoice No: (\S+)", text)
    date = re.search(r"Date: (\d{4}-\d{2}-\d{2})", text)
    total = re.search(r"Total\D*([\d,]+\.\d{2})", text)
    rows.append({
        "file": pdf_path.name,
        "vendor": text.split("\n")[0] if text else "",
        "invoice_no": inv.group(1) if inv else "",
        "date": date.group(1) if date else "",
        "total": total.group(1).replace(",", "") if total else "",
    })
```

We run it on all 200 files, and mark it against the truth table. Only 36 of the 200 invoices come out fully right. Most fields are empty. That is annoying, but at least it is easy to see.

```console
$ python extract_v1.py && python check_results.py results_v1.csv
Read 200 PDFs -> results_v1.csv
Checked against truth.csv: 200 invoices
Field         Right  Empty  Wrong
invoice_no       51    149      0
date             36    164      0
total            66    121     13
vendor          173      6     21
All four fields right: 36 of 200
```

Why did it fail? It works for Brightwell, the supplier we looked at. For the others, almost nothing works. And now the dangerous part. 13 totals are not empty, and they are wrong. This European invoice says two thousand three hundred and twenty-nine euros, written with a dot for thousands and a comma for cents. Our pattern reads 2.32. No error, no warning.

```console
$ python why_v1_failed.py
Supplier                 Invoices All right
Brightwell Supplies            37        36
Tidewater IT Services          18         0
Harbor Office Goods            26         0
Oakridge Packaging             12         0
Kestrel Logistics              30         0
Lumen Cleaning Co              24         0
Quarry Hill Catering           22         0
Alder & Pine Print             28         0
Fernhill Garden Centre          3         0

Total read, but wrong: 13
  inv_021.pdf  PDF: Total €2.329,49 script read: 2.32
  inv_037.pdf  PDF: Total €3.336,70 script read: 3.33
  inv_039.pdf  PDF: Total €1.142,48 script read: 1.14
```

## The second script

The second script changes four things. It reads every page. It has more patterns for each label, even for stacked labels. It reads European and American numbers. And it takes the supplier name from our own supplier list. Here are the patterns, and the function that reads amounts.

`extract_v2.py`, lines 17 to 32:

```python
LABEL = r"(?:Invoice(?:\s+(?:No\.?|number|#))?|Inv\.\s*No\.|Reference)"
NUMBER = re.compile(LABEL + r"\s*:?\s*([A-Z]{2,4}-\d+)")
STACKED = re.compile(r"INVOICE #.*\n([A-Z]{2,4}-\d+)")      # labels on one line, values on the next
TOTAL_LABEL = r"(?:Grand total|Total due|Amount due|Net total|Total(?: \(USD\))?)"
AMOUNT = r"(?:USD\s*|[$€]\s?)?(\d[\d.,\s]*\d)"
TOTAL = re.compile(rf"^{TOTAL_LABEL}\s*:?\s*{AMOUNT}\s*$", re.I | re.M)


def parse_amount(s):
    s = re.sub(r"\s", "", s)
    if "," in s and "." in s:
        dec = "," if s.rfind(",") > s.rfind(".") else "."
        s = s.replace("." if dec == "," else ",", "").replace(dec, ".")
    elif "," in s:
        s = s.replace(",", ".") if re.search(r",\d{2}$", s) else s.replace(",", "")
    return f"{Decimal(s):.2f}"
```

Dates are the hardest part. A date with slashes can be read two ways: day first, or month first. The script does not guess. For each supplier, it looks for a date with a day number above twelve. That shows the order. If a supplier never has one, the file goes to review.

`extract_v2.py`, lines 74 to 91:

```python
# Slash dates: 03/04/2026 can be 3 April or March 4. Learn each supplier's order from its unambiguous dates.
order = {}
for vendor, dates in slash.items():
    if any(a > 12 for a, b, y in dates):
        order[vendor] = "dmy"
    elif any(b > 12 for a, b, y in dates):
        order[vendor] = "mdy"

for row in rows:
    pending = row.pop("_pending", None)
    if pending:
        a, b, y = pending
        kind = order.get(row["vendor"])
        if kind:
            d, mth = (a, b) if kind == "dmy" else (b, a)
            row["date"] = date(y, mth, d).isoformat()
        else:
            row["note"] = "date order unclear"
```

## Checking the result

Now we run the second script, and mark it again. 191 of the 200 invoices are fully right. The other 9 are not guessed. 6 have no text at all: they are the scans. 3 have a date we cannot read with certainty. And look at the last line. The number of wrong values marked OK is 0.

```console
$ python extract_v2.py && python check_results.py results_v2.csv
Read 200 PDFs -> results_v2.csv
Checked against truth.csv: 200 invoices
Field         Right  Empty  Wrong
invoice_no      194      6      0
date            191      9      0
total           194      6      0
vendor          194      6      0
All four fields right: 191 of 200
Status OK: 191   REVIEW: 3   NO TEXT: 6
Wrong values marked OK: 0
```

Side by side. The first script was right 36 times, and wrong with no warning 13 times. The second script is right 191 times, and it sends the other 9 to a person.

| | Result | Note |
|---|---|---|
| First script | **36 of 200** | 13 wrong totals, no warning |
| Second script | **191 of 200** | 9 sent to a person, 0 wrong marked OK |

## The Excel file

Then the script writes the results to an Excel file with openpyxl. The files that need a person go to the top, in yellow and red. Everything else is green, and the dates and totals are real dates and numbers, not text.

*On screen: invoices.xlsx · Invoices, see it at [3:33](https://youtu.be/mg5NU3fHcL8?t=213).*

## A check from outside

One last check, and this one does not use the extraction script. We open the finished Excel file and compare it with the truth table. There are 191 OK rows. Their totals add up to 259,758.56 in Excel, and to exactly the same amount in the truth table. No row is different.

```console
$ python verify.py
Rows in invoices.xlsx:      200
Rows with status OK:        191
Sum of OK totals, Excel:      259,758.56
Sum of OK totals, truth:      259,758.56
OK rows that differ:        0
Not OK (a person looks):    9
  inv_048.pdf  REVIEW   date order unclear
  inv_088.pdf  REVIEW   date order unclear
  inv_198.pdf  REVIEW   date order unclear
  inv_030.pdf  NO TEXT  no text layer: probably a scan
  inv_076.pdf  NO TEXT  no text layer: probably a scan
  inv_078.pdf  NO TEXT  no text layer: probably a scan
  inv_106.pdf  NO TEXT  no text layer: probably a scan
  inv_148.pdf  NO TEXT  no text layer: probably a scan
  inv_171.pdf  NO TEXT  no text layer: probably a scan
```

## Limits

Now the limits. First, these PDFs come from one script, so they are cleaner than real invoices. Your own files will do worse, so check a sample by hand. Second, scanned PDFs need OCR, which turns a picture of text into text. We do not cover OCR in this video. Third, our patterns fit these 9 suppliers. Yours will need their own. The script runs on your own computer, so your files do not leave it.

**What this does not cover**

- Test PDFs are cleaner than real invoices: check a sample by hand
- Scanned PDFs need OCR: not covered here
- The patterns fit these 9 suppliers; yours need their own
- Unclear dates go to review, they are never guessed

## Next video

Next time, what is an API? A spreadsheet that updates itself.

## Download the files

The scripts and small data files used in this video (the data is fictional). Folder: [`files/invoice-pdfs/`](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/).

- [build_excel.py](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/build_excel.py)
- [check_results.py](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/check_results.py)
- [extract_v1.py](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/extract_v1.py)
- [extract_v2.py](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/extract_v2.py)
- [invoices.xlsx](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/invoices.xlsx)
- [make_invoices.py](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/make_invoices.py)
- [results_v1.csv](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/results_v1.csv)
- [results_v2.csv](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/results_v2.csv)
- [show_text.py](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/show_text.py)
- [suppliers.csv](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/suppliers.csv)
- [truth.csv](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/truth.csv)
- [verify.py](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/verify.py)
- [why_v1_failed.py](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/why_v1_failed.py)
- [outputs/generacion.txt](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/outputs/generacion.txt)
- [outputs/por_que_v1.txt](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/outputs/por_que_v1.txt)
- [outputs/texto.txt](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/outputs/texto.txt)
- [outputs/v1.txt](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/outputs/v1.txt)
- [outputs/v2.txt](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/outputs/v2.txt)
- [outputs/verificacion.txt](https://ikablocontact.github.io/automate-the-office/files/invoice-pdfs/outputs/verificacion.txt)

## More

- Video: [Extract Data From 200 Invoice PDFs Into Excel With Python](https://youtu.be/mg5NU3fHcL8)
- Channel: [Automate the Office](https://www.youtube.com/@AutomateTheOffice)
- All tutorials: [https://ikablocontact.github.io/automate-the-office/](https://ikablocontact.github.io/automate-the-office/)

*The data in these tutorials is fictional. Every number quoted comes from code that was actually run.*
