"""First attempt: written after looking at ONE invoice. Reads page 1 with pdfplumber and uses one regex per field."""
import csv
import re
from pathlib import Path

import pdfplumber

rows = []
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

with open("results_v1.csv", "w", newline="", encoding="utf-8") as fh:
    w = csv.DictWriter(fh, fieldnames=["file", "vendor", "invoice_no", "date", "total"])
    w.writeheader()
    w.writerows(rows)
print(f"Read {len(rows)} PDFs -> results_v1.csv")
