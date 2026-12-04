"""Prints the start of the text layer pdfplumber sees on page 1 of one invoice (default: a Kestrel Logistics invoice)."""
import csv
import sys

import pdfplumber

name = sys.argv[1] if len(sys.argv) > 1 else next(
    r["file"] for r in csv.DictReader(open("truth.csv", encoding="utf-8"))
    if r["vendor"] == "Kestrel Logistics" and r["scanned"] == "0")
with pdfplumber.open("invoices/" + name) as pdf:
    lines = pdf.pages[0].extract_text().split("\n")
print("\n".join(lines[:8]))
print("...")
