"""Second version: all pages, several label patterns, number and date parsers, a supplier list, and a status per file."""
import csv
import re
from collections import defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path

import pdfplumber

SUPPLIERS = [r["supplier"] for r in csv.DictReader(open("suppliers.csv", encoding="utf-8"))]
MON = {m: i for i, m in enumerate("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(), 1)}
MONTH_NAMES = {n: i for i, n in enumerate(
    "January February March April May June July August September October November December".split(), 1)}
M3 = "(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)"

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


def find_date(text):
    """Returns (iso, None) or (None, (a, b, year)) for a slash date whose order is unknown."""
    m = re.search(r"\b(\d{4})-(\d{2})-(\d{2})\b", text) or re.search(r"\b(\d{4})\.(\d{2})\.(\d{2})\b", text)
    if m:
        return date(int(m[1]), int(m[2]), int(m[3])).isoformat(), None
    m = re.search(rf"\b(\d{{1,2}})[ -]{M3}[ -](\d{{4}})\b", text)
    if m:
        return date(int(m[3]), MON[m[2]], int(m[1])).isoformat(), None
    m = re.search(r"\b(" + "|".join(MONTH_NAMES) + r") (\d{1,2}), (\d{4})\b", text)
    if m:
        return date(int(m[3]), MONTH_NAMES[m[1]], int(m[2])).isoformat(), None
    m = re.search(r"\b(\d{2})/(\d{2})/(\d{4})\b", text)
    if m:
        return None, (int(m[1]), int(m[2]), int(m[3]))
    return None, None


rows, slash = [], defaultdict(list)
for pdf_path in sorted(Path("invoices").glob("*.pdf")):
    with pdfplumber.open(pdf_path) as pdf:
        text = "\n".join((p.extract_text() or "") for p in pdf.pages)
    row = {"file": pdf_path.name, "vendor": "", "invoice_no": "", "date": "", "total": "", "status": "", "note": ""}
    if len(text.strip()) < 20:
        row.update(status="NO TEXT", note="no text layer: probably a scan")
        rows.append(row)
        continue
    found = [s for s in SUPPLIERS if s in text]
    row["vendor"] = found[0] if len(found) == 1 else ""
    m = NUMBER.search(text) or STACKED.search(text)
    row["invoice_no"] = m.group(1) if m else ""
    iso, pending = find_date(text)
    row["date"] = iso or ""
    row["_pending"] = pending
    if pending:
        slash[row["vendor"]].append(pending)
    amounts = TOTAL.findall(text)
    row["total"] = parse_amount(amounts[-1]) if amounts else ""
    rows.append(row)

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
    if not row["status"]:
        missing = [f for f in ("vendor", "invoice_no", "date", "total") if not row[f]]
        if missing:
            row["status"] = "REVIEW"
            row["note"] = row["note"] or "missing: " + ", ".join(missing)
        else:
            row["status"] = "OK"

with open("results_v2.csv", "w", newline="", encoding="utf-8") as fh:
    w = csv.DictWriter(fh, fieldnames=["file", "vendor", "invoice_no", "date", "total", "status", "note"])
    w.writeheader()
    w.writerows(rows)
print(f"Read {len(rows)} PDFs -> results_v2.csv")
