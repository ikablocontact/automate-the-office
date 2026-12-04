"""Generates 200 fictional invoice PDFs (8 made-up suppliers, 8 different layouts) and the truth table.

Everything here is invented: suppliers, customers, items and amounts. The truth table (truth.csv) is what
the extraction scripts are checked against. Six invoices are turned into image-only "scans".
"""
import csv
import io
import random
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import pypdfium2 as pdfium
from PIL import Image, ImageFilter
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

OUT = Path("invoices")
OUT.mkdir(exist_ok=True)
for old in OUT.glob("*.pdf"):
    old.unlink()
random.seed(2026)

W, H = A4
CENTS = Decimal("0.01")

CUSTOMERS = ["Northfield Dental Clinic", "Meadow Lane Bakery", "Redwood Accounting", "Blue Heron Studio",
             "Summit Physio", "Copperfield Garage", "Greenleaf Veterinary", "Pinecrest Law Office"]
ITEMS = [("Printer paper A4, 5 reams", 18.5), ("Toner cartridge", 64.0), ("Courier delivery", 12.75),
         ("Cleaning service, 2 hours", 48.0), ("Cardboard boxes, pack of 25", 21.4), ("Network cable 10 m", 9.9),
         ("Catering, lunch for 6", 96.0), ("Monthly IT support", 220.0), ("Binder folders, box of 12", 14.3),
         ("Packing tape, 6 rolls", 11.2), ("Whiteboard markers", 7.8), ("Backup storage, 1 TB", 79.0),
         ("Pallet transport", 135.0), ("Business cards, 500", 39.0), ("Hand soap refill", 6.5),
         ("Coffee beans, 1 kg", 17.9), ("Label printer rolls", 23.6), ("Domain renewal", 15.0)]

# layout, money style, date style, tax rate, number prefix, number of invoices
SUPPLIERS = [
    ("Brightwell Supplies", "L1", "us", "iso", Decimal("0.08"), "BW-", 37),
    ("Kestrel Logistics", "L2", "us", "dmy_text", Decimal("0.10"), "KL-", 30),
    ("Alder & Pine Print", "L3", "eu", "dmy_slash", Decimal("0.21"), "AP-", 28),
    ("Harbor Office Goods", "L4", "us", "mdy_slash", Decimal("0.07"), "HOG-", 26),
    ("Lumen Cleaning Co", "L5", "us", "mdy_text", Decimal("0.05"), "LC-", 24),
    ("Quarry Hill Catering", "L6", "space", "dmy_dash", Decimal("0.00"), "QH-", 22),
    ("Tidewater IT Services", "L7", "us", "iso", Decimal("0.09"), "TW-", 18),
    ("Oakridge Packaging", "L8", "us", "ymd_dot", Decimal("0.00"), "OP-", 12),
    # a small supplier: only 3 invoices, and every day number is 12 or less, so 03/04/2026 cannot be read with certainty
    ("Fernhill Garden Centre", "L1", "us", "dmy_slash", Decimal("0.08"), "FG-", 3),
]
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
MONTHS_FULL = ["January", "February", "March", "April", "May", "June", "July", "August", "September",
               "October", "November", "December"]


def money(v, style):
    s = f"{v:,.2f}"
    if style == "eu":
        return "€" + s.replace(",", "X").replace(".", ",").replace("X", ".")
    if style == "space":
        return "$ " + s.replace(",", " ")
    return "$" + s


def fmt_date(d, style):
    if style == "iso":
        return d.isoformat()
    if style == "dmy_text":
        return f"{d.day} {MONTHS[d.month - 1]} {d.year}"
    if style == "dmy_slash":
        return f"{d.day:02d}/{d.month:02d}/{d.year}"
    if style == "mdy_slash":
        return f"{d.month:02d}/{d.day:02d}/{d.year}"
    if style == "mdy_text":
        return f"{MONTHS_FULL[d.month - 1]} {d.day}, {d.year}"
    if style == "dmy_dash":
        return f"{d.day:02d}-{MONTHS[d.month - 1]}-{d.year}"
    if style == "ymd_dot":
        return f"{d.year}.{d.month:02d}.{d.day:02d}"


def build_invoices():
    invs = []
    for name, layout, mstyle, dstyle, rate, prefix, n in SUPPLIERS:
        base = random.randint(1000, 8000)
        for k in range(n):
            d = date(2026, 1, 1) + timedelta(days=random.randint(0, 270))
            if prefix == "FG-":
                d = date(2026, random.randint(1, 9), random.randint(1, 12))
            count = random.randint(22, 40) if layout == "L5" else random.randint(2, 9)
            lines = []
            for desc, price in random.sample(ITEMS, min(count, len(ITEMS))) if count <= len(ITEMS) else \
                    [random.choice(ITEMS) for _ in range(count)]:
                qty = random.randint(1, 6)
                unit = Decimal(str(price)).quantize(CENTS)
                lines.append((desc, qty, unit, (unit * qty).quantize(CENTS)))
            sub = sum((x[3] for x in lines), Decimal("0"))
            tax = (sub * rate).quantize(CENTS, ROUND_HALF_UP)
            invs.append(dict(vendor=name, layout=layout, mstyle=mstyle, dstyle=dstyle, rate=rate,
                             number=f"{prefix}{base + k * 4 + random.randint(0, 3)}", date=d, lines=lines,
                             subtotal=sub, tax=tax, total=sub + tax, customer=random.choice(CUSTOMERS),
                             po=str(random.randint(50000, 59999))))
    random.shuffle(invs)
    for i, inv in enumerate(invs, 1):
        inv["file"] = f"inv_{i:03d}.pdf"
    return invs


# ------------------------------------------------------------------ drawing

def text(c, x, y, s, size=10, font="Helvetica", right=False):
    c.setFont(font, size)
    (c.drawRightString if right else c.drawString)(x, y, s)


def header(c, inv, page, pages_note):
    L, ms, ds = inv["layout"], inv["mstyle"], inv["dstyle"]
    d = fmt_date(inv["date"], ds)
    f, fb = ("Times-Roman", "Times-Bold") if L == "L3" else (("Courier", "Courier-Bold") if L == "L8" else ("Helvetica", "Helvetica-Bold"))
    top = H - 60
    if page > 1:
        text(c, 50, top, f"Invoice {inv['number']} (continued)", 11, fb)
        return top - 40, f, fb
    if L == "L6":
        text(c, 50, top, "INVOICE", 26, fb)           # vendor name only in the footer
        text(c, 50, top - 30, f"Inv. No. {inv['number']}", 11, f)
        text(c, 50, top - 46, f"Date of issue {d}", 11, f)
        text(c, 50, top - 62, "Bill to: " + inv["customer"], 11, f)
        return top - 100, f, fb
    text(c, 50, top, inv["vendor"], 20, fb)
    text(c, 50, top - 16, "12 Example Street, Nowhere (fictional)", 9, f)
    if L == "L1":
        text(c, W - 50, top, f"Invoice No: {inv['number']}", 11, f, right=True)
        text(c, W - 50, top - 16, f"Date: {d}", 11, f, right=True)
    elif L == "L2":
        for x, lab in ((50, "INVOICE #"), (230, "DATE"), (380, "CUSTOMER")):
            text(c, x, top - 60, lab, 8, fb)
        text(c, 50, top - 74, inv["number"], 12, f)
        text(c, 230, top - 74, d, 12, f)
        text(c, 380, top - 74, inv["customer"], 12, f)
    elif L == "L3":
        text(c, W - 50, top, f"Invoice number: {inv['number']}", 11, f, right=True)
        text(c, W - 50, top - 16, f"Issue date: {d}", 11, f, right=True)
    elif L == "L4":
        text(c, W - 50, top, f"Invoice: {inv['number']}", 11, f, right=True)
        text(c, W - 50, top - 16, f"Date: {d}", 11, f, right=True)
    elif L == "L5":
        text(c, 50, top - 60, f"Invoice No. {inv['number']}", 11, fb)
        text(c, 50, top - 76, f"Invoice date: {d}", 11, f)
    elif L == "L7":
        text(c, 50, top - 60, "Reference", 10, fb)
        text(c, 160, top - 60, inv["number"], 10, f)
        text(c, 50, top - 74, "Invoice date", 10, fb)
        text(c, 160, top - 74, d, 10, f)
    elif L == "L8":
        text(c, W - 50, top, f"PO No: {inv['po']}", 10, f, right=True)
        text(c, W - 50, top - 14, f"Invoice No: {inv['number']}", 10, f, right=True)
        text(c, W - 50, top - 28, f"Date: {d}", 10, f, right=True)
    if L not in ("L2",):
        text(c, 50, top - 100 if L in ("L5", "L7") else top - 56, "Bill to: " + inv["customer"], 10, f)
    return top - 130, f, fb


def draw_invoice(inv, path):
    c = canvas.Canvas(str(path), pagesize=A4)
    L, ms = inv["layout"], inv["mstyle"]
    page = 1
    y, f, fb = header(c, inv, page, "")
    text(c, 50, y, "Description", 9, fb)
    text(c, 340, y, "Qty", 9, fb)
    text(c, 420, y, "Unit price", 9, fb, right=True)
    text(c, W - 50, y, "Amount", 9, fb, right=True)
    y -= 16
    for desc, qty, unit, amt in inv["lines"]:
        if y < 170:
            text(c, W / 2, 30, f"Page {page}", 8, f)
            c.showPage()
            page += 1
            y, f, fb = header(c, inv, page, "")
        text(c, 50, y, desc, 10, f)
        text(c, 340, y, str(qty), 10, f)
        text(c, 420, y, money(unit, ms), 10, f, right=True)
        text(c, W - 50, y, money(amt, ms), 10, f, right=True)
        y -= 16
    if y < 170:
        c.showPage()
        page += 1
        y, f, fb = header(c, inv, page, "")
    y -= 14
    c.line(300, y + 8, W - 50, y + 8)
    n = len(inv["lines"])
    if L == "L1":
        rows = [("Subtotal:", inv["subtotal"]), ("Tax (%d%%):" % (inv["rate"] * 100), inv["tax"]), ("Total:", inv["total"])]
    elif L == "L2":
        rows = [("Subtotal", inv["subtotal"]), ("Tax", inv["tax"]), ("TOTAL DUE", inv["total"])]
    elif L == "L3":
        rows = [("Subtotal", inv["subtotal"]), ("VAT 21%", inv["tax"]), ("Total", inv["total"])]
    elif L == "L4":
        rows = [("Total items: %d" % n, None), ("Subtotal", inv["subtotal"]), ("Sales tax", inv["tax"]), ("Amount Due:", inv["total"])]
    elif L == "L5":
        rows = [("Subtotal:", inv["subtotal"]), ("Tax:", inv["tax"]), ("Total:", inv["total"])]
    elif L == "L6":
        rows = [("Items: %d" % n, None), ("Grand total", inv["total"])]
    elif L == "L7":
        rows = [("Subtotal (USD)", inv["subtotal"]), ("Tax (USD)", inv["tax"]), ("Total (USD)", inv["total"])]
    else:
        rows = [("Net total", inv["total"])]
    for lab, val in rows:
        last = lab == rows[-1][0]
        text(c, 330, y, lab, 11 if last else 10, fb if last else f)
        if val is not None:
            if L == "L7":
                text(c, W - 50, y, "USD " + money(val, ms).lstrip("$"), 11 if last else 10, fb if last else f, right=True)
            else:
                text(c, W - 50, y, money(val, ms), 11 if last else 10, fb if last else f, right=True)
        y -= 18
    if L == "L6":
        text(c, W / 2, 50, "Quarry Hill Catering - thank you for your order", 9, f, right=False)
    text(c, W / 2 - 20, 30, f"Page {page}" if page > 1 or L == "L5" else "", 8, f)
    c.save()
    return page


def make_scan(path):
    pdf = pdfium.PdfDocument(str(path))
    imgs = []
    for i in range(len(pdf)):
        im = pdf[i].render(scale=1.4).to_pil().convert("L")
        im = im.rotate(random.uniform(-0.8, 0.8), expand=False, fillcolor=255).filter(ImageFilter.GaussianBlur(0.6))
        imgs.append(im)
    pdf.close()
    c = canvas.Canvas(str(path), pagesize=A4)
    for im in imgs:
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=55)
        buf.seek(0)
        c.drawImage(ImageReader(buf), 0, 0, W, H)
        c.showPage()
    c.save()


if __name__ == "__main__":
    invs = build_invoices()
    pages = {}
    for inv in invs:
        pages[inv["file"]] = draw_invoice(inv, OUT / inv["file"])
    scanned = set(random.sample([i["file"] for i in invs], 6))
    for fn in scanned:
        make_scan(OUT / fn)
    with open("truth.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["file", "vendor", "layout", "invoice_no", "date", "total", "pages", "scanned"])
        for inv in sorted(invs, key=lambda i: i["file"]):
            w.writerow([inv["file"], inv["vendor"], inv["layout"], inv["number"], inv["date"].isoformat(),
                        f"{inv['total']:.2f}", pages[inv["file"]], int(inv["file"] in scanned)])
    with open("suppliers.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["supplier"])
        for s in SUPPLIERS:
            w.writerow([s[0]])
    mb = sum(p.stat().st_size for p in OUT.glob("*.pdf")) / 1e6
    print(f"PDF files written:      {len(invs)}")
    print(f"Suppliers:              {len(SUPPLIERS)}")
    print(f"Different layouts:      {len({s[1] for s in SUPPLIERS})}")
    print(f"Multi-page invoices:    {sum(1 for v in pages.values() if v > 1)}")
    print(f"Scanned (image only):   {len(scanned)}")
    print(f"Total size:             {mb:.1f} MB")
    print("Truth table:            truth.csv")
