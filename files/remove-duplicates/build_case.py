"""Builds orders.xlsx: 10,000 fictional order rows with planted duplicates, plus truth.csv (the answer key).

Row types (the generator knows them; the sheet does not):
  original  9,200  real orders, one row each (400 of them are "repeat orders": same customer, product and date as the
                   previous order, but a different order ID -> NOT duplicates)
  exact       300  copies of an earlier row, cell for cell                     -> delete
  near        488  the same order typed differently (case, spaces, accents)    -> delete
  conflict     12  same order ID as an earlier row but a different amount      -> keep and REVIEW
All names, e-mails and orders are invented. The e-mail domain is example.com.
"""
import csv
import random
import unicodedata
from datetime import date, timedelta

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.properties import PageSetupProperties

random.seed(2026)
N_ORIG, N_EXACT, N_NEAR, N_CONFLICT, N_REPEAT = 9200, 300, 488, 12, 400
assert N_ORIG + N_EXACT + N_NEAR + N_CONFLICT == 10000

FIRST = ["José", "María", "Carlos", "Ana", "Luis", "Lucía", "Andrés", "Inés", "Raúl", "Elena", "Pedro", "Marta", "Jorge", "Sofía",
         "Daniel", "Laura", "Pablo", "Carmen", "Hugo", "Paula", "Diego", "Nuria", "Víctor", "Irene", "Álvaro", "Rosa", "Sergio",
         "Clara", "Iván", "Julia", "Mateo", "Noelia", "Óscar", "Alba", "Rubén", "Teresa", "Adrián", "Beatriz", "Emilio", "Lola"]
LAST = ["García", "López", "Martínez", "Sánchez", "Pérez", "Gómez", "Fernández", "Rodríguez", "Núñez", "Muñoz", "Álvarez", "Romero",
        "Torres", "Vázquez", "Ramírez", "Gutiérrez", "Navarro", "Domínguez", "Iglesias", "Ortega", "Castillo", "Mendoza", "Ruiz",
        "Herrera", "Medina", "Cortés", "Vidal", "Peña", "Soler", "Campos"]
PRODUCTS = [("USB-C Cable", 6.50), ("Wireless Mouse", 14.90), ("Laptop Stand", 29.00), ("Webcam HD", 39.90), ("Desk Lamp", 21.50),
            ("Mechanical Keyboard", 74.00), ("Monitor Arm", 52.00), ("Headset", 34.90), ("Notebook A5", 3.20), ("Gel Pens", 4.80),
            ("Desk Mat", 18.00), ("Cable Organizer", 7.40), ("Power Strip", 16.50), ("Phone Stand", 9.90), ("Label Printer", 59.00),
            ("Whiteboard", 45.00), ("Stapler", 5.60), ("Paper Tray", 11.30), ("Footrest", 33.00), ("Chair Cushion", 24.50)]


def strip_accents(s):
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


# ---- customers (some different customers share the same name on purpose)
customers = []
for i in range(2500):
    name = f"{random.choice(FIRST)} {random.choice(LAST)}"
    customers.append((name, f"{strip_accents(name).lower().replace(' ', '.')}{i}@example.com"))

# ---- 9,200 original orders, in order-ID (= time) order
start = date(2026, 1, 1)
orig = []
for i in range(N_ORIG):
    name, mail = random.choice(customers)
    prod, price = random.choice(PRODUCTS)
    units = random.randint(1, 6)
    d = start + timedelta(days=int(i * 273 / N_ORIG))
    orig.append({"id": f"A-{10001 + i}", "mail": mail, "name": name, "prod": prod, "date": d, "units": units,
                 "amount": round(units * price, 2), "price": price})

# repeat orders: same customer, product and date as the order just before, different ID and units
repeat_idx = set()
planted_repeat = [7, 14]
cands = random.sample(range(25, N_ORIG), N_REPEAT * 2)
for i in planted_repeat + cands:
    if len(repeat_idx) >= N_REPEAT:
        break
    if i - 1 in repeat_idx or i + 1 in repeat_idx or i in repeat_idx:
        continue
    repeat_idx.add(i)
for i in repeat_idx:
    p = orig[i - 1]
    o = orig[i]
    o["mail"], o["name"], o["prod"], o["date"], o["price"] = p["mail"], p["name"], p["prod"], p["date"], p["price"]
    o["units"] = max(1, (p["units"] % 6) + 1)
    o["amount"] = round(o["units"] * o["price"], 2)
assert len(repeat_idx) == N_REPEAT

# ---- choose which originals get a second row (planted ones sit near the top so the video can show them)
planted = {3: "exact", 5: "near", 10: "near", 12: "conflict", 17: "near", 19: "exact"}
rest = [i for i in range(N_ORIG) if i not in planted and i not in (7, 14)]
random.shuffle(rest)
need = {"exact": N_EXACT - 2, "near": N_NEAR - 3, "conflict": N_CONFLICT - 1}
assign = dict(planted)
pos = 0
for kind, n in need.items():
    for i in rest[pos:pos + n]:
        assign[i] = kind
    pos += n


def messy_text(s, allow_accents=False):
    """Return s typed differently: case, spaces, non-breaking space, accents. Always differs from s."""
    while True:
        t = s
        r = random.random()
        if r < 0.25:
            t = t.upper()
        elif r < 0.45:
            t = t.lower()
        elif r < 0.65:
            t = t + " "
        elif r < 0.75:
            t = t + " "
        elif r < 0.85:
            t = " " + t
        else:
            t = t.replace(" ", "  ", 1) if " " in t else t + " "
        if allow_accents and random.random() < 0.5:
            t = strip_accents(t)
        if t != s:
            return t


def near_copy(o):
    c = dict(o)
    fields = random.sample(["id", "mail", "name", "prod"], random.randint(1, 3))
    if "id" in fields:
        c["id"] = messy_text(o["id"])
    if "mail" in fields:
        c["mail"] = messy_text(o["mail"])
    if "prod" in fields:
        c["prod"] = messy_text(o["prod"])
    if "name" in fields or not (set(fields) & {"id", "mail", "prod"}):
        c["name"] = messy_text(o["name"], allow_accents=True)
    if strip_accents(o["name"]) != o["name"] and c["name"] == o["name"]:
        c["name"] = strip_accents(o["name"])
    return c


def conflict_copy(o):
    c = dict(o)
    c["units"] = o["units"] + 1
    c["amount"] = round(c["units"] * o["price"], 2)
    return c


# ---- build the sequence with positions (a copy always comes AFTER its original)
seq = []   # (position, row dict, label, true id)
for i, o in enumerate(orig):
    seq.append((float(i), o, "repeat_order" if i in repeat_idx else "original", o["id"]))
for i, kind in assign.items():
    o = orig[i]
    if i in planted:
        offset = {3: 3.5, 5: 2.5, 10: 3.5, 12: 4.5, 17: 3.5, 19: 3.5}[i]
    else:
        offset = random.uniform(1.5, 4000)
    if kind == "exact":
        row = dict(o)
    elif kind == "near":
        row = near_copy(o)
    else:
        row = conflict_copy(o)
    seq.append((i + offset, row, {"exact": "exact_copy", "near": "near_copy", "conflict": "conflict"}[kind], o["id"]))
seq.sort(key=lambda t: t[0])
assert len(seq) == 10000

# ---- workbook
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Orders"
ws.append(["Order ID", "Customer e-mail", "Customer name", "Product", "Order date", "Units", "Amount",
           "Key", "Content", "Status"])
truth = [["sheet_row", "label", "true_order_id"]]
for n, (_, r, label, tid) in enumerate(seq):
    row = n + 2
    ws.append([r["id"], r["mail"], r["name"], r["prod"], r["date"], r["units"], r["amount"],
               f'=UPPER(TRIM(SUBSTITUTE(A{row},_xlfn.UNICHAR(160)," ")))',
               f'=LOWER(TRIM(SUBSTITUTE(B{row},_xlfn.UNICHAR(160)," ")))&"|"&LOWER(TRIM(SUBSTITUTE(D{row},_xlfn.UNICHAR(160)," ")))&"|"&E{row}&"|"&F{row}&"|"&G{row}',
               f'=IF(COUNTIF(H$2:H{row},H{row})=1,"KEEP",IF(COUNTIFS(H$2:H{row},H{row},I$2:I{row},I{row})>1,"DELETE","REVIEW"))'])
    ws.cell(row, 5).number_format = "yyyy-mm-dd"
    ws.cell(row, 7).number_format = "0.00"
    truth.append([row, label, tid])

head_fill = PatternFill("solid", fgColor="1F3A5F")
for c in ws[1]:
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = head_fill
    c.alignment = Alignment(horizontal="center", vertical="center")
for c in ws[1][7:]:
    c.fill = PatternFill("solid", fgColor="5B6B7F")
ws.row_dimensions[1].height = 26
for col, w in zip("ABCDEFGHIJ", (11, 30, 20, 21, 12, 7, 9, 11, 62, 10)):
    ws.column_dimensions[col].width = w
red = PatternFill("solid", bgColor="F8B4B4", fgColor="F8B4B4")
amber = PatternFill("solid", bgColor="FCE8B2", fgColor="FCE8B2")
ws.conditional_formatting.add("A2:J10001", FormulaRule(formula=['$J2="DELETE"'], fill=red))
ws.conditional_formatting.add("A2:J10001", FormulaRule(formula=['$J2="REVIEW"'], fill=amber))
ws.freeze_panes = "A2"
ws.page_setup.orientation = "landscape"
ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 1
wb.save("orders.xlsx")

with open("truth.csv", "w", newline="", encoding="utf-8") as f:
    csv.writer(f).writerows(truth)
from collections import Counter
print("orders.xlsx written:", Counter(t[1] for t in truth[1:]))
