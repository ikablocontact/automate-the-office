"""Fictional expense data for the case. TRUTH is the clean ground truth (45 expenses, Jul-Sep 2026).
RAW is the same data as it arrives in the messy sheet: text amounts, mixed dates, inconsistent category spellings.
All data is invented. Amounts are stored in cents so the checks never depend on float rounding."""
import datetime as dt
import random

CATEGORIES = ["Groceries", "Transport", "Utilities", "Rent", "Entertainment", "Health"]
MONTHS = [(2026, 7, "JULY", "Jul"), (2026, 8, "AUGUST", "Aug"), (2026, 9, "SEPTEMBER", "Sep")]

# canonical category -> (list of descriptions, min cents, max cents)
SPEC = {
    "Groceries": (["Supermarket", "Bakery", "Farmers market", "Corner shop"], 1200, 9500),
    "Transport": (["Bus pass", "Train ticket", "Fuel", "Taxi"], 450, 6500),
    "Utilities": (["Electricity", "Internet", "Water"], 2200, 9800),
    "Rent": (["Rent"], 85000, 85000),
    "Entertainment": (["Cinema", "Streaming", "Concert", "Books"], 900, 6000),
    "Health": (["Pharmacy", "Dentist", "Gym"], 1500, 7500),
}
PER_MONTH = ["Rent", "Utilities", "Utilities", "Utilities", "Groceries", "Groceries", "Groceries", "Groceries",
             "Transport", "Transport", "Transport", "Entertainment", "Entertainment", "Health", "Health"]

# How each canonical category shows up in the messy sheet (cycled by occurrence)
VARIANTS = {
    "Groceries": ["Groceries", "Food", "food", "Grocery", "Food ", "Groceries"],
    "Transport": ["Transport", "transport", "Transpor", "Transport "],
    "Utilities": ["Utilities", "utilities", "Utility"],
    "Rent": ["Rent", "rent"],
    "Entertainment": ["Entertainment", "Fun", "entertainment"],
    "Health": ["Health", "health ", "Health"],
}
TEXT_AMOUNT_ROWS = {3, 8, 11, 17, 22, 26, 33, 40}   # amount arrives as text
METHODS = ["Card", "Cash", "Transfer"]


def build():
    rng = random.Random(2026)
    truth, raw = [], []
    occ = {c: 0 for c in CATEGORIES}
    idx = 0
    for year, month, _label, _short in MONTHS:
        rows = []
        for cat in PER_MONTH:
            descs, lo, hi = SPEC[cat]
            desc = descs[occ[cat] % len(descs)]
            cents = rng.randrange(lo, hi + 1)
            if desc == "Internet":
                cents = 3990
            day = 1 if cat == "Rent" else rng.randint(2, 28)
            rows.append((day, cat, desc, cents))
        rows.sort(key=lambda r: (r[0], r[1]))
        for day, cat, desc, cents in rows:
            date = dt.date(year, month, day)
            variant = VARIANTS[cat][occ[cat] % len(VARIANTS[cat])]
            occ[cat] += 1
            method = METHODS[(idx * 7) % 3]
            truth.append({"date": date, "desc": desc, "cat": cat, "cents": cents, "method": method})
            # messy side
            if idx % 3 == 0:
                raw_date = date                                   # a real date (right-aligned in the sheet)
            elif idx % 2 == 0:
                raw_date = date.strftime("%Y-%m-%d")              # text, ISO
            else:
                raw_date = f"{date.day} {date.strftime('%b')} {date.year}"   # text, "3 Jul 2026"
            if idx in TEXT_AMOUNT_ROWS:
                raw_amount = ("$" if idx % 2 else "") + f"{cents / 100:.2f}"
            else:
                raw_amount = cents / 100
            raw.append({"date": raw_date, "desc": desc, "cat": variant, "amount": raw_amount, "method": method,
                        "month": month})
            idx += 1
    return truth, raw


TRUTH, RAW = build()

if __name__ == "__main__":
    print(len(TRUTH), "rows; total", sum(t["cents"] for t in TRUTH) / 100)
