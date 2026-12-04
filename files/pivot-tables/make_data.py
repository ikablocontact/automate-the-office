"""Creates sales.csv: 160 fictional orders of a small office-supply shop (seeded, so the file is always the same)."""
import csv
import random

random.seed(2026)
REGIONS = {"North": 0.22, "South": 0.30, "East": 0.20, "West": 0.28}
CATEGORIES = {"Paper": (4, 18), "Furniture": (60, 240), "Tech": (25, 160)}   # unit price range per category
MONTHS = ["2026-01", "2026-02", "2026-03", "2026-04", "2026-05", "2026-06"]

rows = []
for i in range(1, 161):
    region = random.choices(list(REGIONS), weights=list(REGIONS.values()))[0]
    category = random.choices(list(CATEGORIES), weights=[0.45, 0.2, 0.35])[0]
    month = random.choice(MONTHS)
    day = random.randint(1, 28)
    lo, hi = CATEGORIES[category]
    unit_price = round(random.uniform(lo, hi), 2)
    units = random.randint(1, 12) if category == "Paper" else random.randint(1, 4)
    rows.append([f"A{1000 + i}", f"{month}-{day:02d}", month, region, category, units, round(unit_price * units, 2)])
rows.sort(key=lambda r: r[1])
rows = [[f"A{1000 + i}"] + r[1:] for i, r in enumerate(rows, 1)]   # numbering follows the date order
with open("sales.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["Order ID", "Date", "Month", "Region", "Category", "Units", "Revenue"])
    w.writerows(rows)
print(len(rows), "orders written to sales.csv")
