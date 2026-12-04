"""Generates the FICTIONAL weekly CSV exports of a small online shop (seeded, so the result is always the same).

exports/orders_2026-W34.csv ... W41.csv   the files the dashboard is built from
next_week/orders_2026-W42.csv             the file that arrives "next Monday" (used to show the refresh)

On purpose, like a real export job: the file for week N also contains the first hours of Monday of week N+1
(the export runs Monday morning), so the same orders appear in two consecutive files. One file has its
columns in a different order."""
import csv
import random
from datetime import datetime, timedelta
from pathlib import Path

random.seed(2026)
FIRST_WEEK, LAST_WEEK = 34, 42          # ISO weeks of 2026; week 34 starts on Monday 17 August
MONDAY_34 = datetime(2026, 8, 17)
REGIONS = ["North", "South", "East", "West"]
REGION_W = [0.32, 0.27, 0.22, 0.19]
PRICES = [9.90, 14.50, 19.00, 24.90, 39.00, 59.00]
PRICE_W = [0.28, 0.25, 0.20, 0.14, 0.08, 0.05]
REFUND_RATE = {38: 0.125}               # one bad week; every other week about 5 %
COLUMNS = ["order_id", "order_date", "region", "units", "revenue", "refunded"]


def week_start(w):
    return MONDAY_34 + timedelta(weeks=w - FIRST_WEEK)


orders = []   # (datetime, region, units, revenue, refunded, week)
for w in range(FIRST_WEEK, LAST_WEEK + 1):
    n = 66 + 3 * (w - FIRST_WEEK) + random.randint(-7, 7)
    stamps = []
    for _ in range(n):
        day = random.choices(range(7), weights=[1.2, 1.1, 1.0, 1.0, 1.3, 1.4, 1.0])[0]
        stamps.append(week_start(w) + timedelta(days=day, hours=random.randint(8, 22), minutes=random.randint(0, 59)))
    if w > FIRST_WEEK:   # a few orders in the small hours of Monday: these end up in two exports
        for _ in range(random.randint(3, 5)):
            stamps.append(week_start(w) + timedelta(minutes=random.randint(10, 350)))
    for t in stamps:
        units = random.choices([1, 2, 3, 4], weights=[0.55, 0.25, 0.14, 0.06])[0]
        revenue = round(units * random.choices(PRICES, weights=PRICE_W)[0], 2)
        refunded = "Yes" if random.random() < REFUND_RATE.get(w, 0.05) else "No"
        orders.append((t, random.choices(REGIONS, weights=REGION_W)[0], units, revenue, refunded, w))
orders.sort(key=lambda o: o[0])
rows = [{"order_id": "S-%d" % (20001 + i), "order_date": o[0].strftime("%Y-%m-%d %H:%M"), "region": o[1],
         "units": o[2], "revenue": "%.2f" % o[3], "refunded": o[4]} for i, o in enumerate(orders)]
dates = [o[0] for o in orders]

here = Path(__file__).parent
for folder in ("exports", "next_week"):
    (here / folder).mkdir(exist_ok=True)
    for old in (here / folder).glob("*.csv"):
        old.unlink()

for w in range(FIRST_WEEK, LAST_WEEK + 1):
    # window of the export for week w: Monday 00:00 of week w until Monday 06:00 of week w+1
    lo, hi = week_start(w), week_start(w + 1) + timedelta(hours=6)
    part = [r for r, d in zip(rows, dates) if lo <= d < hi]
    cols = list(reversed(COLUMNS)) if w == 36 else COLUMNS
    folder = "next_week" if w == LAST_WEEK else "exports"
    with open(here / folder / ("orders_2026-W%d.csv" % w), "w", newline="", encoding="utf-8") as fh:
        wr = csv.DictWriter(fh, fieldnames=cols)
        wr.writeheader()
        wr.writerows(part)
    print(folder, "W%d" % w, len(part), "rows")
