"""Builds the FICTIONAL input data for the case and the EXPECTED result.

The expected result (expected.json) is computed here from the clean list of shifts, BEFORE any mess is added to the
CSV files, with plain loops and exact fractions. It never reads the CSV files and never uses pandas, so it is an
independent route to the right answer.

Rules of the case (the same ones the VBA macro and the Python script implement):
  * weekly overtime = net minutes above 40 hours (2,400 min) in an ISO week (Monday to Sunday), by shift start date
  * pay = regular minutes at the hourly rate + overtime minutes at 1.5 x the rate; each employee's total is rounded to cents, half up (ties exist, so the rule is fixed)
  * a shift that ends before it starts is a night shift (it ends the next day)
"""
import json
import random
from datetime import date, timedelta
from fractions import Fraction
from pathlib import Path

HERE = Path(__file__).parent
DATA = HERE / "data"
SITES = {
    "North": ["Alba Ruiz", "Bruno Soler", "Carla Vega", "Diego Lara", "Elena Mora", "Fabio Nieto", "Gema Ortiz", "Hugo Pardo"],
    "South": ["Irene Ramos", "Javier Sanz", "Karen Toro", "Luis Vidal", "Marta Zapata", "Nico Alonso", "Olga Bravo", "Pablo Cano"],
    "Dock": ["Quique Duran", "Rosa Egea", "Sergio Fuentes", "Tania Gil", "Unai Heras", "Vera Ibarra", "Xavi Jove", "Yolanda Luna"],
}
START, END = date(2026, 9, 1), date(2026, 9, 30)


def hhmm(minute_of_day):
    m = minute_of_day % (24 * 60)
    return f"{m // 60:02d}:{m % 60:02d}"


def make_shifts(rng):
    """Returns employees (list of dicts) and the clean shifts (list of dicts)."""
    employees, shifts = [], []
    n = 0
    for site, names in SITES.items():
        for name in names:
            n += 1
            emp = {"id": f"E{n:03d}", "name": name, "site": site, "rate_cents": rng.choice([1250, 1300, 1350, 1425, 1500, 1575, 1650]),
                   "long_hours": rng.random() < 0.4}
            employees.append(emp)
            d = START
            while d <= END:
                week_days = [d + timedelta(days=i) for i in range(7) if START <= d + timedelta(days=i) <= END and (d + timedelta(days=i)).isocalendar()[1] == d.isocalendar()[1]]
                worked = rng.sample(week_days, min(len(week_days), rng.choice([4, 5, 5, 6]) if emp["long_hours"] else rng.choice([3, 4, 5])))
                for day in sorted(worked):
                    if site == "Dock":
                        start = rng.choice(range(21 * 60, 22 * 60 + 31, 5))
                        dur = rng.choice(range(480, 561, 5))
                    else:
                        start = rng.choice(range(6 * 60, 13 * 60 + 31, 5))
                        dur = rng.choice(range(480, 601, 5)) if emp["long_hours"] else rng.choice(range(360, 541, 5))
                    brk = rng.choice([0, 15, 30, 30, 45, 60])
                    shifts.append({"emp": emp["id"], "date": day, "start": start, "end": start + dur, "break": brk, "net": dur - brk})
                d += timedelta(days=7 - d.weekday())
    return employees, shifts


def expected(employees, shifts):
    week_min = {}
    for s in shifts:
        key = (s["emp"], s["date"].isocalendar()[1])
        week_min[key] = week_min.get(key, 0) + s["net"]
    result, ties = {}, 0
    for e in employees:
        reg = ot = 0
        for (eid, _week), m in week_min.items():
            if eid == e["id"]:
                over = max(0, m - 2400)
                ot += over
                reg += m - over
        cents = Fraction((reg * 2 + ot * 3) * e["rate_cents"], 120)  # (reg + 1.5 ot)/60 * rate_cents
        if cents - int(cents) == Fraction(1, 2):
            ties += 1
        result[e["id"]] = {"name": e["name"], "regular_min": reg, "overtime_min": ot, "cost_cents": int(cents + Fraction(1, 2))}
    return result, ties


def noisy_id(rng, eid):
    r = rng.random()
    if r < 0.08:
        return eid.lower()
    if r < 0.14:
        return " " + eid
    if r < 0.20:
        return eid + " "
    return eid


def main():
    seed = 7
    rng = random.Random(seed)
    employees, shifts = make_shifts(rng)
    exp, ties = expected(employees, shifts)
    DATA.mkdir(exist_ok=True)
    site_of = {e["id"]: e["site"] for e in employees}
    files = {s: [] for s in SITES}
    for s in sorted(shifts, key=lambda x: (x["date"], x["emp"])):
        line = f"{noisy_id(rng, s['emp'])};{s['date']:%d/%m/%Y};{hhmm(s['start'])};{hhmm(s['end'])};{s['break']}"
        files[site_of[s["emp"]]].append(line)
    counts = {"duplicates": 0, "blank_rows": 0, "bad_time": 0, "unknown_employee": 0}
    # exact duplicates (double export), appended later in the same file; the id may differ only by case or spaces
    for site, lines in files.items():
        for line in rng.sample(lines, 4):
            eid = line.split(";")[0].strip().upper()
            lines.append(line.replace(line.split(";")[0], noisy_id(rng, eid), 1))
            counts["duplicates"] += 1
    # rows with a missing or impossible clock-out (extra rows, on days the employee did not work)
    worked = {(s["emp"], s["date"]) for s in shifts}
    bad_outs = ["--", "--", "--", "--", "", "", "24:61"]
    for i, out in enumerate(bad_outs):
        e = employees[(i * 3 + 1) % len(employees)]
        day = next(START + timedelta(days=k) for k in range(30) if (e["id"], START + timedelta(days=k)) not in worked and k % 3 == i % 3)
        worked.add((e["id"], day))
        files[e["site"]].insert(rng.randrange(len(files[e["site"]])), f"{e['id']};{day:%d/%m/%Y};08:00;{out};30")
        counts["bad_time"] += 1
    for i in range(4):
        site = list(SITES)[i % 3]
        files[site].insert(rng.randrange(len(files[site])), f"E9{i:02d};{START + timedelta(days=5 + i):%d/%m/%Y};09:00;17:00;30")
        counts["unknown_employee"] += 1
    # blank rows: Excel exports leave ";;;;" rows; some files also have truly empty lines (no count: the reader skips them)
    for i in range(6):
        site = list(SITES)[i % 3]
        files[site].insert(rng.randrange(1, len(files[site])), ";;;;")
        counts["blank_rows"] += 1
    for site in SITES:
        files[site].insert(rng.randrange(1, len(files[site])), "")
        (DATA / f"clock_{site.lower()}.csv").write_text("emp;date;clock_in;clock_out;break_min\n" + "\n".join(files[site]) + "\n", encoding="utf-8")
    (DATA / "employees.csv").write_text(
        "emp_id;name;site;hourly_rate\n" + "".join(f"{e['id']};{e['name']};{e['site']};{e['rate_cents'] / 100:.2f}\n".replace(".", ",") for e in employees),
        encoding="utf-8")
    rows_read = len(shifts) + counts["duplicates"] + counts["blank_rows"] + counts["bad_time"] + counts["unknown_employee"]
    total = {"regular_min": sum(v["regular_min"] for v in exp.values()), "overtime_min": sum(v["overtime_min"] for v in exp.values()),
             "cost_cents": sum(v["cost_cents"] for v in exp.values())}
    (HERE / "expected.json").write_text(json.dumps({"seed": seed, "shifts": len(shifts), "rows_read": rows_read, **counts,
                                                    "employees": exp, "total": total}, indent=1), encoding="utf-8")
    print(f"seed {seed}: {len(shifts)} clean shifts, {rows_read} data rows in the CSV files, {counts}")


if __name__ == "__main__":
    main()
