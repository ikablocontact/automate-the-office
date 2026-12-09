"""Builds the two fictional customer lists (and the answer key) for the video. All names and emails are made up."""
import json
import random

import openpyxl

rng = random.Random(20)
FIRST = ["Ana", "Ben", "Carla", "Dan", "Eva", "Finn", "Gina", "Hugo", "Iris", "Jon", "Kira", "Leo", "Mia", "Noah", "Olga",
         "Paul", "Quinn", "Rosa", "Sam", "Tina"]
LAST = ["Stone", "Parker", "Reed", "Brooks", "Hayes", "Ford", "Lane", "Cole"]
PLANS = ["Basic", "Standard", "Pro"]

january = []
for i in range(40):
    cid = "C-%d" % (1001 + i)
    name = "%s %s" % (FIRST[i % 20], LAST[(i * 3) % 8])
    email = name.lower().replace(" ", ".") + "@example.com"
    january.append([cid, name, email, rng.choice(PLANS)])

gone = [3, 11, 19, 27]                                   # positions of customers missing in February
changed = {5: 1, 9: 2, 14: 1, 22: 2, 30: 1, 36: 2}  # position -> steps to move in the plan list
messy = {2: "lower", 8: "trail", 13: "lower", 24: "lead", 33: "trail"}                  # positions with messy IDs in February
dup = [6, 17, 29]                                        # customers that appear twice in February

february = []
newplan = {}
for pos, row in enumerate(january):
    if pos in gone:
        continue
    cid, name, email, plan = row
    plan2 = PLANS[(PLANS.index(plan) + changed[pos]) % 3] if pos in changed else plan
    shown = cid
    if pos in messy:
        shown = {"lower": cid.lower(), "trail": cid + " ", "lead": " " + cid}[messy[pos]]
    newplan[cid] = [plan, plan2]
    february.append([shown, name, email, plan2])
    if pos in dup:
        february.append([cid, name, email, plan2])
for i in range(5):
    cid = "C-%d" % (1041 + i)
    name = "%s %s" % (FIRST[(i + 7) % 20], LAST[(i * 5 + 1) % 8])
    february.append([cid, name, name.lower().replace(" ", ".") + "@example.com", rng.choice(PLANS)])
rng.shuffle(february)

HEAD = ["Customer ID", "Name", "Email", "Plan"]
for fname, sheet, rows in (("crm_january.xlsx", "January", january), ("billing_february.xlsx", "February", february)):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(HEAD)
    for r in rows:
        ws.append(r)
    wb.save(fname)

expected = {
    "january_rows": len(january), "february_rows": len(february),
    "gone": sorted(january[p][0] for p in gone),
    "new": ["C-%d" % (1041 + i) for i in range(5)],
    "changed": {january[p][0]: newplan[january[p][0]] for p in changed},
    "messy": len(messy), "duplicates": len(dup),
}
json.dump(expected, open("expected.json", "w"), indent=1)
print("January rows:", len(january), "| February rows:", len(february))
