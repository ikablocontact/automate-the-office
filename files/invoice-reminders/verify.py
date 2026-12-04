"""Independent check. It does not import send_reminders.py: it recomputes what should happen from the raw sheet
(plain date arithmetic), then compares with (1) the sheet's own formulas, recalculated by LibreOffice,
and (2) the messages the test server really received."""
import re
import sys
from datetime import date, datetime
from email import message_from_bytes, policy
from pathlib import Path

import openpyxl

from recalc import recalculated

REPORT = date(2026, 11, 17)
START, FINAL = "invoices_start.xlsx", "invoices.xlsx"
WORD = {"Friendly reminder": 1, "Second reminder": 2, "Final notice": 3}

raw = [r for r in openpyxl.load_workbook(START)["Invoices"].iter_rows(min_row=2, max_col=8, values_only=True)]


def expected_stage(due, paid):
    if paid is not None:
        return 0
    late = REPORT.toordinal() - due.date().toordinal()
    if late < 1:
        return 0
    if late < 7:
        return 1
    if late < 30:
        return 2
    return 3


expected = {}      # invoice -> (email, stage)
for inv, client, email, amount, due, paid, last, sent_on in raw:
    s = expected_stage(due, paid)
    if s > 0 and "@" in email and "." in email.split("@")[1] and s > (last or 0):
        expected[inv] = (email, s)

# 1. The sheet's own formulas (recalculated) against the plain Python numbers
calc = recalculated(START)["Invoices"]
agree = 0
for r, row in enumerate(raw, start=2):
    days_f, stage_f, action_f = calc.cell(r, 9).value, calc.cell(r, 10).value, calc.cell(r, 11).value
    want_stage = expected_stage(row[4], row[5])
    want_action = ("SEND stage %d" % want_stage) if row[0] in expected else None
    ok = stage_f == want_stage and (action_f == want_action if want_action else not str(action_f).startswith("SEND"))
    agree += ok
    if not ok:
        print("DISAGREE", row[0], days_f, stage_f, action_f, want_stage)

# 2. Messages really received by the test server
received = []
for path in sorted(Path("inbox").glob("*.eml")):
    m = message_from_bytes(path.read_bytes(), policy=policy.default)
    inv = re.search(r"INV-\d+", m["Subject"]).group(0)
    stage = WORD[m["Subject"].split(":")[0]]
    days = int(re.search(r"is (\d+) days? overdue", m["Subject"]).group(1))
    received.append((inv, m["To"], stage, days))

got = {inv: (to, stage) for inv, to, stage, days in received}
dupes = len(received) - len(got)
missing = [i for i in expected if i not in got]
extra = [i for i in got if i not in expected]
match = sum(1 for i in expected if got.get(i) == expected[i])
days_ok = sum(1 for inv, to, stage, days in received
              if days == REPORT.toordinal() - next(r[4] for r in raw if r[0] == inv).date().toordinal())

# 3. The sheet after the real run: stage written back only for what was sent
final = openpyxl.load_workbook(FINAL)["Invoices"]
marked = sum(1 for r in range(2, 18) if final.cell(r, 7).value and raw[r - 2][0] in expected
             and final.cell(r, 7).value == expected[raw[r - 2][0]][1])

print(f"Invoices checked:              {len(raw)}")
print(f"Sheet formulas agree:          {agree} of {len(raw)}")
print(f"Emails expected:               {len(expected)}")
print(f"Emails received:               {len(received)}")
print(f"Matching (to, invoice, stage): {match}")
print(f"Days overdue correct in text:  {days_ok}")
by_stage = [sum(1 for x in received if x[2] == s) for s in (1, 2, 3)]
print(f"Stage 1 / 2 / 3 emails: {by_stage[0]} / {by_stage[1]} / {by_stage[2]}")
print(f"Missing: {len(missing)} | unexpected: {len(extra)} | duplicates: {dupes}")
print(f"Rows marked in the sheet:      {marked}")
ok = (agree == len(raw) and match == len(expected) == len(received) and not missing and not extra and not dupes
      and days_ok == len(received) and marked == len(expected))
print("RESULT: MATCH" if ok else "RESULT: DIFFERENT")
sys.exit(0 if ok else 1)
