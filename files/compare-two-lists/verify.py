"""Independent check: no pandas, just the standard library and openpyxl, compared with the answer key from build_case.py."""
import json

import openpyxl

key = json.load(open("expected.json"))


def rows(path):
    return list(openpyxl.load_workbook(path).active.iter_rows(min_row=2, values_only=True))


jan = {r[0]: r[3] for r in rows("crm_january.xlsx")}
feb = {}
for r in rows("billing_february.xlsx"):
    feb[r[0].strip().upper()] = r[3]
gone = sorted(set(jan) - set(feb))
new = sorted(set(feb) - set(jan))
changed = {c: [jan[c], feb[c]] for c in jan if c in feb and jan[c] != feb[c]}

report = openpyxl.load_workbook("report.xlsx")
in_report = {name: [r[0] for r in report[name].iter_rows(min_row=2, values_only=True)] for name in report.sheetnames}

checks = [("gone", gone == key["gone"] and sorted(in_report["Gone"]) == key["gone"]),
          ("new", new == key["new"] and sorted(in_report["New"]) == key["new"]),
          ("changed", changed == key["changed"] and sorted(in_report["Changed"]) == sorted(key["changed"]))]
for name, ok in checks:
    print("%-8s %s" % (name, "OK" if ok else "DIFFERENT"))
print("All checks passed" if all(ok for _, ok in checks) else "SOMETHING DOES NOT MATCH")
