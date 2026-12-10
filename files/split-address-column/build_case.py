"""Builds the fictional lead list (one Address column) and the answer key for the video. All companies and addresses are made up."""
import json
import random

import openpyxl

rng = random.Random(21)
NAMES = ["Alder", "Birch", "Cedar", "Dune", "Ember", "Fjord", "Grove", "Harbor", "Iris", "Juniper", "Kestrel", "Lumen", "Maple",
         "Nimbus", "Orchard", "Pebble", "Quartz", "Ridge", "Summit", "Tidal"]
KIND = ["Supply", "Studio", "Foods", "Repairs", "Design"]
STREETS = ["Oak Street", "Pine Road", "Mill Lane", "River Avenue", "Hill Drive", "Park Way", "Lake Street", "Elm Court"]
SUITES = ["Suite 200", "Unit 5", "Floor 3", "Building B"]
# (city, ZIP): four of the ZIPs start with 0, like many ZIP codes in the north-east of the US
PLACES = [("Springfield", "01103"), ("Hartford", "06103"), ("Concord", "03301"), ("Columbus", "43215"), ("Denver", "80202"),
          ("Austin", "73301"), ("Seattle", "98101"), ("Portland", "97201"), ("Cambridge", "02139"),
          ("Madison", "53703"), ("Raleigh", "27601"), ("Tampa", "33601"), ("Boise", "83702")]

with_suite = {3, 8, 14, 21, 27, 33, 38}               # rows whose street has an extra comma ("..., Suite 200, ...")
rows, key = [], []
for i in range(40):
    company = "%s %s" % (NAMES[i % 20], KIND[(i * 3) % 5])
    street = "%d %s" % (10 + rng.randrange(1, 90), STREETS[rng.randrange(8)])
    if i in with_suite:
        street = "%s, %s" % (street, SUITES[rng.randrange(4)])
    # rows 0-39: every third place from the list, so about a third of the ZIPs start with 0
    city, zipc = PLACES[rng.randrange(len(PLACES))]
    rows.append(["L-%d" % (101 + i), company, "%s, %s, %s" % (street, city, zipc)])
    key.append({"id": "L-%d" % (101 + i), "street": street, "city": city, "zip": zipc})

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Leads"
ws.append(["Lead ID", "Company", "Address"])
for r in rows:
    ws.append(r)
wb.save("leads_export.xlsx")

expected = {"rows": len(rows), "with_extra_comma": sum(1 for k in key if "," in k["street"]),
            "zip_with_leading_zero": sum(1 for k in key if k["zip"].startswith("0")), "key": key}
json.dump(expected, open("expected.json", "w"), indent=1)
print("Rows:", len(rows), "| extra comma:", expected["with_extra_comma"], "| ZIP with leading zero:", expected["zip_with_leading_zero"])
