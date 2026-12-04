"""Independent check: the same day's rates from three places, compared currency by currency with Decimal."""
import json
import xml.etree.ElementTree as ET
from decimal import Decimal

from polite import latest

page = json.loads(latest("scraped_rates.json").read_text(encoding="utf-8"))
api_rows = json.loads(latest("frankfurter_ecb_*.json").read_text(encoding="utf-8"))
api = {r["quote"]: Decimal(str(r["rate"])) for r in api_rows}
root = ET.fromstring(latest("ecb_feed_*.xml").read_bytes())
day = next(c for c in root.iter() if c.get("time"))
feed = {c.get("currency"): Decimal(c.get("rate")) for c in day if c.get("currency")}

print("Rate date: page " + page["date"] + " · XML file " + day.get("time") + " · API " +
      (api_rows[0]["date"] if api_rows else "none"))
print("Currencies on the page: " + str(len(page["rates"])))
for name, other in (("XML file", feed), ("API", api)):
    same = sum(1 for c, v in page["rates"].items() if c in other and other[c] == Decimal(v))
    missing = [c for c in page["rates"] if c not in other]
    diff = [c for c, v in page["rates"].items() if c in other and other[c] != Decimal(v)]
    print("Page vs " + name + ": same " + str(same) + " · different " + str(len(diff)) +
          " · missing " + str(len(missing)) + ((" (" + ", ".join(diff + missing)[:60] + ")") if diff or missing else ""))
