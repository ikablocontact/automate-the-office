"""Before scraping, look for a file made for machines. The ECB publishes the same rates as a small XML file."""
import json
import xml.etree.ElementTree as ET

from polite import FEED_URL, fetch, save, stamp

resp, seconds = fetch(FEED_URL)
resp.raise_for_status()
saved = save("ecb_feed_" + stamp(resp) + ".xml", resp.text)
root = ET.fromstring(resp.content)
day = next(c for c in root.iter() if c.get("time"))
rates = {c.get("currency"): c.get("rate") for c in day if c.get("currency")}
save("metrics_feed.json", json.dumps({"bytes": len(resp.content), "seconds": round(seconds, 2)}))
print("GET " + FEED_URL)
print("  HTTP " + str(resp.status_code) + " · " + format(len(resp.content), ",") + " bytes of XML · " + "%.2f s" % seconds)
print("  File saved: salidas/" + saved.name)
print("  Rate date in the file: " + day.get("time"))
print("  Currencies: " + str(len(rates)))
