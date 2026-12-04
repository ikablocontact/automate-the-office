"""The API way: ask Frankfurter for the ECB rates of the same day the page shows. Fields come by name."""
import json
import sys

from polite import API_URL, fetch, latest, save, stamp

date = json.loads(latest("scraped_rates.json").read_text(encoding="utf-8"))["date"]
url = API_URL + "?base=EUR&date=" + date + "&providers=ecb"
print("GET " + url.replace("?", "\n    ?", 1))
resp, seconds = fetch(url)
if resp.status_code != 200:
    print("  API FAILED: HTTP " + str(resp.status_code) + " " + resp.text[:80])
    sys.exit(1)
rows = resp.json()
saved = save("frankfurter_ecb_" + stamp(resp) + ".json", resp.text)
save("metrics_api.json", json.dumps({"bytes": len(resp.content), "seconds": round(seconds, 2)}))
rates = {row["quote"]: row["rate"] for row in rows}
print("  HTTP 200 · " + format(len(resp.content), ",") + " bytes of JSON · " + "%.2f s" % seconds)
print("  Answer saved: salidas/" + saved.name)
print("  Rate date in the answer: " + (rows[0]["date"] if rows else "none"))
print("  Currencies: " + str(len(rates)))
print("  " + " | ".join(q + " " + str(rates[q]) for q in list(rates)[:4]))
