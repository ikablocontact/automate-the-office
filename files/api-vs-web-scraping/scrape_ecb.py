"""Web scraping, done carefully: download the ECB page, find the rates table by its 'Spot' column,
find each currency by its code (not by its position), and refuse to guess if the page has changed."""
import json
import re
import sys
from decimal import Decimal, InvalidOperation

from html_table import tables_of
from polite import PAGE_URL, fetch, save, stamp

MONTHS = "January February March April May June July August September October November December".split()


class ScrapeError(Exception):
    """The page does not look like the page we wrote this scraper for."""


def number(text):
    try:
        return Decimal(text.replace(",", ""))
    except InvalidOperation:
        return None


def read_rates(html):
    table = next((t for t in tables_of(html) if any(c["text"] == "Spot" for row in t for c in row)), None)
    if table is None:
        raise ScrapeError("no table with a 'Spot' column")
    rates = {}
    for row in table:
        texts = [c["text"] for c in row]
        codes = [i for i, t in enumerate(texts) if re.fullmatch(r"[A-Z]{3}", t)]
        if not codes:
            continue
        values = [number(t) for t in texts[codes[0] + 1:] if number(t) is not None]
        if not values:
            raise ScrapeError("row " + texts[codes[0]] + " has no number")
        rates[texts[codes[0]]] = str(values[0])
    if not rates:
        raise ScrapeError("table found, but no currency rows")
    found = re.findall(r"\b(\d{1,2}) (" + "|".join(MONTHS) + r") (\d{4})\b", html[:html.find("Spot")])
    if not found:
        raise ScrapeError("no date before the table")
    d, m, y = found[-1]
    return "%s-%02d-%02d" % (y, MONTHS.index(m) + 1, int(d)), rates


if __name__ == "__main__":
    resp, seconds = fetch(PAGE_URL)
    print("GET " + PAGE_URL.replace("/stats/", "\n    /stats/", 1))
    resp.raise_for_status()
    saved = save("ecb_page_" + stamp(resp) + ".html", resp.text)
    try:
        date, rates = read_rates(resp.text)
    except ScrapeError as exc:
        print("  SCRAPE FAILED: " + str(exc))
        sys.exit(1)
    save("scraped_rates.json", json.dumps({"date": date, "rates": rates}, indent=1))
    save("metrics_scrape.json", json.dumps({"bytes": len(resp.content), "seconds": round(seconds, 2)}))
    print("  HTTP " + str(resp.status_code) + " · " + format(len(resp.content), ",") + " bytes of HTML · " +
          "%.2f s" % seconds)
    print("  Page saved: salidas/" + saved.name)
    print("  Rate date on the page: " + date)
    print("  Currencies found: " + str(len(rates)))
    print("  " + " | ".join(code + " " + rates[code] for code in list(rates)[:4]))
