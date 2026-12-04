"""What happens when the page changes? We edit OUR SAVED COPY of the page twice (a simulation, not a real redesign):
  A. the rows come in alphabetical order;   B. the 'Spot' column is renamed 'Rate'.
Then we run both scrapers on the original and on each copy."""
import re

from naive_scraper import dollar_rate
from polite import latest
from scrape_ecb import ScrapeError, read_rates

original = latest("ecb_page_*.html").read_text(encoding="utf-8")


def rows_sorted(html):
    """Version A: same rows, same numbers, only the order of the currency rows changes."""
    start = html.find("Spot")
    t0, t1 = html.rfind("<table", 0, start), html.find("</table>", start)
    body = html[t0:t1]
    blocks = list(re.finditer(r"<tr\b.*?</tr>", body, re.S | re.I))
    code = lambda b: (re.search(r">\s*([A-Z]{3})\s*<", b.group(0)) or [None, None])[1]
    data = [b for b in blocks if code(b)]
    ordered = sorted(data, key=code)
    pieces, pos = [], 0
    for old, new in zip(data, ordered):
        pieces += [body[pos:old.start()], new.group(0)]
        pos = old.end()
    return html[:t0] + "".join(pieces) + body[pos:] + html[t1:]


versions = [("Original page", original),
            ("A. Rows in alphabetical order", rows_sorted(original)),
            ("B. Column 'Spot' renamed 'Rate'", original.replace(">Spot<", ">Rate<"))]
for title, html in versions:
    print(title)
    try:
        print("  Quick scraper (row 1, cell 3):  USD = " + str(dollar_rate(html)))
    except Exception as exc:
        print("  Quick scraper (row 1, cell 3):  ERROR " + type(exc).__name__)
    try:
        print("  Careful scraper (code + Spot):  USD = " + read_rates(html)[1]["USD"])
    except ScrapeError as exc:
        print("  Careful scraper (code + Spot):  STOPPED: " + str(exc))
    print()
