# Web Scraping to Excel vs an API: Same Data, One Breaks Silently

<div class="video"><iframe src="https://www.youtube-nocookie.com/embed/XrMbBCwsY1M" title="Web Scraping to Excel vs an API: Same Data, One Breaks Silently" loading="lazy" allow="accelerometer; encrypted-media; picture-in-picture" allowfullscreen></iframe></div>

API or web scraping? We get the same data, the European Central Bank's daily euro exchange rates, in three ways: by scraping the web page, from a free API (Frankfurter) and from the file the bank publishes for machines. An independent script compares every rate. Then we change our saved copy of the page, the way a redesign would, and watch a quick scraper return a wrong number without any error. Plus robots.txt, terms of use, download size and lines of code, side by side. Follow-up to "What Is an API? A Spreadsheet That Updates Itself". Source of the rates: European Central Bank. The page redesign is a simulation on our own saved copy. Not financial advice.

Watch the video on YouTube: [https://youtu.be/XrMbBCwsY1M](https://youtu.be/XrMbBCwsY1M). Spanish audio track available in the video's settings (gear icon, Audio track).

## In this video

- [0:00 Same data, three ways](https://youtu.be/XrMbBCwsY1M?t=0)
- [0:50 Before you scrape](https://youtu.be/XrMbBCwsY1M?t=50)
- [1:12 Scraping the page](https://youtu.be/XrMbBCwsY1M?t=72)
- [1:40 The API](https://youtu.be/XrMbBCwsY1M?t=100)
- [2:21 Same numbers?](https://youtu.be/XrMbBCwsY1M?t=141)
- [2:38 When the page changes](https://youtu.be/XrMbBCwsY1M?t=158)
- [3:07 Side by side](https://youtu.be/XrMbBCwsY1M?t=187)
- [3:27 Which should you use](https://youtu.be/XrMbBCwsY1M?t=207)
- [4:07 Next video](https://youtu.be/XrMbBCwsY1M?t=247)

## Same data, three ways

You need data from a website in your spreadsheet. Do you use an API, or do you scrape the page? Today we get the same numbers both ways, plus a third way that most people miss, and we see which one breaks without telling you.

First, the words. An API is a door made for programs: you ask, and the answer comes with names and values. Scraping means downloading a page made for people, and digging the numbers out of its HTML. Same data, very different contract.

**Two ways in**

- API: a door made for programs, answers with names and values
- Scraping: a page made for people, numbers dug out of the HTML
- The API is a promise. The page layout is not.

Our data: the euro reference rates of the European Central Bank. They are published every working day on this page. The bank lets you reuse them if you cite it as the source, and it says they are for information only, not for payments.

*On screen: ecb.europa.eu · euro reference rates, see it at [0:34](https://youtu.be/XrMbBCwsY1M?t=34).*

## Before you scrape

Before scraping any site, two checks. Its terms, which we just read. And its robots file, where the site says what automatic visitors may fetch. The bank's file allows our page and the XML file, and asks for 5 seconds between requests. One request a day is fine. A thousand a minute is not.

```console
$ python check_robots.py
GET https://www.ecb.europa.eu/robots.txt
  HTTP 200 · 35 lines
  Rates page allowed for us: yes
  XML file allowed for us:   yes
  Crawl-delay asked: 5 s
```

## Scraping the page

This is a careful scraper. It finds the table by its Spot column, and each currency by its code, not by its position. And if the page does not look as expected, it stops with a reason instead of guessing.

`scrape_ecb.py`, lines 25 to 45:

```python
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
```

We run it. 119,651 bytes of HTML, 29 currencies, dated 3 December 2026. It works. For now.

```console
$ python scrape_ecb.py
GET https://www.ecb.europa.eu
    /stats/policy_and_exchange_rates/euro_reference_exchange_rates/html/index.en.html
  HTTP 200 · 119,651 bytes of HTML · 0.65 s
  Page saved: salidas/ecb_page_2026-12-03T1535Z.html
  Rate date on the page: 2026-12-03
  Currencies found: 29
  USD 1.0827 | JPY 173.61 | CZK 24.331 | DKK 7.4733
```

## The API

Now the API: Frankfurter, the one from our earlier videos. We ask for the same day, and only the central bank's rates. Each item says, by name, which currency it is and what the rate is. No table to find, nothing to dig out.

`api_rates.py`, lines 7 to 17:

```python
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
```

1,893 bytes of JSON, 30 currencies, same date. One more than the page.

```console
$ python api_rates.py
GET https://api.frankfurter.dev/v2/rates
    ?base=EUR&date=2026-12-03&providers=ecb
  HTTP 200 · 1,893 bytes of JSON · 6.11 s
  Answer saved: salidas/frankfurter_ecb_2026-12-03T1535Z.json
  Rate date in the answer: 2026-12-03
  Currencies: 30
  AUD 1.6363 | BRL 6.0878 | CAD 1.5439 | CHF 0.9187
```

And the third way. Before you scrape, look for a file made for machines. The bank itself publishes these rates as a small XML file: 1,547 bytes. No scraping needed at all.

```console
$ python ecb_feed.py
GET https://www.ecb.europa.eu/stats/eurofxref/eurofxref-daily.xml
  HTTP 200 · 1,547 bytes of XML · 0.40 s
  File saved: salidas/ecb_feed_2026-12-03T1535Z.xml
  Rate date in the file: 2026-12-03
  Currencies: 29
```

## Same numbers?

Do the three agree? A separate script compares every currency, as exact decimals. Page and XML file: 29 of 29 the same. Page and API: 29 of 29 the same. Not a single difference.

```console
$ python compare.py
Rate date: page 2026-12-03 · XML file 2026-12-03 · API 2026-12-03
Currencies on the page: 29
Page vs XML file: same 29 · different 0 · missing 0
Page vs API: same 29 · different 0 · missing 0
```

## When the page changes

Now the real difference. Websites get redesigned. We simulate two changes on our own saved copy. A quick scraper, copied from the browser as first row, third cell. And our careful one. If the rows come in a new order, the quick one returns the wrong number, with no error. If a column is renamed, the quick one crashes with a cryptic error, and the careful one stops and says why. The API answer has none of this problem: fields come by name.

```console
$ python redesign_demo.py
Original page
  Quick scraper (row 1, cell 3):  USD = 1.0827
  Careful scraper (code + Spot):  USD = 1.0827

A. Rows in alphabetical order
  Quick scraper (row 1, cell 3):  USD = 1.6363
  Careful scraper (code + Spot):  USD = 1.0827

B. Column 'Spot' renamed 'Rate'
  Quick scraper (row 1, cell 3):  ERROR StopIteration
  Careful scraper (code + Spot):  STOPPED: no table with a 'Spot' column
```

## Side by side

Side by side. The page: 119,651 bytes and 71 lines of our code. The API: 1,893 bytes and 19 lines. The bank's file: 1,547 bytes and 15 lines.

```console
$ python scorecard.py
Way                      Downloaded     Time   Code lines
Scraping (HTML page)      119,651 B    0.65s           71
API (JSON)                  1,893 B    6.11s           19
ECB file (XML)              1,547 B    0.40s           15
(polite.py, shared by all three, not counted)
```

## Which should you use

So, which one? If there is an official API or file, use it. Scrape only when there is none, only public pages, after reading the terms and robots file, slowly, and with checks that stop when the page changes. Never scrape pages behind a login, or personal data.

**API or scraping?**

- Official API or file? Use it
- Scrape only public pages, after terms and robots.txt
- Go slow, save what you download, check it
- Never behind a login, never personal data

The limits. This is one site and one day. The redesign was a simulation on our own copy, not a real change. This is not legal advice: rules on scraping depend on the site and the country. And Excel can also read web tables with Power Query, which we did not test here.

**What this does not cover**

- One site, one day
- The redesign is simulated on our saved copy
- Not legal advice: rules depend on the site and the country
- Power Query 'From Web' on HTML tables: not tested here

## Next video

If you have not seen it yet, the video where an API keeps a spreadsheet up to date by itself is on screen now. Thanks for watching.

## Download the files

The scripts and small data files used in this video (the data is fictional). Folder: [`files/api-vs-web-scraping/`](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/).

- [api_rates.py](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/api_rates.py)
- [check_robots.py](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/check_robots.py)
- [compare.py](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/compare.py)
- [ecb_feed.py](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/ecb_feed.py)
- [html_table.py](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/html_table.py)
- [naive_scraper.py](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/naive_scraper.py)
- [polite.py](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/polite.py)
- [redesign_demo.py](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/redesign_demo.py)
- [scorecard.py](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/scorecard.py)
- [scrape_ecb.py](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/scrape_ecb.py)
- [outputs/api.txt](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/outputs/api.txt)
- [outputs/compare.txt](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/outputs/compare.txt)
- [outputs/ecb_robots.txt](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/outputs/ecb_robots.txt)
- [outputs/feed.txt](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/outputs/feed.txt)
- [outputs/naive_today.txt](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/outputs/naive_today.txt)
- [outputs/redesign.txt](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/outputs/redesign.txt)
- [outputs/robots.txt](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/outputs/robots.txt)
- [outputs/scorecard.txt](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/outputs/scorecard.txt)
- [outputs/scrape.txt](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/outputs/scrape.txt)
- [outputs/sugerencias_youtube.txt](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/outputs/sugerencias_youtube.txt)
- [outputs/versions.txt](https://ikablocontact.github.io/automate-the-office/files/api-vs-web-scraping/outputs/versions.txt)

## More

- Video: [Web Scraping to Excel vs an API: Same Data, One Breaks Silently](https://youtu.be/XrMbBCwsY1M)
- Channel: [Automate the Office](https://www.youtube.com/@AutomateTheOffice)
- All tutorials: [https://ikablocontact.github.io/automate-the-office/](https://ikablocontact.github.io/automate-the-office/)

*The data in these tutorials is fictional. Every number quoted comes from code that was actually run.*
