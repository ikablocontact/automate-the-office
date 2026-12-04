# What Is an API? A Spreadsheet That Updates Itself

<div class="video"><iframe src="https://www.youtube-nocookie.com/embed/tFKiQpPDsII" title="What Is an API? A Spreadsheet That Updates Itself" loading="lazy" allow="accelerometer; encrypted-media; picture-in-picture" allowfullscreen></iframe></div>

What is an API, in plain words? We connect a small price list to a free exchange-rate API (Frankfurter, no key needed) with a short Python script, and watch the sheet update itself. The raw answer is saved with its date and time, every converted price is checked by an independent script, and we test three failures: a dead server, an unknown currency and an empty answer. Tested in LibreOffice, not in desktop Excel. The data was captured on 22 October 2026 and is not financial advice.

Watch the video on YouTube: [https://youtu.be/tFKiQpPDsII](https://youtu.be/tFKiQpPDsII). Spanish audio track available in the video's settings (gear icon, Audio track).

## In this video

- [0:00 The problem](https://youtu.be/tFKiQpPDsII?t=0)
- [0:35 What is an API?](https://youtu.be/tFKiQpPDsII?t=35)
- [1:34 The script](https://youtu.be/tFKiQpPDsII?t=94)
- [2:38 When the API fails](https://youtu.be/tFKiQpPDsII?t=158)
- [3:37 Rules and limits](https://youtu.be/tFKiQpPDsII?t=217)
- [4:29 Next video](https://youtu.be/tFKiQpPDsII?t=269)

## The problem

Most spreadsheets are a photograph. The numbers were true when somebody typed them. In this video we connect a sheet to an API, so it can update itself. And we also see what happens when the API fails.

Here is a price list for a fictional shop. The prices are in euros. The other columns convert them with exchange rates. But somebody typed those rates by hand, on 12 October. The dollar rate in that cell is one point one two zero three. Today it is different, and nothing in this sheet tells us.

*On screen: price_list.xlsx · Prices, see it at [0:14](https://youtu.be/tFKiQpPDsII?t=14).*

## What is an API?

So, what is an API? It is a way for one program to ask another program for data. You send a request to a web address. The other side sends back an answer, usually in JSON. That is plain text, with names and values. Some APIs are free, some need a key, and all of them have rules. Today we use a free one that needs no key.

**What an API is**

- A way for a program to ask another program for data
- You send a request to a web address
- The answer usually comes as JSON: plain text
- Some APIs are free, some need a key, all have rules

Our request is just a web address. The first part says where to ask. After the question mark come our questions: start from euros, and give us dollars, pounds and yen. This service is called Frankfurter. Its website says you do not need an API key.

`request_example.txt`, lines 1 to 6:

```text
https://api.frankfurter.dev/v2/rates?base=EUR&quotes=USD,GBP,JPY

address   https://api.frankfurter.dev/v2/rates
question  base=EUR            the money we start from
question  quotes=USD,GBP,JPY  the rates we want
key       none needed
```

This is the real answer, saved on 22 October 2026, at twelve past nine UTC. Each line has a date, a base currency, a quote currency and a rate. On this day, one euro was one point one two three two dollars.

```console
$ python show_response.py
GET https://api.frankfurter.dev/v2/rates?base=EUR&quotes=USD,GBP,JPY
HTTP 200
Answered: Thu, 22 Oct 2026 09:12:19 GMT

{"date": "2026-10-22", "base": "EUR", "quote": "GBP", "rate": 0.83942}
{"date": "2026-10-22", "base": "EUR", "quote": "JPY", "rate": 177.61}
{"date": "2026-10-22", "base": "EUR", "quote": "USD", "rate": 1.1232}
```

## The script

Now the script. It builds the same address and sends the request with the requests library. We give the server ten seconds, because a script must never wait forever. If nobody answers, the script stops with a clear error.

`api_client.py`, lines 12 to 19:

```python
def get_rates(base_url=BASE_URL, quotes=QUOTES, date=None):
    url = base_url + "?base=EUR&quotes=" + ",".join(quotes)
    if date:
        url += "&date=" + date
    try:
        resp = requests.get(url, timeout=10)
    except requests.RequestException as exc:
        raise ApiError("no answer (" + type(exc).__name__ + ")")
```

We run it. The server answers that all is well, and sends three rates. The script writes them into the sheet. It also saves the raw answer in a file, with the date and time. That way we can always check what the server really said.

```console
$ python refresh_sheet.py
GET https://api.frankfurter.dev/v2/rates?base=EUR&quotes=USD,GBP,JPY
  HTTP 200 · 3 rates · rate date 2026-10-22
  Raw answer saved: salidas/frankfurter_latest_2026-10-22T0912Z.json
  Written: USD 1.1232 | GBP 0.83942 | JPY 177.61
  Sheet marked OK, fetched 2026-10-22 09:12 UTC
```

And the sheet has changed by itself. The banner is green. The rates have today's date. And the formulas recalculated every price. The lamp, 21 euros 50, is now 24 dollars 15.

*On screen: price_list.xlsx · Prices, see it at [2:06](https://youtu.be/tFKiQpPDsII?t=126).*

As always, we check the check. A separate script reads the saved answer with plain Python. It multiplies every price by every rate, and compares the result with the sheet. 18 prices compared, and all 18 are the same.

```console
$ python verify.py
Example: Desk Lamp 21.50 EUR = 24.15 USD
Raw answer used:      frankfurter_latest_2026-10-22T0912Z.json
Rates in sheet match raw answer: yes
Prices compared:      18
Same price:           18
Different:            0
MATCH
```

## When the API fails

Now the part most tutorials skip. APIs fail. So the script checks the answer before it trusts it. Is the status right? Is the answer empty? Are all the rates there, and bigger than zero? If something is wrong, it raises an error, and nothing is written.

`api_client.py`, lines 20 to 31:

```python
    if resp.status_code != 200:
        raise ApiError("HTTP " + str(resp.status_code) + " " + resp.text.strip()[:60])
    try:
        data = resp.json()
    except ValueError:
        raise ApiError("the answer is not valid JSON")
    if not data:
        raise ApiError("HTTP 200 but the answer is empty: no rates")
    rates = {row["quote"]: row["rate"] for row in data}
    missing = [q for q in quotes if q not in rates]
    if missing or any(r <= 0 for r in rates.values()):
        raise ApiError("incomplete or invalid rates")
```

We test three failures. First, a dead address, where no server answers. Second, an unknown currency, which the live API refuses. Third, a date from the year 1900. The live API answers with an empty list. The server says all is well, and the answer is still useless. In all three cases, the script keeps the old rates.

```console
$ python failure_demo.py
1. Server not reachable (dead address 127.0.0.1:9)
  FAILED: no answer (ConnectionError)
  Rates kept: USD 1.1232 | GBP 0.83942 | JPY 177.61
  Sheet marked STALE, rate date still 2026-10-22

2. Unknown currency XXX (the live API refuses it)
  FAILED: HTTP 422 {"status":422,"message":"invalid currency: XXX"}
  Rates kept: USD 1.1232 | GBP 0.83942 | JPY 177.61
  Sheet marked STALE, rate date still 2026-10-22

3. Date 1900-01-01: the live API answers with an empty list
  FAILED: HTTP 200 but the answer is empty: no rates
  Rates kept: USD 1.1232 | GBP 0.83942 | JPY 177.61
  Sheet marked STALE, rate date still 2026-10-22
```

This is the sheet after a failure. The prices are the old ones, but now the sheet says so. A yellow banner says stale, and gives the reason. An old number that tells you it is old is safer than a wrong number that looks fine.

*On screen: price_list.xlsx · Prices (after a failed refresh), see it at [3:21](https://youtu.be/tFKiQpPDsII?t=201).*

## Rules and limits

A few rules before you use any API. Read its terms. For this one, the website says it is free, with no key, and that requests are rate limited, so do not call it in a loop. Many other APIs need a secret key. Never show a key in a video, or put it in a file you share. And APIs change: the older version of this one is deprecated, so we used the new one.

**Before you use an API**

- Read its terms of use
- Free does not mean unlimited: do not call it in a loop
- Never show or share a secret API key
- Old versions get retired: check the documentation

The limits. We ran everything in LibreOffice, not in desktop Excel. Excel has its own tools to read an API, such as Power Query, but we did not test them here. These rates are from 22 October 2026. They will not match today's rates. They are not financial advice, and not for real payments. And this script runs when you run it. To make it automatic, you need to schedule it, and we did not do that here.

**What this does not cover**

- Tested in LibreOffice, not in desktop Excel
- Power Query can also read APIs: not tested here
- Rates are from 2026-10-22: not financial advice
- The script runs when you run it: scheduling not shown

## Next video

Next time, an Excel date format that will not change. We fix text dates for good.

## Download the files

The scripts and small data files used in this video (the data is fictional). Folder: [`files/api-spreadsheet/`](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/).

- [api_client.py](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/api_client.py)
- [build_case.py](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/build_case.py)
- [failure_demo.py](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/failure_demo.py)
- [price_list.xlsx](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/price_list.xlsx)
- [price_list_before.xlsx](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/price_list_before.xlsx)
- [price_list_stale.xlsx](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/price_list_stale.xlsx)
- [recalc.py](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/recalc.py)
- [refresh_sheet.py](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/refresh_sheet.py)
- [request_example.txt](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/request_example.txt)
- [run_case.sh](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/run_case.sh)
- [sheet_tools.py](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/sheet_tools.py)
- [show_response.py](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/show_response.py)
- [verify.py](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/verify.py)
- [outputs/fallos.txt](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/outputs/fallos.txt)
- [outputs/frankfurter_latest_2026-10-22T0912Z.meta.txt](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/outputs/frankfurter_latest_2026-10-22T0912Z.meta.txt)
- [outputs/frankfurter_typed_by_hand_2026-10-12.meta.txt](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/outputs/frankfurter_typed_by_hand_2026-10-12.meta.txt)
- [outputs/refresh.txt](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/outputs/refresh.txt)
- [outputs/respuesta.txt](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/outputs/respuesta.txt)
- [outputs/verificacion.txt](https://ikablocontact.github.io/automate-the-office/files/api-spreadsheet/outputs/verificacion.txt)

## More

- Video: [What Is an API? A Spreadsheet That Updates Itself](https://youtu.be/tFKiQpPDsII)
- Channel: [Automate the Office](https://www.youtube.com/@AutomateTheOffice)
- All tutorials: [https://ikablocontact.github.io/automate-the-office/](https://ikablocontact.github.io/automate-the-office/)

*The data in these tutorials is fictional. Every number quoted comes from code that was actually run.*
