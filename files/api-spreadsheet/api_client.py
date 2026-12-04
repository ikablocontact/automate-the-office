"""Small client for the Frankfurter exchange-rate API (public, no key needed)."""
import requests

BASE_URL = "https://api.frankfurter.dev/v2/rates"
QUOTES = ["USD", "GBP", "JPY"]


class ApiError(Exception):
    """Any reason why we cannot trust the answer."""


def get_rates(base_url=BASE_URL, quotes=QUOTES, date=None):
    url = base_url + "?base=EUR&quotes=" + ",".join(quotes)
    if date:
        url += "&date=" + date
    try:
        resp = requests.get(url, timeout=10)
    except requests.RequestException as exc:
        raise ApiError("no answer (" + type(exc).__name__ + ")")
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
    return {"url": url, "status": resp.status_code, "raw": resp.text,
            "server_date": resp.headers.get("Date", ""), "date": data[0]["date"], "rates": rates}
