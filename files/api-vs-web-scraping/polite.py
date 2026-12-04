"""Shared settings: every request says who it is, waits at most 15 s, and is timed."""
import os
import time
from email.utils import parsedate_to_datetime
from datetime import timezone
from pathlib import Path

import requests

ECB = os.environ.get("ECB_BASE", "https://www.ecb.europa.eu")
PAGE_URL = ECB + "/stats/policy_and_exchange_rates/euro_reference_exchange_rates/html/index.en.html"
FEED_URL = ECB + "/stats/eurofxref/eurofxref-daily.xml"
API_URL = os.environ.get("API_BASE", "https://api.frankfurter.dev") + "/v2/rates"
HEADERS = {"User-Agent": "excel-tutorial-demo/1.0 (one request per run)"}
SALIDAS = Path(__file__).resolve().parent / "salidas"


def fetch(url):
    start = time.perf_counter()
    resp = requests.get(url, headers=HEADERS, timeout=15)
    seconds = time.perf_counter() - start
    return resp, seconds


def stamp(resp):
    """The server's clock says when the answer was given (UTC)."""
    date = resp.headers.get("Date")
    if not date:
        return time.strftime("%Y-%m-%dT%H%MZ", time.gmtime())
    return parsedate_to_datetime(date).astimezone(timezone.utc).strftime("%Y-%m-%dT%H%MZ")


def save(name, text):
    SALIDAS.mkdir(exist_ok=True)
    path = SALIDAS / name
    path.write_text(text, encoding="utf-8")
    return path


def latest(pattern):
    files = sorted(SALIDAS.glob(pattern))
    if not files:
        raise SystemExit("No saved file " + pattern + " yet")
    return files[-1]
