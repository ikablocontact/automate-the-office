"""Asks the API for today's rates and writes them into price_list.xlsx.
If anything looks wrong it keeps the old rates and marks the sheet as STALE instead of writing bad data."""
import sys
from email.utils import parsedate_to_datetime
from datetime import datetime, timezone

from api_client import ApiError, get_rates
from sheet_tools import CURRENCIES, read_rates, save_raw, write_state


def refresh(xlsx, name_prefix="frankfurter_latest_", **request):
    now = datetime.now(timezone.utc)
    stamp = now.strftime("%Y-%m-%d %H:%M")
    try:
        result = get_rates(**request)
    except ApiError as exc:
        kept, kept_date = read_rates(xlsx)
        write_state(xlsx, None, None, None, "STALE: refresh failed (" + str(exc) +
                    "). Showing the old rates of " + str(kept_date), ok=False)
        print("  FAILED: " + str(exc))
        print("  Rates kept: USD " + str(kept["USD"]) + " | GBP " + str(kept["GBP"]) + " | JPY " + str(kept["JPY"]))
        print("  Sheet marked STALE, rate date still " + str(kept_date))
        return False
    if result["server_date"]:   # the server clock is the reference for "when was this answer given"
        now = parsedate_to_datetime(result["server_date"]).astimezone(timezone.utc)
        stamp = now.strftime("%Y-%m-%d %H:%M")
    saved = save_raw(result, name_prefix + now.strftime("%Y-%m-%dT%H%MZ"))
    write_state(xlsx, result["rates"], result["date"], stamp, "Rates loaded by script · rate date " +
                result["date"] + " · fetched " + stamp + " UTC", ok=True)
    print("  HTTP " + str(result["status"]) + " · " + str(len(result["rates"])) + " rates · rate date " + result["date"])
    print("  Raw answer saved: salidas/" + saved.name)
    print("  Written: " + " | ".join(c + " " + str(result["rates"][c]) for c in CURRENCIES))
    print("  Sheet marked OK, fetched " + stamp + " UTC")
    return True


if __name__ == "__main__":
    xlsx = sys.argv[1] if len(sys.argv) > 1 else "price_list.xlsx"
    print("GET " + "https://api.frankfurter.dev/v2/rates?base=EUR&quotes=USD,GBP,JPY")
    sys.exit(0 if refresh(xlsx) else 1)
