"""Side by side: size of each download, time, and lines of code we had to write for each way."""
import json
from pathlib import Path

from polite import SALIDAS


def code_lines(*files):
    """Lines that do something: no blank lines, no comments, no docstrings."""
    count = 0
    for f in files:
        in_doc = False
        for line in Path(f).read_text(encoding="utf-8").splitlines():
            s = line.strip()
            if s.startswith('"""'):
                in_doc = not (in_doc or (s.count('"""') == 2 and len(s) > 3))
                continue
            if in_doc or not s or s.startswith("#"):
                continue
            count += 1
    return count


rows = [("Scraping (HTML page)", "metrics_scrape.json", ("scrape_ecb.py", "html_table.py")),
        ("API (JSON)", "metrics_api.json", ("api_rates.py",)),
        ("ECB file (XML)", "metrics_feed.json", ("ecb_feed.py",))]
print("%-22s %12s %8s %12s" % ("Way", "Downloaded", "Time", "Code lines"))
for name, metrics, files in rows:
    m = json.loads((SALIDAS / metrics).read_text(encoding="utf-8"))
    print("%-22s %12s %7.2fs %12d" % (name, format(m["bytes"], ",") + " B", m["seconds"], code_lines(*files)))
print("(polite.py, shared by all three, not counted)")
