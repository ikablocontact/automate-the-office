"""Prints the saved raw API answer (the file is exactly what the server sent), pretty-printed for reading."""
import json

from sheet_tools import latest_raw

path = latest_raw()
meta = path.with_suffix(".meta.txt").read_text(encoding="utf-8").splitlines()
for line in meta:
    print(line[:78])
print()
for row in json.loads(path.read_text(encoding="utf-8")):
    print(json.dumps(row))
