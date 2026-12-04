"""Counts lines of code in the VBA macro and in the Python script with ONE rule:
a line counts if it is not blank and not only a comment (a one-line docstring counts as a comment).
Physical lines: a VBA statement split with " _" counts as two. Attribute, Option, Dim and import lines all count."""
import sys
from pathlib import Path


def count(path, comments):
    total = code = 0
    for line in Path(path).read_text(encoding="utf-8").splitlines():
        total += 1
        s = line.strip()
        if s and not s.startswith(comments):
            code += 1
    return total, code


vba_total, vba = count("HoursReport.bas", ("'",))
py_total, py = count("consolidate.py", ("#", '"""'))
print(f"{'':22}{'All lines':>10}{'Code lines':>12}")
print(f"{'VBA macro (.bas)':22}{vba_total:>10}{vba:>12}")
print(f"{'Python script (.py)':22}{py_total:>10}{py:>12}")
print(f"Ratio (code lines): {vba / py:.1f} to 1")
