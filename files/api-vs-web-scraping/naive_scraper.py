"""Web scraping, done the quick way: the position of the dollar rate was copied from the browser
(first row of the table, third cell), like a 'Copy XPath'. Works today. What about tomorrow?"""
import sys

from html_table import tables_of

ROW, CELL = 1, 3          # copied from today's page: first data row, third cell


def dollar_rate(html):
    table = next(t for t in tables_of(html) if any(c["text"] == "Spot" for row in t for c in row))
    data_rows = [row for row in table if not any(c["text"] == "Spot" for c in row)]
    return float(data_rows[ROW - 1][CELL - 1]["text"])


if __name__ == "__main__":
    html = open(sys.argv[1], encoding="utf-8").read()
    print("USD = " + str(dollar_rate(html)))
