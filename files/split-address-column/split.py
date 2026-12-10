"""Split the Address column of a lead list, two ways:  python split.py quick|fix"""
import sys

import pandas as pd

leads = pd.read_excel("leads_export.xlsx", dtype=str)
way = sys.argv[1]

if way == "quick":                                 # what Text to Columns does with a comma and the General format
    parts = leads["Address"].str.split(",", expand=True)
    parts.columns = ["Street", "City", "ZIP", "Extra"]
    parts = parts.apply(lambda col: col.str.strip())
    parts["ZIP"] = parts["ZIP"].map(lambda z: int(z) if z.isdigit() else z)   # General format turns digit text into a number
    extra = parts["Extra"].notna()
    lost = parts["ZIP"].map(lambda z: isinstance(z, int) and z < 10000)
    print("Rows:", len(leads))
    print("Rows split into 4 parts, not 3:", int(extra.sum()))
    print("ZIPs that lost a leading zero:", int(lost.sum()))
    print("Rows with a wrong city or ZIP:", int((extra | lost).sum()))
    print(parts[["Street", "City", "ZIP"]].iloc[[0, 3, 5]].to_string())
else:                                              # fix: split from the right, keep the ZIP as text
    parts = leads["Address"].str.rsplit(",", n=2, expand=True)
    parts.columns = ["Street", "City", "ZIP"]
    parts = parts.apply(lambda col: col.str.strip())
    clean = pd.concat([leads[["Lead ID", "Company"]], parts], axis=1)
    bad = clean[~clean["ZIP"].str.fullmatch(r"\d{5}")]
    print("Rows:", len(clean))
    print("Rows with 3 parts:", int(parts.notna().all(axis=1).sum()))
    print("ZIPs with 5 digits:", len(clean) - len(bad))
    print("ZIPs that keep a leading zero:", int(clean["ZIP"].str.startswith("0").sum()))
    print("Streets that keep their comma:", int(clean["Street"].str.contains(",").sum()))
    print("Rows flagged for review:", len(bad))
    with pd.ExcelWriter("leads_clean.xlsx") as xl:
        clean.to_excel(xl, sheet_name="Clean", index=False)
        xl.sheets["Clean"].column_dimensions["C"].width = 30
    print("Saved leads_clean.xlsx")
