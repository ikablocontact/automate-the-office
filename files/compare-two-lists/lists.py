"""Compare two customer lists, one question at a time:  python lists.py 1|2|3|4"""
import sys

import pandas as pd

jan = pd.read_excel("crm_january.xlsx")
feb = pd.read_excel("billing_february.xlsx")
step = sys.argv[1]

if step == "1":                                    # the quick way: compare the IDs exactly as they are
    only_jan = set(jan["Customer ID"]) - set(feb["Customer ID"])
    only_feb = set(feb["Customer ID"]) - set(jan["Customer ID"])
    print("January rows:", len(jan))
    print("February rows:", len(feb))
    print("IDs only in January:", len(only_jan))
    print("IDs only in February:", len(only_feb))
else:
    raw = feb["Customer ID"].copy()
    jan["key"] = jan["Customer ID"].str.strip().str.upper()
    feb["key"] = feb["Customer ID"].str.strip().str.upper()
    if step == "2":                                # clean the key, then look for repeated keys
        print("IDs with extra spaces or lower case:", int((raw != feb["key"]).sum()))
        print("Repeated IDs in February:", int(feb["key"].duplicated().sum()))
        feb = feb.drop_duplicates("key")
        print("February rows after cleaning:", len(feb))
    else:
        feb = feb.drop_duplicates("key")
        both = jan.merge(feb, on="key", how="outer", suffixes=(" Jan", " Feb"), indicator=True)
        gone = both[both["_merge"] == "left_only"]
        new = both[both["_merge"] == "right_only"]
        kept = both[both["_merge"] == "both"]
        if step == "3":                            # who is missing, who is new, who is in both
            print("Only in January (gone):", len(gone), "->", ", ".join(gone["key"]))
            print("Only in February (new):", len(new), "->", ", ".join(new["key"]))
            print("In both lists:", len(kept))
        else:                                      # same customer, different value
            changed = kept[kept["Plan Jan"] != kept["Plan Feb"]]
            print("Same ID, different plan:", len(changed))
            print(changed[["key", "Plan Jan", "Plan Feb"]].to_string(index=False))
            with pd.ExcelWriter("report.xlsx") as xl:
                gone[["key", "Name Jan", "Plan Jan"]].to_excel(xl, sheet_name="Gone", index=False)
                new[["key", "Name Feb", "Plan Feb"]].to_excel(xl, sheet_name="New", index=False)
                changed[["key", "Name Jan", "Plan Jan", "Plan Feb"]].to_excel(xl, sheet_name="Changed", index=False)
            print("Saved report.xlsx with 3 sheets: Gone, New, Changed")
