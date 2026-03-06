# -*- coding: utf-8 -*-
import sys
sys.path.insert(0, ".")
from parse_deed_pdf import parse_land_deed_pdf_to_rows

rows = parse_land_deed_pdf_to_rows(r"data\종암9구역-복사.pdf")
with open(r"data\land_parse_result.txt", "w", encoding="utf-8") as f:
    f.write("Total rows: %d\n\n" % len(rows))
    for i, r in enumerate(rows):
        f.write("%d | %s | %s | %s | %s | %s\n" % (
            i + 1,
            r.get("raw_parcel", ""),
            (r.get("location") or "")[:40],
            r.get("land_area_m2", ""),
            r.get("owner_name", ""),
            r.get("share", ""),
        ))
print("Wrote data/land_parse_result.txt, rows=", len(rows))
