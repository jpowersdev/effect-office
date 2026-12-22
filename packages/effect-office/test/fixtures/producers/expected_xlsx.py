# Writes <name>.expected.json for each produced workbook, as openpyxl reads it. See README.md.
import datetime
import json
import sys
from pathlib import Path

import openpyxl

# Excel's 1900 date system puts serial 0, which time-only cells sit on, at "January 0, 1900".
TIME_DAY = datetime.datetime(1899, 12, 31)


def value(v):
    if isinstance(v, dict):
        return v
    if v is None or isinstance(v, (bool, int, float, str)):
        return v
    if isinstance(v, datetime.datetime):
        return {"date": v.strftime("%Y-%m-%dT%H:%M:%S.000Z")}
    if isinstance(v, datetime.date):
        return {"date": v.strftime("%Y-%m-%dT00:00:00.000Z")}
    if isinstance(v, datetime.time):
        return value(datetime.datetime.combine(TIME_DAY.date(), v))
    if isinstance(v, datetime.timedelta):
        return value(TIME_DAY + v)
    return str(v)


def read(file):
    formulas = openpyxl.load_workbook(file, rich_text=False)
    cached = openpyxl.load_workbook(file, data_only=True)
    sheets = []
    for ws in formulas.worksheets:
        values = cached[ws.title]
        cells = []
        for row in ws.iter_rows():
            for c in row:
                formula = c.value[1:] if isinstance(c.value, str) and c.data_type == "f" else None
                v = values[c.coordinate].value
                if isinstance(v, str) and v.startswith("#") and v.endswith(("!", "?", "A")):
                    v = {"error": v}
                if v is None and formula is None:
                    continue
                cells.append([c.coordinate, value(v), formula])
        sheets.append({
            "name": ws.title,
            "cells": cells,
            "merged": sorted(str(r) for r in ws.merged_cells.ranges),
            "hyperlinks": sorted([c.coordinate, c.hyperlink.target] for row in ws.iter_rows() for c in row if c.hyperlink),
            "comments": sorted([c.coordinate, c.comment.author, c.comment.text] for row in ws.iter_rows() for c in row if c.comment),
        })
    return {"sheets": sheets}


for file in sorted(Path(sys.argv[1]).glob("*.xlsx")):
    target = file.with_suffix(".expected.json")
    target.write_text(json.dumps(read(file), ensure_ascii=False, indent=2) + "\n")
