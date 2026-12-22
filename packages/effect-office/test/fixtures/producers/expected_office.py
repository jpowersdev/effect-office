# Writes expected output for produced PPTX, ODS and ODP files, as python-pptx, pandas
# and odfpy read them. See README.md.
import datetime
import json
import sys
from pathlib import Path

import pandas
from odf import teletype
from odf.draw import Page
from odf.opendocument import load
from odf.presentation import Notes
from odf.text import P
from pptx import Presentation

root = Path(sys.argv[1])


def shape_text(shape):
    if shape.shape_type == 6:  # group
        return [t for s in shape.shapes for t in shape_text(s)]
    if shape.has_text_frame:
        return [p.text for p in shape.text_frame.paragraphs]
    if getattr(shape, "has_table", False) and shape.has_table:
        return [p.text for row in shape.table.rows for cell in row.cells for p in cell.text_frame.paragraphs]
    return []


def pptx(file):
    slides = []
    for slide in Presentation(file).slides:
        text = [t for shape in slide.shapes for t in shape_text(shape)]
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else None
        slides.append({"text": "\n".join(text), "notes": notes})
    return slides


def odp(file):
    slides = []
    for page in load(file).getElementsByType(Page):
        notes = page.getElementsByType(Notes)
        note_paragraphs = {id(p) for n in notes for p in n.getElementsByType(P)}
        text = [teletype.extractText(p) for p in page.getElementsByType(P) if id(p) not in note_paragraphs]
        note_text = "\n".join(teletype.extractText(p) for n in notes for p in n.getElementsByType(P))
        slides.append({"text": "\n".join(text), "notes": note_text or None})
    return slides


def cell(v):
    if v is None or (isinstance(v, float) and v != v):
        return None
    if isinstance(v, (pandas.Timestamp, datetime.datetime)):
        return {"date": v.strftime("%Y-%m-%dT%H:%M:%S.000Z")}
    if isinstance(v, datetime.time):
        return {"time": v.strftime("%H:%M:%S")}
    if hasattr(v, "item"):
        return v.item()
    return v


def ods(file):
    sheets = pandas.read_excel(file, engine="odf", sheet_name=None, header=None)
    return [
        {"name": name, "rows": [[cell(v) for v in row] for row in frame.astype(object).values.tolist()]}
        for name, frame in sheets.items()
    ]


def write(file, data):
    file.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n")


for f in sorted((root / "pptx").glob("*.pptx")):
    write(f.with_suffix(".expected.json"), pptx(f))
for f in sorted((root / "odf").glob("*.odp")):
    write(f.with_suffix(".expected.json"), odp(f))
for f in sorted((root / "odf").glob("*.ods")):
    write(f.with_suffix(".expected.json"), ods(f))
