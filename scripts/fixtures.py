# Makes test/fixtures with other libraries, so the tests edit files this one did not write:
#   uv run --no-project --with python-docx --with openpyxl --with python-pptx scripts/fixtures.py
import os
import zipfile

import docx
import openpyxl
import pptx

out = "packages/effect-office/test/fixtures/"

d = docx.Document()
d.sections[0].header.paragraphs[0].text = "Header for {{name}}"
d.add_heading("Existing heading", 1)
p = d.add_paragraph("Dear ")
p.add_run("{{na").bold = True
p.add_run("me")
p.add_run("}}, welcome.")
d.add_paragraph("one", style="List Number")
t = d.add_table(1, 2)
t.cell(0, 0).text = "{{name}}"
t.cell(0, 1).text = "x"
d.save(out + "foreign.docx")

w = openpyxl.Workbook()
s = w.active
s.title = "Sales"
for row in [["Amount", "Region"], [1200, "North"], [980, "South"]]:
    s.append(row)
for cell in (s["A2"], s["A3"]):
    cell.number_format = "#,##0.00"
s["C2"] = "=A2*2"
s["D2"] = openpyxl.worksheet.formula.ArrayFormula("D2:D3", "=A2:A3*2")
w.save(out + "tmp.xlsx")
# openpyxl does not write the calculation chain that Excel does
with zipfile.ZipFile(out + "tmp.xlsx") as a, zipfile.ZipFile(out + "foreign.xlsx", "w", zipfile.ZIP_DEFLATED) as b:
    for name in a.namelist():
        data = a.read(name).decode()
        if name == "[Content_Types].xml":
            data = data.replace(
                "</Types>",
                '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>',
            )
        if name == "xl/_rels/workbook.xml.rels":
            data = data.replace(
                "</Relationships>",
                '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>',
            )
        b.writestr(name, data)
    b.writestr(
        "xl/calcChain.xml",
        '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="C2" i="1"/></calcChain>',
    )

r = pptx.Presentation()
for title in ["One", "Two {{name}}"]:
    slide = r.slides.add_slide(r.slide_layouts[1])
    slide.shapes.title.text = title
    slide.notes_slide.notes_text_frame.text = "Notes for " + title
r.save(out + "foreign.pptx")

os.remove(out + "tmp.xlsx")
