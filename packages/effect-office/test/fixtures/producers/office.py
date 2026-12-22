# Produces DOCX and PPTX fixtures with python-docx and python-pptx. See README.md.
import sys
from pathlib import Path

import docx
from pptx import Presentation
from pptx.util import Inches

out = Path(sys.argv[1])

d = docx.Document()
d.core_properties.title = "Services Agreement — Unit 4B"
d.add_heading("Services Agreement — Unit 4B", 0)
p = d.add_paragraph("This “agreement” is made between ")
p.add_run("José Núñez").bold = True
p.add_run(" and the affiliated office.")
p = d.add_paragraph()
r = p.add_run("First line")
r.add_break()
r.add_text("Second line")
r.add_tab()
r.add_text("after a tab")
t = d.add_table(rows=3, cols=2)
for i, row in enumerate([["Role", "Rate"], ["RN", "42.50"], ["LPN", "38.25"]]):
    for j, text in enumerate(row):
        t.cell(i, j).text = text
d.add_paragraph("Overtime is flagged at 40 hours", style="List Bullet")
d.add_paragraph("Café credits are shown in €", style="List Bullet")
d.sections[0].header.paragraphs[0].text = "Confidential header"
d.add_paragraph("Signed: Zoë Müller")
d.save(out / "docx" / "python-docx.docx")

prs = Presentation()
s = prs.slides.add_slide(prs.slide_layouts[0])
s.shapes.title.text = "Quarterly Review — Unit 4B"
s.placeholders[1].text = "Prepared for José Núñez"
s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = "Staffing “highlights”"
body = s.placeholders[1].text_frame
body.text = "Overtime down 12%"
body.add_paragraph().text = "Zoë Müller joined as LPN"
table = s.shapes.add_table(2, 2, Inches(1), Inches(5), Inches(4), Inches(1)).table
for i, row in enumerate([["Role", "Hours"], ["RN", "108.5"]]):
    for j, text in enumerate(row):
        table.cell(i, j).text = text
s.notes_slide.notes_text_frame.text = "Mention the new hires."
prs.save(out / "pptx" / "python-pptx.pptx")
