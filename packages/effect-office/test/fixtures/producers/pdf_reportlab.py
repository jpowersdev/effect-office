# Produces PDF fixtures with ReportLab. See README.md.
import json
import subprocess
import sys
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet

here = Path(__file__).parent
C = json.loads(subprocess.check_output(["node", "-e", "console.log(JSON.stringify(require('./content.cjs')))"], cwd=here))
out = Path(sys.argv[1])
fonts = Path(sys.argv[2])


def build(file, regular, bold):
    styles = getSampleStyleSheet()
    body = styles["BodyText"].clone("body", fontName=regular)
    head = styles["Heading1"].clone("head", fontName=bold)
    story = [
        Paragraph(C["title"], head),
        Paragraph(C["intro"], body),
        Spacer(1, 12),
    ]
    table = Table([C["header"], *C["rows"]], colWidths=[120, 50, 50, 50, 50, 60])
    table.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, 0), bold),
        ("FONTNAME", (0, 1), (-1, -1), regular),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
    ]))
    story += [table, Spacer(1, 12), Paragraph(C["footer"], body), PageBreak(), Paragraph(C["page2"], body)]
    SimpleDocTemplate(str(file), pagesize=letter, title=C["title"], invariant=1).build(story)


build(out / "reportlab-standard.pdf", "Helvetica", "Helvetica-Bold")
pdfmetrics.registerFont(TTFont("NotoSans", str(fonts / "NotoSans_400Regular.ttf")))
pdfmetrics.registerFont(TTFont("NotoSans-Bold", str(fonts / "NotoSans_700Bold.ttf")))
build(out / "reportlab-ttf.pdf", "NotoSans", "NotoSans-Bold")
