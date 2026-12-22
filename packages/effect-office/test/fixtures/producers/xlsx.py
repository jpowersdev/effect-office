# Produces XLSX fixtures with openpyxl and XlsxWriter. See README.md.
import datetime
import sys
from pathlib import Path

import openpyxl
import xlsxwriter
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.comments import Comment

out = Path(sys.argv[1])
UTC = datetime.timezone.utc
header = ["Employee ID", "Name", "Hire Date", "Hourly Rate", "Active", "Notes"]
people = [
    ("00123", "José Núñez", datetime.datetime(2024, 1, 15), 42.5, True, "Line one\nLine two"),
    ("00124", "Zoë Müller", datetime.datetime(2023, 11, 30, 8, 30), 38.25, False, "Bold and italic"),
    ("00125", "Ana O’Brien", datetime.datetime(1999, 12, 31), 0.125, True, None),
]
date_formats = ["mm/dd/yyyy", "yyyy-mm-dd hh:mm", "mm/dd/yyyy"]
rate_formats = ["#,##0.00", "#,##0.00", "0.0%"]


def with_openpyxl(file):
    wb = openpyxl.Workbook()
    wb.properties.created = datetime.datetime(2000, 1, 1)
    wb.properties.modified = datetime.datetime(2000, 1, 1)
    ws = wb.active
    ws.title = "Setup"
    ws.append(header)
    for i, (pid, name, hired, rate, active, notes) in enumerate(people):
        r = i + 2
        ws.cell(r, 1, pid)
        ws.cell(r, 2, name)
        ws.cell(r, 3, hired).number_format = date_formats[i]
        ws.cell(r, 4, rate).number_format = rate_formats[i]
        ws.cell(r, 5, active)
        if i == 1:
            ws.cell(r, 6).value = CellRichText(
                [TextBlock(InlineFont(b=True), "Bold"), " and ", TextBlock(InlineFont(i=True), "italic")]
            )
        elif notes is not None:
            ws.cell(r, 6, notes)
    ws["A6"] = "Total"
    ws["D6"] = "=SUM(D2:D4)"
    ws["E6"] = "=1/0"
    ws["F6"] = datetime.time(8, 30)
    ws["F6"].number_format = "h:mm"
    ws.merge_cells("A8:C8")
    ws["A8"] = "Merged heading"
    ws["B10"] = "Docs"
    ws["B10"].hyperlink = "https://example.com/docs"
    ws["B2"].comment = Comment("Check hire date", "HR")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:F4"
    second = wb.create_sheet("Q1 & Q2 'data' €")
    second["A1"] = 1
    second["B1"] = 2.5
    second["Z100"] = "far"
    hidden = wb.create_sheet("Lookup")
    hidden["A1"] = "RN"
    hidden["A2"] = "LPN"
    hidden.sheet_state = "hidden"
    wb.save(file)


def with_xlsxwriter(file):
    wb = xlsxwriter.Workbook(str(file), {"strings_to_numbers": False})
    wb.set_properties({"created": datetime.datetime(2000, 1, 1)})
    ws = wb.add_worksheet("Setup")
    bold = wb.add_format({"bold": True})
    italic = wb.add_format({"italic": True})
    wrap = wb.add_format({"text_wrap": True})
    ws.write_row(0, 0, header, bold)
    for i, (pid, name, hired, rate, active, notes) in enumerate(people):
        r = i + 1
        ws.write_string(r, 0, pid)
        ws.write_string(r, 1, name)
        ws.write_datetime(r, 2, hired, wb.add_format({"num_format": date_formats[i]}))
        ws.write_number(r, 3, rate, wb.add_format({"num_format": rate_formats[i]}))
        ws.write_boolean(r, 4, active)
        if i == 1:
            ws.write_rich_string(r, 5, bold, "Bold", " and ", italic, "italic")
        elif notes is not None:
            ws.write_string(r, 5, notes, wrap)
    ws.write_string("A6", "Total")
    ws.write_formula("D6", "=SUM(D2:D4)", None, 80.875)
    ws.write_formula("E6", "=1/0", None, "#DIV/0!")
    ws.write_datetime("F6", datetime.time(8, 30), wb.add_format({"num_format": "h:mm"}))
    ws.merge_range("A8:C8", "Merged heading")
    ws.write_url("B10", "https://example.com/docs", string="Docs")
    ws.write_comment("B2", "Check hire date", {"author": "HR"})
    ws.freeze_panes(1, 0)
    ws.autofilter("A1:F4")
    second = wb.add_worksheet("Q1 & Q2 'data' €")
    second.write_number("A1", 1)
    second.write_number("B1", 2.5)
    second.write_string("Z100", "far")
    hidden = wb.add_worksheet("Lookup")
    hidden.write_string("A1", "RN")
    hidden.write_string("A2", "LPN")
    hidden.hide()
    wb.close()


with_openpyxl(out / "openpyxl.xlsx")
with_xlsxwriter(out / "xlsxwriter.xlsx")
