// Writes the parts the way the Open XML SDK's own samples do: elements carry the SDK's
// default prefixes (x:, w:), plain text uses t="str", and one cell is an inline string.
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using W = DocumentFormat.OpenXml.Wordprocessing;

var dir = args[0];

Cell Text(string reference, string text) =>
    new Cell { CellReference = reference, DataType = CellValues.String, CellValue = new CellValue(text) };
Cell Number(string reference, double value, uint? style = null) =>
    new Cell { CellReference = reference, CellValue = new CellValue(value), StyleIndex = style };

using (var doc = SpreadsheetDocument.Create(Path.Combine(dir, "xlsx", "openxml-sdk.xlsx"), SpreadsheetDocumentType.Workbook))
{
    var workbookPart = doc.AddWorkbookPart();
    workbookPart.Workbook = new Workbook();
    var styles = workbookPart.AddNewPart<WorkbookStylesPart>();
    styles.Stylesheet = new Stylesheet(
        new NumberingFormats(new NumberingFormat { NumberFormatId = 164, FormatCode = "mm/dd/yyyy" }) { Count = 1 },
        new Fonts(new Font()) { Count = 1 },
        new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }), new Fill(new PatternFill { PatternType = PatternValues.Gray125 })) { Count = 2 },
        new Borders(new Border()) { Count = 1 },
        new CellFormats(new CellFormat(), new CellFormat { NumberFormatId = 164, ApplyNumberFormat = true }) { Count = 2 });
    var sheetPart = workbookPart.AddNewPart<WorksheetPart>();
    var data = new SheetData(
        new Row(Text("A1", "Employee ID"), Text("B1", "Name"), Text("C1", "Hire Date"), Text("D1", "Hourly Rate"), Text("E1", "Active")) { RowIndex = 1 },
        new Row(Text("A2", "00123"), Text("B2", "José Núñez"), Number("C2", 45306, 1), Number("D2", 42.5),
            new Cell { CellReference = "E2", DataType = CellValues.Boolean, CellValue = new CellValue("1") }) { RowIndex = 2 },
        new Row(
            new Cell { CellReference = "A3", DataType = CellValues.InlineString, InlineString = new InlineString(new Text("00124")) },
            Text("B3", "Zoë Müller"), Number("C3", 45260, 1), Number("D3", 38.25),
            new Cell { CellReference = "E3", DataType = CellValues.Boolean, CellValue = new CellValue("0") }) { RowIndex = 3 },
        new Row(Text("A5", "Total"), new Cell { CellReference = "D5", CellFormula = new CellFormula("SUM(D2:D3)"), CellValue = new CellValue(80.75) }) { RowIndex = 5 });
    sheetPart.Worksheet = new Worksheet(data, new MergeCells(new MergeCell { Reference = "A7:C7" }) { Count = 1 });
    data.AppendChild(new Row(Text("A7", "Merged heading")) { RowIndex = 7 });
    workbookPart.Workbook.AppendChild(new Sheets(new Sheet { Id = workbookPart.GetIdOfPart(sheetPart), SheetId = 1, Name = "Setup" }));
}

using (var doc = WordprocessingDocument.Create(Path.Combine(dir, "docx", "openxml-sdk.docx"), WordprocessingDocumentType.Document))
{
    var main = doc.AddMainDocumentPart();
    W.Paragraph Para(params OpenXmlElement[] runs) => new(runs);
    W.Run Run(string text, bool bold = false) =>
        new(bold ? new W.RunProperties(new W.Bold()) : new W.RunProperties(), new W.Text(text) { Space = SpaceProcessingModeValues.Preserve });
    main.Document = new W.Document(new W.Body(
        Para(Run("Services Agreement — Unit 4B", bold: true)),
        Para(Run("This “agreement” is made between "), Run("José Núñez", bold: true), Run(" and the affiliated office.")),
        Para(new W.Run(new W.Text("First line"), new W.Break(), new W.Text("Second line"), new W.TabChar(), new W.Text("after a tab"))),
        new W.Table(
            new W.TableRow(new W.TableCell(Para(Run("Role"))), new W.TableCell(Para(Run("Rate")))),
            new W.TableRow(new W.TableCell(Para(Run("RN"))), new W.TableCell(Para(Run("42.50"))))),
        Para(Run("Signed: Zoë Müller"))));
}
