// Produces XLSX, DOCX and PPTX fixtures with Apache POI. See README.md.
// Usage: java -cp '<poi jars>/*' Poi.java <produced dir>
import java.io.FileOutputStream;
import java.nio.file.Path;
import java.time.LocalDateTime;
import org.apache.poi.common.usermodel.HyperlinkType;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xslf.usermodel.*;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFRichTextString;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xwpf.usermodel.*;

public class Poi {
  static final String[] HEADER = {"Employee ID", "Name", "Hire Date", "Hourly Rate", "Active", "Notes"};
  static final Object[][] PEOPLE = {
    {"00123", "José Núñez", LocalDateTime.of(2024, 1, 15, 0, 0), 42.5, true, "Line one\nLine two"},
    {"00124", "Zoë Müller", LocalDateTime.of(2023, 11, 30, 8, 30), 38.25, false, null},
    {"00125", "Ana O’Brien", LocalDateTime.of(1999, 12, 31, 0, 0), 0.125, true, null},
  };
  static final String[] DATE_FORMATS = {"mm/dd/yyyy", "yyyy-mm-dd hh:mm", "mm/dd/yyyy"};
  static final String[] RATE_FORMATS = {"#,##0.00", "#,##0.00", "0.0%"};

  static void fill(Workbook wb, boolean streaming) {
    CreationHelper helper = wb.getCreationHelper();
    Sheet ws = wb.createSheet("Setup");
    Row head = ws.createRow(0);
    for (int i = 0; i < HEADER.length; i++) head.createCell(i).setCellValue(HEADER[i]);
    for (int r = 0; r < PEOPLE.length; r++) {
      Object[] p = PEOPLE[r];
      Row row = ws.createRow(r + 1);
      row.createCell(0).setCellValue((String) p[0]);
      row.createCell(1).setCellValue((String) p[1]);
      Cell hired = row.createCell(2);
      hired.setCellValue((LocalDateTime) p[2]);
      CellStyle dateStyle = wb.createCellStyle();
      dateStyle.setDataFormat(helper.createDataFormat().getFormat(DATE_FORMATS[r]));
      hired.setCellStyle(dateStyle);
      Cell rate = row.createCell(3);
      rate.setCellValue((Double) p[3]);
      CellStyle rateStyle = wb.createCellStyle();
      rateStyle.setDataFormat(helper.createDataFormat().getFormat(RATE_FORMATS[r]));
      rate.setCellStyle(rateStyle);
      row.createCell(4).setCellValue((Boolean) p[4]);
      if (r == 1) {
        XSSFRichTextString rich = new XSSFRichTextString("Bold and italic");
        Font bold = wb.createFont();
        bold.setBold(true);
        Font italic = wb.createFont();
        italic.setItalic(true);
        rich.applyFont(0, 4, bold);
        rich.applyFont(9, 15, italic);
        row.createCell(5).setCellValue(rich);
      } else if (p[5] != null) {
        row.createCell(5).setCellValue((String) p[5]);
      }
    }
    Row total = ws.createRow(5);
    total.createCell(0).setCellValue("Total");
    total.createCell(3).setCellFormula("SUM(D2:D4)");
    total.createCell(4).setCellFormula("1/0");
    Row merged = ws.createRow(7);
    merged.createCell(0).setCellValue("Merged heading");
    ws.addMergedRegion(CellRangeAddress.valueOf("A8:C8"));
    Cell link = ws.createRow(9).createCell(1);
    link.setCellValue("Docs");
    Hyperlink hyperlink = helper.createHyperlink(HyperlinkType.URL);
    hyperlink.setAddress("https://example.com/docs");
    link.setHyperlink(hyperlink);
    if (!streaming) {
      Drawing<?> drawing = ws.createDrawingPatriarch();
      ClientAnchor anchor = helper.createClientAnchor();
      anchor.setRow1(1);
      anchor.setCol1(1);
      Comment comment = drawing.createCellComment(anchor);
      comment.setString(helper.createRichTextString("Check hire date"));
      comment.setAuthor("HR");
      ws.getRow(1).getCell(1).setCellComment(comment);
    }
    ws.createFreezePane(0, 1);
    Sheet second = wb.createSheet("Q1 & Q2 'data' €");
    Row first = second.createRow(0);
    first.createCell(0).setCellValue(1);
    first.createCell(1).setCellValue(2.5);
    second.createRow(99).createCell(25).setCellValue("far");
    Sheet hidden = wb.createSheet("Lookup");
    hidden.createRow(0).createCell(0).setCellValue("RN");
    hidden.createRow(1).createCell(0).setCellValue("LPN");
    wb.setSheetHidden(2, true);
  }

  static void docx(Path file) throws Exception {
    try (XWPFDocument doc = new XWPFDocument()) {
      XWPFParagraph title = doc.createParagraph();
      title.setStyle("Title");
      title.createRun().setText("Services Agreement — Unit 4B");
      XWPFParagraph intro = doc.createParagraph();
      XWPFRun plain = intro.createRun();
      plain.setText("This “agreement” is made between ");
      XWPFRun bold = intro.createRun();
      bold.setBold(true);
      bold.setText("José Núñez");
      intro.createRun().setText(" and the affiliated office.");
      XWPFParagraph broken = doc.createParagraph();
      XWPFRun lines = broken.createRun();
      lines.setText("First line");
      lines.addBreak();
      lines.setText("Second line");
      lines.addTab();
      lines.setText("after a tab");
      XWPFTable table = doc.createTable(3, 2);
      String[][] cells = {{"Role", "Rate"}, {"RN", "42.50"}, {"LPN", "38.25"}};
      for (int r = 0; r < 3; r++) for (int c = 0; c < 2; c++) table.getRow(r).getCell(c).setText(cells[r][c]);
      doc.createParagraph().createRun().setText("Signed: Zoë Müller");
      try (FileOutputStream out = new FileOutputStream(file.toFile())) {
        doc.write(out);
      }
    }
  }

  static void pptx(Path file) throws Exception {
    try (XMLSlideShow show = new XMLSlideShow()) {
      XSLFSlideMaster master = show.getSlideMasters().get(0);
      XSLFSlide first = show.createSlide(master.getLayout(SlideLayout.TITLE));
      first.getPlaceholder(0).setText("Quarterly Review — Unit 4B");
      first.getPlaceholder(1).setText("Prepared for José Núñez");
      XSLFSlide second = show.createSlide(master.getLayout(SlideLayout.TITLE_AND_CONTENT));
      second.getPlaceholder(0).setText("Staffing “highlights”");
      XSLFTextShape body = second.getPlaceholder(1);
      body.clearText();
      body.addNewTextParagraph().addNewTextRun().setText("Overtime down 12%");
      body.addNewTextParagraph().addNewTextRun().setText("Zoë Müller joined as LPN");
      XSLFTable table = second.createTable(2, 2);
      table.setAnchor(new java.awt.Rectangle(50, 300, 400, 80));
      String[][] cells = {{"Role", "Hours"}, {"RN", "108.5"}};
      for (int r = 0; r < 2; r++) for (int c = 0; c < 2; c++) table.getCell(r, c).setText(cells[r][c]);
      second.getNotes();
      XSLFNotes notes = show.getNotesSlide(second);
      for (XSLFTextShape shape : notes.getPlaceholders()) {
        if (shape.getTextType() == org.apache.poi.sl.usermodel.Placeholder.BODY) shape.setText("Mention the new hires.");
      }
      try (FileOutputStream out = new FileOutputStream(file.toFile())) {
        show.write(out);
      }
    }
  }

  public static void main(String[] args) throws Exception {
    Path out = Path.of(args[0]);
    try (XSSFWorkbook wb = new XSSFWorkbook()) {
      fill(wb, false);
      try (FileOutputStream file = new FileOutputStream(out.resolve("xlsx/poi.xlsx").toFile())) {
        wb.write(file);
      }
    }
    try (SXSSFWorkbook wb = new SXSSFWorkbook(10)) {
      fill(wb, true);
      try (FileOutputStream file = new FileOutputStream(out.resolve("xlsx/poi-streaming.xlsx").toFile())) {
        wb.write(file);
      }
    }
    docx(out.resolve("docx/poi.docx"));
    pptx(out.resolve("pptx/poi.pptx"));
  }
}
