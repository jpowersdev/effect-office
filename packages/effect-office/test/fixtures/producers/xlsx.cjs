// Produces XLSX fixtures with JavaScript spreadsheet writers. See README.md.
const path = require("node:path")
const { workbook: W } = require("./content.cjs")

const out = process.argv[2]

const exceljs = async (file) => {
  const ExcelJS = require("exceljs")
  const wb = new ExcelJS.Workbook()
  wb.created = new Date(0)
  wb.modified = new Date(0)
  const ws = wb.addWorksheet("Setup", { views: [{ state: "frozen", ySplit: 1 }] })
  ws.addRow(W.header).font = { bold: true }
  W.people.forEach((p, i) => {
    const row = ws.getRow(i + 2)
    row.getCell(1).value = p.id
    row.getCell(2).value = p.name
    row.getCell(3).value = p.hired
    row.getCell(3).numFmt = i === 1 ? "yyyy-mm-dd hh:mm" : "mm/dd/yyyy"
    row.getCell(4).value = p.rate
    row.getCell(4).numFmt = i === 2 ? "0.0%" : "#,##0.00"
    row.getCell(5).value = p.active
    if (i === 1) {
      row.getCell(6).value = { richText: [{ text: "Bold", font: { bold: true } }, { text: " and " }, { text: "italic", font: { italic: true } }] }
    } else if (p.notes !== null) {
      row.getCell(6).value = p.notes
      row.getCell(6).alignment = { wrapText: true }
    }
  })
  ws.getCell("A6").value = "Total"
  ws.getCell("D6").value = { formula: "SUM(D2:D4)", result: W.total }
  ws.getCell("E6").value = { formula: "1/0", result: { error: "#DIV/0!" } }
  ws.getCell("F6").value = new Date(Date.UTC(1899, 11, 30, 8, 30))
  ws.getCell("F6").numFmt = "h:mm"
  ws.mergeCells("A8:C8")
  ws.getCell("A8").value = "Merged heading"
  ws.getCell("B10").value = { text: "Docs", hyperlink: "https://example.com/docs" }
  ws.getCell("B2").note = { texts: [{ text: "Check hire date" }], author: "HR" }
  ws.autoFilter = "A1:F4"
  const second = wb.addWorksheet(W.second)
  second.getCell("A1").value = 1
  second.getCell("B1").value = 2.5
  second.getCell("Z100").value = "far"
  const hidden = wb.addWorksheet(W.hidden, { state: "hidden" })
  hidden.getCell("A1").value = "RN"
  hidden.getCell("A2").value = "LPN"
  await wb.xlsx.writeFile(file)
}

const sheetjs = (file) => {
  const XLSX = require("xlsx")
  const rows = [W.header, ...W.people.map((p) => [p.id, p.name, p.hired, p.rate, p.active, p.notes])]
  const ws = XLSX.utils.aoa_to_sheet(rows, { cellDates: true })
  ws["A2"].t = "s"
  ws["C2"].z = "mm/dd/yyyy"
  ws["C3"].z = "yyyy-mm-dd hh:mm"
  ws["C4"].z = "mm/dd/yyyy"
  ws["D4"].z = "0.0%"
  ws["A6"] = { t: "s", v: "Total" }
  ws["D6"] = { t: "n", f: "SUM(D2:D4)", v: W.total }
  ws["E6"] = { t: "e", f: "1/0", v: 0x07, w: "#DIV/0!" }
  ws["A8"] = { t: "s", v: "Merged heading" }
  ws["B10"] = { t: "s", v: "Docs", l: { Target: "https://example.com/docs" } }
  ws["B2"].c = [{ a: "HR", t: "Check hire date" }]
  ws["!merges"] = [XLSX.utils.decode_range("A8:C8")]
  ws["!ref"] = "A1:F10"
  const second = XLSX.utils.aoa_to_sheet([[1, 2.5]])
  second["Z100"] = { t: "s", v: "far" }
  second["!ref"] = "A1:Z100"
  const hidden = XLSX.utils.aoa_to_sheet([["RN"], ["LPN"]])
  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, "Setup")
  XLSX.utils.book_append_sheet(wb, second, W.second)
  XLSX.utils.book_append_sheet(wb, hidden, W.hidden)
  wb.Workbook = { Sheets: [{}, {}, { Hidden: 1 }] }
  wb.Props = { CreatedDate: new Date(0) }
  XLSX.writeFile(wb, file, { compression: true })
}

const main = async () => {
  await exceljs(path.join(out, "exceljs.xlsx"))
  sheetjs(path.join(out, "sheetjs.xlsx"))
}

main().catch((error) => {
  console.error(error)
  process.exit(1)
})
