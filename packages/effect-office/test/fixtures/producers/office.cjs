// Produces DOCX and PPTX fixtures with the docx and pptxgenjs packages. See README.md.
const fs = require("node:fs")
const path = require("node:path")

const out = process.argv[2]

const docxPackage = async (file) => {
  const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, HeadingLevel, Footer } = require("docx")
  const cell = (text) => new TableCell({ children: [new Paragraph(text)] })
  const doc = new Document({
    creator: "docx",
    title: "Services Agreement — Unit 4B",
    sections: [{
      footers: { default: new Footer({ children: [new Paragraph("Page footer")] }) },
      children: [
        new Paragraph({ text: "Services Agreement — Unit 4B", heading: HeadingLevel.TITLE }),
        new Paragraph({
          children: [
            new TextRun("This “agreement” is made between "),
            new TextRun({ text: "José Núñez", bold: true }),
            new TextRun(" and the affiliated office.")
          ]
        }),
        new Paragraph({ children: [new TextRun("First line"), new TextRun({ text: "Second line", break: 1 })] }),
        new Table({
          rows: [["Role", "Rate"], ["RN", "42.50"], ["LPN", "38.25"]].map((r) => new TableRow({ children: r.map(cell) }))
        }),
        new Paragraph({ text: "Overtime is flagged at 40 hours", bullet: { level: 0 } }),
        new Paragraph({ text: "Café credits are shown in €", bullet: { level: 0 } }),
        new Paragraph("Signed: Zoë Müller")
      ]
    }]
  })
  fs.writeFileSync(file, await Packer.toBuffer(doc))
}

const pptxgen = async (file) => {
  const PptxGenJS = require("pptxgenjs")
  const pptx = new PptxGenJS()
  pptx.defineLayout({ name: "QBR", width: 13.333, height: 7.5 })
  pptx.layout = "QBR"
  pptx.title = "Quarterly Review — Unit 4B"
  const first = pptx.addSlide()
  first.addText("Quarterly Review — Unit 4B", { x: 0.5, y: 2, w: 12, h: 1, fontSize: 36, bold: true })
  first.addText("Prepared for José Núñez", { x: 0.5, y: 3.2, w: 12, h: 0.6 })
  const second = pptx.addSlide()
  second.addText("Staffing “highlights”", { x: 0.5, y: 0.4, w: 12, h: 0.8, fontSize: 28 })
  second.addText([
    { text: "Overtime down 12%", options: { bullet: true, breakLine: true } },
    { text: "Zoë Müller joined as LPN", options: { bullet: true } }
  ], { x: 0.5, y: 1.4, w: 6, h: 1.5 })
  second.addShape(pptx.ShapeType.rect, { x: 7, y: 1.4, w: 2, h: 1, fill: { color: "D9E8F5" } })
  second.addTable([["Role", "Hours"], ["RN", "108.5"]], { x: 0.5, y: 3.5, w: 4 })
  second.addNotes("Mention the new hires.")
  second.addChart(pptx.ChartType.bar, [{ name: "Hours", labels: ["RN", "LPN"], values: [108.5, 36] }], {
    x: 7, y: 3, w: 5, h: 3
  })
  fs.writeFileSync(file, await pptx.write({ outputType: "nodebuffer" }))
}

const main = async () => {
  await docxPackage(path.join(out, "docx", "docx-js.docx"))
  await pptxgen(path.join(out, "pptx", "pptxgenjs.pptx"))
}

main().catch((error) => {
  console.error(error)
  process.exit(1)
})
