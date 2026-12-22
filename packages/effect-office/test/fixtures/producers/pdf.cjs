// Produces PDF fixtures with JavaScript PDF writers. See README.md.
const fs = require("node:fs")
const path = require("node:path")
const C = require("./content.cjs")

const out = process.argv[2]
const fonts = process.argv[3] // directory holding NotoSans_400Regular.ttf and NotoSans_700Bold.ttf

const pdfkitDoc = (file, regular, bold) =>
  new Promise((resolve) => {
    const PDFDocument = require("pdfkit")
    const doc = new PDFDocument({ size: "LETTER", margin: 50, info: { Title: C.title, CreationDate: new Date(0) } })
    const stream = fs.createWriteStream(file)
    doc.pipe(stream)
    if (regular !== "Helvetica") {
      doc.registerFont("R", regular)
      doc.registerFont("B", bold)
      regular = "R"
      bold = "B"
    }
    doc.font(bold).fontSize(16).text(C.title)
    doc.moveDown()
    doc.font(regular).fontSize(10).text(C.intro, { width: 500 })
    doc.moveDown()
    const widths = [120, 50, 50, 50, 50, 60]
    const drawRow = (cells, font) => {
      const y = doc.y
      let x = 50
      cells.forEach((cell, i) => {
        doc.font(font).text(cell, x, y, { width: widths[i], lineBreak: false })
        x += widths[i]
      })
      doc.x = 50
      doc.y = y + 16
    }
    drawRow(C.header, bold)
    C.rows.forEach((row) => drawRow(row, regular))
    doc.font(regular).fontSize(8).text(C.footer, 50, 700)
    doc.addPage()
    doc.font(regular).fontSize(10).text(C.page2)
    doc.end()
    stream.on("finish", resolve)
  })

const reactPdf = async (file) => {
  const React = require("react")
  const { Document, Page, View, Text, renderToFile } = require("@react-pdf/renderer")
  const h = React.createElement
  const cell = (text, key, width, bold) =>
    h(Text, { key, style: { width, fontFamily: bold === true ? "Helvetica-Bold" : "Helvetica" } }, text)
  const row = (cells, key, bold) =>
    h(
      View,
      { key, style: { flexDirection: "row", borderBottom: "1pt solid #ccc", paddingVertical: 2 } },
      cells.map((c, i) => cell(c, i, i === 0 ? 120 : 55, bold))
    )
  const doc = h(
    Document,
    { title: C.title },
    h(
      Page,
      { size: "LETTER", style: { padding: 50, fontSize: 10, fontFamily: "Helvetica" } },
      h(Text, { style: { fontSize: 16, fontFamily: "Helvetica-Bold", marginBottom: 12 } }, C.title),
      h(
        View,
        { style: { flexDirection: "row", gap: 12, marginBottom: 12 } },
        h(View, { style: { flex: 1, border: "1pt solid #888", padding: 6 } }, h(Text, null, C.intro)),
        h(View, { style: { width: 140, border: "1pt solid #888", padding: 6 } }, h(Text, null, "Total hours: 108.5"))
      ),
      row(C.header, "h", true),
      ...C.rows.map((r, i) => row(r, i, false)),
      h(Text, { fixed: true, style: { position: "absolute", bottom: 30, left: 50, fontSize: 8 } }, C.footer)
    ),
    h(Page, { size: "LETTER", style: { padding: 50, fontSize: 10, fontFamily: "Helvetica" } }, h(Text, null, C.page2))
  )
  await renderToFile(doc, file)
}

const pdfLib = async (file) => {
  const { PDFDocument, StandardFonts, degrees, rgb } = require("pdf-lib")
  const doc = await PDFDocument.create()
  doc.setTitle(C.title)
  doc.setCreationDate(new Date(0))
  doc.setModificationDate(new Date(0))
  const font = await doc.embedFont(StandardFonts.Helvetica)
  const bold = await doc.embedFont(StandardFonts.HelveticaBold)
  const page = doc.addPage([612, 792])
  page.drawText(C.title, { x: 50, y: 730, size: 16, font: bold })
  let y = 690
  for (const r of [C.header, ...C.rows]) {
    let x = 50
    r.forEach((c, i) => {
      page.drawText(c, { x, y, size: 10, font: r === C.header ? bold : font })
      x += i === 0 ? 120 : 50
    })
    y -= 16
  }
  page.drawText("CONFIDENTIAL", {
    x: 150,
    y: 300,
    size: 60,
    font: bold,
    rotate: degrees(45),
    opacity: 0.2,
    color: rgb(0.8, 0, 0)
  })
  doc.addPage([612, 792]).drawText(C.page2, { x: 50, y: 730, size: 10, font })
  fs.writeFileSync(file, await doc.save({ useObjectStreams: true }))
}

// Draws another producer's page through a Form XObject, under a heading of its own.
const pdfLibEmbedded = async (file, source) => {
  const { PDFDocument, StandardFonts } = require("pdf-lib")
  const doc = await PDFDocument.create()
  doc.setCreationDate(new Date(0))
  doc.setModificationDate(new Date(0))
  const [embedded] = await doc.embedPdf(fs.readFileSync(source), [1])
  const font = await doc.embedFont(StandardFonts.Helvetica)
  const page = doc.addPage([612, 792])
  page.drawText("Attachment A (embedded page follows)", { x: 50, y: 750, size: 12, font })
  page.drawPage(embedded, { x: 50, y: 50, xScale: 0.8, yScale: 0.8 })
  fs.writeFileSync(file, await doc.save({ useObjectStreams: false }))
}

const main = async () => {
  await pdfkitDoc(path.join(out, "pdfkit-standard.pdf"), "Helvetica", "Helvetica-Bold")
  await pdfkitDoc(
    path.join(out, "pdfkit-embedded.pdf"),
    path.join(fonts, "NotoSans_400Regular.ttf"),
    path.join(fonts, "NotoSans_700Bold.ttf")
  )
  await reactPdf(path.join(out, "react-pdf.pdf"))
  await pdfLib(path.join(out, "pdf-lib.pdf"))
  await pdfLibEmbedded(path.join(out, "pdf-lib-xobject.pdf"), path.join(out, "pdfkit-standard.pdf"))
}

main().catch((error) => {
  console.error(error)
  process.exit(1)
})
