import { assert, it } from "@effect/vitest"
import * as Effect from "effect/Effect"
import * as Convert from "../src/Convert.ts"
import * as Document from "../src/Document.ts"
import * as Docx from "../src/Docx.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Ods from "../src/Ods.ts"
import * as Odt from "../src/Odt.ts"
import * as Pdf from "../src/Pdf.ts"
import * as Pptx from "../src/Pptx.ts"
import * as Xlsx from "../src/Xlsx.ts"

const table = Document.table(
  [Document.cell("Region", { rowSpan: 2 }), Document.cell("Sales", { colSpan: 2 })],
  [["Q1", "Q2"], [Document.cell("East", { rowSpan: 2 }), "10", "12"], ["11", "13"]]
)
const merged = [
  { row: 0, column: 0, rowSpan: 2, colSpan: 1 },
  { row: 0, column: 1, rowSpan: 1, colSpan: 2 },
  { row: 2, column: 0, rowSpan: 2, colSpan: 1 }
]

const tableOf = (doc: Document.Document): Document.Table => {
  const block = doc.blocks[0]
  if (block?._tag !== "Table") throw new Error("Expected a table")
  return block
}

const textOf = (block: Document.Table): ReadonlyArray<ReadonlyArray<string>> =>
  [block.headers, ...block.rows].map((row) => row.map(Document.inlinesText))

const grid = [["Region", "Sales", ""], ["", "Q1", "Q2"], ["East", "10", "12"], ["", "11", "13"]]

it("writes merged cells to HTML, with every row a header cell reaches into in the table head", () => {
  assert.strictEqual(
    Convert.documentToHtml(Document.make([table]), { styled: false }),
    `<table>
<thead>
<tr><th rowspan="2">Region</th><th colspan="2">Sales</th></tr>
<tr><th>Q1</th><th>Q2</th></tr>
</thead>
<tbody>
<tr><td rowspan="2">East</td><td>10</td><td>12</td></tr>
<tr><td>11</td><td>13</td></tr>
</tbody>
</table>`
  )
})

it.effect("carries merged cells through Word, HTML and OpenDocument text", () =>
  Effect.gen(function*() {
    const doc = Document.make([table])
    const docx = yield* doc.pipe(Convert.documentToDocx, Docx.encode, Effect.flatMap(Docx.decode))
    const odt = yield* doc.pipe(Convert.documentToOdt, Odt.encode, Effect.flatMap(Odt.decode))
    const read = [
      Convert.docxToDocument(docx),
      Convert.odtToDocument(odt),
      Convert.htmlToDocument(Convert.documentToHtml(doc))
    ]
    for (const each of read) {
      assert.deepStrictEqual(each.pipe(tableOf, textOf), grid)
      assert.deepStrictEqual(tableOf(each).merged, merged)
    }
  }))

it.effect("leaves covered cells empty in Markdown, and keeps the text of all cells in a PDF", () =>
  Effect.gen(function*() {
    const doc = Document.make([table])
    assert.strictEqual(
      doc.pipe(Convert.documentToMarkdown, Markdown.encodeString),
      "| Region | Sales |     |\n| ------ | ----- | --- |\n|        | Q1    | Q2  |\n| East   | 10    | 12  |\n|        | 11    | 13  |\n"
    )
    const pages = yield* Pdf.textContent(Convert.documentToPdf(doc))
    const text = JSON.stringify(pages)
    for (const cell of ["Region", "Sales", "Q1", "Q2", "East", "10", "11", "12", "13"]) assert.include(text, cell)
  }))

it("places HTML cells as a browser does", () => {
  const read = (html: string) => tableOf(Convert.htmlToDocument(html))
  // A span past the last column does not add columns, and a rowspan stops at the end of its section
  const wide = read(
    "<table><thead><tr><th colspan=100>Title</th></tr></thead><tbody><tr><td rowspan=0>a</td><td>b</td></tr><tr><td>c</td></tr></tbody><tbody><tr><td>d</td><td>e</td></tr></tbody></table>"
  )
  assert.deepStrictEqual(textOf(wide), [["Title", ""], ["a", "b"], ["", "c"], ["d", "e"]])
  assert.deepStrictEqual(wide.merged, [
    { row: 0, column: 0, rowSpan: 1, colSpan: 2 },
    { row: 1, column: 0, rowSpan: 2, colSpan: 1 }
  ])
  // Rows without cells are left out, unless a cell above reaches into them
  const empty = read("<table><tr></tr><tr><td rowspan=2>a</td></tr><tr></tr><tr><td>b</td></tr></table>")
  assert.deepStrictEqual(textOf(empty), [["a"], [""], ["b"]])
  assert.deepStrictEqual(empty.merged, [{ row: 0, column: 0, rowSpan: 2, colSpan: 1 }])
  // The columns under a wide header keep their own alignment
  const aligned = read(
    "<table><tr><th align=center colspan=2>T</th></tr><tr><td>a</td><td align=right>1</td></tr></table>"
  )
  assert.deepStrictEqual(aligned.align, [undefined, "right"])
})

it("ignores merged areas that overlap or lie outside the table", () => {
  const html = Convert.documentToHtml(
    Document.make([{
      ...Document.table(["a", "b"], [["c", "d"]]),
      merged: [
        { row: 0, column: 0, rowSpan: 1, colSpan: 9 },
        { row: 0, column: 1, rowSpan: 2, colSpan: 1 },
        { row: 7, column: 0, rowSpan: 2, colSpan: 2 }
      ]
    }]),
    { styled: false }
  )
  assert.include(html, `<tr><th colspan="2">a</th></tr>`)
  assert.include(html, "<tr><td>c</td><td>d</td></tr>")
})

it("reads merged cells from slides and sheets", () => {
  const rows = [
    [Pptx.cell("Region", { rowSpan: 2 }), Pptx.cell("Sales", { colSpan: 2 })],
    ["Q1", "Q2"]
  ]
  const deck = Pptx.empty.pipe(
    Pptx.append([Pptx.slide("Title Only", { shapes: [Pptx.table({ x: 1, y: 1, width: 8, height: 2 }, rows)] })])
  )
  const slide = Convert.pptxToDocument(deck).blocks.find((block) => block._tag === "Table")
  assert.deepStrictEqual(slide?._tag === "Table" ? slide.merged : undefined, merged.slice(0, 2))

  const xlsx = Xlsx.empty.pipe(
    Xlsx.addSheet("S", [["Region", "Sales", null], [null, "Q1", "Q2"]]),
    Xlsx.mergeCells("S", "A1:A2"),
    Xlsx.mergeCells("S", "B1:C1")
  )
  assert.include(Convert.xlsxSheetToHtml(xlsx, "S"), `colspan="2"`)
  assert.include(Convert.xlsxSheetToHtml(xlsx, "S"), `rowspan="2"`)

  const ods = Ods.empty.pipe(
    Ods.addSheet("S", [[Ods.cell("Region", { rowSpan: 2 }), Ods.cell("Sales", { colSpan: 2 })], ["Q1", "Q2"]])
  )
  assert.deepStrictEqual(Ods.mergedCells(ods, "S"), ["A1:A2", "B1:C1"])
  assert.include(Convert.odsSheetToHtml(ods, "S"), `colspan="2"`)
})
