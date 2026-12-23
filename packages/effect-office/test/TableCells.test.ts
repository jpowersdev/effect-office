import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Convert from "../src/Convert.ts"
import * as Document from "../src/Document.ts"
import * as Docx from "../src/Docx.ts"
import * as Epub from "../src/Epub.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Odt from "../src/Odt.ts"
import * as Pdf from "../src/Pdf.ts"

const { list, paragraph } = Document

const inner = Document.table(["Unit", "Open"], [["North", "12"], ["South", "3"]])
const doc = Document.make([
  Document.table(
    ["Shift", "Work"],
    [
      ["Night", [paragraph("First:"), list([[paragraph("Doors")], [paragraph("Carts")]]), paragraph("Then sign.")]],
      ["Day", [inner]]
    ]
  )
])

describe("blocks in table cells", () => {
  it.effect("are the same after a trip through Word, OpenDocument, HTML and EPUB", () =>
    Effect.gen(function*() {
      const docx = yield* doc.pipe(Convert.documentToDocx, Docx.encode, Effect.flatMap(Docx.decode))
      const odt = yield* doc.pipe(Convert.documentToOdt, Odt.encode, Effect.flatMap(Odt.decode))
      const epub = yield* doc.pipe(Convert.documentToEpub, Epub.encode, Effect.flatMap(Epub.decode))
      assert.deepStrictEqual(Convert.docxToDocument(docx).blocks, doc.blocks)
      assert.deepStrictEqual(Convert.odtToDocument(odt).blocks, doc.blocks)
      assert.deepStrictEqual(Convert.htmlToDocument(Convert.documentToHtml(doc)).blocks, doc.blocks)
      const book = Convert.epubToDocument(epub).blocks
      assert.deepStrictEqual(Arr.filter(book, (block) => block._tag === "Table"), doc.blocks)
    }))

  it("become one line in Markdown", () => {
    const text = doc.pipe(Convert.documentToMarkdown, Markdown.encodeString)
    assert.match(text, /\| Night +\| First: Doors Carts Then sign\. +\|/)
    assert.match(text, /\| Day +\| Unit Open North 12 South 3 +\|/)
  })

  it("keep code with several lines on its row in Markdown", () => {
    const text = Document.make([Document.table(["a"], [[Document.codeBlock("x\n  y")]])])
      .pipe(Convert.documentToMarkdown, Markdown.encodeString)
    assert.include(text, "| x y |")
  })

  it.effect("are drawn in a PDF", () =>
    Effect.gen(function*() {
      const [page] = yield* doc.pipe(Convert.documentToPdf, Pdf.textContent)
      const texts = Arr.map(page!.runs, (run) => run.text)
      for (const text of ["First:", "•", "Doors", "Carts", "Then sign.", "Unit", "North", "12"]) {
        assert.include(texts, text)
      }
    }))

  it("are found by the accessors and changed by the transformations", () => {
    const nested = Document.make([
      Document.table(["x"], [[[Document.heading(2, "Inside"), paragraph(Document.link("site", "https://a.example"))]]])
    ])
    assert.deepStrictEqual(Document.headings(nested), [{ level: 2, text: "Inside" }])
    assert.strictEqual(Document.links(nested).length, 1)
    const loud = Document.mapInlines(
      nested,
      (node) => node._tag === "Text" ? { ...node, text: node.text.toUpperCase() } : node
    )
    assert.strictEqual(Document.plainText(loud), "X\nINSIDE\nSITE")
  })

  it("keep the text of a table in a list item or quote where those hold only lines", () => {
    const text = Document.make([
      Document.blockquote([paragraph("Quote"), inner]),
      list([[paragraph("Item"), inner]])
    ])
    const written = Convert.documentToDocx(text).pipe(Docx.plainText)
    assert.include(written, "Quote\nUnit Open\nNorth 12\nSouth 3")
  })
})

describe("Docx cells with blocks", () => {
  it.effect("end in a paragraph, and pass their style on", () =>
    Effect.gen(function*() {
      const written = yield* Docx.empty.pipe(
        Docx.append([
          Docx.table([[Docx.cell([Docx.paragraph("a"), Docx.table([["b"]])], { bold: true, align: "right" })]])
        ]),
        Docx.encode,
        Effect.flatMap(Docx.decode)
      )
      const xml = JSON.stringify(Docx.nodes(written)[0]!.element)
      assert.strictEqual(Docx.plainText(written), "a\nb")
      assert.match(xml, /"w:jc"[^}]*"right"/)
      assert.match(xml, /"name":"w:tbl".*"name":"w:tbl".*\{"name":"w:p"[^{]*\{\}[^{]*\}\]\}\]\}\]\}$/)
    }))
})
