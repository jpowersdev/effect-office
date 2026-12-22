import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import { pdfArray, pdfDict, pdfName, pdfRef, pdfStream, type PdfValue, writePdf } from "../src/internal/pdfObjects.ts"
import * as Pdf from "../src/Pdf.ts"

// A one-page PDF drawing `content` in unembedded Helvetica (/F1), so widths come from its metrics
const onePage = (content: string, page: ReadonlyArray<readonly [string, PdfValue]> = []) =>
  Pdf.decode(writePdf(
    new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 612, 792])],
          ["Resources", pdfDict([["Font", pdfDict([["F1", pdfRef(4)]])]])],
          ["Contents", pdfRef(5)],
          ...page
        ])
      ],
      [4, pdfDict([["Type", pdfName("Font")], ["Subtype", pdfName("Type1")], ["BaseFont", pdfName("Helvetica")]])],
      [5, pdfStream([], new TextEncoder().encode(content))]
    ]),
    1
  ))

const firstPage = (content: string, page?: ReadonlyArray<readonly [string, PdfValue]>) =>
  onePage(content, page).pipe(Effect.flatMap(Pdf.textContent()), Effect.map((pages) => pages[0]!))
const close = (actual: number, expected: number) => assert.closeTo(actual, expected, 1e-3)

describe("Pdf.textContent", () => {
  it.effect("places a run from the font's descent to its ascent, origin top left", () =>
    Effect.gen(function*() {
      const page = yield* firstPage("BT /F1 10 Tf 72 700 Td (Hello) Tj ET")
      assert.strictEqual(page.width, 612)
      assert.strictEqual(page.height, 792)
      const [run] = page.runs
      assert.strictEqual(run?.text, "Hello")
      assert.strictEqual(run?.font, "Helvetica")
      assert.strictEqual(run?.size, 10)
      assert.strictEqual(run?.angle, 0)
      assert.deepStrictEqual(run?.baseline, [72, 92])
      close(run!.x, 72)
      close(run!.y, 92 - 7.18)
      close(run!.width, 22.78)
      close(run!.height, 9.25)
      assert.deepStrictEqual(Arr.map(run!.glyphs, (g) => g.text), ["H", "e", "l", "l", "o"])
      close(run!.glyphs[0]!.width, 7.22)
      close(run!.glyphs[1]!.x, 79.22)
    }))

  it.effect("keeps words together and splits at gaps wide enough for a column", () =>
    Effect.gen(function*() {
      const page = yield* firstPage(
        "BT /F1 10 Tf 72 700 Td [(Night) -300 (shift) -20 (s) -300 (Unit) -3000 (4 West)] TJ ET"
      )
      assert.deepStrictEqual(Arr.map(page.runs, (run) => run.text), ["Night shifts Unit", "4 West"])
    }))

  it.effect("groups runs into lines top to bottom, each read left to right", () =>
    Effect.gen(function*() {
      const page = yield* firstPage(
        "BT /F1 10 Tf 172 680 Td (4 West) Tj -100 0 Td (Ada) Tj ET BT /F1 10 Tf 72 700 Td (Name) Tj 100 0 Td (Unit) Tj ET"
      )
      assert.deepStrictEqual(Arr.map(page.runs, (run) => run.text), ["4 West", "Ada", "Name", "Unit"])
      assert.deepStrictEqual(Arr.map(page.lines, (line) => line.text), ["Name Unit", "Ada 4 West"])
      assert.deepStrictEqual(Arr.map(page.lines[1]!.runs, (run) => run.text), ["Ada", "4 West"])
    }))

  it.effect("measures from the crop box", () =>
    Effect.gen(function*() {
      const page = yield* firstPage("BT /F1 10 Tf 72 700 Td (Hello) Tj ET", [["CropBox", pdfArray([50, 50, 562, 742])]])
      assert.strictEqual(page.width, 512)
      assert.strictEqual(page.height, 692)
      assert.deepStrictEqual(page.runs[0]?.baseline, [22, 42])
    }))

  it.effect("applies the page's rotation", () =>
    Effect.gen(function*() {
      const page = yield* firstPage("BT /F1 10 Tf 72 700 Td (Hello) Tj ET", [["Rotate", 90]])
      assert.strictEqual(page.width, 792)
      assert.strictEqual(page.height, 612)
      const run = page.runs[0]!
      // Turning the page a quarter clockwise turns its text to run down the screen
      assert.deepStrictEqual(run.baseline, [700, 72])
      assert.strictEqual(run.angle, -90)
      close(run.width, 9.25)
      close(run.height, 22.78)
    }))

  it.effect("reports the angle of rotated text and keeps it out of horizontal lines", () =>
    Effect.gen(function*() {
      const page = yield* firstPage("BT /F1 10 Tf 72 700 Td (Across) Tj 0 1 -1 0 300 400 Tm (Up) Tj ET")
      assert.deepStrictEqual(Arr.map(page.runs, (run) => [run.text, run.angle]), [["Across", 0], ["Up", 90]])
      assert.deepStrictEqual(Arr.map(page.lines, (line) => [line.text, line.angle]), [["Across", 0], ["Up", 90]])
    }))

  it.effect("lays out pages built in the document", () =>
    Effect.gen(function*() {
      const doc = Pdf.empty.pipe(
        Pdf.append([Pdf.page([Pdf.paragraph("First")]), Pdf.page([Pdf.paragraph("Second page")])])
      )
      const pages = yield* Pdf.textContent(doc, { pages: [2] })
      assert.deepStrictEqual(Arr.map(pages, (page) => [page.page, page.lines[0]?.text]), [[2, "Second page"]])
    }))

  it.effect("fails for a page the document does not have", () =>
    Effect.gen(function*() {
      const doc = Pdf.empty.pipe(Pdf.append([Pdf.page([Pdf.paragraph("Only")])]))
      const error = yield* doc.pipe(Pdf.textContent({ pages: [2] }), Effect.flip)
      assert.strictEqual(error.reason._tag, "NotFound")
    }))
})
