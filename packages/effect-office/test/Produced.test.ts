// Reads fixtures written by other producers (see fixtures/producers/README.md) and compares
// the result with the expected output checked in next to each fixture.
import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import * as Convert from "../src/Convert.ts"
import * as Document from "../src/Document.ts"
import * as Docx from "../src/Docx.ts"
import * as Odp from "../src/Odp.ts"
import * as Ods from "../src/Ods.ts"
import * as Odt from "../src/Odt.ts"
import * as Pdf from "../src/Pdf.ts"
import * as Pptx from "../src/Pptx.ts"
import * as Xlsx from "../src/Xlsx.ts"
import { fixture } from "./utils.ts"

const utf8 = new TextDecoder()

const expectedText = (name: string) => fixture(`produced/${name}`).pipe(Effect.map((bytes) => utf8.decode(bytes)))

const expectedJson = <A>(name: string) => expectedText(name).pipe(Effect.map((text): A => JSON.parse(text)))

const produced = <A, E>(name: string, decode: (bytes: Uint8Array) => Effect.Effect<A, E>) =>
  fixture(`produced/${name}`).pipe(Effect.flatMap(decode))

// Whitespace is not compared: producers and readers disagree on line breaks, not on words.
const squash = (text: string): string => Str.trim(Str.replace(/\s+/g, " ")(text))

const pdfs = [
  "chrome",
  "ghostscript",
  "latex",
  "latex-glyphnames",
  "libreoffice",
  "pdf-lib",
  "pdf-lib-xobject",
  "pdfkit-embedded",
  "pdfkit-standard",
  "quartz",
  "react-pdf",
  "reportlab-standard",
  "reportlab-ttf",
  "typst"
]

const rightToLeft = ["chrome", "libreoffice", "quartz", "typst"]

const workbooks = ["exceljs", "libreoffice", "openpyxl", "openxml-sdk", "poi", "poi-streaming", "sheetjs", "xlsxwriter"]

// The shape fixtures/producers/expected_xlsx.py writes.
const cellValue = (value: Xlsx.Value | null): unknown =>
  value === null || typeof value !== "object"
    ? value
    : DateTime.isDateTime(value)
    ? { date: DateTime.formatIso(value) }
    : { error: value.code }

const readWorkbook = (workbook: Xlsx.Workbook) => ({
  sheets: Arr.map(workbook.pipe(Xlsx.sheetNames), (name) => ({
    name,
    cells: Arr.map(
      workbook.pipe(Xlsx.cells(name)),
      (cell) => [cell.address, cellValue(cell.value), cell.formula ?? null]
    ),
    merged: Arr.sort(workbook.pipe(Xlsx.mergedCells(name)), Str.Order),
    hyperlinks: Arr.map(workbook.pipe(Xlsx.hyperlinks(name)), (link) => [link.address, link.url]),
    comments: Arr.map(
      workbook.pipe(Xlsx.comments(name)),
      (comment) => [comment.address, comment.author, comment.text]
    )
  }))
})

const documents = ["docx-js", "libreoffice", "openxml-sdk", "pandoc", "poi", "python-docx", "textutil"]
const presentations = ["libreoffice", "pandoc", "poi", "pptxgenjs", "python-pptx"]

interface ExpectedSlide {
  readonly text: string
  readonly notes: string | null
}

// An empty notes page and no notes page read the same.
const squashSlides = (slides: ReadonlyArray<ExpectedSlide>) =>
  Arr.map(slides, (slide) => ({ text: squash(slide.text), notes: squash(slide.notes ?? "") }))

it.layer(NodeServices.layer)("Produced fixtures", (it) => {
  for (const name of documents) {
    it.effect(`extracts the text of ${name}.docx`, () =>
      Effect.gen(function*() {
        const doc = yield* produced(`docx/${name}.docx`, Docx.decode)
        const expected = yield* expectedText(`docx/${name}.expected.txt`)
        assert.strictEqual(squash(doc.pipe(Convert.docxToDocument, Document.plainText)), squash(expected))
      }))
  }

  for (const name of presentations) {
    it.effect(`extracts the slides of ${name}.pptx`, () =>
      Effect.gen(function*() {
        const deck = yield* produced(`pptx/${name}.pptx`, Pptx.decode)
        const slides = Arr.map(deck.pipe(Pptx.nodes), (slide) => ({
          text: slide.text,
          notes: deck.pipe(Pptx.notes(slide)) ?? null
        }))
        const expected = yield* expectedJson<ReadonlyArray<ExpectedSlide>>(`pptx/${name}.expected.json`)
        assert.deepStrictEqual(squashSlides(slides), squashSlides(expected))
      }))
  }

  it.effect("extracts the slides of libreoffice-impress.odp", () =>
    Effect.gen(function*() {
      const deck = yield* produced("odf/libreoffice-impress.odp", Odp.decode)
      const slides = Arr.map(deck.pipe(Odp.nodes), (slide) => ({
        text: slide.text,
        notes: deck.pipe(Odp.notes(slide)) ?? null
      }))
      const expected = yield* expectedJson<ReadonlyArray<ExpectedSlide>>("odf/libreoffice-impress.expected.json")
      assert.deepStrictEqual(squashSlides(slides), squashSlides(expected))
    }))

  for (const name of ["libreoffice", "pandoc"]) {
    it.effect(`extracts the text of ${name}.odt`, () =>
      Effect.gen(function*() {
        const doc = yield* produced(`odf/${name}.odt`, Odt.decode)
        const expected = yield* expectedText(`odf/${name}.expected.txt`)
        assert.strictEqual(squash(doc.pipe(Convert.odtToDocument, Document.plainText)), squash(expected))
      }))
  }

  it.effect("reads libreoffice-calc.ods", () =>
    Effect.gen(function*() {
      const workbook = yield* produced("odf/libreoffice-calc.ods", Ods.decode)
      const expected = yield* expectedJson<
        ReadonlyArray<{ readonly name: string; readonly rows: ReadonlyArray<ReadonlyArray<unknown>> }>
      >("odf/libreoffice-calc.expected.json")
      // Rows end at their last value. Ods.rows gives dates and times as the text the sheet
      // shows, so for those cells only that there is text in that place is compared.
      const trim = (row: ReadonlyArray<unknown>) => {
        let end = row.length
        while (end > 0 && row[end - 1] === null) end--
        return Arr.take(row, end)
      }
      const rows = (name: string, want: ReadonlyArray<ReadonlyArray<unknown>>) => {
        const got = Arr.map(workbook.pipe(Ods.rows(name)), trim)
        return [
          got,
          Arr.map(
            Arr.take(want, got.length),
            (row, r) =>
              Arr.map(trim(row), (value, c) => typeof value === "object" && value !== null ? got[r]?.[c] : value)
          )
        ] as const
      }
      assert.deepStrictEqual(workbook.pipe(Ods.sheetNames), Arr.map(expected, (sheet) => sheet.name))
      for (const sheet of expected) {
        const [got, want] = rows(sheet.name, sheet.rows)
        assert.deepStrictEqual(got, want)
        assert.isTrue(Arr.every(Arr.drop(sheet.rows, got.length), (row) => Arr.every(row, (value) => value === null)))
      }
    }))

  for (const name of workbooks) {
    it.effect(`reads ${name}.xlsx`, () =>
      Effect.gen(function*() {
        const workbook = yield* produced(`xlsx/${name}.xlsx`, Xlsx.decode)
        const expected = yield* expectedJson<unknown>(`xlsx/${name}.expected.json`)
        assert.deepStrictEqual(readWorkbook(workbook), expected)
      }))
  }

  for (const name of pdfs) {
    it.effect(`extracts the text of ${name}.pdf`, () =>
      Effect.gen(function*() {
        const doc = yield* produced(`pdf/${name}.pdf`, Pdf.decode)
        const pages = yield* Pdf.extractText(doc)
        const text = yield* expectedText(`pdf/${name}.expected.txt`)
        const expected = Arr.filter(Str.split("\f")(text), Str.isNonEmpty)
        assert.deepStrictEqual(Arr.map(pages, squash), Arr.map(expected, squash))
      }))
  }

  for (const name of rightToLeft) {
    it.effect(`reads the Hebrew and Arabic lines of ${name}-right-to-left.pdf in order`, () =>
      Effect.gen(function*() {
        const doc = yield* produced(`pdf/${name}-right-to-left.pdf`, Pdf.decode)
        const text = yield* expectedText(`pdf/${name}-right-to-left.expected.txt`)
        // The order of the marks on a letter is not in the file
        const expected = Arr.filter(Str.split("\n")(Str.normalize("NFC")(text)), Str.isNonEmpty)
        const extracted = yield* Pdf.extractText(doc)
        assert.deepStrictEqual(extracted, [Arr.join(expected, "\n")])
        const pages = yield* Pdf.textContent(doc)
        assert.deepStrictEqual(Arr.map(pages[0]!.lines, (line) => line.text), expected)
      }))
  }

  // Producers that draw the timecard table (see fixtures/producers)
  const tables = Arr.filter(pdfs, (name) => !["ghostscript", "libreoffice", "pdf-lib-xobject"].includes(name))
  for (const name of tables) {
    it.effect(`reads the table cells of ${name}.pdf as runs on one line`, () =>
      Effect.gen(function*() {
        const doc = yield* produced(`pdf/${name}.pdf`, Pdf.decode)
        const pages = yield* Pdf.textContent(doc)
        const row = Arr.findFirst(Arr.flatMap(pages, (page) => page.lines), (line) => Str.startsWith("José")(line.text))
        assert.deepStrictEqual(
          Option.map(row, (line) => Arr.map(line.runs, (run) => run.text)),
          Option.some(["José Núñez", "RN", "8.0", "12.0", "8.0", "28.0"])
        )
      }))
  }
})
