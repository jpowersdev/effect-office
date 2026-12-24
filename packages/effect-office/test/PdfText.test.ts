import { assert, describe, it } from "@effect/vitest"
import * as Effect from "effect/Effect"
import {
  decodeStreamData,
  pdfArray,
  pdfDict,
  pdfName,
  pdfRef,
  pdfStream,
  type PdfValue,
  readPdfLiteralBytes,
  writePdf
} from "../src/internal/pdfObjects.ts"
import * as Pdf from "../src/Pdf.ts"

const ascii = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0))
const latin1 = new TextDecoder("latin1")

const decodeWith = (filter: string, data: Uint8Array) =>
  decodeStreamData(pdfStream([["Filter", pdfName(filter)]], data)).pipe(Effect.map((bytes) => latin1.decode(bytes)))

const helvetica = pdfDict([
  ["Type", pdfName("Font")],
  ["Subtype", pdfName("Type1")],
  ["BaseFont", pdfName("Helvetica")]
])

/** Extracts the text of a one-page PDF whose page draws `content` with `font` as /F1. */
const pageText = (
  content: string,
  options: { readonly font?: PdfValue | undefined; readonly objects?: ReadonlyArray<readonly [number, PdfValue]> } = {}
) =>
  Effect.gen(function*() {
    const resources = pdfDict([
      ["Font", pdfDict([["F1", options.font ?? helvetica]])],
      ["XObject", pdfDict([["X1", pdfRef(5)]])]
    ])
    const objects = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 612, 792])],
          ["Resources", resources],
          ["Contents", pdfRef(4)]
        ])
      ],
      [4, pdfStream([], ascii(content))],
      ...(options.objects ?? [])
    ])
    const doc = yield* Pdf.decode(writePdf(objects, 1))
    const pages = yield* Pdf.extractText(doc)
    return pages[0]
  })

describe("PDF stream filters", () => {
  it.effect("decodes ASCIIHexDecode, padding an odd final digit", () =>
    Effect.gen(function*() {
      const text = yield* decodeWith("ASCIIHexDecode", ascii("48 65 6c6C\n6f7>"))
      assert.strictEqual(text, "Hellop")
    }))

  it.effect("decodes LZWDecode with the early change", () =>
    Effect.gen(function*() {
      // The example in ISO 32000-1, 7.4.4.2
      const data = Uint8Array.of(0x80, 0x0b, 0x60, 0x50, 0x22, 0x0c, 0x0c, 0x85, 0x01)
      const text = yield* decodeWith("LZWDecode", data)
      assert.strictEqual(text, "-----A---B")
    }))

  it.effect("decodes RunLengthDecode literal and repeated runs", () =>
    Effect.gen(function*() {
      const data = Uint8Array.of(2, 0x61, 0x62, 0x63, 254, 0x78, 128)
      const text = yield* decodeWith("RunLengthDecode", data)
      assert.strictEqual(text, "abcxxx")
    }))

  it.effect("accepts abbreviated filter names", () =>
    Effect.gen(function*() {
      const text = yield* decodeWith("AHx", ascii("6869>"))
      assert.strictEqual(text, "hi")
    }))
})

describe("PDF literal strings", () => {
  it("joins lines continued with a backslash and reads a bare CR as LF", () => {
    const [bytes] = readPdfLiteralBytes(ascii("(ab\\\r\ncd\\\ref\rg)"), 0)
    assert.strictEqual(latin1.decode(bytes), "abcdef\ng")
  })
})

describe("PDF text extraction", () => {
  it.effect("puts a space where the gap between glyphs is wider than a word space", () =>
    Effect.gen(function*() {
      const text = yield* pageText("BT /F1 12 Tf 72 720 Td (Total) Tj 40 0 Td (hours) Tj ET")
      assert.strictEqual(text, "Total hours")
    }))

  it.effect("keeps letters set with character spacing in one word", () =>
    Effect.gen(function*() {
      const text = yield* pageText("BT /F1 12 Tf 72 720 Td 4 Tc (Model) Tj ET")
      assert.strictEqual(text, "Model")
    }))

  it.effect("keeps letters in one word when TJ cancels the character spacing", () =>
    Effect.gen(function*() {
      const content = "BT /F1 12 Tf 72 720 Td 4 Tc [(M) 333 (o) 333 (d) 333 (e) 333 (l)] TJ ET"
      const text = yield* pageText(content)
      assert.strictEqual(text, "Model")
    }))

  it.effect("starts a new line when the baseline moves down", () =>
    Effect.gen(function*() {
      const text = yield* pageText("BT /F1 12 Tf 14 TL 72 720 Td (One) Tj T* (Two) Tj ET")
      assert.strictEqual(text, "One\nTwo")
    }))

  it.effect("reads text drawn by a form XObject", () =>
    Effect.gen(function*() {
      const form = pdfStream(
        [["Subtype", pdfName("Form")], ["BBox", pdfArray([0, 0, 612, 792])]],
        ascii("BT /F1 12 Tf 72 700 Td (Inside) Tj ET")
      )
      const text = yield* pageText("BT /F1 12 Tf 72 720 Td (Outside) Tj ET /X1 Do", { objects: [[5, form]] })
      assert.strictEqual(text, "Outside\nInside")
    }))

  it.effect("reads the text that marked content says it stands for", () =>
    Effect.gen(function*() {
      const text = yield* pageText(
        "BT /F1 12 Tf 72 720 Td /Span <</ActualText (Total)>> BDC (xq) Tj EMC ( ) Tj " +
          "/Span <</ActualText <FEFF20AC>>> BDC (E) Tj EMC (5) Tj ET"
      )
      assert.strictEqual(text, "Total €5")
    }))

  it.effect("keeps a hyphen at the end of a line that stands for a soft one", () =>
    Effect.gen(function*() {
      const text = yield* pageText(
        "BT /F1 12 Tf 72 720 Td (time) Tj /Span <</ActualText <FEFF00AD>>> BDC (-) Tj EMC ET"
      )
      assert.strictEqual(text, "time-")
    }))

  it.effect("keeps text inside marked content that never ends", () =>
    Effect.gen(function*() {
      const text = yield* pageText("BT /F1 12 Tf 72 720 Td /Span <</ActualText (No)>> BDC (Shown) Tj ET")
      assert.strictEqual(text, "Shown")
    }))

  it.effect("reads a space that only its marked content names", () =>
    Effect.gen(function*() {
      const text = yield* pageText(
        "BT /F1 12 Tf 72 720 Td (two) Tj /Span <</ActualText ( )>> BDC <01> Tj EMC (words) Tj ET"
      )
      assert.strictEqual(text, "two words")
    }))

  it.effect("decodes a MacRomanEncoding font", () =>
    Effect.gen(function*() {
      const font = pdfDict([
        ["Type", pdfName("Font")],
        ["Subtype", pdfName("Type1")],
        ["BaseFont", pdfName("Helvetica")],
        ["Encoding", pdfName("MacRomanEncoding")]
      ])
      const text = yield* pageText("BT /F1 12 Tf 72 720 Td (caf\\216 \\333) Tj ET", { font })
      assert.strictEqual(text, "café €")
    }))

  it.effect("reads the unused codes of WinAnsiEncoding as bullets", () =>
    Effect.gen(function*() {
      const font = pdfDict([
        ["Type", pdfName("Font")],
        ["Subtype", pdfName("Type1")],
        ["BaseFont", pdfName("Helvetica")],
        ["Encoding", pdfName("WinAnsiEncoding")]
      ])
      const text = yield* pageText("BT /F1 12 Tf 72 720 Td (\\177 \\201 \\225 \\200) Tj ET", { font })
      assert.strictEqual(text, "• • • €")
    }))

  it.effect("maps Differences glyph names through the glyph list", () =>
    Effect.gen(function*() {
      const font = pdfDict([
        ["Type", pdfName("Font")],
        ["Subtype", pdfName("Type1")],
        ["BaseFont", pdfName("Helvetica")],
        [
          "Encoding",
          pdfDict([["Differences", pdfArray([1, pdfName("uni00E9"), pdfName("f_i"), pdfName("eacute.sc")])]])
        ]
      ])
      const text = yield* pageText("BT /F1 12 Tf 72 720 Td (\\001\\002\\003) Tj ET", { font })
      assert.strictEqual(text, "éfié")
    }))

  it.effect("expands ligatures that ToUnicode maps to presentation forms", () =>
    Effect.gen(function*() {
      const cmap = "begincmap\n1 begincodespacerange <0000> <FFFF> endcodespacerange\n"
        + "2 beginbfchar <0001> <FB01> <0002> <0063> endbfchar\nendcmap"
      const font = pdfDict([
        ["Type", pdfName("Font")],
        ["Subtype", pdfName("Type0")],
        ["BaseFont", pdfName("Custom")],
        ["Encoding", pdfName("Identity-H")],
        ["ToUnicode", pdfRef(6)]
      ])
      const text = yield* pageText("BT /F1 12 Tf 72 720 Td <00010002> Tj ET", {
        font,
        objects: [[6, pdfStream([], ascii(cmap))]]
      })
      assert.strictEqual(text, "fic")
    }))
})
