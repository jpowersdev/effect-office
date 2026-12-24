import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Zip from "effect/encoding/Zip"
import * as Option from "effect/Option"
import * as Schema from "effect/Schema"
import * as Str from "effect/String"
import * as Convert from "../src/Convert.ts"
import * as Detect from "../src/Detect.ts"
import * as Epub from "../src/Epub.ts"
import { flattenListItems, normalizeInlines, trimInlines } from "../src/internal/document.ts"
import { loadFont } from "../src/internal/fontSource.ts"
import { inspectImage } from "../src/internal/images.ts"
import {
  deflateZlib,
  pdfArray,
  pdfDict,
  pdfName,
  pdfRef,
  pdfStream,
  pdfString,
  type PdfValue,
  writePdf
} from "../src/internal/pdfObjects.ts"
import { writeZipFiles } from "../src/internal/zip.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Odp from "../src/Odp.ts"
import * as Ods from "../src/Ods.ts"
import * as Odt from "../src/Odt.ts"
import * as Pdf from "../src/Pdf.ts"
import * as Pptx from "../src/Pptx.ts"
import * as Xlsx from "../src/Xlsx.ts"
import { fixture } from "./utils.ts"

const utf8 = (s: string) => new TextEncoder().encode(s)

/** Builds a minimal valid PNG for any colorType (0=Gray, 2=RGB, 4=GrayAlpha, 6=RGBA) and scanline filter byte. */
const makePng = (
  width: number,
  height: number,
  colorType: 0 | 2 | 4 | 6,
  filterType: 0 | 1 | 2 | 3 | 4
): Effect.Effect<Uint8Array> =>
  Effect.gen(function*() {
    const bpp = colorType === 0 ? 1 : colorType === 4 ? 2 : colorType === 2 ? 3 : 4
    const raw = new Uint8Array(height * (1 + width * bpp))
    for (let y = 0; y < height; y++) {
      const rowStart = y * (1 + width * bpp)
      raw[rowStart] = filterType
      for (let x = 0; x < width * bpp; x++) {
        raw[rowStart + 1 + x] = (x * 17 + y * 31 + 10) & 0xff
      }
    }
    const idatData = yield* Effect.orDie(deflateZlib(raw))
    const makeChunk = (type: string, data: Uint8Array): Uint8Array => {
      const out = new Uint8Array(12 + data.length)
      const view = new DataView(out.buffer)
      view.setUint32(0, data.length, false)
      for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i)
      out.set(data, 8)
      return out
    }
    const ihdr = new Uint8Array(13)
    const iv = new DataView(ihdr.buffer)
    iv.setUint32(0, width, false)
    iv.setUint32(4, height, false)
    ihdr[8] = 8
    ihdr[9] = colorType
    const sig = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
    return Bytes.concat([
      sig,
      makeChunk("IHDR", ihdr),
      makeChunk("IDAT", idatData),
      makeChunk("IEND", new Uint8Array())
    ])
  })

/** Builds a minimal valid OpenType CFF (`OTTO`) or short-loca TrueType font with format 4 cmap and composite glyph. */
const makeSyntheticFont = (kind: "otf" | "ttf-composite"): Uint8Array => {
  const tables: Array<readonly [string, Uint8Array]> = []
  const pad4 = (b: Uint8Array): Uint8Array => {
    const rem = b.length % 4
    return rem === 0 ? b : Bytes.concat([b, new Uint8Array(4 - rem)])
  }

  // head (54 bytes)
  const head = new Uint8Array(54)
  const hv = new DataView(head.buffer)
  hv.setUint32(0, 0x00010000)
  hv.setUint32(12, 0x5f0f3cf5)
  hv.setUint16(18, 1000) // unitsPerEm
  hv.setInt16(36, 0)
  hv.setInt16(38, -200)
  hv.setInt16(40, 800)
  hv.setInt16(42, 800)
  hv.setInt16(50, 0) // indexToLocFormat = 0 (short 16-bit offsets)
  tables.push(["head", head])

  // hhea (36 bytes)
  const hhea = new Uint8Array(36)
  const hhv = new DataView(hhea.buffer)
  hhv.setUint32(0, 0x00010000)
  hhv.setInt16(4, 800)
  hhv.setInt16(6, -200)
  hhv.setUint16(34, 3) // numberOfHMetrics = 3
  tables.push(["hhea", hhea])

  // maxp (6 bytes for CFF, 32 bytes for TTF)
  const maxp = new Uint8Array(kind === "otf" ? 6 : 32)
  const mv = new DataView(maxp.buffer)
  mv.setUint32(0, kind === "otf" ? 0x00005000 : 0x00010000)
  mv.setUint16(4, 3) // numGlyphs = 3 (0=.notdef, 1='A', 2='B' composite referencing 1)
  tables.push(["maxp", maxp])

  // hmtx (3 * 4 bytes)
  const hmtx = new Uint8Array(12)
  const hmv = new DataView(hmtx.buffer)
  hmv.setUint16(0, 500)
  hmv.setUint16(4, 650)
  hmv.setUint16(8, 700)
  tables.push(["hmtx", hmtx])

  // name table with PostScript name (nameID=6, platformID=3, UTF-16BE)
  const psName = "SynthFont"
  const nameStr = new Uint8Array(psName.length * 2)
  const nsv = new DataView(nameStr.buffer)
  for (let i = 0; i < psName.length; i++) nsv.setUint16(i * 2, psName.charCodeAt(i))
  const nameTable = new Uint8Array(6 + 12 + nameStr.length)
  const nv = new DataView(nameTable.buffer)
  nv.setUint16(0, 0)
  nv.setUint16(2, 1) // count
  nv.setUint16(4, 18) // stringOffset
  nv.setUint16(6, 3) // platformID = Windows
  nv.setUint16(8, 1) // encodingID = Unicode BMP
  nv.setUint16(10, 0x0409)
  nv.setUint16(12, 6) // nameID = PostScript name
  nv.setUint16(14, nameStr.length)
  nv.setUint16(16, 0)
  nameTable.set(nameStr, 18)
  tables.push(["name", nameTable])

  // cmap with format 4 subtable mapping 'A' (65) -> 1, 'B' (66) -> 2
  const fmt4 = new Uint8Array(32)
  const f4 = new DataView(fmt4.buffer)
  f4.setUint16(0, 4) // format
  f4.setUint16(2, 32) // length
  f4.setUint16(6, 4) // segCountX2 = 2 segments * 2
  f4.setUint16(14, 66) // endCode[0] = 'B'
  f4.setUint16(16, 0xffff) // endCode[1]
  f4.setUint16(20, 65) // startCode[0] = 'A'
  f4.setUint16(22, 0xffff) // startCode[1]
  f4.setInt16(24, -64) // idDelta[0]: 65 + (-64) = 1, 66 + (-64) = 2
  f4.setInt16(26, 1) // idDelta[1]
  f4.setUint16(28, 0) // idRangeOffset[0]
  f4.setUint16(30, 0) // idRangeOffset[1]

  const cmap = new Uint8Array(4 + 8 + fmt4.length)
  const cv = new DataView(cmap.buffer)
  cv.setUint16(0, 0)
  cv.setUint16(2, 1) // numTables
  cv.setUint16(4, 3) // platformID
  cv.setUint16(6, 1) // encodingID
  cv.setUint32(8, 12) // offset
  cmap.set(fmt4, 12)
  tables.push(["cmap", cmap])

  if (kind === "otf") {
    tables.push(["CFF ", new Uint8Array([1, 0, 4, 1, 0, 0])])
  } else {
    // Simple glyph 0 (empty), glyph 1 (10 bytes dummy), glyph 2 (composite referencing glyph 1 with ARG_1_AND_2_ARE_WORDS + WE_HAVE_A_SCALE)
    const g1 = new Uint8Array(12)
    new DataView(g1.buffer).setInt16(0, 1) // simple glyph (1 contour)
    const g2 = new Uint8Array(20)
    const g2v = new DataView(g2.buffer)
    g2v.setInt16(0, -1) // composite glyph
    g2v.setUint16(10, 0x0001 | 0x0008) // ARG_1_AND_2_ARE_WORDS | WE_HAVE_A_SCALE
    g2v.setUint16(12, 1) // component glyphId = 1
    const glyf = Bytes.concat([g1, g2])
    const loca = new Uint8Array(8) // (numGlyphs + 1) * 2
    const lv = new DataView(loca.buffer)
    lv.setUint16(0, 0)
    lv.setUint16(2, 0) // glyph 0 empty
    lv.setUint16(4, g1.length / 2) // glyph 1: 0..12
    lv.setUint16(6, glyf.length / 2) // glyph 2: 12..32
    tables.push(["glyf", glyf])
    tables.push(["loca", loca])
  }

  tables.sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0)
  const headerSize = 12 + tables.length * 16
  let offset = headerSize
  const header = new Uint8Array(headerSize)
  const outV = new DataView(header.buffer)
  outV.setUint32(0, kind === "otf" ? 0x4f54544f : 0x00010000)
  outV.setUint16(4, tables.length)
  const bodyChunks: Array<Uint8Array> = []
  for (let i = 0; i < tables.length; i++) {
    const [tag, raw] = tables[i]!
    const padded = pad4(raw)
    const recOff = 12 + i * 16
    for (let k = 0; k < 4; k++) header[recOff + k] = tag.charCodeAt(k)
    outV.setUint32(recOff + 8, offset)
    outV.setUint32(recOff + 12, raw.length)
    bodyChunks.push(padded)
    offset += padded.length
  }
  return Bytes.concat([header, ...bodyChunks])
}

it.layer(NodeServices.layer)("Format edge cases & spec coverage", (it) => {
  it.effect("Detect covers all Office template/macro types, EPUB container fallback, and negative inputs", () =>
    Effect.gen(function*() {
      const emptyDetect = yield* Detect.detect(new Uint8Array())
      assert.strictEqual(Option.getOrUndefined(emptyDetect), undefined)
      const plainDetect = yield* Detect.detect(utf8("plain text only"))
      assert.strictEqual(Option.getOrUndefined(plainDetect), undefined)
      // Corrupt ZIP header fails gracefully to Option.none
      const corruptDetect = yield* Detect.detect(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0xff, 0xff]))
      assert.strictEqual(Option.getOrUndefined(corruptDetect), undefined)

      const ctCases: ReadonlyArray<readonly [string, Detect.FormatId]> = [
        ["wordprocessingml.template.main+xml", "dotx"],
        ["word.document.macroEnabled.main+xml", "docm"],
        ["spreadsheetml.template.main+xml", "xltx"],
        ["excel.sheet.macroEnabled.main+xml", "xlsm"],
        ["presentationml.template.main+xml", "potx"],
        ["powerpoint.presentation.macroEnabled.main+xml", "pptm"]
      ]
      for (const [ct, expected] of ctCases) {
        const archive = yield* writeZipFiles([Zip.file("[Content_Types].xml", utf8(`<Types>${ct}</Types>`))])
        const detected = yield* Detect.detect(archive)
        assert.strictEqual(Option.getOrUndefined(detected)?.format, expected)
      }

      // EPUB without mimetype falls back to META-INF/container.xml
      const epubFallback = yield* writeZipFiles([Zip.file("META-INF/container.xml", utf8("<container/>"))])
      const epubDetected = yield* Detect.detect(epubFallback)
      assert.strictEqual(Option.getOrUndefined(epubDetected)?.format, "epub")
    }))

  it.effect("Convert.pptxToMarkdown and pptxToHtml extract tables, speaker notes, formatting, and multi-paragraph titles", () =>
    Effect.gen(function*() {
      const foreignDeck = yield* fixture("foreign.pptx")
      const deck = yield* Pptx.decode(foreignDeck)
      const withExtra = Pptx.append(deck, [
        Pptx.slide("Title and Content", {
          title: [
            "Formatted Title",
            Pptx.text(" code()", { font: "Courier New" })
          ],
          body: [
            [
              Pptx.text("Bold", { bold: true }),
              " ",
              Pptx.text("Italic", { italic: true }),
              "\nNext line"
            ],
            "Second bullet"
          ],
          shapes: [
            Pptx.table(
              { x: 0.75, y: 4.5, width: 8, height: 1.8, header: true },
              [["Metric", "Value"], ["Latency", "12ms"], ["Errors", "0"]]
            )
          ]
        })
      ])
      const encoded = yield* Pptx.encode(withExtra)
      const reopened = yield* Pptx.decode(encoded)
      const md = reopened.pipe(Convert.pptxToMarkdown, Markdown.encodeString)
      const html = Convert.pptxToHtml(reopened)
      assert.isTrue(Str.includes("` code()`")(md) || Str.includes("code()")(md))
      assert.isTrue(Str.includes("**Bold**")(md))
      assert.isTrue(Str.includes("*Italic*")(md))
      assert.isTrue(Str.includes("**Metric**")(md))
      assert.isTrue(Str.includes("Latency")(md))
      assert.isTrue(Str.includes("12ms")(md))
      assert.isTrue(Str.includes("<table>")(html))
    }))

  it.effect("Ods records, appendRecords, toCsv BOM, addSheetFromCsv, removeSheet, and Odf error paths", () =>
    Effect.gen(function*() {
      const RowSchema = Schema.Struct({
        Name: Schema.String,
        Score: Schema.Finite,
        Active: Schema.Boolean
      })

      // Empty sheet gets header row on appendRecords
      let wb = Ods.empty.pipe(Ods.addSheet("Scores", []))
      wb = yield* Ods.appendRecords(wb, "Scores", RowSchema, [
        { Name: "Ada", Score: 99, Active: true },
        { Name: "Grace", Score: 100, Active: false }
      ])
      const decoded = yield* Ods.records(wb, "Scores", RowSchema)
      assert.deepStrictEqual(decoded, [
        { Name: "Ada", Score: 99, Active: true },
        { Name: "Grace", Score: 100, Active: false }
      ])

      // Missing column fails with NotFound
      const ExtraSchema = Schema.Struct({ MissingCol: Schema.String })
      const missingColErr = yield* wb.pipe(
        Ods.appendRecords("Scores", ExtraSchema, [{ MissingCol: "x" }]),
        Effect.flip
      )
      assert.strictEqual(missingColErr._tag, "OfficeError")

      // toCsv with BOM and empty sheet BOM
      const csvBom = yield* Ods.toCsv(wb, "Scores", { bom: true })
      assert.isTrue(Str.startsWith("\uFEFFName,Score,Active")(csvBom))
      const withEmpty = Ods.addSheet(wb, "Blank", [])
      const blankCsvBom = yield* Ods.toCsv(withEmpty, "Blank", { bom: true })
      assert.strictEqual(blankCsvBom, "\uFEFF")

      // addSheetFromCsv with parseNumbers: false + duplicate sheet error + removeSheet
      const fromCsv = yield* Ods.addSheetFromCsv(withEmpty, "Raw", "Code,Val\n007,42\n", { parseNumbers: false })
      assert.deepStrictEqual(Ods.rows(fromCsv, "Raw"), [["Code", "Val"], ["007", "42"]])
      const dupErr = yield* fromCsv.pipe(Ods.addSheetFromCsv("Raw", "A\n1\n"), Effect.flip)
      assert.strictEqual(dupErr._tag, "OfficeError")
      const removed = Ods.removeSheet(fromCsv, "Blank")
      assert.isFalse(removed.pipe(Ods.sheetNames, Arr.contains("Blank")))

      // Convert.markdownToOdt covers CodeBlock, Blockquote, List, Table, Rule
      const richMd = Markdown.decodeString(
        "# Title\n\n> Quoted\n\n```ts\nconst x = 1\n```\n\n- a\n- b\n\n1. one\n2. two\n\n| K | V |\n| - | - |\n| x | 1 |\n\n---\n"
      )
      const odt = Convert.markdownToOdt(richMd)
      const odtBytes = yield* Odt.encode(odt)
      const odtBack = yield* Odt.decode(odtBytes)
      assert.isTrue(Odt.nodes(odtBack).length >= 5)

      // ODF decode error paths: wrong mimetype, missing content.xml, missing body element
      const wrongMime = yield* writeZipFiles([
        Zip.file("mimetype", utf8("application/vnd.oasis.opendocument.spreadsheet"), { method: "Store" }),
        Zip.file("content.xml", utf8("<office:document-content/>"))
      ])
      assert.strictEqual((yield* Effect.flip(Odt.decode(wrongMime))).reason._tag, "Unsupported")
      const noContent = yield* writeZipFiles([
        Zip.file("mimetype", utf8("application/vnd.oasis.opendocument.text"), { method: "Store" })
      ])
      assert.strictEqual((yield* Effect.flip(Odt.decode(noContent))).reason._tag, "MissingPart")
      const badBody = yield* writeZipFiles([
        Zip.file("mimetype", utf8("application/vnd.oasis.opendocument.presentation"), { method: "Store" }),
        Zip.file("content.xml", utf8("<office:document-content><office:body/></office:document-content>"))
      ])
      assert.strictEqual((yield* Effect.flip(Odp.decode(badBody))).reason._tag, "Unsupported")
    }))

  it.effect("Xlsx styles, custom number formats, formulas, dates, booleans, removeSheet, and CSV BOM", () =>
    Effect.gen(function*() {
      const date = DateTime.makeUnsafe("2026-06-15T12:30:00Z")
      let wb = Xlsx.empty.pipe(
        Xlsx.addSheet("Data", [
          [
            Xlsx.styled("Metric", {
              bold: true,
              italic: true,
              size: 12,
              color: "FFFFFF",
              fill: "0F172A",
              align: "center"
            }),
            Xlsx.styled("Value", { bold: true, align: "right" }),
            "Flag",
            "When",
            "Formula"
          ],
          [
            "Revenue",
            Xlsx.styled(1234.5, { format: "$#,##0.00" }),
            true,
            date,
            Xlsx.formula("B2*2")
          ],
          [
            "Margin",
            Xlsx.styled(0.42, { format: "0%" }),
            false,
            null,
            Xlsx.styled(100, { format: "$#,##0.00" })
          ]
        ])
      )
      assert.deepStrictEqual(Xlsx.sheetNames(wb), ["Data"])
      wb = Xlsx.setCells(wb, "Data", { A4: "Total" })
      assert.strictEqual(wb.pipe(Xlsx.cell("Data", "A4"), Option.getOrUndefined)?.value, "Total")
      assert.strictEqual(wb.pipe(Xlsx.cell("Data", "C2"), Option.getOrUndefined)?.value, true)

      const csvBom = yield* Xlsx.toCsv(wb, "Data", { bom: true })
      assert.isTrue(Str.startsWith("\uFEFFMetric,Value,Flag,When,Formula")(csvBom))
      assert.isTrue(Str.includes("TRUE")(csvBom))
      assert.isTrue(Str.includes("FALSE")(csvBom))

      const bytes = yield* Xlsx.encode(wb)
      const reopened = yield* Xlsx.decode(bytes)
      assert.strictEqual(Xlsx.rows(reopened, "Data").length, 4)

      // Empty workbook cannot be encoded
      const emptyErr = yield* Xlsx.empty.pipe(Xlsx.encode, Effect.flip)
      assert.strictEqual(emptyErr.reason._tag, "Unsupported")
    }))

  it.effect("Pdf multi-page paragraph split, all PNG color/filter modes, OTF & composite TTF fonts, and CMap/operator edge cases", () =>
    Effect.gen(function*() {
      // 1. Multi-page paragraph splitting in Pdf.flow (single paragraph taller than 1 page)
      const giantPara = Str.repeat(120)(
        "Long flowing paragraph sentence designed to exceed a single US Letter page height cleanly. "
      )
      const flowed = Pdf.empty.pipe(
        Pdf.append(
          Pdf.flow([Pdf.paragraph(giantPara, { size: 12 })], { height: 260, footer: (p, n) => `Page ${p}/${n}` })
        )
      )
      const flowedBytes = yield* Pdf.encode(flowed)
      const flowedBack = yield* Pdf.decode(flowedBytes)
      assert.isTrue(Pdf.pages(flowedBack).length >= 3)

      // 2. Grayscale, Gray+Alpha, RGB, and RGBA PNGs with all 5 PNG filter types (None, Sub, Up, Average, Paeth)
      const pngs = yield* Effect.all([
        makePng(4, 4, 0, 0),
        makePng(4, 4, 2, 1),
        makePng(4, 4, 4, 2),
        makePng(4, 4, 6, 3),
        makePng(4, 4, 2, 4)
      ], { concurrency: 1 })
      const imgDoc = Pdf.empty.pipe(
        Pdf.append([Pdf.page(Arr.map(pngs, (p) => Pdf.image(p, { width: 40 })))])
      )
      const imgPdfBytes = yield* Pdf.encode(imgDoc)
      const imgReopened = yield* Pdf.decode(imgPdfBytes)
      assert.strictEqual(Pdf.pages(imgReopened).length, 1)

      // 3. Synthetic CFF/OTF font & short-loca composite TrueType font + invalid font rejection
      const otfBytes = makeSyntheticFont("otf")
      const ttfCompBytes = makeSyntheticFont("ttf-composite")
      const fontDoc = Pdf.empty.pipe(
        Pdf.registerFont("SynthOtf", otfBytes),
        Pdf.registerFont("SynthTtf", ttfCompBytes),
        Pdf.append([
          Pdf.page([
            Pdf.paragraph("AB", { font: "SynthOtf", size: 12 }),
            Pdf.paragraph("BA", { font: "SynthTtf", size: 12 })
          ])
        ])
      )
      const fontPdfBytes = yield* Pdf.encode(fontDoc)
      const fontPdfBack = yield* Pdf.decode(fontPdfBytes)
      const extractedFontText = yield* Pdf.text(fontPdfBack)
      assert.isTrue(Str.includes("AB")(extractedFontText))
      assert.isTrue(Str.includes("BA")(extractedFontText))

      assert.strictEqual((yield* Effect.flip(loadFont(new Uint8Array([1, 2, 3])))).reason._tag, "Unsupported")
      assert.strictEqual((yield* Effect.flip(loadFont(new Uint8Array(64)))).reason._tag, "Unsupported")

      // 4. Raw PDF with literal escapes (\b\f\r\t\n, octal, line continuation, nested parens), bfrange array CMap, and multi-stream /Contents
      const cmapBody = [
        "begincmap",
        "1 beginbfrange",
        "<01> <02> [<0041> <0042>]",
        "endbfrange",
        "endcmap"
      ].join("\n")
      const s1 = utf8(
        "BT /F1 12 Tf 72 720 Td (Hello \\(world\\)\\t\\b\\f\\\n\\101) Tj 0 -14 TD (Line2) ' T* /F2 12 Tf <0102> Tj ET"
      )
      const s2 = utf8("BT /F1 12 Tf 72 650 Td [(Part) -250 (Two)] TJ ET")
      const objects = new Map<number, PdfValue>([
        [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)]])],
        [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
        [
          3,
          pdfDict([
            ["Type", pdfName("Page")],
            ["Parent", pdfRef(2)],
            ["MediaBox", pdfArray([0, 0, 612, 792])],
            ["Resources", pdfDict([["Font", pdfDict([["F1", pdfRef(4)], ["F2", pdfRef(5)]])]])],
            ["Contents", pdfArray([pdfRef(7), pdfRef(8)])]
          ])
        ],
        [4, pdfDict([["Type", pdfName("Font")], ["Subtype", pdfName("Type1")], ["BaseFont", pdfName("Helvetica")]])],
        [5, pdfDict([["Type", pdfName("Font")], ["Subtype", pdfName("Type1")], ["ToUnicode", pdfRef(6)]])],
        [6, pdfStream([], utf8(cmapBody))],
        [7, pdfStream([], s1)],
        [8, pdfStream([], s2)],
        [9, pdfDict([["Title", pdfString("EFBBBF55544638", true)]])]
      ])
      const customPdf = writePdf(objects, 1, 9)
      const parsedCustom = yield* Pdf.decode(customPdf)
      assert.strictEqual(parsedCustom.metadata.title, "UTF8")
      const customText = yield* Pdf.text(parsedCustom)
      assert.isTrue(Str.includes("Hello (world)")(customText))
      assert.isTrue(Str.includes("Line2")(customText))
      assert.isTrue(Str.includes("AB")(customText))
      assert.isTrue(Str.includes("Part Two")(customText))
    }))

  it.effect("Epub error paths: missing container.xml, missing rootfile, missing OPF", () =>
    Effect.gen(function*() {
      const emptyZip = yield* writeZipFiles([Zip.file("dummy.txt", utf8("hi"))])
      assert.strictEqual((yield* Effect.flip(Epub.decode(emptyZip))).reason._tag, "MissingPart")

      const noRootfile = yield* writeZipFiles([Zip.file("META-INF/container.xml", utf8("<container/>"))])
      assert.strictEqual((yield* Effect.flip(Epub.decode(noRootfile))).reason._tag, "MissingPart")

      const missingOpf = yield* writeZipFiles([
        Zip.file(
          "META-INF/container.xml",
          utf8("<container><rootfiles><rootfile full-path=\"OEBPS/content.opf\"/></rootfiles></container>")
        )
      ])
      assert.strictEqual((yield* Effect.flip(Epub.decode(missingOpf))).reason._tag, "MissingPart")
    }))

  it.effect("covers in-memory Pdf.text extraction, Pdf.appendFlow, image/Ods error paths, and IR normalization", () =>
    Effect.gen(function*() {
      // In-memory block page text extraction (paragraphs, bullets, numbered, table, rule, footer)
      const inMemory = Pdf.empty.pipe(
        Pdf.setMetadata({ title: "Memo", author: "Ada", subject: "Testing" }),
        Pdf.append([
          Pdf.page(
            [
              Pdf.paragraph("Serif Bold Italic", { font: "serif", bold: true, italic: true, align: "center" }),
              Pdf.paragraph("Right Aligned", { font: "serif", italic: true, align: "right" }),
              Pdf.bullets(["Alpha", "Beta"]),
              { _tag: "List", kind: "number", items: ["Three", "Four"], start: 3 },
              Pdf.table([["A", "B"], ["1", "2"]]),
              Pdf.rule()
            ],
            { footer: "Confidential" }
          )
        ])
      )
      const memText = yield* Pdf.text(inMemory)
      assert.isTrue(Str.includes("Serif Bold Italic")(memText))
      assert.isTrue(Str.includes("• Alpha")(memText))
      assert.isTrue(Str.includes("3. Three")(memText))
      assert.isTrue(Str.includes("A\tB")(memText))
      assert.isTrue(Str.includes("Confidential")(memText))

      // Round-trip encoded serif/subject metadata too
      const memBytes = yield* Pdf.encode(inMemory)
      const memReopened = yield* Pdf.decode(memBytes)
      assert.strictEqual(memReopened.metadata.subject, "Testing")

      // Image inspection error paths (unsupported, zero-dim PNG, truncated JPEG)
      assert.throws(() => inspectImage(utf8("not an image")))
      const zeroPng = new Uint8Array(24)
      zeroPng.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
      assert.throws(() => inspectImage(zeroPng))
      assert.throws(() => inspectImage(new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0x00, 0x04, 0x00, 0x00, 0xff, 0xd9])))
      assert.throws(() =>
        inspectImage(
          new Uint8Array([0xff, 0xd8, 0xff, 0xc0, 0x00, 0x0b, 0x08, 0x00, 0x00, 0x00, 0x00, 0x03, 0x01, 0x11, 0x00])
        )
      )

      // Ods error paths (missing sheet & empty records)
      const RowSchema = Schema.Struct({ A: Schema.String })
      assert.throws(() => Ods.rows(Ods.empty, "Nope"))
      assert.strictEqual((yield* Ods.empty.pipe(Ods.records("Nope", RowSchema), Effect.flip))._tag, "OfficeError")
      assert.strictEqual(
        (yield* Ods.empty.pipe(Ods.appendRecords("Nope", RowSchema, [{ A: "x" }]), Effect.flip))._tag,
        "OfficeError"
      )
      assert.strictEqual((yield* Ods.empty.pipe(Ods.toCsv("Nope"), Effect.flip))._tag, "OfficeError")
      const blankOds = Ods.addSheet(Ods.empty, "Empty", [])
      const emptyRecs = yield* Ods.records(blankOds, "Empty", RowSchema)
      assert.deepStrictEqual(emptyRecs, [])
      const unchanged = yield* Ods.appendRecords(blankOds, "Empty", RowSchema, [])
      assert.strictEqual(unchanged, blankOds)

      // IR normalizeInlines / trimInlines / flattenListItems edge cases
      const norm = normalizeInlines([
        { _tag: "Text", text: "" },
        { _tag: "Strong", children: [] },
        { _tag: "Link", url: "https://a.test", children: [] },
        { _tag: "Code", code: "" },
        { _tag: "Text", text: "   " },
        { _tag: "Text", text: "hi" },
        { _tag: "Text", text: "   " }
      ])
      assert.strictEqual(norm.length, 1)
      assert.deepStrictEqual(
        trimInlines([{ _tag: "Text", text: "  " }, { _tag: "Code", code: "x" }, { _tag: "Text", text: "  " }]),
        [
          { _tag: "Code", code: "x" }
        ]
      )
      const flat = flattenListItems([
        [
          { _tag: "CodeBlock", code: "c()" },
          { _tag: "Blockquote", blocks: [{ _tag: "Paragraph", children: [{ _tag: "Text", text: "q" }] }] },
          { _tag: "List", ordered: false, items: [[{ _tag: "Paragraph", children: [{ _tag: "Text", text: "sub" }] }]] },
          { _tag: "Rule" }
        ]
      ])
      assert.strictEqual(flat.length, 3)
    }))
})
