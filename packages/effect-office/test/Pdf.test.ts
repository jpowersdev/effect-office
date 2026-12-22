import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import * as Str from "effect/String"
import * as fs from "node:fs"
import {
  aesCbcEncryptNoPad,
  computeEncryptionKey,
  computeObjectKey,
  computeR6Hash,
  computeUserEntry,
  rc4
} from "../src/internal/pdfCrypto.ts"
import {
  deflateZlib,
  isArray,
  isDict,
  isRef,
  parsePdf,
  pdfArray,
  pdfDict,
  pdfName,
  pdfRef,
  pdfStream,
  pdfString,
  type PdfValue,
  writePdf
} from "../src/internal/pdfObjects.ts"
import { parseFont, subsetTrueType } from "../src/internal/ttf.ts"
import { OfficeError } from "../src/OfficeError.ts"
import * as Pdf from "../src/Pdf.ts"

it.effect("generates, decodes, duplicates, removes, and merges PDF pages", () =>
  Effect.gen(function*() {
    const first = Pdf.empty.pipe(
      Pdf.setMetadata({ title: "Part One", author: "Tester" }),
      Pdf.append([
        Pdf.page([
          Pdf.title("Page 1"),
          Pdf.paragraph("Hello from Effect PDF."),
          Pdf.table([["Key", "Value"], ["Mode", "Immutable"]], { header: true })
        ]),
        Pdf.page([Pdf.title("Page 2 — drop me")])
      ])
    )
    const firstBytes = yield* Pdf.encode(first)
    assert.strictEqual(new TextDecoder().decode(firstBytes.subarray(0, 5)), "%PDF-")

    const decoded = yield* Pdf.decode(firstBytes)
    assert.strictEqual(Pdf.pages(decoded).length, 2)
    assert.strictEqual(decoded.metadata.title, "Part One")

    // Keep page 0, drop page 1, and append a new page
    const edited = decoded.pipe(
      Pdf.flatMap((page) => page.index === 0 ? [page] : []),
      Pdf.append([Pdf.page([Pdf.title("Inserted Page")], { width: 595, height: 842 })])
    )
    const merged = Pdf.merge([edited, decoded])
    const saved = yield* Pdf.encode(merged)
    const reopened = yield* Pdf.decode(saved)
    assert.deepStrictEqual(
      reopened.pipe(Pdf.pages, Arr.map((p) => [p.width, p.height])),
      [[612, 792], [595, 842], [612, 792], [612, 792]]
    )
  }))

it.effect("decodes PDF 1.5+ cross-reference streams with PNG predictor and /ObjStm object streams", () =>
  Effect.gen(function*() {
    // Build a genuine PDF 1.5 file where Catalog (1), Pages (2), and Page (3) live inside ObjStm (4)
    // and the cross-reference table is a compressed /Type /XRef stream (5) with /Predictor 12 (PNG Up)
    const obj1 = "<< /Type /Catalog /Pages 2 0 R >>"
    const obj2 = "<< /Type /Pages /Kids [3 0 R] /Count 1 >>"
    const obj3 = "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 500 700] >>"
    const body = `${obj1}\n${obj2}\n${obj3}`
    const off1 = 0
    const off2 = obj1.length + 1
    const off3 = off2 + obj2.length + 1
    const objStmHeader = `1 ${off1} 2 ${off2} 3 ${off3}\n`
    const objStmRaw = new TextEncoder().encode(`${objStmHeader}${body}`)
    const objStmCompressed = yield* deflateZlib(objStmRaw)

    const enc = (s: string) => new TextEncoder().encode(s)
    const headerBytes = enc("%PDF-1.5\n")
    const obj4Offset = headerBytes.length
    const obj4Head = enc(
      `4 0 obj\n<< /Type /ObjStm /N 3 /First ${objStmHeader.length} /Filter /FlateDecode /Length ${objStmCompressed.length} >>\nstream\n`
    )
    const obj4Tail = enc("\nendstream\nendobj\n")
    const xrefOffset = obj4Offset + obj4Head.length + objStmCompressed.length + obj4Tail.length

    // 6 entries (ids 0..5) with W=[1, 2, 1] (4 bytes per row), PNG Up predictor (filter byte = 2)
    const rawRows = [
      [0, 0, 0, 255], // 0: free
      [2, 0, 4, 0], // 1: in ObjStm 4 index 0
      [2, 0, 4, 1], // 2: in ObjStm 4 index 1
      [2, 0, 4, 2], // 3: in ObjStm 4 index 2
      [1, (obj4Offset >> 8) & 0xff, obj4Offset & 0xff, 0], // 4: uncompressed ObjStm
      [1, (xrefOffset >> 8) & 0xff, xrefOffset & 0xff, 0] // 5: XRef stream itself
    ]
    const filtered = new Uint8Array(rawRows.length * 5)
    let prev = [0, 0, 0, 0]
    for (let r = 0; r < rawRows.length; r++) {
      const row = rawRows[r]!
      filtered[r * 5] = 2 // PNG Up
      for (let c = 0; c < 4; c++) filtered[r * 5 + 1 + c] = (row[c]! - prev[c]!) & 0xff
      prev = row
    }
    const xrefCompressed = yield* deflateZlib(filtered)
    const obj5Head = enc(
      `5 0 obj\n<< /Type /XRef /Size 6 /Root 1 0 R /W [1 2 1] /Filter /FlateDecode /DecodeParms << /Predictor 12 /Columns 4 >> /Length ${xrefCompressed.length} >>\nstream\n`
    )
    const obj5Tail = enc(`\nendstream\nendobj\nstartxref\n${xrefOffset}\n%%EOF\n`)

    const parts = [headerBytes, obj4Head, objStmCompressed, obj4Tail, obj5Head, xrefCompressed, obj5Tail]
    const total = Arr.reduce(parts, 0, (sum, p) => sum + p.length)
    const pdfBytes = new Uint8Array(total)
    let cursor = 0
    for (const part of parts) {
      pdfBytes.set(part, cursor)
      cursor += part.length
    }

    const decoded = yield* Pdf.decode(pdfBytes)
    assert.deepStrictEqual(
      decoded.pipe(Pdf.pages, Arr.map((p) => [p.width, p.height])),
      [[500, 700]]
    )
    const reencoded = yield* Pdf.encode(decoded)
    const reparsed = yield* Pdf.decode(reencoded)
    assert.strictEqual(Pdf.pages(reparsed).length, 1)
  }))

it.effect("auto-paginates long paragraphs, numbered lists, and tables with repeated headers via Pdf.flow", () =>
  Effect.gen(function*() {
    const blocks: ReadonlyArray<Pdf.Block> = [
      Pdf.title("Quarterly Report"),
      ...Arr.makeBy(12, (i) =>
        Pdf.paragraph(
          `Section ${
            i + 1
          }: Effect builds resilient TypeScript systems with typed errors, structured concurrency, and scoped resources.`
        )),
      Pdf.numbered(Arr.makeBy(20, (i) => `Checklist item ${i + 1}`)),
      Pdf.table(
        [
          ["ID", "Description"],
          ...Arr.makeBy(35, (i) => [`ROW-${i + 1}`, `Detail row number ${i + 1}`])
        ],
        { header: true, stripeFill: "F8FAFC" }
      )
    ]

    const flowed = Pdf.flow(blocks, { footer: (p, n) => `Page ${p} of ${n}` })
    assert.isAbove(flowed.length, 2)
    assert.strictEqual(flowed[0]?.footer, `Page 1 of ${flowed.length}`)
    assert.strictEqual(flowed[flowed.length - 1]?.footer, `Page ${flowed.length} of ${flowed.length}`)

    // Continuation tables repeat the header row
    const tables = Arr.flatMap(flowed, (p) => Arr.filter(p.blocks, (b) => b._tag === "Table"))
    assert.isAbove(tables.length, 1)
    for (const tbl of tables) {
      assert.deepStrictEqual(tbl.rows[0], ["ID", "Description"])
    }

    const bytes = yield* Pdf.empty.pipe(Pdf.append(flowed), Pdf.encode)
    const reopened = yield* Pdf.decode(bytes)
    assert.strictEqual(Pdf.pages(reopened).length, flowed.length)
  }))

it.effect("extracts text from generated PDFs, examples/cheatsheet.pdf, and ToUnicode CMaps", () =>
  Effect.gen(function*() {
    const raw = fs.readFileSync(`${import.meta.dirname}/../../../examples/cheatsheet.pdf`)
    const cheatsheet = yield* Pdf.decode(new Uint8Array(raw))
    const extracted = yield* Pdf.text(cheatsheet)
    assert.include(extracted, "Effect 4.2 Quick Reference")
    assert.include(extracted, "• Csv, Json5, Jsonc")

    // Synthetic PDF with a /ToUnicode CMap (bfchar + bfrange) and TJ kerning array
    const cmap = `
/CIDInit /ProcSet findresource begin
begincmap
1 beginbfchar
<0001> <0048>
endbfchar
1 beginbfrange
<0002> <0003> <0069>
endbfrange
endcmap
`
    const content = `BT /F1 12 Tf 1 0 0 1 72 720 Tm [<00010002> -250 <0003>] TJ ET`
    const objs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)]])],
      [
        2,
        pdfDict([["Type", pdfName("Pages")], ["Kids", { _tag: "Array" as const, items: [pdfRef(3)] }], ["Count", 1]])
      ],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", { _tag: "Array" as const, items: [0, 0, 612, 792] }],
          ["Resources", pdfDict([["Font", pdfDict([["F1", pdfRef(4)]])]])],
          ["Contents", pdfRef(6)]
        ])
      ],
      [
        4,
        pdfDict([
          ["Type", pdfName("Font")],
          ["Subtype", pdfName("Type0")],
          ["BaseFont", pdfName("CustomFont")],
          ["ToUnicode", pdfRef(5)]
        ])
      ],
      [5, pdfStream([], new TextEncoder().encode(cmap))],
      [6, pdfStream([], new TextEncoder().encode(content))]
    ])
    const pdfBytes = writePdf(objs, 1)
    const decoded = yield* Pdf.decode(pdfBytes)
    const perPage = yield* Pdf.extractText(decoded)
    assert.deepStrictEqual(perPage, ["Hi j"])
  }))

const buildMinimalTtf = (codePoints: ReadonlyArray<number>): Uint8Array => {
  const numGlyphs = codePoints.length + 1
  const pad4 = (n: number) => (n + 3) & ~3

  const head = new Uint8Array(54)
  const headV = new DataView(head.buffer)
  headV.setUint32(0, 0x00010000)
  headV.setUint32(12, 0x5f0f3cf5)
  headV.setUint16(18, 1000)
  headV.setInt16(36, 0)
  headV.setInt16(38, -200)
  headV.setInt16(40, 800)
  headV.setInt16(42, 800)
  headV.setInt16(50, 1)

  const hhea = new Uint8Array(36)
  const hheaV = new DataView(hhea.buffer)
  hheaV.setUint32(0, 0x00010000)
  hheaV.setInt16(4, 800)
  hheaV.setInt16(6, -200)
  hheaV.setUint16(34, numGlyphs)

  const maxp = new Uint8Array(32)
  const maxpV = new DataView(maxp.buffer)
  maxpV.setUint32(0, 0x00010000)
  maxpV.setUint16(4, numGlyphs)

  const hmtx = new Uint8Array(numGlyphs * 4)
  const hmtxV = new DataView(hmtx.buffer)
  for (let g = 0; g < numGlyphs; g++) hmtxV.setUint16(g * 4, 600)

  const glyphSize = 20
  const glyf = new Uint8Array(numGlyphs * glyphSize)
  const loca = new Uint8Array((numGlyphs + 1) * 4)
  const locaV = new DataView(loca.buffer)
  for (let g = 0; g < numGlyphs; g++) {
    locaV.setUint32(g * 4, g * glyphSize)
    const gv = new DataView(glyf.buffer, g * glyphSize, glyphSize)
    gv.setInt16(0, 1)
    gv.setInt16(6, 500)
    gv.setInt16(8, 700)
  }
  locaV.setUint32(numGlyphs * 4, numGlyphs * glyphSize)

  const psName = "TestSans"
  const name = new Uint8Array(6 + 12 + psName.length)
  const nameV = new DataView(name.buffer)
  nameV.setUint16(2, 1)
  nameV.setUint16(4, 18)
  nameV.setUint16(6, 1)
  nameV.setUint16(12, 6)
  nameV.setUint16(14, psName.length)
  nameV.setUint16(16, 0)
  for (let i = 0; i < psName.length; i++) name[18 + i] = Option.getOrElse(Str.charCodeAt(i)(psName), () => 0)

  const sortedCodePoints = Arr.sort(codePoints, Num.Order)
  const cmapLen = 12 + 16 + sortedCodePoints.length * 12
  const cmap = new Uint8Array(cmapLen)
  const cmapV = new DataView(cmap.buffer)
  cmapV.setUint16(2, 1)
  cmapV.setUint16(4, 3)
  cmapV.setUint16(6, 10)
  cmapV.setUint32(8, 12)
  cmapV.setUint16(12, 12)
  cmapV.setUint32(16, 16 + sortedCodePoints.length * 12)
  cmapV.setUint32(24, sortedCodePoints.length)
  for (let i = 0; i < sortedCodePoints.length; i++) {
    const cp = sortedCodePoints[i]!
    const off = 28 + i * 12
    cmapV.setUint32(off, cp)
    cmapV.setUint32(off + 4, cp)
    cmapV.setUint32(off + 8, i + 1)
  }

  const tables: ReadonlyArray<readonly [string, Uint8Array]> = [
    ["cmap", cmap],
    ["glyf", glyf],
    ["head", head],
    ["hhea", hhea],
    ["hmtx", hmtx],
    ["loca", loca],
    ["maxp", maxp],
    ["name", name]
  ]
  const headerSize = 12 + tables.length * 16
  let totalSize = headerSize
  for (const [, data] of tables) totalSize += pad4(data.length)
  const out = new Uint8Array(totalSize)
  const outV = new DataView(out.buffer)
  outV.setUint32(0, 0x00010000)
  outV.setUint16(4, tables.length)
  let off = headerSize
  for (let i = 0; i < tables.length; i++) {
    const [tag, data] = tables[i]!
    const rec = 12 + i * 16
    for (let c = 0; c < 4; c++) out[rec + c] = Option.getOrElse(Str.charCodeAt(c)(tag), () => 0x20)
    outV.setUint32(rec + 8, off)
    outV.setUint32(rec + 12, data.length)
    out.set(data, off)
    off += pad4(data.length)
  }
  return out
}

it.effect("embeds custom TrueType fonts with subsetting and Unicode ToUnicode extraction", () =>
  Effect.gen(function*() {
    const chars = Arr.fromIterable("Café — Ω 中 Effect0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz")
    const codePoints = Arr.dedupe(Arr.map(chars, (c) => c.codePointAt(0)!))
    const fontBytes = buildMinimalTtf(codePoints)

    const parsed = yield* parseFont(fontBytes)
    assert.strictEqual(parsed.postScriptName, "TestSans")
    const subset = subsetTrueType(parsed, new Set([1, 2]))
    assert.isBelow(subset.length, fontBytes.length)

    const doc = Pdf.empty.pipe(
      Pdf.registerFont("TestSans", fontBytes),
      Pdf.append([
        Pdf.page([
          Pdf.paragraph("Café — Ω 中", { font: "TestSans", size: 14 })
        ])
      ])
    )
    const pdfBytes = yield* Pdf.encode(doc)
    const reopened = yield* Pdf.decode(pdfBytes)
    const extracted = yield* Pdf.text(reopened)
    assert.strictEqual(Str.trim(extracted), "Café — Ω 中")

    // Pdf.appendFlow paginates using the registered custom font's exact metrics
    const flowed = yield* Pdf.empty.pipe(
      Pdf.registerFont("TestSans", fontBytes),
      Pdf.appendFlow(
        Arr.makeBy(18, (i) => Pdf.paragraph(`Entry ${i + 1} — Café Ω 中`, { font: "TestSans", size: 14 })),
        { height: 220, margin: 36, footer: (p, n) => `${p}/${n}` }
      )
    )
    assert.isAbove(Pdf.pages(flowed).length, 1)
    const flowedBytes = yield* Pdf.encode(flowed)
    const flowedReopened = yield* Pdf.decode(flowedBytes)
    assert.strictEqual(Pdf.pages(flowedReopened).length, Pdf.pages(flowed).length)
  }))

it.effect("rejects non-PDF bytes", () =>
  Effect.gen(function*() {
    const error = yield* Effect.flip(Pdf.decode(new TextEncoder().encode("not a pdf")))
    assert.strictEqual(error.reason._tag, "Unsupported")
  }))

it.effect("renders vector drawings, opacity, table colSpan, link annotations, and outline bookmarks", () =>
  Effect.gen(function*() {
    const doc = Pdf.empty.pipe(
      Pdf.append([
        Pdf.page([
          Pdf.title("Vector & Links"),
          Pdf.paragraph("Visit Effect", { link: "https://effect.website", color: "185ABD" }),
          Pdf.paragraph("Jump to page 2", { link: "#page:2" }),
          Pdf.table(
            [
              [Pdf.cell("Wide Banner", { colSpan: 2, align: "center", fill: "185ABD", color: "FFFFFF", bold: true })],
              ["Left", Pdf.cell("Right", { align: "right" })]
            ],
            { widths: [180, 180] }
          ),
          Pdf.drawing(200, 90, [
            {
              op: "rect",
              x: 5,
              y: 5,
              width: 80,
              height: 40,
              radius: 6,
              fill: "DBEAFE",
              stroke: "185ABD",
              opacity: 0.7
            },
            { op: "circle", cx: 140, cy: 45, r: 25, fill: "107C41", stroke: "0F172A", dash: [4, 2] },
            { op: "line", x1: 0, y1: 0, x2: 200, y2: 0, stroke: "CBD5E1", lineWidth: 1.5 },
            {
              op: "path",
              segments: [
                { cmd: "M", x: 10, y: 60 },
                { cmd: "L", x: 40, y: 85 },
                { cmd: "L", x: 70, y: 60 },
                { cmd: "Z" }
              ],
              fill: "C43E1C"
            },
            { op: "text", text: "Diagram", x: 10, y: 70, size: 9, bold: true, rotate: 15 }
          ])
        ]),
        Pdf.page([Pdf.heading(1, "Appendix"), Pdf.paragraph("Second page content.")])
      ]),
      Pdf.setOutline([
        {
          title: "Overview",
          page: 0,
          children: [{ title: "Appendix", page: 1 }]
        }
      ])
    )
    const bytes = yield* Pdf.encode(doc)
    const raw = new TextDecoder("latin1").decode(bytes)
    assert.include(raw, "/ExtGState")
    assert.include(raw, "/URI (https://effect.website)")
    assert.include(raw, "/Outlines")

    const reopened = yield* Pdf.decode(bytes)
    assert.deepStrictEqual(Pdf.outline(reopened), [
      { title: "Overview", page: 0, children: [{ title: "Appendix", page: 1 }] }
    ])
    const extracted = yield* Pdf.text(reopened)
    assert.include(extracted, "Wide Banner")
    assert.include(extracted, "Diagram")
  }))

it.effect("rotates, crops, and stamps watermarks onto existing decoded PDF pages", () =>
  Effect.gen(function*() {
    const baseBytes = yield* Pdf.empty.pipe(
      Pdf.append([Pdf.page([Pdf.paragraph("Original invoice body")])]),
      Pdf.encode
    )
    const reopened = yield* Pdf.decode(baseBytes)
    const edited = reopened.pipe(
      Pdf.flatMap((p) => [Pdf.setCropBox(Pdf.rotate(p, 90), [18, 18, 576, 756])]),
      Pdf.stamp({ text: "CONFIDENTIAL", rotate: 35, opacity: 0.25, color: "B91C1C" })
    )
    const saved = yield* Pdf.encode(edited)
    assert.include(new TextDecoder("latin1").decode(saved), "/CropBox [18 18 594 774]")
    const croppedGenBytes = yield* Pdf.empty.pipe(
      Pdf.append([Pdf.page([Pdf.paragraph("Cropped")], { cropBox: [10, 20, 100, 120] })]),
      Pdf.encode
    )
    assert.include(new TextDecoder("latin1").decode(croppedGenBytes), "/CropBox [10 20 110 140]")
    const finalDoc = yield* Pdf.decode(saved)
    assert.strictEqual(Pdf.pages(finalDoc)[0]?.rotation, 90)
    const txt = yield* Pdf.text(finalDoc)
    assert.include(txt, "Original invoice body")
    assert.include(txt, "CONFIDENTIAL")
  }))

it.effect("inspects, fills, and flattens AcroForm text and checkbox fields", () =>
  Effect.gen(function*() {
    // Minimal PDF with AcroForm text field ("customer.name") and checkbox ("agree")
    const objs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ["AcroForm", pdfRef(6)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 612, 792])],
          ["Resources", pdfDict([])],
          ["Contents", pdfRef(4)],
          ["Annots", pdfArray([pdfRef(8), pdfRef(9)])]
        ])
      ],
      [4, pdfStream([], new TextEncoder().encode(""))],
      [6, pdfDict([["Fields", pdfArray([pdfRef(7), pdfRef(9)])]])],
      [7, pdfDict([["T", pdfString("customer")], ["Kids", pdfArray([pdfRef(8)])]])],
      [
        8,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["FT", pdfName("Tx")],
          ["T", pdfString("name")],
          ["V", pdfString("")],
          ["Rect", pdfArray([72, 700, 300, 720])],
          ["P", pdfRef(3)]
        ])
      ],
      [
        9,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["FT", pdfName("Btn")],
          ["T", pdfString("agree")],
          ["V", pdfName("Off")],
          ["AS", pdfName("Off")],
          ["Rect", pdfArray([72, 660, 88, 676])],
          ["P", pdfRef(3)]
        ])
      ]
    ])
    const formPdf = yield* Pdf.decode(writePdf(objs, 1))
    assert.deepStrictEqual(Pdf.formFields(formPdf), [
      { name: "customer.name", type: "text", value: "" },
      { name: "agree", type: "checkbox", value: false }
    ])

    const filledBytes = yield* formPdf.pipe(
      Pdf.fillForm({ "customer.name": "Ada Lovelace", agree: true }),
      Pdf.encode
    )
    const filledDoc = yield* Pdf.decode(filledBytes)
    assert.deepStrictEqual(Pdf.formFields(filledDoc), [
      { name: "customer.name", type: "text", value: "Ada Lovelace" },
      { name: "agree", type: "checkbox", value: true }
    ])

    const flattenedBytes = yield* formPdf.pipe(
      Pdf.fillForm({ "customer.name": "Ada Lovelace", agree: true }, { flatten: true }),
      Pdf.encode
    )
    const flattenedDoc = yield* Pdf.decode(flattenedBytes)
    assert.deepStrictEqual(Pdf.formFields(flattenedDoc), [])
    const flatText = yield* Pdf.text(flattenedDoc)
    assert.include(flatText, "Ada Lovelace")

    // Separate field & unnamed widget dictionaries + data-last fillForm({ _tag: "Document" })
    const sepObjs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ["AcroForm", pdfRef(6)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 612, 792])],
          ["Resources", pdfDict([])],
          ["Contents", pdfRef(4)],
          ["Annots", pdfArray([pdfRef(8)])]
        ])
      ],
      [4, pdfStream([], new TextEncoder().encode(""))],
      [6, pdfDict([["Fields", pdfArray([pdfRef(7)])]])],
      [7, pdfDict([["FT", pdfName("Tx")], ["T", pdfString("Name")], ["Kids", pdfArray([pdfRef(8)])]])],
      [
        8,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["Parent", pdfRef(7)],
          ["Rect", pdfArray([72, 700, 300, 720])],
          ["P", pdfRef(3)]
        ])
      ]
    ])
    const sepPdf = yield* Pdf.decode(writePdf(sepObjs, 1))
    const sepFlatBytes = yield* sepPdf.pipe(
      Pdf.fillForm({ Name: "Grace Hopper" }, { flatten: true }),
      Pdf.encode
    )
    const sepFlatDoc = yield* Pdf.decode(sepFlatBytes)
    assert.deepStrictEqual(Pdf.formFields(sepFlatDoc), [])
    const sepFlatText = yield* Pdf.text(sepFlatDoc)
    assert.include(sepFlatText, "Grace Hopper")
    assert.strictEqual(typeof Pdf.fillForm({ _tag: "Document" }), "function")

    // Pdf.flatMap remaps outline page indices when earlier pages are dropped
    const bookmarked = Pdf.empty.pipe(
      Pdf.append([Pdf.page([Pdf.paragraph("P0")]), Pdf.page([Pdf.paragraph("P1")]), Pdf.page([Pdf.paragraph("P2")])]),
      Pdf.setOutline([{ title: "Second", page: 1 }, { title: "Third", page: 2 }]),
      Pdf.flatMap((p) => p.index === 0 ? [] : [p])
    )
    assert.deepStrictEqual(Pdf.outline(bookmarked), [{ title: "Second", page: 0 }, { title: "Third", page: 1 }])
  }))

it.effect("extracts embedded JPEG and PNG images from decoded PDFs", () =>
  Effect.gen(function*() {
    // Minimal 1x1 JPEG header + EOI
    const fakeJpeg = new Uint8Array([
      0xff,
      0xd8,
      0xff,
      0xc0,
      0x00,
      0x11,
      0x08,
      0x00,
      0x02,
      0x00,
      0x03,
      0x03,
      0x01,
      0x11,
      0x00,
      0x02,
      0x11,
      0x01,
      0x03,
      0x11,
      0x01,
      0xff,
      0xd9
    ])
    const pdfBytes = yield* Pdf.empty.pipe(
      Pdf.append([Pdf.page([Pdf.image(fakeJpeg, { width: 60 })])]),
      Pdf.encode
    )
    const decoded = yield* Pdf.decode(pdfBytes)
    const imgs = yield* Pdf.extractImages(decoded)
    assert.strictEqual(imgs.length, 1)
    assert.strictEqual(imgs[0]?.format, "jpeg")
    assert.strictEqual(imgs[0]?.width, 3)
    assert.strictEqual(imgs[0]?.height, 2)
    assert.deepStrictEqual(imgs[0]?.bytes, fakeJpeg)
  }))

it.effect("decrypts standard RC4-128 password-protected PDFs and rejects wrong/missing passwords", () =>
  Effect.gen(function*() {
    const fileId = new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16])
    const ownerEntry = new Uint8Array(32).fill(0x41)
    const perms = -4
    const baseInfo = {
      v: 2,
      r: 3,
      keyLengthBytes: 16,
      o: ownerEntry,
      p: perms,
      fileId,
      encryptMetadata: true,
      stmMode: "rc4" as const,
      strMode: "rc4" as const
    }
    const fileKey = computeEncryptionKey({ ...baseInfo, u: new Uint8Array(32) }, "secret")
    const userEntry = computeUserEntry(baseInfo, fileKey)
    const bytesToLatin1 = (b: Uint8Array) => Arr.join(Arr.map(Arr.fromIterable(b), (c) => String.fromCharCode(c)), "")

    const plainStream = new TextEncoder().encode("BT /F1 12 Tf 72 720 Td (Top Secret Text) Tj ET")
    const encStream = rc4(computeObjectKey(fileKey, 5, 0, false), plainStream)
    const encTitle = rc4(computeObjectKey(fileKey, 6, 0, false), new TextEncoder().encode("Vault"))

    const objs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 612, 792])],
          ["Resources", pdfDict([["Font", pdfDict([["F1", pdfRef(4)]])]])],
          ["Contents", pdfRef(5)]
        ])
      ],
      [4, pdfDict([["Type", pdfName("Font")], ["Subtype", pdfName("Type1")], ["BaseFont", pdfName("Helvetica")]])],
      [5, pdfStream([], encStream)],
      [6, pdfDict([["Title", pdfString(bytesToLatin1(encTitle))]])],
      [
        7,
        pdfDict([
          ["Filter", pdfName("Standard")],
          ["V", 2],
          ["R", 3],
          ["Length", 128],
          ["P", perms],
          ["O", pdfString(bytesToLatin1(ownerEntry))],
          ["U", pdfString(bytesToLatin1(userEntry))]
        ])
      ]
    ])
    // Write PDF and patch trailer with /Encrypt 7 0 R and /ID without disturbing binary stream bytes
    const rawBytes = writePdf(objs, 1, 6)
    const idHex = Arr.join(Arr.map(Arr.fromIterable(fileId), (b) => b.toString(16).padStart(2, "0")), "")
    let rawStr = ""
    for (let i = 0; i < rawBytes.length; i++) rawStr += String.fromCharCode(rawBytes[i]!)
    const patched = Str.replace(
      "/Root 1 0 R",
      `/Root 1 0 R /Encrypt 7 0 R /ID [<${idHex}> <${idHex}>]`
    )(rawStr)
    const encBytes = new Uint8Array(patched.length)
    for (let i = 0; i < patched.length; i++) encBytes[i] = Option.getOrElse(Str.charCodeAt(i)(patched), () => 0)

    const noPass = yield* Effect.flip(Pdf.decode(encBytes))
    assert.strictEqual(noPass.reason._tag, "Unsupported")
    const badPass = yield* Effect.flip(Pdf.decode(encBytes, { password: "wrong" }))
    assert.strictEqual(badPass.reason._tag, "Unsupported")

    const decrypted = yield* Pdf.decode(encBytes, { password: "secret" })
    assert.strictEqual(decrypted.metadata.title, "Vault")
    const extracted = yield* Pdf.text(decrypted)
    assert.strictEqual(Str.trim(extracted), "Top Secret Text")
  }))

it.effect("Pdf.stamp preserves existing page /GS1 ExtGState resources without collision", () =>
  Effect.gen(function*() {
    const baseBytes = yield* Pdf.empty.pipe(
      Pdf.append([
        Pdf.page([
          Pdf.drawing(100, 60, [{ op: "rect", x: 0, y: 0, width: 100, height: 60, fill: "#2563EB", opacity: 0.5 }])
        ])
      ]),
      Pdf.encode
    )
    const decoded = yield* Pdf.decode(baseBytes)
    const stampedBytes = yield* decoded.pipe(
      Pdf.stamp({ text: "CONFIDENTIAL", x: 100, y: 400, size: 24, opacity: 0.25, pages: [0] }),
      Pdf.encode
    )
    const raw = new TextDecoder("latin1").decode(stampedBytes)
    // Original page /GS1 (0.5) must stay intact alongside the newly allocated stamp /EoGS* (0.25)
    assert.include(raw, "/ca 0.5")
    assert.include(raw, "/ca 0.25")
    assert.include(raw, "/EoGS")
  }))

it.effect("remaps AcroForm widget /Parent refs, resolves indirect /Contents arrays on stamp, inherits /Ff and /Resources, and keeps outlines on replacement pages", () =>
  Effect.gen(function*() {
    // 1. Separate widget (/Parent -> field) + inherited /Ff 32768 (radio) + checkbox /AP /N /On + indirect /Contents array + inherited /Resources on /Pages
    const streamBytes = new TextEncoder().encode("BT /F1 12 Tf 72 720 Td (Inherited Res Text) Tj ET")
    const objs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ["AcroForm", pdfRef(60)]])],
      [
        2,
        pdfDict([
          ["Type", pdfName("Pages")],
          ["Kids", pdfArray([pdfRef(3)])],
          ["Count", 1],
          ["Resources", pdfDict([["Font", pdfDict([["F1", pdfRef(4)]])]])]
        ])
      ],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 612, 792])],
          ["Contents", pdfRef(50)],
          ["Annots", pdfArray([pdfRef(71), pdfRef(72), pdfRef(73)])]
        ])
      ],
      [4, pdfDict([["Type", pdfName("Font")], ["Subtype", pdfName("Type1")], ["BaseFont", pdfName("Helvetica")]])],
      [5, pdfStream([], streamBytes)],
      [50, pdfArray([pdfRef(5)])],
      [60, pdfDict([["Fields", pdfArray([pdfRef(70), pdfRef(73)])]])],
      // Parent radio container with /FT /Btn /Ff 32768 and named child field inheriting /FT and /Ff
      [
        70,
        pdfDict([
          ["FT", pdfName("Btn")],
          ["Ff", 32768],
          ["T", pdfString("ColorGroup")],
          ["Kids", pdfArray([pdfRef(74)])]
        ])
      ],
      [
        74,
        pdfDict([
          ["T", pdfString("Choice")],
          ["V", pdfName("Blue")],
          ["Parent", pdfRef(70)],
          ["Kids", pdfArray([pdfRef(71), pdfRef(72)])]
        ])
      ],
      [
        71,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["Rect", pdfArray([72, 650, 90, 668])],
          ["Parent", pdfRef(74)],
          ["AS", pdfName("Blue")],
          ["AP", pdfDict([["N", pdfDict([["Blue", pdfRef(5)], ["Off", pdfRef(5)]])]])]
        ])
      ],
      [
        72,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["Rect", pdfArray([100, 650, 118, 668])],
          ["Parent", pdfRef(74)],
          ["AS", pdfName("Off")],
          ["AP", pdfDict([["N", pdfDict([["Red", pdfRef(5)], ["Off", pdfRef(5)]])]])]
        ])
      ],
      [
        73,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["FT", pdfName("Btn")],
          ["T", pdfString("Agree")],
          ["Rect", pdfArray([72, 600, 90, 618])],
          ["V", pdfName("Off")],
          ["AS", pdfName("Off")],
          ["AP", pdfDict([["N", pdfDict([["On", pdfRef(5)], ["Off", pdfRef(5)]])]])]
        ])
      ]
    ])
    const bytes = writePdf(objs, 1)
    const doc = yield* Pdf.decode(bytes)

    // Inherited /Resources & indirect /Contents array work in Pdf.text
    const extracted = yield* Pdf.text(doc)
    assert.strictEqual(Str.trim(extracted), "Inherited Res Text")

    // formFields inherits /Ff 32768 from parent radio group
    const fields = Pdf.formFields(doc)
    const radio = Arr.findFirst(fields, (f) => f.name === "ColorGroup.Choice")
    assert.isTrue(Option.isSome(radio))
    if (Option.isSome(radio)) {
      assert.strictEqual(radio.value.type, "radio")
      assert.strictEqual(radio.value.value, "Blue")
    }

    // fillForm maps "Yes" to the checkbox's actual /AP /N on-state ("On") and stamps cleanly without nested /Contents arrays
    const updatedBytes = yield* doc.pipe(
      Pdf.fillForm({ "ColorGroup.Choice": "Red", Agree: "Yes" }),
      Pdf.stamp({ text: "STAMP", x: 100, y: 500, size: 14 }),
      Pdf.encode
    )
    const redecoded = yield* Pdf.decode(updatedBytes)
    const updatedRaw = new TextDecoder("latin1").decode(updatedBytes)
    // No dangling /Parent 74 0 R or /Parent 70 0 R left over
    assert.notInclude(updatedRaw, "/Parent 74 0 R")
    assert.notInclude(updatedRaw, "/Parent 70 0 R")
    // Checkbox received /On rather than bogus /Yes
    assert.include(updatedRaw, "/V /On")
    assert.notInclude(updatedRaw, "/V /Yes")
    // Indirect /Contents array was unpacked (not nested) so original + stamp text both extract cleanly
    const reText = yield* Pdf.text(redecoded)
    assert.include(reText, "Inherited Res Text")
    assert.include(reText, "STAMP")

    // 2. Pdf.flatMap preserves outlines when replacing a PageNode with a new Pdf.page(...)
    const withOutline = Pdf.empty.pipe(
      Pdf.append([Pdf.page([Pdf.paragraph("Page 1")]), Pdf.page([Pdf.paragraph("Page 2")])]),
      Pdf.setOutline([{ title: "Second", page: 1 }])
    )
    const replaced = Pdf.flatMap(
      withOutline,
      (n) => n.index === 1 ? [Pdf.page([Pdf.paragraph("Rebuilt Page 2")])] : [n]
    )
    assert.deepStrictEqual(Pdf.outline(replaced), [{ title: "Second", page: 1 }])

    // 3. Reordering pages with flatMap swaps outline destinations accurately
    const swapSrc = Pdf.empty.pipe(
      Pdf.append([Pdf.page([Pdf.paragraph("A")]), Pdf.page([Pdf.paragraph("B")])]),
      Pdf.setOutline([{ title: "A", page: 0 }, { title: "B", page: 1 }])
    )
    const allNodes = Pdf.pages(swapSrc)
    const swapped = Pdf.flatMap(swapSrc, (n) => [allNodes[1 - n.index]!])
    assert.deepStrictEqual(Pdf.outline(swapped), [{ title: "A", page: 1 }, { title: "B", page: 0 }])

    // 4. Multi-widget checkbox with distinct on-states (/A and /B) writes /V /B and ticks only the matching widget
    const multiBoxObjs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ["AcroForm", pdfRef(10)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 612, 792])],
          ["Annots", pdfArray([pdfRef(12), pdfRef(13)])]
        ])
      ],
      [10, pdfDict([["Fields", pdfArray([pdfRef(11)])]])],
      [11, pdfDict([["FT", pdfName("Btn")], ["T", pdfString("Pick")], ["Kids", pdfArray([pdfRef(12), pdfRef(13)])]])],
      [
        12,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["Parent", pdfRef(11)],
          ["Rect", pdfArray([10, 10, 20, 20])],
          ["AS", pdfName("Off")],
          ["AP", pdfDict([["N", pdfDict([["A", pdfRef(14)], ["Off", pdfRef(14)]])]])]
        ])
      ],
      [
        13,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["Parent", pdfRef(11)],
          ["Rect", pdfArray([30, 10, 40, 20])],
          ["AS", pdfName("Off")],
          ["AP", pdfDict([["N", pdfDict([["B", pdfRef(14)], ["Off", pdfRef(14)]])]])]
        ])
      ],
      [14, pdfStream([], new Uint8Array(0))]
    ])
    const multiDoc = yield* Pdf.decode(writePdf(multiBoxObjs, 1))
    const filledMultiBytes = yield* multiDoc.pipe(Pdf.fillForm({ Pick: "B" }), Pdf.encode)
    const filledMultiRaw = new TextDecoder("latin1").decode(filledMultiBytes)
    assert.include(filledMultiRaw, "/V /B")
    assert.include(filledMultiRaw, "/AS /B")
    assert.include(filledMultiRaw, "/AS /Off")
    assert.notInclude(filledMultiRaw, "/AS /A")

    // 4b. Flattening a radio group with boolean true selects only the first option, not every widget
    const radioFlattenObjs = new Map<number, PdfValue>([
      ...multiBoxObjs,
      [
        11,
        pdfDict([
          ["FT", pdfName("Btn")],
          ["Ff", 32768],
          ["T", pdfString("Pick")],
          ["V", pdfName("Off")],
          ["Kids", pdfArray([pdfRef(12), pdfRef(13)])]
        ])
      ]
    ])
    const radioFlattenDoc = yield* Pdf.decode(writePdf(radioFlattenObjs, 1))
    const flattenedRadioBytes = yield* radioFlattenDoc.pipe(
      Pdf.fillForm({ Pick: true }, { flatten: true }),
      Pdf.encode
    )
    const flattenedRadioDoc = yield* Pdf.decode(flattenedRadioBytes)
    const flattenedRadioText = (yield* Pdf.extractText(flattenedRadioDoc)).join("\n")
    assert.strictEqual(flattenedRadioText.split("X").length - 1, 1)

    // 4c. Radio widgets sharing an on-state select only one widget unless RadiosInUnison (1 << 25) is set
    const sharedRadioObjs = new Map<number, PdfValue>([
      ...radioFlattenObjs,
      [
        13,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["Parent", pdfRef(11)],
          ["Rect", pdfArray([30, 10, 40, 20])],
          ["AS", pdfName("Off")],
          ["AP", pdfDict([["N", pdfDict([["A", pdfRef(14)], ["Off", pdfRef(14)]])]])]
        ])
      ]
    ])
    const sharedRadioDoc = yield* Pdf.decode(writePdf(sharedRadioObjs, 1))
    const sharedRadioFlat = yield* sharedRadioDoc.pipe(
      Pdf.fillForm({ Pick: true }, { flatten: true }),
      Pdf.encode,
      Effect.flatMap(Pdf.decode)
    )
    assert.strictEqual((yield* Pdf.extractText(sharedRadioFlat)).join("\n").split("X").length - 1, 1)

    const unisonRadioObjs = new Map<number, PdfValue>([
      ...sharedRadioObjs,
      [
        11,
        pdfDict([
          ["FT", pdfName("Btn")],
          ["Ff", 32768 | 0x2000000],
          ["T", pdfString("Pick")],
          ["V", pdfName("Off")],
          ["Kids", pdfArray([pdfRef(12), pdfRef(13)])]
        ])
      ]
    ])
    const unisonRadioDoc = yield* Pdf.decode(writePdf(unisonRadioObjs, 1))
    const unisonRadioFlat = yield* unisonRadioDoc.pipe(
      Pdf.fillForm({ Pick: true }, { flatten: true }),
      Pdf.encode,
      Effect.flatMap(Pdf.decode)
    )
    assert.strictEqual((yield* Pdf.extractText(unisonRadioFlat)).join("\n").split("X").length - 1, 2)

    // 4d. Flattening a multi-widget checkbox stamps only the widget(s) matching the resolved on-state
    const multiFlatB = yield* multiDoc.pipe(
      Pdf.fillForm({ Pick: "B" }, { flatten: true }),
      Pdf.encode,
      Effect.flatMap(Pdf.decode)
    )
    assert.strictEqual((yield* Pdf.extractText(multiFlatB)).join("\n").split("X").length - 1, 1)

    const multiFilledThenFlat = yield* (yield* Pdf.decode(filledMultiBytes)).pipe(
      Pdf.fillForm({}, { flatten: true }),
      Pdf.encode,
      Effect.flatMap(Pdf.decode)
    )
    assert.strictEqual((yield* Pdf.extractText(multiFilledThenFlat)).join("\n").split("X").length - 1, 1)

    const multiFlatFallback = yield* multiDoc.pipe(
      Pdf.fillForm({ Pick: "Nope" }, { flatten: true }),
      Pdf.encode,
      Effect.flatMap(Pdf.decode)
    )
    assert.strictEqual((yield* Pdf.extractText(multiFlatFallback)).join("\n").split("X").length - 1, 1)

    const multiFlatTrue = yield* multiDoc.pipe(
      Pdf.fillForm({ Pick: true }, { flatten: true }),
      Pdf.encode,
      Effect.flatMap(Pdf.decode)
    )
    assert.strictEqual((yield* Pdf.extractText(multiFlatTrue)).join("\n").split("X").length - 1, 2)

    // Filling multi-widget checkbox with true, encoding, decoding, then flattening preserves both checkmarks
    const multiSavedTrueThenFlat = yield* multiDoc.pipe(
      Pdf.fillForm({ Pick: true }),
      Pdf.encode,
      Effect.flatMap(Pdf.decode),
      Effect.map(Pdf.fillForm({}, { flatten: true })),
      Effect.flatMap(Pdf.encode),
      Effect.flatMap(Pdf.decode)
    )
    assert.strictEqual((yield* Pdf.extractText(multiSavedTrueThenFlat)).join("\n").split("X").length - 1, 2)

    // 4e. Cyclic AcroForm /Kids do not cause infinite recursion in formFields or fillForm
    const cyclicObjs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ["AcroForm", pdfRef(10)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
      [3, pdfDict([["Type", pdfName("Page")], ["Parent", pdfRef(2)], ["MediaBox", pdfArray([0, 0, 200, 200])]])],
      [10, pdfDict([["Fields", pdfArray([pdfRef(11)])]])],
      [11, pdfDict([["FT", pdfName("Tx")], ["T", pdfString("Loop")], ["Kids", pdfArray([pdfRef(11)])]])]
    ])
    const cyclicDoc = yield* Pdf.decode(writePdf(cyclicObjs, 1))
    assert.deepStrictEqual(Pdf.formFields(cyclicDoc), [])
    const cyclicFilled = cyclicDoc.pipe(Pdf.fillForm({ Loop: "Safe" }))
    assert.strictEqual(Pdf.pages(cyclicFilled).length, 1)

    // 4f. Flattening choice fields renders /Opt display labels and preserves array-valued multi-select /V
    const choiceObjs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ["AcroForm", pdfRef(10)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 400, 200])],
          ["Annots", pdfArray([pdfRef(11), pdfRef(12)])]
        ])
      ],
      [10, pdfDict([["Fields", pdfArray([pdfRef(11), pdfRef(12)])]])],
      [
        11,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["FT", pdfName("Ch")],
          ["T", pdfString("Country")],
          ["Rect", pdfArray([10, 100, 200, 120])],
          [
            "Opt",
            pdfArray([
              pdfArray([pdfString("US"), pdfString("United States")]),
              pdfArray([pdfString("CA"), pdfString("Canada")])
            ])
          ]
        ])
      ],
      [
        12,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["FT", pdfName("Ch")],
          ["Ff", 1 << 21],
          ["T", pdfString("Regions")],
          ["Rect", pdfArray([10, 60, 200, 80])],
          ["V", pdfArray([pdfString("US"), pdfString("CA")])],
          [
            "Opt",
            pdfArray([
              pdfArray([pdfString("US"), pdfString("United States")]),
              pdfArray([pdfString("CA"), pdfString("Canada")])
            ])
          ]
        ])
      ]
    ])
    const choiceDoc = yield* Pdf.decode(writePdf(choiceObjs, 1))
    const choiceFlattened = yield* choiceDoc.pipe(
      Pdf.fillForm({ Country: "US" }, { flatten: true }),
      Pdf.encode,
      Effect.flatMap(Pdf.decode)
    )
    const choiceText = (yield* Pdf.extractText(choiceFlattened)).join("\n")
    assert.include(choiceText, "United States")
    assert.include(choiceText, "United States, Canada")
    assert.notInclude(choiceText, "US")

    // 4g. Cyclic /Pages trees and deeply nested objects terminate cleanly instead of overflowing stack/memory
    const cyclicPagesObjs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3), pdfRef(2)])], ["Count", 1]])],
      [3, pdfDict([["Type", pdfName("Page")], ["Parent", pdfRef(2)], ["MediaBox", pdfArray([0, 0, 200, 200])]])]
    ])
    const cyclicPagesDoc = yield* Pdf.decode(writePdf(cyclicPagesObjs, 1))
    assert.strictEqual(Pdf.pages(cyclicPagesDoc).length, 1)

    const deepDictBody = `${"<< /A ".repeat(200)}null${" >>".repeat(200)}`
    const deepPdfStr =
      `%PDF-1.4\n1 0 obj\n${deepDictBody}\nendobj\nxref\n0 2\n0000000000 65535 f \n0000000009 00000 n \ntrailer\n<< /Size 2 /Root 1 0 R >>\nstartxref\n${
        9 + `1 0 obj\n${deepDictBody}\nendobj\n`.length
      }\n%%EOF`
    const deepErr = yield* Effect.flip(Pdf.decode(new TextEncoder().encode(deepPdfStr)))
    assert.strictEqual(deepErr.reason._tag, "Unsupported")

    // 4h. Malformed array `[)` terminates, 75-level acyclic /Pages and 200-level /First outlines decode iteratively,
    // Unicode form values round-trip via UTF-16BE BOM, and updating a choice field clears stale /I
    const badArrPdf =
      "%PDF-1.4\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R /Bad [) >>\nendobj\n2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>\nendobj\nxref\n0 4\n0000000000 65535 f \n0000000009 00000 n \n0000000066 00000 n \n0000000123 00000 n \ntrailer\n<< /Size 4 /Root 1 0 R >>\nstartxref\n194\n%%EOF"
    const badArrDoc = yield* Pdf.decode(new TextEncoder().encode(badArrPdf))
    assert.strictEqual(Pdf.pages(badArrDoc).length, 1)

    const deepPagesObjs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ["Outlines", pdfRef(1000)]])]
    ])
    for (let lvl = 2; lvl <= 76; lvl++) {
      deepPagesObjs.set(
        lvl,
        pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(lvl + 1)])], ["Count", 1]])
      )
    }
    deepPagesObjs.set(
      77,
      pdfDict([["Type", pdfName("Page")], ["Parent", pdfRef(76)], ["MediaBox", pdfArray([0, 0, 200, 200])]])
    )
    deepPagesObjs.set(1000, pdfDict([["Type", pdfName("Outlines")], ["First", pdfRef(1001)], ["Last", pdfRef(1001)]]))
    for (let o = 1001; o <= 1200; o++) {
      deepPagesObjs.set(
        o,
        pdfDict([
          ["Title", pdfString(`Level ${o - 1000}`)],
          ["Dest", pdfArray([pdfRef(77), pdfName("Fit")])],
          ...(o < 1200 ? [["First", pdfRef(o + 1)] as const, ["Last", pdfRef(o + 1)] as const] : [])
        ])
      )
    }
    const deepTreeDoc = yield* Pdf.decode(writePdf(deepPagesObjs, 1))
    assert.strictEqual(Pdf.pages(deepTreeDoc).length, 1)
    assert.strictEqual(Pdf.outline(deepTreeDoc)[0]?.title, "Level 1")

    const unicodeFormObjs = new Map<number, PdfValue>([
      ...choiceObjs,
      [
        12,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["FT", pdfName("Ch")],
          ["Ff", 1 << 21],
          ["T", pdfString("Regions")],
          ["Rect", pdfArray([10, 60, 200, 80])],
          ["V", pdfArray([pdfString("US"), pdfString("CA")])],
          ["I", pdfArray([0, 1])],
          [
            "Opt",
            pdfArray([
              pdfArray([pdfString("US"), pdfString("United States")]),
              pdfArray([pdfString("CA"), pdfString("Canada")])
            ])
          ]
        ])
      ],
      [
        13,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["FT", pdfName("Tx")],
          ["T", pdfString("Note")],
          ["Rect", pdfArray([10, 20, 200, 40])]
        ])
      ],
      [10, pdfDict([["Fields", pdfArray([pdfRef(11), pdfRef(12), pdfRef(13)])]])]
    ])
    const unicodeFormDoc = yield* Pdf.decode(writePdf(unicodeFormObjs, 1))
    const unicodeFilledBytes = yield* unicodeFormDoc.pipe(
      Pdf.fillForm({ Note: "東京 €", Regions: "CA" }),
      Pdf.encode
    )
    const unicodeFilledRaw = new TextDecoder("latin1").decode(unicodeFilledBytes)
    assert.notInclude(unicodeFilledRaw, "/I [0 1]")
    const unicodeReopened = yield* Pdf.decode(unicodeFilledBytes)
    const noteField = unicodeReopened.pipe(Pdf.formFields, Arr.findFirst((f) => f.name === "Note"))
    assert.isTrue(Option.isSome(noteField))
    if (Option.isSome(noteField)) assert.strictEqual(noteField.value.value, "東京 €")

    // 4i. Deep bookmarks survive flatMap, merge, and encode iteratively, and Pdf.merge preserves AcroForm fields
    let deepOutline: Pdf.OutlineItem = { title: "Leaf", page: 0 }
    for (let i = 1999; i >= 1; i--) {
      deepOutline = { title: `Node ${i}`, page: 0, children: [deepOutline] }
    }
    const deepOutlineDoc = Pdf.empty.pipe(
      Pdf.append([Pdf.page([Pdf.paragraph("Deep outline body")])]),
      Pdf.setOutline([deepOutline]),
      Pdf.flatMap((p) => [p])
    )
    const deepOutlineMerged = Pdf.merge([deepOutlineDoc])
    const deepOutlineRoundTrip = yield* deepOutlineMerged.pipe(Pdf.encode, Effect.flatMap(Pdf.decode))
    assert.strictEqual(Pdf.outline(deepOutlineRoundTrip)[0]?.title, "Node 1")

    const mergedSingleForm = yield* Pdf.merge([unicodeReopened]).pipe(Pdf.encode, Effect.flatMap(Pdf.decode))
    assert.strictEqual(Pdf.formFields(mergedSingleForm).length, 3)

    const secondFormObjs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ["AcroForm", pdfRef(10)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 400, 200])],
          ["Annots", pdfArray([pdfRef(11)])]
        ])
      ],
      [10, pdfDict([["Fields", pdfArray([pdfRef(11)])]])],
      [
        11,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["FT", pdfName("Tx")],
          ["T", pdfString("Extra")],
          ["V", pdfString("Hello")],
          ["Rect", pdfArray([10, 20, 200, 40])]
        ])
      ]
    ])
    const secondFormDoc = yield* Pdf.decode(writePdf(secondFormObjs, 1))
    const mergedTwoForms = yield* Pdf.merge([unicodeReopened, secondFormDoc]).pipe(
      Pdf.encode,
      Effect.flatMap(Pdf.decode)
    )
    assert.strictEqual(Pdf.formFields(mergedTwoForms).length, 4)

    // 4j. Flattening duplicated form pages stamps every occurrence, merge shifts generated #page:N links,
    // non-ASCII /URI links are percent-encoded, conflicting AcroForm /DR /Font names are renamed + /DA preserved,
    // and collectReachable handles 20,000-object indirect chains iteratively
    const dupFlattened = yield* Pdf.merge([secondFormDoc, secondFormDoc]).pipe(
      Pdf.fillForm({ Extra: "Stamped" }, { flatten: true }),
      Pdf.encode,
      Effect.flatMap(Pdf.decode)
    )
    const dupTexts = yield* Pdf.extractText(dupFlattened)
    assert.strictEqual(dupTexts.length, 2)
    assert.include(dupTexts[0]!, "Stamped")
    assert.include(dupTexts[1]!, "Stamped")

    const coverDoc = Pdf.empty.pipe(Pdf.append([Pdf.page([Pdf.paragraph("Cover")])]))
    const mergedLinkedSrc = Pdf.empty.pipe(
      Pdf.append([
        Pdf.page([
          Pdf.paragraph("Jump", { link: "#page:2" }),
          Pdf.paragraph("Unicode Link", { link: "https://example.com/東京?q=é" })
        ]),
        Pdf.page([Pdf.paragraph("Target page")])
      ])
    )
    const mergedLinkedBytes = yield* Pdf.merge([coverDoc, mergedLinkedSrc]).pipe(Pdf.encode)
    const mergedLinkedRaw = new TextDecoder("latin1").decode(mergedLinkedBytes)
    assert.include(mergedLinkedRaw, "/URI (https://example.com/%E6%9D%B1%E4%BA%AC?q=%C3%A9)")
    const mergedLinkedParsed = yield* parsePdf(mergedLinkedBytes)
    const mergedPagesDict = mergedLinkedParsed.objects.get(2)
    assert.isTrue(isDict(mergedPagesDict))
    if (isDict(mergedPagesDict)) {
      const kids = mergedPagesDict.entries.get("Kids")
      assert.isTrue(isArray(kids) && kids.items.length === 3)
      if (isArray(kids)) {
        const page2Ref = kids.items[1]
        const page3Ref = kids.items[2]
        assert.isTrue(isRef(page2Ref) && isRef(page3Ref))
        if (isRef(page2Ref) && isRef(page3Ref)) {
          const page2Dict = mergedLinkedParsed.objects.get(page2Ref.id)
          assert.isTrue(isDict(page2Dict))
          if (isDict(page2Dict)) {
            const annots = page2Dict.entries.get("Annots")
            assert.isTrue(isArray(annots))
            if (isArray(annots)) {
              const firstAnnotRef = annots.items[0]
              assert.isTrue(isRef(firstAnnotRef))
              if (isRef(firstAnnotRef)) {
                const annotDict = mergedLinkedParsed.objects.get(firstAnnotRef.id)
                assert.isTrue(isDict(annotDict))
                if (isDict(annotDict)) {
                  const dest = annotDict.entries.get("Dest")
                  assert.isTrue(isArray(dest) && isRef(dest.items[0]) && dest.items[0].id === page3Ref.id)
                }
              }
            }
          }
        }
      }
    }

    const makeStyledForm = (fieldName: string, baseFont: string, da: string, q: number) =>
      Pdf.decode(
        writePdf(
          new Map<number, PdfValue>([
            [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ["AcroForm", pdfRef(10)]])],
            [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
            [
              3,
              pdfDict([
                ["Type", pdfName("Page")],
                ["Parent", pdfRef(2)],
                ["MediaBox", pdfArray([0, 0, 400, 200])],
                ["Annots", pdfArray([pdfRef(11)])]
              ])
            ],
            [
              10,
              pdfDict([
                ["Fields", pdfArray([pdfRef(11)])],
                ["DA", pdfString(da)],
                ["Q", q],
                ["DR", pdfDict([["Font", pdfDict([["F1", pdfRef(12)]])]])]
              ])
            ],
            [
              11,
              pdfDict([
                ["Type", pdfName("Annot")],
                ["Subtype", pdfName("Widget")],
                ["FT", pdfName("Tx")],
                ["T", pdfString(fieldName)],
                ["Rect", pdfArray([10, 20, 200, 40])]
              ])
            ],
            [12, pdfDict([["Type", pdfName("Font")], ["Subtype", pdfName("Type1")], ["BaseFont", pdfName(baseFont)]])]
          ]),
          1
        )
      )
    const formHelv = yield* makeStyledForm("FHelv", "Helvetica", "/F1 12 Tf 0 g", 0)
    const formCour = yield* makeStyledForm("FCour", "Courier", "/F1 10 Tf 0 g", 2)
    const mergedStyledBytes = yield* Pdf.merge([formHelv, formCour]).pipe(Pdf.encode)
    const mergedStyledRaw = new TextDecoder("latin1").decode(mergedStyledBytes)
    assert.include(mergedStyledRaw, "/BaseFont /Helvetica")
    assert.include(mergedStyledRaw, "/BaseFont /Courier")
    assert.include(mergedStyledRaw, "/F1_2 10 Tf 0 g")
    assert.include(mergedStyledRaw, "/Q 2")

    // Long indirect object chain (20,000 linked dicts) encodes cleanly via iterative collectReachable
    const chainObjs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 200, 200])],
          ["B", pdfRef(4)]
        ])
      ]
    ])
    for (let id = 4; id < 20004; id++) {
      chainObjs.set(id, pdfDict([["N", pdfRef(id + 1)]]))
    }
    chainObjs.set(20004, pdfDict([["End", true]]))
    const chainDoc = yield* Pdf.decode(writePdf(chainObjs, 1))
    const chainReencoded = yield* Pdf.encode(chainDoc)
    assert.isTrue(chainReencoded.length > 0)

    // 4k. Removing a target page in flatMap drops dead #page:N links, relative Unicode/lone-surrogate URIs encode
    // cleanly without double-encoding or throwing, and merging deep 12,000-level AcroForm /Kids is iterative
    const threePageLinks = Pdf.empty.pipe(
      Pdf.append([
        Pdf.page([
          Pdf.paragraph("To P2", { link: "#page:2" }),
          Pdf.paragraph("Rel", { link: "../é%20a" }),
          Pdf.paragraph("Surr", { link: "/rel/\uD800" })
        ]),
        Pdf.page([Pdf.paragraph("Page 2")]),
        Pdf.page([Pdf.paragraph("Page 3")])
      ]),
      Pdf.flatMap((p) => p.index === 1 ? [] : [p])
    )
    const prunedLinksBytes = yield* Pdf.encode(threePageLinks)
    const prunedLinksRaw = new TextDecoder("latin1").decode(prunedLinksBytes)
    assert.notInclude(prunedLinksRaw, "/Dest [")
    assert.include(prunedLinksRaw, "/URI (../%C3%A9%20a)")
    assert.include(prunedLinksRaw, "/URI (/rel/%EF%BF%BD)")

    // flatMap shifts forward #page:N links and forward outlines by page-count delta
    const forwardAfterFlatMap = Pdf.empty.pipe(
      Pdf.append([
        Pdf.page([
          Pdf.paragraph("To existing p3", { link: "#page:3" }),
          Pdf.paragraph("To future p4", { link: "#page:4" })
        ]),
        Pdf.page([Pdf.paragraph("p2")]),
        Pdf.page([Pdf.paragraph("p3")])
      ]),
      Pdf.setOutline([{ title: "p1", page: 0 }, { title: "fwd", page: 3 }]),
      Pdf.flatMap((p) => p.index === 0 ? [p, p] : [p])
    )
    const p0Item = forwardAfterFlatMap.items[0]
    assert.isTrue(p0Item !== undefined && p0Item._tag === "Page")
    if (p0Item !== undefined && p0Item._tag === "Page") {
      const b0 = p0Item.blocks[0]
      const b1 = p0Item.blocks[1]
      assert.strictEqual(b0?._tag === "Paragraph" ? b0.link : undefined, "#page:4")
      assert.strictEqual(b1?._tag === "Paragraph" ? b1.link : undefined, "#page:5")
    }
    assert.deepStrictEqual(Pdf.outline(forwardAfterFlatMap), [{ title: "p1", page: 0 }, { title: "fwd", page: 4 }])
    const forwardFlatBytes = yield* forwardAfterFlatMap.pipe(
      Pdf.append([Pdf.page([Pdf.paragraph("p5")])]),
      Pdf.encode
    )
    assert.include(new TextDecoder("latin1").decode(forwardFlatBytes), "/Dest [")

    const deepKidsObjs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ["AcroForm", pdfRef(10)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 200, 200])],
          ["Annots", pdfArray([pdfRef(12011)])]
        ])
      ],
      [
        10,
        pdfDict([
          ["Fields", pdfArray([pdfRef(11)])],
          ["DA", pdfString("/F1 9 Tf 0 g")],
          ["DR", pdfDict([["Font", pdfDict([["F1", pdfRef(9)]])]])]
        ])
      ],
      [9, pdfDict([["Type", pdfName("Font")], ["Subtype", pdfName("Type1")], ["BaseFont", pdfName("Courier")]])]
    ])
    for (let id = 11; id < 12011; id++) {
      deepKidsObjs.set(id, pdfDict([["T", pdfString(`G${id}`)], ["Kids", pdfArray([pdfRef(id + 1)])]]))
    }
    deepKidsObjs.set(
      12011,
      pdfDict([
        ["Type", pdfName("Annot")],
        ["Subtype", pdfName("Widget")],
        ["FT", pdfName("Tx")],
        ["T", pdfString("Leaf")],
        ["Rect", pdfArray([10, 10, 100, 30])]
      ])
    )
    const deepKidsForm = yield* Pdf.decode(writePdf(deepKidsObjs, 1))
    const mergedDeepKids = yield* Pdf.merge([formHelv, deepKidsForm]).pipe(Pdf.encode)
    assert.isTrue(mergedDeepKids.length > 0)

    // 5. Removing a page via Pdf.flatMap prunes its AcroForm widgets and does NOT leak removed page bytes
    const leakObjs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ["AcroForm", pdfRef(30)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3), pdfRef(4)])], ["Count", 2]])],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 612, 792])],
          ["Resources", pdfDict([["Font", pdfDict([["F1", pdfRef(5)]])]])],
          ["Contents", pdfRef(6)],
          ["Annots", pdfArray([pdfRef(32)])]
        ])
      ],
      [
        4,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 612, 792])],
          ["Resources", pdfDict([["Font", pdfDict([["F1", pdfRef(5)]])]])],
          ["Contents", pdfRef(7)],
          ["Annots", pdfArray([pdfRef(33), pdfRef(34)])]
        ])
      ],
      [5, pdfDict([["Type", pdfName("Font")], ["Subtype", pdfName("Type1")], ["BaseFont", pdfName("Helvetica")]])],
      [6, pdfStream([], new TextEncoder().encode("BT /F1 12 Tf 72 720 Td (PUBLIC PAGE ONE) Tj ET"))],
      [7, pdfStream([], new TextEncoder().encode("BT /F1 12 Tf 72 720 Td (SECRET PAGE TWO) Tj ET"))],
      [30, pdfDict([["Fields", pdfArray([pdfRef(31), pdfRef(34)])]])],
      [31, pdfDict([["FT", pdfName("Tx")], ["T", pdfString("Shared")], ["Kids", pdfArray([pdfRef(32), pdfRef(33)])]])],
      [
        32,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["Parent", pdfRef(31)],
          ["P", pdfRef(3)],
          ["Rect", pdfArray([10, 10, 100, 30])]
        ])
      ],
      [
        33,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["Parent", pdfRef(31)],
          ["P", pdfRef(4)],
          ["Rect", pdfArray([10, 10, 100, 30])]
        ])
      ],
      [
        34,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["FT", pdfName("Tx")],
          ["T", pdfString("SecretField")],
          ["V", pdfString("TOPSECRET")],
          ["P", pdfRef(4)],
          ["Rect", pdfArray([10, 50, 100, 70])]
        ])
      ]
    ])
    const leakDoc = yield* Pdf.decode(writePdf(leakObjs, 1))
    const trimmedBytes = yield* leakDoc.pipe(
      Pdf.flatMap((n) => n.index === 0 ? [n] : []),
      Pdf.encode
    )
    const trimmedRaw = new TextDecoder("latin1").decode(trimmedBytes)
    assert.include(trimmedRaw, "PUBLIC PAGE ONE")
    assert.notInclude(trimmedRaw, "SECRET PAGE TWO")
    assert.notInclude(trimmedRaw, "TOPSECRET")
    const trimmedDoc = yield* Pdf.decode(trimmedBytes)
    assert.deepStrictEqual(
      trimmedDoc.pipe(Pdf.formFields, Arr.map((f) => f.name)),
      ["Shared"]
    )

    // 6. Parent field with sibling child text fields on different pages prunes removed child's /V before page import
    const siblingObjs = new Map<number, PdfValue>([
      [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ["AcroForm", pdfRef(40)]])],
      [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3), pdfRef(4)])], ["Count", 2]])],
      [
        3,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 612, 792])],
          ["Annots", pdfArray([pdfRef(43)])]
        ])
      ],
      [
        4,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 612, 792])],
          ["Annots", pdfArray([pdfRef(45)])]
        ])
      ],
      [40, pdfDict([["Fields", pdfArray([pdfRef(41)])]])],
      [41, pdfDict([["T", pdfString("Group")], ["Kids", pdfArray([pdfRef(42), pdfRef(44)])]])],
      [
        42,
        pdfDict([
          ["Parent", pdfRef(41)],
          ["FT", pdfName("Tx")],
          ["T", pdfString("Pub")],
          ["V", pdfString("OPEN")],
          ["Kids", pdfArray([pdfRef(43)])]
        ])
      ],
      [
        43,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["Parent", pdfRef(42)],
          ["P", pdfRef(3)],
          ["Rect", pdfArray([10, 10, 100, 30])]
        ])
      ],
      [
        44,
        pdfDict([
          ["Parent", pdfRef(41)],
          ["FT", pdfName("Tx")],
          ["T", pdfString("Priv")],
          ["V", pdfString("SIBLING_SECRET")],
          ["Kids", pdfArray([pdfRef(45)])]
        ])
      ],
      [
        45,
        pdfDict([
          ["Type", pdfName("Annot")],
          ["Subtype", pdfName("Widget")],
          ["Parent", pdfRef(44)],
          ["P", pdfRef(4)],
          ["Rect", pdfArray([10, 10, 100, 30])]
        ])
      ]
    ])
    const siblingDoc = yield* Pdf.decode(writePdf(siblingObjs, 1))
    const siblingTrimmedBytes = yield* siblingDoc.pipe(
      Pdf.flatMap((n) => n.index === 0 ? [n] : []),
      Pdf.encode
    )
    const siblingTrimmedRaw = new TextDecoder("latin1").decode(siblingTrimmedBytes)
    assert.include(siblingTrimmedRaw, "OPEN")
    assert.notInclude(siblingTrimmedRaw, "SIBLING_SECRET")

    // 7. Forward links between retained pages stay valid when prepending a page or dropping a middle page
    const linkedBytes = yield* Pdf.empty.pipe(
      Pdf.append([
        Pdf.page([Pdf.paragraph("Jump to page 3", { link: "#page:3" })]),
        Pdf.page([Pdf.paragraph("Middle page")]),
        Pdf.page([Pdf.paragraph("Target page 3")])
      ]),
      Pdf.encode
    )
    const linkedDoc = yield* Pdf.decode(linkedBytes)
    const prependedBytes = yield* linkedDoc.pipe(
      Pdf.flatMap((n) => n.index === 0 ? [Pdf.page([Pdf.paragraph("Cover")]), n] : [n]),
      Pdf.encode
    )
    const prependedDoc = yield* Pdf.decode(prependedBytes)
    // Page at index 1 (original page 1) must have its link /Dest pointing to page at index 3 (original page 3), not a stream
    const prependedPage1 = prependedDoc.items[1]!
    const prependedPage3 = prependedDoc.items[3]!
    assert.strictEqual(prependedPage1._tag, "Existing")
    assert.strictEqual(prependedPage3._tag, "Existing")
    if (prependedPage1._tag === "Existing" && prependedPage3._tag === "Existing") {
      const p1Dict = prependedPage1.objects.get(prependedPage1.pageId)
      const annots = p1Dict !== null && typeof p1Dict === "object" && p1Dict._tag === "Dict"
        ? p1Dict.entries.get("Annots")
        : undefined
      const firstAnnotRef = annots !== null && typeof annots === "object" && annots._tag === "Array"
        ? annots.items[0]
        : undefined
      const annotDict = firstAnnotRef !== null && typeof firstAnnotRef === "object" && firstAnnotRef._tag === "Ref"
        ? prependedPage1.objects.get(firstAnnotRef.id)
        : undefined
      const dest = annotDict !== null && typeof annotDict === "object" && annotDict._tag === "Dict"
        ? annotDict.entries.get("Dest")
        : undefined
      const destTarget = dest !== null && typeof dest === "object" && dest._tag === "Array"
        ? dest.items[0]
        : undefined
      assert.isTrue(
        destTarget !== null && typeof destTarget === "object" && destTarget._tag === "Ref" &&
          destTarget.id === prependedPage3.pageId
      )
    }

    // 8. Merging two independently decoded PDFs with overlapping source page IDs keeps each doc's internal links valid
    const docABytes = yield* Pdf.empty.pipe(
      Pdf.append([Pdf.page([Pdf.paragraph("A1 -> A2", { link: "#page:2" })]), Pdf.page([Pdf.paragraph("A2")])]),
      Pdf.encode
    )
    const docBBytes = yield* Pdf.empty.pipe(
      Pdf.append([Pdf.page([Pdf.paragraph("B1 -> B2", { link: "#page:2" })]), Pdf.page([Pdf.paragraph("B2")])]),
      Pdf.encode
    )
    const mergedBytes = yield* Pdf.merge([yield* Pdf.decode(docABytes), yield* Pdf.decode(docBBytes)]).pipe(Pdf.encode)
    const mergedDoc = yield* Pdf.decode(mergedBytes)
    assert.strictEqual(mergedDoc.items.length, 4)
    const getFirstLinkDestId = (item: typeof mergedDoc.items[number]): number | undefined => {
      if (item._tag !== "Existing") return undefined
      const pDict = item.objects.get(item.pageId)
      const annots = pDict !== null && typeof pDict === "object" && pDict._tag === "Dict"
        ? pDict.entries.get("Annots")
        : undefined
      const firstRef = annots !== null && typeof annots === "object" && annots._tag === "Array"
        ? annots.items[0]
        : undefined
      const aDict = firstRef !== null && typeof firstRef === "object" && firstRef._tag === "Ref"
        ? item.objects.get(firstRef.id)
        : undefined
      const dest = aDict !== null && typeof aDict === "object" && aDict._tag === "Dict"
        ? aDict.entries.get("Dest")
        : undefined
      const target = dest !== null && typeof dest === "object" && dest._tag === "Array"
        ? dest.items[0]
        : undefined
      return target !== null && typeof target === "object" && target._tag === "Ref" ? target.id : undefined
    }
    const mergedP2 = mergedDoc.items[1]!
    const mergedP4 = mergedDoc.items[3]!
    assert.strictEqual(mergedP2._tag, "Existing")
    assert.strictEqual(mergedP4._tag, "Existing")
    if (mergedP2._tag === "Existing" && mergedP4._tag === "Existing") {
      assert.strictEqual(getFirstLinkDestId(mergedDoc.items[0]!), mergedP2.pageId)
      assert.strictEqual(getFirstLinkDestId(mergedDoc.items[2]!), mergedP4.pageId)
    }

    // Excessive table colSpan and implicit rectangular padding fail in the typed OfficeError channel (not defects)
    const hugeSpanTable = Pdf.table([[Pdf.cell("X", { colSpan: 1_000_000_000 })]])
    const encodeSpanRes = yield* Pdf.empty.pipe(Pdf.append([Pdf.page([hugeSpanTable])]), Pdf.encode, Effect.result)
    assert.isTrue(Result.isFailure(encodeSpanRes))
    if (Result.isFailure(encodeSpanRes)) assert.isTrue(Schema.is(OfficeError)(encodeSpanRes.failure))
    const flowSpanRes = yield* Pdf.empty.pipe(Pdf.appendFlow([hugeSpanTable]), Effect.result)
    assert.isTrue(Result.isFailure(flowSpanRes))
    if (Result.isFailure(flowSpanRes)) assert.isTrue(Schema.is(OfficeError)(flowSpanRes.failure))

    const padBombTable = Pdf.table([[Pdf.cell("X", { colSpan: 1024 })], ...Arr.makeBy(1000, () => [])])
    const encodePadRes = yield* Pdf.empty.pipe(Pdf.append([Pdf.page([padBombTable])]), Pdf.encode, Effect.result)
    assert.isTrue(Result.isFailure(encodePadRes))
    if (Result.isFailure(encodePadRes)) assert.isTrue(Schema.is(OfficeError)(encodePadRes.failure))
    const flowPadRes = yield* Pdf.empty.pipe(Pdf.appendFlow([padBombTable]), Effect.result)
    assert.isTrue(Result.isFailure(flowPadRes))
    if (Result.isFailure(flowPadRes)) assert.isTrue(Schema.is(OfficeError)(flowPadRes.failure))

    // Fully spanned tables with zero implicit padding are NOT rejected by the implicit padding budget
    const spannedTable = Pdf.table(
      Arr.makeBy(55_000, () => [Pdf.cell("a", { colSpan: 6 }), Pdf.cell("b", { colSpan: 6 })])
    )
    const spannedPages = Pdf.flow([spannedTable])
    assert.isAbove(spannedPages.length, 100)

    // Wide table with >150,000 padded cells does not overflow the JS argument stack in Math.max
    const wideSpanTable = Pdf.table([Arr.makeBy(150, () => Pdf.cell("x", { colSpan: 1024 })), []])
    const wideSpanBytes = yield* Pdf.empty.pipe(Pdf.append([Pdf.page([wideSpanTable])]), Pdf.encode)
    assert.isAbove(wideSpanBytes.length, 0)
  }))

it.effect("decrypts AES-256 V5 (R=5 and R=6) PDFs with user/owner passwords, Perms verification, and crypt filters", () =>
  Effect.gen(function*() {
    const enc = new TextEncoder()
    const zeroIv = new Uint8Array(16)
    const bytesToLatin1 = (b: Uint8Array) => Arr.join(Arr.map(Arr.fromIterable(b), (c) => String.fromCharCode(c)), "")
    const concat = (...parts: ReadonlyArray<Uint8Array>): Uint8Array => {
      const total = parts.reduce((n, p) => n + p.length, 0)
      const out = new Uint8Array(total)
      let off = 0
      for (const p of parts) {
        out.set(p, off)
        off += p.length
      }
      return out
    }
    const sha256 = (data: Uint8Array): Effect.Effect<Uint8Array> =>
      Effect.promise(() =>
        crypto.subtle.digest("SHA-256", data as Uint8Array<ArrayBuffer>).then((b) => new Uint8Array(b))
      )
    const aes256CbcEncrypt = (key: Uint8Array, iv: Uint8Array, plain: Uint8Array): Effect.Effect<Uint8Array> =>
      Effect.promise(() =>
        crypto.subtle
          .importKey("raw", key as Uint8Array<ArrayBuffer>, "AES-CBC", false, ["encrypt"])
          .then((ck) =>
            crypto.subtle.encrypt(
              { name: "AES-CBC", iv: iv as Uint8Array<ArrayBuffer> },
              ck,
              plain as Uint8Array<ArrayBuffer>
            )
          )
          .then((ct) => concat(iv, new Uint8Array(ct)))
      )

    const buildV5Pdf = (opts: {
      readonly r: 5 | 6
      readonly userPw: string
      readonly ownerPw: string
      readonly bodyText: string
      readonly title: string
      readonly strIdentity?: boolean
      readonly encryptMetadata?: boolean
      readonly tamperPerms?: boolean
      readonly cfm?: string
    }) =>
      Effect.gen(function*() {
        const fileKey = Uint8Array.from({ length: 32 }, (_, i) => (i * 11 + 7) & 0xff)
        const uValSalt = new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8])
        const uKeySalt = new Uint8Array([9, 10, 11, 12, 13, 14, 15, 16])
        const oValSalt = new Uint8Array([17, 18, 19, 20, 21, 22, 23, 24])
        const oKeySalt = new Uint8Array([25, 26, 27, 28, 29, 30, 31, 32])
        const hashV5 = (pw: Uint8Array, salt: Uint8Array, u48?: Uint8Array) =>
          opts.r === 6
            ? computeR6Hash(pw, salt, u48)
            : sha256(u48 === undefined ? concat(pw, salt) : concat(pw, salt, u48))

        const uPw = enc.encode(opts.userPw.normalize("NFKC")).subarray(0, 127)
        const oPw = enc.encode(opts.ownerPw.normalize("NFKC")).subarray(0, 127)
        const uHash = yield* hashV5(uPw, uValSalt)
        const uEntry = concat(uHash, uValSalt, uKeySalt)
        const uKek = yield* hashV5(uPw, uKeySalt)
        const ueEntry = yield* aesCbcEncryptNoPad(uKek, zeroIv, fileKey)

        const oHash = yield* hashV5(oPw, oValSalt, uEntry)
        const oEntry = concat(oHash, oValSalt, oKeySalt)
        const oKek = yield* hashV5(oPw, oKeySalt, uEntry)
        const oeEntry = yield* aesCbcEncryptNoPad(oKek, zeroIv, fileKey)

        const permsVal = -4
        const encryptMetadata = opts.encryptMetadata ?? true
        const permsPlain = new Uint8Array(16)
        new DataView(permsPlain.buffer).setInt32(0, permsVal, true)
        permsPlain.set([0xff, 0xff, 0xff, 0xff], 4)
        permsPlain[8] = encryptMetadata ? 0x54 : 0x46
        permsPlain.set([0x61, 0x64, 0x62], 9)
        permsPlain.set([0x01, 0x02, 0x03, 0x04], 12)
        if (opts.tamperPerms === true) permsPlain[9] = 0x58
        const permsEntry = yield* aesCbcEncryptNoPad(fileKey, zeroIv, permsPlain)

        const streamIv = new Uint8Array(16).fill(0x3a)
        const titleIv = new Uint8Array(16).fill(0x5c)
        const plainStream = enc.encode(`BT /F1 12 Tf 72 720 Td (${opts.bodyText}) Tj ET`)
        const encStream = yield* aes256CbcEncrypt(fileKey, streamIv, plainStream)
        const titleBytes = opts.strIdentity === true
          ? enc.encode(opts.title)
          : yield* aes256CbcEncrypt(fileKey, titleIv, enc.encode(opts.title))

        const cfDict = pdfDict([
          [
            "StdCF",
            pdfDict([
              ["CFM", pdfName(opts.cfm ?? "AESV3")],
              ["AuthEvent", pdfName("DocOpen")],
              ["Length", 32]
            ])
          ]
        ])
        const objs = new Map<number, PdfValue>([
          [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)]])],
          [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
          [
            3,
            pdfDict([
              ["Type", pdfName("Page")],
              ["Parent", pdfRef(2)],
              ["MediaBox", pdfArray([0, 0, 612, 792])],
              ["Resources", pdfDict([["Font", pdfDict([["F1", pdfRef(4)]])]])],
              ["Contents", pdfRef(5)]
            ])
          ],
          [4, pdfDict([["Type", pdfName("Font")], ["Subtype", pdfName("Type1")], ["BaseFont", pdfName("Helvetica")]])],
          [5, pdfStream([], encStream)],
          [6, pdfDict([["Title", pdfString(bytesToLatin1(titleBytes))]])],
          [
            7,
            pdfDict([
              ["Filter", pdfName("Standard")],
              ["V", 5],
              ["R", opts.r],
              ["Length", 256],
              ["CF", cfDict],
              ["StmF", pdfName("StdCF")],
              ["StrF", pdfName(opts.strIdentity === true ? "Identity" : "StdCF")],
              ["EncryptMetadata", encryptMetadata],
              ["P", permsVal],
              ["O", pdfString(bytesToLatin1(oEntry))],
              ["U", pdfString(bytesToLatin1(uEntry))],
              ["OE", pdfString(bytesToLatin1(oeEntry))],
              ["UE", pdfString(bytesToLatin1(ueEntry))],
              ["Perms", pdfString(bytesToLatin1(permsEntry))]
            ])
          ]
        ])
        const rawBytes = writePdf(objs, 1, 6)
        let rawStr = ""
        for (let i = 0; i < rawBytes.length; i++) rawStr += String.fromCharCode(rawBytes[i]!)
        const patched = Str.replace("/Root 1 0 R", "/Root 1 0 R /Encrypt 7 0 R")(rawStr)
        const out = new Uint8Array(patched.length)
        for (let i = 0; i < patched.length; i++) out[i] = Option.getOrElse(Str.charCodeAt(i)(patched), () => 0)
        return out
      })

    // V5 / R=5 (SHA-256 + AES-256)
    const r5Bytes = yield* buildV5Pdf({
      r: 5,
      userPw: "user-r5",
      ownerPw: "owner-r5",
      bodyText: "AES-256 R5 Secret",
      title: "Vault R5"
    })
    assert.strictEqual((yield* Effect.flip(Pdf.decode(r5Bytes))).reason._tag, "Unsupported")
    assert.strictEqual((yield* Effect.flip(Pdf.decode(r5Bytes, { password: "wrong" }))).reason._tag, "Unsupported")
    const r5User = yield* Pdf.decode(r5Bytes, { password: "user-r5" })
    assert.strictEqual(r5User.metadata.title, "Vault R5")
    const r5UserText = yield* Pdf.text(r5User)
    assert.strictEqual(Str.trim(r5UserText), "AES-256 R5 Secret")
    const r5Owner = yield* Pdf.decode(r5Bytes, { password: "owner-r5" })
    const r5OwnerText = yield* Pdf.text(r5Owner)
    assert.strictEqual(Str.trim(r5OwnerText), "AES-256 R5 Secret")

    // V5 / R=6 (ISO 32000-2 Algorithm 2.B hardened hash + AES-256)
    const r6Bytes = yield* buildV5Pdf({
      r: 6,
      userPw: "user-r6-café",
      ownerPw: "owner-r6",
      bodyText: "AES-256 R6 Secret",
      title: "Vault R6"
    })
    assert.strictEqual((yield* Effect.flip(Pdf.decode(r6Bytes, { password: "bad" }))).reason._tag, "Unsupported")
    const r6User = yield* Pdf.decode(r6Bytes, { password: "user-r6-café" })
    assert.strictEqual(r6User.metadata.title, "Vault R6")
    const r6UserText = yield* Pdf.text(r6User)
    assert.strictEqual(Str.trim(r6UserText), "AES-256 R6 Secret")
    const r6Owner = yield* Pdf.decode(r6Bytes, { password: "owner-r6" })
    const r6OwnerText = yield* Pdf.text(r6Owner)
    assert.strictEqual(Str.trim(r6OwnerText), "AES-256 R6 Secret")

    // Tampered /Perms rejected even with the right password
    const tamperedBytes = yield* buildV5Pdf({
      r: 6,
      userPw: "pw",
      ownerPw: "opw",
      bodyText: "Tampered",
      title: "Tampered",
      tamperPerms: true
    })
    assert.strictEqual((yield* Effect.flip(Pdf.decode(tamperedBytes, { password: "pw" }))).reason._tag, "Unsupported")

    // /StrF /Identity + /EncryptMetadata false
    const strIdBytes = yield* buildV5Pdf({
      r: 6,
      userPw: "pw",
      ownerPw: "opw",
      bodyText: "Encrypted Stream Plain String",
      title: "Plain Title",
      strIdentity: true,
      encryptMetadata: false
    })
    const strIdDoc = yield* Pdf.decode(strIdBytes, { password: "pw" })
    assert.strictEqual(strIdDoc.metadata.title, "Plain Title")
    const strIdText = yield* Pdf.text(strIdDoc)
    assert.strictEqual(Str.trim(strIdText), "Encrypted Stream Plain String")

    // Mismatched CFM (AESV2 under V=5) rejected cleanly
    const badCfmBytes = yield* buildV5Pdf({
      r: 6,
      userPw: "pw",
      ownerPw: "opw",
      bodyText: "Bad CFM",
      title: "Bad",
      cfm: "AESV2"
    })
    assert.strictEqual((yield* Effect.flip(Pdf.decode(badCfmBytes, { password: "pw" }))).reason._tag, "Unsupported")

    // SASLprep R=6 password equivalence: soft hyphen U+00AD maps to nothing ("I\u00ADX" opens "IX")
    const saslBytes = yield* buildV5Pdf({
      r: 6,
      userPw: "IX",
      ownerPw: "owner",
      bodyText: "SASLprep OK",
      title: "SASL"
    })
    const saslDoc = yield* Pdf.decode(saslBytes, { password: "I\u00ADX" })
    const saslText = yield* Pdf.text(saslDoc)
    assert.strictEqual(Str.trim(saslText), "SASLprep OK")

    // R=6 missing /Perms, non-string /Perms, /AuthEvent /EFOpen rejected; stream-level /Crypt /Identity accepted
    const buildPatchedEncrypt = (
      patchDict: (d: Map<string, PdfValue>) => void,
      patchStream5?: (s: PdfValue) => PdfValue
    ) =>
      Effect.gen(function*() {
        const fileKey = Uint8Array.from({ length: 32 }, (_, i) => (i * 11 + 7) & 0xff)
        const uValSalt = new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8])
        const uKeySalt = new Uint8Array([9, 10, 11, 12, 13, 14, 15, 16])
        const oValSalt = new Uint8Array([17, 18, 19, 20, 21, 22, 23, 24])
        const oKeySalt = new Uint8Array([25, 26, 27, 28, 29, 30, 31, 32])
        const uPw = enc.encode("pw")
        const oPw = enc.encode("opw")
        const uValHash = yield* computeR6Hash(uPw, uValSalt)
        const uEntry = concat(uValHash, uValSalt, uKeySalt)
        const uKek = yield* computeR6Hash(uPw, uKeySalt)
        const ueEntry = yield* aesCbcEncryptNoPad(uKek, zeroIv, fileKey)
        const oValHash = yield* computeR6Hash(oPw, oValSalt, uEntry)
        const oEntry = concat(oValHash, oValSalt, oKeySalt)
        const oKek = yield* computeR6Hash(oPw, oKeySalt, uEntry)
        const oeEntry = yield* aesCbcEncryptNoPad(oKek, zeroIv, fileKey)
        const permsPlain = new Uint8Array(16)
        new DataView(permsPlain.buffer).setInt32(0, -4, true)
        permsPlain.set([0xff, 0xff, 0xff, 0xff, 0x54, 0x61, 0x64, 0x62, 1, 2, 3, 4], 4)
        const permsEntry = yield* aesCbcEncryptNoPad(fileKey, zeroIv, permsPlain)
        const encStream = yield* aes256CbcEncrypt(
          fileKey,
          new Uint8Array(16).fill(0x3a),
          enc.encode("BT /F1 12 Tf 72 720 Td (Encrypted Body) Tj ET")
        )
        const encEntries = new Map<string, PdfValue>([
          ["Filter", pdfName("Standard")],
          ["V", 5],
          ["R", 6],
          ["Length", 256],
          [
            "CF",
            pdfDict([
              ["StdCF", pdfDict([["CFM", pdfName("AESV3")], ["AuthEvent", pdfName("DocOpen")], ["Length", 32]])]
            ])
          ],
          ["StmF", pdfName("StdCF")],
          ["StrF", pdfName("StdCF")],
          ["P", -4],
          ["O", pdfString(bytesToLatin1(oEntry))],
          ["U", pdfString(bytesToLatin1(uEntry))],
          ["OE", pdfString(bytesToLatin1(oeEntry))],
          ["UE", pdfString(bytesToLatin1(ueEntry))],
          ["Perms", pdfString(bytesToLatin1(permsEntry))]
        ])
        patchDict(encEntries)
        const stream5: PdfValue = pdfStream([], encStream)
        const objs = new Map<number, PdfValue>([
          [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)]])],
          [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
          [
            3,
            pdfDict([
              ["Type", pdfName("Page")],
              ["Parent", pdfRef(2)],
              ["MediaBox", pdfArray([0, 0, 612, 792])],
              ["Resources", pdfDict([["Font", pdfDict([["F1", pdfRef(4)]])]])],
              ["Contents", pdfRef(5)]
            ])
          ],
          [4, pdfDict([["Type", pdfName("Font")], ["Subtype", pdfName("Type1")], ["BaseFont", pdfName("Helvetica")]])],
          [5, patchStream5 === undefined ? stream5 : patchStream5(stream5)],
          [7, { _tag: "Dict", entries: encEntries }]
        ])
        const rawBytes = writePdf(objs, 1)
        let rawStr = ""
        for (let i = 0; i < rawBytes.length; i++) rawStr += String.fromCharCode(rawBytes[i]!)
        const patched = Str.replace("/Root 1 0 R", "/Root 1 0 R /Encrypt 7 0 R")(rawStr)
        const out = new Uint8Array(patched.length)
        for (let i = 0; i < patched.length; i++) out[i] = Option.getOrElse(Str.charCodeAt(i)(patched), () => 0)
        return out
      })

    const noPermsBytes = yield* buildPatchedEncrypt((d) => {
      d.delete("Perms")
    })
    assert.strictEqual((yield* Effect.flip(Pdf.decode(noPermsBytes, { password: "pw" }))).reason._tag, "Unsupported")

    const numPermsBytes = yield* buildPatchedEncrypt((d) => {
      d.set("Perms", 12345)
    })
    assert.strictEqual((yield* Effect.flip(Pdf.decode(numPermsBytes, { password: "pw" }))).reason._tag, "Unsupported")

    const efOpenBytes = yield* buildPatchedEncrypt((d) => {
      d.set(
        "CF",
        pdfDict([["StdCF", pdfDict([["CFM", pdfName("AESV3")], ["AuthEvent", pdfName("EFOpen")], ["Length", 32]])]])
      )
    })
    assert.strictEqual((yield* Effect.flip(Pdf.decode(efOpenBytes, { password: "pw" }))).reason._tag, "Unsupported")

    // Plaintext content stream overriding /StmF via /Filter [/Crypt] /DecodeParms [<< /Name /Identity >>]
    const cryptIdBytes = yield* buildPatchedEncrypt(
      () => {},
      () =>
        pdfStream(
          [
            ["Filter", pdfArray([pdfName("Crypt")])],
            ["DecodeParms", pdfArray([pdfDict([["Name", pdfName("Identity")]])])]
          ],
          enc.encode("BT /F1 12 Tf 72 720 Td (Clear Stream Override) Tj ET")
        )
    )
    const cryptIdDoc = yield* Pdf.decode(cryptIdBytes, { password: "pw" })
    const cryptIdText = yield* Pdf.text(cryptIdDoc)
    assert.strictEqual(Str.trim(cryptIdText), "Clear Stream Override")

    // Encrypted content stream with /StmF /Identity overridden by /Filter [/Crypt] + plain-dict /DecodeParms << /Name /StdCF >>
    const cryptDictParmsBytes = yield* buildPatchedEncrypt(
      (d) => {
        d.set("StmF", pdfName("Identity"))
      },
      (s) =>
        typeof s === "object" && s !== null && s._tag === "Stream"
          ? pdfStream(
            [
              ["Filter", pdfArray([pdfName("Crypt")])],
              ["DecodeParms", pdfDict([["Name", pdfName("StdCF")]])]
            ],
            s.data
          )
          : s
    )
    const cryptDictParmsDoc = yield* Pdf.decode(cryptDictParmsBytes, { password: "pw" })
    const cryptDictParmsText = yield* Pdf.text(cryptDictParmsDoc)
    assert.strictEqual(Str.trim(cryptDictParmsText), "Encrypted Body")
  }))

describe("PDF writer", () => {
  const latin1 = new TextDecoder("latin1")
  const baseFonts = (bytes: Uint8Array): ReadonlyArray<string> =>
    Arr.sort(
      Arr.map([...latin1.decode(bytes).matchAll(/\/BaseFont\s*\/([\w-]+)/g)], (match) => match[1]!),
      Str.Order
    )

  it.effect("does not name the library in the files it writes", () =>
    Effect.gen(function*() {
      const bytes = yield* Pdf.empty.pipe(Pdf.append([Pdf.page([Pdf.paragraph("Hello")])]), Pdf.encode)
      assert.notInclude(latin1.decode(bytes), "effect-office")
      assert.notInclude(latin1.decode(bytes), "/Producer")
    }))

  it.effect("sets each family in bold, italic and bold italic", () =>
    Effect.gen(function*() {
      const paragraphs = Arr.flatMap(["sans", "serif", "mono"] as const, (font) =>
        Arr.map(
          [{}, { bold: true }, { italic: true }, { bold: true, italic: true }],
          (style) => Pdf.paragraph(font, { font, ...style })
        ))
      const bytes = yield* Pdf.empty.pipe(Pdf.append([Pdf.page(paragraphs)]), Pdf.encode)
      assert.deepStrictEqual(baseFonts(bytes), [
        "Courier",
        "Courier-Bold",
        "Courier-BoldOblique",
        "Courier-Oblique",
        "Helvetica",
        "Helvetica-Bold",
        "Helvetica-BoldOblique",
        "Helvetica-Oblique",
        "Times-Bold",
        "Times-BoldItalic",
        "Times-Italic",
        "Times-Roman"
      ])
    }))

  const signatureForm = (value: PdfValue | undefined) => {
    const field = pdfDict([
      ["Type", pdfName("Annot")],
      ["Subtype", pdfName("Widget")],
      ["FT", pdfName("Sig")],
      ["T", pdfString("approver")],
      ["Rect", pdfArray([72, 700, 300, 720])],
      ["P", pdfRef(3)],
      ...(value === undefined ? [] : [["V", value] as const])
    ])
    return writePdf(
      new Map<number, PdfValue>([
        [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ["AcroForm", pdfRef(5)]])],
        [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray([pdfRef(3)])], ["Count", 1]])],
        [
          3,
          pdfDict([
            ["Type", pdfName("Page")],
            ["Parent", pdfRef(2)],
            ["MediaBox", pdfArray([0, 0, 612, 792])],
            ["Annots", pdfArray([pdfRef(6)])]
          ])
        ],
        [5, pdfDict([["Fields", pdfArray([pdfRef(6)])]])],
        [6, field],
        [7, pdfDict([["Type", pdfName("Sig")], ["Filter", pdfName("Adobe.PPKLite")]])]
      ]),
      1
    )
  }

  it.effect("reads signature fields and whether they are signed", () =>
    Effect.gen(function*() {
      const signed = yield* Pdf.decode(signatureForm(pdfRef(7)))
      const unsigned = yield* Pdf.decode(signatureForm(undefined))
      assert.deepStrictEqual(Pdf.formFields(signed), [{ name: "approver", type: "signature", value: true }])
      assert.deepStrictEqual(Pdf.formFields(unsigned), [{ name: "approver", type: "signature", value: false }])
    }))

  it.effect("leaves signature fields alone when filling a form", () =>
    Effect.gen(function*() {
      const doc = yield* Pdf.decode(signatureForm(pdfRef(7)))
      const bytes = yield* doc.pipe(Pdf.fillForm({ approver: "Forged" }), Pdf.encode)
      const filled = yield* Pdf.decode(bytes)
      assert.deepStrictEqual(Pdf.formFields(filled), [{ name: "approver", type: "signature", value: true }])
    }))
})
