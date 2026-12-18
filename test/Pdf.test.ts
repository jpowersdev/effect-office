import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as fs from "node:fs"
import {
  deflateZlib,
  pdfDict,
  pdfName,
  pdfRef,
  pdfStream,
  type PdfValue,
  writePdf
} from "../src/internal/pdfObjects.ts"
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
    const raw = fs.readFileSync(`${import.meta.dirname}/../examples/cheatsheet.pdf`)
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

it.effect("rejects non-PDF bytes", () =>
  Effect.gen(function*() {
    const error = yield* Effect.flip(Pdf.decode(new TextEncoder().encode("not a pdf")))
    assert.strictEqual(error.reason._tag, "Unsupported")
  }))
