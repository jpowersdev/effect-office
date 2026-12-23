import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import * as Docx from "../src/Docx.ts"
import { descendants } from "../src/internal/xml.ts"
import * as Opc from "../src/Opc.ts"
import * as Pptx from "../src/Pptx.ts"
import * as Xlsx from "../src/Xlsx.ts"
import { fixture } from "./utils.ts"

const textOf = (part: Opc.Part | undefined) => new TextDecoder().decode(part?.bytes)

/** The parts of a written file that still have a strict namespace. */
const strictParts = Effect.fnUntraced(function*(bytes: Uint8Array) {
  const { parts } = yield* Opc.decode(bytes)
  return Arr.filter([...parts.keys()], (path) => Str.includes("purl.oclc.org")(textOf(parts.get(path))))
})

const strictUri = (uri: string): string =>
  uri.replace("http://schemas.openxmlformats.org/", "http://purl.oclc.org/ooxml/").replace("/2006/", "/")

/** Rewrites the namespaces of a file to the strict ones, and then its main part with `edit`. */
const toStrict = Effect.fnUntraced(function*(bytes: Uint8Array, edit: (xml: string) => string) {
  const pkg = yield* Opc.decode(bytes)
  const main = Opc.related(pkg, "", "officeDocument")[0]
  const parts = new Map(
    Arr.map([...pkg.parts], ([path, part]): readonly [string, Opc.Part] => {
      if (!/\.(xml|rels)$/.test(path)) return [path, part]
      const xml = textOf(part).replace(
        /http:\/\/schemas\.openxmlformats\.org\/(?!package|markup)[^"]*/g,
        strictUri
      )
      return [path, { bytes: new TextEncoder().encode(path === main ? edit(xml) : xml) }]
    })
  )
  return yield* Opc.encode({ parts })
})

it.effect("reads and edits a strict document from Word", () =>
  Effect.gen(function*() {
    const doc = yield* Effect.flatMap(fixture("foreign/mammoth-strict.docx"), Docx.decode)
    assert.strictEqual(Docx.plainText(doc), "Test")
    const size = descendants(Opc.getXml(doc.package, doc.main)!, "w:pgSz")[0]
    assert.deepStrictEqual(size?.attributes, { "w:w": "11906", "w:h": "16838" })

    const written = yield* doc.pipe(Docx.append([Docx.heading(1, "Added")]), Docx.encode)
    const strict = yield* strictParts(written)
    assert.deepStrictEqual(strict, [])
    const reopened = yield* Docx.decode(written)
    assert.strictEqual(Docx.plainText(reopened), "Test\nAdded")
  }).pipe(Effect.provide(NodeServices.layer)))

it.effect("reads and edits a strict workbook from Excel", () =>
  Effect.gen(function*() {
    const bytes = yield* fixture("foreign/poi-strict.xlsx")
    const workbook = yield* Xlsx.decode(bytes)
    const rows = Xlsx.rows(workbook, "Sheet Number 2")
    assert.deepStrictEqual(rows[2], [1, 2, 3, 4, 5, 6])
    assert.deepStrictEqual(rows[3], [DateTime.makeUnsafe("1990-01-01T00:00:00Z")])
    const streamed = yield* Stream.runCollect(Xlsx.streamRows(bytes, "Sheet Number 2"))
    assert.deepStrictEqual([...streamed][3], rows[3])

    const written = yield* workbook.pipe(Xlsx.setCells("Sheet1", { A1: "changed" }), Xlsx.encode)
    const strict = yield* strictParts(written)
    assert.deepStrictEqual(strict, [])
    const reopened = yield* Xlsx.decode(written)
    assert.strictEqual(Xlsx.rows(reopened, "Sheet1")[0]?.[0], "changed")
  }).pipe(Effect.provide(NodeServices.layer)))

it.effect("converts units, percentages and sides, but not text that looks like them", () =>
  Effect.gen(function*() {
    const body = `<w:body><w:p><w:pPr><w:pStyle w:val="12pt"/><w:tabs><w:tab w:val="end" w:pos="1in"/></w:tabs>` +
      `<w:spacing w:after="8pt" w:line="12.95pt"/><w:ind w:start="36pt" w:hanging="-0.5cm"/><w:jc w:val="end"/></w:pPr>` +
      `<w:r><w:rPr><w:w w:val="90%"/><w:sz w:val="10.5pt"/></w:rPr><w:t>50% of 12pt</w:t></w:r></w:p>` +
      `<w:tbl><w:tblPr><w:tblW w:type="pct" w:w="50%"/><w:tblCellMar><w:start w:w="5.40pt" w:type="dxa"/></w:tblCellMar></w:tblPr></w:tbl></w:body>`
    const empty = yield* Docx.encode(Docx.empty)
    const strict = yield* toStrict(
      empty,
      (xml) =>
        xml.replace(/<w:body[\s\S]*<\/w:body>/, body).replace("<w:document", `<w:document w:conformance="strict"`)
    )
    const doc = yield* Docx.decode(strict)
    const root = Opc.getXml(doc.package, doc.main)!
    const attributes = (name: string) => descendants(root, name)[0]?.attributes
    assert.notProperty(root.attributes, "w:conformance")
    assert.deepStrictEqual(attributes("w:pStyle"), { "w:val": "12pt" })
    assert.deepStrictEqual(attributes("w:tab"), { "w:val": "right", "w:pos": "1440" })
    assert.deepStrictEqual(attributes("w:spacing"), { "w:after": "160", "w:line": "259" })
    assert.deepStrictEqual(attributes("w:ind"), { "w:left": "720", "w:hanging": "-283" })
    assert.deepStrictEqual(attributes("w:jc"), { "w:val": "right" })
    assert.deepStrictEqual(attributes("w:w"), { "w:val": "90" })
    assert.deepStrictEqual(attributes("w:sz"), { "w:val": "21" })
    assert.deepStrictEqual(attributes("w:tblW"), { "w:type": "pct", "w:w": "2500" })
    assert.deepStrictEqual(attributes("w:left"), { "w:w": "108", "w:type": "dxa" })
    assert.include(Docx.plainText(doc), "50% of 12pt")
  }))

it.effect("reads ISO times as the date that the same time has as a number", () =>
  Effect.gen(function*() {
    const path = "xl/worksheets/sheet1.xml"
    const workbook = Xlsx.empty.pipe(Xlsx.addSheet("S", [[1, 2, 3]]))
    const pkg = yield* workbook.pipe(Xlsx.encode, Effect.flatMap(Opc.decode))
    const xml = textOf(pkg.parts.get(path)).replace(
      /<sheetData>[\s\S]*<\/sheetData>/,
      `<sheetData><row r="1"><c r="A1" t="d"><v>T12:30:00</v></c><c r="B1" t="d"><v>unknown</v></c></row></sheetData>`
    )
    const parts = new Map(pkg.parts).set(path, { bytes: new TextEncoder().encode(xml) })
    const read = yield* Opc.encode({ parts }).pipe(Effect.flatMap(Xlsx.decode))
    assert.deepStrictEqual(Xlsx.rows(read, "S"), [[DateTime.makeUnsafe("1899-12-31T12:30:00Z"), "unknown"]])
  }))

it.effect("reads strict presentations", () =>
  Effect.gen(function*() {
    const deck = Pptx.empty.pipe(Pptx.append([Pptx.slide("Title Only", { title: "Strict" })]))
    const bytes = yield* Pptx.encode(deck)
    const strict = yield* toStrict(bytes, (xml) => xml)
    const read = yield* Pptx.decode(strict)
    assert.strictEqual(Pptx.nodes(read)[0]?.title, "Strict")
    const written = yield* read.pipe(Pptx.encode, Effect.flatMap(strictParts))
    assert.deepStrictEqual(written, [])
  }))
