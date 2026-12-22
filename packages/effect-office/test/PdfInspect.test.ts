import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as fs from "node:fs"
import { parsePdfDate } from "../src/internal/pdfMetadata.ts"
import {
  pdfArray,
  pdfDict,
  pdfName,
  pdfRef,
  pdfStream,
  pdfString,
  type PdfValue,
  writePdf
} from "../src/internal/pdfObjects.ts"
import * as Pdf from "../src/Pdf.ts"

const bytes = (text: string) => new TextEncoder().encode(text)
const utc = (iso: string) => DateTime.makeUnsafe(iso).pipe(DateTime.toUtc)

/**
 * A PDF whose catalog is object 1 and pages tree object 2, with `pages` page objects
 * (numbered from 10) and any other objects. `catalog` adds entries to the catalog.
 */
const build = (options: {
  readonly pages: ReadonlyArray<ReadonlyArray<readonly [string, PdfValue]>>
  readonly objects?: ReadonlyArray<readonly [number, PdfValue]>
  readonly catalog?: ReadonlyArray<readonly [string, PdfValue]>
  readonly info?: ReadonlyArray<readonly [string, PdfValue]>
}) => {
  const pageIds = Arr.map(options.pages, (_, i) => 10 + i)
  const objects = new Map<number, PdfValue>([
    [1, pdfDict([["Type", pdfName("Catalog")], ["Pages", pdfRef(2)], ...(options.catalog ?? [])])],
    [2, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray(Arr.map(pageIds, pdfRef))], ["Count", pageIds.length]])],
    ...Arr.map(options.pages, (entries, i) =>
      [
        10 + i,
        pdfDict([
          ["Type", pdfName("Page")],
          ["Parent", pdfRef(2)],
          ["MediaBox", pdfArray([0, 0, 612, 792])],
          ...entries
        ])
      ] as const),
    ...(options.objects ?? []),
    ...(options.info === undefined ? [] : [[99, pdfDict(options.info)] as const])
  ])
  return Pdf.decode(writePdf(objects, 1, options.info === undefined ? undefined : 99))
}

describe("metadata", () => {
  it.effect("round-trips every field through encode and decode", () =>
    Effect.gen(function*() {
      const metadata: Pdf.Metadata = {
        title: "Staffing summary",
        author: "Ana O’Brien",
        subject: "Week 51",
        keywords: "staffing, overtime",
        creator: "Scheduler",
        producer: "Reports",
        creationDate: utc("2026-12-21T09:30:00Z"),
        modificationDate: utc("2026-12-22T17:05:09Z")
      }
      const encoded = yield* Pdf.empty.pipe(
        Pdf.append([Pdf.page([Pdf.paragraph("Body")])]),
        Pdf.setMetadata(metadata),
        Pdf.encode
      )
      const doc = yield* Pdf.decode(encoded)
      assert.deepStrictEqual(Pdf.metadata(doc), metadata)
    }))

  it.effect("fills what /Info lacks from XMP, preferring /Info", () =>
    Effect.gen(function*() {
      const xmp = `<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmp:CreatorTool="Word &amp; more" xmp:CreateDate="2026-12-01T08:00:00-05:00">
<dc:title><rdf:Alt><rdf:li xml:lang="x-default">XMP title</rdf:li></rdf:Alt></dc:title>
<dc:creator><rdf:Seq><rdf:li>Ada</rdf:li><rdf:li>Grace</rdf:li></rdf:Seq></dc:creator>
<pdf:Producer>XMP producer</pdf:Producer>
</rdf:Description></rdf:RDF></x:xmpmeta>`
      const doc = yield* build({
        pages: [[]],
        catalog: [["Metadata", pdfRef(20)]],
        objects: [[20, pdfStream([["Type", pdfName("Metadata")], ["Subtype", pdfName("XML")]], bytes(xmp))]],
        info: [["Title", pdfString("Info title")]]
      })
      const metadata = Pdf.metadata(doc)
      assert.strictEqual(metadata.title, "Info title")
      assert.strictEqual(metadata.author, "Ada; Grace")
      assert.strictEqual(metadata.creator, "Word & more")
      assert.strictEqual(metadata.producer, "XMP producer")
      assert.deepStrictEqual(metadata.creationDate, utc("2026-12-01T13:00:00Z"))
    }))

  it("parses PDF dates with offsets and missing parts", () => {
    assert.deepStrictEqual(parsePdfDate("D:20261222143000-05'00'"), utc("2026-12-22T19:30:00Z"))
    assert.deepStrictEqual(parsePdfDate("D:20261222143000+01'30"), utc("2026-12-22T13:00:00Z"))
    assert.deepStrictEqual(parsePdfDate("D:2026"), utc("2026-01-01T00:00:00Z"))
    assert.strictEqual(parsePdfDate("yesterday"), undefined)
  })
})

describe("encrypted files", () => {
  it.effect("fail with Encrypted, saying whether a password was given", () =>
    Effect.gen(function*() {
      const file = new Uint8Array(fs.readFileSync(`${import.meta.dirname}/fixtures/foreign/pdflib-encrypted.pdf`))
      const missing = yield* Effect.flip(Pdf.decode(file))
      const wrong = yield* Effect.flip(Pdf.decode(file, { password: "not it" }))
      assert.deepStrictEqual([missing.reason._tag, wrong.reason._tag], ["Encrypted", "Encrypted"])
      assert.deepStrictEqual(
        [
          missing.reason._tag === "Encrypted" && missing.reason.passwordGiven,
          wrong.reason._tag === "Encrypted" &&
          wrong.reason.passwordGiven
        ],
        [false, true]
      )
    }))
})

describe("images", () => {
  // A 4x2 RGB image XObject, a 1x1 gray JPEG one that is never painted, and a form that paints the first
  const imageObjects: ReadonlyArray<readonly [number, PdfValue]> = [
    [
      20,
      pdfStream([
        ["Type", pdfName("XObject")],
        ["Subtype", pdfName("Image")],
        ["Width", 4],
        ["Height", 2],
        ["BitsPerComponent", 8],
        ["ColorSpace", pdfName("DeviceRGB")]
      ], new Uint8Array(24))
    ],
    [
      21,
      pdfStream([
        ["Type", pdfName("XObject")],
        ["Subtype", pdfName("Image")],
        ["Width", 1],
        ["Height", 1],
        ["ColorSpace", pdfArray([pdfName("ICCBased"), pdfRef(23)])],
        ["Filter", pdfName("DCTDecode")]
      ], new Uint8Array([0xff, 0xd8, 0xff, 0xd9]))
    ],
    [
      22,
      pdfStream([
        ["Type", pdfName("XObject")],
        ["Subtype", pdfName("Form")],
        ["BBox", pdfArray([0, 0, 100, 100])],
        ["Resources", pdfDict([["XObject", pdfDict([["Im1", pdfRef(20)]])]])]
      ], bytes("q 10 0 0 10 0 0 cm /Im1 Do Q"))
    ],
    [23, pdfStream([["N", 3]], new Uint8Array())]
  ]
  const page = (content: string) =>
    build({
      pages: [[
        ["Resources", pdfDict([["XObject", pdfDict([["Im1", pdfRef(20)], ["Im2", pdfRef(21)], ["Fm1", pdfRef(22)]])]])],
        ["Contents", pdfRef(30)]
      ]],
      objects: [...imageObjects, [30, pdfStream([], bytes(content))]]
    })

  it.effect("lists only the images a page paints, placed by the current matrix", () =>
    Effect.gen(function*() {
      const doc = yield* page("q 100 0 0 50 72 600 cm /Im1 Do Q")
      const [image, ...rest] = yield* Pdf.images(doc)
      assert.strictEqual(rest.length, 0)
      assert.deepStrictEqual(
        [image?.page, image?.name, image?.x, image?.y, image?.width, image?.height],
        [1, "Im1", 72, 142, 100, 50]
      )
      assert.deepStrictEqual(
        [image?.pixelWidth, image?.pixelHeight, image?.bitsPerComponent, image?.colorSpace, image?.format],
        [4, 2, 8, "DeviceRGB", "raw"]
      )
    }))

  it.effect("reports a JPEG's stored bytes and its colour space family", () =>
    Effect.gen(function*() {
      const [image] = yield* Effect.flatMap(page("q 20 0 0 20 0 0 cm /Im2 Do Q"), Pdf.images())
      assert.strictEqual(image?.format, "jpeg")
      assert.strictEqual(image?.colorSpace, "ICCBased")
      assert.deepStrictEqual(Array.from(image?.data ?? []), [0xff, 0xd8, 0xff, 0xd9])
    }))

  it.effect("finds images inside forms and inline images", () =>
    Effect.gen(function*() {
      const found = yield* Effect.flatMap(
        page(
          "q 2 0 0 2 100 100 cm /Fm1 Do Q q 30 0 0 30 300 300 cm BI /W 2 /H 2 /CS /G /BPC 8 /F /AHx ID 00ff00ff> EI Q"
        ),
        Pdf.images()
      )
      assert.deepStrictEqual(
        Arr.map(found, (i) => [i.name, i.inline, i.x, i.y, i.width, i.colorSpace, i.filters]),
        [
          ["Im1", false, 100, 672, 20, "DeviceRGB", []],
          [undefined, true, 300, 462, 30, "DeviceGray", [
            "ASCIIHexDecode"
          ]]
        ]
      )
    }))

  it.effect("marks stencil masks", () =>
    Effect.gen(function*() {
      const [image] = yield* Effect.flatMap(page("q 8 0 0 8 0 0 cm BI /W 8 /H 1 /IM true ID \u00ff EI Q"), Pdf.images())
      assert.strictEqual(image?.mask, true)
    }))
})

describe("annotations", () => {
  it.effect("reads links, comments and widgets with their boxes", () =>
    Effect.gen(function*() {
      const doc = yield* build({
        pages: [[["Annots", pdfArray([pdfRef(20), pdfRef(21), pdfRef(22), pdfRef(23), pdfRef(24)])]], []],
        catalog: [["Dests", pdfDict([["summary", pdfArray([pdfRef(11), pdfName("Fit")])]])]],
        objects: [
          [
            20,
            pdfDict([
              ["Subtype", pdfName("Link")],
              ["Rect", pdfArray([72, 700, 172, 712])],
              ["A", pdfDict([["S", pdfName("URI")], ["URI", pdfString("https://example.com")]])]
            ])
          ],
          [
            21,
            pdfDict([["Subtype", pdfName("Link")], ["Rect", pdfArray([0, 0, 1, 1])], ["Dest", pdfArray([pdfRef(11)])]])
          ],
          [22, pdfDict([["Subtype", pdfName("Link")], ["Rect", pdfArray([0, 0, 1, 1])], ["Dest", pdfName("summary")]])],
          [
            23,
            pdfDict([
              ["Subtype", pdfName("Text")],
              ["Rect", pdfArray([0, 0, 20, 20])],
              ["Contents", pdfString("Check the totals")],
              ["T", pdfString("Ana")],
              ["M", pdfString("D:20261222090000Z")],
              ["F", 2]
            ])
          ],
          [24, pdfDict([["Subtype", pdfName("Widget")], ["Rect", pdfArray([0, 0, 50, 10])], ["Parent", pdfRef(25)]])],
          [25, pdfDict([["T", pdfString("total")], ["Parent", pdfRef(26)], ["FT", pdfName("Tx")]])],
          [26, pdfDict([["T", pdfString("week")]])]
        ]
      })
      const found = yield* Pdf.annotations(doc)
      assert.deepStrictEqual(
        Arr.map(found, (a) => [a.type, a.uri, a.destination, a.field, a.author, a.hidden]),
        [
          ["Link", "https://example.com", undefined, undefined, undefined, false],
          ["Link", undefined, 2, undefined, undefined, false],
          ["Link", undefined, 2, undefined, undefined, false],
          ["Text", undefined, undefined, undefined, "Ana", true],
          ["Widget", undefined, undefined, "week.total", undefined, false]
        ]
      )
      assert.deepStrictEqual([found[0]?.x, found[0]?.y, found[0]?.width, found[0]?.height], [72, 80, 100, 12])
      assert.strictEqual(found[3]?.contents, "Check the totals")
      assert.deepStrictEqual(found[3]?.modified, utc("2026-12-22T09:00:00Z"))
    }))

  it.effect("reads the links of pages built in the document", () =>
    Effect.gen(function*() {
      const doc = Pdf.empty.pipe(
        Pdf.append([Pdf.page([Pdf.paragraph("Docs", { link: "https://effect.website" })])])
      )
      const found = yield* Pdf.annotations(doc)
      assert.deepStrictEqual(Arr.map(found, (a) => [a.page, a.type, a.uri]), [[1, "Link", "https://effect.website"]])
    }))
})

describe("signatures", () => {
  it.effect("lists signed and unsigned signature fields with what the signature says", () =>
    Effect.gen(function*() {
      const doc = yield* build({
        pages: [[], [["Annots", pdfArray([pdfRef(20), pdfRef(21)])]]],
        catalog: [["AcroForm", pdfDict([["Fields", pdfArray([pdfRef(20), pdfRef(21)])]])]],
        objects: [
          [
            20,
            pdfDict([
              ["FT", pdfName("Sig")],
              ["T", pdfString("manager")],
              ["Subtype", pdfName("Widget")],
              ["Rect", pdfArray([0, 0, 100, 30])],
              ["V", pdfRef(22)]
            ])
          ],
          [
            21,
            pdfDict([
              ["FT", pdfName("Sig")],
              ["T", pdfString("employee")],
              ["Subtype", pdfName("Widget")],
              ["Rect", pdfArray([0, 0, 100, 30])]
            ])
          ],
          [
            22,
            pdfDict([
              ["Type", pdfName("Sig")],
              ["SubFilter", pdfName("adbe.pkcs7.detached")],
              ["Name", pdfString("Grace Hopper")],
              ["M", pdfString("D:20261220120000Z")],
              ["Reason", pdfString("Approved")]
            ])
          ]
        ]
      })
      assert.deepStrictEqual(Pdf.signatures(doc), [
        {
          field: "manager",
          signed: true,
          signer: "Grace Hopper",
          date: utc("2026-12-20T12:00:00Z"),
          reason: "Approved",
          location: undefined,
          contactInfo: undefined,
          subFilter: "adbe.pkcs7.detached",
          page: 2
        },
        {
          field: "employee",
          signed: false,
          signer: undefined,
          date: undefined,
          reason: undefined,
          location: undefined,
          contactInfo: undefined,
          subFilter: undefined,
          page: 2
        }
      ])
    }))
})
