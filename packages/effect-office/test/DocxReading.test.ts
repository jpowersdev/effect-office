import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import * as Str from "effect/String"
import * as Convert from "../src/Convert.ts"
import * as Document from "../src/Document.ts"
import * as Docx from "../src/Docx.ts"
import { child, descendants, el, mapChildren, withChildren } from "../src/internal/xml.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Opc from "../src/Opc.ts"
import * as Pdf from "../src/Pdf.ts"

const png = new Uint8Array([
  0x89,
  0x50,
  0x4e,
  0x47,
  0x0d,
  0x0a,
  0x1a,
  0x0a,
  0x00,
  0x00,
  0x00,
  0x0d,
  0x49,
  0x48,
  0x44,
  0x52,
  0x00,
  0x00,
  0x00,
  0x02,
  0x00,
  0x00,
  0x00,
  0x01
])

const reopen = (doc: Docx.Document) => doc.pipe(Docx.encode, Effect.flatMap(Docx.decode))

/** A document whose body has XML that this library does not write itself. */
const withBody = (content: ReadonlyArray<Xml.Element>) => {
  const base = Docx.append(Docx.empty, [Docx.paragraph("placeholder")])
  const root = Opc.getXml(base.package, base.main)!
  const next = mapChildren(
    root,
    (body) => body.name === "w:body" ? withChildren(body, [...content, child(body, "w:sectPr")!]) : body
  )
  return reopen({ ...base, package: Opc.setXml(base.package, base.main, next) })
}

const text = (value: string) => el("w:t", { "xml:space": "preserve" }, [value])
const run = (...content: ReadonlyArray<Xml.Element>) => el("w:r", {}, content)
const words = (value: string) => run(text(value))
const p = (...content: ReadonlyArray<Xml.Element>) => el("w:p", {}, content)
const row = (...cells: ReadonlyArray<ReadonlyArray<Xml.Element>>) =>
  el("w:tr", {}, Arr.map(cells, (content) => el("w:tc", {}, content)))
const control = (...content: ReadonlyArray<Xml.Element>) =>
  el("w:sdt", {}, [el("w:sdtPr"), el("w:sdtContent", {}, content)])
const fieldMark = (type: string) => run(el("w:fldChar", { "w:fldCharType": type }))

const textBox = (...content: ReadonlyArray<Xml.Element>) => {
  const box = el("w:txbxContent", {}, content)
  return run(
    el("mc:AlternateContent", { "xmlns:mc": "http://schemas.openxmlformats.org/markup-compatibility/2006" }, [
      el("mc:Choice", { Requires: "wps" }, [el("w:drawing", {}, [box])]),
      el("mc:Fallback", {}, [el("w:pict", {}, [box])])
    ])
  )
}

const html = (doc: Docx.Document) => Str.replaceAll("\n", "")(Convert.docxToHtml(doc))

describe("reading Word documents", () => {
  it.effect("reads what content controls, smart tags, fields and tracked changes hold", () =>
    Effect.gen(function*() {
      const doc = yield* withBody([
        control(p(words("In a control")), el("w:tbl", {}, [control(row([p(words("A"))], [p(words("B"))]))])),
        p(
          words("Unit "),
          control(words("4 West")),
          el("w:smartTag", {}, [words(", floor")]),
          el("w:fldSimple", { "w:instr": "PAGE" }, [words(" 7")])
        ),
        p(el("w:moveFrom", {}, [words("moved away")]), el("w:moveTo", {}, [words("moved here")]))
      ])
      assert.strictEqual(Docx.plainText(doc), "In a control\nA\tB\nUnit 4 West, floor 7\nmoved here")
      assert.strictEqual(
        html(doc),
        "<p>In a control</p><table><thead><tr><th>A</th><th>B</th></tr></thead></table>" +
          "<p>Unit 4 West, floor 7</p><p>moved here</p>"
      )
    }))

  it.effect("reads a text box once, after the paragraph it is anchored in", () =>
    Effect.gen(function*() {
      const inserted = el("w:ins", { "w:id": "1", "w:author": "Sam" }, [words("added")])
      const doc = yield* withBody([p(words("Before"), textBox(p(words("Boxed")), p(inserted)), words(" and after"))])
      assert.strictEqual(Docx.plainText(doc), "Before and after\nBoxed\nadded")
      assert.strictEqual(html(doc), "<p>Before and after</p><p>Boxed</p><p>added</p>")
      assert.deepStrictEqual(doc.pipe(Docx.trackedChanges, Arr.map((change) => change.text)), ["added"])
    }))

  it.effect("keeps tables inside table cells", () =>
    Effect.gen(function*() {
      const inner = el("w:tbl", {}, [row([p(words("a"))], [p(words("b"))]), row([p(words("c"))], [p(words("d"))])])
      const doc = yield* withBody([el("w:tbl", {}, [row([p(words("Outer")), inner, p(words("Last"))])])])
      assert.strictEqual(Docx.plainText(doc), "Outer\na\tb\nc\td\nLast")
      assert.strictEqual(
        html(doc),
        "<table><thead><tr><th><p>Outer</p><table><thead><tr><th>a</th><th>b</th></tr></thead><tbody><tr><td>c</td><td>d</td></tr></tbody></table><p>Last</p></th></tr></thead></table>"
      )
    }))

  it.effect("reads characters that are written as elements", () =>
    Effect.gen(function*() {
      const box = (checked: string) =>
        run(el("w:fldChar", { "w:fldCharType": "begin" }, [
          el("w:ffData", {}, [el("w:checkBox", {}, [el("w:default", { "w:val": checked })])])
        ]))
      const doc = yield* withBody([
        p(run(text("a"), el("w:noBreakHyphen"), text("b"), el("w:cr"), text("c"))),
        p(run(
          el("w:sym", { "w:font": "Wingdings", "w:char": "F0FC" }),
          el("w:sym", { "w:font": "Symbol", "w:char": "F061" }),
          el("w:sym", { "w:font": "Arial", "w:char": "00E9" })
        )),
        p(box("1"), words(" yes "), box("0"), words(" no"))
      ])
      assert.strictEqual(Docx.plainText(doc), "a\u2011b\nc\n✓αé\n☒ yes ☐ no")
    }))

  it.effect("reads a link that is written as a field", () =>
    Effect.gen(function*() {
      const doc = yield* withBody([
        p(
          words("See "),
          fieldMark("begin"),
          run(el("w:instrText", {}, [" HYPERLINK \"https://example.com/a\" \\l \"top\" "])),
          fieldMark("separate"),
          run(el("w:rPr", {}, [el("w:u", { "w:val": "single" })]), text("the site")),
          fieldMark("end"),
          words(".")
        )
      ])
      assert.strictEqual(html(doc), "<p>See <a href=\"https://example.com/a#top\">the site</a>.</p>")
    }))
})

describe("notes", () => {
  const doc = Document.make([
    Document.paragraph([
      "Beds are full",
      Document.footnote(["As of ", Document.strong("7 am"), "."]),
      ", mostly",
      Document.footnote("Except 4 West."),
      "."
    ])
  ])
  const notes = (converted: Document.Document) =>
    converted.pipe(Document.footnotes, Arr.map((note) => Document.inlinesText(note.children)))

  it.effect("stay where the text refers to them in every format", () =>
    Effect.gen(function*() {
      const docx = yield* doc.pipe(Convert.documentToDocx, reopen)
      const formats = {
        docx: Convert.docxToDocument(docx),
        html: doc.pipe(Convert.documentToHtml, Convert.htmlToDocument),
        styledHtml: doc.pipe(Convert.documentToHtml({ styled: true, standalone: true }), Convert.htmlToDocument),
        epub: doc.pipe(Convert.documentToEpub, Convert.epubToDocument),
        odt: doc.pipe(Convert.documentToOdt, Convert.odtToDocument)
      }
      for (const [format, converted] of Object.entries(formats)) {
        assert.deepStrictEqual(notes(converted), ["As of 7 am.", "Except 4 West."], format)
        assert.strictEqual(Document.plainText(converted), "Beds are full, mostly.", format)
      }
      const markdown = doc.pipe(Convert.documentToMarkdown, Markdown.encodeString, Markdown.decodeString)
      assert.deepStrictEqual(markdown.pipe(Convert.markdownToDocument, notes), ["As of 7 am.", "Except 4 West."])
    }))

  it.effect("are numbered at the end of a PDF", () =>
    Effect.gen(function*() {
      const pdf = yield* doc.pipe(Convert.documentToPdf, Pdf.encode, Effect.flatMap(Pdf.decode))
      const lines = yield* pdf.pipe(Pdf.text, Effect.map(Str.split("\n")))
      assert.deepStrictEqual(Arr.map(lines, Str.replaceAll(" ", "")), [
        "Bedsarefull1,mostly2.",
        "1Asof7am.",
        "2Except4West."
      ])
    }))

  it.effect("are read from Word with the links of the part they are in", () =>
    Effect.gen(function*() {
      const written = yield* Docx.empty.pipe(
        Docx.append([
          Docx.paragraph([
            Docx.link("Body", "https://example.com/body"),
            Docx.footnote(["See ", Docx.link("note", "https://example.com/note")])
          ])
        ]),
        reopen
      )
      assert.deepStrictEqual(
        written.pipe(Convert.docxToDocument, Document.links, Arr.map((link) => link.url)),
        ["https://example.com/body", "https://example.com/note"]
      )
    }))

  it("are found in the HTML that GitHub and EPUB files use", () => {
    const github = "<p>Full<sup><a href=\"#fn-1\" id=\"ref-1\" data-footnote-ref>1</a></sup> and" +
      "<sup><a href=\"#fn-1\" data-footnote-ref>1</a></sup></p><section data-footnotes><h2>Footnotes</h2>" +
      "<ol><li id=\"fn-1\"><p>At 7. <a href=\"#ref-1\" data-footnote-backref>back</a></p></li></ol></section>"
    const epub = "<p>Full<a epub:type=\"noteref\" href=\"#n1\">1</a></p>" +
      "<aside epub:type=\"footnote\" id=\"n1\"><p>At 7.</p></aside>"
    for (const source of [github, epub]) {
      const converted = Convert.htmlToDocument(source)
      assert.deepStrictEqual(notes(converted), ["At 7."])
      assert.strictEqual(converted.blocks.length, 1)
    }
    // Both references are to the one note
    const markdown = Convert.htmlToMarkdown(github)
    assert.strictEqual(Markdown.encodeString(markdown), "Full[^1] and[^1]\n\n[^1]: At 7.\n")
  })

  it("keep Markdown notes that nothing refers to, and references to no note", () => {
    const markdown = Markdown.append(Markdown.empty, [
      Markdown.paragraph([{ _tag: "FootnoteRef", id: "none" }]),
      Markdown.footnoteDef("spare", "Unused")
    ])
    assert.strictEqual(markdown.pipe(Convert.markdownToDocument, Document.plainText), "[none]\n[spare] Unused")
  })
})

it.effect("links the images and links of a header, footer or note to the part they are in", () =>
  Effect.gen(function*() {
    const link = Docx.link("site", "https://example.com")
    const doc = yield* Docx.empty.pipe(
      Docx.append([Docx.paragraph(["Body", Docx.footnote(link)])]),
      Docx.setHeader([Docx.image(png, { width: 20 })]),
      Docx.setFooter([Docx.paragraph(link)]),
      reopen
    )
    for (
      const [type, name, attribute] of [
        ["header", "a:blip", "r:embed"],
        ["footer", "w:hyperlink", "r:id"],
        ["footnotes", "w:hyperlink", "r:id"]
      ] as const
    ) {
      const path = Opc.related(doc.package, doc.main, type)[0]!
      const id = descendants(Opc.getXml(doc.package, path)!, name)[0]!.attributes[attribute]
      const ids = Arr.map(
        [...Opc.relationships(doc.package, path), ...Opc.externalRelationships(doc.package, path)],
        (rel) => rel.id
      )
      assert.deepStrictEqual(ids, [id], type)
    }
  }))
