import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Docx from "../src/Docx.ts"
import { childrenNamed, descendants, elements } from "../src/internal/xml.ts"
import * as Opc from "../src/Opc.ts"
import { changedParts, fixture } from "./utils.ts"

it.layer(NodeServices.layer)("Docx", (it) => {
  it.effect("rewrites nothing when nothing is edited", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.docx")
      const doc = yield* Docx.decode(bytes)
      const saved = yield* Docx.encode(doc)
      const changed = yield* changedParts(bytes, saved)
      assert.deepStrictEqual(changed, [])
    }))

  it.effect("replaces text across runs, tables and headers, and rewrites only those parts", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.docx")
      const doc = yield* Docx.decode(bytes)
      const edited = doc.pipe(Docx.replaceText("{{name}}", "Ada"))
      const saved = yield* Docx.encode(edited)
      assert.deepStrictEqual(edited.pipe(Docx.nodes, Arr.map((node) => node.text)), [
        "Existing heading",
        "Dear Ada, welcome.",
        "one",
        "Ada\tx"
      ])
      const changed = yield* changedParts(bytes, saved)
      assert.deepStrictEqual(changed, ["word/document.xml", "word/header1.xml"])
    }))

  it.effect("uses the heading style a document already has", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.docx")
      const doc = yield* Docx.decode(bytes)
      const edited = doc.pipe(Docx.append([Docx.heading(1, "More")]))
      const styles = Opc.related(doc.package, doc.main, "styles")[0]!
      assert.strictEqual(Opc.getXml(edited.package, styles), Opc.getXml(doc.package, styles))
    }))

  it("keeps, removes and inserts blocks with flatMap", () => {
    const doc = Docx.empty.pipe(
      Docx.append([Docx.paragraph("a"), Docx.paragraph("b")]),
      Docx.flatMap((node) => node.text === "a" ? [node, Docx.paragraph("new")] : [])
    )
    assert.deepStrictEqual(doc.pipe(Docx.nodes, Arr.map((node) => node.text)), ["a", "new"])
  })

  it.effect("links to a URL once, however often it is used", () =>
    Effect.gen(function*() {
      const url = "https://effect.website/docs"
      const doc = Docx.empty.pipe(Docx.append([
        Docx.paragraph(["See ", Docx.link("the docs", url), " and ", Docx.link("again", url)]),
        Docx.paragraph(Docx.link("down", "#end"))
      ]))
      const reopened = yield* Docx.encode(doc).pipe(Effect.flatMap(Docx.decode))
      assert.deepStrictEqual(reopened.pipe(Docx.nodes, Arr.map((node) => node.text)), [
        "See the docs and again",
        "down"
      ])
      const rels = Opc.getXml(reopened.package, "word/_rels/document.xml.rels")!
      const external = Arr.filter(elements(rels), (rel) => rel.attributes.TargetMode === "External")
      assert.deepStrictEqual(Arr.map(external, (rel) => rel.attributes.Target), [url])
      const links = descendants(Opc.getXml(reopened.package, reopened.main)!, "w:hyperlink")
      const id = external[0]!.attributes.Id
      assert.deepStrictEqual(Arr.map(links, (link) => link.attributes["r:id"] ?? link.attributes["w:anchor"]), [
        id,
        id,
        "end"
      ])
    }))

  it("gives nested and later bookmarks ids of their own", () => {
    const doc = Docx.empty.pipe(
      Docx.append([Docx.bookmark("outer", [Docx.heading(1, "a"), Docx.bookmark("inner", [Docx.paragraph("b")])])]),
      Docx.append([Docx.bookmark("later", [Docx.paragraph("c")])])
    )
    const main = Opc.getXml(doc.package, doc.main)!
    const starts = Arr.map(descendants(main, "w:bookmarkStart"), (node) => node.attributes["w:id"])
    const ends = Arr.map(descendants(main, "w:bookmarkEnd"), (node) => node.attributes["w:id"])
    assert.strictEqual(new Set(starts).size, 3)
    assert.deepStrictEqual(new Set(ends), new Set(starts))
  })

  it("shares one list definition between lists, and restarts numbering", () => {
    const list = Docx.numbered(["a", "b"])
    const doc = Docx.empty.pipe(Docx.append([list, Docx.paragraph("between"), list]))
    const numbering = Opc.getXml(doc.package, "word/numbering.xml")!
    assert.strictEqual(childrenNamed(numbering, "w:abstractNum").length, 1)
    assert.strictEqual(childrenNamed(numbering, "w:num").length, 2)
    assert.strictEqual(descendants(numbering, "w:startOverride").length, 2)
  })

  it("throws for a style that neither the document nor the library has", () => {
    const blocks = [Docx.paragraph(Docx.text("x", { style: "Code" }))]
    assert.throws(() => Docx.append(Docx.empty, blocks), /no character style "Code", only: Hyperlink/)
    assert.throws(() => Docx.setStyle(Docx.empty, "Quote", { basedOn: "Nrmal" }), /no paragraph style "Nrmal"/)
    const doc = Docx.empty.pipe(Docx.setStyle("Code", { type: "character" }), Docx.append(blocks))
    assert.deepStrictEqual(doc.pipe(Docx.nodes, Arr.map((node) => node.text)), ["x"])
  })

  it("bases the styles it adds on Normal, so that they follow its font", () => {
    const doc = Docx.empty.pipe(
      Docx.setStyle("Normal", { font: "Arial" }),
      Docx.append([Docx.title("a"), Docx.heading(2, "b"), Docx.bullets(["c"])])
    )
    const bases = Arr.map(
      descendants(Opc.getXml(doc.package, "word/styles.xml")!, "w:basedOn"),
      (node) => node.attributes["w:val"]
    )
    assert.deepStrictEqual(bases, ["Normal", "Normal", "Normal"])
  })

  it("replaces a style under the id it has", () => {
    const doc = Docx.empty.pipe(
      Docx.setStyle("Quote", { basedOn: "Normal", italic: true }),
      Docx.append([Docx.paragraph("q", { style: "quote" })]),
      Docx.setStyle("Quote", { bold: true })
    )
    const quotes = Arr.filter(
      childrenNamed(Opc.getXml(doc.package, "word/styles.xml")!, "w:style"),
      (style) => style.attributes["w:styleId"] === "Quote"
    )
    assert.strictEqual(quotes.length, 1)
    assert.strictEqual(descendants(quotes[0]!, "w:b").length, 1)
    assert.strictEqual(descendants(quotes[0]!, "w:i").length, 0)
  })

  it.effect("rejects a file of another format", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.xlsx")
      const error = yield* Effect.flip(Docx.decode(bytes))
      assert.strictEqual(error.reason._tag, "Unsupported")
    }))
})
