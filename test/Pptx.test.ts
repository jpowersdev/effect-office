import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import { descendants } from "../src/internal/xml.ts"
import * as Opc from "../src/Opc.ts"
import * as Pptx from "../src/Pptx.ts"
import { changedParts, fixture } from "./utils.ts"

const titles = (presentation: Pptx.Presentation) => presentation.pipe(Pptx.nodes, Arr.map((node) => node.title))

it.layer(NodeServices.layer)("Pptx", (it) => {
  it.effect("rewrites nothing when nothing is edited", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.pptx")
      const deck = yield* Pptx.decode(bytes)
      const saved = yield* Pptx.encode(deck)
      const changed = yield* changedParts(bytes, saved)
      assert.deepStrictEqual(changed, [])
    }))

  it.effect("removes the notes of a slide along with it", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.pptx")
      const deck = yield* Pptx.decode(bytes)
      const edited = deck.pipe(Pptx.flatMap((node) => node.title === "One" ? [] : [node]))
      const removed = Arr.filter(deck.package.parts.keys(), (path) => !edited.package.parts.has(path)).sort()
      assert.deepStrictEqual(removed, [
        "ppt/notesSlides/_rels/notesSlide1.xml.rels",
        "ppt/notesSlides/notesSlide1.xml",
        "ppt/slides/_rels/slide1.xml.rels",
        "ppt/slides/slide1.xml"
      ])
    }))

  it.effect("copies a slide that is returned twice", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.pptx")
      const deck = yield* Pptx.decode(bytes)
      const edited = deck.pipe(Pptx.flatMap((node) => [node, node]))
      const paths = edited.pipe(Pptx.nodes, Arr.map((node) => node.path))
      assert.deepStrictEqual(titles(edited), ["One", "One", "Two {{name}}", "Two {{name}}"])
      assert.strictEqual(new Set(paths).size, 4)
      assert.deepStrictEqual(Opc.related(edited.package, paths[1]!, "slideLayout").length, 1)
    }))

  it.effect("fills the layouts of a deck from elsewhere", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.pptx")
      const deck = yield* Pptx.decode(bytes)
      const edited = deck.pipe(Pptx.append([Pptx.slide("Title and Content", { title: "New", body: ["a", "b"] })]))
      assert.strictEqual(Pptx.nodes(edited)[2]?.text, "New\na\nb")
    }))

  it("says which layouts exist when one is missing", () => {
    assert.throws(() => Pptx.append(Pptx.empty, [Pptx.slide("Nope", {})]), /only: Title Slide/)
  })

  it("writes slide backgrounds and styled rounded text boxes", () => {
    const deck = Pptx.empty.pipe(
      Pptx.append([
        Pptx.slide("Blank", {
          background: "09090B",
          shapes: [
            Pptx.textBox({
              x: 1,
              y: 1,
              width: 4,
              height: 1,
              fill: "18181B",
              border: { color: "27272A", width: 1 },
              rounded: true,
              align: "center",
              valign: "middle",
              padding: 0.1
            }, [Pptx.text("Hello", { color: "FAFAFA" })])
          ]
        })
      ])
    )
    const slidePath = Pptx.nodes(deck)[0]!.path
    const xml = Opc.getXml(deck.package, slidePath)!
    assert.strictEqual(descendants(xml, "p:bg").length, 1)
    assert.strictEqual(descendants(xml, "a:prstGeom")[0]?.attributes.prst, "roundRect")
    assert.strictEqual(descendants(xml, "a:pPr")[0]?.attributes.algn, "ctr")
  })

  it("embeds and deduplicates images across slides, and cleans them up when slides are removed", () => {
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
      0x04,
      0x00,
      0x00,
      0x00,
      0x02
    ])
    const deck = Pptx.empty.pipe(
      Pptx.append([
        Pptx.slide("Title Only", { title: "One", shapes: [Pptx.image(png, { x: 1, y: 1, width: 2, alt: "Mark" })] }),
        Pptx.slide("Title Only", { title: "Two", shapes: [Pptx.image(png, { x: 2, y: 2, width: 1 })] })
      ])
    )
    const media = Arr.filter(Arr.fromIterable(deck.package.parts.keys()), (path) => path.startsWith("ppt/media/"))
    assert.deepStrictEqual(media, ["ppt/media/image1.png"])
    const slide1 = Opc.getXml(deck.package, Pptx.nodes(deck)[0]!.path)!
    const ext = descendants(slide1, "a:ext")[0]!
    assert.strictEqual(ext.attributes.cx, "1828800")
    assert.strictEqual(ext.attributes.cy, "914400")
    const stripped = deck.pipe(Pptx.flatMap(() => []))
    const remaining = Arr.filter(
      Arr.fromIterable(stripped.package.parts.keys()),
      (path) => path.startsWith("ppt/media/")
    )
    assert.deepStrictEqual(remaining, [])
  })

  it.effect("renders tables on slides and round-trips through encode/decode", () =>
    Effect.gen(function*() {
      const deck = Pptx.empty.pipe(
        Pptx.append([
          Pptx.slide("Title Only", {
            title: "Benchmarks",
            shapes: [
              Pptx.table(
                { x: 0.7, y: 1.6, width: 11.9, height: 2.2, header: true, stripeFill: "F8FAFC" },
                [
                  ["Module", "Status"],
                  ["Docx", "Ready"],
                  ["Pptx", "Ready"]
                ]
              )
            ]
          })
        ])
      )
      const bytes = yield* Pptx.encode(deck)
      const reopened = yield* Pptx.decode(bytes)
      const node = Pptx.nodes(reopened)[0]!
      assert.include(node.text, "Module")
      assert.include(node.text, "Ready")
      const edited = reopened.pipe(Pptx.replaceText("Ready", "Shipped"))
      assert.include(Pptx.nodes(edited)[0]!.text, "Shipped")
    }))
})
