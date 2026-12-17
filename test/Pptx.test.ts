import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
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
})
