import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Docx from "../src/Docx.ts"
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

  it.effect("rejects a file of another format", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.xlsx")
      const error = yield* Effect.flip(Docx.decode(bytes))
      assert.strictEqual(error.reason._tag, "Unsupported")
    }))
})
