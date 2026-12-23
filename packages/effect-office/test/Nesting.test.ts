import { assert, describe, it } from "@effect/vitest"
import * as Effect from "effect/Effect"
import * as Str from "effect/String"
import * as Convert from "../src/Convert.ts"
import * as Document from "../src/Document.ts"
import * as Docx from "../src/Docx.ts"
import { child, el, mapChildren, withChildren } from "../src/internal/xml.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Opc from "../src/Opc.ts"

/** The bytes of a Word file with a word inside so many tracked insertions. */
const insertions = (count: number) => {
  const base = Docx.append(Docx.empty, [Docx.paragraph("placeholder")])
  let content = el("w:r", {}, [el("w:t", {}, ["deep"])])
  for (let i = 0; i < count; i++) content = el("w:ins", {}, [content])
  const root = mapChildren(
    Opc.getXml(base.package, base.main)!,
    (body) => withChildren(body, [el("w:p", {}, [content]), child(body, "w:sectPr")!])
  )
  return Docx.encode({ ...base, package: Opc.setXml(base.package, base.main, root) })
}

describe("deep nesting", () => {
  it.effect("is read in a Word file up to a limit, and an error after it", () =>
    Effect.gen(function*() {
      const doc = yield* insertions(240).pipe(Effect.flatMap(Docx.decode))
      assert.strictEqual(doc.pipe(Convert.docxToDocument, Document.plainText), "deep")
      const error = yield* insertions(600).pipe(Effect.flatMap(Docx.decode), Effect.flip)
      assert.strictEqual(error._tag, "OfficeError")
    }))

  for (const [open, close] of [["<div>", "</div>"], ["<table><tr><td>", "</td></tr></table>"]] as const) {
    it(`keeps the text of HTML, and what comes after it: ${open}`, () => {
      const html = `${Str.repeat(20_000)(open)}deep${Str.repeat(20_000)(close)}<p>after</p>`
      const doc = Convert.htmlToDocument(html)
      assert.include(Document.plainText(doc), "deep")
      assert.deepStrictEqual(doc.blocks[doc.blocks.length - 1], Document.paragraph("after"))
    })
  }

  it("does not hold up Markdown with many markers on a line", () => {
    const doc = Markdown.decodeString(`${Str.repeat(5000)("- ")}x`)
    assert.strictEqual(doc.blocks[0]?._tag, "List")
    assert.strictEqual(Markdown.decodeString(" * * *").blocks[0]?._tag, "Rule")
  })
})
