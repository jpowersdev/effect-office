import { assert, it } from "@effect/vitest"
import * as Document from "../src/Document.ts"
import * as Docx from "../src/Docx.ts"
import * as Pdf from "../src/Pdf.ts"

it("builds, inspects, normalizes, and transforms semantic Document values", () => {
  const pngBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47])
  const doc = Document.make(
    [
      Document.heading(1, "Architecture Guide"),
      Document.paragraph([
        "Read ",
        Document.strong("important"),
        " ",
        Document.emphasis("notes"),
        ", ",
        Document.underline("underlined"),
        ", ",
        Document.strike("old"),
        ", x",
        Document.superscript("2"),
        " + H",
        Document.subscript("2"),
        "O, ",
        Document.code("Effect.gen"),
        Document.hardBreak,
        Document.link("Effect Website", "https://effect.website", { title: "Home" })
      ]),
      Document.blockquote([Document.paragraph("Watch out for cycles")], { callout: "warning" }),
      Document.bulletList(["Alpha", "Beta"]),
      Document.orderedList(["Step 1", "Step 2"], 3),
      Document.table(["Metric", "Value"], [["Tests", "163"]], ["left", "right"]),
      Document.codeBlock("const x = 1", "ts"),
      Document.paragraph(Document.image("logo.png", { alt: "Logo", bytes: pngBytes, mimeType: "image/png" })),
      Document.rule
    ],
    { title: "Architecture Guide", author: "Ada", language: "en", keywords: ["effect", "ir"] }
  )

  assert.isTrue(Document.isDocument(doc))
  assert.isFalse(Document.isDocument(Docx.empty))
  assert.isFalse(Document.isDocument(Pdf.empty))
  assert.isFalse(Document.isDocument("not a doc"))

  assert.deepStrictEqual(Document.headings(doc), [{ level: 1, text: "Architecture Guide" }])
  assert.deepStrictEqual(Document.links(doc), [
    { url: "https://effect.website", text: "Effect Website", title: "Home" }
  ])
  const imgs = Document.images(doc)
  assert.strictEqual(imgs.length, 1)
  assert.strictEqual(imgs[0]?.url, "logo.png")
  assert.strictEqual(imgs[0]?.alt, "Logo")
  assert.strictEqual(imgs[0]?.mimeType, "image/png")
  assert.deepStrictEqual(imgs[0]?.bytes, pngBytes)

  const text = Document.plainText(doc)
  assert.include(text, "Architecture Guide")
  assert.include(text, "Read important notes, underlined, old, x2 + H2O, Effect.gen")
  assert.include(text, "Watch out for cycles")
  assert.include(text, "Metric\tValue")
  assert.include(text, "Tests\t163")

  // Normalization merges adjacent compatible runs and drops empty runs
  const messy = Document.make([
    Document.paragraph([
      Document.text("Hello "),
      Document.text(""),
      Document.text("world"),
      Document.strong("a"),
      Document.strong("b"),
      Document.underline("u1"),
      Document.underline("u2"),
      Document.superscript("1"),
      Document.superscript("2"),
      Document.subscript("i"),
      Document.subscript("j"),
      Document.code("x"),
      Document.code("y"),
      Document.link("one", "https://a.example"),
      Document.link(" two", "https://a.example"),
      Document.link("other", "https://b.example"),
      Document.strong("")
    ])
  ])
  const normalized = Document.normalize(messy)
  const p = normalized.blocks[0]!
  assert.strictEqual(p._tag, "Paragraph")
  if (p._tag === "Paragraph") {
    assert.deepStrictEqual(p.children, [
      Document.text("Hello world"),
      Document.strong("ab"),
      Document.underline("u1u2"),
      Document.superscript("12"),
      Document.subscript("ij"),
      Document.code("xy"),
      Document.link("one two", "https://a.example"),
      Document.link("other", "https://b.example")
    ])
  }

  // Dual transformations: setMetadata, append, concat, mapBlocks, flatMapBlocks, mapInlines
  const updated = doc.pipe(
    Document.setMetadata({ subject: "Design" }),
    Document.append([Document.heading(2, "Appendix")]),
    Document.mapInlines((node) => node._tag === "Link" ? { ...node, url: `${node.url}/docs` } : node),
    Document.flatMapBlocks((block) => block._tag === "Rule" ? [] : [block]),
    Document.mapBlocks((block) =>
      block._tag === "Heading" && block.level === 2 ? Document.heading(3, Document.inlinesText(block.children)) : block
    )
  )
  assert.strictEqual(updated.metadata?.title, "Architecture Guide")
  assert.strictEqual(updated.metadata?.subject, "Design")
  assert.deepStrictEqual(Document.headings(updated), [
    { level: 1, text: "Architecture Guide" },
    { level: 3, text: "Appendix" }
  ])
  assert.strictEqual(Document.links(updated)[0]?.url, "https://effect.website/docs")
  assert.isFalse(updated.blocks.some((b) => b._tag === "Rule"))

  const joined = Document.concat(
    Document.make([Document.paragraph("First")], { title: "Doc A" }),
    Document.make([Document.paragraph("Second")], { title: "Doc B", author: "Grace" })
  )
  assert.strictEqual(joined.metadata?.title, "Doc A")
  assert.strictEqual(joined.metadata?.author, "Grace")
  assert.strictEqual(Document.plainText(joined), "First\nSecond")

  // Guard rejects plain JSON spoof without pipe() or blocks array
  assert.isFalse(Document.isDocument({ _tag: "SemanticDocument", blocks: [] }))
  assert.isFalse(Document.isDocument({ _tag: "SemanticDocument", pipe: () => {} }))

  // Linear-time normalization on thousands of adjacent wrapper runs
  const manyUnderlines = Array.from({ length: 2_000 }, () => Document.underline(Document.hardBreak))
  const merged = Document.normalizeInlines(manyUnderlines)
  assert.strictEqual(merged.length, 1)
  assert.strictEqual(merged[0]?._tag, "Underline")
  if (merged[0]?._tag === "Underline") {
    assert.strictEqual(merged[0].children.length, 2_000)
  }
})
