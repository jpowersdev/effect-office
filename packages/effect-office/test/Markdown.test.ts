import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Schema from "effect/Schema"
import * as Markdown from "../src/Markdown.ts"

const sample = `# Hello **Effect**

A paragraph with *italic*, \`inline code\`, and a [link](https://effect.website).

> A short callout note.

## Summary

| Name | Status |
| :--- | ---: |
| \`Docx\` | Ready |
| \`Pdf\` | Ready |

\`\`\`ts
const x = 1
\`\`\`

- First item
- Second item

---

1. Step one
2. Step two
`

it.effect("parses, edits, and round-trips Markdown", () =>
  Effect.gen(function*() {
    const doc = Markdown.decodeString(sample)
    assert.deepStrictEqual(
      Arr.map(doc.blocks, (b) => b._tag),
      ["Heading", "Paragraph", "Blockquote", "Heading", "Table", "CodeBlock", "List", "Rule", "List"]
    )

    const serialized = Markdown.encodeString(doc)
    const reparsed = Markdown.decodeString(serialized)
    assert.deepStrictEqual(reparsed.blocks, doc.blocks)

    const bytes = yield* Markdown.encode(doc)
    const decoded = yield* Markdown.decode(bytes)
    assert.deepStrictEqual(decoded.blocks, doc.blocks)

    const trimmed = doc.pipe(Markdown.flatMap((block) => block._tag === "Rule" ? [] : [block]))
    assert.strictEqual(trimmed.blocks.length, doc.blocks.length - 1)
  }))

it("round-trips GFM strikethrough and task lists", () => {
  const md = "Ship ~~legacy~~ **v1**:\n\n- [x] Done item\n- [ ] Pending item\n"
  const doc = Markdown.decodeString(md)
  assert.strictEqual(Markdown.encodeString(doc), md)
  const list = doc.blocks[1]!
  assert.strictEqual(list._tag, "List")
  if (list._tag === "List") {
    assert.deepStrictEqual(list.checked, [true, false])
  }
})

it("parses, edits, and serializes YAML frontmatter via effect/encoding/Yaml", () => {
  const raw = `---
title: Release 0.1
author: Ada Lovelace
tags:
  - effect
  - office
---

# Release 0.1

Body paragraph.
`
  const doc = Markdown.decodeString(raw)
  assert.deepStrictEqual(doc.frontmatter, {
    title: "Release 0.1",
    author: "Ada Lovelace",
    tags: ["effect", "office"]
  })
  assert.strictEqual(doc.blocks.length, 2)
  const serialized = Markdown.encodeString(doc)
  const reparsed = Markdown.decodeString(serialized)
  assert.deepStrictEqual(reparsed.frontmatter, doc.frontmatter)
  assert.deepStrictEqual(reparsed.blocks, doc.blocks)

  const updated = doc.pipe(Markdown.setFrontmatter({ title: "Release 0.2" }))
  assert.deepStrictEqual(updated.frontmatter, { title: "Release 0.2" })
})

it.effect("parses TOML +++ frontmatter and decodes typed frontmatter via Schema", () =>
  Effect.gen(function*() {
    const Post = Schema.Struct({
      title: Schema.String,
      draft: Schema.Boolean,
      order: Schema.Finite
    })
    const doc = Markdown.decodeString(`+++
title = "Hugo Post"
draft = false
order = 3
+++

# Hugo Post
`)
    const meta = yield* doc.pipe(Markdown.decodeFrontmatter(Post))
    assert.deepStrictEqual(meta, { title: "Hugo Post", draft: false, order: 3 })
  }))

it("parses and round-trips footnotes, inline & display math, definition lists, autolinks, reference links, and HTML entities", () => {
  const md = `See [Effect][ef] and https://example.com/docs. Energy is $E = mc^2$ &mdash; noted[^1] &#x2713;.

$$
\\int_0^1 x^2 \\, dx = \\frac{1}{3}
$$

Effect
: A TypeScript library for structured concurrency.
: Also provides schema and streams.

[^1]: Verified by Albert &amp; peers.

[ef]: https://effect.website
`
  const doc = Markdown.decodeString(md)
  assert.deepStrictEqual(
    Arr.map(doc.blocks, (b) => b._tag),
    ["Paragraph", "MathBlock", "DefinitionList", "FootnoteDef"]
  )
  const p = doc.blocks[0]!
  assert.strictEqual(p._tag, "Paragraph")
  if (p._tag === "Paragraph") {
    const links = Arr.filter(p.children, (n) => n._tag === "Link")
    assert.strictEqual(links.length, 2)
    assert.strictEqual(links[0]?._tag === "Link" ? links[0].url : "", "https://effect.website")
    assert.strictEqual(links[1]?._tag === "Link" ? links[1].url : "", "https://example.com/docs")
    assert.isTrue(p.children.some((n) => n._tag === "Math" && n.tex === "E = mc^2"))
    assert.isTrue(p.children.some((n) => n._tag === "FootnoteRef" && n.id === "1"))
    const plain = Markdown.plainText(p.children)
    assert.include(plain, "\u2014")
    assert.include(plain, "\u2713")
  }
  const math = doc.blocks[1]!
  assert.strictEqual(math._tag, "MathBlock")
  if (math._tag === "MathBlock") assert.include(math.tex, "\\frac{1}{3}")

  const dl = doc.blocks[2]!
  assert.strictEqual(dl._tag, "DefinitionList")
  if (dl._tag === "DefinitionList") {
    assert.strictEqual(dl.items.length, 1)
    assert.strictEqual(dl.items[0]?.definitions.length, 2)
  }

  const fn = doc.blocks[3]!
  assert.strictEqual(fn._tag, "FootnoteDef")
  if (fn._tag === "FootnoteDef") {
    assert.strictEqual(fn.id, "1")
    assert.strictEqual(Markdown.plainText(fn.children), "Verified by Albert & peers.")
  }

  // Round-trip through encodeString -> decodeString
  const reparsed = doc.pipe(Markdown.encodeString, Markdown.decodeString)
  assert.deepStrictEqual(reparsed.blocks, doc.blocks)

  // Intraword underscores stay plain text while standalone _italic_ and __bold__ parse
  const underscoreInlines = Markdown.parseInlines("foo_bar_baz and foo__bar__baz with _italic_ and __bold__")
  assert.isTrue(underscoreInlines.some((n) => n._tag === "Text" && n.text.includes("foo_bar_baz")))
  assert.isTrue(underscoreInlines.some((n) => n._tag === "Text" && n.text.includes("foo__bar__baz")))
  assert.isTrue(underscoreInlines.some((n) => n._tag === "Emphasis" && Markdown.plainText(n.children) === "italic"))
  assert.isTrue(underscoreInlines.some((n) => n._tag === "Strong" && Markdown.plainText(n.children) === "bold"))

  // Currency amounts stay plain text (not inline math) and prototype-property entities stay literal
  const currencyInlines = Markdown.parseInlines("Tickets are $5-$10 today (US$3, CA$4) &constructor; &toString;")
  assert.isFalse(currencyInlines.some((n) => n._tag === "Math"))
  assert.strictEqual(
    Markdown.plainText(currencyInlines),
    "Tickets are $5-$10 today (US$3, CA$4) &constructor; &toString;"
  )
})
