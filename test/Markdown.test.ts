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
