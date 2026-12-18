import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Docx from "../src/Docx.ts"
import * as Eml from "../src/Eml.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Pdf from "../src/Pdf.ts"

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

it.effect("parses, edits, round-trips Markdown, and converts cleanly to Docx and Pdf", () =>
  Effect.gen(function*() {
    const doc = Markdown.decodeString(sample)
    assert.deepStrictEqual(
      Arr.map(doc.blocks, (b) => b._tag),
      ["Heading", "Paragraph", "Blockquote", "Heading", "Table", "CodeBlock", "List", "Rule", "List"]
    )

    // Canonical round-trip preserves structure
    const serialized = Markdown.encodeString(doc)
    const reparsed = Markdown.decodeString(serialized)
    assert.deepStrictEqual(reparsed.blocks, doc.blocks)

    // flatMap editing works identically to Docx/Pptx/Pdf
    const trimmed = doc.pipe(Markdown.flatMap((block) => block._tag === "Rule" ? [] : [block]))
    assert.strictEqual(trimmed.blocks.length, doc.blocks.length - 1)

    // Convert to Docx and round-trip decode
    const docxBytes = yield* doc.pipe(Markdown.toDocx, Docx.encode)
    const reopenedDocx = yield* Docx.decode(docxBytes)
    const docxTexts = reopenedDocx.pipe(Docx.nodes, Arr.map((n) => n.text))
    assert.include(docxTexts, "Hello Effect")
    assert.include(docxTexts, "A short callout note.")

    // Convert to Pdf and round-trip decode
    const pdfBytes = yield* doc.pipe(Markdown.toPdf, Pdf.encode)
    const reopenedPdf = yield* Pdf.decode(pdfBytes)
    assert.strictEqual(Pdf.pages(reopenedPdf).length, 1)
    assert.strictEqual(reopenedPdf.metadata.title, "Hello Effect")

    // Convert to HTML
    const html = Markdown.toHtml(doc)
    assert.include(html, "<h1>Hello <strong>Effect</strong></h1>")
    assert.include(
      html,
      "<p>A paragraph with <em>italic</em>, <code>inline code</code>, and a <a href=\"https://effect.website\">link</a>.</p>"
    )
    assert.include(html, "<blockquote>\n<p>A short callout note.</p>\n</blockquote>")
    assert.include(html, "<th style=\"text-align:left\">Name</th><th style=\"text-align:right\">Status</th>")
    assert.include(html, "<pre><code class=\"language-ts\">const x = 1</code></pre>")
    assert.include(html, "<ul>\n<li>First item</li>\n<li>Second item</li>\n</ul>")
    assert.include(html, "<hr>")
    assert.include(html, "<ol>\n<li>Step one</li>\n<li>Step two</li>\n</ol>")
  }))

it.effect("escapes HTML in Markdown.toHtml and composes with Eml", () =>
  Effect.gen(function*() {
    const body = Markdown.decodeString(
      "Hi **Ada & Grace**, see `<script>` and ![logo \"1\"](https://example.com/a?x=1&y=2).\n"
    )
    const html = Markdown.toHtml(body)
    assert.strictEqual(
      html,
      "<p>Hi <strong>Ada &amp; Grace</strong>, see <code>&lt;script&gt;</code> and <img src=\"https://example.com/a?x=1&amp;y=2\" alt=\"logo &quot;1&quot;\">.</p>"
    )

    const bytes = yield* Eml.make({
      from: "events@effect.website",
      to: "ada@example.com",
      subject: "Invite",
      text: Markdown.encodeString(body),
      html
    }).pipe(Eml.encode)
    const reopened = yield* Eml.decode(bytes)
    assert.strictEqual(Eml.html(reopened), html)
    assert.include(Eml.text(reopened) ?? "", "Ada & Grace")
  }))
