import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Docx from "../src/Docx.ts"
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
  }))
