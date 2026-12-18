import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Docx, Markdown, Pdf } from "@jpowersdev/effect-office"
import { Console, Effect, FileSystem } from "effect"

const source = `# Effect Office 0.1

> Immutable Office, PDF, calendar, contact, email, and Markdown values on \`effect@4.2.1\`.

## Supported formats

| Module | Format | Notes |
| --- | --- | --- |
| \`Docx\` | \`.docx\` / \`.dotx\` | Inline images, links, tables, styles |
| \`Xlsx\` | \`.xlsx\` / \`.xltx\` | Typed \`Schema\` rows, formulas, CSV interop |
| \`Pptx\` | \`.pptx\` / \`.potx\` | Layouts, shapes, deduplicated media |
| \`Pdf\` | \`.pdf\` | PDF 1.5+ decoding, \`flatMap\`, \`merge\`, PNG/JPEG |
| \`Ical\` / \`Vcard\` | \`.ics\` / \`.vcf\` | RFC 5545/6350 folding and untouched props |
| \`Mime\` / \`Eml\` | \`.eml\` | Multipart trees, RFC 2047 headers, attachments |

## Quick taste

\`\`\`ts
const md = Markdown.decodeString(source)
const docxBytes = yield* md.pipe(Markdown.toDocx, Docx.encode)
const pdfBytes = yield* md.pipe(Markdown.toPdf, Pdf.encode)
\`\`\`

## TODO

- Drop this draft section before publishing.
`

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem

  // Parse Markdown, strip the draft TODO section, and convert to both Docx and Pdf
  let dropping = false
  const cleaned = Markdown.decodeString(source).pipe(
    Markdown.flatMap((block) => {
      if (block._tag === "Heading" && Markdown.plainText(block.children) === "TODO") {
        dropping = true
        return []
      }
      return dropping ? [] : [block]
    })
  )

  const mdBytes = yield* Markdown.encode(cleaned)
  yield* fs.writeFile(`${import.meta.dirname}/release-notes.md`, mdBytes)

  const docxBytes = yield* cleaned.pipe(Markdown.toDocx, Docx.encode)
  const pdfBytes = yield* cleaned.pipe(Markdown.toPdf, Pdf.encode)
  yield* Console.log(`Converted release-notes.md -> docx (${docxBytes.length} B), pdf (${pdfBytes.length} B)`)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
