# Effect Office 0.1

> Immutable Office, PDF, calendar, contact, email, and Markdown values on `effect@4.2.1`.

## Supported formats

| Module           | Format            | Notes                                           |
| ---------------- | ----------------- | ----------------------------------------------- |
| `Docx`           | `.docx` / `.dotx` | Inline images, links, tables, styles            |
| `Xlsx`           | `.xlsx` / `.xltx` | Typed `Schema` rows, formulas, CSV interop      |
| `Pptx`           | `.pptx` / `.potx` | Layouts, shapes, deduplicated media             |
| `Pdf`            | `.pdf`            | PDF 1.5+ decoding, `flatMap`, `merge`, PNG/JPEG |
| `Ical` / `Vcard` | `.ics` / `.vcf`   | RFC 5545/6350 folding and untouched props       |
| `Mime` / `Eml`   | `.eml`            | Multipart trees, RFC 2047 headers, attachments  |

## Quick taste

```ts
const program = Effect.gen(function*() {
  const md = Markdown.decodeString(source)
  const docxBytes = yield* md.pipe(Convert.markdownToDocx, Docx.encode)
  const pdfBytes = yield* md.pipe(Convert.markdownToPdf, Pdf.encode)
  return { docxBytes, pdfBytes }
})
```
