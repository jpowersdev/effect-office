# Effect Office 0.2

> Immutable Office, PDF, OpenDocument, EPUB, calendar, contact, email, and Markdown values on `effect@4.2.1`[^deps].

## Supported formats

| Module                  | Format                   | Notes                                                                           |
| ----------------------- | ------------------------ | ------------------------------------------------------------------------------- |
| `Docx`                  | `.docx` / `.dotx`        | Headers/footers, merged tables, nested lists, comments, tracked changes         |
| `Xlsx`                  | `.xlsx` / `.xltx`        | Typed `Schema` rows, formulas, freeze panes, conditional formatting, validation |
| `Pptx`                  | `.pptx` / `.potx`        | Layouts, shapes, transitions, speaker notes, merged tables                      |
| `Pdf`                   | `.pdf`                   | Vector drawings, links, outlines, AcroForm fill/flatten, stamp, decryption      |
| `Odt` / `Ods` / `Odp`   | `.odt` / `.ods` / `.odp` | OpenDocument text, OpenFormula spreadsheets, presentations                      |
| `Ical` / `Vcard`        | `.ics` / `.vcf`          | RFC 5545 `RRULE` expansion, `VTODO`/`VALARM`, structured vCard 4.0              |
| `Mime` / `Eml` / `Mbox` | `.eml` / `.mbox`         | Inline `cid:`, RFC 2231 filenames, threading, streaming mboxrd                  |
| `Markdown` / `Epub`     | `.md` / `.epub`          | Footnotes, math ($O(n)$ single-pass), definition lists, hierarchical TOC        |

## Quick taste

```ts
const program = Effect.gen(function*() {
  const md = Markdown.decodeString(source)
  const docxBytes = yield* md.pipe(Convert.markdownToDocx, Docx.encode)
  const pdfBytes = yield* md.pipe(Convert.markdownToPdf, Pdf.encode)
  return { docxBytes, pdfBytes }
})
```

[^deps]: Zero runtime dependencies outside `effect`.
