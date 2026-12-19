<p align="center">
  <img src="assets/logo.svg" alt="effect-office logo" width="128" height="128" />
</p>

<h1 align="center">effect-office</h1>

<p align="center">
  Create, read, edit, and convert Word, Excel, PowerPoint, PDF, Markdown, EPUB, OpenDocument, iCalendar, vCard, and email files with Effect.
</p>

Runnable scripts and their generated output files live side by side in [examples/](examples/). Run `pnpm example` to regenerate them all.

## Modules

| Module                                 | Formats                                               | Highlights                                                            | Example                                                                         |
| -------------------------------------- | ----------------------------------------------------- | --------------------------------------------------------------------- | ------------------------------------------------------------------------------- |
| [`Docx`](#docx)                        | `.docx`, `.dotx`, `.docm`                             | Immutable blocks, `flatMap`, styles, tables, links, bookmarks, images | [why-effect.ts](examples/why-effect.ts) → [docx](examples/why-effect.docx)      |
| [`Xlsx`](#xlsx)                        | `.xlsx`, `.xltx`, `.xlsm`                             | Cell & column styles, formulas, `Schema` rows, CSV/TSV interop        | [fibers.ts](examples/fibers.ts) → [xlsx](examples/fibers.xlsx)                  |
| [`Pptx`](#pptx)                        | `.pptx`, `.potx`, `.pptm`                             | Layouts, slide `flatMap`, shapes, backgrounds, deduplicated images    | [effect-ui.ts](examples/effect-ui.ts) → [pptx](examples/effect-ui.pptx)         |
| [`Pdf`](#pdf)                          | `.pdf` (1.4 & 1.5+ `/XRef`/`/ObjStm`)                 | `flatMap`, `merge`, `flow` pagination, `extractText`, TTF/OTF fonts   | [cheatsheet.ts](examples/cheatsheet.ts) → [pdf](examples/cheatsheet.pdf)        |
| [`Markdown`](#markdown)                | `.md`                                                 | CommonMark/GFM AST, parser, serializer, `flatMap`                     | [release-notes.ts](examples/release-notes.ts) → [md](examples/release-notes.md) |
| [`Convert`](#convert)                  | Markdown ↔ HTML ↔ Word ↔ EPUB ↔ ODT, Pptx/Xlsx, → PDF | Cross-format semantic conversions, template append, styled HTML       | [release-notes.ts](examples/release-notes.ts)                                   |
| [`Ical`](#ical)                        | `.ics`                                                | RFC 5545 folding, `DateTime.Utc`, `flatMap`, preserves `VTIMEZONE`    | [meetup.ts](examples/meetup.ts) → [ics](examples/meetup.ics)                    |
| [`Vcard`](#vcard)                      | `.vcf`                                                | RFC 6350 multi-card files, `flatMap`, preserves unknown properties    | [contact.ts](examples/contact.ts) → [vcf](examples/contact.vcf)                 |
| [`Eml` & `Mime`](#eml--mime)           | `.eml`, MIME entities                                 | RFC 5322/2045/2047 headers, `base64`/`quoted-printable`, attachments  | [invite.ts](examples/invite.ts) → [eml](examples/invite.eml)                    |
| [`Mbox`](#mbox)                        | `.mbox` (RFC 4155 / mboxrd)                           | Incremental `Stream` decoder & encoder over `Eml`                     | [archive.ts](examples/archive.ts) → [mbox](examples/archive.mbox)               |
| [`Epub`](#epub)                        | `.epub` (EPUB 3)                                      | Immutable chapters, `flatMap`, assets, uncompressed `mimetype`        | [handbook.ts](examples/handbook.ts) → [epub](examples/handbook.epub)            |
| [`Odt` / `Ods` / `Odp`](#opendocument) | `.odt`, `.ods`, `.odp`                                | OpenDocument text, spreadsheets, and presentations                    | [open-doc.ts](examples/open-doc.ts) → [odt](examples/open-doc.odt)              |
| [`Detect`](#detect)                    | All supported formats                                 | Sniff format, MIME type, and extension from raw `Uint8Array` bytes    | —                                                                               |

---

### `Docx`

Build documents from blocks, replace placeholders across runs and headers, and transform existing blocks with `flatMap`.

```ts
import { Docx } from "@jpowersdev/effect-office"
import { Effect } from "effect"

const doc = Docx.empty.pipe(
  Docx.append([
    Docx.title("Quarterly report"),
    Docx.paragraph(["Prepared for ", Docx.text("{{customer}}", { bold: true })]),
    Docx.table([["Region", "Q4"], ["North", "134"]], { header: true, headerFill: "0F172A", headerColor: "FFFFFF" })
  ]),
  Docx.replaceText("{{customer}}", "Acme & Sons")
)

const bytes = Effect.runPromise(Docx.encode(doc))
```

### `Xlsx`

Edit cells and column widths by address, or decode and append rows through an Effect `Schema` (reporting errors by cell, such as `Sales!B4`).

```ts
import { Xlsx } from "@jpowersdev/effect-office"
import { Effect, Schema } from "effect"

const Sale = Schema.Struct({ Region: Schema.String, Q4: Schema.Finite })

const program = Effect.gen(function*() {
  const workbook = yield* Xlsx.empty.pipe(
    Xlsx.addSheet("Sales", []),
    Xlsx.appendRecords("Sales", Sale, [{ Region: "North", Q4: 134 }])
  )
  const styled = workbook.pipe(
    Xlsx.setCells("Sales", { B3: Xlsx.styled(Xlsx.formula("SUM(B2:B2)"), { bold: true, format: "#,##0" }) }),
    Xlsx.setColumns("Sales", { A: 18, B: 12 })
  )
  return yield* Xlsx.encode(styled)
})
```

### `Pptx`

Fill slide layouts, place styled text boxes and images, and keep, duplicate, or drop slides with `flatMap`.

```ts
import { Pptx } from "@jpowersdev/effect-office"

const deck = Pptx.empty.pipe(
  Pptx.append([
    Pptx.slide("Title Slide", { title: "effect/ui", body: ["Pure components for {{team}}"] }),
    Pptx.slide("Title and Content", { title: "Highlights", body: ["Scoped commands", "Pluggable Host layer"] }),
    Pptx.slide("Title Only", { title: "Draft" })
  ]),
  Pptx.replaceText("{{team}}", "Effect 4.2"),
  Pptx.flatMap((slide) => slide.title === "Draft" ? [] : [slide])
)
```

### `Pdf`

Generate PDFs from layout blocks, or decode existing PDF 1.4/1.5+ files to reorder, filter, and merge pages without touching their streams.

```ts
import { Pdf } from "@jpowersdev/effect-office"
import { Effect } from "effect"

const program = Effect.gen(function*() {
  const doc = Pdf.empty.pipe(
    Pdf.setMetadata({ title: "Quick Reference" }),
    Pdf.append([
      Pdf.page([
        Pdf.title("Effect 4.2"),
        Pdf.paragraph("Immutable PDFs with PNG/JPEG images and standard fonts."),
        Pdf.table([["Module", "Purpose"], ["Pdf", "Create, merge, and reorder pages"]], { header: true })
      ])
    ])
  )
  const bytes = yield* Pdf.encode(doc)
  const reopened = yield* Pdf.decode(bytes)
  return yield* Pdf.encode(Pdf.merge([reopened, reopened]))
})
```

### `Markdown`

Parse and transform CommonMark/GFM ASTs and serialize back to canonical Markdown.

```ts
import { Markdown } from "@jpowersdev/effect-office"

const doc = Markdown.decodeString("# Release\n\n- Shipped **Pdf** and `Convert`.\n\n---\n").pipe(
  Markdown.flatMap((block) => block._tag === "Rule" ? [] : [block])
)

const text = Markdown.encodeString(doc)
```

### `Convert`

Convert semantically across Markdown, HTML, Word (`.docx`), PowerPoint (`.pptx`), Excel (`.xlsx`), and PDF. Unlike native edits (`Docx.flatMap`, `Pdf.flatMap`), cross-format conversions are lossy and carry semantic structure rather than format-specific layout or CSS.

```ts
import { Convert, Docx, Markdown, Pdf } from "@jpowersdev/effect-office"
import { Effect } from "effect"

const program = Effect.gen(function*() {
  const md = Markdown.decodeString("# Release\n\n- Shipped **Convert**.\n")
  const html = Convert.markdownToHtml(md, { styled: true })
  const docx = Convert.markdownToDocx(md)
  const backToMd = Convert.docxToMarkdown(docx)
  const pdfBytes = yield* Convert.htmlToPdf(html).pipe(Pdf.encode)
  return { html, backToMd, pdfBytes, docxBytes: yield* Docx.encode(docx) }
})
```

### `Ical`

Create and edit RFC 5545 calendars using `DateTime.Utc`, while keeping `VTIMEZONE`, `VALARM`, and custom properties intact.

```ts
import { Ical } from "@jpowersdev/effect-office"
import { DateTime } from "effect"

const calendar = Ical.empty.pipe(
  Ical.setName("Effect Meetup"),
  Ical.append([
    Ical.event({
      uid: "keynote@effect.website",
      summary: "Opening Keynote: Effect 4.2",
      start: DateTime.makeUnsafe("2026-05-14T16:00:00Z"),
      end: DateTime.makeUnsafe("2026-05-14T17:00:00Z"),
      location: "Main Hall"
    })
  ])
)
```

### `Vcard`

Read, edit, and serialize RFC 6350 contact files with `flatMap`.

```ts
import { Vcard } from "@jpowersdev/effect-office"

const contacts = Vcard.empty.pipe(
  Vcard.append([
    Vcard.contact({
      fullName: "Ada Lovelace",
      organization: "Effect Community",
      emails: [{ value: "ada@example.com", type: "work" }]
    })
  ])
)
```

### `Eml` & `Mime`

Build multipart `.eml` messages with plain text, HTML, and binary attachments—or use `Mime` directly for raw RFC 5322/2045/2047 entities.

```ts
import { Convert, Eml, Markdown } from "@jpowersdev/effect-office"
import { DateTime } from "effect"

const body = Markdown.decodeString("See you in **{{city}}**.")

const email = Eml.make({
  from: { name: "Effect Team", email: "events@effect.website" },
  to: "ada@example.com",
  subject: "Effect Meetup — {{city}}",
  date: DateTime.makeUnsafe("2026-05-01T17:00:00Z"),
  text: Markdown.encodeString(body),
  html: Convert.markdownToHtml(body)
}).pipe(
  Eml.replaceText("{{city}}", "San Francisco")
)
```

### `Mbox`

Stream `.mbox` archives incrementally into and out of `Eml.Email` values with reversible mboxrd `From` escaping.

```ts
import { Eml, Mbox } from "@jpowersdev/effect-office"
import { Stream } from "effect"

const subjects = (chunks: Stream.Stream<Uint8Array>) =>
  chunks.pipe(
    Mbox.decodeStream,
    Stream.map((entry) => Eml.subject(entry.email))
  )
```

### `Epub`

Read, edit, and write EPUB 3 e-books with ordered XHTML chapters, navigation TOC, and bundled assets.

```ts
import { Convert, Epub, Markdown } from "@jpowersdev/effect-office"
import { Effect } from "effect"

const md = Markdown.decodeString("# Chapter 1\n\nHello.\n\n## Chapter 2\n\nWorld.\n")
const bytes = Effect.runPromise(Convert.markdownToEpub(md, { author: "Effect Team" }).pipe(Epub.encode))
```

### `OpenDocument`

Create, read, and edit LibreOffice / OpenDocument `.odt`, `.ods`, and `.odp` files while preserving untouched package parts.

```ts
import { Ods, Odt } from "@jpowersdev/effect-office"

const doc = Odt.empty.pipe(Odt.append([Odt.heading(1, "Notes"), Odt.paragraph("Ready.")]))
const sheet = Ods.empty.pipe(Ods.addSheet("Data", [["Name", "Count"], ["Fibers", 42]]))
```

### `Detect`

Identify which format raw bytes represent before decoding (inspecting magic bytes, ZIP manifests, and text headers).

```ts
import { Detect } from "@jpowersdev/effect-office"
import { Effect } from "effect"

const format = (bytes: Uint8Array) => Effect.runPromise(Detect.detect(bytes))
```

---

## Design

- **Immutable values.** Edits are pure, pipeable functions; only decoding and encoding bytes are effects.
- **Untouched parts stay verbatim.** Unmodified OOXML parts, PDF objects/streams, iCalendar/vCard properties, and MIME headers are written back unchanged.
- **Consistent structural editing.** Existing content decodes into `Node` values and `flatMap` decides what to keep, drop, duplicate, or replace.
- **Typed errors for files, throws for code bugs.** Invalid inputs fail with typed `OfficeError` or `SchemaError`. Invalid sheet names or unknown style names throw.

## Limitations

- **Word:** no nested lists, page setup, or cell-level table edits.
- **Excel:** no images, row insertion, shared-formula overwrites, or formula evaluation; sheets are held in memory.
- **OOXML:** only transitional namespaces with standard Office prefixes; XML comments are dropped from edited parts.
- **PDF:** no complex script shaping (RTL/Indic ligatures), encryption, or AcroForms.
