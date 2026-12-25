<p align="center">
  <img src="https://raw.githubusercontent.com/jpowersdev/effect-office/main/assets/logo.svg" alt="effect-office logo" width="128" height="128" />
</p>

<h1 align="center">effect-office</h1>

<p align="center">
  Create, read, edit, and convert Word, Excel, PowerPoint, PDF, Markdown, EPUB, OpenDocument, iCalendar, vCard, and email files with Effect.
</p>

<p align="center">
  <a href="https://jpowersdev.github.io/effect-office/">Documentation</a> ·
  <a href="https://jpowersdev.github.io/effect-office/api/">API Reference</a> ·
  <a href="https://github.com/jpowersdev/effect-office/tree/main/examples">Examples</a>
</p>

Zero runtime dependencies beyond `effect` (`^4.2.0`); requires Node.js `>= 24`. Scripts and their generated output are in [examples/](https://github.com/jpowersdev/effect-office/tree/main/examples) (`pnpm example` regenerates them).

## Install

```sh
pnpm add @jpowersdev/effect-office effect
```

## Modules

| Module                                 | Formats                                                    | Highlights                                                                              | Example                                                                                                                                                                                     |
| -------------------------------------- | ---------------------------------------------------------- | --------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| [`Docx`](#docx)                        | `.docx`, `.dotx`, `.docm`                                  | Blocks, `flatMap`, tables, comments, footnotes, tracked changes                         | [why-effect.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/why-effect.ts) → [docx](https://github.com/jpowersdev/effect-office/blob/main/examples/why-effect.docx)      |
| [`Xlsx`](#xlsx)                        | `.xlsx`, `.xltx`, `.xlsm`                                  | Styles, shared formulas, charts, streaming, `Schema` rows, CSV/TSV                      | [fibers.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/fibers.ts) → [xlsx](https://github.com/jpowersdev/effect-office/blob/main/examples/fibers.xlsx)                  |
| [`Pptx`](#pptx)                        | `.pptx`, `.potx`, `.pptm`                                  | Layouts, slide `flatMap`, shapes, charts, transitions, animations, notes, slides as SVG | [effect-ui.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/effect-ui.ts) → [pptx](https://github.com/jpowersdev/effect-office/blob/main/examples/effect-ui.pptx)         |
| [`Pdf`](#pdf)                          | `.pdf` (1.4 & 1.5+ `/XRef`/`/ObjStm`)                      | `flow` layout, boxes, drawings, AcroForms, TTF/OTF, RC4/AES decryption                  | [cheatsheet.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/cheatsheet.ts) → [pdf](https://github.com/jpowersdev/effect-office/blob/main/examples/cheatsheet.pdf)        |
| [`Markdown`](#markdown)                | `.md`                                                      | Markdown AST (GFM subset), frontmatter + `Schema`, math, tables                         | [release-notes.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/release-notes.ts) → [md](https://github.com/jpowersdev/effect-office/blob/main/examples/release-notes.md) |
| [`Ical`](#ical)                        | `.ics`                                                     | `VEVENT`/`VTODO`/`VJOURNAL`/`VALARM`, `RRule`, streaming                                | [meetup.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/meetup.ts) → [ics](https://github.com/jpowersdev/effect-office/blob/main/examples/meetup.ics)                    |
| [`Vcard`](#vcard)                      | `.vcf`                                                     | RFC 6350 + 2.1/3.0 input, structured fields, streaming                                  | [contact.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/contact.ts) → [vcf](https://github.com/jpowersdev/effect-office/blob/main/examples/contact.vcf)                 |
| [`Eml` & `Mime`](#eml--mime)           | `.eml`, MIME entities                                      | RFC 5322/2045/2047/2231, inline `cid:`, threading, S/MIME detection                     | [invite.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/invite.ts) → [eml](https://github.com/jpowersdev/effect-office/blob/main/examples/invite.eml)                    |
| [`Mbox`](#mbox)                        | `.mbox` (`mboxo`, `mboxrd`, `mboxcl`, `mboxcl2`)           | Incremental `Stream` & `Channel` over `Eml`, byte-offset `index`                        | [archive.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/archive.ts) → [mbox](https://github.com/jpowersdev/effect-office/blob/main/examples/archive.mbox)               |
| [`Epub`](#epub)                        | `.epub` (EPUB 3 + EPUB 2 `toc.ncx`)                        | Hierarchical chapters, `flatMap`, covers, stylesheets, fonts                            | [handbook.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/handbook.ts) → [epub](https://github.com/jpowersdev/effect-office/blob/main/examples/handbook.epub)            |
| [`Odt` / `Ods` / `Odp`](#opendocument) | `.odt`, `.ods`, `.odp`                                     | ODT headers/footnotes, streaming ODS (`Schema`), ODP slides                             | [open-doc.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/open-doc.ts) → [odt](https://github.com/jpowersdev/effect-office/blob/main/examples/open-doc.odt)              |
| [`Document`](#document)                | Shared document model                                      | Portable blocks, inlines, callouts, checklists, outline/links                           | —                                                                                                                                                                                           |
| [`Convert`](#convert)                  | 6 read/write, 5 read-only (+ CSV helpers)                  | `convert`, `decodeDocument`/`encodeDocument`, `HtmlTheme`                               | [release-notes.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/release-notes.ts)                                                                                         |
| [`Detect`](#detect)                    | Supported formats (except CSV) + legacy Office, docs, etc. | Sniff format, MIME type, and extension from bytes or hints                              | —                                                                                                                                                                                           |

Also exported: `Bitmap` (pixels as PNG and JPEG files), `Font` (read, measure, shape, outline, subset and write TTF, OTF, WOFF and WOFF2 fonts, variable ones and color emoji too), `Opc` (low-level ZIP/OOXML package editing), `RichText` (shared styled runs), and `OfficeError` (typed errors with tagged reasons).

---

### `Docx`

Build documents from blocks, set headers and footers with page fields, write equations as TeX, replace placeholders across runs, and transform existing blocks with `flatMap`.

```ts import.meta.vitest name="Docx README example"
import { Docx } from "@jpowersdev/effect-office"
import { Effect } from "effect"

const doc = Docx.empty.pipe(
  Docx.append([
    Docx.title("Quarterly report"),
    Docx.paragraph([
      "Prepared for ",
      Docx.text("{{customer}}", { bold: true })
    ]),
    Docx.table(
      [
        ["Region", "Q4"],
        ["North", "134"]
      ],
      { header: true, headerFill: "0F172A", headerColor: "FFFFFF" }
    )
  ]),
  Docx.replaceText("{{customer}}", "Acme & Sons")
)

const bytes = await Effect.runPromise(Docx.encode(doc))
bytes.length > 0 // => true
```

### `Xlsx`

Edit cells, styles, and column widths by address; row and column edits shift shared formulas. Decode or append rows through an Effect `Schema` (decoding reports errors by cell, such as `Sales!B4`), interop with CSV/TSV, or stream large sheets with `streamRows`, `streamRecords`, and `encodeStream`.

```ts import.meta.vitest name="Xlsx README example"
import { Xlsx } from "@jpowersdev/effect-office"
import { Effect, Schema } from "effect"

const Sale = Schema.Struct({ Region: Schema.String, Q4: Schema.Finite })

const program = Effect.gen(function*() {
  const workbook = yield* Xlsx.empty.pipe(
    Xlsx.addSheet("Sales", []),
    Xlsx.appendRecords("Sales", Sale, [{ Region: "North", Q4: 134 }])
  )
  const styled = workbook.pipe(
    Xlsx.setCells("Sales", {
      B3: Xlsx.styled(Xlsx.formula("SUM(B2:B2)"), {
        bold: true,
        format: "#,##0"
      })
    }),
    Xlsx.setColumns("Sales", { A: 18, B: 12 })
  )
  return yield* Xlsx.encode(styled)
})

const bytes = await Effect.runPromise(program)
bytes.length > 0 // => true
```

### `Pptx`

Fill slide layouts, place styled text boxes, tables, and images, and keep, duplicate, or drop slides with `flatMap`. `fillPlaceholders` fills the slides a template already has, and `slideNumber` and `date` stay up to date in PowerPoint. `Pptx.svg` draws a slide as SVG, with nothing native to install.

```ts import.meta.vitest name="Pptx README example"
import { Pptx } from "@jpowersdev/effect-office"

const deck = Pptx.empty.pipe(
  Pptx.append([
    Pptx.slide("Title Slide", {
      title: "effect/ui",
      body: ["Pure components for {{team}}"]
    }),
    Pptx.slide("Title and Content", {
      title: "Highlights",
      body: ["Scoped commands", "Pluggable Host layer"]
    }),
    Pptx.slide("Title Only", { title: "Draft" })
  ]),
  Pptx.replaceText("{{team}}", "Effect 4.2"),
  Pptx.flatMap((slide) => slide.title === "Draft" ? [] : [slide])
)

Pptx.nodes(deck).length // => 2
```

### `Pdf`

Lay out paginated PDFs with rich text (spans in any font, size, color and decoration; justified and hyphenated paragraphs; text from right to left and vertical text), flexbox-style boxes (rows, columns, padding, borders, rounded corners, repeating headers and footers with page numbers, splitting across pages, multi-column flow), vector drawings (SVG paths, gradients, images, wrapped text boxes, transforms and clipping) and custom TTF, OTF, WOFF and WOFF2 fonts (subsetted, with ligatures, kerning, OpenType features, color emoji, and lists of fonts for text no single one has). For existing PDF 1.4/1.5+ files: extract text and images, fill or flatten AcroForms, decrypt RC4/AES-128/AES-256, stamp, reorder, and merge pages without touching their streams. Draw pages as PNG or JPEG images with `Pdf.render` and `Bitmap`, with nothing native to install.

```ts import.meta.vitest name="Pdf README example"
import { Pdf } from "@jpowersdev/effect-office"
import { Effect } from "effect"

const program = Effect.gen(function*() {
  const doc = Pdf.empty.pipe(
    Pdf.setMetadata({ title: "Quick Reference" }),
    Pdf.append([
      Pdf.page([
        Pdf.title("Effect 4.2"),
        Pdf.paragraph(
          "Immutable PDFs with PNG/JPEG images and standard fonts."
        ),
        Pdf.table(
          [
            ["Module", "Purpose"],
            ["Pdf", "Create, merge, and reorder pages"]
          ],
          { header: true }
        )
      ])
    ])
  )
  const bytes = yield* Pdf.encode(doc)
  const reopened = yield* Pdf.decode(bytes)
  return yield* Pdf.encode(Pdf.merge([reopened, reopened]))
})

const merged = await Effect.runPromise(program)
merged.length > 0 // => true
```

### `Markdown`

Parse and transform common CommonMark/GFM syntax—tables, task lists, math, footnotes, definition lists, and YAML/TOML frontmatter (`Schema`-decoded, serialized as YAML)—into an AST and back to canonical Markdown.

```ts import.meta.vitest name="Markdown README example"
import { Markdown } from "@jpowersdev/effect-office"

const doc = Markdown.decodeString(
  "# Release\n\n- Shipped **Pdf** and `Convert`.\n\n---\n"
).pipe(
  Markdown.flatMap((block) => block._tag === "Rule" ? [] : [block])
)

const out = Markdown.encodeString(doc)
out // => "# Release\n\n- Shipped **Pdf** and `Convert`.\n"
```

### `Ical`

Create, edit, expand (`RRule`), and stream RFC 5545 calendars using `DateTime.Utc`. Whole-calendar edits keep `VTIMEZONE`, `VALARM`, `VTODO`, `VJOURNAL`, and custom properties intact.

```ts import.meta.vitest name="Ical README example"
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

Ical.events(calendar).length // => 1
```

### `Vcard`

Read, edit, and stream RFC 6350 contact files with `flatMap`, with vCard 2.1/3.0 input support and `normalizeVersion` for 3.0/4.0 output.

```ts import.meta.vitest name="Vcard README example"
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

Vcard.contacts(contacts).length // => 1
```

### `Eml` & `Mime`

Build multipart `.eml` messages with plain text, HTML, and binary attachments. Use `Mime` directly for raw RFC 5322/2045/2047 entities.

```ts import.meta.vitest name="Eml README example"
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

Eml.subject(email) // => "Effect Meetup — San Francisco"
```

### `Mbox`

Stream `.mbox` archives incrementally into and out of `Eml.Email` values via `Stream` or `Channel` with reversible mboxrd `From` escaping.

```ts import.meta.vitest name="Mbox README example"
import { Eml, Mbox } from "@jpowersdev/effect-office"
import { Effect, Stream } from "effect"

const subjects = (chunks: Stream.Stream<Uint8Array>) =>
  chunks.pipe(
    Mbox.decodeStream,
    Stream.map((entry) => Eml.subject(entry.email))
  )

const email = Eml.make({
  from: "ada@example.com",
  to: "team@example.com",
  subject: "Hello",
  text: "Hi"
})
const raw = await Effect.runPromise(Mbox.encode([email]))
const out = await Effect.runPromise(
  Stream.runCollect(subjects(Stream.make(raw)))
)
out // => ["Hello"]
```

### `Epub`

Read, edit, and write EPUB 3 e-books with ordered XHTML chapters, navigation TOC (plus EPUB 2 `toc.ncx`), and bundled assets.

```ts import.meta.vitest name="Epub README example"
import { Convert, Epub, Markdown } from "@jpowersdev/effect-office"
import { Effect } from "effect"

const md = Markdown.decodeString(
  "# Chapter 1\n\nHello.\n\n## Chapter 2\n\nWorld.\n"
)
const bytes = await Effect.runPromise(
  Convert.markdownToEpub(md, { author: "Effect Team" }).pipe(Epub.encode)
)
bytes.length > 0 // => true
```

### `OpenDocument`

Create, read, and edit OpenDocument `.odt` (headers, footers, footnotes, equations), `.ods` (`Schema` records, named ranges, CSV interop, streaming read/write), and `.odp` (shapes, speaker notes) while preserving untouched package parts.

```ts import.meta.vitest name="OpenDocument README example"
import { Odp, Ods, Odt } from "@jpowersdev/effect-office"

const doc = Odt.empty.pipe(
  Odt.append([
    Odt.heading(1, "Notes"),
    Odt.paragraph("Ready.")
  ])
)
const sheet = Ods.empty.pipe(
  Ods.addSheet("Data", [
    ["Name", "Count"],
    ["Fibers", 42]
  ])
)
const deck = Odp.empty.pipe(
  Odp.append([
    Odp.slide({
      title: "Overview",
      body: ["OpenDocument 1.2"]
    })
  ])
)

Odt.nodes(doc).length // => 2
Ods.sheetNames(sheet) // => ["Data"]
Odp.nodes(deck).length // => 1
```

### `Document`

The shared document model behind `Convert`: build, inspect, and transform portable blocks, inlines, callouts, checklists, tables, and metadata directly.

```ts import.meta.vitest name="Document README example"
import { Convert, Document } from "@jpowersdev/effect-office"

const doc = Document.empty.pipe(
  Document.setMetadata({ title: "Release Notes" }),
  Document.append([
    Document.heading(1, "Release Notes"),
    Document.paragraph(["Built on ", Document.strong("Document"), "."]),
    Document.bulletList([
      "Shared by every converter",
      "Typed metadata and outline extraction"
    ])
  ])
)

Document.headings(doc) // => [{ level: 1, text: "Release Notes" }]
Convert.documentToHtml(doc).includes("<strong>Document</strong>") // => true
```

### `Convert`

Convert through `Document`: `convert` and `decodeDocument`/`encodeDocument` read and write `markdown`, `html`, `docx`, `epub`, `odt`, and `pdf`, and read `pptx`, `odp`, `xlsx`, `ods`, and `eml` (plus CSV/TSV via `csvToDocument`, `csvToMarkdown`, and `csvToHtml`). Pass `format`, `filename`, or `mimeType` for plain Markdown or HTML fragments. Conversions are lossy—they keep document structure where the target supports it, not layout or CSS; PDF input extracts text and metadata only, and ODT input plus PDF/ODT output drop inline formatting.

```ts import.meta.vitest name="Convert README example"
import { Convert, Docx, Markdown } from "@jpowersdev/effect-office"
import { Effect } from "effect"

const program = Effect.gen(function*() {
  const docxBytes = yield* Markdown.decodeString(
    "# Release\n\n- Shipped **Convert**.\n"
  ).pipe(
    Convert.markdownToDocx,
    Docx.encode
  )
  const pdfBytes = yield* Convert.convert(docxBytes, "pdf")
  const html = yield* Convert.decodeDocument(docxBytes).pipe(
    Effect.map(Convert.documentToHtml({ styled: true }))
  )
  return { pdfBytes, html }
})

const out = await Effect.runPromise(program)
out.pdfBytes.length > 0 // => true
out.html.includes("<strong>Convert</strong>") // => true
```

### `Detect`

Sniff formats, MIME types, and extensions from raw bytes (magic bytes, ZIP/OLE2 manifests, and text headers) across supported document, archive, calendar, contact, and email formats (excluding CSV), plus legacy Office (`.doc`/`.xls`/`.ppt`/`.msg`/`.rtf`), encrypted OOXML, `.odg`, markup, feeds, and captions. Pass optional `filename` or `mimeType` hints for ambiguous plain-text formats, or call `fromExtension`, `fromMimeType`, and `info` directly.

```ts import.meta.vitest name="Detect README example"
import { Detect, Pdf } from "@jpowersdev/effect-office"
import { Effect, Option } from "effect"

const bytes = await Effect.runPromise(Pdf.encode(Pdf.empty))
const detected = await Effect.runPromise(Detect.detect(bytes))
const md = Detect.fromExtension("notes.md")

Option.map(detected, (d) => d.format) // => Option.some("pdf")
Option.map(md, (d) => d.mimeType) // => Option.some("text/markdown")
```

---

## Design

- **Immutable values.** Structural edits are pure, pipeable functions; byte I/O, streaming, and `Schema` decoding/encoding are effects.
- **Untouched content is preserved.** Unmodified OOXML and OpenDocument package parts stay byte-identical; untouched PDF streams and unknown iCalendar, vCard, and MIME fields survive edits.
- **Consistent structural editing.** In block, page, slide, chapter, and entry formats, `flatMap` (or `Document.flatMapBlocks`) keeps, drops, duplicates, or replaces content; `Xlsx` cells are edited by address, and `Ods` is edited by sheet and by appending records.
- **Typed errors for files and effects.** Invalid inputs fail with typed `OfficeError` (or `SchemaError` / `CsvError`). Pure functions throw `OfficeError` for caller mistakes such as unknown sheets or styles; effectful ones fail with it.

## Limitations

- **Word:** no charts, SmartArt, or arbitrary drawing-canvas layout editing.
- **Spreadsheets (`Xlsx` / `Ods`):** no formula evaluation, pivot tables, or charts; DOM `decode`/`encode` holds workbooks in memory. Streaming (`streamRows`, `streamRecords`, `encodeStream`) avoids building the worksheet DOM (`Xlsx` streaming reads still take a complete `Uint8Array` and buffer workbook metadata/shared strings; `Ods` also accepts a byte `Stream`).
- **OOXML:** files saved as "Strict Open XML" are read, and written back in the transitional form that Office saves by default; XML comments are dropped from edited parts.
- **PDF:** no XFA forms, public-key encryption, or encryption on write. Decryption supports Standard Security Handler RC4 and AES-128 (user password) and AES-256 R5/R6 (user or owner password).
- **Markdown:** nested lists are flattened; setext headings, indented code blocks, hard breaks, and ordered-list start numbers are not preserved.
- **Images:** embedded images in `Docx`, `Xlsx`, `Pptx`, `Pdf`, `Odt`, and `Odp` are PNG/JPEG only (`Epub` accepts any asset media type, auto-detecting PNG/JPEG for covers).
- **Detect-only formats:** legacy `.doc`, `.xls`, `.ppt`, `.msg`, `.rtf`, encrypted OOXML, `.odg`, and markup/feed/caption formats outside the modules above are detected only, not decoded.
