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

Zero runtime dependencies beyond `effect` (`>= 4.2.0`). Runnable scripts and their generated output files live side by side in [examples/](https://github.com/jpowersdev/effect-office/tree/main/examples). Run `pnpm example` to regenerate them all.

## Install

```sh
pnpm add @jpowersdev/effect-office effect
```

## Modules

| Module                                 | Formats                                                         | Highlights                                                                            | Example                                                                                                                                                                                     |
| -------------------------------------- | --------------------------------------------------------------- | ------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| [`Docx`](#docx)                        | `.docx`, `.dotx`, `.docm`                                       | Immutable blocks, `flatMap`, page setup, tables, comments, footnotes, tracked changes | [why-effect.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/why-effect.ts) → [docx](https://github.com/jpowersdev/effect-office/blob/main/examples/why-effect.docx)      |
| [`Xlsx`](#xlsx)                        | `.xlsx`, `.xltx`, `.xlsm`                                       | Styles, formulas, merges, validations, conditional formatting, `Schema` rows, CSV/TSV | [fibers.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/fibers.ts) → [xlsx](https://github.com/jpowersdev/effect-office/blob/main/examples/fibers.xlsx)                  |
| [`Pptx`](#pptx)                        | `.pptx`, `.potx`, `.pptm`                                       | Layouts, slide `flatMap`, shapes, transitions, speaker notes, tables, images          | [effect-ui.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/effect-ui.ts) → [pptx](https://github.com/jpowersdev/effect-office/blob/main/examples/effect-ui.pptx)         |
| [`Pdf`](#pdf)                          | `.pdf` (1.4 & 1.5+ `/XRef`/`/ObjStm`)                           | `flow` pagination, vector drawings, AcroForms, stamps, outlines, TTF/OTF, decryption  | [cheatsheet.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/cheatsheet.ts) → [pdf](https://github.com/jpowersdev/effect-office/blob/main/examples/cheatsheet.pdf)        |
| [`Markdown`](#markdown)                | `.md`                                                           | CommonMark/GFM AST, YAML/TOML frontmatter + `Schema`, math, footnotes, def lists      | [release-notes.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/release-notes.ts) → [md](https://github.com/jpowersdev/effect-office/blob/main/examples/release-notes.md) |
| [`Convert`](#convert)                  | Markdown ↔ HTML ↔ Word ↔ EPUB ↔ ODT, Pptx/Xlsx/Ods/Odp/CSV → …  | Cross-format semantic conversions, template append, customizable `HtmlTheme`          | [release-notes.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/release-notes.ts)                                                                                         |
| [`Ical`](#ical)                        | `.ics`                                                          | RFC 5545 `VEVENT`/`VTODO`/`VJOURNAL`/`VALARM`, `RRule` expansion, `VTIMEZONE` intact  | [meetup.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/meetup.ts) → [ics](https://github.com/jpowersdev/effect-office/blob/main/examples/meetup.ics)                    |
| [`Vcard`](#vcard)                      | `.vcf`                                                          | RFC 6350 + vCard 2.1/3.0, structured `N`/`ADR`/`ORG`/`PHOTO`/`GEO`, version normalize | [contact.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/contact.ts) → [vcf](https://github.com/jpowersdev/effect-office/blob/main/examples/contact.vcf)                 |
| [`Eml` & `Mime`](#eml--mime)           | `.eml`, MIME entities                                           | RFC 5322/2045/2047/2231, IANA charsets, inline `cid:`, threading, S/MIME inspection   | [invite.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/invite.ts) → [eml](https://github.com/jpowersdev/effect-office/blob/main/examples/invite.eml)                    |
| [`Mbox`](#mbox)                        | `.mbox` (`mboxo`, `mboxrd`, `mboxcl`, `mboxcl2`)                | Incremental `Stream` & `Channel` over `Eml`, byte-offset `index`                      | [archive.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/archive.ts) → [mbox](https://github.com/jpowersdev/effect-office/blob/main/examples/archive.mbox)               |
| [`Epub`](#epub)                        | `.epub` (EPUB 3 + EPUB 2 `toc.ncx`)                             | Hierarchical chapters, `flatMap`, covers, stylesheets, embedded fonts, Dublin Core    | [handbook.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/handbook.ts) → [epub](https://github.com/jpowersdev/effect-office/blob/main/examples/handbook.epub)            |
| [`Odt` / `Ods` / `Odp`](#opendocument) | `.odt`, `.ods`, `.odp`                                          | OpenDocument text, spreadsheets (`Schema`, OpenFormula, CSV), presentations & notes   | [open-doc.ts](https://github.com/jpowersdev/effect-office/blob/main/examples/open-doc.ts) → [odt](https://github.com/jpowersdev/effect-office/blob/main/examples/open-doc.odt)              |
| [`Detect`](#detect)                    | All supported formats + `.rtf`, `.doc`/`.xls`/`.ppt`, encrypted | Sniff format, MIME type, and extension from raw `Uint8Array` bytes                    | —                                                                                                                                                                                           |

---

### `Docx`

Build documents from blocks, set headers and footers with page fields, replace placeholders across runs, and transform existing blocks with `flatMap`.

```ts import.meta.vitest name="Docx README example"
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

const bytes = await Effect.runPromise(Docx.encode(doc))
bytes.length > 0 // => true
```

### `Xlsx`

Edit cells and column widths by address, export/import CSV & TSV, or decode and append rows through an Effect `Schema` (reporting errors by cell, such as `Sales!B4`).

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
    Xlsx.setCells("Sales", { B3: Xlsx.styled(Xlsx.formula("SUM(B2:B2)"), { bold: true, format: "#,##0" }) }),
    Xlsx.setColumns("Sales", { A: 18, B: 12 })
  )
  return yield* Xlsx.encode(styled)
})

const bytes = await Effect.runPromise(program)
bytes.length > 0 // => true
```

### `Pptx`

Fill slide layouts, place styled text boxes, tables, and images, and keep, duplicate, or drop slides with `flatMap`.

```ts import.meta.vitest name="Pptx README example"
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

Pptx.nodes(deck).length // => 2
```

### `Pdf`

Generate auto-paginated PDFs from layout blocks (including custom TTF/OTF font subsetting), extract text, or decode existing PDF 1.4/1.5+ files to reorder, filter, and merge pages without touching their streams.

```ts import.meta.vitest name="Pdf README example"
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

const merged = await Effect.runPromise(program)
merged.length > 0 // => true
```

### `Markdown`

Parse and transform CommonMark/GFM ASTs (including YAML `---` and TOML `+++` frontmatter with `Schema` decoding, strikethrough, task lists, and tables) and serialize back to canonical Markdown.

```ts import.meta.vitest name="Markdown README example"
import { Markdown } from "@jpowersdev/effect-office"

const doc = Markdown.decodeString("# Release\n\n- Shipped **Pdf** and `Convert`.\n\n---\n").pipe(
  Markdown.flatMap((block) => block._tag === "Rule" ? [] : [block])
)

Markdown.encodeString(doc) // => "# Release\n\n- Shipped **Pdf** and `Convert`.\n"
```

### `Convert`

Convert semantically across Markdown, HTML, Word (`.docx`), EPUB, OpenDocument (`.odt`, `.ods`, `.odp`), PowerPoint (`.pptx`), Excel (`.xlsx`), CSV, and PDF. Cross-format conversions preserve semantic structure rather than format-specific layout or CSS.

```ts import.meta.vitest name="Convert README example"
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

const out = await Effect.runPromise(program)
out.pdfBytes.length > 0 && out.docxBytes.length > 0 // => true
```

### `Ical`

Create and edit RFC 5545 calendars using `DateTime.Utc`, while keeping `VTIMEZONE`, `VALARM`, and custom properties intact.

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

Read, edit, and serialize RFC 6350 (and vCard 2.1/3.0) contact files with `flatMap`.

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

Build multipart `.eml` messages with plain text, HTML, and binary attachments—or use `Mime` directly for raw RFC 5322/2045/2047 entities.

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

const email = Eml.make({ from: "ada@example.com", to: "team@example.com", subject: "Hello", text: "Hi" })
const raw = await Effect.runPromise(Mbox.encode([email]))
await Effect.runPromise(Stream.runCollect(subjects(Stream.make(raw)))) // => ["Hello"]
```

### `Epub`

Read, edit, and write EPUB 3 e-books with ordered XHTML chapters, navigation TOC, and bundled assets.

```ts import.meta.vitest name="Epub README example"
import { Convert, Epub, Markdown } from "@jpowersdev/effect-office"
import { Effect } from "effect"

const md = Markdown.decodeString("# Chapter 1\n\nHello.\n\n## Chapter 2\n\nWorld.\n")
const bytes = await Effect.runPromise(Convert.markdownToEpub(md, { author: "Effect Team" }).pipe(Epub.encode))
bytes.length > 0 // => true
```

### `OpenDocument`

Create, read, and edit LibreOffice / OpenDocument `.odt`, `.ods` (including `Schema` records and CSV interop), and `.odp` files while preserving untouched package parts.

```ts import.meta.vitest name="OpenDocument README example"
import { Ods, Odt } from "@jpowersdev/effect-office"

const doc = Odt.empty.pipe(Odt.append([Odt.heading(1, "Notes"), Odt.paragraph("Ready.")]))
const sheet = Ods.empty.pipe(Ods.addSheet("Data", [["Name", "Count"], ["Fibers", 42]]))

Odt.nodes(doc).length // => 2
Ods.sheetNames(sheet) // => ["Data"]
```

### `Detect`

Identify which format raw bytes represent before decoding (inspecting magic bytes, ZIP manifests, and text headers).

```ts import.meta.vitest name="Detect README example"
import { Detect, Pdf } from "@jpowersdev/effect-office"
import { Effect, Option } from "effect"

const bytes = await Effect.runPromise(Pdf.encode(Pdf.empty))
const detected = await Effect.runPromise(Detect.detect(bytes))
Option.map(detected, (d) => d.format) // => Option.some("pdf")
```

---

## Design

- **Immutable values.** Edits are pure, pipeable functions; only decoding and encoding bytes are effects.
- **Untouched parts stay verbatim.** Unmodified OOXML parts, PDF objects/streams, iCalendar/vCard properties, and MIME headers are written back unchanged.
- **Consistent structural editing.** Existing content decodes into `Node` values and `flatMap` decides what to keep, drop, duplicate, or replace.
- **Typed errors for files, throws for code bugs.** Invalid inputs fail with typed `OfficeError` or `SchemaError`. Invalid sheet names or unknown style names throw.

## Limitations

- **Word:** no charts, SmartArt, or arbitrary drawing-canvas layout editing.
- **Excel:** no formula evaluation, pivot tables, charts, or shared-formula rewrites; sheets are held in memory.
- **OOXML:** only transitional namespaces with standard Office prefixes; XML comments are dropped from edited parts.
- **PDF:** no complex script shaping (RTL/Indic ligatures), AES-256 (PDF 2.0 / R5–R6) decryption, or XFA forms.
