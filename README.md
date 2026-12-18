# effect-office

Create, read, edit, and convert Word (`.docx`), Excel (`.xlsx`), PowerPoint (`.pptx`), PDF (`.pdf`), Markdown (`.md`), iCalendar (`.ics`), vCard (`.vcf`), and email (`.eml` / MIME) files with Effect.

```ts
import { Docx, Markdown, Pdf, Pptx, Xlsx } from "@jpowersdev/effect-office"

const report = Docx.empty.pipe(
  Docx.append([
    Docx.title("Quarterly report"),
    Docx.paragraph(["Prepared for ", Docx.text("{{customer}}", { bold: true })]),
    Docx.table([["Region", "Q4"], ["North", "134"]], { header: true })
  ]),
  Docx.replaceText("{{customer}}", "Acme & Sons")
)

const deck = Pptx.empty.pipe(
  Pptx.append([Pptx.slide("Title and Content", { title: "Highlights", body: ["Revenue grew 12%"] })]),
  Pptx.flatMap((slide) => slide.title === "Draft" ? [] : [slide])
)

const workbook = Xlsx.empty.pipe(
  Xlsx.addSheet("Sales", [["Region", "Q4"], ["North", 120]]),
  Xlsx.setCells("Sales", { B2: 134, B3: Xlsx.formula("SUM(B2:B2)") })
)

const pdf = Markdown.decodeString("# Notes\n\nShipped.").pipe(Markdown.toPdf)
```

## Modules

| Module     | Formats                              | Highlights                                                            |
| ---------- | ------------------------------------ | --------------------------------------------------------------------- |
| `Docx`     | `.docx`, `.dotx`, `.docm`            | Immutable blocks, `flatMap`, styles, tables, links, bookmarks, images |
| `Xlsx`     | `.xlsx`, `.xltx`, `.xlsm`            | Cell/column styling, formulas, `Schema` rows, CSV/TSV interop         |
| `Pptx`     | `.pptx`, `.potx`, `.pptm`            | Layouts, slide `flatMap`, shapes, backgrounds, deduplicated images    |
| `Pdf`      | `.pdf` (1.4 & 1.5+ `/XRef`/`ObjStm`) | Page `flatMap`, `merge`, layout blocks, PNG (`/SMask`) & JPEG images  |
| `Markdown` | `.md`                                | CommonMark/GFM AST, parser, serializer, `toDocx`, `toPdf`             |
| `Ical`     | `.ics`                               | RFC 5545 folding, `DateTime.Utc`, `flatMap`, preserves `VTIMEZONE`    |
| `Vcard`    | `.vcf`                               | RFC 6350 multi-card files, `flatMap`, preserves unknown properties    |
| `Mime`     | MIME entities                        | RFC 5322/2045/2047 headers, `base64`/`quoted-printable`, multiparts   |
| `Eml`      | `.eml`                               | Multipart emails, attachments, `replaceText`, header preservation     |

## Design

- **Immutable values.** Edits are pure, pipeable functions; only decoding and encoding bytes are effects.
- **Untouched parts stay verbatim.** Unmodified OOXML parts, PDF objects/streams, iCalendar/vCard properties, and MIME headers are written back unchanged.
- **Consistent structural editing.** Existing content decodes into `Node` values and `flatMap` decides what to keep, drop, duplicate, or replace.
- **Typed errors for files, throws for code bugs.** Invalid inputs fail with typed `OfficeError` or `SchemaError` (naming the failing cell, e.g. `Sales!B4`). Invalid sheet names or unknown style names throw.

## Limitations

- Word: no nested lists, page setup, or cell-level table edits.
- Excel: no images, row insertion, shared-formula overwrites, or formula evaluation; sheets are held in memory.
- PowerPoint: no tables.
- OOXML: only transitional namespaces with standard Office prefixes; XML comments are dropped from edited parts.
- PDF: standard built-in fonts only (WinAnsi, no custom TTF/OTF embedding), single-page layout blocks (no auto-pagination), no encryption or AcroForms.

## Examples

Each script in `examples/` writes its output next to it. `pnpm example` regenerates them all.

| Script                                        | Output                                        |
| --------------------------------------------- | --------------------------------------------- |
| [why-effect.ts](examples/why-effect.ts)       | [why-effect.docx](examples/why-effect.docx)   |
| [fibers.ts](examples/fibers.ts)               | [fibers.xlsx](examples/fibers.xlsx)           |
| [effect-ui.ts](examples/effect-ui.ts)         | [effect-ui.pptx](examples/effect-ui.pptx)     |
| [meetup.ts](examples/meetup.ts)               | [meetup.ics](examples/meetup.ics)             |
| [contact.ts](examples/contact.ts)             | [contact.vcf](examples/contact.vcf)           |
| [invite.ts](examples/invite.ts)               | [invite.eml](examples/invite.eml)             |
| [cheatsheet.ts](examples/cheatsheet.ts)       | [cheatsheet.pdf](examples/cheatsheet.pdf)     |
| [release-notes.ts](examples/release-notes.ts) | [release-notes.md](examples/release-notes.md) |
