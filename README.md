# effect-office

Create and edit Word, Excel, PowerPoint, PDF, Markdown, iCalendar (`.ics`), vCard (`.vcf`) and email (`.eml` / MIME) files with Effect. An early sketch: the API will change, and nothing is published.

```ts
import { Docx, Pptx, Xlsx } from "@jpowersdev/effect-office"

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
```

`decode` reads a file from bytes and `encode` writes one. `Xlsx.records` and `Xlsx.appendRecords` read and write rows
through a `Schema`, and name the cell that fails, such as `Sales!B4`.

## Design

- **Files are immutable values.** Edits are pure functions, and only reading and writing bytes are effects.
- **What you do not edit is not rewritten.** A part whose XML tree is still the decoded one is written as its original
  bytes, so charts, macros and markup this library does not know survive.
- **New content is described, existing content is kept.** Blocks and slides are plain data. Content already in a file
  comes back as a `Node`, and `flatMap` decides what takes its place.
- **A file's own look wins.** Headings, lists and slides use the styles and layouts of the file. Defaults are added only
  when it has none.
- **Mistakes in code throw, problems in files fail.** An unknown sheet name in `setCells` or style name in a
  paragraph throws. A bad cell in
  `records` is a `SchemaError`.

## Known gaps

- No nested lists, page setup, cell-level edits in Word tables, Excel images, or PowerPoint tables.
- Files whose XML uses other prefixes than Office's, or the ISO strict namespaces, fail with `Unsupported`.
- XML comments are lost from a part that is edited.
- A cell that shares its formula with others cannot be overwritten, and rows cannot be inserted between others.
- Formulas have no value until a spreadsheet program opens the file.
- Files are held in memory, which is slow for sheets with hundreds of thousands of rows.

## Examples

Each script in `examples/` has the file it writes next to it. `pnpm example` runs them all.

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
