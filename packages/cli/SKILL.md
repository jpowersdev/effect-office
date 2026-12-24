---
name: effect-office
description: Inspect, read, convert, diff, check, replace, patch, and script Word, Excel, PowerPoint, PDF, Markdown, EPUB, OpenDocument, iCalendar, vCard, and email files using the `office` CLI.
---

# Using `office` (`@jpowersdev/effect-office-cli`)

Prefer declarative `office` verbs for reading, inspecting, converting, diffing, checking, replacing, and batch patching. Use `office run <script.ts>` when programmatic authoring or custom logic is needed.

## Quick reference

| Goal                                                            | Command                                                                                                        |
| --------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------- |
| Sniff format / MIME / extension                                 | `office detect <file> [--json]`                                                                                |
| Inspect metadata, sheets, layouts, placeholder slots, PDF forms | `office inspect <file> [--password <pw>] [--json]`                                                             |
| Extract Markdown, HTML, plain text, JSON, or CSV                | `office read <file> [--format md\|html\|text\|json\|csv] [--sheet <name>] [--limit <n>] [--password <pw>]`     |
| Convert across formats                                          | `office convert <input> <output> [--to markdown\|html\|docx\|odt\|epub\|pdf] [--password <pw>]`                |
| Draw PDF pages as PNG or JPEG images                            | `office render <file.pdf> <output.png> [--pages 1,3-5] [--dpi <n>] [--width <px>] [--height <px>]`             |
| Validate file integrity                                         | `office check <file> [--password <pw>] [--json]`                                                               |
| Semantic diff of two files                                      | `office diff <left> <right> [--sheet <name>] [--exit-code] [--json]`                                           |
| Replace text across runs                                        | `office replace <file> <search> <replacement> -o <out>` (or `--in-place`)                                      |
| Apply Schema-validated batch edits                              | `office patch <file> --spec <patch.json\|-> -o <out>` (or `--in-place`, `[--password <pw>] [--allow-decrypt]`) |
| Manage `.potx`/`.dotx`/`.xltx` templates                        | `office template <add\|list\|inspect\|remove\|new>`                                                            |
| Run a zero-setup TypeScript script                              | `office run <script.ts> [args...]`                                                                             |

## Inspect before editing

Always inspect PowerPoint templates or workbooks first so you target real layout names, placeholder slot names/indices, or sheet names:

```sh
office inspect deck.potx --json
office inspect budget.xlsx --json
```

For PowerPoint, `details.layouts[].slots` lists every slot's `name` and `type`, plus optional `idx` and `box` (in inches, when resolvable from the layout or slide master), `details.slides[].placeholders` lists the same for each slide with the `content` it holds (`"empty"`, `"text"`, `"image"`, `"table"`, `"chart"` or `"other"`) and its `text`, and `details.slides[].animations` reports each slide's main-sequence animation step count.

## Declarative batch edits (`office patch`)

Pass a JSON document `{ "ops": [...] }` via `--spec <file.json>` or stdin (`--spec -`). No `eval` is used—every operation is strictly validated with `effect/Schema` (unknown fields are rejected).

### PowerPoint (`.pptx` / `.potx` / `.pptm`)

```json
{
  "ops": [
    { "op": "setMetadata", "title": "Q4 Review", "author": "Team" },
    { "op": "replaceText", "search": "{{quarter}}", "replacement": "Q4 2026" },
    {
      "op": "fillPlaceholders",
      "slideIndex": 1,
      "title": "Q4 Review",
      "placeholders": { "sldNum": { "kind": "slideNumber" } }
    },
    {
      "op": "addSlide",
      "layout": "Two Content",
      "title": "Highlights",
      "placeholders": {
        "Left Content": ["Zero runtime deps", "Immutable edits"],
        "Right Content": {
          "kind": "table",
          "header": true,
          "rows": [["Metric", "Q4"], ["Latency", "12ms"]]
        }
      },
      "animations": [
        { "target": "Left Content", "byParagraph": true },
        { "target": "Right Content", "effect": "fade" }
      ],
      "notes": "Keep under 2 minutes."
    },
    { "op": "asPresentation" }
  ]
}
```

Supported ops: `setMetadata`, `replaceText`, `addSlide` (`placeholders` accepts `string`, `string[]`, `{ kind: "image", path, alt?, fit? }`, or `{ kind: "table", rows, header?, columnWidths?, headerFill?, headerColor?, stripeFill? }`, `{ kind: "slideNumber" }`, or `{ kind: "date", format? }`; optional `reveal`: `"by-paragraph" | "fade-by-paragraph" | "fly-in-by-paragraph"` or `animations`: `[{ target, effect?: "appear" | "fade" | "flyIn" | "wipe", trigger?: "click" | "withPrevious" | "afterPrevious", durationMs?, delayMs?, byParagraph?, fromParagraph? }]` where `target` is a placeholder shape name, numeric `idx`, unique `type`, or `"title"` / `"body"` shorthand and `fromParagraph` is 0-based), `fillPlaceholders` (1-based `slideIndex`, with `title`, `body` and `placeholders` as for `addSlide`; replaces what those placeholders of an existing slide hold and keeps the look of its text), `setNotes` (1-based `slideIndex`), `dropSlidesByTitle`, `asPresentation`.

### Word (`.docx` / `.dotx` / `.docm`)

Supported ops: `setMetadata`, `replaceText`, `setTableCell` (0-based `tableIndex`, `row`, `col`, plus `text`), `appendMarkdown`, `appendHtml`, `acceptTrackedChanges`, `asDocument`.

### Excel (`.xlsx` / `.xltx` / `.xlsm`)

Supported ops: `setMetadata`, `addSheet`, `renameSheet`, `removeSheet`, `setCells` (values or `{ "formula": "SUM(B2:B5)" }`), `appendRows`, `insertRows` (1-based `at`), `deleteRows` (1-based `at`), `setColumns`, `mergeCells`, `freezePanes`, `asWorkbook`.

### PDF (`.pdf`)

Supported ops: `setMetadata` (`title`, `author`, `subject`, `keywords`), `fillForm` (`values`, `flatten?`), `rotate` (`degrees`, 1-based `pages?`), `stamp` (`text`, 1-based `pages?`, `opacity?`, `size?`, `color?`, `rotate?`, `x?`, `y?`), `keepPages` (1-based `pages`), `dropPages` (1-based `pages`). Patching encrypted PDFs writes decrypted output, so pass `--allow-decrypt` with a separate `-o <out>` path (never `--in-place`).

### OpenDocument & Email

- `.odt`: `setMetadata`, `replaceText`
- `.ods`: `setMetadata`, `addSheet`, `renameSheet`, `removeSheet`
- `.odp`: `setMetadata`, `replaceText`, `addSlide`
- `.epub`: `setMetadata`
- `.eml`: `replaceText`, `setHeader`

## Template workflow (`.potx` / `.dotx` / `.xltx`)

```sh
office template add quarterly ./templates/quarterly.potx --description "Quarterly deck"
office template inspect quarterly --json
office template new quarterly ./q4-review.pptx --patch ./q4-patch.json
```

`office template new` automatically converts template content types (`.potx` → `.pptx`, `.dotx` → `.docx`, `.xltx` → `.xlsx`). Set `OFFICE_TEMPLATES_DIR` or pass `--dir` for project-local registries.

## Programmatic scripts (`office run`)

For complex authoring (custom PDF `flow` layouts, streaming huge spreadsheets, `Schema` validation), write a regular `.ts` file and run it with `office run`:

```ts
import { Docx } from "@jpowersdev/effect-office"
import { Effect } from "effect"
import * as fs from "node:fs"

const doc = Docx.empty.pipe(
  Docx.append([
    Docx.title("Report"),
    Docx.paragraph("Generated via office run.")
  ])
)
const bytes = await Effect.runPromise(Docx.encode(doc))
fs.writeFileSync("report.docx", bytes)
```

```sh
office run ./make-report.ts --out report.docx
```

Flags and positional arguments after `<script.ts>` are forwarded verbatim to the script, and its exit code is preserved. `@jpowersdev/effect-office`, `effect`, and `@effect/platform-node` are pre-resolved automatically on Node.js >= 24 (for both ESM `import` and CommonJS `require`).
