import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Zip from "effect/encoding/Zip"
import * as Schema from "effect/Schema"
import * as Stream from "effect/Stream"
import * as Convert from "../src/Convert.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Odp from "../src/Odp.ts"
import * as Ods from "../src/Ods.ts"
import * as Odt from "../src/Odt.ts"

it.effect("creates, edits, round-trips Odt and converts to/from Markdown and HTML", () =>
  Effect.gen(function*() {
    const doc = Odt.empty.pipe(
      Odt.append([
        Odt.heading(1, "Effect ODF — {{team}}"),
        Odt.paragraph("Immutable OpenDocument text."),
        Odt.paragraph("DROP"),
        Odt.bullets(["Odt", "Ods", "Odp"]),
        Odt.table([["Format", "Ext"], ["Writer", ".odt"], ["Calc", ".ods"]])
      ]),
      Odt.flatMap((node) => node.text === "DROP" ? [] : [node]),
      Odt.replaceText("{{team}}", "Core")
    )

    const bytes = yield* Odt.encode(doc)
    // Verify ODF spec: leading uncompressed `mimetype`
    const headers = yield* Stream.make(bytes).pipe(
      Stream.pipeThroughChannel(Zip.decode()),
      Stream.mapEffect((entry) => Stream.runDrain(entry.body).pipe(Effect.as(entry.header))),
      Stream.runCollect
    )
    assert.strictEqual(headers[0]?.path, "mimetype")
    assert.strictEqual(headers[0]?.method, "Store")

    const reopened = yield* Odt.decode(bytes)
    assert.deepStrictEqual(
      reopened.pipe(Odt.nodes, Arr.map((n) => n.kind)),
      ["Heading", "Paragraph", "List", "Table"]
    )
    assert.strictEqual(Odt.nodes(reopened)[0]?.text, "Effect ODF — Core")

    const md = reopened.pipe(Convert.odtToMarkdown, Markdown.encodeString)
    assert.include(md, "# Effect ODF — Core")
    assert.include(md, "- Odt\n- Ods\n- Odp")
    assert.include(md, "| Format")
    assert.include(Convert.odtToHtml(reopened), "<table>")

    const fromMd = Markdown.decodeString("# From MD\n\nParagraph.\n").pipe(Convert.markdownToOdt)
    assert.strictEqual(Odt.nodes(fromMd)[0]?.text, "From MD")
  }))

it.effect("creates, edits, and round-trips Ods spreadsheets with typed values", () =>
  Effect.gen(function*() {
    const wb = Ods.empty.pipe(
      Ods.addSheet("Metrics", [
        ["Name", "Count", "Active"],
        ["Fibers", 42, true],
        ["Streams", 12, false]
      ]),
      Ods.addSheet("Scratch", [["tmp"]]),
      Ods.removeSheet("Scratch")
    )
    const bytes = yield* Ods.encode(wb)
    const reopened = yield* Ods.decode(bytes)
    assert.deepStrictEqual(Ods.sheetNames(reopened), ["Metrics"])
    assert.deepStrictEqual(Ods.rows(reopened, "Metrics"), [
      ["Name", "Count", "Active"],
      ["Fibers", 42, true],
      ["Streams", 12, false]
    ])

    const csv = yield* reopened.pipe(Ods.toCsv("Metrics", { bom: true, newline: "\n" }))
    assert.strictEqual(csv, "\uFEFFName,Count,Active\nFibers,42,TRUE\nStreams,12,FALSE\n")
    const fromCsv = yield* Ods.empty.pipe(Ods.addSheetFromCsv("Imported", csv))
    assert.deepStrictEqual(Ods.rows(fromCsv, "Imported"), [
      ["Name", "Count", "Active"],
      ["Fibers", 42, "TRUE"],
      ["Streams", 12, "FALSE"]
    ])
    const mdTable = reopened.pipe(Convert.odsSheetToMarkdown("Metrics"), Markdown.encodeString)
    assert.include(mdTable, "| Name")
    assert.include(mdTable, "----:")
    assert.include(reopened.pipe(Convert.odsSheetToHtml("Metrics")), "<table")

    const Metric = Schema.Struct({ Name: Schema.String, Count: Schema.Finite, Active: Schema.Boolean })
    const decoded = yield* reopened.pipe(Ods.records("Metrics", Metric))
    assert.deepStrictEqual(decoded, [
      { Name: "Fibers", Count: 42, Active: true },
      { Name: "Streams", Count: 12, Active: false }
    ])
    const appended = yield* reopened.pipe(
      Ods.appendRecords("Metrics", Metric, [{ Name: "Layers", Count: 7, Active: true }])
    )
    const all = yield* appended.pipe(Ods.records("Metrics", Metric))
    assert.strictEqual(all.length, 3)
    assert.strictEqual(all[2]?.Name, "Layers")
  }))

it.effect("creates, edits, and round-trips Odp presentations", () =>
  Effect.gen(function*() {
    const deck = Odp.empty.pipe(
      Odp.append([
        Odp.slide({ title: "Welcome {{org}}", body: ["Point one", "Point two"] }),
        Odp.slide({ title: "Draft" }),
        Odp.slide({ title: "Summary", body: ["Done"] })
      ]),
      Odp.flatMap((s) => s.title === "Draft" ? [] : [s]),
      Odp.replaceText("{{org}}", "Effect")
    )
    const bytes = yield* Odp.encode(deck)
    const reopened = yield* Odp.decode(bytes)
    assert.deepStrictEqual(
      reopened.pipe(Odp.nodes, Arr.map((s) => s.title)),
      ["Welcome Effect", "Summary"]
    )
    assert.include(Odp.nodes(reopened)[0]!.text, "Point two")
  }))
