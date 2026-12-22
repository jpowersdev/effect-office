import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Zip from "effect/encoding/Zip"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import * as Stream from "effect/Stream"
import * as Convert from "../src/Convert.ts"
import * as Document from "../src/Document.ts"
import { descendants } from "../src/internal/xml.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Odp from "../src/Odp.ts"
import * as Ods from "../src/Ods.ts"
import * as Odt from "../src/Odt.ts"
import { OfficeError } from "../src/OfficeError.ts"

const samplePng = new Uint8Array([
  0x89,
  0x50,
  0x4e,
  0x47,
  0x0d,
  0x0a,
  0x1a,
  0x0a,
  0x00,
  0x00,
  0x00,
  0x0d,
  0x49,
  0x48,
  0x44,
  0x52,
  0x00,
  0x00,
  0x00,
  0x04,
  0x00,
  0x00,
  0x00,
  0x02
])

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

it.effect("Odt supports headers/footers, links, footnotes, images, nested lists, merged tables, and metadata", () =>
  Effect.gen(function*() {
    const doc = Odt.empty.pipe(
      Odt.setMetadata({ title: "Odt Spec", author: "Effect Team", keywords: "odf, text" }),
      Odt.setHeader("Confidential Header"),
      Odt.setFooter("Page Footer"),
      Odt.append([
        Odt.paragraph([
          "See ",
          Odt.link("Effect", "https://effect.website"),
          " for details",
          Odt.footnote("1", "Official documentation site.")
        ]),
        Odt.paragraph(["Follow-up", Odt.footnote("2", "Second note.")]),
        Odt.bullets([
          { text: "Parent", items: ["Child A", "Child B"] },
          "Sibling"
        ]),
        Odt.table(
          [
            [Odt.cell("Category", { rowSpan: 2 }), Odt.cell("Metrics", { colSpan: 2 })],
            ["Q1", "Q2"],
            ["Sales", "100", "150"]
          ],
          { header: true }
        ),
        Odt.image(samplePng, { width: 8, alt: "Chart" })
      ])
    )
    const bytes = yield* Odt.encode(doc)
    const reopened = yield* Odt.decode(bytes)
    assert.strictEqual(Odt.metadata(reopened).title, "Odt Spec")
    assert.strictEqual(Odt.metadata(reopened).author, "Effect Team")
    assert.strictEqual(Odt.header(reopened), "Confidential Header")
    assert.strictEqual(Odt.footer(reopened), "Page Footer")
    const notes = Odt.footnotes(reopened)
    assert.strictEqual(notes.length, 2)
    assert.strictEqual(notes[0]?.citation, "1")
    assert.strictEqual(notes[0]?.text, "Official documentation site.")
    assert.strictEqual(notes[1]?.citation, "2")
    assert.notStrictEqual(notes[0]?.id, notes[1]?.id)
    assert.isTrue(reopened.pkg.parts.has("Pictures/image1.png"))
    const content = reopened.pkg.parts.get("content.xml")!.xml!
    assert.strictEqual(descendants(content, "text:a")[0]?.attributes["xlink:href"], "https://effect.website")
    assert.strictEqual(descendants(content, "table:table-header-rows").length, 1)
    assert.isTrue(
      descendants(content, "table:table-cell").some((c) => c.attributes["table:number-columns-spanned"] === "2")
    )
    assert.isTrue(
      descendants(content, "table:table-cell").some((c) => c.attributes["table:number-rows-spanned"] === "2")
    )
    assert.isAtLeast(descendants(content, "table:covered-table-cell").length, 2)
  }))

it.effect("Ods supports formulas, styled & merged cells, column widths, named ranges, rename, and metadata", () =>
  Effect.gen(function*() {
    const wb = Ods.empty.pipe(
      Ods.setMetadata({ title: "Budget", author: "Finance" }),
      Ods.addSheet("Raw", [
        [
          Ods.cell("Item", { style: { bold: true, fill: "0F172A", color: "FFFFFF" } }),
          Ods.cell("H1", { colSpan: 2, style: { align: "center" } })
        ],
        ["Hosting", 100, 120],
        ["Total", Ods.formula("SUM([.B2:.C2])", 220), null]
      ]),
      Ods.setColumnWidths("Raw", [5, 3.5, 3.5]),
      Ods.renameSheet("Raw", "Budget"),
      Ods.defineName("HostingRow", "$Budget.$B$2:$C$2", "$Budget.$A$1")
    )
    const bytes = yield* Ods.encode(wb)
    const reopened = yield* Ods.decode(bytes)
    assert.strictEqual(Ods.metadata(reopened).title, "Budget")
    assert.deepStrictEqual(Ods.sheetNames(reopened), ["Budget"])
    assert.deepStrictEqual(Ods.formulas(reopened, "Budget"), [{ row: 3, col: 2, formula: "SUM([.B2:.C2])" }])
    assert.deepStrictEqual(Ods.namedRanges(reopened), [
      { name: "HostingRow", range: "$Budget.$B$2:$C$2", baseCell: "$Budget.$A$1" }
    ])
    const rows = Ods.rows(reopened, "Budget")
    assert.strictEqual(rows[2]?.[1], 220)

    // Verify covered cells from rowSpan/colSpan preserve column alignment and full width in rows() and formulas()
    const mergedWb = Ods.empty.pipe(
      Ods.addSheet("Span", [
        [Ods.cell("Group", { rowSpan: 2 }), "Q1", "Q2"],
        [10, Ods.formula("SUM([.B2:.B2])", 10)]
      ]),
      Ods.addSheet("WideSpan", [
        [Ods.cell("A", { rowSpan: 2 })],
        ["B", "C"]
      ])
    )
    assert.deepStrictEqual(Ods.rows(mergedWb, "Span"), [["Group", "Q1", "Q2"], [null, 10, 10]])
    assert.deepStrictEqual(Ods.formulas(mergedWb, "Span"), [{ row: 2, col: 3, formula: "SUM([.B2:.B2])" }])
    assert.deepStrictEqual(Ods.rows(mergedWb, "WideSpan"), [["A"], [null, "B", "C"]])

    // Overlapping merges clamp colSpan cleanly without losing cells or emitting overlapping spans
    const overlapOds = Ods.empty.pipe(
      Ods.addSheet("Overlap", [
        ["A", Ods.cell("B", { rowSpan: 2 })],
        [Ods.cell("C", { colSpan: 2 }), "D"]
      ])
    )
    assert.deepStrictEqual(Ods.rows(overlapOds, "Overlap"), [["A", "B"], ["C", null, "D"]])
    const overlapOdsXml = overlapOds.pkg.parts.get("content.xml")!.xml!
    assert.isFalse(
      descendants(overlapOdsXml, "table:table-cell").some((c) => c.attributes["table:number-columns-spanned"] === "2")
    )

    // ODT table width accounts for vertical merges and clamps overlapping merges
    const wideOdt = Odt.empty.pipe(
      Odt.append([
        Odt.table([
          [Odt.cell("A", { rowSpan: 2 })],
          ["B", "C"]
        ]),
        Odt.table([
          ["A", Odt.cell("B", { rowSpan: 2 })],
          [Odt.cell("C", { colSpan: 2 }), "D"]
        ])
      ])
    )
    const wideOdtXml = wideOdt.pkg.parts.get("content.xml")!.xml!
    const wideOdtTexts = descendants(wideOdtXml, "text:p").map((p) =>
      p.children.filter((c): c is string => typeof c === "string").join("")
    )
    assert.include(wideOdtTexts, "A")
    assert.include(wideOdtTexts, "B")
    assert.include(wideOdtTexts, "C")
    assert.include(wideOdtTexts, "D")
    assert.isFalse(
      descendants(wideOdtXml, "table:table-cell").some((c) => c.attributes["table:number-columns-spanned"] === "2")
    )
    assert.throws(() => Ods.empty.pipe(Ods.addSheet("Inf", [[Ods.cell("X", { colSpan: Number.POSITIVE_INFINITY })]])))
    assert.throws(() =>
      Odt.empty.pipe(Odt.append([Odt.table([[Odt.cell("X", { colSpan: Number.POSITIVE_INFINITY })]])]))
    )

    // Automatic cell style names stay unique across sheets with colliding sanitized names ("A B" vs "A-B")
    const collidingSheets = Ods.empty.pipe(
      Ods.addSheet("A B", [[Ods.cell("Bold", { style: { bold: true } })]]),
      Ods.addSheet("A-B", [[Ods.cell("Italic", { style: { italic: true } })]])
    )
    const collidingXml = collidingSheets.pkg.parts.get("content.xml")!.xml!
    const collidingCells = descendants(collidingXml, "table:table-cell")
    const styleNameA = collidingCells[0]?.attributes["table:style-name"]
    const styleNameB = collidingCells[1]?.attributes["table:style-name"]
    assert.isDefined(styleNameA)
    assert.isDefined(styleNameB)
    assert.notStrictEqual(styleNameA, styleNameB)
    const styleByName = new Map(
      descendants(collidingXml, "style:style").map((s) => [s.attributes["style:name"], s])
    )
    assert.strictEqual(
      descendants(styleByName.get(styleNameA)!, "style:text-properties")[0]?.attributes["fo:font-weight"],
      "bold"
    )
    assert.strictEqual(
      descendants(styleByName.get(styleNameB)!, "style:text-properties")[0]?.attributes["fo:font-style"],
      "italic"
    )

    // Repeated setColumnWidths overwrites style width and renameSheet updates named ranges
    const resized = Ods.empty.pipe(
      Ods.addSheet("Sales", [["A"]]),
      Ods.setColumnWidths("Sales", [2]),
      Ods.setColumnWidths("Sales", [8]),
      Ods.defineName("AllSales", "$Sales.$A$1:$A$1"),
      Ods.renameSheet("Sales", "Revenue")
    )
    const resizedXml = resized.pkg.parts.get("content.xml")!.xml!
    assert.isTrue(
      descendants(resizedXml, "style:table-column-properties").some((p) =>
        p.attributes["style:column-width"] === "8.00cm"
      )
    )
    assert.deepStrictEqual(Ods.namedRanges(resized), [
      { name: "AllSales", range: "$Revenue.$A$1:$A$1", baseCell: "$Revenue.$A$1" }
    ])

    // renameSheet leaves string literals and ERROR.TYPE untouched, handles Unicode sheet names and named-expression,
    // and setColumnWidths avoids style collisions after removeSheet + addSheet
    const odsEdge = Ods.empty.pipe(
      Ods.addSheet("Error", [[1], [Ods.formula("CONCATENATE(\"Error.A1\";[Error.A1])+ERROR.TYPE([.A2])", 0)]]),
      Ods.addSheet("Übersicht", [[2]]),
      Ods.addSheet("Calc", [[Ods.formula("SUM([$Übersicht.A1:.$A$1])", 2)]]),
      Ods.setColumnWidths("Error", [4]),
      Ods.setColumnWidths("Übersicht", [9]),
      Ods.renameSheet("Error", "Errs"),
      Ods.renameSheet("Übersicht", "Summary"),
      Ods.removeSheet("Errs"),
      Ods.addSheet("Fresh", [[3]]),
      Ods.setColumnWidths("Fresh", [2])
    )
    assert.strictEqual(Ods.formulas(odsEdge, "Calc")[0]?.formula, "SUM([$Summary.A1:.$A$1])")
    const odsEdgeXml = odsEdge.pkg.parts.get("content.xml")!.xml!
    const colWidthsByStyle = new Map(
      descendants(odsEdgeXml, "style:style")
        .filter((s) => s.attributes["style:family"] === "table-column")
        .map((s) => [
          s.attributes["style:name"],
          descendants(s, "style:table-column-properties")[0]?.attributes["style:column-width"]
        ])
    )
    const tables = descendants(odsEdgeXml, "table:table")
    const summaryStyle = descendants(
      tables.find((t) => t.attributes["table:name"] === "Summary")!,
      "table:table-column"
    )[0]
      ?.attributes["table:style-name"]
    const freshStyle = descendants(tables.find((t) => t.attributes["table:name"] === "Fresh")!, "table:table-column")[0]
      ?.attributes["table:style-name"]
    assert.strictEqual(colWidthsByStyle.get(summaryStyle), "9.00cm")
    assert.strictEqual(colWidthsByStyle.get(freshStyle), "2.00cm")

    const odsFormulaRename = Ods.empty.pipe(
      Ods.addSheet("Error", [[1], [Ods.formula("CONCATENATE(\"Error.A1\";[Error.A1])+ERROR.TYPE([.A2])", 0)]]),
      Ods.renameSheet("Error", "Errs")
    )
    assert.strictEqual(
      Ods.formulas(odsFormulaRename, "Errs")[0]?.formula,
      "CONCATENATE(\"Error.A1\";[Errs.A1])+ERROR.TYPE([.A2])"
    )

    // Ods.formulas expands repeated formula cells across repeated rows and columns with bounded output
    const repXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet>",
      "<table:table table:name=\"Rep\">",
      "<table:table-row table:number-rows-repeated=\"2\">",
      "<table:table-cell table:number-columns-repeated=\"2\" table:formula=\"of:=1+1\" office:value-type=\"float\" office:value=\"2\"><text:p>2</text:p></table:table-cell>",
      "</table:table-row>",
      "</table:table>",
      "</office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const repWb = yield* Ods.empty.pipe(
      Ods.addSheet("Rep", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", { bytes: new TextEncoder().encode(repXml) }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    assert.deepStrictEqual(Ods.formulas(repWb, "Rep"), [
      { row: 1, col: 1, formula: "1+1" },
      { row: 1, col: 2, formula: "1+1" },
      { row: 2, col: 1, formula: "1+1" },
      { row: 2, col: 2, formula: "1+1" }
    ])

    const hugeRowXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet><table:table table:name=\"Huge\"><table:table-row>",
      ...Arr.makeBy(
        10,
        () =>
          "<table:table-cell table:number-columns-repeated=\"1024\" table:formula=\"of:=1+1\" office:value-type=\"float\" office:value=\"2\"><text:p>2</text:p></table:table-cell>"
      ),
      "</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const hugeRowWb = yield* Ods.empty.pipe(
      Ods.addSheet("Huge", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", { bytes: new TextEncoder().encode(hugeRowXml) }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    assert.strictEqual(Ods.formulas(hugeRowWb, "Huge").length, 10240)

    // Individually authored formulas beyond 10,000 are never truncated
    const explicitManyXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet><table:table table:name=\"Many\"><table:table-row>",
      ...Arr.makeBy(
        10001,
        () =>
          "<table:table-cell table:formula=\"of:=1\" office:value-type=\"float\" office:value=\"1\"><text:p>1</text:p></table:table-cell>"
      ),
      "</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const explicitManyWb = yield* Ods.empty.pipe(
      Ods.addSheet("Many", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", {
              bytes: new TextEncoder().encode(explicitManyXml)
            }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    assert.strictEqual(Ods.formulas(explicitManyWb, "Many").length, 10001)

    // Partial Ods.setColumnWidths preserves unaffected trailing columns and non-width column attributes
    const partialColsXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet><table:table table:name=\"Partial\">",
      "<table:table-column table:visibility=\"collapse\" table:default-cell-style-name=\"ce_def\"/>",
      "<table:table-row><table:table-cell office:value-type=\"string\"><text:p>x</text:p></table:table-cell></table:table-row>",
      "</table:table></office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const partialColsBase = yield* Ods.empty.pipe(
      Ods.addSheet("Partial", [["x"]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", { bytes: new TextEncoder().encode(partialColsXml) }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    const partialColsUpdated = partialColsBase.pipe(
      Ods.setColumnWidths("Partial", [1, 2, 3]),
      Ods.setColumnWidths("Partial", [4])
    )
    const partialCols = descendants(partialColsUpdated.pkg.parts.get("content.xml")!.xml!, "table:table-column")
    assert.strictEqual(partialCols.length, 3)
    assert.strictEqual(partialCols[0]?.attributes["table:style-name"], "co_w4_00")
    assert.strictEqual(partialCols[0]?.attributes["table:visibility"], "collapse")
    assert.strictEqual(partialCols[0]?.attributes["table:default-cell-style-name"], "ce_def")
    assert.strictEqual(partialCols[1]?.attributes["table:style-name"], "co_w2_00")
    assert.strictEqual(partialCols[2]?.attributes["table:style-name"], "co_w3_00")

    // Grouped columns, header/grouped rows, shared col+row repeat budget, and rounded width bounds
    const groupedXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet><table:table table:name=\"Grp\">",
      "<table:title>Sheet Title</table:title>",
      "<table:table-column-group><table:table-column table:number-columns-repeated=\"3\" table:visibility=\"collapse\"/></table:table-column-group>",
      "<table:table-header-rows><table:table-row><table:table-cell table:formula=\"of:=10\" office:value-type=\"float\" office:value=\"10\"><text:p>10</text:p></table:table-cell></table:table-row></table:table-header-rows>",
      "<table:table-row-group><table:table-row><table:table-cell table:formula=\"of:=20\" office:value-type=\"float\" office:value=\"20\"><text:p>20</text:p></table:table-cell></table:table-row></table:table-row-group>",
      "<table:table-row table:number-rows-repeated=\"2\">",
      ...Arr.makeBy(
        9,
        () =>
          "<table:table-cell table:number-columns-repeated=\"1024\" table:formula=\"of:=1\" office:value-type=\"float\" office:value=\"1\"><text:p>1</text:p></table:table-cell>"
      ),
      "</table:table-row>",
      "</table:table></office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const grpWb = yield* Ods.empty.pipe(
      Ods.addSheet("Grp", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", { bytes: new TextEncoder().encode(groupedXml) }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    const grpFormulas = Ods.formulas(grpWb, "Grp")
    assert.deepStrictEqual(grpFormulas[0], { row: 1, col: 1, formula: "10" })
    assert.deepStrictEqual(grpFormulas[1], { row: 2, col: 1, formula: "20" })
    // Sheet-wide repeat budget preserves the full 9×1024×2 block (18,432 entries <= 100,000) without dropping row 2
    assert.strictEqual(grpFormulas.length, 2 + 9 * 1024 * 2)

    const grpColsUpdated = Ods.setColumnWidths(grpWb, "Grp", [4])
    const grpTable = descendants(grpColsUpdated.pkg.parts.get("content.xml")!.xml!, "table:table")[0]!
    const grpColGroup = descendants(grpTable, "table:table-column-group")[0]!
    const innerCols = descendants(grpColGroup, "table:table-column")
    assert.strictEqual(descendants(grpTable, "table:table-column").length, 2)
    assert.strictEqual(innerCols[0]?.attributes["table:style-name"], "co_w4_00")
    assert.strictEqual(innerCols[0]?.attributes["table:visibility"], "collapse")
    assert.strictEqual(innerCols[1]?.attributes["table:number-columns-repeated"], "2")
    assert.throws(() => Ods.setColumnWidths(grpWb, "Grp", [0.001]))
    assert.throws(() => Ods.setColumnWidths(grpWb, "Grp", [1e21]))

    // Sparse interior empty runs keep exact coordinates matching formulas(), while trailing padding is discarded
    const sparseXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:automatic-styles>",
      "<style:style style:name=\"co_w4_00\" style:family=\"table-column\"><style:table-column-properties style:column-width=\"9.00cm\"/></style:style>",
      "</office:automatic-styles>",
      "<office:body><office:spreadsheet>",
      "<table:table table:name=\"A\"><table:table-column table:style-name=\"co_w4_00\"/><table:table-row><table:table-cell office:value-type=\"string\"><text:p>keep</text:p></table:table-cell></table:table-row></table:table>",
      "<table:table table:name=\"B\">",
      "<table:table-protection/>",
      "<table:table-row-group><table:table-row><table:table-cell table:number-columns-repeated=\"65\"/><table:table-cell table:formula=\"of:=42\" office:value-type=\"float\" office:value=\"42\"><text:p>42</text:p></table:table-cell><table:table-cell table:number-columns-repeated=\"16384\"/></table:table-row></table:table-row-group>",
      "<table:table-row table:number-rows-repeated=\"70\"><table:table-cell table:number-columns-repeated=\"10\"/></table:table-row>",
      "<table:table-row><table:table-cell office:value-type=\"string\"><text:p>Later</text:p></table:table-cell></table:table-row>",
      "<table:table-row table:number-rows-repeated=\"1048576\"><table:table-cell table:number-columns-repeated=\"16384\"/></table:table-row>",
      "</table:table>",
      "<table:table table:name=\"Bomb\">",
      ...Arr.makeBy(
        200,
        () =>
          "<table:table-row table:number-rows-repeated=\"1024\"><table:table-cell table:formula=\"of:=1\" table:number-columns-repeated=\"10\"/></table:table-row>"
      ),
      "</table:table>",
      "<table:table table:name=\"SparseBomb\">",
      "<table:table-row><table:table-cell table:number-columns-repeated=\"1000000\"/><table:table-cell office:value-type=\"float\" office:value=\"1\"><text:p>1</text:p></table:table-cell></table:table-row>",
      "</table:table>",
      "</office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const sparseWb = yield* Ods.empty.pipe(
      Ods.addSheet("A", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", { bytes: new TextEncoder().encode(sparseXml) }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    const sparseRows = Ods.rows(sparseWb, "B")
    assert.strictEqual(sparseRows.length, 72)
    assert.strictEqual(sparseRows[0]?.length, 66)
    assert.strictEqual(sparseRows[0]?.[65], 42)
    assert.deepStrictEqual(sparseRows[71], ["Later"])
    assert.deepStrictEqual(Ods.formulas(sparseWb, "B"), [{ row: 1, col: 66, formula: "42" }])
    // Sheet-wide formula repeat limit and sparse cell limit fail fast with Unsupported instead of OOMing
    assert.throws(() => Ods.formulas(sparseWb, "Bomb"))
    assert.throws(() => Ods.rows(sparseWb, "SparseBomb"))

    // setColumnWidths avoids clobbering unrelated automatic style names and places columns after table-protection
    const noClobberWb = Ods.setColumnWidths(sparseWb, "B", [4])
    const noClobberXml = noClobberWb.pkg.parts.get("content.xml")!.xml!
    const allStyles = descendants(noClobberXml, "style:style")
    const styleA = allStyles.find((s) => s.attributes["style:name"] === "co_w4_00")!
    const styleB = allStyles.find((s) => s.attributes["style:name"] === "co_w4_00_1")!
    assert.strictEqual(
      descendants(styleA, "style:table-column-properties")[0]?.attributes["style:column-width"],
      "9.00cm"
    )
    assert.strictEqual(
      descendants(styleB, "style:table-column-properties")[0]?.attributes["style:column-width"],
      "4.00cm"
    )
    const tableB = descendants(noClobberXml, "table:table").find((t) => t.attributes["table:name"] === "B")!
    const tableBChildNames = tableB.children.filter((c): c is typeof tableB => typeof c !== "string").map((c) => c.name)
    assert.strictEqual(tableBChildNames[0], "table:table-protection")
    assert.strictEqual(tableBChildNames[1], "table:table-column")

    // Explicitly authored rows above 100,000 do not trip the repeat-expansion cap
    const manyAuthored = Ods.empty.pipe(
      Ods.addSheet("ManyAuthored", Arr.makeBy(100_001, (i) => [i]))
    )
    const manyAuthoredRows = Ods.rows(manyAuthored, "ManyAuthored")
    assert.strictEqual(manyAuthoredRows.length, 100_001)
    assert.deepStrictEqual(manyAuthoredRows[100_000], [100_000])

    // appendRecords inserts before trailing Calc padding, splitting it while preserving style
    const paddedXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet>",
      "<table:table table:name=\"Pad\">",
      "<table:table-row><table:table-cell office:value-type=\"string\"><text:p>id</text:p></table:table-cell></table:table-row>",
      "<table:table-row table:style-name=\"ro_pad\" table:number-rows-repeated=\"1048575\"><table:table-cell table:number-columns-repeated=\"16384\"/></table:table-row>",
      "</table:table>",
      "</office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const paddedWb = yield* Ods.empty.pipe(
      Ods.addSheet("Pad", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", { bytes: new TextEncoder().encode(paddedXml) }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    const RowSchema = Schema.Struct({ id: Schema.Finite })
    const afterAppend = yield* Ods.appendRecords(paddedWb, "Pad", RowSchema, [{ id: 1 }])
    assert.deepStrictEqual(Ods.rows(afterAppend, "Pad"), [["id"], [1]])
    const padRows = descendants(afterAppend.pkg.parts.get("content.xml")!.xml!, "table:table-row")
    assert.strictEqual(padRows[padRows.length - 1]?.attributes["table:number-rows-repeated"], "1048574")
    assert.strictEqual(padRows[padRows.length - 1]?.attributes["table:style-name"], "ro_pad")

    // setColumnWidths declares xmlns:style on content.xml when absent
    const withStyleNs = Ods.setColumnWidths(paddedWb, "Pad", [4])
    const withStyleRoot = withStyleNs.pkg.parts.get("content.xml")!.xml!
    assert.strictEqual(withStyleRoot.attributes["xmlns:style"], "urn:oasis:names:tc:opendocument:xmlns:style:1.0")

    // writeOdfMetadata patches only supplied fields and preserves unmanaged elements + initial-creator
    const customMetaXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-meta xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:meta=\"urn:oasis:names:tc:opendocument:xmlns:meta:1.0\" office:version=\"1.2\">",
      "<office:meta>",
      "<meta:initial-creator>Alice</meta:initial-creator>",
      "<dc:creator>Bob</dc:creator>",
      "<meta:user-defined meta:name=\"Dept\">Eng</meta:user-defined>",
      "</office:meta></office:document-meta>"
    ].join("")
    const customMetaDoc = yield* Odt.empty.pipe(
      Odt.encode,
      Effect.flatMap(Odt.decode),
      Effect.flatMap((decoded) =>
        Odt.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["meta.xml", { bytes: new TextEncoder().encode(customMetaXml) }]])
          }
        })
      ),
      Effect.flatMap(Odt.decode)
    )
    const patchedTitleDoc = Odt.setMetadata(customMetaDoc, { title: "New" })
    const patchedMetaXml = patchedTitleDoc.pkg.parts.get("meta.xml")!.xml!
    assert.strictEqual(descendants(patchedMetaXml, "meta:initial-creator")[0]?.children[0], "Alice")
    assert.strictEqual(descendants(patchedMetaXml, "dc:creator")[0]?.children[0], "Bob")
    assert.strictEqual(descendants(patchedMetaXml, "meta:user-defined")[0]?.attributes["meta:name"], "Dept")
    assert.strictEqual(descendants(patchedMetaXml, "meta:user-defined")[0]?.children[0], "Eng")
    assert.strictEqual(Odt.metadata(patchedTitleDoc).title, "New")
    assert.strictEqual(Odt.metadata(patchedTitleDoc).author, "Bob")
    const patchedAuthorDoc = Odt.setMetadata(patchedTitleDoc, { author: "Carol" })
    const patchedAuthorXml = patchedAuthorDoc.pkg.parts.get("meta.xml")!.xml!
    assert.strictEqual(descendants(patchedAuthorXml, "meta:initial-creator")[0]?.children[0], "Alice")
    assert.strictEqual(descendants(patchedAuthorXml, "dc:creator")[0]?.children[0], "Carol")

    // appendRecords respects covered cells from trailing vertical merges and preserves blank header slots
    const vMergeWb = Ods.empty.pipe(
      Ods.addSheet("VMerge", [["id"], [Ods.cell(1, { rowSpan: 2 })], []])
    )
    const afterVMergeAppend = yield* Ods.appendRecords(vMergeWb, "VMerge", RowSchema, [{ id: 2 }])
    assert.deepStrictEqual(Ods.rows(afterVMergeAppend, "VMerge"), [["id"], [1], [], [2]])
    const vMergeRecords = yield* Ods.records(afterVMergeAppend, "VMerge", RowSchema)
    assert.deepStrictEqual(vMergeRecords, [{ id: 1 }, { id: 2 }])
    assert.strictEqual(
      descendants(afterVMergeAppend.pkg.parts.get("content.xml")!.xml!, "table:covered-table-cell").length,
      1
    )

    const GapSchema = Schema.Struct({ a: Schema.String, b: Schema.String })
    const gapWb = Ods.empty.pipe(Ods.addSheet("Gap", [["a", null, "b"]]))
    const afterGapAppend = yield* Ods.appendRecords(gapWb, "Gap", GapSchema, [{ a: "A", b: "B" }])
    assert.deepStrictEqual(Ods.rows(afterGapAppend, "Gap"), [["a", null, "b"], ["A", null, "B"]])
    const gapRecords = yield* Ods.records(afterGapAppend, "Gap", GapSchema)
    assert.deepStrictEqual(gapRecords, [{ a: "A", b: "B" }])

    // Excessive finite table spans and implicit rectangular padding fail fast with Unsupported
    assert.throws(() => Ods.empty.pipe(Ods.addSheet("HugeSpan", [[Ods.cell("X", { colSpan: 1_000_000_000 })]])))
    assert.throws(() => Odt.empty.pipe(Odt.append([Odt.table([[Odt.cell("X", { colSpan: 1_000_000_000 })]])])))
    assert.throws(() =>
      Ods.empty.pipe(
        Ods.addSheet("PadBomb", [[Ods.cell("X", { colSpan: 1024 })], ...Arr.makeBy(1000, () => [])])
      )
    )
    assert.throws(() =>
      Odt.empty.pipe(
        Odt.append([Odt.table([[Odt.cell("X", { colSpan: 1024 })], ...Arr.makeBy(1000, () => [])])])
      )
    )

    // appendRecords preserves trailing annotation-only rows, shares whitespace-header rules, and ignores inherited Object.prototype props
    const annotXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet>",
      "<table:table table:name=\"Ann\">",
      "<table:table-row><table:table-cell office:value-type=\"string\"><text:p>id</text:p></table:table-cell></table:table-row>",
      "<table:table-row><table:table-cell><office:annotation><text:p>private</text:p></office:annotation></table:table-cell></table:table-row>",
      "</table:table>",
      "<table:table table:name=\"RepeatText\">",
      `<table:table-row table:number-rows-repeated="11000"><table:table-cell office:value-type="string"><text:p>${
        "a".repeat(1000)
      }</text:p></table:table-cell></table:table-row>`,
      "</table:table>",
      "<table:table table:name=\"SpaceBomb\">",
      "<table:table-row><table:table-cell office:value-type=\"string\"><text:p><text:s text:c=\"1000000000000\"/></text:p></table:table-cell></table:table-row>",
      "</table:table>",
      "</office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const annotWb = yield* Ods.empty.pipe(
      Ods.addSheet("Ann", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", { bytes: new TextEncoder().encode(annotXml) }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    const afterAnnotAppend = yield* Ods.appendRecords(annotWb, "Ann", RowSchema, [{ id: 1 }])
    assert.strictEqual(
      descendants(afterAnnotAppend.pkg.parts.get("content.xml")!.xml!, "office:annotation").length,
      1
    )
    const assertThrowsOfficeError = (fn: () => unknown): void => {
      let thrown: unknown
      try {
        fn()
      } catch (e) {
        thrown = e
      }
      assert.isTrue(Schema.is(OfficeError)(thrown))
    }
    // Repeated text and huge text:s space counts fail cleanly with OfficeError (never RangeError)
    assertThrowsOfficeError(() => Ods.rows(annotWb, "RepeatText"))
    const repeatCsvResult = yield* annotWb.pipe(Ods.toCsv("RepeatText"), Effect.result)
    assert.isTrue(Result.isFailure(repeatCsvResult))
    assertThrowsOfficeError(() => Ods.rows(annotWb, "SpaceBomb"))

    // Whitespace-bearing headers must match identically between appendRecords and records
    const wsHeaderWb = Ods.empty.pipe(Ods.addSheet("Ws", [[" id "]]))
    const wsMismatch = yield* wsHeaderWb.pipe(Ods.appendRecords("Ws", RowSchema, [{ id: 1 }]), Effect.result)
    assert.isTrue(Result.isFailure(wsMismatch))
    const WsSchema = Schema.Struct({ " id ": Schema.Finite })
    const wsAppended = yield* Ods.appendRecords(wsHeaderWb, "Ws", WsSchema, [{ " id ": 1 }])
    const wsRead = yield* Ods.records(wsAppended, "Ws", WsSchema)
    assert.deepStrictEqual(wsRead, [{ " id ": 1 }])

    // Inherited Object.prototype property names in headers do not leak into appended rows
    const protoWb = Ods.empty.pipe(Ods.addSheet("Proto", [["id", "constructor", "toString"]]))
    const protoAppended = yield* Ods.appendRecords(protoWb, "Proto", RowSchema, [{ id: 1 }])
    assert.deepStrictEqual(Ods.rows(protoAppended, "Proto"), [["id", "constructor", "toString"], [1]])

    // ODT text:s space expansion and multi-table cumulative text budget fail with OfficeError (not RangeError)
    const spaceOdtXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:text>",
      "<text:p><text:s text:c=\"1000000000000\"/></text:p>",
      "</office:text></office:body></office:document-content>"
    ].join("")
    const spaceOdt = yield* Odt.empty.pipe(
      Odt.encode,
      Effect.flatMap(Odt.decode),
      Effect.flatMap((decoded) =>
        Odt.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", { bytes: new TextEncoder().encode(spaceOdtXml) }]])
          }
        })
      ),
      Effect.flatMap(Odt.decode)
    )
    assertThrowsOfficeError(() => Odt.nodes(spaceOdt))

    const multiTableOdtXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:text>",
      ...Arr.makeBy(
        10,
        () =>
          `<table:table><table:table-row table:number-rows-repeated="50000"><table:table-cell><text:p>${
            "x".repeat(50)
          }</text:p></table:table-cell></table:table-row></table:table>`
      ),
      "</office:text></office:body></office:document-content>"
    ].join("")
    const multiTableOdt = yield* Odt.empty.pipe(
      Odt.encode,
      Effect.flatMap(Odt.decode),
      Effect.flatMap((decoded) =>
        Odt.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", {
              bytes: new TextEncoder().encode(multiTableOdtXml)
            }]])
          }
        })
      ),
      Effect.flatMap(Odt.decode)
    )
    assertThrowsOfficeError(() => Odt.nodes(multiTableOdt))

    // CSV export bounds rectangular implicit padding in the typed OfficeError channel
    const csvPadXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet><table:table table:name=\"CsvPad\">",
      "<table:table-row><table:table-cell table:number-columns-repeated=\"10000\" office:value-type=\"string\"><text:p>h</text:p></table:table-cell></table:table-row>",
      "<table:table-row table:number-rows-repeated=\"1000\"><table:table-cell office:value-type=\"string\"><text:p>v</text:p></table:table-cell></table:table-row>",
      "</table:table></office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const csvPadWb = yield* Ods.empty.pipe(
      Ods.addSheet("CsvPad", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", { bytes: new TextEncoder().encode(csvPadXml) }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    const csvPadRes = yield* csvPadWb.pipe(Ods.toCsv("CsvPad"), Effect.result)
    assert.isTrue(Result.isFailure(csvPadRes))
    if (Result.isFailure(csvPadRes)) assert.isTrue(Schema.is(OfficeError)(csvPadRes.failure))

    // Ods.records preserves __proto__ column values as own properties
    const protoKeyWb = Ods.empty.pipe(Ods.addSheet("ProtoKey", [["__proto__"], ["abc"]]))
    const protoKeyRecs = yield* Ods.records(protoKeyWb, "ProtoKey", Schema.Record(Schema.String, Schema.String))
    assert.strictEqual(protoKeyRecs.length, 1)
    assert.strictEqual(protoKeyRecs[0]!["__proto__"], "abc")

    // Odt.footnotes shares a single text expansion budget across all footnotes
    const fnBombXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:text><text:p>",
      "<text:note text:id=\"ftn1\" text:note-class=\"footnote\"><text:note-citation>1</text:note-citation><text:note-body><text:p>x<text:s text:c=\"5000001\"/>x</text:p></text:note-body></text:note>",
      "<text:note text:id=\"ftn2\" text:note-class=\"footnote\"><text:note-citation>2</text:note-citation><text:note-body><text:p>x<text:s text:c=\"5000001\"/>x</text:p></text:note-body></text:note>",
      "</text:p></office:text></office:body></office:document-content>"
    ].join("")
    const fnBombDoc = yield* Odt.empty.pipe(
      Odt.encode,
      Effect.flatMap(Odt.decode),
      Effect.flatMap((decoded) =>
        Odt.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", { bytes: new TextEncoder().encode(fnBombXml) }]])
          }
        })
      ),
      Effect.flatMap(Odt.decode)
    )
    assertThrowsOfficeError(() => Odt.footnotes(fnBombDoc))

    // Ods.appendRecords memoizes isEmptyOdfRow so grouped rows with 6M spaces are charged once, not double-charged
    const groupedSpaceXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet><table:table table:name=\"S\">",
      "<table:table-row><table:table-cell office:value-type=\"string\"><text:p>name</text:p></table:table-cell></table:table-row>",
      "<table:table-row-group><table:table-row><table:table-cell office:value-type=\"string\"><text:p>x<text:s text:c=\"6000000\"/>y</text:p></table:table-cell></table:table-row></table:table-row-group>",
      "</table:table></office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const groupedSpaceWb = yield* Ods.empty.pipe(
      Ods.addSheet("S", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", {
              bytes: new TextEncoder().encode(groupedSpaceXml)
            }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    const NameRec = Schema.Struct({ name: Schema.String })
    const appendedGroupedSpace = yield* Ods.appendRecords(groupedSpaceWb, "S", NameRec, [{ name: "z" }])
    const appendedGroupedRows = Ods.rows(appendedGroupedSpace, "S")
    assert.strictEqual(appendedGroupedRows.length, 3)
    assert.deepStrictEqual(appendedGroupedRows[2], ["z"])

    // Odp.table rejects excessive implicit rectangular padding with OfficeError
    assertThrowsOfficeError(() =>
      Odp.empty.pipe(
        Odp.append([
          Odp.slide({
            shapes: [
              Odp.table(
                { x: 1, y: 1, width: 10, height: 5 },
                [Arr.makeBy(1000, () => "x"), ...Arr.makeBy(1000, () => [])]
              )
            ]
          })
        ])
      )
    )

    // Ods.appendRecords trims trailing absent fields and compresses interior header gaps with number-columns-repeated
    const sparseHdrXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet><table:table table:name=\"SH\">",
      "<table:table-row>",
      "<table:table-cell office:value-type=\"string\"><text:p>id</text:p></table:table-cell>",
      "<table:table-cell table:number-columns-repeated=\"1000\"/>",
      "<table:table-cell office:value-type=\"string\"><text:p>other</text:p></table:table-cell>",
      "</table:table-row>",
      "</table:table></office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const sparseHdrWb = yield* Ods.empty.pipe(
      Ods.addSheet("SH", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", {
              bytes: new TextEncoder().encode(sparseHdrXml)
            }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    const SparseRecSchema = Schema.Struct({ id: Schema.Finite, other: Schema.optional(Schema.String) })
    const sparseAppended = yield* Ods.appendRecords(sparseHdrWb, "SH", SparseRecSchema, [
      { id: 1 },
      { id: 2, other: "x" }
    ])
    const sparseHdrRows = descendants(sparseAppended.pkg.parts.get("content.xml")!.xml!, "table:table-row")
    assert.strictEqual(descendants(sparseHdrRows[1]!, "table:table-cell").length, 1)
    assert.strictEqual(descendants(sparseHdrRows[2]!, "table:table-cell").length, 3)
    assert.strictEqual(
      descendants(sparseHdrRows[2]!, "table:table-cell")[1]?.attributes["table:number-columns-repeated"],
      "1000"
    )
    const sparseReadBack = yield* Ods.records(sparseAppended, "SH", SparseRecSchema)
    assert.deepStrictEqual(sparseReadBack, [{ id: 1 }, { id: 2, other: "x" }])

    // All-empty appended record rows still emit at least one <table:table-cell/> for ODF schema validity
    const OptSchema = Schema.Struct({
      id: Schema.optional(Schema.Finite),
      other: Schema.String.pipe(Schema.NullOr, Schema.optional)
    })
    const optWb = Ods.empty.pipe(Ods.addSheet("Opt", [["id", "other"]]))
    const optAppended = yield* Ods.appendRecords(optWb, "Opt", OptSchema, [{ id: 1 }, { other: null }, { id: 3 }])
    const optRows = descendants(optAppended.pkg.parts.get("content.xml")!.xml!, "table:table-row")
    assert.strictEqual(descendants(optRows[2]!, "table:table-cell").length, 1)

    // Ods.renameSheet updates sheet-local table:named-expressions as well as workbook-level named expressions
    const localNamedXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet>",
      "<table:table table:name=\"S\">",
      "<table:table-row><table:table-cell office:value-type=\"float\" office:value=\"1\"><text:p>1</text:p></table:table-cell></table:table-row>",
      "<table:named-expressions>",
      "<table:named-range table:name=\"LocalRange\" table:base-cell-address=\"$S.$A$1\" table:cell-range-address=\"$S.$A$1:$S.$B$2\"/>",
      "<table:named-expression table:name=\"LocalExpr\" table:base-cell-address=\"$S.$A$1\" table:expression=\"of:=[$S.$A$1]+1\"/>",
      "</table:named-expressions>",
      "</table:table>",
      "</office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const localNamedWb = yield* Ods.empty.pipe(
      Ods.addSheet("S", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", {
              bytes: new TextEncoder().encode(localNamedXml)
            }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    const localRenamed = Ods.renameSheet(localNamedWb, "S", "Data Sheet")
    const localRenamedXml = localRenamed.pkg.parts.get("content.xml")!.xml!
    const renamedRange = descendants(localRenamedXml, "table:named-range")[0]!
    const renamedExpr = descendants(localRenamedXml, "table:named-expression")[0]!
    assert.strictEqual(renamedRange.attributes["table:cell-range-address"], "$'Data Sheet'.$A$1:$'Data Sheet'.$B$2")
    assert.strictEqual(renamedRange.attributes["table:base-cell-address"], "$'Data Sheet'.$A$1")
    assert.strictEqual(renamedExpr.attributes["table:expression"], "of:=[$'Data Sheet'.$A$1]+1")
    assert.strictEqual(renamedExpr.attributes["table:base-cell-address"], "$'Data Sheet'.$A$1")

    // Ods.renameSheet also updates print-ranges, content-validations, calcext conditional formats, and database-ranges
    const extraRefsXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:calcext=\"urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet>",
      "<table:content-validations>",
      "<table:content-validation table:name=\"val1\" table:condition=\"of:cell-content-is-in-list([$S.$A$1:$S.$A$5])\" table:base-cell-address=\"$S.$A$1\"/>",
      "</table:content-validations>",
      "<table:table table:name=\"S\" table:print-ranges=\"$S.$A$1:.$C$5\">",
      "<table:table-row><table:table-cell office:value-type=\"float\" office:value=\"1\"><text:p>1</text:p></table:table-cell></table:table-row>",
      "<calcext:conditional-formats>",
      "<calcext:conditional-format calcext:target-range-address=\"$S.$A$1:.$C$5\">",
      "<calcext:condition calcext:apply-style-name=\"Good\" calcext:value=\"formula-is($S.$A$1>0)\" calcext:base-cell-address=\"$S.$A$1\"/>",
      "</calcext:conditional-format>",
      "</calcext:conditional-formats>",
      "</table:table>",
      "<table:database-ranges>",
      "<table:database-range table:name=\"db1\" table:target-range-address=\"$S.$A$1:$S.$B$5\"/>",
      "</table:database-ranges>",
      "</office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const extraRefsWb = yield* Ods.empty.pipe(
      Ods.addSheet("S", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", {
              bytes: new TextEncoder().encode(extraRefsXml)
            }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    const extraRenamedXml = Ods.renameSheet(extraRefsWb, "S", "O'Brien 2").pkg.parts.get("content.xml")!.xml!
    assert.strictEqual(
      descendants(extraRenamedXml, "table:table")[0]!.attributes["table:print-ranges"],
      "$'O''Brien 2'.$A$1:.$C$5"
    )
    const renamedVal = descendants(extraRenamedXml, "table:content-validation")[0]!
    assert.strictEqual(
      renamedVal.attributes["table:condition"],
      "of:cell-content-is-in-list([$'O''Brien 2'.$A$1:$'O''Brien 2'.$A$5])"
    )
    assert.strictEqual(renamedVal.attributes["table:base-cell-address"], "$'O''Brien 2'.$A$1")
    const renamedCf = descendants(extraRenamedXml, "calcext:conditional-format")[0]!
    assert.strictEqual(renamedCf.attributes["calcext:target-range-address"], "$'O''Brien 2'.$A$1:.$C$5")
    const renamedCond = descendants(extraRenamedXml, "calcext:condition")[0]!
    assert.strictEqual(renamedCond.attributes["calcext:value"], "formula-is($'O''Brien 2'.$A$1>0)")
    assert.strictEqual(renamedCond.attributes["calcext:base-cell-address"], "$'O''Brien 2'.$A$1")
    const renamedDb = descendants(extraRenamedXml, "table:database-range")[0]!
    assert.strictEqual(renamedDb.attributes["table:target-range-address"], "$'O''Brien 2'.$A$1:$'O''Brien 2'.$B$5")

    // Condition scanner handles double quotes inside single-quoted sheet names (e.g. A"B)
    const quoteSheetXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:calcext=\"urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet>",
      "<table:table table:name=\"A&quot;B\">",
      "<table:table-row><table:table-cell office:value-type=\"float\" office:value=\"1\"><text:p>1</text:p></table:table-cell></table:table-row>",
      "<calcext:conditional-formats>",
      "<calcext:conditional-format calcext:target-range-address=\"$'A&quot;B'.$A$1\">",
      "<calcext:condition calcext:apply-style-name=\"Good\" calcext:value=\"formula-is($'A&quot;B'.$A$1&gt;0)\" calcext:base-cell-address=\"$'A&quot;B'.$A$1\"/>",
      "</calcext:conditional-format>",
      "</calcext:conditional-formats>",
      "</table:table>",
      "</office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const quoteSheetWb = yield* Ods.empty.pipe(
      Ods.addSheet("A\"B", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", {
              bytes: new TextEncoder().encode(quoteSheetXml)
            }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    const quoteRenamedXml = Ods.renameSheet(quoteSheetWb, "A\"B", "New").pkg.parts.get("content.xml")!.xml!
    const quoteCond = descendants(quoteRenamedXml, "calcext:condition")[0]!
    assert.strictEqual(quoteCond.attributes["calcext:value"], "formula-is($New.$A$1>0)")
    assert.strictEqual(quoteCond.attributes["calcext:base-cell-address"], "$New.$A$1")
  }))

it.effect("Odp supports shapes, images, tables, speaker notes, and metadata", () =>
  Effect.gen(function*() {
    const deck = Odp.empty.pipe(
      Odp.setMetadata({ title: "Launch Deck", author: "Product" }),
      Odp.append([
        Odp.slide({
          title: "Overview",
          notes: "Speak slowly on slide 1.\nHighlight metrics.",
          shapes: [
            Odp.textBox({ x: 2, y: 5, width: 10, height: 3, fill: "EFF6FF" }, ["Callout box"]),
            Odp.image(samplePng, { x: 14, y: 5, width: 6, alt: "Logo" }),
            Odp.table({ x: 2, y: 9, width: 18, height: 5 }, [["K", "V"], ["Users", "10k"]])
          ]
        })
      ])
    )
    const bytes = yield* Odp.encode(deck)
    const reopened = yield* Odp.decode(bytes)
    assert.strictEqual(Odp.metadata(reopened).title, "Launch Deck")
    const s0 = Odp.nodes(reopened)[0]!
    assert.include(s0.text, "Callout box")
    assert.include(s0.text, "10k")
    assert.notInclude(s0.text, "Speak slowly")
    assert.strictEqual(Odp.notes(reopened, s0), "Speak slowly on slide 1.\nHighlight metrics.")
    assert.isTrue(reopened.pkg.parts.has("Pictures/image1.png"))

    const updated = Odp.setNotes(reopened, s0, "Revised speaker notes")
    const updatedBytes = yield* Odp.encode(updated)
    const reopened2 = yield* Odp.decode(updatedBytes)
    assert.strictEqual(Odp.notes(reopened2, Odp.nodes(reopened2)[0]!), "Revised speaker notes")
  }))

it.effect("streams ODS workbooks end-to-end via Ods.encodeStream, Ods.streamRows, and Ods.streamRecords", () =>
  Effect.gen(function*() {
    const Metric = Schema.Struct({
      Name: Schema.String,
      Count: Schema.Finite,
      Ok: Schema.Boolean
    })

    // 1. Direct stream-to-stream pipeline (no full Uint8Array buffer!)
    const makeStreamedOds = () =>
      Ods.encodeStream(
        [
          {
            name: "Summary",
            columnWidths: [5.5, 3.25],
            headerStyle: { bold: true, fill: "0F172A", color: "FFFFFF" },
            rows: Stream.fromIterable([
              ["Label", "Value", "Flag", "Calc"],
              ["A & B <x>\u0007", 42.5, true, Ods.formula("SUM([.B2:.B2])", 42.5)],
              [null, -3, false, null]
            ])
          },
          {
            name: "Metrics",
            rows: Stream.concat(
              Stream.make(["Name", "Count", "Ok"] as const),
              Stream.range(1, 5_000).pipe(Stream.map((n) => [`svc-${n}`, n, n % 2 === 0] as const))
            )
          }
        ],
        { metadata: { title: "Streamed ODS", author: "Effect Office" } }
      )

    const streamedSummaryRows = yield* Ods.streamRows(makeStreamedOds(), "Summary").pipe(Stream.runCollect)
    assert.deepStrictEqual(streamedSummaryRows, [
      ["Label", "Value", "Flag", "Calc"],
      ["A & B <x>", 42.5, true, 42.5],
      [null, -3, false]
    ])

    // Default first sheet when sheet omitted
    const defaultSheetRows = yield* Ods.streamRows(makeStreamedOds()).pipe(Stream.runCollect)
    assert.deepStrictEqual(defaultSheetRows, streamedSummaryRows)

    // Stream 5,000 schema-validated records from the second sheet directly from the byte stream
    const streamedRecs = yield* Ods.streamRecords(makeStreamedOds(), "Metrics", Metric).pipe(Stream.runCollect)
    assert.strictEqual(streamedRecs.length, 5_000)
    assert.deepStrictEqual(streamedRecs[0], { Name: "svc-1", Count: 1, Ok: false })
    assert.deepStrictEqual(streamedRecs[4_999], { Name: "svc-5000", Count: 5_000, Ok: true })

    // Also decodes cleanly via Ods.decode (metadata, column widths, formulas, header style)
    const chunks = yield* makeStreamedOds().pipe(Stream.runCollect)
    const total = chunks.reduce((n, c) => n + c.length, 0)
    const fullBytes = new Uint8Array(total)
    let off = 0
    for (const c of chunks) {
      fullBytes.set(c, off)
      off += c.length
    }
    const decoded = yield* Ods.decode(fullBytes)
    assert.deepStrictEqual(Ods.sheetNames(decoded), ["Summary", "Metrics"])
    assert.strictEqual(Ods.metadata(decoded).title, "Streamed ODS")
    assert.strictEqual(Ods.metadata(decoded).author, "Effect Office")
    assert.deepStrictEqual(Ods.formulas(decoded, "Summary"), [{ row: 2, col: 4, formula: "SUM([.B2:.B2])" }])

    // Error cases
    const emptyRes = yield* Ods.encodeStream([]).pipe(Stream.runCollect, Effect.result)
    assert.isTrue(Result.isFailure(emptyRes))
    const missingSheetRes = yield* Ods.streamRows(fullBytes, "Missing").pipe(Stream.runCollect, Effect.result)
    assert.isTrue(Result.isFailure(missingSheetRes))
    if (Result.isFailure(missingSheetRes)) assert.strictEqual(missingSheetRes.failure.reason._tag, "NotFound")
    const nanRes = yield* Ods.encodeStream([{ name: "Bad", rows: Stream.make([Number.NaN]) }]).pipe(
      Stream.runCollect,
      Effect.result
    )
    assert.isTrue(Result.isFailure(nanRes))

    // Round 1 regression checks:
    // - ODF 1.2 Part 3 §3.3: mimetype payload starts at exact byte offset 38 (0 local-header extra bytes)
    const expectedMime = "application/vnd.oasis.opendocument.spreadsheet"
    assert.strictEqual(fullBytes[28]! | (fullBytes[29]! << 8), 0)
    assert.strictEqual(new TextDecoder().decode(fullBytes.subarray(38, 38 + expectedMime.length)), expectedMime)

    // - Empty sheet emits placeholder row, preserves \r / \t / repeated spaces, strips U+FFFE/U+FFFF
    const edgeOdsStream = () =>
      Ods.encodeStream([
        { name: "EmptySheet", rows: Stream.empty },
        { name: "TextEdge", rows: Stream.make(["  a   b\tc\rd\r\ne\uFFFE\uFFFF  "] as const) }
      ])
    const edgeRows = yield* Ods.streamRows(edgeOdsStream(), "TextEdge").pipe(Stream.runCollect)
    assert.deepStrictEqual(edgeRows, [["  a   b\tc\rd\r\ne  "]])
    const emptyRows = yield* Ods.streamRows(edgeOdsStream(), "EmptySheet").pipe(Stream.runCollect)
    assert.deepStrictEqual(emptyRows, [])

    // - Oversized mimetype entry (> 256 bytes) rejected immediately with bounded error message
    const bigMimeZip = yield* Stream.make(
      Zip.file("mimetype", "x".repeat(4096)),
      Zip.file("content.xml", "<office:document-content/>")
    ).pipe(Stream.pipeThroughChannel(Zip.encode()), Stream.runCollect)
    const bigMimeRes = yield* Ods.streamRows(Stream.fromIterable(bigMimeZip)).pipe(Stream.runCollect, Effect.result)
    assert.isTrue(Result.isFailure(bigMimeRes))
    if (Result.isFailure(bigMimeRes)) {
      assert.strictEqual(bigMimeRes.failure.reason._tag, "Unsupported")
      assert.isBelow(bigMimeRes.failure.message.length, 256)
    }

    // Round 2 regression checks:
    // - encodeStream rejects post-sanitization duplicate and empty sheet names
    const dupSanRes = yield* Ods.encodeStream([
      { name: "S", rows: Stream.empty },
      { name: "S\uFFFF", rows: Stream.empty }
    ]).pipe(Stream.runCollect, Effect.result)
    assert.isTrue(Result.isFailure(dupSanRes))
    if (Result.isFailure(dupSanRes)) assert.strictEqual(dupSanRes.failure.reason._tag, "Unsupported")

    const emptySanRes = yield* Ods.encodeStream([
      { name: "\uFFFF", rows: Stream.empty }
    ]).pipe(Stream.runCollect, Effect.result)
    assert.isTrue(Result.isFailure(emptySanRes))
    if (Result.isFailure(emptySanRes)) assert.strictEqual(emptySanRes.failure.reason._tag, "Unsupported")

    // - streamRows enforces row char limit on XML attributes and sheet-wide <text:s> budget across rows
    const hugeOdsAttr = "a".repeat(33_000)
    const hugeOdsCells = Arr.makeBy(130, () => `<table:table-cell x="${hugeOdsAttr}"/>`).join("")
    const hugeOdsAttrXml =
      `<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:spreadsheet><table:table table:name="A"><table:table-row>${hugeOdsCells}</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`
    const hugeOdsAttrZip = yield* Stream.make(
      Zip.file("mimetype", expectedMime),
      Zip.file("content.xml", hugeOdsAttrXml)
    ).pipe(Stream.pipeThroughChannel(Zip.encode()), Stream.runCollect)
    const hugeOdsAttrRes = yield* Ods.streamRows(Stream.fromIterable(hugeOdsAttrZip), "A").pipe(
      Stream.runCollect,
      Effect.result
    )
    assert.isTrue(Result.isFailure(hugeOdsAttrRes))
    if (Result.isFailure(hugeOdsAttrRes)) assert.strictEqual(hugeOdsAttrRes.failure.reason._tag, "Unsupported")

    const spaceRowsXml = Arr.makeBy(
      4,
      () =>
        "<table:table-row><table:table-cell office:value-type=\"string\"><text:p><text:s text:c=\"3000000\"/></text:p></table:table-cell></table:table-row>"
    ).join("")
    const spaceBombXml =
      `<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:spreadsheet><table:table table:name="Spaces">${spaceRowsXml}</table:table></office:spreadsheet></office:body></office:document-content>`
    const spaceBombZip = yield* Stream.make(
      Zip.file("mimetype", expectedMime),
      Zip.file("content.xml", spaceBombXml)
    ).pipe(Stream.pipeThroughChannel(Zip.encode()), Stream.runCollect)
    const spaceBombRes = yield* Ods.streamRows(Stream.fromIterable(spaceBombZip), "Spaces").pipe(
      Stream.runCollect,
      Effect.result
    )
    assert.isTrue(Result.isFailure(spaceBombRes))
    if (Result.isFailure(spaceBombRes)) assert.strictEqual(spaceBombRes.failure.reason._tag, "Unsupported")
  }))

const odfContent = (body: string): Uint8Array =>
  new TextEncoder().encode(
    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
      + "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\""
      + " xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\""
      + " xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">"
      + `<office:body>${body}</office:body></office:document-content>`
  )

const withContent = <P extends { readonly parts: ReadonlyMap<string, unknown> }>(pkg: P, bytes: Uint8Array): P => ({
  ...pkg,
  parts: new Map([...pkg.parts, ["content.xml", { bytes }]])
})

it.effect("Ods reads the paragraphs of a cell as lines", () =>
  Effect.gen(function*() {
    const content = odfContent(
      "<office:spreadsheet><table:table table:name=\"S\"><table:table-row><table:table-cell office:value-type=\"string\">"
        + "<text:p>First</text:p><text:p>Second</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet>"
    )
    const decoded = yield* Ods.empty.pipe(Ods.addSheet("S", [[1]]), Ods.encode, Effect.flatMap(Ods.decode))
    const workbook = yield* Ods.encode({ ...decoded, pkg: withContent(decoded.pkg, content) }).pipe(
      Effect.flatMap(Ods.decode)
    )
    assert.deepStrictEqual(workbook.pipe(Ods.rows("S")), [["First\nSecond"]])
  }))

it.effect("Odt leaves footnote bodies out of the text they are anchored in", () =>
  Effect.gen(function*() {
    const content = odfContent(
      "<office:text><text:p>Rate<text:note text:note-class=\"footnote\"><text:note-citation>1</text:note-citation>"
        + "<text:note-body><text:p>Per hour</text:p></text:note-body></text:note> applies</text:p></office:text>"
    )
    const decoded = yield* Odt.empty.pipe(Odt.encode, Effect.flatMap(Odt.decode))
    const doc = yield* Odt.encode({ ...decoded, pkg: withContent(decoded.pkg, content) }).pipe(
      Effect.flatMap(Odt.decode)
    )
    assert.strictEqual(doc.pipe(Convert.odtToDocument, Document.plainText), "Rate applies")
    assert.deepStrictEqual(Arr.map(doc.pipe(Odt.footnotes), (note) => note.text), ["Per hour"])
  }))
