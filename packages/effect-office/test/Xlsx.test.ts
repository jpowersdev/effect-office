import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import * as Stream from "effect/Stream"
import { descendants, el, ownText } from "../src/internal/xml.ts"
import { OfficeError } from "../src/OfficeError.ts"
import * as Opc from "../src/Opc.ts"
import * as Xlsx from "../src/Xlsx.ts"
import { changedParts, fixture } from "./utils.ts"

const Sale = Schema.Struct({ Region: Schema.String, Amount: Schema.Finite })

const styleOf = (workbook: Xlsx.Workbook, address: string): string | undefined => {
  const path = Opc.related(workbook.package, workbook.main, "worksheet")[0]!
  const cells = descendants(Opc.getXml(workbook.package, path)!, "c")
  return Arr.filter(cells, (cell) => cell.attributes.r === address)[0]?.attributes.s
}

it.layer(NodeServices.layer)("Xlsx", (it) => {
  it.effect("rewrites nothing when nothing is edited", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.xlsx")
      const workbook = yield* Xlsx.decode(bytes)
      const saved = yield* Xlsx.encode(workbook)
      const changed = yield* changedParts(bytes, saved)
      assert.deepStrictEqual(changed, [])
    }))

  it.effect("keeps the format of a cell it sets", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.xlsx")
      const workbook = yield* Xlsx.decode(bytes)
      const edited = workbook.pipe(Xlsx.setCells("Sales", { A2: 1 }))
      assert.isDefined(styleOf(workbook, "A2"))
      assert.strictEqual(styleOf(edited, "A2"), styleOf(workbook, "A2"))
    }))

  it.effect("removes the calculation chain with a formula that it lists", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.xlsx")
      const workbook = yield* Xlsx.decode(bytes)
      const saved = yield* workbook.pipe(Xlsx.setCells("Sales", { C2: 5 }), Xlsx.encode)
      const pkg = yield* Opc.decode(saved)
      assert.isFalse(pkg.parts.has("xl/calcChain.xml"))
      const types = descendants(Opc.getXml(pkg, "[Content_Types].xml")!, "Override")
      assert.notInclude(Arr.map(types, (type) => type.attributes.PartName), "/xl/calcChain.xml")
    }))

  it.effect("refuses to overwrite a formula that other cells share", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.xlsx")
      const workbook = yield* Xlsx.decode(bytes)
      assert.throws(() => Xlsx.setCells(workbook, "Sales", { D2: 5 }), /shares with D2:D3/)
    }))

  it.effect("appends records by header, with the formats of the row above", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.xlsx")
      const workbook = yield* Xlsx.decode(bytes)
      const edited = yield* workbook.pipe(Xlsx.appendRecords("Sales", Sale, [{ Region: "West", Amount: 88 }]))
      const records = yield* edited.pipe(Xlsx.records("Sales", Sale))
      assert.deepStrictEqual(records[2], { Region: "West", Amount: 88 })
      assert.strictEqual(styleOf(edited, "A4"), styleOf(workbook, "A3"))
    }))

  it.effect("names the cell that a record fails on", () =>
    Effect.gen(function*() {
      const workbook = Xlsx.empty.pipe(Xlsx.addSheet("Sales", [["Region", "Amount"], ["North", 1], ["South", "n/a"]]))
      const error = yield* workbook.pipe(Xlsx.records("Sales", Sale), Effect.flip)
      assert.include(error.message, "Sales!B3")
    }))

  it("reads a date back as the date that was written", () => {
    const date = DateTime.makeUnsafe("2026-12-17T09:30:00Z")
    const cell = Xlsx.empty.pipe(Xlsx.addSheet("S", [[date]]), Xlsx.cell("S", "A1"), Option.getOrThrow)
    assert.deepStrictEqual(cell.value, date)
  })

  it("sets column widths and cell styles cleanly", () => {
    const workbook = Xlsx.empty.pipe(
      Xlsx.addSheet("S", [[
        Xlsx.styled("Name", {
          bold: true,
          color: "FFFFFF",
          fill: "0F172A",
          align: "center",
          border: { bottom: "334155" }
        })
      ]]),
      Xlsx.setColumns("S", { A: 24, C: 12 }),
      Xlsx.setColumns("S", { A: 28 })
    )
    const sheetPath = Opc.related(workbook.package, workbook.main, "worksheet")[0]!
    const cols = descendants(Opc.getXml(workbook.package, sheetPath)!, "col")
    assert.deepStrictEqual(
      Arr.map(cols, (col) => [col.attributes.min, col.attributes.max, col.attributes.width]),
      [["1", "1", "28"], ["3", "3", "12"]]
    )
    const styles = Opc.getXml(workbook.package, Opc.related(workbook.package, workbook.main, "styles")[0]!)!
    assert.strictEqual(descendants(styles, "fgColor")[0]?.attributes.rgb, "FF0F172A")
    assert.strictEqual(descendants(styles, "alignment")[0]?.attributes.horizontal, "center")
    assert.throws(() => Xlsx.setColumns(workbook, "S", { A: 0 }), /column width must be positive/)
  })

  it.effect("converts sheets to and from CSV and TSV through effect/encoding/Csv", () =>
    Effect.gen(function*() {
      const csv = "Team,Note,Count\r\nCore,\"hello, world\",42\r\nUI,clean,7\r\n"
      const workbook = yield* Xlsx.empty.pipe(Xlsx.addSheetFromCsv("Data", csv))
      const count = workbook.pipe(Xlsx.cell("Data", "C2"), Option.getOrThrow)
      assert.strictEqual(count.value, 42)
      const exported = yield* workbook.pipe(Xlsx.toCsv("Data"))
      assert.strictEqual(exported, csv)
      const tsv = yield* workbook.pipe(Xlsx.toCsv("Data", { delimiter: "\t", newline: "\n" }))
      assert.strictEqual(tsv, "Team\tNote\tCount\nCore\thello, world\t42\nUI\tclean\t7\n")
      const withBom = yield* workbook.pipe(Xlsx.toCsv("Data", { bom: true }))
      assert.strictEqual(withBom, `\uFEFF${csv}`)
    }))

  it.effect("converts an .xltx template content type to a standard workbook", () =>
    Effect.gen(function*() {
      const base = Xlsx.empty.pipe(Xlsx.addSheet("S", [["ok"]]))
      const templatePkg = Opc.setContentType(
        base.package,
        base.main,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"
      )
      const reopened = yield* Opc.encode(templatePkg).pipe(Effect.flatMap(Xlsx.decode))
      const saved = yield* reopened.pipe(Xlsx.asWorkbook, Xlsx.encode)
      const pkg = yield* Opc.decode(saved)
      const overrides = descendants(Opc.getXml(pkg, "[Content_Types].xml")!, "Override")
      const mainType = Arr.filter(overrides, (node) => node.attributes.PartName === "/xl/workbook.xml")[0]?.attributes
        .ContentType
      assert.strictEqual(mainType, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")
    }))

  it("reads a sheet as a 2D array of values via Xlsx.rows", () => {
    const wb = Xlsx.empty.pipe(
      Xlsx.addSheet("Grid", [
        ["Name", "Count", "Active"],
        ["Fibers", 42, true],
        ["Idle", null, false]
      ])
    )
    assert.deepStrictEqual(Xlsx.rows(wb, "Grid"), [
      ["Name", "Count", "Active"],
      ["Fibers", 42, true],
      ["Idle", null, false]
    ])
  })

  it.effect("supports merges, freeze panes, autoFilter, hyperlinks, comments, and metadata", () =>
    Effect.gen(function*() {
      const wb = Xlsx.empty.pipe(
        Xlsx.setMetadata({ title: "Metrics", author: "Ada Lovelace", subject: "Q4" }),
        Xlsx.addSheet("Summary", [
          ["Quarterly Report", null, null],
          ["Region", "Revenue", "Link"],
          ["North", 120, null]
        ]),
        Xlsx.mergeCells("Summary", "C1:A1"),
        Xlsx.freezePanes("Summary", { rows: 2, columns: 1 }),
        Xlsx.setAutoFilter("Summary", "A2:C3"),
        Xlsx.setHyperlink("Summary", "C3", "https://effect.website", "Effect"),
        Xlsx.setComment("Summary", "B3", "Verified against ledger", "Grace"),
        Xlsx.setColumns("Summary", { A: { width: 20 }, C: { width: 14, hidden: true } }),
        Xlsx.setRows("Summary", { 1: { height: 28 }, 3: { height: 20, hidden: false } })
      )
      const reopened = yield* wb.pipe(Xlsx.encode, Effect.flatMap(Xlsx.decode))
      assert.deepStrictEqual(Xlsx.metadata(reopened), { title: "Metrics", author: "Ada Lovelace", subject: "Q4" })
      assert.deepStrictEqual(Xlsx.mergedCells(reopened, "Summary"), ["A1:C1"])
      assert.deepStrictEqual(Xlsx.hyperlinks(reopened, "Summary"), [{ address: "C3", url: "https://effect.website" }])
      assert.deepStrictEqual(Xlsx.comments(reopened, "Summary"), [{
        address: "B3",
        author: "Grace",
        text: "Verified against ledger"
      }])
      const sheetPath = Opc.related(reopened.package, reopened.main, "worksheet")[0]!
      const sheetXml = Opc.getXml(reopened.package, sheetPath)!
      assert.strictEqual(descendants(sheetXml, "pane")[0]?.attributes.topLeftCell, "B3")
      assert.strictEqual(descendants(sheetXml, "autoFilter")[0]?.attributes.ref, "A2:C3")
      assert.strictEqual(descendants(sheetXml, "col").find((c) => c.attributes.min === "3")?.attributes.hidden, "1")
      assert.strictEqual(descendants(sheetXml, "row")[0]?.attributes.ht, "28")
    }))

  it.effect("supports data validation, conditional formatting, print setup, sheet rename/remove, and images", () =>
    Effect.gen(function*() {
      const png = new Uint8Array([
        0x89,
        0x50,
        0x4e,
        0x47,
        0x0d,
        0x0a,
        0x1a,
        0x0a,
        0,
        0,
        0,
        13,
        0x49,
        0x48,
        0x44,
        0x52,
        0,
        0,
        0,
        2,
        0,
        0,
        0,
        1,
        8,
        2,
        0,
        0,
        0
      ])
      const wb = Xlsx.empty.pipe(
        Xlsx.addSheet("Draft", [["Status", "Score"], ["Open", 85], ["Done", 42]]),
        Xlsx.addSheet("Temp", [["x"]]),
        Xlsx.removeSheet("Temp"),
        Xlsx.renameSheet("Draft", "Scores"),
        Xlsx.addDataValidation("Scores", {
          range: "A2:A10",
          type: "list",
          values: ["Open", "In Progress", "Done"],
          promptTitle: "Status",
          prompt: "Choose a status"
        }),
        Xlsx.addDataValidation("Scores", { range: "B2:B10", type: "whole", min: 0, max: 100 }),
        Xlsx.addConditionalFormat("Scores", {
          range: "B2:B10",
          type: "cellIs",
          operator: "greaterThan",
          formula: 80,
          style: { bold: true, fill: "DCFCE7", color: "166534" }
        }),
        Xlsx.addConditionalFormat("Scores", {
          range: "B2:B10",
          type: "colorScale",
          colors: ["FCA5A5", "FDE047", "86EFAC"]
        }),
        Xlsx.addConditionalFormat("Scores", { range: "B2:B10", type: "dataBar", color: "2B7CD3" }),
        Xlsx.setPrintSetup("Scores", {
          orientation: "landscape",
          paperSize: "a4",
          fitToWidth: 1,
          fitToHeight: 0,
          margins: { left: 0.5, right: 0.5 }
        }),
        Xlsx.addImage("Scores", png, { address: "D2", width: 80, alt: "Chart" })
      )
      const reopened = yield* wb.pipe(Xlsx.encode, Effect.flatMap(Xlsx.decode))
      assert.deepStrictEqual(Xlsx.sheetNames(reopened), ["Scores"])
      const sheetPath = Opc.related(reopened.package, reopened.main, "worksheet")[0]!
      const sheetXml = Opc.getXml(reopened.package, sheetPath)!
      assert.strictEqual(descendants(sheetXml, "dataValidation").length, 2)
      assert.strictEqual(descendants(sheetXml, "conditionalFormatting").length, 3)
      assert.strictEqual(descendants(sheetXml, "pageSetup")[0]?.attributes.orientation, "landscape")
      assert.strictEqual(descendants(sheetXml, "pageSetup")[0]?.attributes.paperSize, "9")
      const drawingPath = Opc.related(reopened.package, sheetPath, "drawing")[0]!
      assert.strictEqual(descendants(Opc.getXml(reopened.package, drawingPath)!, "xdr:oneCellAnchor").length, 1)
    }))

  it.effect("inserts and deletes rows/columns while shifting formulas, merges, and autoFilter", () =>
    Effect.gen(function*() {
      const wb = Xlsx.empty.pipe(
        Xlsx.addSheet("Calc", [
          ["Header", null],
          ["A", 10],
          ["B", 20],
          ["Total", Xlsx.formula("SUM(B2:B3)+$B$2+Other!B2+\"B2\"")]
        ]),
        Xlsx.mergeCells("Calc", "A1:B1"),
        Xlsx.setAutoFilter("Calc", "A2:B3"),
        Xlsx.insertRows("Calc", 2, 2),
        Xlsx.insertColumns("Calc", "A", 1)
      )
      const total = wb.pipe(Xlsx.cell("Calc", "C6"), Option.getOrThrow)
      assert.strictEqual(total.formula, "SUM(C4:C5)+$C$4+Other!B2+\"B2\"")
      assert.deepStrictEqual(Xlsx.mergedCells(wb, "Calc"), ["B1:C1"])

      const deleted = yield* wb.pipe(
        Xlsx.deleteRows("Calc", 2, 2),
        Xlsx.deleteColumns("Calc", "A", 1),
        Xlsx.encode,
        Effect.flatMap(Xlsx.decode)
      )
      const totalAfter = deleted.pipe(Xlsx.cell("Calc", "B4"), Option.getOrThrow)
      assert.strictEqual(totalAfter.formula, "SUM(B2:B3)+$B$2+Other!B2+\"B2\"")
      assert.deepStrictEqual(Xlsx.mergedCells(deleted, "Calc"), ["A1:B1"])

      // Deleting an endpoint of a range shrinks it, ignores other-sheet ranges, and updates cross-sheet refs & sheet renames
      const rangeWb = Xlsx.empty.pipe(
        Xlsx.addSheet("S", [
          ["H", null],
          ["A", 10],
          ["B", 20],
          ["C", 30],
          ["Sum", Xlsx.formula("SUM(B2:B4)+SUM(Other!A2:A4)+B2")]
        ]),
        Xlsx.addSheet("Other", [["Ref", Xlsx.formula("S!B3+SUM(S!B2:B4)")]]),
        Xlsx.setHyperlink("S", "A3", "https://effect.website"),
        Xlsx.setComment("S", "A3", "Moved note"),
        Xlsx.mergeCells("S", "A2:B2"),
        Xlsx.deleteRows("S", 2, 1)
      )
      assert.strictEqual(
        rangeWb.pipe(Xlsx.cell("S", "B4"), Option.getOrThrow).formula,
        "SUM(B2:B3)+SUM(Other!A2:A4)+#REF!"
      )
      assert.strictEqual(rangeWb.pipe(Xlsx.cell("Other", "B1"), Option.getOrThrow).formula, "S!B2+SUM(S!B2:B3)")
      assert.deepStrictEqual(Xlsx.mergedCells(rangeWb, "S"), [])
      assert.strictEqual(Xlsx.hyperlinks(rangeWb, "S")[0]?.address, "A2")
      assert.strictEqual(Xlsx.comments(rangeWb, "S")[0]?.address, "A2")

      const renamed = Xlsx.renameSheet(rangeWb, "S", "Sales Data")
      assert.strictEqual(
        renamed.pipe(Xlsx.cell("Other", "B1"), Option.getOrThrow).formula,
        "'Sales Data'!B2+SUM('Sales Data'!B2:B3)"
      )
      assert.throws(() => Xlsx.removeSheet(Xlsx.empty.pipe(Xlsx.addSheet("Only", [["x"]])), "Only"))
    }))

  it("protects function names, defined names, Unicode/external sheet refs, whole col/row refs, CF/DV formulas, and removeSheet cleanup", () => {
    const wb = Xlsx.empty.pipe(
      Xlsx.addSheet("Calc", [
        [10, Xlsx.formula("LOG10(A1)+A1_rate+数据!A2+[1]Calc!A2+SUM(A:A)+SUM(2:3)")],
        [20, null]
      ]),
      Xlsx.addSheet("数据", [[1], [2]]),
      Xlsx.addConditionalFormat("Calc", {
        range: "A2:A10",
        type: "expression",
        formula: "B2>0",
        style: { fill: "FEF08A" }
      }),
      Xlsx.addDataValidation("Calc", {
        range: "A2:A10",
        type: "list",
        values: "=B2:B5"
      }),
      Xlsx.insertRows("Calc", 1, 1)
    )
    assert.strictEqual(
      wb.pipe(Xlsx.cell("Calc", "B2"), Option.getOrThrow).formula,
      "LOG10(A2)+A1_rate+数据!A2+[1]Calc!A2+SUM(A:A)+SUM(3:4)"
    )
    // Conditional formatting and data validation formulas shift alongside their ranges
    const calcSheetPath = Opc.related(wb.package, wb.main, "worksheet")[0]!
    const calcXml = Opc.getXml(wb.package, calcSheetPath)!
    const calcXmlText = JSON.stringify(calcXml)
    assert.include(calcXmlText, "A3:A11")
    assert.include(calcXmlText, "B3>0")
    assert.include(calcXmlText, "=B3:B6")

    // Whole-column ref shifts on insertColumns, and Unicode sheet insert/rename updates Calc
    const shiftedCols = Xlsx.insertColumns(wb, "Calc", "A", 1)
    assert.strictEqual(
      shiftedCols.pipe(Xlsx.cell("Calc", "C2"), Option.getOrThrow).formula,
      "LOG10(B2)+A1_rate+数据!A2+[1]Calc!A2+SUM(B:B)+SUM(3:4)"
    )
    const shiftedCjk = shiftedCols.pipe(
      Xlsx.insertRows("数据", 1, 1),
      Xlsx.renameSheet("数据", "Data")
    )
    assert.strictEqual(
      shiftedCjk.pipe(Xlsx.cell("Calc", "C2"), Option.getOrThrow).formula,
      "LOG10(B2)+A1_rate+Data!A3+[1]Calc!A2+SUM(B:B)+SUM(3:4)"
    )

    // removeSheet cleans up localSheetId definedNames and shifts higher localSheetIds
    const mainXml = Opc.getXml(shiftedCjk.package, shiftedCjk.main)!
    const withDn = {
      ...shiftedCjk,
      package: Opc.setXml(shiftedCjk.package, shiftedCjk.main, {
        ...mainXml,
        children: [
          ...mainXml.children,
          el("definedNames", {}, [
            el("definedName", { name: "_xlnm.Print_Area", localSheetId: "0" }, ["Calc!$A$1:$C$5"]),
            el("definedName", { name: "_xlnm.Print_Area", localSheetId: "1" }, ["Data!$A$1:$B$5"])
          ])
        ]
      })
    }
    const afterRemove = Xlsx.removeSheet(withDn, "Calc")
    const afterMainText = JSON.stringify(Opc.getXml(afterRemove.package, afterRemove.main))
    assert.notInclude(afterMainText, "Calc!$A$1:$C$5")
    assert.include(afterMainText, "Data!$A$1:$B$5")
    assert.include(afterMainText, "\"localSheetId\":\"0\"")
    assert.notInclude(afterMainText, "\"localSheetId\":\"1\"")

    // Excel grid bounds (XFE2 / A1048577), lowercase refs (a2 / a:a), structured refs, spaced functions,
    // external workbook ranges, 3D sheet ranges, and grid-edge range clamping
    const boundsWb = Xlsx.empty.pipe(
      Xlsx.addSheet("S", [
        [
          1,
          Xlsx.formula(
            "XFE2+A1048577+a2+SUM(a:a)+Table1[Sales Q1]+LOG10 (A1)+SUM([1]Data!$A$2:$B$3)+SUM([1]Data!A2:B3)+SUM(Q1:Q4!B2)+SUM(Jan:Dec!B2)+SUM(A2:A1048576)+SUM(A:XFD)"
          )
        ],
        [2, null]
      ]),
      Xlsx.insertRows("S", 1, 1),
      Xlsx.insertColumns("S", "A", 1)
    )
    assert.strictEqual(
      boundsWb.pipe(Xlsx.cell("S", "C2"), Option.getOrThrow).formula,
      "XFE2+A1048577+B3+SUM(B:B)+Table1[Sales Q1]+LOG10 (B2)+SUM([1]Data!$A$2:$B$3)+SUM([1]Data!A2:B3)+SUM(Q1:Q4!B2)+SUM(Jan:Dec!B2)+SUM(B3:B1048576)+SUM(B:XFD)"
    )

    // Mixed unquoted + quoted external refs, bounded validation sqref clamping, and cross-sheet CF/DV formula shifting
    const mixedExt = Xlsx.empty.pipe(
      Xlsx.addSheet("Data", [[1], [2]]),
      Xlsx.addSheet("Calc", [
        [Xlsx.formula("[1]Data!A2+'[2]Other Data'!A2:B3+A2")]
      ]),
      Xlsx.addDataValidation("Data", { range: "A2:A1048576", type: "list", values: "=B2:B5" }),
      Xlsx.addConditionalFormat("Calc", {
        range: "A1:A5",
        type: "expression",
        formula: "Data!A2>0",
        style: { fill: "FEF08A" }
      }),
      Xlsx.addDataValidation("Calc", { range: "B1:B5", type: "list", values: "=Data!A2:A4" }),
      Xlsx.insertRows("Calc", 1, 1),
      Xlsx.insertRows("Data", 1, 1)
    )
    assert.strictEqual(
      mixedExt.pipe(Xlsx.cell("Calc", "A2"), Option.getOrThrow).formula,
      "[1]Data!A2+'[2]Other Data'!A2:B3+A3"
    )
    const dataPath = Opc.related(mixedExt.package, mixedExt.main, "worksheet")[0]!
    const calcPath2 = Opc.related(mixedExt.package, mixedExt.main, "worksheet")[1]!
    const dataXmlText = JSON.stringify(Opc.getXml(mixedExt.package, dataPath))
    const calcXmlText2 = JSON.stringify(Opc.getXml(mixedExt.package, calcPath2))
    assert.include(dataXmlText, "A3:A1048576")
    assert.notInclude(dataXmlText, "1048577")
    assert.include(calcXmlText2, "Data!A3>0")
    assert.include(calcXmlText2, "=Data!A3:A5")

    // renameSheet updates cross-sheet CF/DV formulas and preserves <dataValidations> container attributes
    const calcXmlObj = Opc.getXml(mixedExt.package, calcPath2)!
    const withDvAttrs: Xlsx.Workbook = {
      ...mixedExt,
      package: Opc.setXml(mixedExt.package, calcPath2, {
        ...calcXmlObj,
        children: calcXmlObj.children.map((ch) =>
          typeof ch !== "string" && ch.name === "dataValidations"
            ? { ...ch, attributes: { ...ch.attributes, disablePrompts: "1", xWindow: "22" } }
            : ch
        )
      })
    }
    const renamedCross = withDvAttrs.pipe(
      Xlsx.insertRows("Data", 1, 1),
      Xlsx.renameSheet("Data", "Inputs")
    )
    const renamedCalcText = JSON.stringify(Opc.getXml(renamedCross.package, calcPath2))
    assert.include(renamedCalcText, "Inputs!A4>0")
    assert.include(renamedCalcText, "=Inputs!A4:A6")
    assert.include(renamedCalcText, "\"disablePrompts\":\"1\"")
    assert.include(renamedCalcText, "\"xWindow\":\"22\"")

    // renameSheet leaves structured refs (Table1[[Data!]]) and error literals (#REF!) untouched, and updates extLst xm:f/xm:sqref
    const structAndRefWb = Xlsx.empty.pipe(
      Xlsx.addSheet("Data", [[1]]),
      Xlsx.addSheet("REF", [[2]]),
      Xlsx.addSheet("Check", [
        [Xlsx.formula("SUM(Table1[[Data!]])+Data!B1+#REF!+REF!A1")]
      ])
    )
    const checkPath = Opc.related(structAndRefWb.package, structAndRefWb.main, "worksheet")[2]!
    const checkXml = Opc.getXml(structAndRefWb.package, checkPath)!
    const wbWithExtLst: Xlsx.Workbook = {
      ...structAndRefWb,
      package: Opc.setXml(structAndRefWb.package, checkPath, {
        ...checkXml,
        children: [
          ...checkXml.children,
          el("extLst", {}, [
            el("ext", { uri: "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" }, [
              el("x14:dataValidations", { count: "1" }, [
                el("x14:dataValidation", { type: "list" }, [
                  el("x14:formula1", {}, [el("xm:f", {}, ["Data!$A$1:$A$3"])]),
                  el("xm:sqref", {}, ["B2"])
                ])
              ])
            ])
          ])
        ]
      })
    }
    const renamedExt = wbWithExtLst.pipe(
      Xlsx.insertRows("Data", 1, 1),
      Xlsx.insertRows("Check", 1, 1),
      Xlsx.renameSheet("Data", "Inputs"),
      Xlsx.renameSheet("REF", "RefSheet")
    )
    assert.strictEqual(
      renamedExt.pipe(Xlsx.cell("Check", "A2"), Option.getOrThrow).formula,
      "SUM(Table1[[Data!]])+Inputs!B2+#REF!+RefSheet!A1"
    )
    const checkExtText = JSON.stringify(Opc.getXml(renamedExt.package, checkPath))
    assert.include(checkExtText, "Inputs!$A$2:$A$4")
    assert.include(checkExtText, "\"B3\"")

    // Worksheet table part reconciliation across interior column insert, column delete, and full/header deletion
    const baseTableWb = Xlsx.empty.pipe(
      Xlsx.addSheet("T", [["A", "B", "C"], [1, 2, 3]])
    )
    const tSheetPath = Opc.related(baseTableWb.package, baseTableWb.main, "worksheet")[0]!
    const tableXml = el("table", { id: "1", name: "Table1", displayName: "Table1", ref: "A1:C2" }, [
      el("autoFilter", { ref: "A1:C2" }),
      el("tableColumns", { count: "3" }, [
        el("tableColumn", { id: "1", name: "A" }),
        el("tableColumn", { id: "2", name: "B" }),
        el("tableColumn", { id: "3", name: "C" })
      ])
    ])
    const pkgWithTable = Opc.addPart(baseTableWb.package, tSheetPath, {
      path: "xl/tables/table1.xml",
      type: "table",
      contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
      xml: tableXml
    })
    const tableRelId = Opc.relationships(pkgWithTable, tSheetPath).find((r) => r.type === "table")!.id
    const tSheetXml = Opc.getXml(pkgWithTable, tSheetPath)!
    const wbWithTable: Xlsx.Workbook = {
      ...baseTableWb,
      package: Opc.setXml(pkgWithTable, tSheetPath, {
        ...tSheetXml,
        children: [...tSheetXml.children, el("tableParts", { count: "1" }, [el("tablePart", { "r:id": tableRelId })])]
      })
    }

    const afterColInsert = Xlsx.insertColumns(wbWithTable, "T", "B", 1)
    const insTable = Opc.getXml(afterColInsert.package, "xl/tables/table1.xml")!
    assert.strictEqual(insTable.attributes.ref, "A1:D2")
    assert.strictEqual(descendants(insTable, "tableColumn").length, 4)
    // Newly inserted table column also populates its matching header cell
    assert.strictEqual(afterColInsert.pipe(Xlsx.cell("T", "B1"), Option.getOrThrow).value, "Column4")

    const afterColDelete = Xlsx.deleteColumns(wbWithTable, "T", "B", 1)
    const delTable = Opc.getXml(afterColDelete.package, "xl/tables/table1.xml")!
    assert.strictEqual(delTable.attributes.ref, "A1:B2")
    assert.strictEqual(descendants(delTable, "tableColumn").length, 2)

    const afterHeaderDelete = Xlsx.deleteRows(wbWithTable, "T", 1, 1)
    assert.isUndefined(Opc.getXml(afterHeaderDelete.package, "xl/tables/table1.xml"))
    assert.strictEqual(Opc.related(afterHeaderDelete.package, tSheetPath, "table").length, 0)

    // Clamped table at grid edge with populated cells trims displaced cells and <tableColumns> cleanly without throwing
    const edgeTableWb = Xlsx.empty.pipe(
      Xlsx.addSheet("E", [["x"]]),
      Xlsx.setCells("E", { XFC1: "C1", XFD1: "C2", XFC2: 1, XFD2: 2 })
    )
    const eSheetPath = Opc.related(edgeTableWb.package, edgeTableWb.main, "worksheet")[0]!
    const edgePkg = Opc.addPart(edgeTableWb.package, eSheetPath, {
      path: "xl/tables/table1.xml",
      type: "table",
      contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
      xml: el("table", { id: "1", name: "Edge", displayName: "Edge", ref: "XFC1:XFD2" }, [
        el("tableColumns", { count: "2" }, [
          el("tableColumn", { id: "1", name: "C1" }),
          el("tableColumn", { id: "2", name: "C2" })
        ])
      ])
    })
    const edgeRelId = Opc.relationships(edgePkg, eSheetPath).find((r) => r.type === "table")!.id
    const eSheetXml = Opc.getXml(edgePkg, eSheetPath)!
    const wbWithEdgeTable: Xlsx.Workbook = {
      ...edgeTableWb,
      package: Opc.setXml(edgePkg, eSheetPath, {
        ...eSheetXml,
        children: [...eSheetXml.children, el("tableParts", { count: "1" }, [el("tablePart", { "r:id": edgeRelId })])]
      })
    }
    const clampedEdge = Xlsx.insertColumns(wbWithEdgeTable, "E", "A", 1)
    const clampedXml = Opc.getXml(clampedEdge.package, "xl/tables/table1.xml")!
    assert.strictEqual(clampedXml.attributes.ref, "XFD1:XFD2")
    assert.strictEqual(descendants(clampedXml, "tableColumn").length, 1)
    assert.strictEqual(clampedEdge.pipe(Xlsx.cell("E", "XFD1"), Option.getOrThrow).value, "C1")
    assert.strictEqual(clampedEdge.pipe(Xlsx.cell("E", "XFD2"), Option.getOrThrow).value, 1)

    // 3-D sheet-range renames quote full ranges, distinguish range ':' from 3-D ':',
    // and preserve external workbook 3-D references
    const threeDWb = Xlsx.empty.pipe(
      Xlsx.addSheet("Data", [[1]]),
      Xlsx.addSheet("Other", [[2]]),
      Xlsx.addSheet("Last", [[3]]),
      Xlsx.addSheet("Calc", [[]]),
      Xlsx.setCells("Calc", {
        A1: Xlsx.formula("SUM(Data:Last!A1)"),
        A2: Xlsx.formula("SUM(Other:Data!A1)"),
        A3: Xlsx.formula("SUM('Data:Other'!A1)"),
        A4: Xlsx.formula("SUM([1]First:Data!A1)+'[1]First:Data'!A1"),
        A5: Xlsx.formula("SUM(Data!A1:Data!B2)"),
        A6: Xlsx.formula("SUM(Data!$A$1:Data!$B$2)"),
        A7: Xlsx.formula("SUM(INDEX(Data!A:A,2):Data!A10)"),
        A8: Xlsx.formula("Other!A1:Data!B2"),
        A9: Xlsx.formula("Data!A:Data!B"),
        A10: Xlsx.formula("Data!1:Data!2"),
        A11: Xlsx.formula("SUM(A1:Data!B2)")
      })
    )
    const renamedSimple = Xlsx.renameSheet(threeDWb, "Data", "Input")
    assert.strictEqual(renamedSimple.pipe(Xlsx.cell("Calc", "A1"), Option.getOrThrow).formula, "SUM(Input:Last!A1)")
    assert.strictEqual(
      renamedSimple.pipe(Xlsx.cell("Calc", "A4"), Option.getOrThrow).formula,
      "SUM([1]First:Data!A1)+'[1]First:Data'!A1"
    )
    assert.strictEqual(renamedSimple.pipe(Xlsx.cell("Calc", "A5"), Option.getOrThrow).formula, "SUM(Input!A1:Input!B2)")
    assert.strictEqual(
      renamedSimple.pipe(Xlsx.cell("Calc", "A6"), Option.getOrThrow).formula,
      "SUM(Input!$A$1:Input!$B$2)"
    )
    assert.strictEqual(
      renamedSimple.pipe(Xlsx.cell("Calc", "A7"), Option.getOrThrow).formula,
      "SUM(INDEX(Input!A:A,2):Input!A10)"
    )
    assert.strictEqual(renamedSimple.pipe(Xlsx.cell("Calc", "A8"), Option.getOrThrow).formula, "Other!A1:Input!B2")
    assert.strictEqual(renamedSimple.pipe(Xlsx.cell("Calc", "A9"), Option.getOrThrow).formula, "Input!A:Input!B")
    assert.strictEqual(renamedSimple.pipe(Xlsx.cell("Calc", "A10"), Option.getOrThrow).formula, "Input!1:Input!2")
    assert.strictEqual(renamedSimple.pipe(Xlsx.cell("Calc", "A11"), Option.getOrThrow).formula, "SUM(A1:Input!B2)")
    const renamedSpaced = Xlsx.renameSheet(threeDWb, "Data", "New Name")
    assert.strictEqual(
      renamedSpaced.pipe(Xlsx.cell("Calc", "A2"), Option.getOrThrow).formula,
      "SUM('Other:New Name'!A1)"
    )
    assert.strictEqual(
      renamedSpaced.pipe(Xlsx.cell("Calc", "A3"), Option.getOrThrow).formula,
      "SUM('New Name:Other'!A1)"
    )
    assert.strictEqual(
      renamedSpaced.pipe(Xlsx.cell("Calc", "A5"), Option.getOrThrow).formula,
      "SUM('New Name'!A1:'New Name'!B2)"
    )
    assert.strictEqual(
      renamedSpaced.pipe(Xlsx.cell("Calc", "A6"), Option.getOrThrow).formula,
      "SUM('New Name'!$A$1:'New Name'!$B$2)"
    )
    assert.strictEqual(
      renamedSpaced.pipe(Xlsx.cell("Calc", "A7"), Option.getOrThrow).formula,
      "SUM(INDEX('New Name'!A:A,2):'New Name'!A10)"
    )
    assert.strictEqual(renamedSpaced.pipe(Xlsx.cell("Calc", "A8"), Option.getOrThrow).formula, "Other!A1:'New Name'!B2")
    assert.strictEqual(
      renamedSpaced.pipe(Xlsx.cell("Calc", "A9"), Option.getOrThrow).formula,
      "'New Name'!A:'New Name'!B"
    )
    assert.strictEqual(
      renamedSpaced.pipe(Xlsx.cell("Calc", "A10"), Option.getOrThrow).formula,
      "'New Name'!1:'New Name'!2"
    )
    assert.strictEqual(renamedSpaced.pipe(Xlsx.cell("Calc", "A11"), Option.getOrThrow).formula, "SUM(A1:'New Name'!B2)")

    // Out-of-grid 3-letter+digit sheet names (e.g. YTD1, where YTD > XFD) are valid bare sheet prefixes,
    // while leading-zero in-grid names (e.g. A01) must still be quoted.
    const ytdWb = Xlsx.empty.pipe(
      Xlsx.addSheet("YTD1", [[10]]),
      Xlsx.addSheet("Last", [[20]]),
      Xlsx.addSheet("Calc", [[]]),
      Xlsx.setCells("Calc", { A1: Xlsx.formula("SUM(YTD1:Last!A1)"), A2: Xlsx.formula("YTD1!A1") })
    )
    const renamedYtd = Xlsx.renameSheet(ytdWb, "YTD1", "New Data")
    assert.strictEqual(
      renamedYtd.pipe(Xlsx.cell("Calc", "A1"), Option.getOrThrow).formula,
      "SUM('New Data:Last'!A1)"
    )
    const renamedLeadingZero = Xlsx.renameSheet(ytdWb, "YTD1", "A01")
    assert.strictEqual(
      renamedLeadingZero.pipe(Xlsx.cell("Calc", "A1"), Option.getOrThrow).formula,
      "SUM('A01:Last'!A1)"
    )
    assert.strictEqual(renamedLeadingZero.pipe(Xlsx.cell("Calc", "A2"), Option.getOrThrow).formula, "'A01'!A1")

    // Structural shifts handle separately qualified same-sheet range endpoints (unquoted and quoted)
    const sepWb = Xlsx.empty.pipe(
      Xlsx.addSheet("Data", [[1, 2], [3, 4]]),
      Xlsx.addSheet("My Sheet", [[1, 2], [3, 4]]),
      Xlsx.setCells("Data", {
        C1: Xlsx.formula("SUM(A1:Data!B2)"),
        C2: Xlsx.formula("SUM(Data!A1:Data!B2)"),
        C3: Xlsx.formula("SUM(Data!A:Data!B)"),
        C4: Xlsx.formula("SUM('My Sheet'!A1:'My Sheet'!B2)")
      })
    )
    const sepRowIns = Xlsx.insertRows(sepWb, "Data", 1, 1)
    assert.strictEqual(sepRowIns.pipe(Xlsx.cell("Data", "C2"), Option.getOrThrow).formula, "SUM(A2:Data!B3)")
    const sepRowDel = Xlsx.deleteRows(sepWb, "Data", 1, 1)
    assert.strictEqual(sepRowDel.pipe(Xlsx.cell("Data", "C1"), Option.getOrThrow).formula, "SUM(Data!A1:Data!B1)")
    const sepColIns = Xlsx.insertColumns(sepWb, "Data", "A", 1)
    assert.strictEqual(sepColIns.pipe(Xlsx.cell("Data", "D3"), Option.getOrThrow).formula, "SUM(Data!B:Data!C)")
    const sepQuotedDel = Xlsx.deleteRows(sepWb, "My Sheet", 1, 1)
    assert.strictEqual(
      sepQuotedDel.pipe(Xlsx.cell("Data", "C4"), Option.getOrThrow).formula,
      "SUM('My Sheet'!A1:'My Sheet'!B1)"
    )

    // Quoted sheet prefixes and backslash-prefixed defined names are protected during structural edits
    const quotedDefWb = Xlsx.empty.pipe(
      Xlsx.addSheet("Data", [[1]]),
      Xlsx.setCells("Data", {
        B1: Xlsx.formula("SUM('Plan A1 Test'!Budget)+SUM([1]SheetA1!Budget)+\\A1+'Plan A1 Test'!\\A1+A1")
      }),
      Xlsx.insertRows("Data", 1, 1)
    )
    assert.strictEqual(
      quotedDefWb.pipe(Xlsx.cell("Data", "B2"), Option.getOrThrow).formula,
      "SUM('Plan A1 Test'!Budget)+SUM([1]SheetA1!Budget)+\\A1+'Plan A1 Test'!\\A1+A2"
    )

    // Deleting a column inside an autoFilter drops deleted filterColumns and realigns surviving colIds
    const afBase = Xlsx.empty.pipe(
      Xlsx.addSheet("AF", [["H1", "H2", "H3"], [1, 2, 3]])
    )
    const afSheetPath = Opc.related(afBase.package, afBase.main, "worksheet")[0]!
    const afSheetXml = Opc.getXml(afBase.package, afSheetPath)!
    const afEl = el("autoFilter", { ref: "A1:C2" }, [
      el("filterColumn", { colId: "0" }),
      el("filterColumn", { colId: "1" }),
      el("filterColumn", { colId: "2" })
    ])
    const afWb: Xlsx.Workbook = {
      ...afBase,
      package: Opc.setXml(afBase.package, afSheetPath, {
        ...afSheetXml,
        children: [...afSheetXml.children, afEl]
      })
    }
    const afterAfDel = Xlsx.deleteColumns(afWb, "AF", "B", 1)
    const nextAfEl = descendants(Opc.getXml(afterAfDel.package, afSheetPath)!, "autoFilter")[0]!
    assert.strictEqual(nextAfEl.attributes.ref, "A1:B2")
    assert.deepStrictEqual(
      descendants(nextAfEl, "filterColumn").map((fc) => fc.attributes.colId),
      ["0", "1"]
    )

    // Sibling worksheet <sortState> and table <sortState> + <calculatedColumnFormula> shift on structural edits
    const sortBase = Xlsx.empty.pipe(
      Xlsx.addSheet("Sort", [["H1", "H2", "H3", "H4"], [1, 2, 3, 4], [5, 6, 7, 8]])
    )
    const sortPath = Opc.related(sortBase.package, sortBase.main, "worksheet")[0]!
    const sortSheetXml = Opc.getXml(sortBase.package, sortPath)!
    const tblWithSortAndCalc = el("table", { id: "1", name: "T1", displayName: "T1", ref: "A1:B3" }, [
      el("autoFilter", { ref: "A1:B3" }),
      el("sortState", { ref: "A2:B3" }, [el("sortCondition", { ref: "A2:A3" })]),
      el("tableColumns", { count: "2" }, [
        el("tableColumn", { id: "1", name: "H1" }),
        el("tableColumn", { id: "2", name: "H2" }, [el("calculatedColumnFormula", {}, ["A2*2"])])
      ])
    ])
    const sortPkgWithTbl = Opc.addPart(sortBase.package, sortPath, {
      path: "xl/tables/table1.xml",
      type: "table",
      contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
      xml: tblWithSortAndCalc
    })
    const sortTblRelId = Opc.relationships(sortPkgWithTbl, sortPath).find((r) => r.type === "table")!.id
    const sortWb: Xlsx.Workbook = {
      ...sortBase,
      package: Opc.setXml(sortPkgWithTbl, sortPath, {
        ...sortSheetXml,
        children: [
          ...sortSheetXml.children,
          el("sortState", { ref: "A2:D3" }, [el("sortCondition", { ref: "C2:C3" })]),
          el("tableParts", { count: "1" }, [el("tablePart", { "r:id": sortTblRelId })])
        ]
      })
    }
    const sortAfterIns = Xlsx.insertColumns(sortWb, "Sort", "A", 1)
    const shiftedSheetSort = descendants(Opc.getXml(sortAfterIns.package, sortPath)!, "sortState")[0]!
    assert.strictEqual(shiftedSheetSort.attributes.ref, "B2:E3")
    assert.strictEqual(descendants(shiftedSheetSort, "sortCondition")[0]?.attributes.ref, "D2:D3")
    const shiftedTblXml = Opc.getXml(sortAfterIns.package, "xl/tables/table1.xml")!
    assert.strictEqual(descendants(shiftedTblXml, "sortState")[0]?.attributes.ref, "B2:C3")
    assert.strictEqual(descendants(shiftedTblXml, "sortCondition")[0]?.attributes.ref, "B2:B3")
    assert.strictEqual(ownText(descendants(shiftedTblXml, "calculatedColumnFormula")[0]!), "B2*2")
    const sortAfterDelKey = Xlsx.deleteColumns(sortWb, "Sort", "C", 1)
    assert.strictEqual(descendants(Opc.getXml(sortAfterDelKey.package, sortPath)!, "sortState").length, 0)

    // Deleting every cell of an extLst x14:dataValidation prunes the rule and empty container cleanly
    const extWb = Xlsx.empty.pipe(Xlsx.addSheet("Check", [["h"], ["v1"], ["v2"]]))
    const extSheetPath = Opc.related(extWb.package, extWb.main, "worksheet")[0]!
    const extSheetXml = Opc.getXml(extWb.package, extSheetPath)!
    const withOneExtVal: Xlsx.Workbook = {
      ...extWb,
      package: Opc.setXml(extWb.package, extSheetPath, {
        ...extSheetXml,
        children: [
          ...extSheetXml.children,
          el("extLst", {}, [
            el("ext", { uri: "{CCE6A55A-97BC-4b89-ADB6-D9C93CAAB3DF}" }, [
              el("x14:dataValidations", { count: "1" }, [
                el("x14:dataValidation", { type: "list" }, [
                  el("x14:formula1", {}, [el("xm:f", {}, ["Check!$A$2:$A$3"])]),
                  el("xm:sqref", {}, ["B2"])
                ])
              ])
            ])
          ])
        ]
      })
    }
    const prunedExt = Xlsx.deleteRows(withOneExtVal, "Check", 2, 1)
    assert.strictEqual(descendants(Opc.getXml(prunedExt.package, extSheetPath)!, "extLst").length, 0)

    const withTwoExtVals: Xlsx.Workbook = {
      ...extWb,
      package: Opc.setXml(extWb.package, extSheetPath, {
        ...extSheetXml,
        children: [
          ...extSheetXml.children,
          el("extLst", {}, [
            el("ext", { uri: "{CCE6A55A-97BC-4b89-ADB6-D9C93CAAB3DF}" }, [
              el("x14:dataValidations", { count: "2" }, [
                el("x14:dataValidation", { type: "list" }, [el("xm:sqref", {}, ["B2"])]),
                el("x14:dataValidation", { type: "list" }, [el("xm:sqref", {}, ["B3"])])
              ])
            ])
          ])
        ]
      })
    }
    const partialExt = Xlsx.deleteRows(withTwoExtVals, "Check", 2, 1)
    const partialSheetXml = Opc.getXml(partialExt.package, extSheetPath)!
    const dvalsContainer = descendants(partialSheetXml, "x14:dataValidations")[0]!
    assert.strictEqual(dvalsContainer.attributes.count, "1")
    assert.deepStrictEqual(descendants(partialSheetXml, "xm:sqref").map(ownText), ["B2"])
  })

  it.effect("invalidates calcChain on formula deletion, updates table totals and internal hyperlinks, and validates grid counts", () =>
    Effect.gen(function*() {
      // Deleting all formula rows removes stale xl/calcChain.xml
      const foreignBytes = yield* fixture("foreign.xlsx")
      const foreignWb = yield* Xlsx.decode(foreignBytes)
      assert.isTrue(foreignWb.package.parts.has("xl/calcChain.xml"))
      const clearedForeign = Xlsx.deleteRows(foreignWb, "Sales", 2, 999)
      assert.isFalse(clearedForeign.package.parts.has("xl/calcChain.xml"))

      // Deleting a table's totals row clears totals metadata; deleting all data rows unlinks the table
      const totBase = Xlsx.empty.pipe(Xlsx.addSheet("Tot", [["H"], [1], [2], [3]]))
      const totPath = Opc.related(totBase.package, totBase.main, "worksheet")[0]!
      const totSheetXml = Opc.getXml(totBase.package, totPath)!
      const totTableXml = el(
        "table",
        { id: "1", name: "TotTbl", displayName: "TotTbl", ref: "A1:A4", totalsRowCount: "1" },
        [
          el("autoFilter", { ref: "A1:A3" }),
          el("tableColumns", { count: "1" }, [
            el("tableColumn", { id: "1", name: "H", totalsRowFunction: "sum" }, [
              el("totalsRowFormula", {}, ["SUBTOTAL(109,[H])"])
            ])
          ])
        ]
      )
      const totPkg = Opc.addPart(totBase.package, totPath, {
        path: "xl/tables/table1.xml",
        type: "table",
        contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
        xml: totTableXml
      })
      const totRelId = Opc.relationships(totPkg, totPath).find((r) => r.type === "table")!.id
      const totWb: Xlsx.Workbook = {
        ...totBase,
        package: Opc.setXml(totPkg, totPath, {
          ...totSheetXml,
          children: [...totSheetXml.children, el("tableParts", { count: "1" }, [el("tablePart", { "r:id": totRelId })])]
        })
      }
      // Inserting a row immediately before the totals row expands both table ref and its autoFilter data range
      const afterInsBeforeTotals = Xlsx.insertRows(totWb, "Tot", 4, 1)
      const insTotTbl = Opc.getXml(afterInsBeforeTotals.package, "xl/tables/table1.xml")!
      assert.strictEqual(insTotTbl.attributes.ref, "A1:A5")
      assert.strictEqual(descendants(insTotTbl, "autoFilter")[0]?.attributes.ref, "A1:A4")
      const afterDelTotals = Xlsx.deleteRows(totWb, "Tot", 4, 1)
      const nextTotTbl = Opc.getXml(afterDelTotals.package, "xl/tables/table1.xml")!
      assert.strictEqual(nextTotTbl.attributes.ref, "A1:A3")
      assert.isUndefined(nextTotTbl.attributes.totalsRowCount)
      assert.isUndefined(descendants(nextTotTbl, "tableColumn")[0]?.attributes.totalsRowFunction)
      assert.strictEqual(descendants(nextTotTbl, "totalsRowFormula").length, 0)
      const afterDelAllData = Xlsx.deleteRows(totWb, "Tot", 2, 2)
      assert.isUndefined(Opc.getXml(afterDelAllData.package, "xl/tables/table1.xml"))

      // Internal hyperlink locations rewrite across renameSheet and structural edits while external links stay untouched
      const navBase = Xlsx.empty.pipe(
        Xlsx.addSheet("T", [["H"], [1]]),
        Xlsx.addSheet("Nav", [["Jump", "Ext"]]),
        Xlsx.setHyperlink("Nav", "B1", "https://example.com")
      )
      const navPath = Opc.related(navBase.package, navBase.main, "worksheet")[1]!
      const navXml = Opc.getXml(navBase.package, navPath)!
      const navHl = descendants(navXml, "hyperlinks")[0]!
      const navWithInternal: Xlsx.Workbook = {
        ...navBase,
        package: Opc.setXml(navBase.package, navPath, {
          ...navXml,
          children: navXml.children.map((ch) =>
            typeof ch !== "string" && ch.name === "hyperlinks"
              ? { ...navHl, children: [...navHl.children, el("hyperlink", { ref: "A1", location: "'T'!A2" })] }
              : ch
          )
        })
      }
      const navAfterRename = Xlsx.renameSheet(navWithInternal, "T", "New")
      const renamedLinks = descendants(Opc.getXml(navAfterRename.package, navPath)!, "hyperlink")
      assert.strictEqual(renamedLinks.find((h) => h.attributes.ref === "A1")?.attributes.location, "New!A2")
      assert.isDefined(renamedLinks.find((h) => h.attributes.ref === "B1")?.attributes["r:id"])
      const navAfterIns = Xlsx.insertRows(navWithInternal, "T", 2, 1)
      const shiftedLinks = descendants(Opc.getXml(navAfterIns.package, navPath)!, "hyperlink")
      assert.strictEqual(shiftedLinks.find((h) => h.attributes.ref === "A1")?.attributes.location, "'T'!A3")

      // Removing a sheet invalidates xl/calcChain.xml and rewrites references to the removed sheet to #REF!
      const removedForeign = foreignWb.pipe(Xlsx.addSheet("Keep", [["ok"]]), Xlsx.removeSheet("Sales"))
      assert.isFalse(removedForeign.package.parts.has("xl/calcChain.xml"))
      const refBase = Xlsx.empty.pipe(
        Xlsx.addSheet("Data", [[10, 20], [30, 40]]),
        Xlsx.addSheet("Mid", [[5]]),
        Xlsx.addSheet("Last", [[6]]),
        Xlsx.addSheet("Summary", [[]]),
        Xlsx.setCells("Summary", {
          A1: Xlsx.formula("Data!A1+SUM(Data!A1:Data!B2)"),
          A2: Xlsx.formula("SUM(Other!A1:Data!B2)+SUM(A1:Data!B2)"),
          A3: Xlsx.formula("SUM(Data:Last!A1)+SUM('Data:Last'!A1)"),
          A4: Xlsx.formula("SUM([1]Data!A1)+\"Data!A1\""),
          A5: Xlsx.formula("SUM(Data!$A$1 (Data!$A$1:$B$2))"),
          A6: Xlsx.formula("Data!#REF!+'Data'!#REF!")
        })
      )
      const refMain = Opc.getXml(refBase.package, refBase.main)!
      const refWithDn: Xlsx.Workbook = {
        ...refBase,
        package: Opc.setXml(refBase.package, refBase.main, {
          ...refMain,
          children: [
            ...refMain.children,
            el("definedNames", {}, [
              el("definedName", { name: "GlobalData" }, ["Data!$A$1:$B$2"]),
              el("definedName", { name: "GlobalRefErr" }, ["Data!#REF!"]),
              el("definedName", { name: "GlobalOther" }, ["Mid!$A$1"])
            ])
          ]
        })
      }
      const afterRemoveData = Xlsx.removeSheet(refWithDn, "Data")
      assert.strictEqual(
        afterRemoveData.pipe(Xlsx.cell("Summary", "A1"), Option.getOrThrow).formula,
        "#REF!+SUM(#REF!)"
      )
      assert.strictEqual(
        afterRemoveData.pipe(Xlsx.cell("Summary", "A2"), Option.getOrThrow).formula,
        "SUM(Other!A1:#REF!)+SUM(A1:#REF!)"
      )
      assert.strictEqual(
        afterRemoveData.pipe(Xlsx.cell("Summary", "A3"), Option.getOrThrow).formula,
        "SUM(Mid:Last!A1)+SUM(Mid:Last!A1)"
      )
      assert.strictEqual(
        afterRemoveData.pipe(Xlsx.cell("Summary", "A4"), Option.getOrThrow).formula,
        "SUM([1]Data!A1)+\"Data!A1\""
      )
      assert.strictEqual(
        afterRemoveData.pipe(Xlsx.cell("Summary", "A5"), Option.getOrThrow).formula,
        "SUM(#REF! (#REF!))"
      )
      assert.strictEqual(
        afterRemoveData.pipe(Xlsx.cell("Summary", "A6"), Option.getOrThrow).formula,
        "#REF!+#REF!"
      )
      const remainingDns = descendants(Opc.getXml(afterRemoveData.package, afterRemoveData.main)!, "definedName")
      assert.strictEqual(ownText(remainingDns.find((d) => d.attributes.name === "GlobalData")!), "#REF!")
      assert.strictEqual(ownText(remainingDns.find((d) => d.attributes.name === "GlobalRefErr")!), "#REF!")
      assert.strictEqual(ownText(remainingDns.find((d) => d.attributes.name === "GlobalOther")!), "Mid!$A$1")
      // Structural shifts also handle space-intersection references before '(' (both sheet-qualified and bare)
      // and whitespace around range ':' operators
      const interShifted = refBase.pipe(
        Xlsx.setCells("Data", {
          C1: Xlsx.formula("SUM(A1 (A1:A2))"),
          D1: Xlsx.formula("SUM(A1 : A3)")
        }),
        Xlsx.insertRows("Data", 1, 1)
      )
      assert.strictEqual(
        interShifted.pipe(Xlsx.cell("Summary", "A5"), Option.getOrThrow).formula,
        "SUM(Data!$A$2 (Data!$A$2:$B$3))"
      )
      assert.strictEqual(
        interShifted.pipe(Xlsx.cell("Data", "C2"), Option.getOrThrow).formula,
        "SUM(A2 (A2:A3))"
      )
      assert.strictEqual(
        interShifted.pipe(Xlsx.cell("Data", "D2"), Option.getOrThrow).formula,
        "SUM(A2 : A4)"
      )
      const spacedRangeDel = refBase.pipe(
        Xlsx.setCells("Data", { D2: Xlsx.formula("SUM(A1 : A3)") }),
        Xlsx.deleteRows("Data", 1, 1)
      )
      assert.strictEqual(
        spacedRangeDel.pipe(Xlsx.cell("Data", "D1"), Option.getOrThrow).formula,
        "SUM(A1 : A2)"
      )

      // Partial setColumns updates preserve existing column width, customWidth, style, and visibility
      const styledColsWb = Xlsx.empty.pipe(
        Xlsx.addSheet("Cols", [["A", "B"]]),
        Xlsx.setColumns("Cols", { A: 28 }),
        Xlsx.setColumns("Cols", { A: { hidden: true } }),
        Xlsx.setColumns("Cols", { A: { hidden: false } })
      )
      const colsPath = Opc.related(styledColsWb.package, styledColsWb.main, "worksheet")[0]!
      const colA = descendants(Opc.getXml(styledColsWb.package, colsPath)!, "col").find(
        (c) => c.attributes.min === "1"
      )!
      assert.strictEqual(colA.attributes.width, "28")
      assert.strictEqual(colA.attributes.customWidth, "1")
      assert.isUndefined(colA.attributes.hidden)

      // Replacing or deleting an external hyperlink prunes superseded external relationships
      const replacedLinkWb = Xlsx.empty.pipe(
        Xlsx.addSheet("Links", [["A", "B"]]),
        Xlsx.setHyperlink("Links", "A1", "https://old.example.com"),
        Xlsx.setHyperlink("Links", "A1", "https://new.example.com")
      )
      const linksPath = Opc.related(replacedLinkWb.package, replacedLinkWb.main, "worksheet")[0]!
      const extUrlsAfterReplace = Arr.map(Opc.externalRelationships(replacedLinkWb.package, linksPath), (r) => r.path)
      assert.deepStrictEqual(extUrlsAfterReplace, ["https://new.example.com"])
      const deletedLinkWb = Xlsx.deleteRows(replacedLinkWb, "Links", 1, 1)
      assert.deepStrictEqual(Opc.externalRelationships(deletedLinkWb.package, linksPath), [])

      // Non-finite structural edit counts throw cleanly instead of hanging
      assert.throws(() => Xlsx.insertColumns(totWb, "Tot", "A", Number.POSITIVE_INFINITY))
      assert.throws(() => Xlsx.insertRows(totWb, "Tot", 1, Number.NaN))

      // freezePanes validates finite integer bounds and never hangs on Infinity/NaN
      const paneWb = Xlsx.empty.pipe(Xlsx.addSheet("Panes", [[1]]))
      assert.throws(() => Xlsx.freezePanes(paneWb, "Panes", { columns: Number.POSITIVE_INFINITY }))
      assert.throws(() => Xlsx.freezePanes(paneWb, "Panes", { rows: Number.NaN, columns: 1 }))
      assert.throws(() => Xlsx.freezePanes(paneWb, "Panes", { rows: -1 }))
      assert.throws(() => Xlsx.freezePanes(paneWb, "Panes", { columns: 1.5 }))
      assert.throws(() => Xlsx.freezePanes(paneWb, "Panes", { rows: 1_048_576 }))
      assert.throws(() => Xlsx.freezePanes(paneWb, "Panes", { columns: 16_384 }))
      const maxFrozen = Xlsx.freezePanes(paneWb, "Panes", { rows: 1_048_575, columns: 16_383 })
      const maxFrozenPane = descendants(
        Opc.getXml(maxFrozen.package, Opc.related(maxFrozen.package, maxFrozen.main, "worksheet")[0]!)!,
        "pane"
      )[0]!
      assert.strictEqual(maxFrozenPane.attributes.topLeftCell, "XFD1048576")

      // mergeCells preserves exact-duplicate idempotence, rejects overlapping rectangles, and tolerates malformed file refs
      const mergeBase = Xlsx.empty.pipe(
        Xlsx.addSheet("MergeCheck", [[1]]),
        Xlsx.mergeCells("MergeCheck", "A1:B2"),
        Xlsx.mergeCells("MergeCheck", "B2:A1"),
        Xlsx.mergeCells("MergeCheck", "C1:D2")
      )
      assert.deepStrictEqual(Xlsx.mergedCells(mergeBase, "MergeCheck"), ["A1:B2", "C1:D2"])
      assert.throws(() => Xlsx.mergeCells(mergeBase, "MergeCheck", "B2:C3"))
      const mergeSheetPath = Opc.related(mergeBase.package, mergeBase.main, "worksheet")[0]!
      const mergeSheetXml = Opc.getXml(mergeBase.package, mergeSheetPath)!
      const withMalformedMerge: Xlsx.Workbook = {
        ...mergeBase,
        package: Opc.setXml(mergeBase.package, mergeSheetPath, {
          ...mergeSheetXml,
          children: mergeSheetXml.children.map((c) =>
            typeof c !== "string" && c.name === "mergeCells"
              ? { ...c, children: [el("mergeCell", {}), ...c.children] }
              : c
          )
        })
      }
      const afterMalformedMerge = Xlsx.mergeCells(withMalformedMerge, "MergeCheck", "E1:F2")
      assert.include(Xlsx.mergedCells(afterMalformedMerge, "MergeCheck"), "E1:F2")

      // readRows handles out-of-order <row r> attributes and rejects out-of-bounds row indices with OfficeError
      const oooBase = Xlsx.empty.pipe(Xlsx.addSheet("OOO", [[1]]))
      const oooPath = Opc.related(oooBase.package, oooBase.main, "worksheet")[0]!
      const oooXml = Opc.getXml(oooBase.package, oooPath)!
      const patchSheetData = (rowsXml: ReadonlyArray<ReturnType<typeof el>>): Xlsx.Workbook => ({
        ...oooBase,
        package: Opc.setXml(oooBase.package, oooPath, {
          ...oooXml,
          children: oooXml.children.map((c) =>
            typeof c !== "string" && c.name === "sheetData" ? el("sheetData", {}, rowsXml) : c
          )
        })
      })
      const oooWb = patchSheetData([
        el("row", { r: "5" }, [el("c", { r: "A5" }, [el("v", {}, ["50"])])]),
        el("row", { r: "2" }, [el("c", { r: "A2" }, [el("v", {}, ["20"])])])
      ])
      assert.deepStrictEqual(Xlsx.rows(oooWb, "OOO"), [[], [20], [], [], [50]])
      const oooAppended = Xlsx.appendRows(oooWb, "OOO", [[99]])
      assert.deepStrictEqual(Xlsx.rows(oooAppended, "OOO"), [[], [20], [], [], [50], [99]])
      const badRowWb = patchSheetData([
        el("row", { r: "5000000000" }, [el("c", { r: "A1" }, [el("v", {}, ["1"])])])
      ])
      assert.throws(() => Xlsx.rows(badRowWb, "OOO"))
      const badCsvRes = yield* badRowWb.pipe(Xlsx.toCsv("OOO"), Effect.result)
      assert.isTrue(Result.isFailure(badCsvRes))
      if (Result.isFailure(badCsvRes)) assert.isTrue(Schema.is(OfficeError)(badCsvRes.failure))

      // Xlsx.records preserves __proto__ header values as own properties
      const protoXlsx = Xlsx.empty.pipe(Xlsx.addSheet("ProtoKey", [["__proto__"], ["abc"]]))
      const protoXlsxRecs = yield* Xlsx.records(protoXlsx, "ProtoKey", Schema.Record(Schema.String, Schema.String))
      assert.strictEqual(protoXlsxRecs.length, 1)
      assert.strictEqual(protoXlsxRecs[0]!["__proto__"], "abc")

      // Sparse XFD-only rows fail fast in readRows and Xlsx.toCsv (typed OfficeError), while ordinary tall sparse CSV exports succeed
      const xfdBombWb = patchSheetData(
        Arr.makeBy(32, (i) => el("row", { r: String(i + 1) }, [el("c", { r: `XFD${i + 1}` }, [el("v", {}, ["1"])])]))
      )
      assert.throws(() => Xlsx.rows(xfdBombWb, "OOO"))
      const xfdCsvRes = yield* xfdBombWb.pipe(Xlsx.toCsv("OOO"), Effect.result)
      assert.isTrue(Result.isFailure(xfdCsvRes))
      if (Result.isFailure(xfdCsvRes)) assert.isTrue(Schema.is(OfficeError)(xfdCsvRes.failure))

      const tallSparseWb = Xlsx.empty.pipe(
        Xlsx.addSheet("Tall", [["id", "note", "error"], ...Arr.makeBy(260_000, (i) => [i])])
      )
      const tallCsv = yield* tallSparseWb.pipe(Xlsx.toCsv("Tall"))
      assert.isTrue(tallCsv.startsWith("id,note,error\r\n0,,\r\n"))

      // Out-of-order rows select the lowest logical index as header and decode records in ascending row order
      const NameSchema = Schema.Struct({ name: Schema.String })
      const oooRecWb = patchSheetData([
        el("row", { r: "3" }, [el("c", { r: "A3", t: "inlineStr" }, [el("is", {}, [el("t", {}, ["Carol"])])])]),
        el("row", { r: "2" }, [el("c", { r: "A2", t: "inlineStr" }, [el("is", {}, [el("t", {}, ["Bob"])])])]),
        el("row", { r: "1" }, [el("c", { r: "A1", t: "inlineStr" }, [el("is", {}, [el("t", {}, ["name"])])])])
      ])
      const oooDecoded = yield* Xlsx.records(oooRecWb, "OOO", NameSchema)
      assert.deepStrictEqual(oooDecoded, [{ name: "Bob" }, { name: "Carol" }])
      const oooRecAppended = yield* Xlsx.appendRecords(oooRecWb, "OOO", NameSchema, [{ name: "Ada" }])
      const oooAfterAppend = yield* Xlsx.records(oooRecAppended, "OOO", NameSchema)
      assert.deepStrictEqual(oooAfterAppend, [{ name: "Bob" }, { name: "Carol" }, { name: "Ada" }])

      // Xlsx.records and Xlsx.appendRecords surface invalid addresses and 1,048,576-row overflow as typed OfficeError
      const badHeaderWb = patchSheetData([
        el("row", { r: "1" }, [el("c", { r: "XFE1", t: "inlineStr" }, [el("is", {}, [el("t", {}, ["name"])])])])
      ])
      const badHeaderRes = yield* badHeaderWb.pipe(Xlsx.records("OOO", NameSchema), Effect.result)
      assert.isTrue(Result.isFailure(badHeaderRes))
      if (Result.isFailure(badHeaderRes)) assert.isTrue(Schema.is(OfficeError)(badHeaderRes.failure))

      const maxRowWb = patchSheetData([
        el("row", { r: "1" }, [el("c", { r: "A1", t: "inlineStr" }, [el("is", {}, [el("t", {}, ["name"])])])]),
        el("row", { r: "1048576" }, [
          el("c", { r: "A1048576", t: "inlineStr" }, [el("is", {}, [el("t", {}, ["End"])])])
        ])
      ])
      const maxRowAppendRes = yield* maxRowWb.pipe(
        Xlsx.appendRecords("OOO", NameSchema, [{ name: "Overflow" }]),
        Effect.result
      )
      assert.isTrue(Result.isFailure(maxRowAppendRes))
      if (Result.isFailure(maxRowAppendRes)) assert.isTrue(Schema.is(OfficeError)(maxRowAppendRes.failure))

      // Malformed <row r="invalid"> fails in Xlsx.records with typed OfficeError instead of silently dropping rows
      const invalidRowAttrWb = patchSheetData([
        el("row", { r: "1" }, [el("c", { r: "A1", t: "inlineStr" }, [el("is", {}, [el("t", {}, ["name"])])])]),
        el("row", { r: "invalid" }, [el("c", { r: "A2", t: "inlineStr" }, [el("is", {}, [el("t", {}, ["Bob"])])])])
      ])
      const invalidRowRes = yield* invalidRowAttrWb.pipe(Xlsx.records("OOO", NameSchema), Effect.result)
      assert.isTrue(Result.isFailure(invalidRowRes))
      if (Result.isFailure(invalidRowRes)) assert.isTrue(Schema.is(OfficeError)(invalidRowRes.failure))

      // Ordinary tables with blank interior columns and wide vertical row gaps still read cleanly via Xlsx.rows
      const blankColsWb = Xlsx.empty.pipe(
        Xlsx.addSheet(
          "BlankCols",
          Arr.makeBy(30_000, (i) => [i, ...Arr.makeBy(20, () => null), "x"])
        )
      )
      const blankColsRows = Xlsx.rows(blankColsWb, "BlankCols")
      assert.strictEqual(blankColsRows.length, 30_000)
      assert.strictEqual(blankColsRows[29_999]?.[21], "x")

      const gapRowWb = patchSheetData([
        el("row", { r: "1" }, [el("c", { r: "A1", t: "inlineStr" }, [el("is", {}, [el("t", {}, ["Header"])])])]),
        el("row", { r: "100005" }, [el("c", { r: "A100005" }, [el("v", {}, ["42"])])])
      ])
      const gapRowRead = Xlsx.rows(gapRowWb, "OOO")
      assert.strictEqual(gapRowRead.length, 100_005)
      assert.deepStrictEqual(gapRowRead[100_004], [42])

      // Conditional formatting priorities never collide after deleting an earlier rule
      const cfPrioWb = Xlsx.empty.pipe(
        Xlsx.addSheet("CFP", [[1], [2]]),
        Xlsx.addConditionalFormat("CFP", { range: "A1", type: "dataBar", color: "FF0000" }),
        Xlsx.addConditionalFormat("CFP", { range: "A2", type: "dataBar", color: "00FF00" }),
        Xlsx.deleteRows("CFP", 1),
        Xlsx.addConditionalFormat("CFP", { range: "A1", type: "dataBar", color: "0000FF" })
      )
      const cfPrioPath = Opc.related(cfPrioWb.package, cfPrioWb.main, "worksheet")[0]!
      const cfPrioValues = Arr.map(
        descendants(Opc.getXml(cfPrioWb.package, cfPrioPath)!, "cfRule"),
        (r) => r.attributes.priority
      )
      assert.deepStrictEqual(cfPrioValues, ["2", "3"])

      // Formula-valued <cfvo type="formula" val="..."/> shifts on row insertion and rewrites on sheet rename
      const cfvoBase = Xlsx.empty.pipe(Xlsx.addSheet("S", [[1], [2]]), Xlsx.addSheet("Other", [[3]]))
      const cfvoSPath = Opc.related(cfvoBase.package, cfvoBase.main, "worksheet")[0]!
      const cfvoOtherPath = Opc.related(cfvoBase.package, cfvoBase.main, "worksheet")[1]!
      const cfvoSXml = Opc.getXml(cfvoBase.package, cfvoSPath)!
      const cfvoOtherXml = Opc.getXml(cfvoBase.package, cfvoOtherPath)!
      const cfvoWb: Xlsx.Workbook = {
        ...cfvoBase,
        package: Opc.setXml(
          Opc.setXml(cfvoBase.package, cfvoSPath, {
            ...cfvoSXml,
            children: [
              ...cfvoSXml.children,
              el("conditionalFormatting", { sqref: "A1" }, [
                el("cfRule", { type: "dataBar", priority: "1" }, [
                  el("dataBar", {}, [
                    el("cfvo", { type: "formula", val: "$A$1" }),
                    el("cfvo", { type: "num", val: "$A$2" }),
                    el("color", { rgb: "FFFF0000" })
                  ])
                ])
              ])
            ]
          }),
          cfvoOtherPath,
          {
            ...cfvoOtherXml,
            children: [
              ...cfvoOtherXml.children,
              el("conditionalFormatting", { sqref: "A1" }, [
                el("cfRule", { type: "dataBar", priority: "1" }, [
                  el("dataBar", {}, [
                    el("cfvo", { type: "formula", val: "S!$A$1" }),
                    el("cfvo", { type: "percent", val: "S!$A$2" }),
                    el("color", { rgb: "FF00FF00" })
                  ])
                ])
              ])
            ]
          }
        )
      }
      const cfvoShifted = cfvoWb.pipe(Xlsx.insertRows("S", 1), Xlsx.renameSheet("S", "S2"))
      assert.strictEqual(
        descendants(Opc.getXml(cfvoShifted.package, cfvoSPath)!, "cfvo")[0]?.attributes.val,
        "$A$2"
      )
      assert.strictEqual(
        descendants(Opc.getXml(cfvoShifted.package, cfvoSPath)!, "cfvo")[1]?.attributes.val,
        "$A$3"
      )
      assert.strictEqual(
        descendants(Opc.getXml(cfvoShifted.package, cfvoOtherPath)!, "cfvo")[0]?.attributes.val,
        "'S2'!$A$2"
      )
      assert.strictEqual(
        descendants(Opc.getXml(cfvoShifted.package, cfvoOtherPath)!, "cfvo")[1]?.attributes.val,
        "'S2'!$A$3"
      )

      // Inline list validation escapes quotes, preserves container attributes, and rejects commas/newlines/empty/>255 chars
      const dvWb = Xlsx.empty.pipe(
        Xlsx.addSheet("DV", [[1]]),
        Xlsx.addDataValidation("DV", { range: "B1", type: "list", values: ["a\"b", "ok"] })
      )
      const dvPath = Opc.related(dvWb.package, dvWb.main, "worksheet")[0]!
      assert.strictEqual(
        ownText(descendants(Opc.getXml(dvWb.package, dvPath)!, "formula1")[0]!),
        "\"a\"\"b,ok\""
      )
      const dvSheetXml = Opc.getXml(dvWb.package, dvPath)!
      const dvWithAttrs: Xlsx.Workbook = {
        ...dvWb,
        package: Opc.setXml(dvWb.package, dvPath, {
          ...dvSheetXml,
          children: dvSheetXml.children.map((ch) =>
            typeof ch !== "string" && ch.name === "dataValidations"
              ? { ...ch, attributes: { ...ch.attributes, disablePrompts: "1", xWindow: "42" } }
              : ch
          )
        })
      }
      const dvAdded = Xlsx.addDataValidation(dvWithAttrs, "DV", { range: "B3", type: "list", values: ["yes", "no"] })
      const dvContainer = descendants(Opc.getXml(dvAdded.package, dvPath)!, "dataValidations")[0]!
      assert.strictEqual(dvContainer.attributes.disablePrompts, "1")
      assert.strictEqual(dvContainer.attributes.xWindow, "42")
      assert.strictEqual(dvContainer.attributes.count, "2")
      assert.throws(() => Xlsx.addDataValidation(dvWb, "DV", { range: "B2", type: "list", values: ["c,d"] }))
      assert.throws(() => Xlsx.addDataValidation(dvWb, "DV", { range: "B2", type: "list", values: ["a\nb"] }))
      assert.throws(() => Xlsx.addDataValidation(dvWb, "DV", { range: "B2", type: "list", values: [] }))
      assert.throws(() =>
        Xlsx.addDataValidation(dvWb, "DV", {
          range: "B2",
          type: "list",
          values: Arr.makeBy(60, (i) => `item${i}`)
        })
      )

      // removeSheet rejects removing the last visible sheet when other sheets are hidden or veryHidden
      const visHiddenBase = Xlsx.empty.pipe(
        Xlsx.addSheet("Visible", [[1]]),
        Xlsx.addSheet("Hidden", [[2]]),
        Xlsx.addSheet("VeryHidden", [[3]])
      )
      const wbRoot = Opc.getXml(visHiddenBase.package, visHiddenBase.main)!
      const markHidden = (node: typeof wbRoot): typeof wbRoot =>
        node.name === "sheet" && (node.attributes.name === "Hidden" || node.attributes.name === "VeryHidden")
          ? {
            ...node,
            attributes: {
              ...node.attributes,
              state: node.attributes.name === "Hidden" ? "hidden" : "veryHidden"
            }
          }
          : { ...node, children: node.children.map((c) => typeof c === "string" ? c : markHidden(c)) }
      const visHiddenWb: Xlsx.Workbook = {
        ...visHiddenBase,
        package: Opc.setXml(visHiddenBase.package, visHiddenBase.main, markHidden(wbRoot))
      }
      assert.throws(() => Xlsx.removeSheet(visHiddenWb, "Visible"))
      // Removing a hidden sheet still succeeds because a visible sheet remains
      const afterRemoveHidden = Xlsx.removeSheet(visHiddenWb, "Hidden")
      assert.deepStrictEqual(Xlsx.sheetNames(afterRemoveHidden), ["Visible", "VeryHidden"])

      // Removing sheet 0 when sheet 1 is hidden updates implicit activeTab (omitted or missing bookViews) to visible sheet 2
      const impTabBase = Xlsx.empty.pipe(
        Xlsx.addSheet("A", [[1]]),
        Xlsx.addSheet("B", [[2]]),
        Xlsx.addSheet("C", [[3]])
      )
      const impWbRoot = Opc.getXml(impTabBase.package, impTabBase.main)!
      const hideB = (node: typeof impWbRoot): typeof impWbRoot =>
        node.name === "sheet" && node.attributes.name === "B"
          ? { ...node, attributes: { ...node.attributes, state: "hidden" } }
          : { ...node, children: node.children.map((c) => typeof c === "string" ? c : hideB(c)) }
      const impNoViews: Xlsx.Workbook = {
        ...impTabBase,
        package: Opc.setXml(impTabBase.package, impTabBase.main, hideB(impWbRoot))
      }
      const removedNoViews = Xlsx.removeSheet(impNoViews, "A")
      const bvNoViews = descendants(Opc.getXml(removedNoViews.package, removedNoViews.main)!, "workbookView")
      assert.strictEqual(bvNoViews[0]?.attributes.activeTab, "1")
      const impOmittedAttrRoot = hideB(impWbRoot)
      const impWithOmittedAttr: Xlsx.Workbook = {
        ...impTabBase,
        package: Opc.setXml(impTabBase.package, impTabBase.main, {
          ...impOmittedAttrRoot,
          children: [el("bookViews", {}, [el("workbookView", { xWindow: "0" })]), ...impOmittedAttrRoot.children]
        })
      }
      const removedOmittedAttr = Xlsx.removeSheet(impWithOmittedAttr, "A")
      const bvOmitted = descendants(Opc.getXml(removedOmittedAttr.package, removedOmittedAttr.main)!, "workbookView")
      assert.strictEqual(bvOmitted[0]?.attributes.activeTab, "1")
    }))

  it("shifts and splits <cols> definitions on insertColumns and deleteColumns", () => {
    const wb = Xlsx.empty.pipe(
      Xlsx.addSheet("Data", [["A", "B", "C", "D", "E", "F"]]),
      Xlsx.setColumns("Data", { A: 12, B: 20, C: 20, D: 20, E: 20, F: { width: 30, hidden: true } })
    )
    // Inject a multi-column <col min="2" max="5" width="20" hidden="1"/> to test interior split
    const sheetPath = Opc.related(wb.package, wb.main, "worksheet")[0]!
    const sheetXml = Opc.getXml(wb.package, sheetPath)!
    const colsNode = el("cols", {}, [
      el("col", { min: "1", max: "1", width: "12", customWidth: "1" }),
      el("col", { min: "2", max: "5", width: "20", customWidth: "1", hidden: "1" }),
      el("col", { min: "16383", max: "16384", width: "15", customWidth: "1" })
    ])
    const withMultiCols: Xlsx.Workbook = {
      ...wb,
      package: Opc.setXml(wb.package, sheetPath, {
        ...sheetXml,
        children: sheetXml.children.map((ch) => typeof ch !== "string" && ch.name === "cols" ? colsNode : ch)
      })
    }

    // Insert 2 columns at C (index 3), splitting [2, 5] into [2, 2] and [5, 7], and dropping overflow > XFD
    const inserted = Xlsx.insertColumns(withMultiCols, "Data", 3, 2)
    const insCols = descendants(Opc.getXml(inserted.package, sheetPath)!, "col").map((c) => ({
      min: c.attributes.min,
      max: c.attributes.max,
      width: c.attributes.width,
      hidden: c.attributes.hidden
    }))
    assert.deepStrictEqual(insCols, [
      { min: "1", max: "1", width: "12", hidden: undefined },
      { min: "2", max: "2", width: "20", hidden: "1" },
      { min: "5", max: "7", width: "20", hidden: "1" }
    ])

    // Delete columns 2..3 (B..C) from withMultiCols: [1,1] stays, [2,5] shrinks to [2,3], [16383,16384] shifts to [16381,16382]
    const deleted = Xlsx.deleteColumns(withMultiCols, "Data", 2, 2)
    const delCols = descendants(Opc.getXml(deleted.package, sheetPath)!, "col").map((c) => ({
      min: c.attributes.min,
      max: c.attributes.max,
      width: c.attributes.width
    }))
    assert.deepStrictEqual(delCols, [
      { min: "1", max: "1", width: "12" },
      { min: "2", max: "3", width: "20" },
      { min: "16381", max: "16382", width: "15" }
    ])

    // Deleting all configured columns removes empty <cols> container
    const singleColWb = Xlsx.empty.pipe(
      Xlsx.addSheet("S", [["a", "b"]]),
      Xlsx.setColumns("S", { A: 25 })
    )
    const afterDropAll = Xlsx.deleteColumns(singleColWb, "S", 1, 1)
    const singlePath = Opc.related(afterDropAll.package, afterDropAll.main, "worksheet")[0]!
    assert.strictEqual(descendants(Opc.getXml(afterDropAll.package, singlePath)!, "cols").length, 0)
  })

  it("reads and shifts shared formulas on edited and cross-sheet structural edits", () => {
    const base = Xlsx.empty.pipe(
      Xlsx.addSheet("Data", [[10, 0], [20, 0], [30, 0]]),
      Xlsx.addSheet("Summary", [[0, 0], [0, 0], [0, 0]])
    )
    const dataPath = Opc.related(base.package, base.main, "worksheet")[0]!
    const summaryPath = Opc.related(base.package, base.main, "worksheet")[1]!
    const replaceSheetData = (wb: Xlsx.Workbook, path: string, rows: ReadonlyArray<ReturnType<typeof el>>) => {
      const xml = Opc.getXml(wb.package, path)!
      return {
        ...wb,
        package: Opc.setXml(wb.package, path, {
          ...xml,
          children: xml.children.map((ch) =>
            typeof ch !== "string" && ch.name === "sheetData" ? el("sheetData", {}, rows) : ch
          )
        })
      }
    }
    // Data!B1:B3 has shared formula A1+$A$1, Data!C1:C3 has shared formula A$1+$A1
    const withDataShared = replaceSheetData(base, dataPath, [
      el("row", { r: "1" }, [
        el("c", { r: "A1" }, [el("v", {}, ["10"])]),
        el("c", { r: "B1" }, [el("f", { t: "shared", ref: "B1:B3", si: "0" }, ["A1+$A$1"]), el("v", {}, ["20"])]),
        el("c", { r: "C1" }, [el("f", { t: "shared", ref: "C1:C3", si: "1" }, ["A$1+$A1"]), el("v", {}, ["20"])])
      ]),
      el("row", { r: "2" }, [
        el("c", { r: "A2" }, [el("v", {}, ["20"])]),
        el("c", { r: "B2" }, [el("f", { t: "shared", si: "0" }), el("v", {}, ["30"])]),
        el("c", { r: "C2" }, [el("f", { t: "shared", si: "1" }), el("v", {}, ["30"])])
      ]),
      el("row", { r: "3" }, [
        el("c", { r: "A3" }, [el("v", {}, ["30"])]),
        el("c", { r: "B3" }, [el("f", { t: "shared", si: "0" }), el("v", {}, ["40"])]),
        el("c", { r: "C3" }, [el("f", { t: "shared", si: "1" }), el("v", {}, ["40"])])
      ])
    ])
    // Summary!B1:B3 references Data!A1 (shared si="0"), Summary!C1:C3 is unrelated (shared si="1": A1*2)
    const withBothShared = replaceSheetData(withDataShared, summaryPath, [
      el("row", { r: "1" }, [
        el("c", { r: "A1" }, [el("v", {}, ["1"])]),
        el("c", { r: "B1" }, [el("f", { t: "shared", ref: "B1:B3", si: "0" }, ["Data!A1"]), el("v", {}, ["10"])]),
        el("c", { r: "C1" }, [el("f", { t: "shared", ref: "C1:C3", si: "1" }, ["A1*2"]), el("v", {}, ["2"])])
      ]),
      el("row", { r: "2" }, [
        el("c", { r: "A2" }, [el("v", {}, ["2"])]),
        el("c", { r: "B2" }, [el("f", { t: "shared", si: "0" }), el("v", {}, ["20"])]),
        el("c", { r: "C2" }, [el("f", { t: "shared", si: "1" }), el("v", {}, ["4"])])
      ]),
      el("row", { r: "3" }, [
        el("c", { r: "A3" }, [el("v", {}, ["3"])]),
        el("c", { r: "B3" }, [el("f", { t: "shared", si: "0" }), el("v", {}, ["30"])]),
        el("c", { r: "C3" }, [el("f", { t: "shared", si: "1" }), el("v", {}, ["6"])])
      ])
    ])

    const formulaAt = (wb: Xlsx.Workbook, sheet: string, addr: string): string | undefined =>
      wb.pipe(Xlsx.cell(sheet, addr), Option.getOrUndefined)?.formula

    // Reading shared slave cells expands relative & mixed anchors cleanly
    assert.strictEqual(formulaAt(withBothShared, "Data", "B1"), "A1+$A$1")
    assert.strictEqual(formulaAt(withBothShared, "Data", "B2"), "A2+$A$1")
    assert.strictEqual(formulaAt(withBothShared, "Data", "B3"), "A3+$A$1")
    assert.strictEqual(formulaAt(withBothShared, "Data", "C2"), "A$1+$A2")
    assert.strictEqual(formulaAt(withBothShared, "Summary", "B3"), "Data!A3")

    // Insert row at 2 in Data: B1 stays A1+$A$1, old B2->B3 shifts to A3+$A$1, old B3->B4 shifts to A4+$A$1
    const afterInsertRow = Xlsx.insertRows(withBothShared, "Data", 2, 1)
    assert.strictEqual(formulaAt(afterInsertRow, "Data", "B1"), "A1+$A$1")
    assert.strictEqual(formulaAt(afterInsertRow, "Data", "B3"), "A3+$A$1")
    assert.strictEqual(formulaAt(afterInsertRow, "Data", "B4"), "A4+$A$1")
    // No t="shared" attributes remain on Data
    assert.isTrue(
      descendants(Opc.getXml(afterInsertRow.package, dataPath)!, "f").every((f) => f.attributes.t !== "shared")
    )
    // Cross-sheet Summary!B1:B3 materialized & shifted; unrelated Summary!C1:C3 stayed shared
    assert.strictEqual(formulaAt(afterInsertRow, "Summary", "B1"), "Data!A1")
    assert.strictEqual(formulaAt(afterInsertRow, "Summary", "B2"), "Data!A3")
    assert.strictEqual(formulaAt(afterInsertRow, "Summary", "B3"), "Data!A4")
    assert.strictEqual(formulaAt(afterInsertRow, "Summary", "C2"), "A2*2")
    const summaryFs = descendants(Opc.getXml(afterInsertRow.package, summaryPath)!, "f")
    assert.isTrue(summaryFs.some((f) => f.attributes.t === "shared" && f.attributes.si === "1"))

    // Delete master row 1 in Data: surviving old B2 (now B1) retains formula referencing A1+#REF!
    const afterDelMaster = Xlsx.deleteRows(withBothShared, "Data", 1, 1)
    assert.strictEqual(formulaAt(afterDelMaster, "Data", "B1"), "A1+#REF!")
    assert.strictEqual(formulaAt(afterDelMaster, "Data", "B2"), "A2+#REF!")
    // Cross-sheet Summary!B1 -> #REF!, B2 -> Data!A1, B3 -> Data!A2
    assert.strictEqual(formulaAt(afterDelMaster, "Summary", "B1"), "#REF!")
    assert.strictEqual(formulaAt(afterDelMaster, "Summary", "B2"), "Data!A1")
    assert.strictEqual(formulaAt(afterDelMaster, "Summary", "B3"), "Data!A2")

    // Insert column at 1 in Data: B1:B3 moves to C1:C3 and shifts A1+$A$1 -> B1+$B$1
    const afterInsertCol = Xlsx.insertColumns(withBothShared, "Data", 1, 1)
    assert.strictEqual(formulaAt(afterInsertCol, "Data", "C1"), "B1+$B$1")
    assert.strictEqual(formulaAt(afterInsertCol, "Data", "C2"), "B2+$B$1")
    assert.strictEqual(formulaAt(afterInsertCol, "Summary", "B2"), "Data!B2")
  })

  it.effect("streams multi-sheet and large (25,000-row) XLSX workbooks via Xlsx.encodeStream", () =>
    Effect.gen(function*() {
      const collectBytes = <E>(stream: Stream.Stream<Uint8Array, E>): Effect.Effect<Uint8Array, E> =>
        Stream.runCollect(stream).pipe(
          Effect.map((chunks) => {
            const total = chunks.reduce((n, c) => n + c.length, 0)
            const out = new Uint8Array(total)
            let off = 0
            for (const c of chunks) {
              out.set(c, off)
              off += c.length
            }
            return out
          })
        )

      const dDate = DateTime.makeUnsafe("2026-06-15T00:00:00Z")
      const dTime = DateTime.makeUnsafe("2026-06-15T14:30:00Z")
      const divZeroErr: Xlsx.CellError = { _tag: "CellError", code: "#DIV/0!" }

      const bytes = yield* collectBytes(
        Xlsx.encodeStream(
          [
            {
              name: "Report",
              columns: { A: 20, B: { width: 14, hidden: true } },
              freeze: { rows: 1, columns: 1 },
              headerStyle: { bold: true, fill: "0F172A", color: "FFFFFF" },
              rows: Stream.fromIterable([
                ["Name", "Amount", "Active", "Date", "Timestamp", "Total", "Err"],
                [
                  "  A & B <test>\u0007 ",
                  42.5,
                  true,
                  dDate,
                  dTime,
                  Xlsx.formula("B2*2"),
                  divZeroErr
                ],
                [null, -7, false, null, null, null, null]
              ])
            },
            {
              name: "Bulk",
              rows: Stream.range(1, 25_000).pipe(
                Stream.map((n) => [`Row ${n}`, n, n * 1.5, n % 2 === 0, null] as const)
              )
            }
          ],
          { metadata: { title: "Streamed Export", author: "Effect Office" } }
        )
      )

      const decoded = yield* Xlsx.decode(bytes)
      assert.deepStrictEqual(Xlsx.sheetNames(decoded), ["Report", "Bulk"])
      assert.strictEqual(Xlsx.metadata(decoded).title, "Streamed Export")
      assert.strictEqual(Xlsx.metadata(decoded).author, "Effect Office")

      const reportRows = Xlsx.rows(decoded, "Report")
      assert.strictEqual(reportRows[0]?.[0], "Name")
      assert.strictEqual(reportRows[1]?.[0], "  A & B <test> ")
      assert.strictEqual(reportRows[1]?.[1], 42.5)
      assert.strictEqual(reportRows[1]?.[2], true)
      assert.isTrue(DateTime.isDateTime(reportRows[1]?.[3]))
      assert.strictEqual(DateTime.toEpochMillis(reportRows[1]![3] as DateTime.Utc), DateTime.toEpochMillis(dDate))
      assert.isTrue(DateTime.isDateTime(reportRows[1]?.[4]))
      assert.strictEqual(DateTime.toEpochMillis(reportRows[1]![4] as DateTime.Utc), DateTime.toEpochMillis(dTime))
      assert.strictEqual(decoded.pipe(Xlsx.cell("Report", "F2"), Option.getOrUndefined)?.formula, "B2*2")
      assert.deepStrictEqual(reportRows[1]?.[6], divZeroErr)
      assert.strictEqual(reportRows[2]?.[0], null)
      assert.strictEqual(reportRows[2]?.[1], -7)
      assert.strictEqual(reportRows[2]?.[2], false)

      // Header row has styling and sheet has freeze pane & column settings
      const reportPath = Opc.related(decoded.package, decoded.main, "worksheet")[0]!
      const reportXml = Opc.getXml(decoded.package, reportPath)!
      assert.strictEqual(descendants(reportXml, "pane")[0]?.attributes.topLeftCell, "B2")
      assert.isDefined(styleOf(decoded, "A1"))
      assert.strictEqual(descendants(reportXml, "col").length, 2)

      // Large 25,000-row sheet round-trips intact
      const bulkRows = Xlsx.rows(decoded, "Bulk")
      assert.strictEqual(bulkRows.length, 25_000)
      assert.deepStrictEqual(bulkRows[0], ["Row 1", 1, 1.5, false])
      assert.deepStrictEqual(bulkRows[12_499], ["Row 12500", 12_500, 18_750, true])
      assert.deepStrictEqual(bulkRows[24_999], ["Row 25000", 25_000, 37_500, true])

      // Error cases fail in the typed OfficeError channel
      const emptyRes = yield* Xlsx.encodeStream([]).pipe(collectBytes, Effect.result)
      assert.isTrue(Result.isFailure(emptyRes))
      if (Result.isFailure(emptyRes)) assert.isTrue(Schema.is(OfficeError)(emptyRes.failure))

      const dupRes = yield* Xlsx.encodeStream([
        { name: "Dup", rows: Stream.empty },
        { name: "Dup", rows: Stream.empty }
      ]).pipe(collectBytes, Effect.result)
      assert.isTrue(Result.isFailure(dupRes))

      const nanRes = yield* Xlsx.encodeStream([{ name: "Bad", rows: Stream.make([Number.NaN]) }]).pipe(
        collectBytes,
        Effect.result
      )
      assert.isTrue(Result.isFailure(nanRes))
      if (Result.isFailure(nanRes)) assert.strictEqual(nanRes.failure.reason._tag, "Unsupported")

      const wideRes = yield* Xlsx.encodeStream([{ name: "Wide", rows: Stream.make(Arr.makeBy(16_385, () => 1)) }]).pipe(
        collectBytes,
        Effect.result
      )
      assert.isTrue(Result.isFailure(wideRes))
      if (Result.isFailure(wideRes)) assert.strictEqual(wideRes.failure.reason._tag, "Unsupported")
    }))

  it.effect("streams rows and Schema-validated records via Xlsx.streamRows and Xlsx.streamRecords", () =>
    Effect.gen(function*() {
      // 1. Matches Xlsx.rows identically on foreign.xlsx (sharedStrings + styles + dates)
      const foreignBytes = yield* fixture("foreign.xlsx")
      const foreignWb = yield* Xlsx.decode(foreignBytes)
      const expectedForeignRows = Xlsx.rows(foreignWb, "Sales")
      const streamedForeignRows = yield* Xlsx.streamRows(foreignBytes, "Sales").pipe(Stream.runCollect)
      assert.deepStrictEqual(streamedForeignRows, expectedForeignRows)

      // Default first sheet when sheet is omitted
      const streamedDefaultRows = yield* Xlsx.streamRows(foreignBytes).pipe(Stream.runCollect)
      assert.deepStrictEqual(streamedDefaultRows, expectedForeignRows)

      // 2. Round-trips a 10,000-row streamed workbook through Xlsx.streamRows + Xlsx.streamRecords
      const Item = Schema.Struct({
        Label: Schema.String,
        Qty: Schema.Finite,
        Active: Schema.Boolean
      })
      const streamedChunks = yield* Xlsx.encodeStream([
        {
          name: "Items",
          rows: Stream.concat(
            Stream.make(["Label", "Qty", "Active"] as const),
            Stream.range(1, 10_000).pipe(Stream.map((n) => [`Item ${n}`, n * 2, n % 2 === 0] as const))
          )
        }
      ]).pipe(Stream.runCollect)
      const total = streamedChunks.reduce((n, c) => n + c.length, 0)
      const streamedBytes = new Uint8Array(total)
      let offset = 0
      for (const c of streamedChunks) {
        streamedBytes.set(c, offset)
        offset += c.length
      }

      const rowsOut = yield* Xlsx.streamRows(streamedBytes, "Items").pipe(Stream.runCollect)
      assert.strictEqual(rowsOut.length, 10_001)
      assert.deepStrictEqual(rowsOut[0], ["Label", "Qty", "Active"])
      assert.deepStrictEqual(rowsOut[10_000], ["Item 10000", 20_000, true])

      const recsOut = yield* Xlsx.streamRecords(streamedBytes, "Items", Item).pipe(Stream.runCollect)
      assert.strictEqual(recsOut.length, 10_000)
      assert.deepStrictEqual(recsOut[0], { Label: "Item 1", Qty: 2, Active: false })
      assert.deepStrictEqual(recsOut[9_999], { Label: "Item 10000", Qty: 20_000, Active: true })

      // 3. Reports exact cell address on SchemaError & NotFound on missing sheet
      const badBytes = yield* Xlsx.empty.pipe(
        Xlsx.addSheet("Sales", [["Region", "Amount"], ["North", 10], ["South", "oops"]]),
        Xlsx.encode
      )
      const badRecRes = yield* Xlsx.streamRecords(badBytes, "Sales", Sale).pipe(Stream.runCollect, Effect.result)
      assert.isTrue(Result.isFailure(badRecRes))
      if (Result.isFailure(badRecRes)) {
        assert.isTrue(Schema.isSchemaError(badRecRes.failure))
        assert.include(String(badRecRes.failure), "Sales!B3")
      }

      const missingSheetRes = yield* Xlsx.streamRows(badBytes, "Nope").pipe(Stream.runCollect, Effect.result)
      assert.isTrue(Result.isFailure(missingSheetRes))
      if (Result.isFailure(missingSheetRes)) {
        assert.strictEqual(missingSheetRes.failure.reason._tag, "NotFound")
      }

      // 4. Preserves leading/interior blank rows and omits trailing blank rows
      const sparseBytes = yield* Xlsx.empty.pipe(
        Xlsx.addSheet("Sparse", [[], ["A", null, "C"], [], ["D"], []]),
        Xlsx.encode
      )
      const sparseWb = yield* Xlsx.decode(sparseBytes)
      const sparseStreamed = yield* Xlsx.streamRows(sparseBytes, "Sparse").pipe(Stream.runCollect)
      assert.deepStrictEqual(sparseStreamed, Xlsx.rows(sparseWb, "Sparse"))

      // 5. Round 1 regression checks:
      // - Multiple <cols> blocks shift independently
      const multiColsWb = Xlsx.empty.pipe(Xlsx.addSheet("M", [["a", "b", "c"]]))
      const mPath = Opc.related(multiColsWb.package, multiColsWb.main, "worksheet")[0]!
      const mXml = Opc.getXml(multiColsWb.package, mPath)!
      const twoColsWb: Xlsx.Workbook = {
        ...multiColsWb,
        package: Opc.setXml(multiColsWb.package, mPath, {
          ...mXml,
          children: [
            el("cols", {}, [el("col", { min: "1", max: "1", width: "10", customWidth: "1" })]),
            el("cols", {}, [el("col", { min: "3", max: "3", width: "20", customWidth: "1" })]),
            ...mXml.children
          ]
        })
      }
      const shiftedTwoCols = Xlsx.insertColumns(twoColsWb, "M", 1, 1)
      const shiftedColsAttrs = descendants(Opc.getXml(shiftedTwoCols.package, mPath)!, "col").map((c) => [
        c.attributes.min,
        c.attributes.max
      ])
      assert.deepStrictEqual(shiftedColsAttrs, [["2", "2"], ["4", "4"]])
      const deletedFirstBlock = Xlsx.deleteColumns(twoColsWb, "M", 1, 1)
      const afterDelColsAttrs = descendants(Opc.getXml(deletedFirstBlock.package, mPath)!, "col").map((c) => [
        c.attributes.min,
        c.attributes.max
      ])
      assert.deepStrictEqual(afterDelColsAttrs, [["2", "2"]])

      // - External [1]Data!A1 & 3-D Jan:Mar!A1 shared formulas expand properly; follower text doesn't overwrite master; si="00" matches "0"
      const shWb = Xlsx.empty.pipe(Xlsx.addSheet("S", [[1]]), Xlsx.addSheet("Kill", [[2]]))
      const sPath = Opc.related(shWb.package, shWb.main, "worksheet")[0]!
      const sXml = Opc.getXml(shWb.package, sPath)!
      const shWithGroups: Xlsx.Workbook = {
        ...shWb,
        package: Opc.setXml(shWb.package, sPath, {
          ...sXml,
          children: sXml.children.map((ch) =>
            typeof ch !== "string" && ch.name === "sheetData"
              ? el("sheetData", {}, [
                el("row", { r: "1" }, [
                  el("c", { r: "A1" }, [
                    el("f", { t: "shared", ref: "A1:A3", si: "0" }, ["[1]Data!B1+Jan:Mar!C1"]),
                    el("v", {}, ["1"])
                  ]),
                  el("c", { r: "B1" }, [
                    el("f", { t: "shared", ref: "B1:B2", si: "1" }, ["Kill!A1*2"]),
                    el("v", {}, ["4"])
                  ])
                ]),
                el("row", { r: "2" }, [
                  el("c", { r: "A2" }, [el("f", { t: "shared", si: "00" }, ["999"]), el("v", {}, ["2"])]),
                  el("c", { r: "B2" }, [el("f", { t: "shared", si: "1" }), el("v", {}, ["8"])])
                ]),
                el("row", { r: "3" }, [
                  el("c", { r: "A3" }, [el("f", { t: "shared", si: "0" }), el("v", {}, ["3"])])
                ])
              ])
              : ch
          )
        })
      }
      assert.strictEqual(
        shWithGroups.pipe(Xlsx.cell("S", "A2"), Option.getOrUndefined)?.formula,
        "[1]Data!B2+Jan:Mar!C2"
      )
      assert.strictEqual(
        shWithGroups.pipe(Xlsx.cell("S", "A3"), Option.getOrUndefined)?.formula,
        "[1]Data!B3+Jan:Mar!C3"
      )
      // removeSheet clears stale cached <v> on shared slaves too
      const afterKill = Xlsx.removeSheet(shWithGroups, "Kill")
      assert.strictEqual(afterKill.pipe(Xlsx.cell("S", "B2"), Option.getOrUndefined)?.formula, "#REF!*2")
      assert.strictEqual(afterKill.pipe(Xlsx.cell("S", "B2"), Option.getOrUndefined)?.value, null)

      // - encodeStream sanitizes U+FFFE/U+FFFF, preserves \r and \r\n, and keeps headerStyle on DateTime headers
      const headerDate = DateTime.makeUnsafe("2026-01-01T00:00:00Z")
      const sanChunks = yield* Xlsx.encodeStream([
        {
          name: "San",
          headerStyle: { bold: true, fill: "FF0000" },
          rows: Stream.make(["Hi", headerDate] as const, ["a\uFFFEb\uFFFFc", "x\ry\r\nz"] as const)
        }
      ]).pipe(Stream.runCollect)
      const sanTotal = sanChunks.reduce((n, c) => n + c.length, 0)
      const sanBytes = new Uint8Array(sanTotal)
      let sanOff = 0
      for (const c of sanChunks) {
        sanBytes.set(c, sanOff)
        sanOff += c.length
      }
      const sanDec = yield* Xlsx.decode(sanBytes)
      const sanRows = Xlsx.rows(sanDec, "San")
      assert.strictEqual(sanRows[1]?.[0], "abc")
      assert.strictEqual(sanRows[1]?.[1], "x\ry\r\nz")
      assert.isTrue(DateTime.isDateTime(sanRows[0]?.[1]))
      // B1 date header uses a dedicated styled cellXf (not the plain unstyled date xf 1)
      assert.notStrictEqual(styleOf(sanDec, "B1"), "1")

      // - streamRows handles 25,000 rows with a value only in column Z (no false cumulative sparse-gap rejection)
      const colZRow: Array<string | null> = Arr.makeBy(26, (i) => i === 25 ? "Z" : null)
      const colZChunks = yield* Xlsx.encodeStream([
        { name: "ColZ", rows: Stream.range(1, 25_000).pipe(Stream.map(() => colZRow)) }
      ]).pipe(Stream.runCollect)
      const colZTotal = colZChunks.reduce((n, c) => n + c.length, 0)
      const colZBytes = new Uint8Array(colZTotal)
      let colZOff = 0
      for (const c of colZChunks) {
        colZBytes.set(c, colZOff)
        colZOff += c.length
      }
      const colZCount = yield* Xlsx.streamRows(colZBytes, "ColZ").pipe(Stream.runCount)
      assert.strictEqual(colZCount, 25_000)

      // - streamRows accepts namespace-prefixed worksheets (`x:worksheet`) and rejects invalid roots & bad `r`
      const prefWb = Xlsx.empty.pipe(Xlsx.addSheet("P", [[1]]))
      const pPath = Opc.related(prefWb.package, prefWb.main, "worksheet")[0]!
      const prefXmlStr =
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?><x:worksheet xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><x:sheetData><x:row r=\"1\"><x:c r=\"A1\"><x:v>123</x:v></x:c></x:row></x:sheetData></x:worksheet>"
      const prefBytes = yield* Opc.encode({
        parts: new Map([...prefWb.package.parts, [pPath, { bytes: new TextEncoder().encode(prefXmlStr) }]])
      })
      const prefRows = yield* Xlsx.streamRows(prefBytes, "P").pipe(Stream.runCollect)
      assert.deepStrictEqual(prefRows, [[123]])

      const badRootBytes = yield* Opc.encode({
        parts: new Map([...prefWb.package.parts, [pPath, { bytes: new TextEncoder().encode("<wrong/>") }]])
      })
      const badRootRes = yield* Xlsx.streamRows(badRootBytes, "P").pipe(Stream.runCollect, Effect.result)
      assert.isTrue(Result.isFailure(badRootRes))

      const badRowRXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"0\"><c r=\"A1\"><v>1</v></c></row></sheetData></worksheet>"
      const badRowRBytes = yield* Opc.encode({
        parts: new Map([...prefWb.package.parts, [pPath, { bytes: new TextEncoder().encode(badRowRXml) }]])
      })
      const badRowRRes = yield* Xlsx.streamRows(badRowRBytes, "P").pipe(Stream.runCollect, Effect.result)
      assert.isTrue(Result.isFailure(badRowRRes))

      // 6. Round 2 regression checks:
      // - 3-D whole-column shared formula `SUM(Jan:Mar!B:B)` and out-of-grid `YTD1:Last!A1` expand without corrupting sheet names
      const threeDWb = Xlsx.empty.pipe(
        Xlsx.addSheet("Calc", [[1]]),
        Xlsx.addSheet("T", [[10, 20], [30, 40]]),
        Xlsx.addSheet("Heavy", [[1]])
      )
      const calc3dPath = Opc.related(threeDWb.package, threeDWb.main, "worksheet")[0]!
      const heavyPath = Opc.related(threeDWb.package, threeDWb.main, "worksheet")[2]!
      const calc3dXml = Opc.getXml(threeDWb.package, calc3dPath)!
      const heavyXml = Opc.getXml(threeDWb.package, heavyPath)!
      // Build an unrelated sheet whose shared formula group would exceed 10M chars if unnecessarily expanded
      const longExpr = `A1+${Arr.makeBy(1000, () => "1").join("+")}`
      const heavyRows = Arr.makeBy(6_000, (idx) =>
        el("row", { r: String(idx + 1) }, [
          el(
            "c",
            { r: `B${idx + 1}` },
            idx === 0
              ? [el("f", { t: "shared", ref: "B1:B6000", si: "0" }, [longExpr]), el("v", {}, ["1"])]
              : [el("f", { t: "shared", si: "0" }), el("v", {}, ["1"])]
          )
        ]))
      const patchedRound2Wb: Xlsx.Workbook = {
        ...threeDWb,
        package: Opc.setXml(
          Opc.setXml(threeDWb.package, calc3dPath, {
            ...calc3dXml,
            children: calc3dXml.children.map((ch) =>
              typeof ch !== "string" && ch.name === "sheetData"
                ? el("sheetData", {}, [
                  el("row", { r: "1" }, [
                    el("c", { r: "A1" }, [
                      el("f", { t: "shared", ref: "A1:B1", si: "0" }, ["SUM(Jan:Mar!B:B)+YTD1:Last!A1"]),
                      el("v", {}, ["1"])
                    ]),
                    el("c", { r: "B1" }, [el("f", { t: "shared", si: "0" }), el("v", {}, ["2"])]),
                    el("c", { r: "C1" }, [
                      el("f", { t: "shared", ref: "C1:C2", si: "1" }, ["T!B1"]),
                      el("v", {}, ["20"])
                    ])
                  ]),
                  el("row", { r: "2" }, [
                    el("c", { r: "C2" }, [el("f", { t: "shared", si: "1" }), el("v", {}, ["40"])])
                  ])
                ])
                : ch
            )
          }),
          heavyPath,
          {
            ...heavyXml,
            children: heavyXml.children.map((ch) =>
              typeof ch !== "string" && ch.name === "sheetData" ? el("sheetData", {}, heavyRows) : ch
            )
          }
        )
      }
      assert.strictEqual(
        patchedRound2Wb.pipe(Xlsx.cell("Calc", "B1"), Option.getOrUndefined)?.formula,
        "SUM(Jan:Mar!C:C)+YTD1:Last!B1"
      )
      // Deleting column B on T succeeds despite Heavy's unrelated large shared group, rewrites Calc!C1:C2 to #REF!, and clears stale <v>
      const afterDelColT = Xlsx.deleteColumns(patchedRound2Wb, "T", 2, 1)
      assert.strictEqual(afterDelColT.pipe(Xlsx.cell("Calc", "C1"), Option.getOrUndefined)?.formula, "#REF!")
      assert.strictEqual(afterDelColT.pipe(Xlsx.cell("Calc", "C1"), Option.getOrUndefined)?.value, null)
      assert.strictEqual(afterDelColT.pipe(Xlsx.cell("Calc", "C2"), Option.getOrUndefined)?.formula, "#REF!")
      assert.strictEqual(afterDelColT.pipe(Xlsx.cell("Calc", "C2"), Option.getOrUndefined)?.value, null)

      // - streamRows ignores foreign-namespace <ext:v> and rejects oversized XML attributes inside a row
      const foreignNsXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:ext=\"urn:vendor\"><sheetData><row r=\"1\"><c r=\"A1\"><ext:v>42</ext:v><v>1</v></c></row></sheetData></worksheet>"
      const foreignNsBytes = yield* Opc.encode({
        parts: new Map([...prefWb.package.parts, [pPath, { bytes: new TextEncoder().encode(foreignNsXml) }]])
      })
      const foreignNsRows = yield* Xlsx.streamRows(foreignNsBytes, "P").pipe(Stream.runCollect)
      assert.deepStrictEqual(foreignNsRows, [[1]])

      const hugeAttr = "a".repeat(33_000)
      const hugeAttrCells = Arr.makeBy(510, (i) => `<c r="A${i + 1}" x="${hugeAttr}"><v>1</v></c>`).join("")
      const hugeAttrXml =
        `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">${hugeAttrCells}</row></sheetData></worksheet>`
      const hugeAttrBytes = yield* Opc.encode({
        parts: new Map([...prefWb.package.parts, [pPath, { bytes: new TextEncoder().encode(hugeAttrXml) }]])
      })
      const hugeAttrRes = yield* Xlsx.streamRows(hugeAttrBytes, "P").pipe(Stream.runCollect, Effect.result)
      assert.isTrue(Result.isFailure(hugeAttrRes))
      if (Result.isFailure(hugeAttrRes)) assert.strictEqual(hugeAttrRes.failure.reason._tag, "Unsupported")

      // 7. Round 3 regression checks:
      // - Editing sheet "A" does not trigger Heavy's unrelated `A1+...` shared formula group
      const renamedForSheetA = Xlsx.renameSheet(patchedRound2Wb, "T", "A")
      const afterDelColA = Xlsx.deleteColumns(renamedForSheetA, "A", 2, 1)
      assert.strictEqual(afterDelColA.pipe(Xlsx.cell("Calc", "C1"), Option.getOrUndefined)?.formula, "#REF!")
      assert.strictEqual(afterDelColA.pipe(Xlsx.cell("Calc", "C1"), Option.getOrUndefined)?.value, null)

      // - Unchanged formula containing literal "#REF!" preserves its cached string value on unrelated row insert
      const literalRefBase = Xlsx.empty.pipe(Xlsx.addSheet("Lit", [[1]]))
      const litPath = Opc.related(literalRefBase.package, literalRefBase.main, "worksheet")[0]!
      const litXml = Opc.getXml(literalRefBase.package, litPath)!
      const literalRefWb: Xlsx.Workbook = {
        ...literalRefBase,
        package: Opc.setXml(literalRefBase.package, litPath, {
          ...litXml,
          children: litXml.children.map((ch) =>
            typeof ch !== "string" && ch.name === "sheetData"
              ? el("sheetData", {}, [
                el("row", { r: "1" }, [
                  el("c", { r: "A1", t: "str" }, [el("f", {}, ["\"#REF!\""]), el("v", {}, ["#REF!"])])
                ])
              ])
              : ch
          )
        })
      }
      const afterUnrelatedInsert = Xlsx.insertRows(literalRefWb, "Lit", 10, 1)
      assert.strictEqual(
        afterUnrelatedInsert.pipe(Xlsx.cell("Lit", "A1"), Option.getOrUndefined)?.formula,
        "\"#REF!\""
      )
      assert.strictEqual(afterUnrelatedInsert.pipe(Xlsx.cell("Lit", "A1"), Option.getOrUndefined)?.value, "#REF!")

      // - Unicode case-equivalent sheet names (İ vs i\u0307) and Greek final-sigma context (`Start:'Σ'!B1`) still shift cross-sheet references
      const dottedWb = Xlsx.empty.pipe(
        Xlsx.addSheet("İ", [[1, 2]]),
        Xlsx.addSheet("Σ", [[1, 2]]),
        Xlsx.addSheet("Ref", [[Xlsx.formula("'İ'!B1"), Xlsx.formula("SUM(Start:'Σ'!B1)")]])
      )
      const afterDottedInsert = dottedWb.pipe(
        Xlsx.insertRows("i\u0307", 1, 1),
        Xlsx.insertRows("Σ", 1, 1)
      )
      assert.strictEqual(
        afterDottedInsert.pipe(Xlsx.cell("Ref", "A1"), Option.getOrUndefined)?.formula,
        "'İ'!B2"
      )
      assert.strictEqual(
        afterDottedInsert.pipe(Xlsx.cell("Ref", "B1"), Option.getOrUndefined)?.formula,
        "SUM(Start:'Σ'!B2)"
      )

      // - Namespace reset `<v xmlns="">42</v><v>1</v>` inside a namespaced worksheet ignores the empty-namespace `<v>`
      const nsResetXml =
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\"><c r=\"A1\"><v xmlns=\"\">42</v><v>1</v></c></row></sheetData></worksheet>"
      const nsResetBytes = yield* Opc.encode({
        parts: new Map([...prefWb.package.parts, [pPath, { bytes: new TextEncoder().encode(nsResetXml) }]])
      })
      const nsResetRows = yield* Xlsx.streamRows(nsResetBytes, "P").pipe(Stream.runCollect)
      assert.deepStrictEqual(nsResetRows, [[1]])
    }))

  it.effect("reads a formula with an empty cached value as no value", () =>
    Effect.gen(function*() {
      // Producers that do not calculate formulas, such as openpyxl, write <v/>
      const pkg = yield* Xlsx.empty.pipe(Xlsx.addSheet("S", [[1]]), Xlsx.encode, Effect.flatMap(Opc.decode))
      const sheet = el("worksheet", { xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main" }, [
        el("sheetData", {}, [el("row", { r: "1" }, [el("c", { r: "A1" }, [el("f", {}, ["1+1"]), el("v")])])])
      ])
      const bytes = yield* Opc.encode(Opc.setXml(pkg, "xl/worksheets/sheet1.xml", sheet))
      const workbook = yield* Xlsx.decode(bytes)
      const [cell] = workbook.pipe(Xlsx.cells("S"))
      assert.deepStrictEqual([cell?.value, cell?.formula], [null, "1+1"])
    }))

  it("gives new cells in a styled column or row that format", () => {
    const workbook = Xlsx.empty.pipe(
      Xlsx.addSheet("S", [["a"]]),
      Xlsx.setColumns("S", { B: { width: 12, style: { fill: "FFEE00" } } }),
      Xlsx.setRows("S", { 3: { style: { bold: true } } }),
      Xlsx.setCells("S", { B2: 1, A3: 2, B3: 3 })
    )
    assert.deepStrictEqual(
      Arr.map(["B2", "A3", "B3", "A2"], (address) => Xlsx.style(workbook, "S", address)),
      [{ fill: "FFEE00" }, { bold: true }, { bold: true }, {}]
    )
  })

  it("reads column and row options back", () => {
    const workbook = Xlsx.empty.pipe(
      Xlsx.addSheet("S", [["a"]]),
      Xlsx.setColumns("S", { A: { width: 20 }, C: { width: 14, hidden: true, style: { format: "0.00" } } }),
      Xlsx.setRows("S", { 1: { height: 28 }, 4: { hidden: true, style: { italic: true } } })
    )
    assert.deepStrictEqual(workbook.pipe(Xlsx.columnOptions("S")), {
      A: { width: 20 },
      C: { width: 14, hidden: true, style: { format: "0.00" } }
    })
    assert.deepStrictEqual(workbook.pipe(Xlsx.rowOptions("S")), {
      1: { height: 28 },
      4: { hidden: true, style: { italic: true } }
    })
  })

  it("reads every cell of a merged range with the format of its top-left cell", () => {
    const workbook = Xlsx.empty.pipe(
      Xlsx.addSheet("S", [[Xlsx.styled("Total", { fill: "D9E1F2", bold: true })]]),
      Xlsx.mergeCells("S", "A1:C2")
    )
    assert.deepStrictEqual(Xlsx.style(workbook, "S", "C2"), { fill: "D9E1F2", bold: true })
  })

  it("shows a cell's value with its number format", () => {
    const workbook = Xlsx.empty.pipe(
      Xlsx.addSheet("S", [[
        Xlsx.styled(1234.5, { format: "#,##0.00" }),
        Xlsx.styled(DateTime.makeUnsafe("2026-12-17T09:30:00Z"), { format: "mmm d, yyyy h:mm AM/PM" }),
        0.25,
        true
      ]]),
      Xlsx.setColumns("S", { C: { style: { format: "0%" } } })
    )
    assert.deepStrictEqual(
      Arr.map(["A1", "B1", "C1", "D1", "E1"], (address) => Xlsx.text(workbook, "S", address)),
      ["1,234.50", "Dec 17, 2026 9:30 AM", "0.25", "TRUE", ""]
    )
  })

  it("shows dates with no format as Excel's default date", () => {
    assert.deepStrictEqual(
      [
        Xlsx.formatValue(DateTime.makeUnsafe("2026-12-17T00:00:00Z"), "General"),
        Xlsx.formatValue(DateTime.makeUnsafe("2026-12-17T09:30:00Z"), "General")
      ],
      ["12/17/2026", "12/17/2026 9:30"]
    )
  })
})
