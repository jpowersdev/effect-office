import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import * as Schema from "effect/Schema"
import { descendants } from "../src/internal/xml.ts"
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
})
