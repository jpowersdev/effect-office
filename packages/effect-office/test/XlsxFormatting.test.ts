import { assert, it } from "@effect/vitest"
import * as Effect from "effect/Effect"
import * as Stream from "effect/Stream"
import { child, el, elements, mapChildren, withAttributes, withChildren } from "../src/internal/xml.ts"
import * as Opc from "../src/Opc.ts"
import * as RichText from "../src/RichText.ts"
import * as Xlsx from "../src/Xlsx.ts"

const sheet = (rows: ReadonlyArray<ReadonlyArray<Xlsx.Input>>) => Xlsx.addSheet(Xlsx.empty, "S", rows)

const reopen = (workbook: Xlsx.Workbook) => workbook.pipe(Xlsx.encode, Effect.flatMap(Xlsx.decode))

it.effect("reads back every alignment setting", () =>
  Effect.gen(function*() {
    const styles: ReadonlyArray<Xlsx.CellStyle> = [
      { align: "right", vAlign: "top", wrapText: true },
      { align: "left", indent: 2 },
      { align: "distributed", vAlign: "justify" },
      { shrinkToFit: true },
      { rotation: 45 },
      { rotation: -90 },
      { rotation: "stacked" }
    ]
    const workbook = yield* reopen(sheet([styles.map((style) => Xlsx.styled("x", style))]))
    assert.deepStrictEqual(
      ["A1", "B1", "C1", "D1", "E1", "F1", "G1"].map((at) => Xlsx.style(workbook, "S", at)),
      styles
    )
  }))

it("indents from the left when the cell has no alignment", () => {
  assert.deepStrictEqual(Xlsx.style(sheet([[Xlsx.styled("x", { indent: 1 })]]), "S", "A1"), {
    align: "left",
    indent: 1
  })
})

it("rejects rotations and indents Excel does not have", () => {
  assert.throws(() => sheet([[Xlsx.styled("x", { rotation: 91 })]]), /from -90 to 90/)
  assert.throws(() => sheet([[Xlsx.styled("x", { indent: 1.5 })]]), /whole number of steps/)
})

it("turns formatting off with false", () => {
  const before = sheet([[Xlsx.styled("x", { bold: true, italic: true, border: { top: "FF0000", left: "00FF00" } })]])
  const after = Xlsx.setCells(before, "S", { A1: Xlsx.styled("x", { bold: false, border: { top: false } }) })
  assert.deepStrictEqual(Xlsx.style(after, "S", "A1"), { italic: true, border: { left: "00FF00" } })
})

it.effect("reads back border lines", () =>
  Effect.gen(function*() {
    const border: Xlsx.CellBorder = {
      top: "FF0000",
      bottom: { color: "0000FF", style: "double" },
      left: { color: "000000", style: "mediumDashDot" }
    }
    const workbook = yield* reopen(sheet([[Xlsx.styled("x", { border })]]))
    assert.deepStrictEqual(Xlsx.style(workbook, "S", "A1"), { border })
  }))

const line: Xlsx.BorderLine = { color: "FF0000", style: "medium" }
const box: Xlsx.CellBorder = { top: line, bottom: line, left: line, right: line }

/** The borders the cells themselves have, which a merged range hides from `style`. */
const ownBorders = (workbook: Xlsx.Workbook, addresses: ReadonlyArray<string>) => {
  const xml = Opc.getXml(workbook.package, "xl/worksheets/sheet1.xml")!
  const unmerged: Xlsx.Workbook = {
    ...workbook,
    package: Opc.setXml(workbook.package, "xl/worksheets/sheet1.xml", {
      ...xml,
      children: xml.children.filter((node) => typeof node === "string" || node.name !== "mergeCells")
    })
  }
  return addresses.map((at) => Object.keys(Xlsx.style(unmerged, "S", at).border ?? {}).sort().join(" "))
}

const around = ["B1", "C1", "A2", "B2", "C2", "A3", "B3", "C3"]
const aroundSides = ["top", "right top", "left", "", "right", "bottom left", "bottom", "bottom right"]

it("puts a merged range's border around the range", () => {
  const styled = Xlsx.styled("Title", { border: box, fill: "EEEEEE" })
  const before = Xlsx.mergeCells(sheet([[styled]]), "S", "A1:C3")
  assert.deepStrictEqual(ownBorders(before, around), aroundSides)

  const after = sheet([["Title"]]).pipe(
    Xlsx.mergeCells("S", "A1:C3"),
    Xlsx.setCells("S", { A1: styled })
  )
  assert.deepStrictEqual(ownBorders(after, around), aroundSides)
})

it("keeps the borders that merged cells have on their own", () => {
  const workbook = Xlsx.mergeCells(
    sheet([[Xlsx.styled("Title", { border: { left: line } }), Xlsx.styled(null, { border: { right: line } })]]),
    "S",
    "A1:B1"
  )
  assert.deepStrictEqual(ownBorders(workbook, ["A1", "B1"]), ["left", "right"])
})

it.effect("reads back pieces of text by how they differ from the cell", () =>
  Effect.gen(function*() {
    const pieces = [
      RichText.text("Due "),
      RichText.text("today ", { bold: false, color: "FF0000" }),
      RichText.text("& later", { italic: true, underline: true, strike: true, font: "Georgia", size: 14 })
    ]
    const workbook = yield* reopen(sheet([[Xlsx.styled(pieces, { bold: true, size: 12 }), "plain", 4]]))
    assert.deepStrictEqual(Xlsx.richText(workbook, "S", "A1"), pieces)
    assert.deepStrictEqual(Xlsx.richText(workbook, "S", "B1"), [RichText.text("plain")])
    assert.deepStrictEqual(Xlsx.richText(workbook, "S", "C1"), [])
    assert.deepStrictEqual(Xlsx.rows(workbook, "S"), [["Due today & later", "plain", 4]])
  }))

it("rejects highlighted pieces of text", () => {
  assert.throws(() => sheet([[RichText.text("x", { highlight: "FFFF00" })]]), /A1: Excel cannot highlight/)
})

it.effect("changes the default font of what was written before", () =>
  Effect.gen(function*() {
    const workbook = yield* sheet([[
      Xlsx.styled("x", { bold: true }),
      Xlsx.styled("x", { font: "Georgia", size: 20 }),
      ["a", RichText.text("b", { bold: true })]
    ]]).pipe(Xlsx.setDefaultFont({ font: "Calibri", size: 11 }), reopen)
    assert.deepStrictEqual(Xlsx.defaultFont(workbook), { font: "Calibri", size: 11 })
    assert.deepStrictEqual(Xlsx.style(workbook, "S", "A1"), { bold: true })
    assert.deepStrictEqual(Xlsx.style(workbook, "S", "B1"), { font: "Georgia", size: 20 })
    assert.deepStrictEqual(Xlsx.richText(workbook, "S", "C1"), [
      RichText.text("a"),
      RichText.text("b", { bold: true })
    ])
  }))

it.effect("streams a workbook with a default font", () =>
  Effect.gen(function*() {
    const chunks = yield* Stream.runCollect(Xlsx.encodeStream(
      [{ name: "S", rows: Stream.make(["Name"], ["Ada"]), headerStyle: { bold: true } }],
      { defaultFont: { font: "Calibri", size: 11 } }
    ))
    const workbook = yield* Xlsx.decode(new Uint8Array(Buffer.concat([...chunks])))
    assert.deepStrictEqual(Xlsx.defaultFont(workbook), { font: "Calibri", size: 11 })
    assert.deepStrictEqual(Xlsx.style(workbook, "S", "A1"), { bold: true })
  }))

it("keeps diagonal borders, and lets go of the theme font when the font changes", () => {
  const before = sheet([[Xlsx.styled("x", { bold: true, border: { top: "FF0000" } })]])
  const styles = Opc.getXml(before.package, "xl/styles.xml")!
  const edited: Xlsx.Workbook = {
    ...before,
    package: Opc.setXml(before.package, "xl/styles.xml", {
      ...styles,
      children: elements(styles).map((list) =>
        list.name === "fonts"
          ? mapChildren(list, (font) => withChildren(font, [...font.children, el("scheme", { val: "minor" })]))
          : list.name === "borders"
          ? mapChildren(list, (border) => withAttributes(border, { diagonalUp: "1" }))
          : list
      )
    })
  }
  const after = Xlsx.setCells(edited, "S", { A1: Xlsx.styled("x", { font: "Georgia", border: { left: "00FF00" } }) })
  const result = Opc.getXml(after.package, "xl/styles.xml")!
  const last = (name: string) => elements(child(result, name)!).at(-1)!
  assert.strictEqual(last("borders").attributes.diagonalUp, "1")
  assert.isUndefined(child(last("fonts"), "scheme"))
  assert.strictEqual(child(last("fonts"), "name")?.attributes.val, "Georgia")
})
