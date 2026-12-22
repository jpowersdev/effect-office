import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import { columnName, fromSerial, isDateFormat, parseAddress, toSerial } from "../src/internal/cells.ts"
import { encodeCsvGrid } from "../src/internal/csv.ts"
import { replaceAcross } from "../src/internal/replace.ts"
import { canonicalizePrefixes, el } from "../src/internal/xml.ts"

describe("replaceAcross", () => {
  it("puts the replacement in the run that the match starts in", () => {
    assert.deepStrictEqual(replaceAcross(["Hi {{na", "me", "}}!"], "{{name}}", "Ada"), ["Hi Ada", "", "!"])
  })

  it("does not match across a break", () => {
    assert.deepStrictEqual(replaceAcross(["ab", null, "cd"], "bc", "x"), ["ab", null, "cd"])
  })

  it("does not search the replacement", () => {
    assert.deepStrictEqual(replaceAcross(["aa"], "a", "aa"), ["aaaa"])
  })
})

describe("cells", () => {
  it("names columns past Z", () => {
    for (const [name, column] of [["Z", 26], ["AA", 27], ["ZZ", 702], ["AAA", 703], ["XFD", 16_384]] as const) {
      assert.strictEqual(columnName(column), name)
      assert.strictEqual(parseAddress(`${name}1`).column, column)
    }
  })

  it("rejects an address outside the sheet", () => {
    assert.throws(() => parseAddress("XFE1"))
    assert.throws(() => parseAddress("A0"))
  })

  it("follows Excel's extra leap day in 1900", () => {
    const [february, march] = [Date.UTC(1900, 1, 28), Date.UTC(1900, 2, 1)]
    assert.deepStrictEqual([toSerial(february, false), toSerial(march, false)], [59, 61])
    assert.deepStrictEqual([fromSerial(59, false), fromSerial(61, false)], [february, march])
  })

  it("tells dates from numbers by format", () => {
    assert.isTrue(isDateFormat(164, "yyyy-mm-dd"))
    assert.isTrue(isDateFormat(14, undefined))
    assert.isFalse(isDateFormat(164, "0.00 \"days\""))
    assert.isFalse(isDateFormat(164, "[Red]0.00"))
    assert.isFalse(isDateFormat(164, "[h]:mm"))
  })

  it.effect("exports dense CSV grids over 5M cells with zero implicit padding", () =>
    Effect.gen(function*() {
      const denseRow = ["0", "1", "2", "3", "4", "5", "6", "7", "8", "9"]
      const csv = yield* encodeCsvGrid(Arr.makeBy(510_000, () => denseRow))
      assert.isTrue(csv.startsWith("0,1,2,3,4,5,6,7,8,9\r\n"))
    }))
})

describe("canonicalizePrefixes", () => {
  const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  const rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

  it("renames elements and attributes bound to another prefix", () => {
    const root = el("x:workbook", { "xmlns:x": main, "xmlns:rel": rels }, [
      el("x:sheets", {}, [el("x:sheet", { name: "S", "rel:id": "rId1" })])
    ])
    assert.deepStrictEqual(
      canonicalizePrefixes(root),
      el("workbook", { "xmlns:x": main, "xmlns:rel": rels, xmlns: main, "xmlns:r": rels }, [
        el("sheets", {}, [el("sheet", { name: "S", "r:id": "rId1" })])
      ])
    )
  })

  it("returns the same element when the prefixes are already canonical", () => {
    const root = el("workbook", { xmlns: main, "xmlns:r": rels }, [el("sheet", { "r:id": "rId1" })])
    assert.strictEqual(canonicalizePrefixes(root), root)
  })

  it("leaves a namespace alone where its canonical prefix means something else", () => {
    const root = el("x:workbook", { "xmlns:x": main, xmlns: "urn:other" }, [el("x:sheets")])
    assert.strictEqual(canonicalizePrefixes(root), root)
  })
})
