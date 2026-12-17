import { assert, describe, it } from "@effect/vitest"
import { columnName, fromSerial, isDateFormat, parseAddress, toSerial } from "../src/internal/cells.ts"
import { replaceAcross } from "../src/internal/replace.ts"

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
})
