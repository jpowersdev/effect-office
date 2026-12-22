import { assert, describe, it } from "@effect/vitest"
import { builtInFormatCodes, formatGeneral, formatNumber, formatText } from "../src/internal/numberFormat.ts"

/** Each row's value shown with its format, beside what Excel shows, keyed by row. */
const cases = (rows: ReadonlyArray<readonly [number, string, string]>) =>
  [
    rows.map(([value, code]) => `${value} as ${code}: ${formatNumber(value, code)}`),
    rows.map(([value, code, expected]) => `${value} as ${code}: ${expected}`)
  ] as const

describe("number formats", () => {
  it("shows General as Excel does, up to eleven characters", () => {
    assert.deepStrictEqual(
      [1234.5, 0.1 + 0.2, 123456789012, 1 / 3, -1 / 3, 1e-10, 0].map(formatGeneral),
      ["1234.5", "0.3", "1.23457E+11", "0.333333333", "-0.333333333", "1E-10", "0"]
    )
  })

  it("fills digit placeholders, groups thousands and scales", () =>
    assert.deepStrictEqual(...cases([
      [3.14159, "0.00", "3.14"],
      [-3.14159, "0.00", "-3.14"],
      [1234567.8, "#,##0", "1,234,568"],
      [0, "#,##0", "0"],
      [-1234, "#,##0", "-1,234"],
      [1234.5, "#,##0.00", "1,234.50"],
      [0.5, "#.##", ".5"],
      [1.5, "0.0#", "1.5"],
      [1.25, "0.0#", "1.25"],
      [1.5, "0.0?", "1.5 "],
      [123456789, "000-00-0000", "123-45-6789"],
      [7, "000", "007"],
      [1234567, "#,##0,\"K\"", "1,235K"],
      [1234567, "0.0,,\" M\"", "1.2 M"]
    ])))

  it("shows percentages and scientific notation", () =>
    assert.deepStrictEqual(...cases([
      [0.125, "0%", "13%"],
      [0.12345, "0.00%", "12.35%"],
      [12345, "0.00E+00", "1.23E+04"],
      [0.00012345, "0.00E+00", "1.23E-04"],
      [12345, "##0.0E+0", "12.3E+3"],
      [9.999, "0.0E+0", "1.0E+1"]
    ])))

  it("shows fractions", () =>
    assert.deepStrictEqual(...cases([
      [1.25, "# ?/?", "1 1/4"],
      [0.5, "# ?/?", " 1/2"],
      [3.14159, "# ??/??", "3 14/99"],
      [1.3, "# ?/8", "1 2/8"],
      [2, "# ?/?", "2    "],
      [1.75, "?/?", "7/4"]
    ])))

  it("picks the section for positive, negative and zero numbers", () =>
    assert.deepStrictEqual(...cases([
      [5, "0;(0);\"zero\"", "5"],
      [-5, "0;(0);\"zero\"", "(5)"],
      [0, "0;(0);\"zero\"", "zero"],
      [1234.5, builtInFormatCodes[7]!, "$1,234.50 "],
      [-1234.5, builtInFormatCodes[7]!, "($1,234.50)"],
      [1234.5, builtInFormatCodes[44]!, " $1,234.50 "],
      [0, builtInFormatCodes[44]!, " $-   "],
      [-0.001, "0.00", "0.00"]
    ])))

  it("follows conditions", () =>
    assert.deepStrictEqual(...cases([
      [0.5, "[<1]0.00;0", "0.50"],
      [5, "[<1]0.00;0", "5"],
      [1500, "[>=1000]#,##0,\"K\";0", "2K"],
      [-3, "[Red][<0]0;0", "-3"]
    ])))

  it("shows dates and times", () =>
    assert.deepStrictEqual(...cases([
      [45000, "m/d/yyyy", "3/15/2023"],
      [45000.5, "yyyy-mm-dd hh:mm:ss", "2023-03-15 12:00:00"],
      [0.75, "h:mm AM/PM", "6:00 PM"],
      [0.25, "h:mm a/p", "6:00 a"],
      [45000, "dddd, mmmm d, yyyy", "Wednesday, March 15, 2023"],
      [45000, "ddd mmm d", "Wed Mar 15"],
      [45000, "mmmmm", "M"],
      [45000, "d-mmm-yy", "15-Mar-23"],
      [1.5, "[h]:mm", "36:00"],
      [0.5 / 24, "[mm]:ss", "30:00"],
      [1.0002 / 86400, "mm:ss.00", "00:01.00"],
      [60, "m/d/yyyy", "2/29/1900"],
      [61, "m/d/yyyy", "3/1/1900"],
      [0.99999999, "h:mm:ss", "0:00:00"],
      [45000.999999, "m/d/yyyy h:mm", "3/16/2023 0:00"],
      [-1, "m/d/yyyy", "###########"]
    ])))

  it("counts days from 1904 in 1904-dated workbooks", () => {
    assert.strictEqual(formatNumber(0, "m/d/yyyy", true), "1/1/1904")
  })

  it("puts text in the text section", () => {
    assert.strictEqual(formatText("abc", "@"), "abc")
    assert.strictEqual(formatText("abc", "0;0;0;\"Name: \"@"), "Name: abc")
    assert.strictEqual(formatText("abc", "0.00"), "abc")
  })
})
