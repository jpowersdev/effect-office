import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Str from "effect/String"
import { breakLines, segmentsOf } from "../src/internal/lineBreak.ts"
import { showLine, standardFace } from "../src/internal/pdfFonts.ts"
import * as Pdf from "../src/Pdf.ts"
import { buildMinimalTtf } from "./utils.ts"

const metrics = Pdf.standardTextMetrics

const pen = { color: "000000", opacity: 1, pick: () => "/F1 10 Tf" }

describe("standard font metrics", () => {
  it("measures with each face's AFM widths and kerning", () => {
    assert.closeTo(metrics.width("AVATAR Wave Toyota", { size: 12 }), 113.22, 1e-9)
    assert.closeTo(metrics.width("AVATAR Wave Toyota", { size: 12, bold: true }), 118.944, 1e-9)
    assert.closeTo(metrics.width("AVATAR Wave Toyota", { size: 12, font: "serif" }), 109.248, 1e-9)
    assert.closeTo(metrics.width("AVATAR Wave Toyota", { size: 12, font: "serif", bold: true }), 113.748, 1e-9)
    assert.closeTo(metrics.width("Hello, World", { size: 12, font: "mono" }), 86.4, 1e-9)
  })

  it("kerns pairs the font lists", () => {
    assert.isBelow(metrics.width("AV"), metrics.width("A") + metrics.width("V"))
  })

  it("writes kerning into the text it shows", () => {
    assert.strictEqual(showLine(standardFace("Helvetica"), "AVo", 10, pen), "/F1 10 Tf [(A) 70 (V) 80 (o)] TJ")
  })

  it("writes a bullet as its own WinAnsi code, not one of the unused codes", () => {
    assert.strictEqual(showLine(standardFace("Helvetica"), "a • b", 10, pen), "/F1 10 Tf [(a \\225 b)] TJ")
  })

  it("reads a font's vertical metrics at a size", () => {
    const font = metrics.font({ size: 12 })
    assert.closeTo(font.ascent, 8.616, 1e-9)
    assert.closeTo(font.descent, -2.484, 1e-9)
    assert.closeTo(font.lineGap, 2.772, 1e-9)
    assert.closeTo(font.capHeight, 8.616, 1e-9)
    assert.closeTo(font.xHeight, 6.276, 1e-9)
  })

  it("lays text out in lines with their widths and height", () => {
    const layout = metrics.layout("Night shift charge nurse", { size: 9, width: 60 })
    assert.deepStrictEqual(Arr.map(layout.lines, (line) => line.text), ["Night shift", "charge nurse"])
    assert.closeTo(layout.width, Math.max(...Arr.map(layout.lines, (line) => line.width)), 1e-9)
    assert.closeTo(layout.height, 2 * 9 * 1.35, 1e-9)
  })

  it("wraps monospaced text", () => {
    const layout = metrics.layout("aaaa bbbb cccc", { font: "mono", size: 10, width: 50 })
    assert.deepStrictEqual(Arr.map(layout.lines, (line) => line.text), ["aaaa", "bbbb", "cccc"])
  })
})

describe("standard fonts in documents", () => {
  const roundTrip = (blocks: ReadonlyArray<Pdf.Block>) =>
    Pdf.empty.pipe(Pdf.append([Pdf.page(blocks)]), Pdf.encode, Effect.flatMap(Pdf.decode), Effect.flatMap(Pdf.text))

  it.effect("extracts text drawn in every Latin face", () =>
    Effect.gen(function*() {
      const faces = Arr.flatMap(
        ["sans", "serif", "mono"] as const,
        (font) =>
          Arr.map(
            [[false, false], [true, false], [false, true], [true, true]] as const,
            ([bold, italic]) => Pdf.paragraph(`Café ${font}`, { font, bold, italic })
          )
      )
      const text = yield* roundTrip(faces)
      assert.deepStrictEqual(
        Str.split("\n")(Str.trim(text)),
        Arr.flatMap(["sans", "serif", "mono"], (font) => Arr.replicate(`Café ${font}`, 4))
      )
    }))

  it.effect("extracts text drawn in Symbol and ZapfDingbats", () =>
    Effect.gen(function*() {
      const text = yield* roundTrip([
        Pdf.paragraph("αβγ ∑ ≤", { font: "symbol" }),
        Pdf.paragraph("✓ ✈", { font: "dingbats" })
      ])
      assert.strictEqual(Str.trim(text), "αβγ ∑ ≤\n✓ ✈")
    }))
})

describe("line breaking", () => {
  // One unit per character, so widths are lengths
  const lines = (text: string, width: number) => breakLines(text, (line) => line.length, width)

  it("breaks at spaces and drops the spaces that end a line", () => {
    assert.deepStrictEqual(lines("one two three", 8), ["one two", "three"])
  })

  it("keeps explicit newlines and empty lines", () => {
    assert.deepStrictEqual(lines("a\n\nb", 10), ["a", "", "b"])
  })

  it("breaks after a hyphen, but not before a digit", () => {
    assert.deepStrictEqual(lines("well-known", 6), ["well-", "known"])
    assert.deepStrictEqual(lines("aa -5 bb", 4), ["aa", "-5", "bb"])
  })

  it("shows a soft hyphen only where the line breaks", () => {
    assert.deepStrictEqual(lines("hyphen\u00adation", 8), ["hyphen-", "ation"])
    assert.deepStrictEqual(lines("hyphen\u00adation", 20), ["hyphenation"])
  })

  it("breaks at a zero-width space without showing it", () => {
    assert.deepStrictEqual(lines("abcd\u200befgh", 5), ["abcd", "efgh"])
  })

  it("does not break at a no-break space", () => {
    assert.deepStrictEqual(lines("aa bb\u00a0cc", 5), ["aa", "bb\u00a0cc"])
  })

  it("breaks between ideographs", () => {
    assert.deepStrictEqual(lines("中文字符", 2), ["中文", "字符"])
  })

  it("keeps small kana and closing signs off the start of a line", () => {
    assert.deepStrictEqual(lines("きゃっと「東京」。", 4), ["きゃっと", "「東", "京」。"])
  })

  it.each([
    ["ภาษาไทยเป็นภาษา", ["ภาษา", "ไทย", "เป็น", "ภาษา"]],
    ["ພາສາລາວ", ["ພາສາ", "ລາວ"]],
    ["ភាសាខ្មែរជាភាសា", ["ភាសាខ្មែរ", "ជា", "ភាសា"]],
    ["ต่างๆนานา", ["ต่างๆ", "นานา"]]
  ])("finds the words of %s, which has no spaces", (text, words) => {
    assert.deepStrictEqual(segmentsOf(text), words)
  })

  it("splits a word too long for the line", () => {
    assert.deepStrictEqual(lines("abcdefghij", 4), ["abcd", "efgh", "ij"])
  })
})

// A legacy `kern` table (version 0, one format 0 subtable) with one pair
const kernTable = (left: number, right: number, value: number) => {
  const table = new DataView(new ArrayBuffer(4 + 14 + 6))
  table.setUint16(2, 1)
  table.setUint16(6, 14 + 6)
  table.setUint16(8, 0x0001)
  table.setUint16(10, 1)
  table.setUint16(18, left)
  table.setUint16(20, right)
  table.setInt16(22, value)
  return new Uint8Array(table.buffer)
}

// A GPOS table whose DFLT script's `kern` feature runs one pair adjustment (format 1) lookup
const gposTable = (left: number, right: number, value: number) => {
  const table = new DataView(new ArrayBuffer(74))
  table.setUint16(0, 1)
  table.setUint16(4, 10)
  table.setUint16(6, 30)
  table.setUint16(8, 44)
  // ScriptList at 10: DFLT, its Script at 18 with the default LangSys at 22
  table.setUint16(10, 1)
  Arr.forEach(Array.from("DFLT"), (c, i) => table.setUint8(12 + i, c.charCodeAt(0)))
  table.setUint16(16, 8)
  table.setUint16(18, 4)
  table.setUint16(24, 0xffff)
  table.setUint16(26, 1)
  // FeatureList at 30: kern, its Feature at 38 using lookup 0
  table.setUint16(30, 1)
  Arr.forEach(Array.from("kern"), (c, i) => table.setUint8(32 + i, c.charCodeAt(0)))
  table.setUint16(36, 8)
  table.setUint16(40, 1)
  // LookupList at 44, Lookup at 48 (type 2), PairPos at 56
  table.setUint16(44, 1)
  table.setUint16(46, 4)
  table.setUint16(48, 2)
  table.setUint16(52, 1)
  table.setUint16(54, 8)
  table.setUint16(56, 1)
  table.setUint16(58, 12)
  table.setUint16(60, 0x0004)
  table.setUint16(64, 1)
  table.setUint16(66, 18)
  // Coverage at 68, PairSet at 74
  table.setUint16(68, 1)
  table.setUint16(70, 1)
  table.setUint16(72, left)
  return new Uint8Array([
    ...new Uint8Array(table.buffer),
    0,
    1,
    right >> 8,
    right & 0xff,
    (value >> 8) & 0xff,
    value & 0xff
  ])
}

describe("registered font metrics", () => {
  // Glyph 1 is "A" and glyph 2 is "V"
  const codePoints = Arr.map(["A", "V"], (c) => c.codePointAt(0)!)
  const widthOf = (font: Uint8Array) =>
    Pdf.empty.pipe(
      Pdf.registerFont("Test", font),
      Pdf.textMetrics,
      Effect.map((m) => m.width("AV", { font: "Test", size: 10 }))
    )

  it.effect("measures with the font's advance widths", () =>
    Effect.map(widthOf(buildMinimalTtf(codePoints)), (width) => assert.closeTo(width, 12, 1e-9)))

  it.effect("kerns with a legacy kern table", () =>
    Effect.map(
      widthOf(buildMinimalTtf(codePoints, [["kern", kernTable(1, 2, -100)]])),
      (width) => assert.closeTo(width, 11, 1e-9)
    ))

  it.effect("kerns with GPOS pair adjustment", () =>
    Effect.map(
      widthOf(buildMinimalTtf(codePoints, [["GPOS", gposTable(1, 2, -200)]])),
      (width) => assert.closeTo(width, 10, 1e-9)
    ))
})
