import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import { readFileSync } from "node:fs"
import type * as Font from "../src/Font.ts"
import * as Pdf from "../src/Pdf.ts"

// Square letters, each as far down as the font is large but for 一, which is 0.7 of it
const tall = new Uint8Array(readFileSync(new URL("./fixtures/produced/fonts/boxes-tall.ttf", import.meta.url)))
const fonts = Pdf.empty.pipe(Pdf.registerFont("Tall", tall))
const style = { font: "Tall", size: 10, lineHeight: 2 } as const
const para = (content: Pdf.Content, options?: Pdf.ParagraphOptions) =>
  Pdf.paragraph(content, { ...style, spaceAfter: 0, ...options })

const reopen = (pages: ReadonlyArray<Pdf.Page>) =>
  fonts.pipe(Pdf.append(pages), Pdf.encode, Effect.flatMap((bytes) => Pdf.decode(bytes)))
const linesOf = (pages: ReadonlyArray<Pdf.Page>) =>
  reopen(pages).pipe(Effect.flatMap(Pdf.textContent), Effect.map(Arr.map((page) => page.lines)))

/** The lines of a page 200 wide and 300 high, with a margin of 20. */
const pageLines = (blocks: ReadonlyArray<Pdf.Block>, writingMode: Font.WritingMode = "vertical-rl") =>
  linesOf([Pdf.page(blocks, { width: 200, height: 300, margin: 20, writingMode })]).pipe(
    Effect.map(([lines]) => lines!)
  )
const middle = (line: { readonly x: number; readonly width: number }) => line.x + line.width / 2
const near = (actual: number, expected: number) => assert.closeTo(actual, expected, 0.05)

describe("vertical pages", () => {
  it.effect("run down from the top right, and read back", () =>
    Effect.gen(function*() {
      const lines = yield* pageLines([para("三こ\n一a"), para("ここ")])
      assert.deepStrictEqual(Arr.map(lines, (line) => [line.text, line.angle]), [
        ["三こ", -90],
        ["一a", -90],
        ["ここ", -90]
      ])
      // Lines are 20 wide, the first at the right margin
      assert.deepStrictEqual(Arr.map(lines, (line) => Math.round(middle(line))), [170, 150, 130])
      for (const line of lines) near(line.y, 20)
      near(lines[0]!.height, 20)
      near(lines[1]!.height, 12)
    }))

  it.effect("run from the left with vertical-lr, where Mongolian reads that way too", () =>
    Effect.gen(function*() {
      const lines = yield* pageLines([para("\u182e\u182e\n\u182e")], "vertical-lr")
      assert.deepStrictEqual(Arr.map(lines, (line) => line.text), ["\u182e\u182e", "\u182e"])
      assert.deepStrictEqual(Arr.map(lines, (line) => Math.round(middle(line))), [30, 50])
    }))

  it.effect("wrap, indent and align down the page", () =>
    Effect.gen(function*() {
      const lines = yield* pageLines([
        para(Arr.join(Arr.makeBy(30, () => "三"), ""), { indent: 10 }),
        para("三", { align: "right" }),
        para("三", { align: "center" })
      ])
      assert.deepStrictEqual(Arr.map(lines, (line) => line.text.length), [25, 5, 1, 1])
      assert.deepStrictEqual(Arr.map(lines, (line) => Math.round(line.y)), [30, 20, 270, 145])
    }))

  it.effect("flow into tiers, one below the other, then onto the next page", () =>
    Effect.gen(function*() {
      const pages = Pdf.flow(Arr.makeBy(9, (i) => para(`三${i % 2 + 1}`)), {
        width: 100,
        height: 220,
        margin: 20,
        columns: 2,
        columnGap: 20,
        writingMode: "vertical-rl"
      })
      const [first, second] = yield* reopen(pages).pipe(Effect.flatMap(Pdf.textContent))
      assert.lengthOf(pages, 2)
      const places = Arr.map(first!.runs, (run) => [Math.round(middle(run)), Math.round(run.y)])
      assert.deepStrictEqual(places, [[70, 20], [50, 20], [30, 20], [70, 120], [50, 120], [30, 120]])
      assert.deepStrictEqual(Arr.map(second!.runs, (run) => Math.round(middle(run))), [70, 50, 30])
    }))
})

describe("letters of vertical lines", () => {
  it.effect("are written across the line in the space of one, and read as part of it", () =>
    Effect.gen(function*() {
      const [line] = yield* pageLines([
        para([Pdf.span("三"), Pdf.span("12", { combineUpright: true }), Pdf.span("こ")])
      ])
      assert.strictEqual(line!.text, "三12こ")
      near(line!.height, 30)
      assert.deepStrictEqual(Arr.map(line!.runs[0]!.glyphs, (glyph) => glyph.text), ["三", "12", "こ"])
    }))

  it.effect("stand upright when asked to, in standard fonts as well", () =>
    Effect.gen(function*() {
      const lines = yield* pageLines([
        para("aa", { textOrientation: "upright" }),
        para("aa"),
        Pdf.paragraph([Pdf.span("三", style), Pdf.span("AB", { size: 10, textOrientation: "upright" })])
      ])
      assert.deepStrictEqual(Arr.map(lines, (line) => line.text), ["aa", "aa", "三 AB"])
      near(lines[0]!.height, 20)
      near(lines[1]!.height, 10)
      // Letters of Helvetica are 9.25 from the top of the tallest to the bottom of the lowest
      assert.closeTo(lines[2]!.height, 10 + 2 * 9.25, 0.5)
    }))

  it.effect("are raised to the right and lowered to the left", () =>
    Effect.gen(function*() {
      const [line] = yield* pageLines([
        para([
          Pdf.span("x"),
          Pdf.span("1", { vertAlign: "superscript" }),
          Pdf.span("x"),
          Pdf.span("2", { vertAlign: "subscript" })
        ])
      ])
      const baselines = Arr.map(line!.runs, (run) => run.baseline[0])
      near(baselines[1]! - baselines[0]!, 3.5)
      near(baselines[3]! - baselines[0]!, -1.5)
    }))
})

describe("blocks on vertical pages", () => {
  it.effect("keep the sides of a box where they are on the page", () =>
    Effect.gen(function*() {
      const [first, second] = yield* pageLines([
        Pdf.box([para("三")], { padding: { top: 30, right: 5, bottom: 0, left: 11 } }),
        para("こ")
      ])
      near(first!.y, 50)
      assert.strictEqual(Math.round(middle(first!)), 165)
      // 5 and 11 of padding around a line of 20
      assert.strictEqual(Math.round(middle(second!)), 134)
    }))

  it.effect.each(
    [
      [{ width: "50%" }, 80],
      [{ minWidth: "50%" }, 80],
      [{ maxWidth: "25%" }, 40]
    ] as const
  )("take the width of a box in percent of the page: %j", ([sizes, width]) =>
    Effect.gen(function*() {
      const blocks = [Pdf.box([para("三\n三\n三")], sizes), para("こ")]
      const options = { width: 200, height: 300, margin: 20, writingMode: "vertical-rl" } as const
      for (const pages of [[Pdf.page(blocks, options)], Pdf.flow(blocks, options)]) {
        const [lines] = yield* linesOf(pages)
        const after = Arr.flatMap(lines!, (line) => line.runs).find((run) => run.text === "こ")!
        assert.strictEqual(Math.round(middle(after)), 180 - width - 10)
      }
    }))

  it.effect("lay out table rows from right to left, with cells down the page", () =>
    Effect.gen(function*() {
      const lines = yield* pageLines([
        Pdf.table([["三", "こ"], ["一", "、"]].map(Arr.map((text) => Pdf.cell(text, { font: "Tall" }))), {
          widths: [100, 100]
        })
      ])
      const glyphs = Arr.flatMap(lines, (line) => Arr.flatMap(line.runs, (run) => run.glyphs))
      const at = (text: string) => glyphs.find((glyph) => glyph.text === text)!
      near(at("三").x, at("こ").x)
      near(at("こ").y - at("三").y, 100)
      assert.isBelow(at("一").x, at("三").x)
      near(at("一").y, at("三").y)
    }))

  it.effect("hold a box written across the page, and the other way around", () =>
    Effect.gen(function*() {
      const across = yield* pageLines([
        Pdf.box([Pdf.paragraph("two words here")], { writingMode: "horizontal-tb", width: 60 }),
        para("三")
      ])
      assert.deepStrictEqual(Arr.map(across, (line) => [line.text, line.angle]), [
        ["two words", 0],
        ["here", 0],
        ["三", -90]
      ])
      near(across[0]!.x, 120)
      assert.strictEqual(Math.round(middle(across[2]!)), 110)

      const down = yield* pageLines(
        [Pdf.box([para("三ここ")], { writingMode: "vertical-rl", height: 20 }), Pdf.paragraph("after")],
        "horizontal-tb"
      )
      assert.deepStrictEqual(Arr.map(down, (line) => line.text), ["after", "三こ", "こ"])
      assert.deepStrictEqual(Arr.map(Arr.drop(down, 1), (line) => Math.round(line.y)), [20, 20])
      assert.isAtLeast(down[0]!.y, 40)
    }))

  it.effect("put links over their text", () =>
    Effect.gen(function*() {
      const bytes = yield* fonts.pipe(
        Pdf.append([
          Pdf.page([para([Pdf.span("三"), Pdf.span("ここ", { link: "https://example.com" })])], {
            width: 200,
            height: 300,
            margin: 20,
            writingMode: "vertical-rl"
          })
        ]),
        Pdf.encode
      )
      const rect = /\/Rect \[([^\]]+)\]/.exec(new TextDecoder("latin1").decode(bytes))![1]!
      // From the bottom left of the page: the letters are 10 wide and down to 30 under the margin
      assert.deepStrictEqual(Arr.map(rect.split(" "), Number), [165, 250, 175, 270])
    }))
})

describe("vertical text in drawings", () => {
  it.effect("goes down from its place, and wraps to the left in a text box", () =>
    Effect.gen(function*() {
      const lines = yield* pageLines([
        Pdf.drawing(160, 200, [
          { op: "text", x: 120, y: 190, text: "三こ", writingMode: "vertical-rl", ...style },
          { op: "textBox", x: 20, y: 100, width: 50, height: 20, text: "ここ三", writingMode: "vertical-rl", ...style }
        ])
      ], "horizontal-tb")
      assert.deepStrictEqual(
        Arr.map(lines, (line) => [line.text, Math.round(middle(line)), Math.round(line.y)]),
        [["三こ", 140, 30], ["ここ", 80, 100], ["三", 60, 100]]
      )
    }))
})

describe("vertical text of other programs", () => {
  // Browsers draw upright letters one by one, in fonts for text across the page
  const drawn = (letters: ReadonlyArray<readonly [text: string, x: number, y: number]>) =>
    pageLines([
      Pdf.drawing(160, 200, Arr.map(letters, ([text, x, y]): Pdf.DrawOp => ({ op: "text", x, y, text, ...style })))
    ], "horizontal-tb")

  it.effect("is read down the page, with numbers written across it", () =>
    Effect.gen(function*() {
      const lines = yield* drawn([
        ["三", 100, 180],
        ["こ", 100, 170],
        ["12", 100.4, 160],
        ["三", 100, 150],
        ["こ", 80, 180],
        ["三", 80, 170]
      ])
      assert.deepStrictEqual(Arr.map(lines, (line) => [line.text, line.angle]), [["三こ12三", -90], ["こ三", -90]])
    }))

  it.effect("is not made of short lines across the page", () =>
    Effect.gen(function*() {
      const lines = yield* drawn([["三", 100, 180], ["こ", 100, 167], ["三こ", 40, 180], ["ここ", 40, 170]])
      assert.isTrue(Arr.every(lines, (line) => line.angle === 0))
    }))
})
