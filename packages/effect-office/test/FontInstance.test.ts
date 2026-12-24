import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Str from "effect/String"
import { readFileSync } from "node:fs"
import * as Font from "../src/Font.ts"
import * as Pdf from "../src/Pdf.ts"

// Made-up variable fonts, and how HarfBuzz shows them: see fixtures/producers/variable_fonts.py
const file = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(new URL(`./fixtures/produced/fonts/${name}`, import.meta.url)))
const read = (name: string) => Font.decode(file(name))

interface Flexed {
  readonly names: ReadonlyArray<string>
  readonly cases: ReadonlyArray<{
    readonly font: string
    readonly values: Readonly<Record<string, number>>
    readonly lines: ReadonlyArray<{
      readonly text: string
      readonly glyphs: ReadonlyArray<readonly [name: string, advance: number, x: number, y: number]>
    }>
    readonly outlines: Readonly<Record<string, ReadonlyArray<readonly [command: string, ...ReadonlyArray<number>]>>>
  }>
}

const flexed: Flexed = JSON.parse(new TextDecoder().decode(file("flexed.json")))

const numbersOf = (path: string): ReadonlyArray<number> => Arr.map(path.match(/-?[\d.]+/g) ?? [], Number)
const commandsOf = (path: string): string => Str.replace(/[^MLC]/g, "")(path)

describe("variable fonts", () => {
  it.effect("says what can be changed and which styles have names", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes-flex.ttf")
      assert.deepStrictEqual(font.axes, [
        { tag: "wght", name: "Weight", min: 100, default: 400, max: 900, hidden: false },
        { tag: "wdth", name: "Width", min: 75, default: 100, max: 100, hidden: false }
      ])
      assert.deepStrictEqual(font.instances, [
        { name: "Regular", values: { wght: 400, wdth: 100 } },
        { name: "Bold", values: { wght: 700, wdth: 100 } },
        { name: "Narrow Black", values: { wght: 900, wdth: 75 } }
      ])
      const plain = yield* read("boxes.ttf")
      assert.deepStrictEqual([plain.axes, plain.instances], [[], []])
    }))

  it.effect.each(flexed.cases)(
    "lays out $font at $values as HarfBuzz does",
    ({ font, lines, values }) =>
      Effect.gen(function*() {
        const placed = yield* Effect.flatMap(read(font), Font.instance(values))
        for (const { glyphs, text } of lines) {
          assert.deepStrictEqual(
            Arr.map(
              Font.shape(placed, text),
              (glyph) => [flexed.names[glyph.id], glyph.xAdvance, glyph.xOffset, glyph.yOffset]
            ),
            Arr.map(glyphs, (glyph) => [...glyph])
          )
        }
      })
  )

  it.effect.each(flexed.cases)(
    "draws $font at $values as HarfBuzz does",
    ({ font, outlines, values }) =>
      Effect.gen(function*() {
        const placed = yield* Effect.flatMap(read(font), Font.instance(values))
        for (const [char, expected] of Object.entries(outlines)) {
          // Without the lines that go back to where they started
          const path = Str.replace(/M(\S+ \S+?)([LC][^Z]*)L\1Z/g, "M$1$2Z")(Font.path(placed, char, { size: 1000 }))
          assert.strictEqual(commandsOf(path), Arr.join(Arr.map(expected, ([command]) => command), ""))
          const wanted = Arr.flatMap(expected, ([, ...numbers]) => numbers)
          for (const [i, number] of numbersOf(path).entries()) {
            // Points of a file are whole numbers, and y goes down in a path
            assert.closeTo(i % 2 === 0 ? number : -number, wanted[i]!, 1.01)
          }
        }
      })
  )

  it.effect("names a style as the font does, or by its values", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes-flex.ttf")
      const named = (values: Readonly<Record<string, number>>) =>
        Effect.map(
          Font.instance(font, values),
          ({ family, fullName, postScriptName, style, weight }) => [family, style, fullName, postScriptName, weight]
        )
      const bold = yield* named({ wght: 700 })
      assert.deepStrictEqual(bold, [
        "Boxes Flex",
        "Bold",
        "Boxes Flex Bold",
        "BoxesFlex-Bold",
        700
      ])
      const between = yield* named({ wght: 650, wdth: 87.5 })
      assert.deepStrictEqual(between, [
        "Boxes Flex",
        "wght 650 wdth 87.5",
        "Boxes Flex wght 650 wdth 87.5",
        "BoxesFlex_650wght_87.5wdth",
        650
      ])
    }))

  it.effect("gives a font that no longer varies, with its own measures", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes-flex.ttf")
      const heavy = yield* Font.instance(font, { wght: 900 })
      assert.deepStrictEqual([heavy.axes, heavy.instances], [[], []])
      assert.deepStrictEqual([font.capHeight, heavy.capHeight, heavy.xHeight], [700, 733, 533])
      const again = yield* Effect.flatMap(Font.encode(heavy), Font.decode)
      assert.strictEqual(Font.path(again, "Ao", { size: 20 }), Font.path(heavy, "Ao", { size: 20 }))
    }))

  it.effect.each<readonly [values: Readonly<Record<string, number>>, message: string]>([
    [{ slnt: 10 }, "The font has no axis \"slnt\", only \"wght\", \"wdth\""],
    [{ wght: 950 }, "The axis \"wght\" of the font goes from 100 to 900, not to 950"],
    [{ wght: Number.NaN }, "The axis \"wght\" of the font goes from 100 to 900, not to NaN"]
  ])("does not take %j", ([values, message]) =>
    Effect.gen(function*() {
      const error = yield* read("boxes-flex.ttf").pipe(Effect.flatMap(Font.instance(values)), Effect.flip)
      assert.include(error.message, message)
    }))

  it.effect("fails for a font that does not vary", () =>
    Effect.gen(function*() {
      const error = yield* read("boxes.ttf").pipe(Effect.flatMap(Font.instance({ wght: 700 })), Effect.flip)
      assert.include(error.message, "it is not a variable font")
    }))

  it.effect.each(["boxes-flex.ttf", "boxes-flex.otf"])(
    "embeds weights of %s in a PDF",
    (name) =>
      Effect.gen(function*() {
        const font = yield* read(name)
        const heavy = yield* Font.instance(font, { wght: 900 })
        const pdf = yield* Pdf.empty.pipe(
          Pdf.registerFont("Text", font),
          Pdf.registerFont("Heading", heavy),
          Pdf.append([
            Pdf.page([Pdf.paragraph("AVo", { font: "Heading" }), Pdf.paragraph("oVA", { font: "Text" })])
          ]),
          Pdf.encode
        )
        const [page] = yield* Effect.flatMap(Pdf.decode(pdf), Pdf.textContent)
        const runs = Arr.flatMap(page!.lines, (line) => line.runs)
        assert.deepStrictEqual(Arr.map(runs, ({ font, text }) => [text, font]), [
          ["AVo", heavy.postScriptName],
          ["oVA", font.postScriptName]
        ])
        for (const [i, own] of [heavy, font].entries()) {
          const { size, text, width } = runs[i]!
          assert.closeTo(width, Font.measure(own, text, { size }), 0.05)
        }
      })
  )

  it.effect("cuts down a font with outlines of the newer kind", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes-flex.otf")
      const small = yield* Font.subset(font, "AV")
      assert.strictEqual(Font.path(small, "AV", { size: 30 }), Font.path(font, "AV", { size: 30 }))
      assert.isFalse(Font.supports(small, "o"))
    }))

  it.effect("does not break on a damaged font", () =>
    Effect.gen(function*() {
      for (const name of ["boxes-flex.ttf", "boxes-flex.otf"]) {
        const whole = file(name)
        for (let at = 300; at < whole.length; at += 97) {
          const damaged = whole.slice()
          damaged.fill(0xff, at, at + 8)
          // A defect would fail the test
          yield* Font.decode(damaged).pipe(Effect.flatMap(Font.instance({ wght: 650 })), Effect.ignore)
        }
      }
    }))
})
