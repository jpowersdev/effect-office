import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import { readFileSync } from "node:fs"
import * as Font from "../src/Font.ts"
import * as Pdf from "../src/Pdf.ts"
import * as Pptx from "../src/Pptx.ts"

// Made-up fonts, and how HarfBuzz lays out text in them: see fixtures/producers/fonts.py
const file = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(new URL(`./fixtures/produced/fonts/${name}`, import.meta.url)))
const read = (name: string) => Font.decode(file(name))

interface Shaped {
  readonly names: ReadonlyArray<string>
  readonly cases: ReadonlyArray<{
    readonly font: string
    readonly text: string
    readonly features: Readonly<Record<string, boolean | number>>
    readonly language: string
    readonly glyphs: ReadonlyArray<readonly [name: string, x: number, y: number]>
    readonly width: number
  }>
  readonly vertical: ReadonlyArray<{
    readonly font: string
    readonly text: string
    readonly features: Readonly<Record<string, boolean | number>>
    readonly glyphs: ReadonlyArray<readonly [name: string, x: number, y: number]>
    readonly height: number
  }>
}

const shaped: Shaped = JSON.parse(new TextDecoder().decode(file("shaped.json")))

const placed = (glyphs: ReadonlyArray<Font.Glyph>) => {
  let x = 0
  return Arr.map(glyphs, (glyph) => {
    const at = [shaped.names[glyph.id]!, x + glyph.xOffset, glyph.yOffset] as const
    x += glyph.xAdvance
    return at
  })
}

const placedDown = (glyphs: ReadonlyArray<Font.Glyph>) => {
  let y = 0
  return Arr.map(glyphs, (glyph) => {
    const at = [shaped.names[glyph.id]!, glyph.xOffset, y + glyph.yOffset] as const
    y += glyph.yAdvance
    return at
  })
}

const texts = (glyphs: ReadonlyArray<Font.Glyph>) => Arr.map(glyphs, (glyph) => glyph.text)

describe("reading fonts", () => {
  it.effect("reads what a font says about itself", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes.ttf")
      assert.strictEqual(font.family, "Boxes")
      assert.strictEqual(font.style, "Medium")
      assert.strictEqual(font.postScriptName, "Boxes-Medium")
      assert.strictEqual(font.weight, 500)
      assert.isFalse(font.italic)
      assert.deepStrictEqual([font.unitsPerEm, font.ascent, font.descent, font.lineGap], [1000, 800, -200, 90])
      assert.includeMembers([...font.features], ["liga", "smcp", "kern", "mark"])
    }))

  it.effect.each(["boxes.woff", "boxes.woff2", "boxes.ttc"])(
    "reads %s as the same font as the TTF",
    (name) =>
      Effect.gen(function*() {
        const plain = yield* read("boxes.ttf")
        const font = yield* read(name)
        const text = "AVATAR office x\u0301 \u00e9"
        assert.deepStrictEqual(Font.shape(font, text), Font.shape(plain, text))
        assert.strictEqual(Font.path(font, text, { size: 20 }), Font.path(plain, text, { size: 20 }))
      })
  )

  it.effect("reads a WOFF2 font with cubic outlines", () =>
    Effect.gen(function*() {
      const plain = yield* read("boxes.otf")
      const font = yield* read("boxes-cubic.woff2")
      assert.strictEqual(Font.path(font, "office", { size: 20 }), Font.path(plain, "office", { size: 20 }))
    }))

  it.effect("reads every font of a collection", () =>
    Effect.gen(function*() {
      const fonts = yield* Font.decodeAll(file("boxes.ttc"))
      assert.deepStrictEqual(Arr.map(fonts, (font) => font.family), ["Boxes", "Boxes Cubic"])
      const second = fonts[1]!
      const own = yield* Font.encode(second).pipe(Effect.flatMap(Font.decode))
      assert.strictEqual(own.family, "Boxes Cubic")
      assert.strictEqual(Font.path(own, "ace", { size: 10 }), Font.path(second, "ace", { size: 10 }))
    }))

  it.effect("fails on a file that is not a font, or is cut short", () =>
    Effect.gen(function*() {
      const failures = yield* Effect.forEach(
        [new Uint8Array([1, 2, 3]), file("boxes.ttf").slice(0, 400), file("boxes.woff2").slice(0, 600)],
        (bytes) => Effect.flip(Font.decode(bytes)),
        { concurrency: 1 }
      )
      assert.deepStrictEqual(Arr.map(failures, (failure) => failure.reason._tag), [
        "Unsupported",
        "Unsupported",
        "Unsupported"
      ])
    }))
})

describe("shaping", () => {
  it.effect.each(shaped.cases)(
    "lays out $text in $font ($language) as HarfBuzz does",
    (expected) =>
      Effect.gen(function*() {
        const font = yield* read(expected.font)
        const { features, language, text } = expected
        const glyphs = Font.shape(font, text, { features, language })
        assert.deepStrictEqual(placed(glyphs), Arr.map(expected.glyphs, ([name, x, y]) => [name, x, y] as const))
        assert.strictEqual(Num.sumAll(Arr.map(glyphs, (glyph) => glyph.xAdvance)), expected.width)
      })
  )

  it.effect("says which characters each glyph stands for", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes.ttf")
      assert.deepStrictEqual(texts(Font.shape(font, "office e\u0301 x\u0301")), [
        "o",
        "ffi",
        "c",
        "e",
        " ",
        "e\u0301",
        " ",
        "x",
        "\u0301"
      ])
    }))

  it.effect("supports text it has glyphs for", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes.ttf")
      assert.isTrue(Font.supports(font, "of\u00adfice\u200b"))
      assert.isFalse(Font.supports(font, "office \u4e2d"))
    }))
})

describe("vertical text", () => {
  const vertical = { writingMode: "vertical-rl" } as const
  const upright = { ...vertical, textOrientation: "upright" } as const

  it.effect.each(shaped.vertical)(
    "lays out $text upright in $font with $features as HarfBuzz does",
    (expected) =>
      Effect.gen(function*() {
        const font = yield* read(expected.font)
        const { features, text } = expected
        const glyphs = Font.shape(font, text, { ...upright, features })
        assert.deepStrictEqual(placedDown(glyphs), Arr.map(expected.glyphs, ([name, x, y]) => [name, x, y] as const))
        assert.isTrue(Arr.every(glyphs, (glyph) => glyph.xAdvance === 0 && !glyph.sideways))
        assert.strictEqual(Font.measure(font, text, { ...upright, features, size: 1000 }), expected.height)
      })
  )

  it.effect("stands each letter as Unicode says, or as the font lets it", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes-tall.ttf")
      const shape = (text: string, textOrientation?: Font.TextOrientation) =>
        Arr.map(
          Font.shape(font, text, { ...vertical, textOrientation }),
          (glyph) => `${shaped.names[glyph.id]!}${glyph.sideways ? " sideways" : ""}`
        )
      // The bracket has no form of its own for vertical text, so it is turned instead
      assert.deepStrictEqual(shape("\u4e00fi\u3001\uff08"), [
        "ichi",
        "f_i sideways",
        "comma-ja.vert",
        "bracket sideways"
      ])
      assert.deepStrictEqual(shape("\u3001a", "sideways"), ["comma-ja sideways", "a sideways"])
      assert.deepStrictEqual(shape("\u182ea", "upright"), ["ma sideways", "a"])
    }))

  it.effect("puts the middle of sideways letters on the line", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes-tall.ttf")
      const [glyph] = Font.shape(font, "a", vertical)
      // Letters reach from 200 under the baseline to 800 over it
      assert.deepStrictEqual([glyph!.xOffset, glyph!.yOffset, glyph!.yAdvance], [-300, 0, -500])
    }))

  it.effect("draws, measures and breaks lines down the page", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes-tall.ttf")
      const options = { ...vertical, size: 10 }
      assert.strictEqual(
        Font.path(font, "\u4e00a", { ...options, x: 50, y: 20 }),
        "M45.4 26.1L45.4 20.9L54.6 20.9L54.6 26.1L45.4 26.1ZM47 27.4L51.8 27.4C52.067 28.8 52.067 30.2 51.8 31.6L47 31.6L47 27.4Z"
      )
      assert.strictEqual(Font.measure(font, "\u4e00a", { ...options, characterSpacing: 1 }), 14)
      assert.deepStrictEqual(
        Font.breakLines(font, "\u4e00\u4e09\u3001\u3053\u4e00", { ...options, width: 23 }),
        ["\u4e00\u4e09\u3001", "\u3053\u4e00"]
      )
    }))

  it.effect.each(["boxes-tall.ttf", "boxes-tall.otf"])(
    "cuts %s down with its forms and measures for vertical text",
    (name) =>
      Effect.gen(function*() {
        const font = yield* read(name)
        const text = "\u4e00\u4e09\u3001"
        const cut = yield* Font.subset(font, text).pipe(
          Effect.flatMap(Font.encode({ format: "sfnt" })),
          Effect.flatMap(Font.decode)
        )
        assert.deepStrictEqual(Font.shape(cut, text, upright), Font.shape(font, text, upright))
        assert.strictEqual(
          Font.path(cut, text, { ...upright, size: 9 }),
          Font.path(font, text, { ...upright, size: 9 })
        )
      })
  )
})

describe("measuring and breaking", () => {
  it.effect("measures with kerning, ligatures and character spacing", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes.ttf")
      assert.closeTo(Font.measure(font, "AV", { size: 10 }), 13, 1e-9)
      assert.closeTo(Font.measure(font, "fi", { size: 10 }), 5.2, 1e-9)
      // Letters set apart are not joined
      assert.closeTo(Font.measure(font, "fi", { size: 10, characterSpacing: 1 }), 5.4 + 2, 1e-9)
    }))

  it.effect("breaks lines that fit a width", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes.ttf")
      const width = Font.measure(font, "office", { size: 10 })
      assert.deepStrictEqual(Font.breakLines(font, "office office a", { size: 10, width }), ["office", "office", "a"])
    }))

  it.effect("hyphenates when asked to", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes.ttf")
      const lines = Font.breakLines(font, "office", { size: 10, width: 18, hyphenate: () => ["of", "fice"] })
      assert.deepStrictEqual(lines, ["of-", "fice"])
    }))
})

describe("outlines", () => {
  it.effect("draws text as SVG path data, down the page", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes.ttf")
      assert.strictEqual(
        Font.path(font, "AV", { size: 10, x: 1, y: 20 }),
        "M1.4 20L1.4 13L7.6 13L7.6 20L1.4 20ZM7.6 20L7.6 13.1L13.6 13.1L13.6 20L7.6 20Z"
      )
      assert.strictEqual(Font.path(font, " ", { size: 10 }), "")
    }))
})

describe("writing fonts", () => {
  it.effect.each(["sfnt", "woff", "woff2"] as const)(
    "writes %s that reads back the same",
    (format) =>
      Effect.gen(function*() {
        for (const name of ["boxes.ttf", "boxes.otf"]) {
          const font = yield* read(name)
          const back = yield* Font.encode(font, { format }).pipe(Effect.flatMap(Font.decode))
          assert.strictEqual(back.fullName, font.fullName)
          assert.strictEqual(
            Font.path(back, "office \u00e9", { size: 9 }),
            Font.path(font, "office \u00e9", { size: 9 })
          )
        }
      })
  )

  it.effect.each(["boxes.ttf", "boxes.otf"])(
    "cuts %s down to the characters of a text",
    (name) =>
      Effect.gen(function*() {
        const font = yield* read(name)
        const cut = yield* Font.subset(font, "ofa\u00e9 ").pipe(
          Effect.flatMap(Font.encode({ format: "sfnt" })),
          Effect.flatMap(Font.decode)
        )
        const text = "off \u00e9"
        assert.deepStrictEqual(Font.shape(cut, text), Font.shape(font, text))
        assert.strictEqual(Font.path(cut, text, { size: 9 }), Font.path(font, text, { size: 9 }))
        // Other forms of its characters stay, other characters go
        const small = { size: 9, features: { smcp: true } }
        assert.strictEqual(Font.path(cut, "a", small), Font.path(font, "a", small))
        assert.isFalse(Font.supports(cut, "T"))
        assert.isBelow((yield* Font.encode(cut)).length, (yield* Font.encode(font)).length)
      })
  )

  it.effect("keeps the glyphs that variation selectors pick", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes-older.ttf")
      const text = "a\ufe00a x\ufe01"
      const small = yield* Font.subset(font, text).pipe(
        Effect.flatMap(Font.encode({ format: "sfnt" })),
        Effect.flatMap(Font.decode)
      )
      assert.deepStrictEqual(placed(Font.shape(small, text)), placed(Font.shape(font, text)))
      assert.notDeepEqual(placed(Font.shape(small, "a\ufe00")), placed(Font.shape(small, "a")))
    }))
})

describe("fonts in PDFs", () => {
  const written = (font: Uint8Array | Font.Font, ...lines: ReadonlyArray<Pdf.Paragraph>) =>
    Pdf.empty.pipe(Pdf.registerFont("Boxes", font), Pdf.append([Pdf.page(lines)]), Pdf.encode)
  const textOf = (bytes: Uint8Array) => Pdf.decode(bytes).pipe(Effect.flatMap(Pdf.text), Effect.map(Str.trim))

  it.effect.each(["boxes.ttf", "boxes.otf", "boxes.woff", "boxes.woff2", "boxes.ttc"])(
    "keeps the text of ligatures and accents with %s",
    (name) =>
      Effect.gen(function*() {
        const text = "office affa x\u0301 \u00e9"
        const bytes = yield* written(file(name), Pdf.paragraph(text, { font: "Boxes" }))
        const back = yield* textOf(bytes)
        assert.strictEqual(back, text)
      })
  )

  it.effect.each(["boxes.ttf", "boxes.otf"])(
    "tells characters that share a glyph of %s apart",
    (name) =>
      Effect.gen(function*() {
        const font = yield* read(name)
        const text = "a a\u00a0a"
        const bytes = yield* written(font, Pdf.paragraph(text, { font: "Boxes" }))
        const back = yield* textOf(bytes)
        assert.strictEqual(back, text)
      })
  )

  it.effect("measures ligatures and font features as it writes them", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes.ttf")
      const metrics = yield* Pdf.empty.pipe(Pdf.registerFont("Boxes", font), Pdf.textMetrics)
      const style = { font: "Boxes", size: 10 }
      assert.closeTo(metrics.width("ffi", style), 8, 1e-9)
      assert.closeTo(metrics.width("ffi", { ...style, fontFeatures: { liga: false } }), 8.4, 1e-9)
      assert.closeTo(metrics.width("11", { ...style, fontFeatures: { tnum: true } }), 10.8, 1e-9)
      assert.closeTo(metrics.width("ffi", { ...style, characterSpacing: 1 }), 11.4, 1e-9)
    }))

  it.effect.each(["boxes.ttf", "boxes.otf"])("draws text in %s as its outlines look", (name) =>
    Effect.gen(function*() {
      const font = yield* read(name)
      // Glyphs that touch would differ: their shared edge is blended twice as text
      const text = "office x\u0301 a\u00a0a"
      const draw = (op: Pdf.DrawOp) =>
        Pdf.empty.pipe(
          Pdf.registerFont("Boxes", font),
          Pdf.append([Pdf.page([Pdf.drawing(200, 40, [op], { origin: "top-left" })])]),
          Pdf.encode,
          Effect.flatMap(Pdf.decode),
          Effect.flatMap(Pdf.renderPage(1, { dpi: 72 }))
        )
      const shown = yield* draw({ op: "text", text, x: 10, y: 30, font: "Boxes", size: 16, color: "000000" })
      const outlined = yield* draw({ op: "path", d: Font.path(font, text, { size: 16, x: 10, y: 30 }), fill: "000000" })
      let most = 0
      for (let i = 0; i < shown.data.length; i++) most = Math.max(most, Math.abs(shown.data[i]! - outlined.data[i]!))
      assert.isBelow(most, 12)
      assert.isTrue(Arr.some(Arr.fromIterable(shown.data), (value) => value === 0))
    }))
})

describe("fonts for slides", () => {
  it.effect("takes a font that was read, and says how to pass a web font", () =>
    Effect.gen(function*() {
      const font = yield* read("boxes.woff2")
      assert.strictEqual(Pptx.registerFont(Pptx.empty, "Boxes", font).fonts?.length, 1)
      assert.throws(() => Pptx.registerFont(Pptx.empty, "Boxes", file("boxes.woff2")), /Font\.decode/)
    }))
})
