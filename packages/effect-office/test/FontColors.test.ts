import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Str from "effect/String"
import { readFileSync } from "node:fs"
import * as Font from "../src/Font.ts"
import { subsetSvg } from "../src/internal/colorGlyphs/svgGlyphs.ts"
import * as Pdf from "../src/Pdf.ts"

const file = (name: string) => new URL(`fixtures/produced/fonts/${name}`, import.meta.url)

const fontOf = (name: string) => Font.decode(new Uint8Array(readFileSync(file(name))))

/** A page of 90 by 100 with one glyph as large as the page. */
const pageOf = (font: Font.Font, text: string, op: object = {}) =>
  Pdf.encode(
    Pdf.empty.pipe(
      Pdf.registerFont("F", font),
      Pdf.append([
        Pdf.page([
          Pdf.drawing(90, 100, [{ op: "text", text, x: 0, y: 20, size: 100, font: "F", color: "000000", ...op }])
        ], { width: 90, height: 100, margin: 0 })
      ])
    )
  )

/** The colors in the middle of squares of 10 points, by row from the top. */
const squaresOf = Effect.fnUntraced(function*(bytes: Uint8Array) {
  const page = yield* Pdf.decode(bytes).pipe(Effect.flatMap(Pdf.renderPage(1, { dpi: 144 })))
  return Arr.makeBy(10, (y) =>
    Arr.makeBy(9, (x) => {
      const at = ((y * 20 + 10) * page.width + x * 20 + 10) * 4
      return Arr.fromIterable(page.data.subarray(at, at + 3))
    }))
})

const shownAs = (rows: ReadonlyArray<ReadonlyArray<ReadonlyArray<number>>>, names: Readonly<Record<string, string>>) =>
  Arr.map(rows, (row) =>
    Arr.join(
      Arr.map(row, (color) => {
        const hex = Arr.join(Arr.map(color, (part) => Str.padStart(2, "0")(part.toString(16))), "")
        return names[hex] ?? hex
      }),
      ""
    ))

const partsOf = (hex: string) => Arr.map([0, 2, 4], (at) => Number.parseInt(Str.slice(at, at + 2)(hex), 16))

const lettersOf = (font: Font.Font, text: string, names: Readonly<Record<string, string>>) =>
  pageOf(font, text).pipe(Effect.flatMap(squaresOf), Effect.map((rows) => shownAs(rows, { ffffff: ".", ...names })))

interface Case {
  readonly font: string
  readonly text: string
  readonly name: string
  readonly options: ReadonlyArray<string>
  readonly colors: string
}

const cases = JSON.parse(readFileSync(file("colored.json"), "utf8")) as ReadonlyArray<Case>

/** The font as the options of HarfBuzz's tools ask for. */
const fontFor = ({ font, options }: Case) =>
  Effect.flatMap(fontOf(font), (own) => {
    if (options[0] === "--font-palette") return Font.recolor(own, { palette: Number(options[1]) })
    if (options[0] === "--variations") return Font.instance(own, { wght: Number(Str.slice(5)(options[1]!)) })
    return Effect.succeed(own)
  })

describe("glyphs in color", () => {
  it.effect("shows the same colors as HarfBuzz", () =>
    Effect.gen(function*() {
      const others: Array<string> = []
      for (const one of cases) {
        const squares = yield* fontFor(one).pipe(
          Effect.flatMap((font) => pageOf(font, one.text)),
          Effect.flatMap(squaresOf)
        )
        const wanted = Arr.map(Str.split(" ")(one.colors), (row) => Arr.map(Str.split(",")(row), partsOf))
        const most = Math.max(
          ...Arr.flatMap(
            wanted,
            (row, y) =>
              Arr.flatMap(row, (color, x) => Arr.map(color, (part, i) => Math.abs(part - squares[y]![x]![i]!)))
          )
        )
        if (most > 14) others.push(`${one.font} ${one.name} ${Arr.join(one.options, " ")}: ${most}`)
      }
      assert.deepStrictEqual(others, [])
    }))

  const pictureColors = {
    "cc1a1a": "r",
    "1a9933": "g",
    "1a33cc": "b",
    "f8df8c": "y",
    "800080": "p",
    "008080": "t",
    "ff8000": "o"
  }

  it.effect("places the pictures of Apple's fonts, also turned around", () =>
    Effect.gen(function*() {
      const font = yield* fontOf("color-sbix.ttf")
      const shown = yield* Effect.forEach(Array.from("acde"), (text) => lettersOf(font, text, pictureColors), {
        concurrency: 1
      })
      const face = [
        ".........",
        ...Arr.replicate("rrrrgggg.", 4),
        ...Arr.replicate("bbbbyyyy.", 4),
        "........."
      ]
      const turned = [
        ".........",
        ...Arr.replicate("ggggrrrr.", 4),
        ...Arr.replicate("yyyybbbb.", 4),
        "........."
      ]
      // Placed from the corner of its outline
      const raised = [
        ...Arr.replicate("..ppppptt", 3),
        ...Arr.replicate("..ooooo..", 3),
        ...Arr.replicate(".........", 4)
      ]
      // The second stands for the first
      assert.deepStrictEqual(shown, [face, face, turned, raised])
    }))

  it.effect("places the pictures of Google's older fonts, in each form of their index", () =>
    Effect.gen(function*() {
      const font = yield* fontOf("color-cbdt.ttf")
      const shown = yield* Effect.forEach(Array.from("abcde"), (text) => lettersOf(font, text, pictureColors), {
        concurrency: 1
      })
      const large = [
        ".........",
        ...Arr.replicate(".rrrrgggg", 4),
        ...Arr.replicate(".bbbbyyyy", 4),
        "........."
      ]
      const small = [
        ".........",
        ...Arr.replicate(".pppppttt", 3),
        ...Arr.replicate(".ooooo...", 3),
        ...Arr.replicate(".........", 3)
      ]
      assert.deepStrictEqual(shown, [large, small, large, small, large])
    }))

  it.effect("draws SVG glyphs with styles, palettes and currentColor", () =>
    Effect.gen(function*() {
      const font = yield* fontOf("color-svg.ttf")
      const shown = yield* lettersOf(font, "b", {
        "102fd0": "a",
        "1a9933": "1",
        "ffa500": "o",
        "800080": "p",
        "008080": "t"
      })
      assert.deepStrictEqual(shown, [
        ".........",
        ...Arr.replicate(".aaa111..", 3),
        ...Arr.replicate(".oooppp..", 3),
        ".........",
        "ttttttttt",
        "........."
      ])
    }))

  it.effect("draws SVG glyphs with masks, pictures and a viewBox", () =>
    Effect.gen(function*() {
      const font = yield* fontOf("color-svg.ttf")
      const shown = yield* Effect.forEach(
        Array.from("ghi"),
        (text) => lettersOf(font, text, { ...pictureColors, "008000": "G", "7fbf7f": "H", "ff6347": "T" }),
        { concurrency: 1 }
      )
      assert.deepStrictEqual(shown, [
        [".........", ...Arr.replicate(".GGGHHHH.", 7), ...Arr.replicate(".........", 2)],
        [
          ".........",
          ...Arr.replicate(".rrrggg..", 3),
          ...Arr.replicate(".bbbyyy..", 3),
          ...Arr.replicate(".........", 3)
        ],
        [".........", ...Arr.replicate(".TTTTTTT.", 7), ...Arr.replicate(".........", 2)]
      ])
    }))

  // Preview and Safari misplace the masks of glyphs anywhere else
  it.effect("writes glyphs in color in the space of the page", () =>
    Effect.gen(function*() {
      const font = yield* fontOf("color-paint.ttf")
      const plain = yield* pageOf(font, "a").pipe(Effect.flatMap(squaresOf))
      const turned = yield* Pdf.encode(
        Pdf.empty.pipe(
          Pdf.registerFont("F", font),
          Pdf.append([
            Pdf.page([
              Pdf.drawing(90, 100, [{
                op: "group",
                transform: [{ scale: [2, 4] }],
                ops: [{
                  op: "group",
                  transform: [{ scale: [0.5, 0.25] }],
                  ops: [{ op: "text", text: "a", x: 0, y: 80, size: 100, font: "F" }]
                }]
              }], { origin: "top-left" })
            ], { width: 90, height: 100, margin: 0 })
          ])
        )
      )
      const shown = yield* squaresOf(turned)
      assert.deepStrictEqual(shown, plain)
    }))

  it.effect("mixes a glyph as a whole with what is under text that is not opaque", () =>
    Effect.gen(function*() {
      const font = yield* fontOf("color-sbix.ttf")
      const rows = yield* pageOf(font, "a", { opacity: 0.5 }).pipe(Effect.flatMap(squaresOf))
      assert.deepStrictEqual(rows[1]![0], [230, 140, 140])
    }))

  it.effect("keeps the text of glyphs in color, beside other letters", () =>
    Effect.gen(function*() {
      const font = yield* fontOf("color-paint.ttf")
      const bytes = yield* Pdf.encode(
        Pdf.empty.pipe(Pdf.registerFont("F", font), Pdf.append([Pdf.page([Pdf.paragraph("dad f", { font: "F" })])]))
      )
      const text = yield* Pdf.decode(bytes).pipe(Effect.flatMap(Pdf.extractText))
      assert.deepStrictEqual(text, ["dad f"])
    }))
})

describe("vertical text", () => {
  it.effect("hangs glyphs from the tops of their layers and pictures, as HarfBuzz does", () =>
    Effect.gen(function*() {
      const shape = Effect.fnUntraced(function*(name: string, text: string) {
        const font = yield* fontOf(name)
        const glyphs = Font.shape(font, text, { writingMode: "vertical-rl", textOrientation: "upright" })
        return Arr.map(glyphs, ({ xOffset, yAdvance, yOffset }) => [xOffset, yOffset, yAdvance])
      })
      const shown = yield* Effect.all([
        shape("color-sbix.ttf", "a"),
        shape("color-cbdt.ttf", "a"),
        shape("color-layers.ttf", "O"),
        shape("color-paint.ttf", "a")
      ], { concurrency: 1 })
      assert.deepStrictEqual(shown, [
        [[-450, -800, -1000]],
        [[-450, -800, -1000]],
        [[-450, -850, -1000]],
        [[-450, -850, -1000]]
      ])
    }))

  it.effect("keeps the parts of an emoji together", () =>
    Effect.gen(function*() {
      const font = yield* fontOf("color-sbix.ttf")
      const sideways = (text: string) =>
        Arr.map(Font.shape(font, text, { writingMode: "vertical-rl" }), (glyph) => glyph.sideways)
      assert.deepStrictEqual(sideways("\u27a1"), [true])
      assert.deepStrictEqual(sideways("\u{1f3c3}\u200d\u27a1"), [false, false])
    }))
})

describe("svg", () => {
  it.effect("draws layers in their colors, and the rest in the color of the text", () =>
    Effect.gen(function*() {
      const font = yield* fontOf("color-layers.ttf")
      const markup = yield* Font.svg(font, "O", { size: 10, y: 10, color: "0F766E" })
      assert.deepStrictEqual(
        Arr.map(Arr.fromIterable(Str.matchAll(/fill="([^"]+)"/g)(markup)), ([, fill]) => fill),
        ["#cc1a1a", "#f2bf1a", "#000000", "#0f766e"]
      )
    }))

  it.effect("fails for a color it cannot read", () =>
    Effect.gen(function*() {
      const font = yield* fontOf("color-layers.ttf")
      const error = yield* Effect.flip(Font.svg(font, "O", { size: 10, color: "teal" }))
      assert.strictEqual(error.reason._tag, "Unsupported")
    }))
})

describe("palettes", () => {
  it.effect("tells the palettes of a font", () =>
    Effect.gen(function*() {
      const font = yield* fontOf("color-paint.ttf")
      assert.isTrue(font.hasColors)
      assert.deepStrictEqual(Arr.map(font.palettes, ({ colors }) => Arr.take(colors, 2)), [
        ["CC1A1A", "1A9933"],
        ["800080", "008080"]
      ])
    }))

  it.effect("writes glyphs with other colors", () =>
    Effect.gen(function*() {
      const font = yield* fontOf("color-layers.ttf")
      const markup = yield* Font.recolor(font, { colors: { 3: "ABCDEF" } }).pipe(
        Effect.flatMap(Font.svg("O", { size: 10 }))
      )
      assert.include(markup, "#abcdef")
      assert.notInclude(markup, "#f2bf1a")
    }))

  it.effect("fails for a palette or a color the font does not have", () =>
    Effect.gen(function*() {
      const [colored, plain] = yield* Effect.all([fontOf("color-layers.ttf"), fontOf("color-sbix.ttf")], {
        concurrency: 1
      })
      const errors = yield* Effect.all([
        Effect.flip(Font.recolor(colored, { palette: 9 })),
        Effect.flip(Font.recolor(colored, { colors: { 99: "000000" } })),
        Effect.flip(Font.recolor(plain, {}))
      ], { concurrency: 1 })
      assert.deepStrictEqual(Arr.map(errors, (error) => error.message), [
        "The font has no palette 9, only 0 to 1",
        "The palette of the font has no color 99, only 0 to 4",
        "The font has no palettes"
      ])
    }))
})

describe("subset", () => {
  it.effect("keeps the colors of the glyphs that stay", () =>
    Effect.gen(function*() {
      const texts = [
        ["color-paint.ttf", "adfm"],
        ["color-layers.ttf", "O"],
        ["color-flex.ttf", "am"],
        ["color-sbix.ttf", "cd"],
        ["color-cbdt.ttf", "bd"],
        ["color-svg.ttf", "bdh"]
      ] as const
      for (const [name, text] of texts) {
        const font = yield* fontOf(name)
        const cut = yield* Font.subset(font, text).pipe(
          Effect.flatMap(Font.encode()),
          Effect.flatMap(Font.decode)
        )
        const [before, after] = yield* Effect.all([
          Font.svg(font, text, { size: 100 }),
          Font.svg(cut, text, { size: 100 })
        ], { concurrency: 1 })
        assert.strictEqual(after, before, name)
      }
    }))

  it.effect("leaves out the drawings of other glyphs that are in the same document", () =>
    Effect.gen(function*() {
      const svg = new TextEncoder().encode(
        `<svg xmlns="http://www.w3.org/2000/svg"><defs><g id="one"><path d="M0 0h1"/></g><g id="two"/></defs>` +
          `<g id="glyph1"><use href="#one"/></g><g><g id="glyph2"><path fill="url(#two)" d="M0 0h2"/></g></g></svg>`
      )
      const table = new Uint8Array(24 + svg.length)
      const view = new DataView(table.buffer)
      view.setUint32(2, 10)
      for (const [at, value] of [[10, 1], [12, 1], [14, 2]] as const) view.setUint16(at, value)
      view.setUint32(16, 14)
      view.setUint32(20, svg.length)
      table.set(svg, 24)
      const cut = yield* subsetSvg(table, new Set([1]))
      const text = new TextDecoder().decode(cut.subarray(24))
      assert.include(text, `id="glyph1"`)
      assert.include(text, `id="one"`)
      assert.notInclude(text, "glyph2")
      assert.notInclude(text, "two")
    }))
})
