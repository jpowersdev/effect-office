import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Str from "effect/String"
import { readFileSync } from "node:fs"
import * as Font from "../src/Font.ts"
import { type Coverage, divideByFont } from "../src/internal/fontList.ts"
import * as Pdf from "../src/Pdf.ts"

const fontOf = (name: string) =>
  Font.decode(new Uint8Array(readFileSync(new URL(`fixtures/produced/fonts/${name}`, import.meta.url))))

interface Fake extends Coverage {
  readonly name: string
}

/** A font that has the characters of `has`, all of them in color or none. */
const fake = (name: string, has: string, colored = false): Fake => ({
  name,
  has: (text) => Arr.every(Array.from(text), (char) => /[\ufe0e\ufe0f\u200d]/u.test(char) || Str.includes(char)(has)),
  isColored: () => colored
})

const text = fake("text", "abe 12©❤")
const emoji = fake("emoji", "12 ©❤👩💻🎉🇨🇭\u20e3", true)
const marks = fake("marks", "e\u0301")

const divided = (fonts: Arr.NonEmptyReadonlyArray<Fake>, value: string) =>
  Arr.map(divideByFont(fonts, value), (run) => [run.font.name, run.text])

describe("divideByFont", () => {
  it("takes each letter from the first font that has it", () => {
    assert.deepStrictEqual(divided([text, emoji], "ab 🎉 12"), [["text", "ab "], ["emoji", "🎉"], ["text", " 12"]])
  })

  it("keeps emoji of several characters whole", () => {
    assert.deepStrictEqual(divided([text, emoji], "a👩‍💻🇨🇭b"), [["text", "a"], ["emoji", "👩‍💻🇨🇭"], ["text", "b"]])
  })

  it("takes a sign from the font with colors only when it is written as an emoji", () => {
    assert.deepStrictEqual(divided([text, emoji], "❤"), [["text", "❤"]])
    assert.deepStrictEqual(divided([text, emoji], "❤\ufe0f"), [["emoji", "❤\ufe0f"]])
    assert.deepStrictEqual(divided([text, emoji], "1\ufe0f\u20e3"), [["emoji", "1\ufe0f\u20e3"]])
    assert.deepStrictEqual(divided([emoji, text], "❤\ufe0e"), [["text", "❤\ufe0e"]])
  })

  it("keeps a letter with its marks", () => {
    assert.deepStrictEqual(divided([text, marks], "be\u0301b"), [["text", "b"], ["marks", "e\u0301"], ["text", "b"]])
  })

  it("leaves a letter in its font when no font has its mark", () => {
    assert.deepStrictEqual(divided([marks, text], "a\u0301"), [["text", "a\u0301"]])
  })

  it("shows what no font has in the first font", () => {
    assert.deepStrictEqual(divided([text, emoji], "🎉漢"), [["emoji", "🎉"], ["text", "漢"]])
  })

  it("does not change fonts for text that shows nothing", () => {
    assert.deepStrictEqual(divided([text, emoji], "\u200b🎉\u00ad\n🎉"), [["emoji", "\u200b🎉\u00ad\n🎉"]])
    assert.deepStrictEqual(divided([text, emoji], "\n"), [["text", "\n"]])
    assert.deepStrictEqual(divided([text, emoji], ""), [])
  })
})

describe("runs", () => {
  it.effect("divides text among fonts", () =>
    Effect.gen(function*() {
      const letters = yield* fontOf("boxes.ttf")
      const pictures = yield* fontOf("color-sbix.ttf")
      const runs = Font.runs([letters, pictures], "ab fe\u0301")
      assert.deepStrictEqual(Arr.map(runs, (run) => run.text), ["a", "b", " fe\u0301"])
      assert.deepStrictEqual(Arr.map(runs, (run) => run.font === pictures), [false, true, false])
    }))
})

describe("a list of fonts in a PDF", () => {
  const documentWith = Effect.fnUntraced(function*(blocks: ReadonlyArray<Pdf.Block>) {
    const letters = yield* fontOf("boxes.ttf")
    const tall = yield* fontOf("boxes-tall.ttf")
    return Pdf.empty.pipe(
      Pdf.registerFont("Boxes", letters),
      Pdf.registerFont("Tall", tall),
      Pdf.append([Pdf.page(blocks)])
    )
  })

  /** The text of a document with the font it is in. */
  const written = (doc: Pdf.Document) =>
    Pdf.encode(doc).pipe(
      Effect.flatMap(Pdf.decode),
      Effect.flatMap(Pdf.textContent),
      Effect.map((pages) => Arr.flatMap(pages, (page) => Arr.map(page.runs, ({ font, text }) => ({ font, text }))))
    )

  it.effect("writes each letter in the first font that has it", () =>
    Effect.gen(function*() {
      const doc = yield* documentWith([Pdf.paragraph("Day 一三", { font: ["sans", "Tall"], bold: true })])
      const items = yield* written(doc)
      assert.deepStrictEqual(Arr.map(items, (item) => item.text), ["Day", "一三"])
      assert.strictEqual(items[0]!.font, "Helvetica-Bold")
    }))

  it.effect("measures as it writes", () =>
    Effect.gen(function*() {
      const metrics = yield* Effect.flatMap(documentWith([]), Pdf.textMetrics)
      const font = ["sans", "Tall"]
      assert.closeTo(
        metrics.width("Day一", { font }),
        metrics.width("Day", { font: "sans" }) + metrics.width("一", { font: "Tall" }),
        1e-9
      )
      assert.deepStrictEqual(metrics.font({ font }), metrics.font({ font: "sans" }))
    }))

  it.effect("ends shortened text in a font that has the ellipsis", () =>
    Effect.gen(function*() {
      const doc = yield* documentWith([
        Pdf.drawing(40, 14, [{
          op: "textBox",
          text: "一三一三一三一三一三",
          x: 0,
          y: 0,
          width: 40,
          height: 14,
          size: 10,
          font: ["Tall", "sans"],
          overflow: "ellipsis"
        }], { origin: "top-left" })
      ])
      const items = yield* written(doc)
      assert.deepStrictEqual(items[items.length - 1], { text: "…", font: "Helvetica" })
    }))
})
