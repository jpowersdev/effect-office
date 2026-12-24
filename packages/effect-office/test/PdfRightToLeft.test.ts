import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Str from "effect/String"
import { readFileSync } from "node:fs"
import * as Font from "../src/Font.ts"
import * as Pdf from "../src/Pdf.ts"

const fontFile = (name: string) =>
  new Uint8Array(readFileSync(new URL(`./fixtures/fonts/${name}-subset.ttf`, import.meta.url)))

const fonts = Pdf.empty.pipe(
  Pdf.registerFont("Hebrew", fontFile("NotoSansHebrew")),
  Pdf.registerFont("Arabic", fontFile("NotoNaskhArabic"))
)

const hebrew = { font: "Hebrew", size: 12 } as const
const arabic = { font: "Arabic", size: 12 } as const
const he = (text: string, options?: Pdf.ParagraphOptions) => Pdf.paragraph(text, { ...hebrew, ...options })
const long = "דוח שבועי של היחידה הוכן ביום ראשון וכולל 108.5 שעות עבודה של הצוות הסיעודי במחלקה הפנימית. "

/** The pages as written and read back. The content of a page is 504 points wide, from 54 to 558. */
const read = (doc: Pdf.Document) =>
  Pdf.encode(doc).pipe(Effect.flatMap((bytes) => Pdf.decode(bytes)), Effect.flatMap(Pdf.textContent))

const linesOf = (blocks: ReadonlyArray<Pdf.Block>, options?: { readonly direction?: "ltr" | "rtl" }) =>
  fonts.pipe(Pdf.append([Pdf.page(blocks, options)]), read, Effect.map(([page]) => page!.lines))

const close = (actual: number, expected: number) => assert.closeTo(actual, expected, 0.2)
const rightOf = (line: { readonly x: number; readonly width: number }) => line.x + line.width

/** Where the first glyph of a line that shows some text is. */
const placeOf = (line: Pdf.TextLine, text: string): number =>
  Arr.flatMap(line.runs, (run) => run.glyphs).find((glyph) => glyph.text === text)!.x

describe("lines from right to left", () => {
  it.effect("start at the right margin and read back in order", () =>
    Effect.gen(function*() {
      const [line] = yield* linesOf([he("דוח של 12 שעות (כולל לילה).")])
      assert.strictEqual(line!.text, "דוח של 12 שעות (כולל לילה).")
      assert.closeTo(rightOf(line!), 558, 1)
      assert.isAbove(placeOf(line!, "ד"), placeOf(line!, "1"))
      assert.isBelow(placeOf(line!, "1"), placeOf(line!, "2"))
      assert.isBelow(placeOf(line!, "."), placeOf(line!, "כ"))
    }))

  it.effect("keep words of the other direction in order across spans", () =>
    Effect.gen(function*() {
      const [line] = yield* linesOf([
        Pdf.paragraph([
          Pdf.span("שלום ", hebrew),
          Pdf.span("Unit ", { size: 12 }),
          Pdf.span("West", { bold: true }),
          Pdf.span(" עולם טוב.", hebrew)
        ])
      ])
      assert.strictEqual(line!.text, "שלום Unit West עולם טוב.")
      assert.isBelow(placeOf(line!, "ע"), placeOf(line!, "U"))
      assert.isBelow(placeOf(line!, "U"), placeOf(line!, "W"))
      assert.isBelow(placeOf(line!, "W"), placeOf(line!, "ש"))
    }))

  it.effect("follow the direction asked for over the first letter", () =>
    Effect.gen(function*() {
      const [left, right] = yield* linesOf([
        he("שלום.", { direction: "ltr" }),
        Pdf.paragraph("Unit 4B.", { direction: "rtl" })
      ])
      close(left!.x, 54)
      assert.isAbove(placeOf(left!, "."), placeOf(left!, "ש"))
      assert.closeTo(rightOf(right!), 558, 1)
      assert.isBelow(placeOf(right!, "."), placeOf(right!, "U"))
    }))

  it.effect("wrap, indent and justify from the right", () =>
    Effect.gen(function*() {
      const lines = yield* linesOf([he(Str.repeat(3)(long), { align: "justify", indent: 30 })])
      assert.strictEqual(Arr.join(Arr.map(lines, (line) => line.text), " "), Str.trim(Str.repeat(3)(long)))
      assert.closeTo(rightOf(lines[0]!), 528, 1)
      assert.closeTo(lines[0]!.x, 54, 1)
      assert.closeTo(rightOf(lines[1]!), 558, 1)
      assert.closeTo(rightOf(lines[lines.length - 1]!), 558, 1)
      assert.isAbove(lines[lines.length - 1]!.x, 60)
    }))

  it.effect("keep their direction where a page ends", () =>
    Effect.gen(function*() {
      const text = "Unit 4 West. " + Str.repeat(12)(long)
      const doc = yield* fonts.pipe(
        Pdf.appendFlow([Pdf.paragraph(text, { ...hebrew, direction: "rtl" })], { width: 400, height: 200, margin: 40 })
      )
      const pages = yield* read(doc)
      assert.isAbove(pages.length, 1)
      for (const { lines } of pages) for (const line of lines) assert.closeTo(rightOf(line), 360, 1)
    }))
})

describe("Arabic writing", () => {
  const face = Font.decode(fontFile("NotoNaskhArabic"))

  it.effect("joins letters across spans of different colors", () =>
    Effect.gen(function*() {
      const font = yield* face
      const word = "العربية"
      const [line] = yield* linesOf([
        Pdf.paragraph([
          Pdf.span("العر", { ...arabic, color: "C00000" }),
          Pdf.span("بية", { ...arabic, color: "0000C0" })
        ])
      ])
      assert.strictEqual(line!.text, word)
      assert.closeTo(line!.width, Font.measure(font, word, { size: 12 }), 0.3)
    }))

  it.effect("is not torn apart by letter spacing", () =>
    Effect.gen(function*() {
      const font = yield* face
      assert.strictEqual(
        Font.measure(font, "العربية", { size: 12, characterSpacing: 3 }),
        Font.measure(font, "العربية", { size: 12 })
      )
      const [line] = yield* linesOf([Pdf.paragraph("العربية", { ...arabic, characterSpacing: 3 })])
      assert.closeTo(line!.width, Font.measure(font, "العربية", { size: 12 }), 0.3)
    }))
})

describe("blocks from right to left", () => {
  it.effect("have list markers on the right of their items", () =>
    Effect.gen(function*() {
      const lines = yield* linesOf([
        Pdf.numbered([Pdf.span("ראשון", hebrew), Pdf.span("שני", hebrew)], { direction: "rtl" })
      ])
      const text = Arr.join(Arr.map(lines, (line) => line.text), "\n")
      assert.include(text, "ראשון")
      assert.isAbove(placeOf(lines[0]!, "1"), placeOf(lines[0]!, "ר"))
    }))

  it.effect("have a table's first column on the right", () =>
    Effect.gen(function*() {
      const [line] = yield* linesOf([Pdf.table([["A", "B", "C"]], { direction: "rtl" })])
      assert.isAbove(placeOf(line!, "A"), placeOf(line!, "B"))
      assert.isAbove(placeOf(line!, "B"), placeOf(line!, "C"))
    }))

  it.effect("have a row's first box on the right", () =>
    Effect.gen(function*() {
      const [line] = yield* linesOf([
        Pdf.box([Pdf.box([Pdf.paragraph("A")]), Pdf.box([Pdf.paragraph("B")])], {
          direction: "row",
          gap: 20,
          rightToLeft: true
        })
      ])
      assert.isAbove(placeOf(line!, "A"), placeOf(line!, "B"))
    }))

  it.effect("take the direction of their page, unless they have their own", () =>
    Effect.gen(function*() {
      const lines = yield* linesOf([
        Pdf.paragraph("A"),
        Pdf.table([["B", "C"]]),
        Pdf.paragraph("D", { direction: "ltr" })
      ], { direction: "rtl" })
      assert.closeTo(rightOf(lines[0]!), 558, 1)
      assert.isAbove(placeOf(lines[1]!, "B"), placeOf(lines[1]!, "C"))
      close(lines[2]!.x, 54)
    }))

  it.effect("fill columns of text from the right", () =>
    Effect.gen(function*() {
      const blocks = Arr.makeBy(30, (i) => Pdf.paragraph(`N${i}`))
      const doc = yield* Pdf.appendFlow(Pdf.empty, blocks, { width: 400, height: 300, columns: 2, direction: "rtl" })
      const [page] = yield* read(doc)
      const runs = Arr.flatMap(page!.lines, (line) => line.runs)
      const first = runs.find((run) => run.text === "N0")!
      assert.isAbove(first.x, 200)
      assert.isTrue(Arr.some(runs, (run) => run.x < 200))
    }))
})

describe("measuring from right to left", () => {
  it.effect("gives lines in reading order with their direction", () =>
    Effect.gen(function*() {
      const metrics = yield* Pdf.textMetrics(fonts)
      const { lines } = metrics.layout(long, { ...hebrew, width: 200 })
      assert.strictEqual(Arr.join(Arr.map(lines, (line) => Str.trim(line.text)), " "), Str.trim(long))
      assert.isTrue(Arr.every(lines, (line) => line.direction === "rtl"))
      assert.strictEqual(metrics.layout("Unit 4", { width: 200 }).lines[0]!.direction, "ltr")
    }))

  it.effect("keeps points with their letter when a word is cut", () =>
    Effect.gen(function*() {
      const metrics = yield* Pdf.textMetrics(fonts)
      const { lines } = metrics.layout("שָׁלוֹםשָׁלוֹםשָׁלוֹם", { ...hebrew, width: 14 })
      assert.isAbove(lines.length, 3)
      for (const line of lines) assert.notMatch(line.text, /^\p{M}/u)
    }))

  it.effect("shapes text along the direction asked for", () =>
    Effect.gen(function*() {
      const font = yield* Font.decode(fontFile("NotoSansHebrew"))
      const textOf = (direction?: "ltr" | "rtl") =>
        Arr.map(Font.shape(font, "אב.", { direction }), (glyph) => glyph.text)
      assert.deepStrictEqual(textOf(), [".", "ב", "א"])
      assert.deepStrictEqual(textOf("ltr"), ["ב", "א", "."])
    }))
})
