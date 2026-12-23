import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Convert from "../src/Convert.ts"
import * as Document from "../src/Document.ts"
import * as Pdf from "../src/Pdf.ts"

const { cell } = Pdf

/** Each page's runs of text with where they start, in points from the page's top left. */
const runsOf = (pages: ReadonlyArray<Pdf.Page>) =>
  Pdf.empty.pipe(Pdf.append(pages), Pdf.textContent, Effect.map(Arr.map((page) => page.runs)))

const at = (runs: ReadonlyArray<{ readonly text: string; readonly x: number; readonly y: number }>, text: string) => {
  const run = runs.find((run) => run.text === text)
  if (run === undefined) throw new Error(`no text "${text}"`)
  return { x: Math.round(run.x), y: run.y }
}

/** The words of a page's body, its header row left out. */
const words = (runs: ReadonlyArray<{ readonly text: string }>) =>
  Arr.join(Arr.map(runs, (run) => run.text), " ").split(/\s+/).filter((word) => /^w\d+$/.test(word))

const numbered = (count: number) => Arr.join(Arr.makeBy(count, (i) => `w${i}`), " ")

describe("Pdf table row spans", () => {
  it.effect("places cells in the columns that cells above leave free", () =>
    Effect.gen(function*() {
      const [runs] = yield* runsOf(Pdf.flow([
        Pdf.table([
          [cell("A", { rowSpan: 2 }), "B", cell("C", { rowSpan: 3 })],
          ["D"],
          ["E", "F"]
        ], { widths: [100, 100, 100] })
      ]))
      assert.deepStrictEqual(Arr.map(["A", "B", "C", "D", "E", "F"], (text) => at(runs!, text).x), [
        60,
        160,
        260,
        160,
        60,
        160
      ])
    }))

  it.effect("grows the rows a tall cell spans, and leaves the others", () =>
    Effect.gen(function*() {
      const [runs] = yield* runsOf(Pdf.flow([
        Pdf.table([
          [cell("1\n2\n3\n4\n5\n6\n7\n8", { rowSpan: 2 }), "a"],
          ["b"],
          ["c", ""],
          ["d", ""]
        ])
      ]))
      const y = Arr.map(["a", "b", "c", "d"], (text) => at(runs!, text).y)
      // Eight lines of 9.2 pt at 1.3, and 10 pt of padding
      assert.closeTo(y[2]! - y[0]!, 8 * 9.2 * 1.3 + 10, 0.01)
      assert.closeTo(y[1]! - y[0]!, y[2]! - y[1]!, 0.01)
      assert.closeTo(y[3]! - y[2]!, 9.2 * 1.3 + 10, 0.01)
    }))

  it.effect("places text at the top, middle or bottom of its cell", () =>
    Effect.gen(function*() {
      const [runs] = yield* runsOf(Pdf.flow([
        Pdf.table([
          [
            cell("top", { rowSpan: 3 }),
            cell("middle", { rowSpan: 3, valign: "middle" }),
            cell("bottom", { rowSpan: 3, valign: "bottom" }),
            "1"
          ],
          ["2"],
          ["3"]
        ])
      ]))
      assert.closeTo(at(runs!, "top").y, at(runs!, "1").y, 0.01)
      assert.closeTo(at(runs!, "middle").y, at(runs!, "2").y, 0.01)
      assert.closeTo(at(runs!, "bottom").y, at(runs!, "3").y, 0.01)
    }))

  it.effect("repeats every header row, counting those a header cell spans", () =>
    Effect.gen(function*() {
      const table = Pdf.table([
        [cell("Unit", { rowSpan: 2 }), cell("Beds", { colSpan: 2 })],
        ["Open", "Closed"],
        ...Arr.makeBy(50, (i) => [`U${i}`, "1", "2"])
      ], { header: true })
      const pages = yield* runsOf(Pdf.flow([table]))
      assert.strictEqual(pages.length, 2)
      Arr.forEach(
        pages,
        (runs) =>
          assert.deepStrictEqual(Arr.map(runs.slice(0, 4), (run) => run.text), ["Unit", "Beds", "Open", "Closed"])
      )
    }))

  it.effect("moves joined rows to the next page together", () =>
    Effect.gen(function*() {
      const pages = yield* runsOf(Pdf.flow([
        Pdf.table([
          ...Arr.makeBy(29, (i) => [`U${i}`, "x"]),
          [cell("joined", { rowSpan: 4 }), "J0"],
          ["J1"],
          ["J2"],
          ["J3"]
        ])
      ]))
      assert.deepStrictEqual(Arr.map(pages[1]!, (run) => run.text), ["joined", "J0", "J1", "J2", "J3"])
    }))

  it.effect("breaks between joined rows taller than a page, and carries their text on", () =>
    Effect.gen(function*() {
      const pages = yield* runsOf(Pdf.flow([
        Pdf.table([
          [cell(numbered(900), { rowSpan: 50 }), "R0"],
          ...Arr.makeBy(49, (i) => [`R${i + 1}`])
        ], { widths: [250, 100] })
      ]))
      assert.isAbove(pages.length, 1)
      assert.strictEqual(Arr.join(Arr.flatMap(pages, words), " "), numbered(900))
      Arr.forEach(Arr.flatten(pages), (run) => assert.isAtMost(run.y, 792 - 54))
      const labels = Arr.filter(Arr.map(Arr.flatten(pages), (run) => run.text), (text) => /^R\d+$/.test(text))
      assert.deepStrictEqual(labels, Arr.makeBy(50, (i) => `R${i}`))
    }))

  it.effect("keeps a cell in its column after a break when a cell before it was cut short", () =>
    Effect.gen(function*() {
      const pages = yield* runsOf(Pdf.flow([
        Pdf.table([
          ["a", "b", cell("span", { rowSpan: 60 }), "c"],
          ...Arr.makeBy(59, (i) => [cell("wide", { colSpan: 3 }), `R${i + 1}`])
        ], { widths: [100, 100, 100, 100] })
      ]))
      assert.strictEqual(pages.length, 2)
      const last = at(pages[1]!, "R59")
      assert.strictEqual(last.x, 360)
    }))

  it.effect("splits a row taller than a page between its lines", () =>
    Effect.gen(function*() {
      const pages = yield* runsOf(Pdf.flow([
        Pdf.table([["Key", "Text"], ["tall", numbered(1500)], ["after", "x"]], { header: true })
      ]))
      assert.isAbove(pages.length, 1)
      assert.strictEqual(Arr.join(Arr.flatMap(pages, words), " "), numbered(1500))
      Arr.forEach(pages, (runs) => {
        assert.strictEqual(runs[0]!.text, "Key")
        Arr.forEach(runs, (run) => assert.isAtMost(run.y, 792 - 54))
      })
    }))

  it.effect("splits joined rows inside a box", () =>
    Effect.gen(function*() {
      const pages = yield* runsOf(Pdf.flow([
        Pdf.box([
          Pdf.table([
            [cell(numbered(600), { rowSpan: 50 }), "R0"],
            ...Arr.makeBy(49, (i) => [`R${i + 1}`])
          ])
        ], { padding: 6 })
      ]))
      assert.strictEqual(pages.length, 2)
      assert.strictEqual(Arr.join(Arr.flatMap(pages, words), " "), numbered(600))
    }))

  it.effect("rejects a header that is not a whole number of rows", () =>
    Effect.gen(function*() {
      const error = yield* Pdf.empty.pipe(
        Pdf.appendFlow([Pdf.table([["a"]], { header: 1.5 })]),
        Effect.flip
      )
      assert.match(error.message, /header must be a whole number of rows/)
    }))
})

describe("Pdf table cells with blocks", () => {
  it.effect("shows lists, tables and paragraphs in cells, in the style of the cell", () =>
    Effect.gen(function*() {
      const [runs] = yield* runsOf(Pdf.flow([
        Pdf.table([
          [cell([Pdf.paragraph("first"), Pdf.bullets(["item"])], { align: "right" }), "side"],
          [cell([Pdf.table([["a", "b"]])]), "next"]
        ], { widths: [200, 100] })
      ]))
      const first = runs!.find((run) => run.text === "first")!
      assert.closeTo(first.x + first.width, 54 + 200 - 6, 0.01)
      assert.isAbove(at(runs!, "item").y, first.y)
      assert.isAbove(at(runs!, "next").y, at(runs!, "item").y)
      // Two columns in the 188 pt between the cell's padding
      assert.strictEqual(at(runs!, "b").x - at(runs!, "a").x, 94)
    }))

  it.effect("carries the blocks of a cell on to the next page", () =>
    Effect.gen(function*() {
      const rows = Arr.makeBy(50, (i) => [`w${i}`])
      const pages = yield* runsOf(Pdf.flow([
        Pdf.table([["Key", "Value"], ["k", cell([Pdf.paragraph("Rows:"), Pdf.table(rows)])]], { header: true })
      ]))
      assert.strictEqual(pages.length, 2)
      assert.strictEqual(Arr.join(Arr.flatMap(pages, words), " "), numbered(50))
      Arr.forEach(pages, (runs) => assert.strictEqual(runs[0]!.text, "Key"))
    }))

  it.effect("sizes a table in a row by the blocks in its cells", () =>
    Effect.gen(function*() {
      const table = Pdf.table([[cell([Pdf.paragraph("Does not wrap here")]), "x"]])
      const [runs] = yield* runsOf(Pdf.flow([Pdf.box([table, Pdf.paragraph("Right")], { direction: "row" })]))
      assert.isTrue(runs!.some((run) => run.text === "Does not wrap here"))
    }))
})

describe("Document tables with merged rows as PDF", () => {
  it("keeps cells over several rows, and headings over two", () => {
    const pdf = Convert.documentToPdf(Document.make([
      Document.table(
        [Document.cell("Unit", { rowSpan: 2 }), Document.cell("Beds", { colSpan: 2 })],
        [["Open", "Closed"], [Document.cell("North", { rowSpan: 2 }), "1", "2"], ["3", "4"]]
      )
    ]))
    const page = pdf.items[0]!
    const table = page._tag === "Page" ? page.blocks[0]! : undefined
    if (table?._tag !== "Table") throw new Error("no table")
    assert.strictEqual(table.header, 2)
    const spans = Arr.map(
      table.rows,
      Arr.map((c) => typeof c === "object" && "_tag" in c && c._tag === "TableCell" ? `${c.colSpan}x${c.rowSpan}` : "")
    )
    assert.deepStrictEqual(spans, [["1x2", "2x1"], ["1x1", "1x1"], ["1x2", "1x1", "1x1"], ["1x1", "1x1"]])
  })
})
