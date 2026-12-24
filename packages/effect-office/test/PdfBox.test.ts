import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import {
  type BoxNode,
  fitRadii,
  type Laid,
  type LaidBox,
  layout,
  makeEngine,
  type Measure,
  type Node,
  split
} from "../src/internal/pdfBox.ts"
import { decodeStreamData, isStream } from "../src/internal/pdfObjects.ts"
import { OfficeError } from "../src/OfficeError.ts"
import * as Pdf from "../src/Pdf.ts"

// -- The engine, with blocks of known size ---------------------------------------

/** A block that never wraps. */
interface Solid extends Node {
  readonly _tag: "Solid"
  readonly width: number
  readonly height: number
  readonly before?: number
  readonly after?: number
}

/** Words of the given widths (no space between), wrapped greedily, `line` tall per line. */
interface Words extends Node {
  readonly _tag: "Words"
  readonly words: ReadonlyArray<number>
  readonly line: number
}

const solid = (width: number, height: number, spacing?: { before?: number; after?: number }): Solid => ({
  _tag: "Solid",
  width,
  height,
  ...spacing
})

const words = (widths: ReadonlyArray<number>, line = 10): Words => ({ _tag: "Words", words: widths, line })

const lineBreaks = (node: Words, width: number): ReadonlyArray<ReadonlyArray<number>> => {
  const lines: Array<Array<number>> = []
  let current: Array<number> = []
  let used = 0
  for (const word of node.words) {
    if (current.length > 0 && used + word > width) {
      lines.push(current)
      current = []
      used = 0
    }
    current.push(word)
    used += word
  }
  lines.push(current)
  return lines
}

const measure: Measure = {
  height: (node, width) =>
    node._tag === "Solid" ? (node as Solid).height : lineBreaks(node as Words, width).length * (node as Words).line,
  maxContent: (node) =>
    node._tag === "Solid" ? (node as Solid).width : Arr.reduce((node as Words).words, 0, (a, b) => a + b),
  minContent: (node) => node._tag === "Solid" ? (node as Solid).width : Arr.reduce((node as Words).words, 0, Math.max),
  spacing: (node) => ({ before: (node as Solid).before ?? 0, after: (node as Solid).after ?? 0 }),
  split: (node, width, available, force) => {
    if (node._tag === "Solid") {
      return (node as Solid).height <= available || force ? { head: node, tail: undefined } : undefined
    }
    const w = node as Words
    const lines = lineBreaks(w, width)
    const fit = Math.max(force ? 1 : 0, Math.floor(available / w.line))
    if (fit === 0) return undefined
    if (fit >= lines.length) return { head: node, tail: undefined }
    return { head: words(Arr.flatten(lines.slice(0, fit)), w.line), tail: words(Arr.flatten(lines.slice(fit)), w.line) }
  },
  turned: () => undefined,
  fail: (message) => {
    throw new Error(message)
  }
}

const engine = () => makeEngine(measure)

const box = (children: ReadonlyArray<Node>, options?: Omit<BoxNode, "_tag" | "children">): BoxNode => ({
  _tag: "Box",
  children,
  ...options
})

const lay = (node: BoxNode, width: number, height?: number) => layout(engine(), node, width, height)

/** Each child's x, y, width and height. */
const frames = (laid: LaidBox) => Arr.map(laid.flow, (c: Laid) => [c.x, c.y, c.width, c.height])

describe("Pdf box layout", () => {
  it("puts a row's children side by side at their content width, a gap apart", () => {
    const laid = lay(box([solid(50, 20), solid(30, 10)], { direction: "row", gap: 8 }), 200)
    assert.deepStrictEqual(frames(laid), [[0, 0, 50, 20], [58, 0, 30, 10]])
    assert.strictEqual(laid.height, 20)
  })

  it("shares a row's leftover space by grow", () => {
    const laid = lay(box([box([], { grow: 1 }), box([], { grow: 3 }), solid(20, 5)], { direction: "row" }), 100)
    assert.deepStrictEqual(Arr.map(laid.flow, (c) => c.width), [20, 60, 20])
  })

  it("hands out only part of the space when grows add up to less than 1", () => {
    const laid = lay(box([box([], { grow: 0.25 }), box([], { grow: 0.25 })], { direction: "row" }), 100)
    assert.deepStrictEqual(Arr.map(laid.flow, (c) => c.width), [25, 25])
  })

  it("shrinks children by their width, no narrower than their longest word, and keeps a set width", () => {
    const laid = lay(
      box([words([30, 30, 30, 30]), words([40, 40, 40]), box([], { width: 50 })], { direction: "row" }),
      150
    )
    // 120 + 120 + 50 shrinks by 140, split evenly between the two texts down to 50 each
    assert.deepStrictEqual(Arr.map(laid.flow, (c) => c.width), [50, 50, 50])
    // A text can't go below its longest word: 40 + 40 + 50 leaves the first text 60 (two lines)
    const tight = lay(box([words([60, 60]), words([40, 40]), box([], { width: 50 })], { direction: "row" }), 120)
    assert.deepStrictEqual(Arr.map(tight.flow, (c) => c.width), [60, 40, 50])
    assert.strictEqual(tight.height, 20)
  })

  it("holds flexed children to their limits and shares the rest again", () => {
    const flex = { width: 0, grow: 1 } as const
    const laid = lay(
      box([box([], { ...flex, maxWidth: 10 }), box([], { ...flex, minWidth: "50%" }), box([], flex)], {
        direction: "row"
      }),
      100
    )
    assert.deepStrictEqual(Arr.map(laid.flow, (c) => c.width), [10, 50, 40])
  })

  it("finishes when a child's size is not a number", () => {
    const laid = lay(box([solid(Number.NaN, 10), box([], { grow: 1 })], { direction: "row" }), 100)
    assert.strictEqual(laid.flow.length, 2)
  })

  it("wraps text at a box's maxWidth in a row and in a column", () => {
    const capped = box([words([30, 30, 30])], { maxWidth: "70%" })
    const inRow = lay(box([capped, solid(10, 10)], { direction: "row", justify: "space-between" }), 100)
    assert.deepStrictEqual(frames(inRow), [[0, 0, 70, 20], [90, 0, 10, 10]])
    assert.deepStrictEqual(frames(lay(box([capped]), 100)), [[0, 0, 70, 20]])
  })

  it("places content inside a minHeight, and keeps a box to its maxHeight", () => {
    const short = lay(box([solid(10, 10)], { minHeight: 50, justify: "center" }), 100)
    assert.deepStrictEqual([short.height, short.flow[0]!.y], [50, 20])
    assert.strictEqual(lay(box([solid(10, 80)], { maxHeight: 50 }), 100).height, 50)
  })

  it("wraps a row onto lines, a gap apart, each as tall as its tallest child", () => {
    const laid = lay(box([solid(60, 10), solid(60, 20), solid(60, 5)], { direction: "row", wrap: true, gap: 4 }), 130)
    assert.deepStrictEqual(frames(laid), [[0, 0, 60, 10], [64, 0, 60, 20], [0, 24, 60, 5]])
    assert.strictEqual(laid.height, 29)
  })

  it.each(
    [
      ["start", [0, 30]],
      ["center", [35, 65]],
      ["end", [70, 100]],
      ["space-between", [0, 100]],
      ["space-around", [17.5, 82.5]],
      ["space-evenly", [23.33, 76.67]]
    ] as const
  )("justifies a row: %s", (justify, expected) => {
    const laid = lay(box([solid(30, 10), solid(30, 10)], { direction: "row", justify }), 130)
    Arr.forEach(laid.flow, (c, i) => assert.closeTo(c.x, expected[i]!, 0.01))
  })

  it("stretches a row's child boxes to the row's height, and aligns others", () => {
    const laid = lay(
      box([
        solid(10, 40),
        box([], { width: 10 }),
        box([], { width: 10, height: 10, alignSelf: "center" }),
        solid(10, 10)
      ], {
        direction: "row",
        align: "stretch"
      }),
      100
    )
    // The empty box stretches; the centered one sits in the middle; the solid block keeps its height
    assert.deepStrictEqual(frames(laid), [[0, 0, 10, 40], [10, 0, 10, 40], [20, 15, 10, 10], [30, 0, 10, 10]])
  })

  it("stretches a column's children to its width, or fits them to their content", () => {
    const laid = lay(box([words([30, 30]), box([words([30, 30])], { alignSelf: "center" })]), 100)
    assert.deepStrictEqual(frames(laid), [[0, 0, 100, 10], [20, 10, 60, 10]])
  })

  it("keeps blocks' spacing between siblings in a column, but not at its edges", () => {
    const laid = lay(
      box([solid(10, 10, { before: 5, after: 7 }), solid(10, 10, { before: 3, after: 9 })], { gap: 2 }),
      50
    )
    assert.deepStrictEqual(Arr.map(laid.flow, (c) => c.y), [0, 22])
    assert.strictEqual(laid.height, 32)
  })

  it("takes percentages of the parent's content width", () => {
    const laid = lay(
      box([box([], { width: "25%" }), box([], { width: "75%" })], { direction: "row", padding: 10 }),
      220
    )
    assert.deepStrictEqual(Arr.map(laid.flow, (c) => [c.x, c.width]), [[10, 50], [60, 150]])
  })

  it("places content inside padding and border, and counts them in the size", () => {
    const laid = lay(
      box([solid(10, 10)], {
        padding: { top: 4, left: 6 },
        border: { top: { width: 2, color: "000000" }, left: { width: 1, color: "000000" } }
      }),
      100
    )
    assert.deepStrictEqual(frames(laid), [[7, 6, 93, 10]])
    assert.strictEqual(laid.height, 16)
  })

  it("justifies and grows children in a column of set height", () => {
    const centered = lay(box([solid(10, 10), solid(10, 10)], { justify: "center", height: 100 }), 50)
    assert.deepStrictEqual(Arr.map(centered.flow, (c) => c.y), [40, 50])
    const grown = lay(box([box([], { grow: 1 }), solid(10, 10)], { height: 100 }), 50)
    assert.deepStrictEqual(Arr.map(grown.flow, (c) => [c.y, c.height]), [[0, 90], [90, 10]])
  })

  it("places an absolute child in the padding box without taking space in the flow", () => {
    const laid = lay(
      box([
        solid(10, 20),
        box([solid(30, 8)], { position: { right: 5, bottom: 5 } }),
        box([], { position: { left: 0, right: 0, top: 0 }, height: 4 })
      ], {
        padding: 10,
        border: { width: 1, color: "000000" }
      }),
      100
    )
    assert.strictEqual(laid.height, 42)
    assert.deepStrictEqual(
      Arr.map(laid.absolute, (c) => [c.x, c.y, c.width, c.height]),
      [[64, 28, 30, 8], [1, 1, 98, 4]]
    )
  })

  it("keeps an absolute child with no side set inside its parent", () => {
    const laid = lay(box([box([words([30, 30, 30])], { position: { top: 0 } })], { padding: { left: 20 } }), 100)
    assert.deepStrictEqual(Arr.map(laid.absolute, (c) => [c.x, c.width]), [[20, 80]])
  })

  it("scales corner radii down together when they don't fit a side", () => {
    assert.deepStrictEqual(fitRadii({ topLeft: 30, topRight: 30, bottomRight: 0, bottomLeft: 0 }, 40, 100), {
      topLeft: 20,
      topRight: 20,
      bottomRight: 0,
      bottomLeft: 0
    })
  })

  it("rejects a negative padding and a malformed percentage", () => {
    assert.throws(() => lay(box([], { padding: -1 }), 100), /padding must be a finite number of at least 0/)
    assert.throws(() => lay(box([box([], { width: "half" as "50%" })]), 100), /percentage like "50%"/)
  })
})

describe("Pdf box splitting", () => {
  it("keeps the children that fit, splits the next, and slices the edges", () => {
    const border = { width: 2, color: "000000" }
    const node = box([solid(10, 30), words([10, 10, 10, 10, 10], 10), solid(10, 30)], { padding: 5, border, radius: 4 })
    const cut = split(engine(), node, 17, undefined, 60, false)!
    const head = cut.head as BoxNode
    const tail = cut.tail as BoxNode
    // 7 of top edge, 30 for the first block, and two lines (20) of the text fit in 60
    assert.deepStrictEqual(Arr.map(head.children, (c) => c._tag === "Words" ? (c as Words).words.length : c._tag), [
      "Solid",
      2
    ])
    assert.deepStrictEqual(Arr.map(tail.children, (c) => c._tag === "Words" ? (c as Words).words.length : c._tag), [
      3,
      "Solid"
    ])
    assert.deepStrictEqual(
      [head.border, head.padding, head.radius],
      [
        { top: border, right: border, bottom: undefined, left: border },
        { top: 5, right: 5, bottom: 0, left: 5 },
        { topLeft: 4, topRight: 4, bottomRight: 0, bottomLeft: 0 }
      ]
    )
    assert.deepStrictEqual(
      [tail.border, tail.padding, tail.radius],
      [
        { top: undefined, right: border, bottom: border, left: border },
        { top: 0, right: 5, bottom: 5, left: 5 },
        { topLeft: 0, topRight: 0, bottomRight: 4, bottomLeft: 4 }
      ]
    )
  })

  it("cuts a row's children at the same depth, keeping their widths", () => {
    const node = box([words([10, 10, 10, 10], 10), solid(20, 15), words([10, 10], 10)], { direction: "row" })
    const cut = split(engine(), node, 40, undefined, 25, false)!
    const head = lay(cut.head as BoxNode, 40)
    const tail = lay(cut.tail as BoxNode, 40)
    assert.deepStrictEqual(Arr.map(head.flow, (c) => [c.x, c.width]), Arr.map(tail.flow, (c) => [c.x, c.width]))
    // The first text was cut after two lines; the others finished, so the tail keeps empty space for them
    assert.deepStrictEqual(
      Arr.map((cut.tail as BoxNode).children, (c) => (c as BoxNode).children.length),
      [1, 0, 0]
    )
  })

  it("moves a box that keeps together, or has a set height, unless forced", () => {
    const tall = [solid(10, 30), solid(10, 30)]
    assert.isUndefined(split(engine(), box(tall, { keepTogether: true }), 50, undefined, 40, false))
    assert.isUndefined(split(engine(), box(tall, { height: 60 }), 50, undefined, 40, false))
    assert.isUndefined(split(engine(), box(tall, { height: 60 }), 50, undefined, 40, true)!.tail)
  })

  it("moves a box on for its minHeight, and splits it for its content", () => {
    assert.isUndefined(split(engine(), box([solid(10, 10)], { minHeight: 60 }), 50, undefined, 40, false))
    const cut = split(engine(), box([solid(10, 30), solid(10, 30)], { minHeight: 50 }), 50, undefined, 40, false)!
    assert.deepStrictEqual([lay(cut.head as BoxNode, 50).height, lay(cut.tail as BoxNode, 50).height], [30, 30])
  })

  it("splits a nested box that keeps together when it can't fit on any page", () => {
    const node = box([box([solid(10, 30), solid(10, 30)], { keepTogether: true })])
    const cut = split(engine(), node, 50, undefined, 40, true)!
    assert.strictEqual(lay(cut.head as BoxNode, 50).height, 30)
    assert.strictEqual(lay(cut.tail as BoxNode, 50).height, 30)
  })

  it.each(["center", "end"] as const)("keeps a row's short child whole when aligned: %s", (align) => {
    const node = box([words([10, 10, 10, 10]), solid(10, 15)], { direction: "row", align })
    const cut = split(engine(), node, 20, undefined, 20, false)!
    const tail = cut.tail as BoxNode
    assert.deepStrictEqual(Arr.map(tail.children, (c) => (c as BoxNode).children.length), [1, 0])
  })

  it("keeps the bottom border when nothing carries on", () => {
    const border = { width: 2, color: "000000" }
    const node = box([solid(10, 50), box([solid(10, 40)], { padding: { bottom: 40 } })], { border })
    assert.deepStrictEqual(split(engine(), node, 50, undefined, 100, false), { head: node, tail: undefined })
    const row = box([solid(10, 200)], { border, direction: "row" })
    assert.deepStrictEqual(split(engine(), row, 50, undefined, 100, true), { head: row, tail: undefined })
  })

  it("leaves a box whole when only its bottom padding runs over", () => {
    const node = box([solid(10, 30)], { padding: 10 })
    assert.deepStrictEqual(split(engine(), node, 50, undefined, 45, false), { head: node, tail: undefined })
  })

  it("puts a wrapped row's whole lines first", () => {
    const node = box([solid(40, 10), solid(40, 10), solid(40, 10), solid(40, 10)], { direction: "row", wrap: true })
    const cut = split(engine(), node, 90, undefined, 15, false)!
    assert.strictEqual((cut.head as BoxNode).children.length, 2)
    assert.strictEqual((cut.tail as BoxNode).children.length, 2)
  })
})

// -- Boxes on PDF pages ----------------------------------------------------------

const lorem = "The night shift charge nurse reviews every open bed, confirms staffing ratios against the census, " +
  "and flags units that need a float nurse before the morning huddle."

const flowed = (blocks: ReadonlyArray<Pdf.Block>, options?: Pdf.FlowOptions) =>
  Pdf.appendFlow(Pdf.empty, blocks, options)

/** Each page's lines of text. */
const linesOf = (doc: Pdf.Document) =>
  Pdf.textContent(doc).pipe(Effect.map(Arr.map((page) => Arr.map(page.lines, (line) => line.text))))

/** Where a run of text starts on a page, from the top left. */
const lineAt = (doc: Pdf.Document, text: string, page = 1) =>
  Pdf.textContent(doc).pipe(Effect.map((pages) => {
    const run = Arr.findFirst(pages[page - 1]!.runs, (r) => r.text === text)
    assert.isTrue(run._tag === "Some", `no text "${text}" on page ${page}`)
    return run._tag === "Some" ? { x: run.value.x, y: run.value.y } : { x: Number.NaN, y: Number.NaN }
  }))

/** The content stream of a document's first page, decompressed. */
const contentOf = (doc: Pdf.Document) =>
  Effect.gen(function*() {
    const decoded = yield* Pdf.encode(doc).pipe(Effect.flatMap(Pdf.decode))
    const page = decoded.items[0]!
    const streams = page._tag === "Existing"
      ? Arr.filter([...page.objects.values()], (v) => isStream(v) && !v.dict.entries.has("Subtype"))
      : []
    const texts = yield* Effect.forEach(streams, (s) =>
      isStream(s)
        ? decodeStreamData(s).pipe(Effect.map((b) => new TextDecoder("latin1").decode(b)))
        : Effect.succeed(""), { concurrency: 1 })
    return Arr.join(texts, "\n")
  })

const fails = <A>(effect: Effect.Effect<A, OfficeError>, message: RegExp) =>
  Effect.gen(function*() {
    const result = yield* Effect.result(effect)
    assert.isTrue(Result.isFailure(result))
    if (Result.isFailure(result)) {
      assert.isTrue(Schema.is(OfficeError)(result.failure))
      assert.match(result.failure.message, message)
    }
  })

const p = (text: string) => Pdf.paragraph(text, { spaceAfter: 0 })

describe("Pdf boxes", () => {
  it.effect("draws a row's text side by side inside its padding", () =>
    Effect.gen(function*() {
      const doc = yield* flowed([
        Pdf.box([Pdf.box([p("Left")], { width: "50%" }), Pdf.box([p("Right")], { width: "50%" })], {
          direction: "row",
          padding: 10
        })
      ])
      const left = yield* lineAt(doc, "Left")
      const right = yield* lineAt(doc, "Right")
      assert.closeTo(left.x, 64, 0.01)
      // Two equal halves of the 484 pt inside the padding
      assert.closeTo(right.x, 64 + 242, 0.01)
      assert.closeTo(left.y, right.y, 0.01)
    }))

  it.effect("paints a rounded background and one border side on its own", () =>
    Effect.gen(function*() {
      const content = yield* contentOf(Pdf.empty.pipe(Pdf.append([Pdf.page([Pdf.box([p("x")], {
        fill: "F1F5F9",
        radius: 6,
        border: { left: { width: 3, color: "2563EB", style: "dashed" } }
      })])])))
      // The background has curved corners; the border is clipped to its side and dashed
      assert.match(content, /0\.945 0\.961 0\.976 rg [^f]* c [^f]*f Q/)
      assert.match(content, /W n 0\.145 0\.388 0\.922 RG 3 w 0 J \[9 6\] 0 d/)
      assert.strictEqual(content.split(" W n ").length - 1, 1)
    }))

  it.effect("fills a solid border side between square corners rather than clip a stroke", () =>
    Effect.gen(function*() {
      const content = yield* contentOf(Pdf.empty.pipe(Pdf.append([Pdf.page([Pdf.box([], {
        position: { left: 100, top: 92 },
        width: 200,
        height: 50,
        border: { top: { width: 2, color: "2563EB" }, right: { width: 4, color: "000000" } }
      })])])))
      // They meet on the diagonal of the corner they share
      assert.include(content, "0.145 0.388 0.922 rg 100 700 m 300 700 l 296 698 l 100 698 l h f")
      assert.include(content, "0.000 0.000 0.000 rg 300 700 m 300 650 l 296 650 l 296 698 l h f")
      assert.notInclude(content, " W n ")
    }))

  it.effect("draws a dashed border side between square corners as one line", () =>
    Effect.gen(function*() {
      const content = yield* contentOf(Pdf.empty.pipe(Pdf.append([Pdf.page([Pdf.box([], {
        position: { left: 100, top: 92 },
        width: 200,
        height: 50,
        border: { left: { width: 2, color: "2563EB", style: "dashed" } }
      })])])))
      assert.include(content, "2 w 0 J [6 4] 0 d 101 650 m 101 700 l S")
    }))

  it.effect("reads the text inside boxes", () =>
    Effect.gen(function*() {
      const doc = yield* flowed([Pdf.box([p("One"), Pdf.box([p("Two")], { position: { top: 0, left: 0 } })])])
      const text = yield* Pdf.extractText(doc)
      assert.deepStrictEqual(text, ["One\nTwo"])
    }))

  it.effect("places a box at the top of a page by its position on the page", () =>
    Effect.gen(function*() {
      const doc = yield* flowed([Pdf.box([p("Corner")], { position: { top: 20, right: 20 }, width: 100 })])
      const at = yield* lineAt(doc, "Corner")
      assert.closeTo(at.x, 612 - 20 - 100, 0.01)
    }))

  it.effect("splits a tall box between pages, its text carrying on", () =>
    Effect.gen(function*() {
      const doc = yield* flowed([
        Pdf.box(Arr.makeBy(40, (i) => Pdf.paragraph(`${i + 1}. ${lorem}`)), { padding: 10, fill: "F1F5F9" })
      ])
      const pages = yield* Pdf.extractText(doc)
      assert.isAbove(pages.length, 1)
      const all = Arr.join(pages, "\n")
      Arr.forEach(Arr.makeBy(40, (i) => `${i + 1}. The night`), (start) => assert.include(all, start))
    }))

  it.effect("repeats a table's header row when a box splits it", () =>
    Effect.gen(function*() {
      const rows = [["Unit", "Beds"], ...Arr.makeBy(80, (i) => [`U${i}`, String(i)])]
      const doc = yield* flowed([Pdf.box([Pdf.table(rows, { header: true })], { padding: 6 })])
      const pages = yield* linesOf(doc)
      assert.isAbove(pages.length, 1)
      Arr.forEach(pages, (lines) => assert.strictEqual(lines[0], "Unit Beds"))
    }))

  it.effect("moves a box that keeps together to the next page", () =>
    Effect.gen(function*() {
      const filler = Pdf.box([], { height: 650 })
      const doc = yield* flowed([filler, Pdf.box(Arr.makeBy(6, (i) => p(`Line ${i}`)), { keepTogether: true })])
      const pages = yield* linesOf(doc)
      assert.deepStrictEqual(pages[1]!.slice(0, 1), ["Line 0"])
    }))

  it.effect("starts a box with breakBefore on a new page", () =>
    Effect.gen(function*() {
      const doc = yield* flowed([p("First"), Pdf.box([p("Second")], { breakBefore: true })])
      const pages = yield* linesOf(doc)
      assert.deepStrictEqual(pages, [["First"], ["Second"]])
    }))

  it.effect("repeats a fixed box at the top of every page, above the content", () =>
    Effect.gen(function*() {
      const header = Pdf.box([p("Header")], { fixed: true, padding: 5, spaceAfter: 10 })
      const doc = yield* flowed([header, ...Arr.makeBy(60, (i) => p(`Row ${i}`))])
      const pages = yield* linesOf(doc)
      assert.isAbove(pages.length, 1)
      Arr.forEach(pages, (lines) => assert.strictEqual(lines[0], "Header"))
      // The content starts below the header on later pages too
      const second = pages[1]![1]!
      const header2 = yield* lineAt(doc, "Header", 2)
      const row = yield* lineAt(doc, second, 2)
      assert.isAbove(row.y - header2.y, 15)
    }))

  it.effect("starts a fixed box that comes after content on the next page", () =>
    Effect.gen(function*() {
      const doc = yield* flowed([...Arr.makeBy(60, (i) => p(`Row ${i}`)), Pdf.box([p("Late")], { fixed: true })])
      const pages = yield* linesOf(doc)
      assert.notInclude(pages[0]!, "Late")
      // It comes after content on the last page, so no page shows it
      assert.notInclude(pages[pages.length - 1]!, "Late")
    }))

  it.effect("numbers the pages of a flow in a fixed footer", () =>
    Effect.gen(function*() {
      const footer = Pdf.box([p("x")], { fixed: true, position: { bottom: 20, left: 54 } })
      const numbered = Pdf.box([Pdf.paragraph(["Page ", Pdf.pageNumber(), " of ", Pdf.pageCount()])], {
        fixed: true,
        position: { bottom: 30, left: 54 }
      })
      const doc = yield* flowed([footer, numbered, ...Arr.makeBy(700, (i) => p(`Row ${i}`))])
      const pages = yield* Pdf.extractText(doc)
      const total = pages.length
      // More than nine pages: the count laid out on the first pass was a guess
      assert.isAbove(total, 9)
      Arr.forEach(pages, (text, i) => assert.include(text, `Page ${i + 1} of ${total}`))
    }))

  it.effect("numbers a page made with page by its place in the document", () =>
    Effect.gen(function*() {
      const numbered = Pdf.page([Pdf.paragraph([Pdf.pageNumber(), "/", Pdf.pageCount()])])
      const doc = Pdf.empty.pipe(Pdf.append([Pdf.page([p("cover")]), numbered]))
      const text = yield* Pdf.extractText(doc)
      const pages = yield* linesOf(doc)
      assert.deepStrictEqual(text, ["cover", "2/2"])
      assert.deepStrictEqual(pages[1], ["2/2"])
    }))

  it.effect.each(
    [
      ["breaks before", Pdf.box([Pdf.paragraph(["On ", Pdf.pageNumber()])], { breakBefore: true })],
      [
        "keeps together",
        Pdf.box([Pdf.paragraph(["On ", Pdf.pageNumber()]), Pdf.box([], { height: 60 })], { keepTogether: true })
      ],
      ["is a paragraph", Pdf.paragraph(["On ", Pdf.pageNumber()], { size: 40 })]
    ] as const
  )("numbers a block that moves to the next page by that page: %s", ([, block]) =>
    Effect.gen(function*() {
      const doc = yield* flowed([p("Before"), Pdf.box([], { height: 640 }), block, p("After")])
      const pages = yield* linesOf(doc)
      assert.deepStrictEqual(pages, [["Before"], ["On 2", "After"]])
    }))

  it.effect("sizes a table in a row so its cells don't wrap", () =>
    Effect.gen(function*() {
      const table = Pdf.table([["Alpha beta", "Gamma"], ["delta", "epsilon zeta"]])
      const doc = yield* flowed([Pdf.box([table, p("Right")], { direction: "row" })])
      const pages = yield* linesOf(doc)
      assert.deepStrictEqual(pages, [["Alpha beta Gamma Right", "delta epsilon zeta"]])
    }))

  it.effect("rejects fixed on a box inside another box", () =>
    fails(flowed([Pdf.box([Pdf.box([], { fixed: true })])]), /fixed applies only to boxes at the top of a flow/))
})

describe("Pdf page margins", () => {
  it.effect("keeps each side's margin on every page", () =>
    Effect.gen(function*() {
      const margin = { top: 20, right: 100, bottom: 200, left: 30 }
      const rule = Pdf.box([Pdf.paragraph("End", { align: "right", spaceAfter: 0 })])
      const doc = yield* flowed([rule, ...Arr.makeBy(60, (i) => p(`Row ${i}`))], { margin })
      const pages = yield* Pdf.textContent(doc)
      const end = pages[0]!.runs[0]!
      assert.closeTo(end.x + end.width, 612 - 100, 0.1)
      assert.isAbove(pages.length, 1)
      Arr.forEach(pages, (page) => {
        const first = page.lines[0]!
        const last = page.lines[page.lines.length - 1]!
        assert.closeTo(first.y, 20, 3)
        assert.isAtMost(last.y + last.height, 792 - 200 + 0.1)
      })
      assert.closeTo(pages[1]!.lines[0]!.x, 30, 0.1)
    }))

  it.effect("leaves 54 pt on a side left out", () =>
    Effect.gen(function*() {
      const doc = Pdf.empty.pipe(Pdf.append([Pdf.page([p("x")], { margin: { top: 10 } })]))
      const at = yield* lineAt(doc, "x")
      assert.closeTo(at.x, 54, 0.1)
    }))
})

describe("Pdf flow columns", () => {
  it.effect("fills each column of a page before the next page", () =>
    Effect.gen(function*() {
      const doc = yield* flowed(Arr.makeBy(80, (i) => p(`Row ${i}`)), { columns: 2, columnGap: 20 })
      assert.strictEqual(doc.items.length, 1)
      const first = yield* lineAt(doc, "Row 0")
      const later = yield* lineAt(doc, "Row 79")
      assert.closeTo(first.x, 54, 0.01)
      assert.closeTo(later.x, 54 + 242 + 20, 0.01)
    }))

  it.effect("rejects a column count that is not a whole number", () =>
    fails(flowed([p("x")], { columns: 1.5 }), /columns must be a whole number/))
})
