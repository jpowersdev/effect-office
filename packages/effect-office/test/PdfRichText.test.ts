import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import { crc32, deflateSync } from "node:zlib"
import * as Convert from "../src/Convert.ts"
import { breakRanges } from "../src/internal/lineBreak.ts"
import { isDict } from "../src/internal/pdfObjects.ts"
import { parseSvgPath } from "../src/internal/pdfPath.ts"
import * as Markdown from "../src/Markdown.ts"
import { OfficeError } from "../src/OfficeError.ts"
import * as Pdf from "../src/Pdf.ts"
import { buildMinimalTtf } from "./utils.ts"

const lorem = "The night shift charge nurse reviews every open bed, confirms staffing ratios against the census, " +
  "and flags units that need a float nurse before the morning huddle."

/** A solid PNG `width` x `height` pixels. */
const png = (width: number, height: number): Uint8Array => {
  const chunk = (type: string, data: Uint8Array) => {
    const body = Buffer.concat([Buffer.from(type, "latin1"), data])
    const out = Buffer.alloc(body.length + 8)
    out.writeUInt32BE(data.length, 0)
    body.copy(out, 4)
    out.writeUInt32BE(crc32(body), body.length + 4)
    return out
  }
  const header = Buffer.alloc(13)
  header.writeUInt32BE(width, 0)
  header.writeUInt32BE(height, 4)
  header.set([8, 2, 0, 0, 0], 8)
  const rows = Buffer.concat(
    Arr.makeBy(height, () => Buffer.from([0, ...Arr.flatten(Arr.makeBy(width, () => [30, 120, 200]))]))
  )
  return new Uint8Array(Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", header),
    chunk("IDAT", deflateSync(rows)),
    chunk("IEND", new Uint8Array(0))
  ]))
}

const flowed = (blocks: ReadonlyArray<Pdf.Block>, options?: Pdf.FlowOptions) =>
  Pdf.appendFlow(Pdf.empty, blocks, options)

const textOf = (doc: Pdf.Document) => Pdf.textContent(doc)

/** A page with one drawing at the top of its content area (54 pt margins), as decoded. */
const drawn = (ops: ReadonlyArray<Pdf.DrawOp>, origin?: "bottom-left" | "top-left") =>
  Pdf.empty.pipe(Pdf.append([Pdf.page([Pdf.drawing(504, 200, ops, { origin })])]))

const close = (actual: number, expected: number, delta = 0.05) => assert.closeTo(actual, expected, delta)

const fails = <A>(effect: Effect.Effect<A, OfficeError>, message: RegExp) =>
  Effect.gen(function*() {
    const result = yield* Effect.result(effect)
    assert.isTrue(Result.isFailure(result))
    if (Result.isFailure(result)) {
      assert.isTrue(Schema.is(OfficeError)(result.failure))
      assert.match(result.failure.message, message)
    }
  })

describe("Pdf rich text", () => {
  it.effect("draws each span in its own face, size and color", () =>
    Effect.gen(function*() {
      const doc = yield* flowed([
        Pdf.paragraph(["Plain ", Pdf.span("Bold", { bold: true }), Pdf.span(" Big", { size: 20, font: "serif" })])
      ])
      const [page] = yield* textOf(doc)
      assert.deepStrictEqual(
        Arr.map(page!.runs, (run) => [run.text, run.font, run.size]),
        [["Plain", "Helvetica", 10], ["Bold", "Helvetica-Bold", 10], ["Big", "Times-Roman", 20]]
      )
      // One line: the runs share a baseline
      assert.strictEqual(page!.lines.length, 1)
    }))

  it.effect("makes a span's link cover just that span", () =>
    Effect.gen(function*() {
      const doc = yield* flowed([
        Pdf.paragraph(["Read ", Pdf.span("the dashboard", { link: "https://example.com", bold: true })])
      ])
      const [annotation] = yield* Pdf.annotations(doc)
      const run = (yield* textOf(doc))[0]!.runs[1]!
      assert.strictEqual(run.text, "the dashboard")
      assert.strictEqual(annotation?.uri, "https://example.com")
      close(annotation!.x, run.x)
      close(annotation!.width, run.width)
      close(annotation!.y, run.y)
      close(annotation!.height, run.height)
    }))

  it.effect("justifies wrapped lines to the full width and leaves the last line short", () =>
    Effect.gen(function*() {
      const [page] = yield* flowed([Pdf.paragraph(lorem, { align: "justify" })], { width: 300 }).pipe(
        Effect.flatMap(textOf)
      )
      const widths = Arr.map(page!.lines, (line) => line.width)
      assert.isAbove(widths.length, 2)
      for (const width of widths.slice(0, -1)) close(width, 192, 0.5)
      assert.isBelow(widths[widths.length - 1]!, 180)
    }))

  it.effect("indents only the first line", () =>
    Effect.gen(function*() {
      const [page] = yield* flowed([Pdf.paragraph(lorem, { indent: 24 })]).pipe(Effect.flatMap(textOf))
      close(page!.lines[0]!.x, 78)
      close(page!.lines[1]!.x, 54)
    }))

  it.effect("splits a justified paragraph across pages into the same lines, all but the last justified", () =>
    Effect.gen(function*() {
      const text = [lorem, Pdf.span(" Bold part.", { bold: true }), " ", lorem, " ", lorem, " ", lorem] as const
      const paragraph = Pdf.paragraph(text, { align: "justify", indent: 20 })
      const whole = yield* flowed([paragraph]).pipe(Effect.flatMap(textOf))
      const split = yield* flowed([paragraph], { height: 160 }).pipe(Effect.flatMap(textOf))
      assert.strictEqual(split.length, 2)
      const lines = (pages: ReadonlyArray<Pdf.PageText>) => Arr.flatMap(pages, (page) => page.lines)
      assert.deepStrictEqual(
        Arr.map(lines(split), (line) => line.text),
        Arr.map(lines(whole), (line) => line.text)
      )
      // The last line of the first page is justified like the lines before it
      const firstPage = split[0]!.lines
      close(firstPage[firstPage.length - 1]!.width, 504, 0.5)
      // The first line keeps its indent; the next page starts at the margin
      close(split[0]!.lines[0]!.x, 74)
      close(split[1]!.lines[0]!.x, 54)
    }))

  it.effect("transforms case across spans as CSS does", () =>
    Effect.gen(function*() {
      const doc = yield* flowed([
        Pdf.paragraph(["night sh", Pdf.span("ift report", { color: "C00000" })], { textTransform: "capitalize" }),
        Pdf.paragraph("Census", { textTransform: "uppercase" })
      ])
      const text = yield* Pdf.extractText(doc)
      assert.deepStrictEqual(text, ["Night Shift Report\nCENSUS"])
      const [page] = yield* textOf(doc)
      assert.deepStrictEqual(Arr.map(page!.lines, (line) => line.text), ["Night Shift Report", "CENSUS"])
    }))

  it.effect("draws superscript and subscript smaller, raised and lowered", () =>
    Effect.gen(function*() {
      const [page] = yield* flowed([
        Pdf.paragraph([
          "x",
          Pdf.span("2", { vertAlign: "superscript" }),
          "H",
          Pdf.span("2", { vertAlign: "subscript" })
        ])
      ]).pipe(Effect.flatMap(textOf))
      const runs = page!.runs
      const base = runs[0]!.baseline[1]
      assert.deepStrictEqual(Arr.map(runs, (run) => run.size), [10, 6, 10, 6])
      close(runs[1]!.baseline[1], base - 3.5)
      close(runs[3]!.baseline[1], base + 1.5)
    }))

  it("measures character spacing, sizes and spans", () => {
    const metrics = Pdf.standardTextMetrics
    close(metrics.width("AB", { characterSpacing: 2 }), metrics.width("AB") + 4, 1e-9)
    close(
      metrics.width(["A", Pdf.span("B", { bold: true })]),
      metrics.width("A") + metrics.width("B", { bold: true }),
      1e-9
    )
    const laid = metrics.layout(["small ", Pdf.span("BIG", { size: 20 }), "\nsmall"], { lineHeight: 1.5 })
    assert.deepStrictEqual(Arr.map(laid.lines, (line) => [line.text, line.height]), [["small BIG", 30], ["small", 15]])
    assert.strictEqual(laid.height, 45)
  })

  it.effect("lays list items and table cells out as rich text", () =>
    Effect.gen(function*() {
      const [page] = yield* flowed([
        Pdf.bullets([["Plain ", Pdf.span("bold", { bold: true })]]),
        Pdf.table([["Unit", "Note"], ["4 West", Pdf.cell([Pdf.span("Over", { italic: true }), " by 2"])]], {
          header: true
        })
      ]).pipe(Effect.flatMap(textOf))
      const fonts = new Map(Arr.map(page!.runs, (run) => [run.text, run.font] as const))
      assert.strictEqual(fonts.get("bold"), "Helvetica-Bold")
      assert.strictEqual(fonts.get("Unit"), "Helvetica-Bold")
      assert.strictEqual(fonts.get("Over"), "Helvetica-Oblique")
      assert.strictEqual(fonts.get("by 2"), "Helvetica")
    }))

  it.effect("keeps inline formatting and links when converting to PDF", () =>
    Effect.gen(function*() {
      const doc = Convert.markdownToPdf(
        Markdown.decodeString("Census is **over** target, see [the board](https://example.com).")
      )
      const [page] = yield* textOf(doc)
      const fonts = new Map(Arr.map(page!.runs, (run) => [run.text, run.font] as const))
      assert.strictEqual(fonts.get("over"), "Helvetica-Bold")
      const [annotation] = yield* Pdf.annotations(doc)
      assert.strictEqual(annotation?.uri, "https://example.com")
    }))

  it.effect("rejects a size that is not a positive number", () =>
    fails(flowed([Pdf.paragraph("x", { size: 0 })]), /size must be a positive number/))
})

describe("Pdf line breaking", () => {
  it("gives the first line its own width", () => {
    const chars = Array.from("aa bb cc dd")
    const lines = breakRanges(chars, (start, end) => end - start, (line) => line === 0 ? 2 : 5)
    assert.deepStrictEqual(Arr.map(lines, (l) => Arr.join(chars.slice(l.start, l.end), "")), ["aa", "bb cc", "dd"])
    assert.deepStrictEqual(Arr.map(lines, (l) => l.last), [false, false, true])
  })
})

describe("Pdf SVG paths", () => {
  it("reads relative, shorthand and repeated commands", () => {
    assert.deepStrictEqual(parseSvgPath("m10 10 h5 v5 l-5 0 5-5z"), [
      { cmd: "M", x: 10, y: 10 },
      { cmd: "L", x: 15, y: 10 },
      { cmd: "L", x: 15, y: 15 },
      { cmd: "L", x: 10, y: 15 },
      { cmd: "L", x: 15, y: 10 },
      { cmd: "Z" }
    ])
    // S reflects the previous control point
    const [, , smooth] = parseSvgPath("M0 0 C0 10 10 10 10 0 S20 -10 20 0")
    assert.deepStrictEqual(smooth, { cmd: "C", x1: 10, y1: -10, x2: 20, y2: -10, x: 20, y: 0 })
  })

  it("reads arcs, with flags written together", () => {
    const arc = parseSvgPath("M0 0 a10 10 0 01 20 0")
    const last = arc[arc.length - 1]!
    assert.deepStrictEqual(last.cmd === "C" ? [last.x, last.y] : [], [20, 0])
    // A half circle of radius 10, swept clockwise as SVG draws y down, passes over the top (10, -10)
    assert.strictEqual(arc.length, 3)
    const middle = arc[1]!
    assert.strictEqual(middle.cmd, "C")
    if (middle.cmd === "C") {
      close(middle.x, 10, 1e-9)
      close(middle.y, -10, 1e-9)
    }
  })

  it.effect("rejects path data it cannot read", () =>
    Effect.gen(function*() {
      yield* fails(Pdf.encode(drawn([{ op: "path", d: "M0 0 L10", stroke: "000000" }])), /missing a number/)
      yield* fails(Pdf.encode(drawn([{ op: "path", d: "M0 0 X1 1", stroke: "000000" }])), /Unexpected/)
      yield* fails(Pdf.encode(drawn([{ op: "path", d: "M0 0 A1 1 0 2 1 2 0", stroke: "000000" }])), /arc flag/)
      yield* fails(
        Pdf.encode(drawn([{ op: "path", d: "M0 0", segments: [{ cmd: "M", x: 0, y: 0 }], stroke: "000000" }])),
        /segments or d, not both/
      )
    }))
})

describe("Pdf drawing", () => {
  it.effect("measures y down from the top in a top-left drawing, keeping text upright", () =>
    Effect.gen(function*() {
      const [page] = yield* textOf(drawn([{ op: "text", text: "Label", x: 10, y: 20 }], "top-left"))
      const run = page!.runs[0]!
      assert.deepStrictEqual(run.baseline, [64, 74])
      assert.strictEqual(run.angle, 0)
    }))

  it.effect("turns text toward y: counterclockwise from the bottom, clockwise from the top", () =>
    Effect.gen(function*() {
      const up = (yield* textOf(drawn([{ op: "text", text: "Up", x: 10, y: 20, rotate: 30 }])))[0]!.runs[0]!
      const down = (yield* textOf(drawn([{ op: "text", text: "Down", x: 10, y: 20, rotate: 30 }], "top-left")))[0]!
        .runs[0]!
      assert.strictEqual(up.angle, 30)
      assert.strictEqual(down.angle, -30)
    }))

  it.effect("anchors a text operation at its start, center or end", () =>
    Effect.gen(function*() {
      const [page] = yield* textOf(drawn([
        { op: "text", text: "Centered", x: 100, y: 150, align: "center" },
        { op: "text", text: "Right", x: 300, y: 100, align: "right" }
      ]))
      const [centered, right] = page!.runs
      close(centered!.x + centered!.width / 2, 154, 0.1)
      close(right!.x + right!.width, 354, 0.1)
    }))

  it.effect("wraps a text box and ends it with an ellipsis when it overflows", () =>
    Effect.gen(function*() {
      const [page] = yield* textOf(drawn([
        { op: "textBox", text: lorem, x: 0, y: 0, width: 150, height: 30, overflow: "ellipsis" }
      ]))
      const lines = Arr.map(page!.lines, (line) => line.text)
      assert.strictEqual(lines.length, 2)
      assert.isTrue(lines[1]!.endsWith("\u2026"))
      // The box sits at the drawing's bottom (792 - 54 - 200); its first baseline is 8.5 below its top
      close(page!.runs[0]!.baseline[1], 792 - (538 + 30) + 8.5)
    }))

  it.effect("fits an image inside its box, or covers the box with it", () =>
    Effect.gen(function*() {
      const wide = png(4, 2)
      const doc = drawn([
        { op: "image", bytes: wide, x: 0, y: 100, width: 60, height: 60 },
        { op: "image", bytes: wide, x: 100, y: 100, width: 60, height: 60, fit: "cover", align: "left" }
      ])
      const [contain, cover] = yield* Pdf.images(doc)
      // The boxes' tops are 792 - (538 + 160) = 94 from the top of the page
      assert.deepStrictEqual([contain!.x, contain!.y, contain!.width, contain!.height], [54, 109, 60, 30])
      assert.deepStrictEqual([cover!.x, cover!.y, cover!.width, cover!.height], [154, 94, 120, 60])
    }))

  it.effect("fills shapes with gradients through a shading", () =>
    Effect.gen(function*() {
      const bytes = yield* Pdf.encode(drawn([{
        op: "rect",
        x: 0,
        y: 0,
        width: 100,
        height: 50,
        fill: {
          type: "linear",
          x1: 0,
          y1: 0,
          x2: 100,
          y2: 0,
          stops: [{ offset: 0, color: "FF0000" }, { offset: 0.5, color: "FFFFFF" }, { offset: 1, color: "0000FF" }]
        }
      }]))
      const decoded = yield* Pdf.decode(bytes)
      const page = decoded.items[0]!
      assert.strictEqual(page._tag, "Existing")
      if (page._tag !== "Existing") return
      const shadings = [...page.objects.values()].filter((value) => isDict(value) && value.entries.has("ShadingType"))
      assert.strictEqual(shadings.length, 1)
      const shading = shadings[0]!
      if (!isDict(shading)) return
      assert.strictEqual(shading.entries.get("ShadingType"), 2)
      const fn = shading.entries.get("Function")
      // Three stops: two pieces stitched together
      assert.isTrue(isDict(fn) && fn.entries.get("FunctionType") === 3)
      yield* fails(
        Pdf.encode(
          drawn([{
            op: "rect",
            x: 0,
            y: 0,
            width: 1,
            height: 1,
            fill: { type: "linear", x1: 0, y1: 0, x2: 1, y2: 0, stops: [] }
          }])
        ),
        /at least one color stop/
      )
    }))

  it.effect("transforms a group's operations and puts links over their transformed box", () =>
    Effect.gen(function*() {
      const doc = drawn([{
        op: "group",
        transform: [{ translate: [100, 50] }, { rotate: 90 }],
        clip: { op: "rect", x: -10, y: -10, width: 200, height: 200 },
        ops: [
          { op: "text", text: "Turned", x: 0, y: 0 },
          { op: "link", x: 0, y: 0, width: 40, height: 10, url: "https://example.com" }
        ]
      }])
      const run = (yield* textOf(doc))[0]!.runs[0]!
      assert.strictEqual(run.angle, 90)
      // Drawing bottom is at 792 - 54 - 200 = 538; the group's origin is 100, 50 above it
      assert.deepStrictEqual(run.baseline, [154, 792 - 588])
      const [annotation] = yield* Pdf.annotations(doc)
      assert.deepStrictEqual(
        [annotation!.x, annotation!.y, annotation!.width, annotation!.height],
        [144, 792 - 588 - 40, 10, 40]
      )
    }))

  it.effect("stamps an existing page with images, registered fonts, gradients and links", () =>
    Effect.gen(function*() {
      const font = buildMinimalTtf(Arr.map(Array.from("Approved"), (c) => c.codePointAt(0)!))
      const original = yield* flowed([Pdf.paragraph("Original page")]).pipe(
        Effect.flatMap(Pdf.encode),
        Effect.flatMap(Pdf.decode)
      )
      const stamped = original.pipe(
        Pdf.registerFont("Stamp", font),
        Pdf.stamp({
          ops: [
            {
              op: "rect",
              x: 300,
              y: 700,
              width: 100,
              height: 40,
              fill: {
                type: "radial",
                cx: 350,
                cy: 720,
                r: 50,
                stops: [{ offset: 0, color: "FFFFFF" }, { offset: 1, color: "16A34A" }]
              }
            },
            { op: "text", text: "Approved", font: "Stamp", x: 310, y: 715 },
            { op: "image", bytes: png(2, 2), x: 410, y: 700, width: 40, height: 40 },
            { op: "link", x: 300, y: 700, width: 100, height: 40, url: "https://example.com/approved" }
          ]
        })
      )
      const reread = yield* Pdf.encode(stamped).pipe(Effect.flatMap(Pdf.decode))
      const text = yield* Pdf.extractText(reread)
      assert.include(text[0], "Original page")
      assert.include(text[0], "Approved")
      assert.strictEqual((yield* Pdf.images(reread)).length, 1)
      const annotations = yield* Pdf.annotations(reread)
      assert.deepStrictEqual(Arr.map(annotations, (a) => a.uri), ["https://example.com/approved"])
    }))
})
