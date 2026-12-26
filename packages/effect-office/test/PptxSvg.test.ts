import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Str from "effect/String"
import { Buffer } from "node:buffer"
import * as Font from "../src/Font.ts"
import * as Opc from "../src/Opc.ts"
import * as Pptx from "../src/Pptx.ts"
import { buildMinimalTtf } from "./utils.ts"

const emu = (points: number): number => points * 12_700

const place = (x: number, y: number, width: number, height: number, attributes = "") =>
  `<a:xfrm${attributes}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(width)}" cy="${emu(height)}"/></a:xfrm>`

const shape = (properties: string, more = "") =>
  `<p:sp><p:nvSpPr><p:cNvPr id="9" name="Shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${properties}</p:spPr>${more}</p:sp>`

const rect = `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`
const solid = (color: string) => `<a:solidFill>${color}</a:solidFill>`
const red = solid(`<a:srgbClr val="FF0000"/>`)

/** Text in Test Sans, without room around it. */
const textBody = (paragraphs: string, body = "") =>
  `<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"${body}</a:bodyPr><a:lstStyle/>${paragraphs}</p:txBody>`
const run = (text: string, properties = "") =>
  `<a:r><a:rPr sz="1000"${
    properties.startsWith("<") ? `>${properties}` : `${properties}>`
  }<a:latin typeface="Test Sans"/></a:rPr><a:t>${text}</a:t></a:r>`

/** A font whose every letter is a box, 400 wide and 700 tall, in a space of 600. */
const boxFont = (letters: string): Uint8Array => {
  const count = letters.length + 1
  const size = 36
  const glyf = new DataView(new ArrayBuffer(count * size))
  const loca = new DataView(new ArrayBuffer((count + 1) * 4))
  for (let glyph = 0; glyph <= count; glyph++) loca.setUint32(glyph * 4, glyph * size)
  for (let glyph = 0; glyph < count; glyph++) {
    const numbers = [1, 100, 0, 500, 700, 3, 0]
    Arr.forEach(numbers, (value, i) => glyf.setInt16(glyph * size + i * 2, value))
    Arr.forEach([1, 1, 1, 1], (flag, i) => glyf.setUint8(glyph * size + 14 + i, flag))
    Arr.forEach([100, 400, 0, -400, 0, 0, 700, 0], (step, i) => glyf.setInt16(glyph * size + 18 + i * 2, step))
  }
  return buildMinimalTtf(
    Arr.map(Str.split("")(letters), (char) => char.codePointAt(0)!),
    [["glyf", new Uint8Array(glyf.buffer)], ["loca", new Uint8Array(loca.buffer)]]
  )
}

const testSans = boxFont("abc •1.")

/** A deck with one slide that has the given shapes, and parts of it changed as text. */
const deckOf = Effect.fnUntraced(function*(
  shapes: string,
  options: {
    readonly layout?: string
    readonly slide?: Parameters<typeof Pptx.slide>[1]
    readonly edit?: (path: string, xml: string) => string
  } = {}
) {
  const made = Pptx.empty.pipe(Pptx.append([Pptx.slide(options.layout ?? "Blank", options.slide ?? {})]))
  const written = yield* made.pipe(Pptx.encode, Effect.flatMap(Opc.decode))
  const path = Pptx.nodes(made)[0]!.path
  const parts = new Map(Arr.map([...written.parts], ([name, part]) => {
    if (!name.endsWith(".xml") || !/slide|theme/.test(name)) return [name, part] as const
    const before = new TextDecoder().decode(part.bytes)
    const own = name === path ? before.replace("</p:spTree>", `${shapes}</p:spTree>`) : before
    const xml = options.edit === undefined ? own : options.edit(name, own)
    return [name, { ...part, bytes: new TextEncoder().encode(xml) }] as const
  }))
  return yield* Opc.encode({ ...written, parts }).pipe(
    Effect.flatMap(Pptx.decode),
    Effect.map(Pptx.registerFont("Test Sans", testSans))
  )
})

const draw = Effect.fnUntraced(function*(...args: Parameters<typeof deckOf>) {
  const deck = yield* deckOf(...args)
  return yield* Pptx.svg(deck, Pptx.nodes(deck)[0]!)
})

const page = `<rect fill="#ffffff" x="0" y="0" width="960" height="540"/>`

/** What is drawn on the page, without the document around it. */
const content = (drawn: Pptx.SlideSvg): string =>
  drawn.svg.slice(drawn.svg.indexOf(page) + page.length, -"</svg>".length)

describe("Pptx.svg", () => {
  it.effect("is an SVG document of the slide's size", () =>
    Effect.gen(function*() {
      const deck = Pptx.empty.pipe(Pptx.setSlideSize("4:3"), Pptx.append([Pptx.slide("Blank", {})]))
      const drawn = yield* Pptx.svg(deck, Pptx.nodes(deck)[0]!)
      assert.deepStrictEqual(drawn, {
        svg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 720 540" width="960" height="720">` +
          `<rect fill="#ffffff" x="0" y="0" width="720" height="540"/></svg>`,
        width: 960,
        height: 720,
        problems: []
      })
    }))

  it.effect("fails for a slide that is not in the presentation", () =>
    Effect.gen(function*() {
      const other = Pptx.empty.pipe(Pptx.append([Pptx.slide("Blank", {})]))
      const [slide] = Pptx.nodes(other)
      const error = yield* Pptx.empty.pipe(Pptx.svg(slide!), Effect.flip)
      assert.strictEqual(error.reason._tag, "NotFound")
    }))

  describe("shapes", () => {
    it.effect("turns and mirrors a shape about its middle", () =>
      Effect.gen(function*() {
        const drawn = yield* draw(shape(`${place(100, 50, 40, 20, ` rot="5400000" flipH="1"`)}${rect}${red}`))
        const [, transform = "", path] = /^<g transform="([^"]*)"><path fill="#ff0000"[^>]* d="([^"]*)"\/><\/g>$/
          .exec(content(drawn)) ?? []
        assert.strictEqual(path, "M0 0L40 0L40 20L0 20Z")
        assert.strictEqual(transform, "translate(100 50) rotate(90 20 10) matrix(-1 0 0 1 40 0)")
      }))

    it.effect("draws a preset shape by its adjustments", () =>
      Effect.gen(function*() {
        const geometry =
          `<a:prstGeom prst="triangle"><a:avLst><a:gd name="adj" fmla="val 25000"/></a:avLst></a:prstGeom>`
        const drawn = yield* draw(shape(`${place(0, 0, 40, 20)}${geometry}${red}`))
        assert.include(content(drawn), `d="M0 20L10 0L40 20Z"`)
      }))

    it.effect("draws a shape's own outline at its size", () =>
      Effect.gen(function*() {
        const geometry =
          `<a:custGeom><a:avLst/><a:gdLst><a:gd name="half" fmla="*/ w 1 2"/></a:gdLst><a:pathLst><a:path w="4" h="2">` +
          `<a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="4" y="1"/></a:lnTo><a:lnTo><a:pt x="0" y="2"/></a:lnTo><a:close/>` +
          `</a:path></a:pathLst></a:custGeom>`
        const drawn = yield* draw(shape(`${place(0, 0, 40, 20)}${geometry}${red}`))
        assert.include(content(drawn), `d="M0 0L40 10L0 20Z"`)
      }))

    it.effect("fits the shapes of a group to its box", () =>
      Effect.gen(function*() {
        const drawn = yield* draw(
          `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="8" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>` +
            `<a:off x="${emu(100)}" y="${emu(100)}"/><a:ext cx="${emu(50)}" cy="${emu(50)}"/>` +
            `<a:chOff x="0" y="0"/><a:chExt cx="${emu(100)}" cy="${emu(100)}"/></a:xfrm></p:grpSpPr>` +
            `${shape(`${place(20, 40, 40, 20)}${rect}${red}`)}</p:grpSp>`
        )
        assert.strictEqual(
          content(drawn),
          `<g transform="translate(110 120)"><path fill="#ff0000" fill-rule="evenodd" d="M0 0L20 0L20 10L0 10Z"/></g>`
        )
      }))

    it.effect("leaves out hidden shapes", () =>
      Effect.gen(function*() {
        const hidden = shape(`${place(0, 0, 40, 20)}${rect}${red}`).replace(`name="Shape"`, `name="Shape" hidden="1"`)
        const drawn = yield* draw(hidden)
        assert.strictEqual(content(drawn), "")
      }))
  })

  describe("colors", () => {
    const fillOf = (color: string, edit?: (path: string, xml: string) => string) =>
      Effect.map(
        draw(shape(`${place(0, 0, 40, 20)}${rect}${solid(color)}`), edit === undefined ? {} : { edit }),
        (drawn) =>
          /<path fill="([^"]*)"(?: fill-opacity="([^"]*)")?/.exec(content(drawn))?.slice(1).filter((part) =>
            part !== undefined
          )
      )

    it.effect("takes the theme's colors by the master's names for them", () =>
      Effect.gen(function*() {
        const swapped = yield* fillOf(
          `<a:schemeClr val="bg1"/>`,
          (path, xml) => path.includes("slideMaster") ? xml.replace(/bg1="lt1"/, `bg1="accent2"`) : xml
        )
        const direct = yield* fillOf(`<a:schemeClr val="accent2"/>`)
        assert.deepStrictEqual(swapped, direct)
      }))

    // As PowerPoint shows them
    it.effect("lightens, darkens and makes colors see-through", () =>
      Effect.gen(function*() {
        const blue = (change: string) => fillOf(`<a:srgbClr val="4472C4">${change}</a:srgbClr>`)
        const changes = [
          `<a:lumMod val="75000"/>`,
          `<a:lumMod val="20000"/><a:lumOff val="80000"/>`,
          `<a:alpha val="40000"/>`
        ]
        const shown = yield* Effect.forEach(changes, blue, { concurrency: 1 })
        assert.deepStrictEqual(shown, [["#2f5597"], ["#dae3f3"], ["#4472c4", "0.4"]])
      }))

    it.effect("blends gradients as light, as PowerPoint does", () =>
      Effect.gen(function*() {
        const drawn = yield* draw(shape(
          `${place(0, 0, 40, 20)}${rect}<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>` +
            `<a:gs pos="100000"><a:srgbClr val="00B050"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>`
        ))
        assert.match(drawn.svg, /offset="0\.5" stop-color="#bc8038"/)
      }))
  })

  describe("what slides take from their layout and master", () => {
    it.effect("draws the shapes of the master and layout under the slide's own, but not their placeholders", () =>
      Effect.gen(function*() {
        const band = (x: number) => shape(`${place(x, 0, 10, 10)}${rect}${red}`)
        const drawn = yield* draw(band(30), {
          edit: (path, xml) =>
            path.includes("slideMasters/slideMaster")
              ? xml.replace("</p:spTree>", `${band(10)}</p:spTree>`)
              : path.includes("slideLayouts/slideLayout")
              ? xml.replace("</p:spTree>", `${band(20)}</p:spTree>`)
              : xml
        })
        assert.deepStrictEqual(
          Arr.map([...content(drawn).matchAll(/translate\((\d+) 0\)/g)], ([, x]) => x),
          ["10", "20", "30"]
        )
      }))

    it.effect("places a placeholder, and styles its text, by the layout and master", () =>
      Effect.gen(function*() {
        const slide = { title: "a" }
        const edit = (color: string) => (path: string, xml: string) =>
          path.includes("slideMasters/slideMaster")
            ? xml.replace(/(<p:titleStyle>.*?<a:defRPr[^>]*>)/s, `$1${solid(`<a:srgbClr val="${color}"/>`)}`)
              .replace(
                /(<p:titleStyle>.*?<a:srgbClr val="[0-9A-F]{6}"\/><\/a:solidFill>)<a:solidFill>.*?<\/a:solidFill>/s,
                "$1"
              )
            : xml
        const drawn = yield* draw("", { layout: "Title Only", slide, edit: edit("123456") })
        const box = Pptx.layoutInfo(Pptx.empty).find(({ name }) => name === "Title Only")!
          .slots.find(({ type }) => type === "title")!.box!
        assert.include(content(drawn), `<g transform="translate(${box.x * 72} ${box.y * 72})">`)
        assert.include(content(drawn), `<path fill="#123456"`)
      }))

    it.effect("takes the background from the nearest of the slide, its layout and its master", () =>
      Effect.gen(function*() {
        const background = (color: string) =>
          `<p:cSld><p:bg><p:bgPr>${solid(`<a:srgbClr val="${color}"/>`)}<a:effectLst/></p:bgPr></p:bg>`
        const under = (path: string, xml: string) =>
          path.includes("slideMasters/slideMaster")
            ? xml.replace(/<p:cSld>(<p:bg>.*?<\/p:bg>)?/s, background("111111"))
            : path.includes("slideLayouts/slideLayout")
            ? xml.replace(/<p:cSld([^>]*)>/, background("222222").replace("<p:cSld>", "<p:cSld$1>"))
            : xml
        const fromLayout = yield* draw("", { edit: under })
        assert.include(fromLayout.svg, `<rect fill="#222222" x="0" y="0" width="960"`)
      }))
  })

  describe("text", () => {
    /** Where the letters are, and how wide and tall: each of Test Sans is a box. */
    const boxes = (drawn: Pptx.SlideSvg) =>
      Arr.map([...content(drawn).matchAll(/M(-?[\d.]+) (-?[\d.]+)/g)], ([, x, y]) => [Number(x), Number(y)])

    it.effect("breaks lines at the width of the box, in the text's own font", () =>
      Effect.gen(function*() {
        // Letters are 6 points wide, so "aa aa" takes 30 and "aa" 12
        const drawn = yield* draw(shape(`${place(0, 0, 20, 50)}${rect}`, textBody(`<a:p>${run("aa aa")}</a:p>`, ">")))
        const tops = [...new Set(Arr.map(boxes(drawn), ([, y]) => y))]
        assert.strictEqual(tops.length, 2)
        // PowerPoint puts lines 1.2 times their size apart in every font
        assert.closeTo(tops[1]! - tops[0]!, 12, 0.02)
      }))

    it.effect("aligns text in its box", () =>
      Effect.gen(function*() {
        const at = (align: string, anchor: string) =>
          Effect.map(
            draw(shape(
              `${place(0, 0, 100, 50)}${rect}`,
              textBody(`<a:p><a:pPr algn="${align}"/>${run("a")}</a:p>`, ` anchor="${anchor}">`)
            )),
            (drawn) => {
              const [, dx, dy] = /matrix\(1 0 0 1 (\S+) (\S+)\)/.exec(content(drawn)) ?? []
              const [x, y] = boxes(drawn)[0]!
              return [Number(dx) + x!, Number(dy) + y!] as const
            }
          )
        const [left, top] = yield* at("l", "t")
        const [right, bottom] = yield* at("r", "b")
        const [center, middle] = yield* at("ctr", "ctr")
        assert.closeTo(right - left, 94, 0.02)
        assert.closeTo(bottom - top, 38, 0.02)
        assert.closeTo(center - left, 47, 0.02)
        assert.closeTo(middle - top, 19, 0.02)
      }))

    it.effect("numbers the paragraphs of a list", () =>
      Effect.gen(function*() {
        const item = `<a:p><a:pPr marL="${emu(30)}" indent="-${emu(30)}"><a:buFont typeface="Test Sans"/>` +
          `<a:buAutoNum type="arabicPeriod" startAt="11"/></a:pPr>${run("a")}</a:p>`
        const drawn = yield* draw(shape(`${place(0, 0, 100, 50)}${rect}`, textBody(item, ">")))
        const [one, two, dot, letter] = Arr.map(boxes(drawn), ([x]) => x!)
        assert.deepStrictEqual([two! - one!, dot! - two!, letter! - one!].map(Math.round), [6, 6, 30])
      }))

    it.effect("links a shape to where it leads, but not to scripts", () =>
      Effect.gen(function*() {
        const link = (target: string) =>
          Effect.gen(function*() {
            const deck = Pptx.empty.pipe(Pptx.append([Pptx.slide("Blank", {
              shapes: [Pptx.textBox({ x: 0, y: 0, width: 2, height: 1, link: target }, ["a"])]
            })]))
            return (yield* Pptx.svg(deck, Pptx.nodes(deck)[0]!)).svg
          })
        const toPage = yield* link("https://example.com/?a=1&b=2")
        const toScript = yield* link("javascript:alert(1)")
        assert.include(toPage, `<a href="https://example.com/?a=1&amp;b=2">`)
        assert.notInclude(toScript, "<a ")
      }))

    it.effect("shows the number of the slide", () =>
      Effect.gen(function*() {
        const field = `<a:fld id="{0}" type="slidenum">${run("abc").slice(5, -6)}</a:fld>`
        const drawn = yield* draw(shape(`${place(0, 0, 100, 50)}${rect}`, textBody(`<a:p>${field}</a:p>`, ">")))
        assert.strictEqual(boxes(drawn).length, 1)
      }))
  })

  describe("fonts", () => {
    const text = (typeface: string, letters: string) =>
      shape(
        `${place(0, 0, 200, 50)}${rect}`,
        textBody(`<a:p>${run(letters).replace("Test Sans", typeface)}</a:p>`, ">")
      )

    it.effect("asks for the fonts that are not registered, once for each", () =>
      Effect.gen(function*() {
        const deck = yield* deckOf(text("Test Sans", "a") + text("Other Bold", "a") + text("Other Bold", "b"))
        const asked: Array<Font.MissingFont> = []
        const drawn = yield* Pptx.svg(deck, Pptx.nodes(deck)[0]!, {
          findFont: (font) => Effect.sync(() => (asked.push(font), testSans))
        })
        assert.deepStrictEqual(asked, [
          { name: "Other Bold", bold: false, italic: false, serif: false, monospace: false }
        ])
        assert.deepStrictEqual(drawn.problems, [])
      }))

    it.effect("passes on the error of a search", () =>
      Effect.gen(function*() {
        const deck = yield* deckOf(text("Other", "a"))
        const error = yield* deck.pipe(
          Pptx.svg(Pptx.nodes(deck)[0]!, { findFont: () => Effect.fail("offline" as const) }),
          Effect.flip
        )
        assert.strictEqual(error, "offline")
      }))

    it.effect("says which font another stands in for", () =>
      Effect.gen(function*() {
        const { problems } = yield* draw(text("Other", "a"))
        assert.deepStrictEqual(problems, ["the font Other, which there is no file of, so another stands in for it"])
      }))

    it.effect("draws letters that a font does not have in a fallback font", () =>
      Effect.gen(function*() {
        const deck = yield* deckOf(text("Test Sans", "a中"))
        const slide = Pptx.nodes(deck)[0]!
        const without = yield* Pptx.svg(deck, slide)
        const fallback = yield* Font.decode(boxFont("中"))
        const withFallback = yield* Pptx.svg(deck, slide, { fallbackFonts: [fallback] })
        assert.deepStrictEqual(without.problems, ["letters that no font at hand has, such as 中"])
        assert.deepStrictEqual(withFallback.problems, [])
      }))
  })

  it.effect("puts pictures into the document, cropped", () =>
    Effect.gen(function*() {
      const png = Buffer.from(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC",
        "base64"
      )
      const deck = Pptx.empty.pipe(Pptx.append([Pptx.slide("Blank", {
        shapes: [Pptx.image(png, { x: 1, y: 1, width: 2, height: 1, crop: { left: 0.5 } })]
      })]))
      const drawn = yield* Pptx.svg(deck, Pptx.nodes(deck)[0]!)
      assert.include(drawn.svg, `href="data:image/png;base64,${png.toString("base64")}"`)
      // Half of it is cut off, so the whole is twice as wide as the box
      assert.match(drawn.svg, /<image[^>]* x="-144"[^>]* width="288" height="72"/)
    }))

  it.effect("grows the rows of a table to their text", () =>
    Effect.gen(function*() {
      const cell = (text: string) =>
        `<a:tc><a:txBody><a:bodyPr/><a:p>${run(text)}</a:p></a:txBody><a:tcPr marL="0" marR="0" marT="0" marB="0">` +
        `<a:lnB w="12700">${red}</a:lnB></a:tcPr></a:tc>`
      const row = (text: string) => `<a:tr h="${emu(5)}">${cell(text)}</a:tr>`
      const drawn = yield* draw(
        `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
          `<p:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(20)}" cy="${
            emu(10)
          }"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">` +
          `<a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="${emu(20)}"/></a:tblGrid>${row("aa aa")}${row("a")}</a:tbl>` +
          `</a:graphicData></a:graphic></p:graphicFrame>`
      )
      const lines = Arr.map([...drawn.svg.matchAll(/stroke="#ff0000"[^>]* d="M0 ([\d.]+)L20 /g)], ([, y]) => Number(y))
      assert.deepStrictEqual(lines.map((y) => Math.round(y)), [24, 36])
    }))

  describe("charts", () => {
    const drawChart = Effect.fnUntraced(function*(chart: Parameters<typeof Pptx.chart>[0]) {
      const deck = Pptx.empty.pipe(
        Pptx.append([Pptx.slide("Blank", {
          shapes: [Pptx.chart(chart, { x: 1, y: 1, width: 6, height: 4 })]
        })]),
        Pptx.registerFont("Calibri", testSans)
      )
      return yield* Pptx.svg(deck, Pptx.nodes(deck)[0]!)
    })

    it.effect("draws a column chart with bars in its series colors", () =>
      Effect.gen(function*() {
        const drawn = yield* drawChart({
          type: "column",
          title: "Sales",
          categories: ["Q1", "Q2", "Q3"],
          series: [
            { name: "East", values: [10, 20, 30], color: "112233" },
            { name: "West", values: [15, 25, 5], color: "CC4400" }
          ]
        })
        assert.deepStrictEqual(drawn.problems, [])
        assert.include(drawn.svg, `fill="#112233"`)
        assert.include(drawn.svg, `fill="#cc4400"`)
      }))

    it.effect("draws a horizontal stacked bar chart with data labels", () =>
      Effect.gen(function*() {
        const drawn = yield* drawChart({
          type: "bar",
          stacking: "percent",
          categories: ["A", "B"],
          series: [
            { name: "One", values: [30, 60], color: "2255AA" },
            { name: "Two", values: [70, 40], color: "EE7722" }
          ],
          dataLabels: { value: true }
        })
        assert.deepStrictEqual(drawn.problems, [])
        assert.include(drawn.svg, `fill="#2255aa"`)
        assert.include(drawn.svg, `fill="#ee7722"`)
      }))

    it.effect("draws a line chart with smooth curves, markers, and blank gaps", () =>
      Effect.gen(function*() {
        const drawn = yield* drawChart({
          type: "line",
          categories: ["Jan", "Feb", "Mar", "Apr", "May"],
          blanks: "gap",
          series: [
            {
              name: "Trend",
              values: [1, 4, null, 2, 5],
              color: "008844",
              smooth: true,
              marker: { symbol: "diamond", size: 6 }
            }
          ]
        })
        assert.deepStrictEqual(drawn.problems, [])
        assert.include(drawn.svg, `stroke="#008844"`)
        assert.include(drawn.svg, `fill="#008844"`)
      }))

    it.effect("draws a stacked area chart", () =>
      Effect.gen(function*() {
        const drawn = yield* drawChart({
          type: "area",
          stacking: "normal",
          categories: ["Q1", "Q2", "Q3"],
          series: [
            { name: "Base", values: [10, 15, 12], color: "3366CC" },
            { name: "Extra", values: [5, 8, 9], color: "99CCFF" }
          ]
        })
        assert.deepStrictEqual(drawn.problems, [])
        assert.include(drawn.svg, `fill="#3366cc"`)
        assert.include(drawn.svg, `fill="#99ccff"`)
      }))

    it.effect("draws pie and doughnut charts with slice fills and percent labels", () =>
      Effect.gen(function*() {
        const doughnut = yield* drawChart({
          type: "doughnut",
          holeSize: 55,
          firstSliceAngle: 45,
          categories: ["A", "B", "C"],
          series: [{
            name: "Share",
            values: [50, 30, 20],
            pointColors: ["AA0000", "00AA00", "0000AA"]
          }],
          dataLabels: { percent: true }
        })
        assert.deepStrictEqual(doughnut.problems, [])
        assert.include(doughnut.svg, `fill="#aa0000"`)
        assert.include(doughnut.svg, `fill="#00aa00"`)
        assert.include(doughnut.svg, `fill="#0000aa"`)

        const pie = yield* drawChart({
          type: "pie",
          categories: ["X", "Y"],
          series: [{ name: "Split", values: [75, 25], pointColors: ["123456", "654321"] }],
          dataLabels: { percent: true, position: "outsideEnd" }
        })
        assert.deepStrictEqual(pie.problems, [])
        assert.include(pie.svg, `fill="#123456"`)
        assert.include(pie.svg, `fill="#654321"`)
      }))

    it.effect("draws a scatter chart and a combo chart with a secondary axis", () =>
      Effect.gen(function*() {
        const scatter = yield* drawChart({
          type: "scatter",
          series: [{
            name: "Points",
            x: [1, 2, 3],
            values: [2, 5, 4],
            color: "8844CC",
            marker: { symbol: "circle", size: 6 }
          }]
        })
        assert.deepStrictEqual(scatter.problems, [])
        assert.include(scatter.svg, `fill="#8844cc"`)

        const combo = yield* drawChart({
          type: "column",
          categories: ["Q1", "Q2", "Q3"],
          series: [
            { name: "Volume", values: [100, 150, 120], color: "4472C4" },
            { name: "Rate", type: "line", secondary: true, values: [0.1, 0.2, 0.15], color: "ED7D31" }
          ]
        })
        assert.deepStrictEqual(combo.problems, [])
        assert.include(combo.svg, `fill="#4472c4"`)
        assert.include(combo.svg, `stroke="#ed7d31"`)
      }))

    it.effect("reports unsupported chart kinds and 3-D chart looks in problems", () =>
      Effect.gen(function*() {
        const base = Pptx.empty.pipe(
          Pptx.append([Pptx.slide("Blank", {
            shapes: [Pptx.chart(
              { type: "column", categories: ["a"], series: [{ name: "b", values: [1] }] },
              { x: 1, y: 1, width: 4, height: 3 }
            )]
          })])
        )
        const written = yield* base.pipe(Pptx.encode, Effect.flatMap(Opc.decode))
        const editChart = (replace: (xml: string) => string) => {
          const parts = new Map(Arr.map([...written.parts], ([name, part]) => {
            if (!name.startsWith("ppt/charts/chart")) return [name, part] as const
            const xml = replace(new TextDecoder().decode(part.bytes))
            return [name, { ...part, bytes: new TextEncoder().encode(xml) }] as const
          }))
          return Opc.encode({ ...written, parts }).pipe(
            Effect.flatMap(Pptx.decode),
            Effect.map(Pptx.registerFont("Calibri", testSans))
          )
        }
        const surface = yield* editChart((xml) =>
          xml.replace(/<c:barChart>[\s\S]*?<\/c:barChart>/, "<c:surfaceChart/>")
        )
        assert.include(
          (yield* Pptx.svg(surface, Pptx.nodes(surface)[0]!)).problems,
          "a chart of a kind that cannot be drawn"
        )

        const bar3d = yield* editChart((xml) =>
          xml.replace("<c:barChart>", "<c:bar3DChart>").replace("</c:barChart>", "</c:bar3DChart>")
        )
        assert.include((yield* Pptx.svg(bar3d, Pptx.nodes(bar3d)[0]!)).problems, "the 3-D look of a chart")

        // Hostile huge ptCount must not OOM or throw RangeError
        const hugeCount = yield* editChart((xml) =>
          xml.replace(/<c:ptCount val="1"\/>/g, `<c:ptCount val="5000000000"/>`)
        )
        const drawnHuge = yield* Pptx.svg(hugeCount, Pptx.nodes(hugeCount)[0]!)
        assert.include(drawnHuge.svg, "<svg ")
      }))
  })

  describe("WordArt and metafiles", () => {
    it.effect("warps glyph outlines for preset WordArt shapes without reporting a problem", () =>
      Effect.gen(function*() {
        const plain = yield* draw(
          shape(`${place(10, 10, 120, 40)}${rect}`, textBody(`<a:p>${run("abc")}</a:p>`, `>`))
        )
        const arched = yield* draw(
          shape(
            `${place(10, 10, 120, 40)}${rect}`,
            `<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:prstTxWarp prst="textArchUp"><a:avLst/></a:prstTxWarp></a:bodyPr><a:lstStyle/><a:p>${
              run("abc")
            }</a:p></p:txBody>`
          )
        )
        assert.deepStrictEqual(arched.problems, [])
        assert.notStrictEqual(content(arched), content(plain))

        const unknown = yield* draw(
          shape(
            `${place(10, 10, 120, 40)}${rect}`,
            `<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:prstTxWarp prst="textFutureWarp"/></a:bodyPr><a:lstStyle/><a:p>${
              run("abc")
            }</a:p></p:txBody>`
          )
        )
        assert.include(unknown.problems, "text that is bent to a shape")
      }))

    it.effect("decodes EMF and WMF vector pictures into embedded SVG", () =>
      Effect.gen(function*() {
        // Minimal valid EMF: EMR_HEADER (88) + EMR_CREATEBRUSHINDIRECT (24) + EMR_SELECTOBJECT (12) + EMR_RECTANGLE (24) + EMR_EOF (20)
        const emf = new Uint8Array(88 + 24 + 12 + 24 + 20)
        const ev = new DataView(emf.buffer)
        ev.setUint32(0, 1, true) // EMR_HEADER
        ev.setUint32(4, 88, true)
        ev.setInt32(16, 100, true) // bounds right
        ev.setInt32(20, 50, true) // bounds bottom
        ev.setInt32(32, 3528, true) // frame right (0.01mm = 100pt)
        ev.setInt32(36, 1764, true) // frame bottom (50pt)
        ev.setUint32(40, 0x464d4520, true) // " EMF"
        ev.setUint32(48, emf.length, true)
        ev.setUint32(52, 5, true)
        ev.setUint32(88, 39, true) // EMR_CREATEBRUSHINDIRECT
        ev.setUint32(92, 24, true)
        ev.setUint32(96, 1, true) // ihBrush = 1
        ev.setUint32(100, 0, true) // BS_SOLID
        ev.setUint32(104, 0x00cc4411, true) // RGB(0x11, 0x44, 0xcc)
        ev.setUint32(112, 37, true) // EMR_SELECTOBJECT
        ev.setUint32(116, 12, true)
        ev.setUint32(120, 1, true)
        ev.setUint32(124, 43, true) // EMR_RECTANGLE
        ev.setUint32(128, 24, true)
        ev.setInt32(132, 10, true)
        ev.setInt32(136, 10, true)
        ev.setInt32(140, 90, true)
        ev.setInt32(144, 40, true)
        ev.setUint32(148, 14, true) // EMR_EOF
        ev.setUint32(152, 20, true)

        // Minimal valid Placeable WMF: 22-byte Aldus header + 18-byte WMF header + CREATEBRUSHINDIRECT (14) + SELECTOBJECT (8) + ELLIPSE (14) + EOF (6)
        const wmf = new Uint8Array(22 + 18 + 14 + 8 + 14 + 6)
        const wv = new DataView(wmf.buffer)
        wv.setUint32(0, 0x9ac6cdd7, true)
        wv.setInt16(10, 100, true) // right
        wv.setInt16(12, 50, true) // bottom
        wv.setUint16(14, 72, true) // inch
        wv.setUint16(22, 1, true) // memory metafile
        wv.setUint16(24, 9, true) // headerSize in words
        wv.setUint16(26, 0x0300, true)
        wv.setUint32(40, 7, true) // CREATEBRUSHINDIRECT (14 bytes = 7 words)
        wv.setUint16(44, 0x02fc, true)
        wv.setUint16(46, 0, true) // BS_SOLID
        wv.setUint32(48, 0x0022aa33, true) // RGB(0x33, 0xaa, 0x22)
        wv.setUint32(54, 4, true) // SELECTOBJECT (8 bytes = 4 words)
        wv.setUint16(58, 0x012d, true)
        wv.setUint16(60, 0, true)
        wv.setUint32(62, 7, true) // ELLIPSE (14 bytes = 7 words)
        wv.setUint16(66, 0x0418, true)
        wv.setInt16(68, 45, true) // bottom
        wv.setInt16(70, 95, true) // right
        wv.setInt16(72, 5, true) // top
        wv.setInt16(74, 5, true) // left
        wv.setUint32(76, 3, true) // EOF
        wv.setUint16(80, 0, true)

        const embedMetafile = Effect.fnUntraced(function*(ext: "emf" | "wmf", bytes: Uint8Array) {
          const png = Buffer.from(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC",
            "base64"
          )
          const base = Pptx.empty.pipe(Pptx.append([Pptx.slide("Blank", {
            shapes: [Pptx.image(png, { x: 1, y: 1, width: 2, height: 1 })]
          })]))
          const written = yield* base.pipe(Pptx.encode, Effect.flatMap(Opc.decode))
          const parts = new Map(Arr.map([...written.parts], ([name, part]) => {
            if (name === "ppt/media/image1.png") {
              return [`ppt/media/image1.${ext}`, { ...part, path: `ppt/media/image1.${ext}`, bytes }] as const
            }
            if (name.endsWith(".rels")) {
              const xml = new TextDecoder().decode(part.bytes).replace("image1.png", `image1.${ext}`)
              return [name, { ...part, bytes: new TextEncoder().encode(xml) }] as const
            }
            return [name, part] as const
          }))
          const deck = yield* Opc.encode({ ...written, parts }).pipe(Effect.flatMap(Pptx.decode))
          return yield* Pptx.svg(deck, Pptx.nodes(deck)[0]!)
        })

        const drawnEmf = yield* embedMetafile("emf", emf)
        assert.deepStrictEqual(drawnEmf.problems, [])
        const emfMatch = /href="data:image\/svg\+xml;base64,([^"]+)"/.exec(drawnEmf.svg)
        assert.isNotNull(emfMatch)
        const emfSvg = Buffer.from(emfMatch![1]!, "base64").toString("utf8")
        assert.include(emfSvg, `fill="#1144cc"`)

        const drawnWmf = yield* embedMetafile("wmf", wmf)
        assert.deepStrictEqual(drawnWmf.problems, [])
        const wmfMatch = /href="data:image\/svg\+xml;base64,([^"]+)"/.exec(drawnWmf.svg)
        assert.isNotNull(wmfMatch)
        const wmfSvg = Buffer.from(wmfMatch![1]!, "base64").toString("utf8")
        assert.include(wmfSvg, `fill="#33aa22"`)
      }))
  })
})
