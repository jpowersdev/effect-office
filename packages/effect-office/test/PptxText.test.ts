import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import { readFileSync } from "node:fs"
import * as Fit from "../src/internal/pptxFit.ts"
import * as Paragraphs from "../src/internal/pptxParagraph.ts"
import * as Sizes from "../src/internal/pptxSize.ts"
import type * as TextStyles from "../src/internal/pptxStyle.ts"
import { child, descend, descendants, el, elements as elementsOf } from "../src/internal/xml.ts"
import * as Opc from "../src/Opc.ts"
import * as Pptx from "../src/Pptx.ts"
import { buildMinimalTtf } from "./utils.ts"

const lastSlide = (deck: Pptx.Presentation): Xml.Element => {
  const path = Arr.lastNonEmpty(Pptx.nodes(deck) as Arr.NonEmptyReadonlyArray<Pptx.Node>).path
  return Opc.getXml(deck.package, path)!
}

/** Each paragraph's `a:pPr` attributes and the name and attributes of its bullet elements. */
const paragraphs = (shape: Xml.Element) =>
  Arr.map(descendants(shape, "a:p"), (p) => {
    const pPr = child(p, "a:pPr")
    return {
      ...pPr?.attributes,
      ...Object.fromEntries(
        Arr.flatMap(
          pPr?.children ?? [],
          (c) => typeof c !== "string" && c.name.startsWith("a:bu") ? [[c.name, c.attributes]] : []
        )
      )
    }
  })

const textBoxShape = (paragraphs: ReadonlyArray<Pptx.ListItem | Pptx.Paragraph>, options = {}) => {
  const deck = Pptx.empty.pipe(
    Pptx.append([
      Pptx.slide("Blank", {
        shapes: [Pptx.textBox({ x: 1, y: 1, width: 4, height: 3, ...options }, paragraphs as never)]
      })
    ])
  )
  return descendants(lastSlide(deck), "p:sp")[0]!
}

const bodyShape = (body: ReadonlyArray<RichTextOrParagraph>) => {
  const deck = Pptx.empty.pipe(Pptx.append([Pptx.slide("Title and Content", { body })]))
  return descendants(lastSlide(deck), "p:sp")[0]!
}

type RichTextOrParagraph = string | Pptx.Paragraph

describe("Pptx paragraphs", () => {
  it("keeps the size of an empty last line at the end of its paragraph, without an empty run", () => {
    const shape = textBoxShape([
      Pptx.paragraph([Pptx.text("", { size: 10 })]),
      Pptx.paragraph([Pptx.text("a\n", { size: 9 })]),
      "b"
    ])
    assert.deepStrictEqual(
      Arr.map(
        descendants(shape, "a:p"),
        (p) => Arr.map(elementsOf(p), (e) => [e.name, e.name === "a:endParaRPr" ? e.attributes.sz : undefined])
      ),
      [
        [["a:endParaRPr", "1000"]],
        [["a:r", undefined], ["a:br", undefined], ["a:endParaRPr", "900"]],
        [["a:r", undefined]]
      ]
    )
  })

  it("hangs a bullet in a text box, a half inch further in at each level", () => {
    const shape = textBoxShape(Pptx.bullets(["a", { content: "b", items: ["c"] }]))
    assert.deepStrictEqual(paragraphs(shape), [
      { marL: "228600", indent: "-228600", "a:buFont": { typeface: "Arial" }, "a:buChar": { char: "\u2022" } },
      { marL: "228600", indent: "-228600", "a:buFont": { typeface: "Arial" }, "a:buChar": { char: "\u2022" } },
      {
        lvl: "1",
        marL: "685800",
        indent: "-228600",
        "a:buFont": { typeface: "Arial" },
        "a:buChar": { char: "\u2013" }
      }
    ])
  })

  it("keeps the bullet and indent a layout gives a placeholder level", () => {
    const shape = bodyShape([Pptx.paragraph("a", { bullet: true }), Pptx.paragraph("b", { level: 1 })])
    assert.deepStrictEqual(paragraphs(shape), [{}, { lvl: "1" }])
  })

  it("starts the text where the bullet was when a placeholder's bullet is hidden", () => {
    const shape = bodyShape([Pptx.paragraph("a", { bullet: false })])
    assert.deepStrictEqual(paragraphs(shape), [{ marL: "0", indent: "0", "a:buNone": {} }])
  })

  it("numbers a list on every paragraph, as PowerPoint does, with sub-items in letters", () => {
    const shape = textBoxShape(Pptx.numbered(["a", { content: "b", items: ["c"] }, "d"], { start: 3 }))
    assert.deepStrictEqual(Arr.map(paragraphs(shape), (p) => [p.lvl, p["a:buAutoNum"]]), [
      [undefined, { type: "arabicPeriod", startAt: "3" }],
      [undefined, { type: "arabicPeriod", startAt: "3" }],
      ["1", { type: "alphaLcPeriod" }],
      [undefined, { type: "arabicPeriod", startAt: "3" }]
    ])
  })

  it("numbers a bulleted placeholder level with a wider hang where the bullet was", () => {
    const shape = bodyShape(Pptx.numbered(["a"], { style: "(i)" }))
    assert.deepStrictEqual(paragraphs(shape), [
      {
        marL: "342900",
        indent: "-342900",
        "a:buFont": { typeface: "+mj-lt" },
        "a:buAutoNum": { type: "romanLcParenBoth" }
      }
    ])
  })

  it("turns an inherited picture bullet into a character when given a font", () => {
    const levels = Arr.makeBy(9, (): TextStyles.LevelStyle => ({ bullet: "picture" }))
    const context: TextStyles.TextContext = { levels, body: {}, majorFont: undefined, minorFont: undefined }
    const written = Paragraphs.writeParagraph(Pptx.paragraph("a", { bullet: { font: "Wingdings" } }), context)
    assert.deepStrictEqual(
      Arr.map(elementsOf(child(written.element, "a:pPr")!), (e) => [e.name, e.attributes]),
      [["a:buFont", { typeface: "Wingdings" }], ["a:buChar", { char: "\u2022" }]]
    )
  })

  it("writes a custom bullet's character, font, color and size", () => {
    const shape = textBoxShape([
      Pptx.paragraph("a", { bullet: { char: "\u2713", font: "Segoe UI Symbol", color: "16A34A", size: 1.2 } })
    ])
    const pPr = descend(shape, "p:txBody", "a:p", "a:pPr")!
    assert.deepStrictEqual(
      Arr.flatMap(pPr.children, (c) => typeof c === "string" ? [] : [c.name]),
      ["a:buClr", "a:buSzPct", "a:buFont", "a:buChar"]
    )
    assert.deepStrictEqual(paragraphs(shape)[0]?.["a:buSzPct"], { val: "120000" })
  })

  it("sets explicit indents and spacing in points", () => {
    const shape = textBoxShape([
      Pptx.paragraph("a", { indent: { left: 36, firstLine: 18 }, spaceBefore: 6, spaceAfter: 3, lineSpacing: 1.5 })
    ])
    const pPr = descend(shape, "p:txBody", "a:p", "a:pPr")!
    assert.deepStrictEqual(pPr.attributes, { marL: "457200", indent: "228600" })
    assert.deepStrictEqual(
      Arr.flatMap(pPr.children, (c) => typeof c === "string" ? [] : [[c.name, elementsOf(c)[0]?.attributes.val]]),
      [["a:lnSpc", "150000"], ["a:spcBef", "600"], ["a:spcAft", "300"]]
    )
  })

  it("rejects a level beyond 8 and a bullet of more than one character", () => {
    assert.throws(() => textBoxShape([Pptx.paragraph("a", { level: 9 })]), /level must be an integer from 0 to 8/)
    assert.throws(() => textBoxShape([Pptx.paragraph("a", { bullet: { char: "->" } })]), /one character/)
  })

  it("writes character spacing, superscript, subscript and highlight", () => {
    const shape = textBoxShape([
      Pptx.paragraph([
        Pptx.text("a", { characterSpacing: 1.5, vertAlign: "superscript" }),
        Pptx.text("b", { vertAlign: "subscript", highlight: "FDE047" })
      ])
    ])
    const [a, b] = descendants(shape, "a:rPr")
    assert.deepStrictEqual(
      [a?.attributes.spc, a?.attributes.baseline, b?.attributes.baseline],
      ["150", "30000", "-25000"]
    )
    assert.strictEqual(descend(b, "a:highlight", "a:srgbClr")?.attributes.val, "FDE047")
  })

  it("pads each side of a text box and turns off wrapping", () => {
    const shape = textBoxShape(["a"], { padding: { left: 0.5, top: 0.25 }, wrap: false })
    assert.deepStrictEqual(descend(shape, "p:txBody", "a:bodyPr")?.attributes, {
      lIns: "457200",
      tIns: "228600",
      wrap: "none"
    })
  })
})

const tableOf = (table: Pptx.Table) => {
  const deck = Pptx.empty.pipe(Pptx.append([Pptx.slide("Blank", { shapes: [table] })]))
  return descendants(lastSlide(deck), "a:tbl")[0]!
}

/** Each cell's four sides as `color/width-in-EMU/dash`, or `none`. */
const sidesOf = (tbl: Xml.Element) =>
  Arr.map(
    descendants(tbl, "a:tr"),
    (tr) =>
      Arr.map(descendants(tr, "a:tc"), (tc) =>
        Arr.map(["a:lnL", "a:lnR", "a:lnT", "a:lnB"], (name) => {
          const line = descend(tc, "a:tcPr", name)!
          if (child(line, "a:noFill") !== undefined) return "none"
          const color = descend(line, "a:solidFill", "a:srgbClr")?.attributes.val
          const dash = child(line, "a:prstDash")?.attributes.val
          return `${color}/${line.attributes.w}${dash === undefined ? "" : `/${dash}`}`
        }).join(" "))
  )

describe("Pptx tables", () => {
  it("draws a cell's side on the neighbour that shares it, the later cell winning", () => {
    const tbl = tableOf(Pptx.table({ x: 0, y: 0, width: 2, height: 1, border: { color: "000000", width: 1 } }, [
      [Pptx.cell("a", { border: { right: { color: "FF0000", width: 2, dash: "dash" } } }), "b"],
      ["c", Pptx.cell("d", { border: { top: "none", left: { color: "00FF00" } } })]
    ]))
    const k = "000000/12700"
    assert.deepStrictEqual(sidesOf(tbl), [
      [`${k} FF0000/25400/dash ${k} ${k}`, `FF0000/25400/dash ${k} ${k} none`],
      [`${k} 00FF00/12700 ${k} ${k}`, `00FF00/12700 ${k} none ${k}`]
    ])
  })

  it("draws only the outer edges of a merged cell", () => {
    const tbl = tableOf(Pptx.table({ x: 0, y: 0, width: 2, height: 1, border: { color: "000000", width: 1 } }, [
      [Pptx.cell("a", { colSpan: 2 })],
      ["b", "c"]
    ]))
    const k = "000000/12700"
    assert.deepStrictEqual(sidesOf(tbl)[0], [`${k} ${k} ${k} ${k}`, `none ${k} ${k} ${k}`])
  })

  it("draws a line set on part of a merged cell's edge along all of it", () => {
    const tbl = tableOf(Pptx.table({ x: 0, y: 0, width: 2, height: 1, border: { color: "000000", width: 1 } }, [
      [Pptx.cell("a", { colSpan: 2 })],
      ["b", Pptx.cell("c", { border: { top: { color: "FF0000" } } })]
    ]))
    const [k, red] = ["000000/12700", "FF0000/12700"]
    assert.deepStrictEqual(sidesOf(tbl), [
      [`${k} ${k} ${k} ${red}`, `none ${k} ${k} ${red}`],
      [`${k} ${k} ${red} ${k}`, `${k} ${k} ${red} ${k}`]
    ])
  })

  it("draws no lines at all for a borderless table", () => {
    const tbl = tableOf(Pptx.table({ x: 0, y: 0, width: 2, height: 1, border: "none" }, [["a"]]))
    assert.deepStrictEqual(sidesOf(tbl), [["none none none none"]])
  })

  it("gives rows without a height a share of what is left", () => {
    const tbl = tableOf(Pptx.table({ x: 0, y: 0, width: 2, height: 3, rowHeights: [1] }, [["a"], ["b"], ["c"]]))
    assert.deepStrictEqual(Arr.map(descendants(tbl, "a:tr"), (tr) => tr.attributes.h), ["914400", "914400", "914400"])
    assert.throws(
      () => tableOf(Pptx.table({ x: 0, y: 0, width: 2, height: 1, rowHeights: [1] }, [["a"], ["b"]])),
      /must be less than the table's height/
    )
  })

  it("pads and aligns a cell over the table's padding", () => {
    const tbl = tableOf(Pptx.table({ x: 0, y: 0, width: 2, height: 1, padding: 0.2 }, [[
      Pptx.cell("a", { padding: { left: 0.5 }, valign: "bottom" })
    ]]))
    const { anchor, marB, marL, marR, marT } = descend(tbl, "a:tr", "a:tc", "a:tcPr")!.attributes
    assert.deepStrictEqual([marL, marR, marT, marB, anchor], ["457200", "182880", "182880", "182880", "b"])
  })
})

// 168 by 189 pixels
const portrait = new Uint8Array(readFileSync(new URL("fixtures/foreign/ffc.png", import.meta.url)))

const pictureOf = (image: Pptx.Image) => {
  const deck = Pptx.empty.pipe(Pptx.append([Pptx.slide("Blank", { shapes: [image] })]))
  const pic = descendants(lastSlide(deck), "p:pic")[0]!
  const off = descendants(pic, "a:off")[0]!.attributes
  const ext = descendants(pic, "a:ext")[0]!.attributes
  return {
    box: Arr.map([off.x, off.y, ext.cx, ext.cy], (v) => Number(v) / 914_400),
    srcRect: descendants(pic, "a:srcRect")[0]?.attributes
  }
}

describe("Pptx images", () => {
  it("shrinks a contained image into its box, centered", () => {
    const { box, srcRect } = pictureOf(Pptx.image(portrait, { x: 1, y: 1, width: 3, height: 1.89, fit: "contain" }))
    assert.deepStrictEqual([box, srcRect], [[1.66, 1, 1.68, 1.89], undefined])
  })

  it("crops a covering image evenly to the box's shape", () => {
    const wide = pictureOf(Pptx.image(portrait, { x: 0, y: 0, width: 1.68, height: 0.945, fit: "cover" }))
    assert.deepStrictEqual(wide, { box: [0, 0, 1.68, 0.945], srcRect: { t: "25000", b: "25000" } })
  })

  it("crops first, and sizes a free image by what is left", () => {
    const { box, srcRect } = pictureOf(Pptx.image(portrait, { x: 0, y: 0, width: 0.84, crop: { left: 0.5 } }))
    assert.deepStrictEqual([box, srcRect], [[0, 0, 0.84, 1.89], { l: "50000" }])
  })

  it("rejects a crop that leaves nothing", () => {
    assert.throws(
      () => pictureOf(Pptx.image(portrait, { x: 0, y: 0, width: 1, crop: { left: 0.5, right: 0.5 } })),
      /must leave some of the image/
    )
    // Written in 100000ths, this crop would leave nothing
    assert.throws(
      () => pictureOf(Pptx.image(portrait, { x: 0, y: 0, width: 1, crop: { left: 0.999996 } })),
      /must leave some of the image/
    )
  })
})

const boxOfShape = (shape: Xml.Element) => {
  const off = descendants(shape, "a:off")[0]!.attributes
  const ext = descendants(shape, "a:ext")[0]!.attributes
  return Arr.map([off.x, off.y, ext.cx, ext.cy], (v) => Number(v) / 914_400)
}

describe("Pptx slide size", () => {
  const deck = Pptx.empty.pipe(Pptx.append([
    Pptx.slide("Blank", {
      shapes: [
        Pptx.textBox({ x: 4, y: 1, width: 4, height: 2 }, ["a"]),
        Pptx.image(portrait, { x: 4, y: 3, width: 1.68, height: 1.89 }),
        Pptx.table({ x: 0, y: 5, width: 4, height: 1 }, [["a", "b"]])
      ]
    })
  ]))
  const sldSz = (d: Pptx.Presentation) => descendants(Opc.getXml(d.package, d.main)!, "p:sldSz")[0]!.attributes

  it("writes a preset's size and name", () => {
    const resized = Pptx.setSlideSize(deck, "16:10")
    assert.deepStrictEqual(sldSz(resized), { cx: "9144000", cy: "5715000", type: "screen16x10" })
    assert.deepStrictEqual(Pptx.slideSize(resized), { width: 10, height: 6.25 })
  })

  it("stretches shapes and layouts with the slide, keeping pictures in shape", () => {
    const resized = Pptx.setSlideSize(deck, { width: 10, height: 7.5 })
    const shapes = descendants(lastSlide(resized), "p:spTree")[0]!
    const [box, picture] = [descendants(shapes, "p:sp")[0]!, descendants(shapes, "p:pic")[0]!]
    assert.deepStrictEqual(boxOfShape(box), [3, 1, 3, 2])
    // 0.75 of its size, centered where the stretched box would be
    assert.deepStrictEqual(boxOfShape(picture), [3, 3.23625, 1.26, 1.4175])
    assert.deepStrictEqual(
      Arr.map(descendants(shapes, "a:gridCol"), (col) => Number(col.attributes.w) / 914_400),
      [1.5, 1.5]
    )
    const layout = Opc.getXml(resized.package, "ppt/slideLayouts/slideLayout2.xml")!
    assert.deepStrictEqual(boxOfShape(descendants(layout, "p:sp")[0]!), [0.5625, 0.4, 8.8725, 1.2])
  })

  it("stretches shapes wrapped for older readers, and ink", () => {
    const xfrm = (name: string) =>
      el(name, {}, [el("a:off", { x: "100", y: "100" }), el("a:ext", { cx: "100", cy: "100" })])
    const shape = el("p:sp", {}, [el("p:spPr", {}, [xfrm("a:xfrm")])])
    const ink = el("p:contentPart", {}, [xfrm("p14:xfrm")])
    const slide = el("p:sld", {}, [
      el("p:cSld", {}, [
        el("p:spTree", {}, [
          el("mc:AlternateContent", {}, [el("mc:Choice", { Requires: "p14" }, [ink]), el("mc:Fallback", {}, [shape])])
        ])
      ])
    ])
    const scaled = Sizes.scaleSlidePart(slide, 0.5, 2)
    assert.deepStrictEqual(
      Arr.map(descendants(scaled, "a:ext"), (e) => e.attributes),
      [{ cx: "50", cy: "200" }, { cx: "50", cy: "200" }]
    )
  })

  it("changes only the size when asked not to scale", () => {
    const resized = Pptx.setSlideSize(deck, "4:3", { scale: false })
    assert.deepStrictEqual(boxOfShape(descendants(lastSlide(resized), "p:sp")[0]!), [4, 1, 4, 2])
  })

  it("rejects a size PowerPoint cannot show", () => {
    assert.throws(() => Pptx.setSlideSize(deck, { width: 0.5, height: 7.5 }), /from 1 to 56 inches/)
  })
})

describe("Pptx text measure", () => {
  const calibri = Fit.metricsFor(new Map(), "Calibri", false, false)!
  const paragraph = (text: string, options: Partial<Fit.FitParagraph> = {}): Fit.FitParagraph => ({
    runs: [{ text, size: 18, metrics: calibri, characterSpacing: 0 }],
    endSize: 18,
    marginLeft: 0,
    indent: 0,
    bulletWidth: 0,
    lineSpacing: undefined,
    spaceBefore: undefined,
    spaceAfter: undefined,
    ...options
  })
  const wide = { width: 1000, height: 1000, wrap: true }
  // "aaaa" is 4 x 0.479 em wide in Calibri
  const line = 18 * Fit.lineHeight
  const word = 4 * 0.479 * 18

  it("measures a line of text", () => {
    assert.deepStrictEqual(Fit.measure([paragraph("aaaa")], wide), { height: line, width: word })
  })

  it("moves a word that does not fit onto the next line", () => {
    assert.strictEqual(Fit.measure([paragraph("aaaa aaaa")], { ...wide, width: 50 }).height, 2 * line)
  })

  it("keeps text on one line when it does not wrap", () => {
    assert.deepStrictEqual(Fit.measure([paragraph("aaaa aaaa")], { ...wide, width: 50, wrap: false }), {
      height: line,
      width: 2 * word + 0.226 * 18
    })
  })

  it("measures letters beyond Western European ones in Arial's own widths", () => {
    // The real Arial's widths, where Helvetica's tables would have guessed 0.6
    const arial = Fit.metricsFor(new Map(), "Arial", false, false)!
    assert.deepStrictEqual(Arr.map(["\u0100", "\u0141", "\u0159"], arial.width), [0.667, 0.556, 0.333])
  })

  it("measures shrunk text at the nearest whole point", () => {
    // 90% of 18 pt is 16.2 pt
    assert.strictEqual(Fit.measure([paragraph("a")], wide, 0.9).height, 16 * Fit.lineHeight)
  })

  it("starts a new line at a line break", () => {
    assert.strictEqual(Fit.measure([paragraph("a\nb")], wide).height, 2 * line)
  })

  it("starts text after the bullet's hang", () => {
    const hung = paragraph("aaaa", { marginLeft: 18, indent: -18, bulletWidth: 6 })
    assert.strictEqual(Fit.measure([hung], wide).width, 18 + word)
  })

  it("adds space between paragraphs but not before the first or after the last", () => {
    const spaced = paragraph("a", {
      spaceBefore: { _tag: "Points", value: 6 },
      spaceAfter: { _tag: "Points", value: 4 }
    })
    assert.strictEqual(Fit.measure([spaced, spaced], wide).height, line + 4 + 6 + line)
  })

  it("leaves text that fits as it is", () => {
    assert.isUndefined(Fit.shrinkToFit([paragraph("aaaa")], { ...wide, height: 22 }))
  })

  it("tightens line spacing before it shrinks text", () => {
    // Two lines need 43.6 pt, and 90% spacing brings them to 39.3
    assert.deepStrictEqual(Fit.shrinkToFit([paragraph("aaaa aaaa")], { width: 50, height: 40, wrap: true }), {
      fontScale: 1,
      lineSpacingReduction: 0.1
    })
  })

  it("shrinks text until it fits, which can bring words back onto one line", () => {
    // At 62.5% "aaaa aaaa" is 45.6 pt wide, so it fits on one line of 50
    assert.deepStrictEqual(Fit.shrinkToFit([paragraph("aaaa aaaa")], { width: 50, height: 22, wrap: true }), {
      fontScale: 0.625,
      lineSpacingReduction: 0.2
    })
  })

  it("stops at a quarter of the size when nothing fits", () => {
    const many = Arr.replicate(paragraph("aaaa aaaa"), 10)
    assert.deepStrictEqual(Fit.shrinkToFit(many, { width: 50, height: 22, wrap: true }), {
      fontScale: 0.25,
      lineSpacingReduction: 0.2
    })
  })
})

describe("Pptx autofit", () => {
  const bodyPr = (shape: Xml.Element) => descend(shape, "p:txBody", "a:bodyPr")!
  const extent = (shape: Xml.Element) => descendants(shape, "a:ext")[0]!.attributes
  // What PowerPoint makes a box of one, two and three lines of 18 pt text
  const heights: [string, string, string] = ["369332", "646331", "923330"]
  const inches = (points: number) => String(Math.round((points / 72) * 914_400))

  it("writes the scale that fits text in its box", () => {
    // Three lines in 0.4 in fit at 55% of their size with 80% spacing
    const shape = textBoxShape(["one", "two", "three"], { height: 0.5, autofit: "shrink" })
    assert.deepStrictEqual(elementsOf(bodyPr(shape)), [
      { name: "a:normAutofit", attributes: { fontScale: "55000", lnSpcReduction: "20000" }, children: [] }
    ])
  })

  it("keeps shrinking on in PowerPoint when the text already fits", () => {
    const shape = textBoxShape(["one"], { autofit: "shrink" })
    assert.deepStrictEqual(elementsOf(bodyPr(shape)), [{ name: "a:normAutofit", attributes: {}, children: [] }])
  })

  it("sizes a box's height to its text and padding", () => {
    const shape = textBoxShape(["a"], { autofit: "resize", padding: { top: 0.2, bottom: 0.3 } })
    assert.deepStrictEqual(elementsOf(bodyPr(shape)), [{ name: "a:spAutoFit", attributes: {}, children: [] }])
    assert.deepStrictEqual(extent(shape), { cx: "3657600", cy: String(369_332 - 91_440 + 36 * 12_700) })
  })

  it("sizes a box as PowerPoint does", () => {
    const text = ["a", "b", "c"]
    assert.deepStrictEqual(
      Arr.map(heights, (_, i) => extent(textBoxShape(Arr.take(text, i + 1), { autofit: "resize" })).cy),
      [...heights]
    )
  })

  it("sizes an empty box to the empty line it holds", () => {
    const shape = textBoxShape([], { autofit: "resize" })
    assert.deepStrictEqual(extent(shape), { cx: "3657600", cy: heights[0] })
  })

  it("rejects an autofit it does not know", () => {
    assert.throws(() => textBoxShape(["a"], { autofit: "none" }), /Unknown text autofit "none"/)
  })

  it("sizes a box's width too when its text does not wrap", () => {
    // "a long line" is 4.558 em wide in Helvetica's metrics
    const shape = textBoxShape(["a long line"], { autofit: "resize", wrap: false })
    assert.deepStrictEqual(extent(shape), { cx: inches(4.558 * 18 + 14.4), cy: heights[0] })
  })

  describe("fonts", () => {
    // Every character of this font is 0.6 em wide, and a line is 1.2 em
    const testFont = buildMinimalTtf(Arr.map(Array.from("ab "), (c) => c.codePointAt(0)!))
    const box = (deck: Pptx.Presentation, style: Pptx.TextStyle) =>
      descendants(
        lastSlide(deck.pipe(Pptx.append([
          Pptx.slide("Blank", {
            shapes: [
              Pptx.textBox({ x: 1, y: 1, width: 4, height: 1, autofit: "resize", wrap: false }, [
                Pptx.paragraph([Pptx.text("aaaa", style)])
              ])
            ]
          })
        ]))),
        "p:sp"
      )[0]!

    it("measures text in a registered font file", () => {
      const deck = Pptx.registerFont(Pptx.empty, "Test Sans", testFont)
      assert.deepStrictEqual(extent(box(deck, { font: "test sans", size: 18 })), {
        cx: inches(4 * 0.6 * 18 + 14.4),
        cy: heights[0]
      })
    })

    it("refuses to guess a font it cannot measure", () => {
      assert.throws(
        () => box(Pptx.empty, { font: "Segoe UI" }),
        /cannot measure text in "Segoe UI" \(regular\) without its font file; register it with registerFont\(presentation, "Segoe UI", bytes\)/
      )
    })

    it("needs the file of each style it measures", () => {
      const deck = Pptx.registerFont(Pptx.empty, "Test Sans", testFont)
      assert.throws(
        () => box(deck, { font: "Test Sans", bold: true }),
        /"Test Sans" \(bold\).*bytes, \{ bold: true \}\)/
      )
      const bold = Pptx.registerFont(deck, "Test Sans", testFont, { bold: true })
      assert.strictEqual(extent(box(bold, { font: "Test Sans", bold: true, size: 18 })).cx, inches(4 * 0.6 * 18 + 14.4))
    })

    it("keeps one file a face, the last registered", () => {
      const deck = Pptx.empty.pipe(Pptx.registerFont("Test Sans", testFont), Pptx.registerFont("TEST SANS", testFont))
      assert.deepStrictEqual(Arr.map(deck.fonts ?? [], (font) => font.typeface), ["TEST SANS"])
    })

    it("keeps registered fonts as the presentation changes", () => {
      const deck = Pptx.registerFont(Pptx.empty, "Test Sans", testFont).pipe(
        Pptx.append([Pptx.slide("Blank", {})]),
        Pptx.setMetadata({ title: "Fonts" })
      )
      assert.strictEqual(deck.fonts?.length, 1)
    })

    it("rejects a file that is not a font", () => {
      assert.throws(() => Pptx.registerFont(Pptx.empty, "Test Sans", new Uint8Array(64)), /expected TTF, OTF/)
    })

    it("leaves a placeholder in a font it cannot measure for PowerPoint to fit", () => {
      const body = bodyShape(Arr.replicate(Pptx.paragraph([Pptx.text("A line of the body", { font: "Segoe UI" })]), 12))
      assert.deepStrictEqual(elementsOf(bodyPr(body)), [])
    })
  })

  it("shrinks a placeholder's text when its layout shrinks text that overflows", () => {
    const body = bodyShape(Arr.replicate("A line of the body", 12))
    assert.deepStrictEqual(Arr.map(elementsOf(bodyPr(body)), (e) => e.name), ["a:normAutofit"])
    assert.isTrue(Number(child(bodyPr(body), "a:normAutofit")!.attributes.fontScale) < 100_000)
  })

  it("leaves a placeholder alone when its text fits", () => {
    assert.deepStrictEqual(elementsOf(bodyPr(bodyShape(["a"]))), [])
  })

  it("sizes a placeholder to its text when its layout resizes its shape", () => {
    const path = "ppt/slideLayouts/slideLayout2.xml"
    const swap = (element: Xml.Element): Xml.Element => ({
      ...element,
      name: element.name === "a:normAutofit" ? "a:spAutoFit" : element.name,
      children: Arr.map(element.children, (c) => typeof c === "string" ? c : swap(c))
    })
    const deck: Pptx.Presentation = {
      ...Pptx.empty,
      package: Opc.setXml(Pptx.empty.package, path, swap(Opc.getXml(Pptx.empty.package, path)!))
    }
    const slide = lastSlide(deck.pipe(Pptx.append([Pptx.slide("Title and Content", { body: ["a"] })])))
    const body = descendants(slide, "p:sp")[0]!
    assert.deepStrictEqual(extent(body), { cx: "10817352", cy: "430887" })
  })
})
