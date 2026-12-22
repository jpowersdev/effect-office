import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import { readFileSync } from "node:fs"
import { child, descend, descendants, elements as elementsOf } from "../src/internal/xml.ts"
import * as Opc from "../src/Opc.ts"
import * as Pptx from "../src/Pptx.ts"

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
      { marL: "342900", indent: "-342900", "a:buAutoNum": { type: "romanLcParenBoth" } }
    ])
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

  it("changes only the size when asked not to scale", () => {
    const resized = Pptx.setSlideSize(deck, "4:3", { scale: false })
    assert.deepStrictEqual(boxOfShape(descendants(lastSlide(resized), "p:sp")[0]!), [4, 1, 4, 2])
  })

  it("rejects a size PowerPoint cannot show", () => {
    assert.throws(() => Pptx.setSlideSize(deck, { width: 0.5, height: 7.5 }), /from 1 to 56 inches/)
  })
})
