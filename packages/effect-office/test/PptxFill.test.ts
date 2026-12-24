import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import { TestClock } from "effect/testing"
import { readFileSync } from "node:fs"
import * as Convert from "../src/Convert.ts"
import { child, descend, descendants, el, elements, mapChildren, withChildren } from "../src/internal/xml.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Opc from "../src/Opc.ts"
import * as Pptx from "../src/Pptx.ts"

const png = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC",
  "base64"
)
const otherPng = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
  "base64"
)

const slideAt = (deck: Pptx.Presentation, index = 0): Pptx.Node => Pptx.nodes(deck)[index]!
const xmlAt = (deck: Pptx.Presentation, index = 0): Xml.Element => Opc.getXml(deck.package, slideAt(deck, index).path)!

const shapeNamed = (deck: Pptx.Presentation, name: string, index = 0): Xml.Element =>
  Arr.filter(
    elements(descend(xmlAt(deck, index), "p:cSld", "p:spTree")!),
    (shape) => descendants(shape, "p:cNvPr")[0]?.attributes.name === name
  )[0]!

const slotsAt = (deck: Pptx.Presentation, index = 0): ReadonlyArray<Pptx.SlidePlaceholder> =>
  Pptx.placeholders(deck, slideAt(deck, index))
const slidesOf = (deck: Pptx.Presentation) => Pptx.nodes(deck)
const reopen = (deck: Pptx.Presentation) => deck.pipe(Pptx.encode, Effect.flatMap(Pptx.decode))

/** A deck with one slide on a layout, whose shapes are edited by hand as someone would in PowerPoint. */
const template = (
  layout: string,
  options: Parameters<typeof Pptx.slide>[1],
  edit: (shape: Xml.Element) => Xml.Element
) => {
  const deck = Pptx.append(Pptx.empty, [Pptx.slide(layout, options)])
  const path = slideAt(deck).path
  const xml = mapChildren(
    xmlAt(deck),
    (part) => part.name === "p:cSld" ? mapChildren(part, (tree) => mapChildren(tree, edit)) : part
  )
  return { ...deck, package: Opc.setXml(deck.package, path, xml) }
}

const withBody = (paragraphs: ReadonlyArray<Xml.Element>, bodyPr = el("a:bodyPr")) => (shape: Xml.Element) =>
  descend(shape, "p:nvSpPr", "p:nvPr", "p:ph")?.attributes.type === "obj" ||
    descend(shape, "p:nvSpPr", "p:nvPr", "p:ph")?.attributes.idx === "1"
    ? mapChildren(
      shape,
      (part) => part.name === "p:txBody" ? withChildren(part, [bodyPr, el("a:lstStyle"), ...paragraphs]) : part
    )
    : shape

const run = (text: string, attributes: Record<string, string>, children: ReadonlyArray<Xml.Element> = []) =>
  el("a:r", {}, [el("a:rPr", attributes, children), el("a:t", {}, [text])])
const color = (val: string) => el("a:solidFill", {}, [el("a:srgbClr", { val })])

const partPaths = (deck: Pptx.Presentation, pattern: RegExp) =>
  Arr.filter(Arr.fromIterable(deck.package.parts.keys()), (path) => pattern.test(path))

const chart = { type: "bar", categories: ["A", "B"], series: [{ name: "Total", values: [1, 2] }] } as const

describe("Pptx.fillPlaceholders", () => {
  it("lists what a slide's placeholders hold, with those only its layout has as empty", () => {
    const deck = Pptx.append(Pptx.empty, [
      Pptx.slide("Comparison", {
        title: "Plans",
        placeholders: {
          "Left Content": Pptx.placeholderTable([["A"]]),
          "Right Heading": "Now",
          "Right Content": Pptx.placeholderChart(chart)
        }
      })
    ])
    assert.deepStrictEqual(
      deck.pipe(slotsAt, Arr.map(({ content, name, text }) => [name, content, text])),
      [
        ["Title", "text", "Plans"],
        ["Left Heading", "empty", ""],
        ["Left Content", "table", "A"],
        ["Right Heading", "text", "Now"],
        ["Right Content", "chart", ""],
        ["Date", "empty", ""],
        ["Footer", "empty", ""],
        ["Slide Number", "empty", ""]
      ]
    )
  })

  it("keeps the look that all of the replaced text shares, at each list level", () => {
    const deck = template(
      "Title and Content",
      { title: "Sample", body: ["x"] },
      withBody([
        el("a:p", {}, [
          el("a:pPr", { algn: "ctr" }, [el("a:buNone")]),
          run("Note: ", { lang: "fr-FR", sz: "2400", b: "1", dirty: "0" }, [color("C00000")]),
          run("text", { lang: "fr-FR", sz: "2400" }, [color("C00000")])
        ]),
        el("a:p", {}, [el("a:pPr", { lvl: "1" }), run("sub", { lang: "fr-FR", i: "1" })])
      ])
    )
    const filled = Pptx.fillPlaceholders(deck, slideAt(deck), {
      body: [
        "First",
        Pptx.paragraph("Sub", { level: 1 }),
        Pptx.paragraph([Pptx.text("Own", { size: 12, color: "0000FF" })], { align: "right", bullet: true }),
        Pptx.paragraph("Deeper", { level: 2 })
      ]
    })
    const paragraphs = descendants(shapeNamed(filled, "Content"), "a:p")
    assert.deepStrictEqual(
      paragraphs[0],
      el("a:p", {}, [
        el("a:pPr", { algn: "ctr" }, [el("a:buNone")]),
        run("First", { lang: "fr-FR", sz: "2400" }, [color("C00000")])
      ])
    )
    assert.deepStrictEqual(
      paragraphs[1],
      el("a:p", {}, [
        el("a:pPr", { lvl: "1" }),
        run("Sub", { lang: "fr-FR", i: "1" })
      ])
    )
    assert.deepStrictEqual(
      descend(paragraphs[2], "a:r"),
      run("Own", { lang: "fr-FR", sz: "1200" }, [color("0000FF")])
    )
    const own = child(paragraphs[2], "a:pPr")!
    assert.strictEqual(own.attributes.algn, "r")
    assert.isUndefined(child(own, "a:buNone"))
    assert.isDefined(child(own, "a:buChar"))
    assert.deepStrictEqual(descend(paragraphs[3], "a:r"), run("Deeper", { lang: "en-US" }))
  })

  it("turns off formatting that is false in the new text", () => {
    const deck = template("Title and Content", { body: ["x"] }, withBody([el("a:p", {}, [run("x", { b: "1" })])]))
    const filled = Pptx.fillPlaceholders(deck, slideAt(deck), { body: [Pptx.text("plain", { bold: false })] })
    assert.strictEqual(descendants(shapeNamed(filled, "Content"), "a:rPr")[0]?.attributes.b, "0")
  })

  it("fits the new text rather than keep the scale of the old", () => {
    const shrunk = el("a:bodyPr", { anchor: "b" }, [
      el("a:normAutofit", { fontScale: "40000", lnSpcReduction: "20000" })
    ])
    const deck = template("Title and Content", { body: ["x"] }, withBody([el("a:p")], shrunk))
    const bodyPr = (body: ReadonlyArray<string>) =>
      child(
        child(shapeNamed(Pptx.fillPlaceholders(deck, slideAt(deck), { body }), "Content"), "p:txBody"),
        "a:bodyPr"
      )!
    assert.deepStrictEqual(bodyPr(["Short"]), el("a:bodyPr", { anchor: "b" }, [el("a:normAutofit")]))
    const long = Arr.makeBy(14, () => "A line")
    const fresh = Pptx.append(Pptx.empty, [Pptx.slide("Title and Content", { body: long })])
    const autofit = descendants(shapeNamed(fresh, "Content"), "a:normAutofit")[0]!
    assert.isDefined(autofit.attributes.fontScale)
    assert.deepStrictEqual(child(bodyPr(long), "a:normAutofit"), autofit)
  })

  it("puts content where the slide has its placeholder", () => {
    const xfrm = (rot: Record<string, string>) =>
      el("a:xfrm", rot, [el("a:off", { x: "914400", y: "1828800" }), el("a:ext", { cx: "3657600", cy: "1828800" })])
    const moved = template(
      "Title and Content",
      { body: ["x"] },
      (shape) =>
        descendants(shape, "p:cNvPr")[0]?.attributes.name === "Content"
          ? mapChildren(shape, (part) => part.name === "p:spPr" ? el("p:spPr", {}, [xfrm({ rot: "600000" })]) : part)
          : shape
    )
    const node = slideAt(moved)
    assert.deepInclude(Pptx.placeholders(moved, node)[1]!.box, { x: 1, y: 2, width: 4, height: 2 })
    const fill = (content: Pptx.PlaceholderContent) =>
      shapeNamed(Pptx.fillPlaceholders(moved, node, { placeholders: { Content: content } }), "Content")
    assert.deepStrictEqual(descend(fill("Text"), "p:spPr", "a:xfrm"), xfrm({ rot: "600000" }))
    assert.deepStrictEqual(
      child(fill(Pptx.placeholderChart(chart)), "p:xfrm")?.children,
      xfrm({}).children
    )
    const stretched = fill(Pptx.placeholderImage(png, { fit: "stretch" }))
    assert.deepStrictEqual(descend(stretched, "p:spPr", "a:xfrm")?.children, xfrm({}).children)
  })

  it("swaps a picture inside its frame, and drops the old one from the file", () => {
    const deck = template(
      "Picture with Caption",
      { placeholders: { Picture: Pptx.placeholderImage(png, { alt: "Old" }) } },
      (shape) =>
        shape.name === "p:pic"
          ? mapChildren(shape, (part) =>
            part.name === "p:spPr"
              ? withChildren(part, [
                child(part, "a:xfrm")!,
                el("a:prstGeom", { prst: "ellipse" }, [el("a:avLst")]),
                el("a:ln", { w: "25400" }, [color("C00000")])
              ])
              : part)
          : shape
    )
    const before = shapeNamed(deck, "Picture")
    const filled = Pptx.fillPlaceholders(deck, slideAt(deck), {
      placeholders: { pic: Pptx.placeholderImage(otherPng) }
    })
    const after = shapeNamed(filled, "Picture")
    // The first picture was centered at its own shape; the next one gets the whole placeholder again
    assert.deepStrictEqual(child(after, "p:spPr"), child(before, "p:spPr"))
    assert.isUndefined(descend(after, "p:nvPicPr", "p:cNvPr")?.attributes.descr)
    const media = partPaths(filled, /^ppt\/media\//)
    assert.strictEqual(media.length, 1)
    assert.deepStrictEqual(Buffer.from(filled.package.parts.get(media[0]!)!.bytes!), otherPng)
  })

  it.effect("replaces a chart with text and leaves nothing of the chart behind", () =>
    Effect.gen(function*() {
      const deck = Pptx.append(Pptx.empty, [
        Pptx.slide("Two Content", {
          placeholders: { "1": Pptx.placeholderChart(chart), "2": Pptx.placeholderChart(chart) }
        })
      ])
      const id = descendants(shapeNamed(deck, "Left Content"), "p:cNvPr")[0]!.attributes.id
      const filled = Pptx.fillPlaceholders(deck, slideAt(deck), { placeholders: { "1": ["One", "Two"] } })
      const reopened = yield* reopen(filled)
      const slots = slotsAt(reopened)
      assert.deepInclude(slots[1], { content: "text", text: "One\nTwo" })
      assert.deepInclude(slots[2], { content: "chart" })
      assert.strictEqual(descendants(shapeNamed(reopened, "Left Content"), "p:cNvPr")[0]!.attributes.id, id)
      assert.strictEqual(partPaths(reopened, /charts\/chart\d+\.xml$/).length, 1)
      assert.strictEqual(partPaths(reopened, /\.xlsx$/).length, 1)
      assert.strictEqual(Pptx.charts(reopened, slideAt(reopened)).length, 1)
    }))

  it("keeps a picture that another shape still shows", () => {
    const deck = Pptx.append(Pptx.empty, [
      Pptx.slide("Two Content", {
        placeholders: { "1": Pptx.placeholderImage(png), "2": Pptx.placeholderImage(png) }
      })
    ])
    const filled = Pptx.fillPlaceholders(deck, slideAt(deck), { placeholders: { "1": "Text" } })
    assert.strictEqual(partPaths(filled, /^ppt\/media\//).length, 1)
  })

  it("replaces both versions of a shape with an equation", () => {
    const deck = template(
      "Title and Content",
      { title: "T", body: ["x"] },
      (shape) =>
        descendants(shape, "p:cNvPr")[0]?.attributes.name === "Content"
          ? el("mc:AlternateContent", { "xmlns:mc": "http://schemas.openxmlformats.org/markup-compatibility/2006" }, [
            el("mc:Choice", { "xmlns:a14": "urn:a14", Requires: "a14" }, [shape]),
            el("mc:Fallback", {}, [shape])
          ])
          : shape
    )
    const filled = Pptx.fillPlaceholders(deck, slideAt(deck), { body: ["Plain"] })
    assert.strictEqual(slideAt(filled).text, "T\nPlain")
    assert.isEmpty(descendants(xmlAt(filled), "mc:AlternateContent"))
  })

  it("adds a placeholder the slide does not show, unless the key names one it does", () => {
    const rename = (name: string) => (shape: Xml.Element): Xml.Element =>
      shape.name === "p:cNvPr"
        ? { ...shape, attributes: { ...shape.attributes, name } }
        : mapChildren(shape, rename(name))
    // The slide's title has the name its layout gives the footer
    const deck = template(
      "Title Only",
      { title: "T" },
      (shape) => shape.name === "p:sp" ? rename("Footer")(shape) : shape
    )
    const filled = Pptx.fillPlaceholders(deck, slideAt(deck), {
      placeholders: { Footer: "Named", "11": "Small print" }
    })
    assert.deepStrictEqual(
      filled.pipe(slotsAt, Arr.map(({ content, text, type }) => [type, content, text])),
      [["title", "text", "Named"], ["dt", "empty", ""], ["ftr", "text", "Small print"], ["sldNum", "empty", ""]]
    )
    const ids = Arr.map(descendants(xmlAt(filled), "p:cNvPr"), (node) => node.attributes.id)
    assert.strictEqual(new Set(ids).size, ids.length)
  })

  it("removes the animations of paragraphs that are gone, and keeps the others", () => {
    const deck = Pptx.append(Pptx.empty, [
      Pptx.slide("Two Content", {
        title: "T",
        placeholders: { "1": ["a", "b", "c"], "2": Pptx.placeholderImage(png) },
        animations: [{ target: "1", byParagraph: true }, { target: "2", effect: "fade" }]
      })
    ])
    const after = (placeholders: Record<string, Pptx.PlaceholderContent>, from = deck) => {
      const filled = Pptx.fillPlaceholders(from, slideAt(from), { placeholders })
      return {
        steps: filled.pipe(Pptx.animations(slideAt(filled)), Arr.map((step) => [step.shapeName, step.paragraphRange])),
        builds: descendants(xmlAt(filled), "p:bldP").length
      }
    }
    assert.deepStrictEqual(after({ "1": ["only", "two"] }), {
      steps: [
        ["Left Content", { start: 0, end: 0 }],
        ["Left Content", { start: 1, end: 1 }],
        ["Right Content", undefined]
      ],
      builds: 1
    })
    assert.deepStrictEqual(after({ "1": Pptx.placeholderTable([["x"]]) }), {
      steps: [["Right Content", undefined]],
      builds: 0
    })
    const reveal = Pptx.append(Pptx.empty, [
      Pptx.slide("Title and Content", { body: ["a", "b"], reveal: "by-paragraph" })
    ])
    const filled = Pptx.fillPlaceholders(reveal, slideAt(reveal), {
      placeholders: { "1": Pptx.placeholderImage(png) }
    })
    assert.isEmpty(descendants(xmlAt(filled), "p:timing"))
  })

  it("rejects a slide or placeholder that is not there, and content it cannot hold", () => {
    const deck = Pptx.append(Pptx.empty, [Pptx.slide("Picture with Caption", { title: "T" })])
    const node = slideAt(deck)
    assert.throws(
      () => Pptx.fillPlaceholders(Pptx.empty, node, { title: "x" }),
      "The presentation has no slide \"ppt/slides/slide1.xml\""
    )
    assert.throws(
      () => Pptx.fillPlaceholders(deck, node, { placeholders: { Nope: "x" } }),
      "Slide on layout \"Picture with Caption\" has no placeholder \"Nope\""
    )
    assert.throws(() => Pptx.fillPlaceholders(deck, node, { placeholders: { Picture: "x" } }), "cannot hold text")
  })

  it.effect.each(["libreoffice", "python-pptx", "pandoc"])(
    "fills the slides of a deck from %s",
    (producer) =>
      Effect.gen(function*() {
        const bytes = readFileSync(new URL(`./fixtures/produced/pptx/${producer}.pptx`, import.meta.url))
        const deck = yield* Pptx.decode(bytes)
        const filled = deck.pipe(
          slidesOf,
          Arr.reduce(deck, (deck, slide) =>
            Pptx.fillPlaceholders(deck, slide, {
              title: "New title",
              body: ["New body"],
              placeholders: { sldNum: Pptx.slideNumber() }
            }))
        )
        const reopened = yield* reopen(filled)
        reopened.pipe(
          slidesOf,
          Arr.forEach((slide, index) => {
            assert.strictEqual(slide.title, "New title")
            const slots = Pptx.placeholders(reopened, slide)
            assert.include(Arr.map(slots, (slot) => slot.text), "New body")
            assert.strictEqual(slots.find((slot) => slot.type === "sldNum")?.text, String(index + 1))
          })
        )
      })
  )
})

describe("Pptx fields", () => {
  const numbers = (deck: Pptx.Presentation) =>
    deck.pipe(slidesOf, Arr.map((slide) => Pptx.placeholders(deck, slide).find((slot) => slot.type === "sldNum")!.text))

  it("numbers slides by where they are, from the deck's first number", () => {
    const slide = (title: string) => Pptx.slide("Title Only", { title, placeholders: { sldNum: Pptx.slideNumber() } })
    const deck = Pptx.append(Pptx.empty, [slide("a"), slide("b"), slide("c")])
    assert.deepStrictEqual(numbers(deck), ["1", "2", "3"])
    const [a, b, c] = Pptx.nodes(deck)
    const moved = Pptx.flatMap(deck, (node) => node.title === "a" ? [c!, a!] : node.title === "b" ? [b!, a!] : [])
    assert.deepStrictEqual(moved.pipe(slidesOf, Arr.map((node) => node.title)), ["c", "a", "b", "a"])
    assert.deepStrictEqual(numbers(moved), ["1", "2", "3", "4"])

    const root = Opc.getXml(Pptx.empty.package, Pptx.empty.main)!
    const fromTen = {
      ...Pptx.empty,
      package: Opc.setXml(Pptx.empty.package, Pptx.empty.main, {
        ...root,
        attributes: { ...root.attributes, firstSlideNum: "10" }
      })
    }
    const tenth = fromTen.pipe(Pptx.append([slide("a"), slide("b")]))
    assert.deepStrictEqual(numbers(tenth), ["10", "11"])
  })

  it.effect("writes dates as they are when the file is written, and leaves those it finds", () =>
    Effect.gen(function*() {
      yield* TestClock.setTime(Date.UTC(2026, 8, 30, 2, 5, 9))
      const deck = Pptx.append(Pptx.empty, [
        Pptx.slide("Title Only", {
          title: [Pptx.text("As of "), Pptx.date({ format: "dddd, mmmm d, yyyy", bold: true })],
          placeholders: { dt: Pptx.date({ format: "h:mm:ss AM/PM" }) }
        })
      ])
      const encoded = deck.pipe(
        Pptx.encode,
        Effect.provideService(DateTime.CurrentTimeZone, DateTime.zoneMakeNamedUnsafe("America/Los_Angeles"))
      )
      const reopened = yield* Effect.flatMap(encoded, Pptx.decode)
      assert.strictEqual(slideAt(reopened).text, "As of Tuesday, September 29, 2026\n7:05:09 PM")
      const field = descendants(xmlAt(reopened), "a:fld")[0]!
      assert.strictEqual(field.attributes.type, "datetime2")
      assert.strictEqual(child(field, "a:rPr")?.attributes.b, "1")
      yield* TestClock.adjust("2 days")
      const again = yield* reopen(reopened)
      assert.strictEqual(slideAt(again).text, slideAt(reopened).text)
      // Dates in text are content; the one in the date placeholder only decorates the slide
      const markdown = reopened.pipe(Convert.pptxToMarkdown, Markdown.encodeString)
      assert.include(markdown, "Tuesday, September 29, 2026")
      assert.notInclude(markdown, "7:05:09")
    }))

  it("leaves room for a slide number when it fits text", () => {
    const box = (text: Pptx.Text) =>
      descend(
        shapeNamed(
          Pptx.append(Pptx.empty, [
            Pptx.slide("Blank", {
              shapes: [
                Pptx.textBox({ x: 1, y: 1, width: 1, height: 1, wrap: false, autofit: "resize" }, [text])
              ]
            })
          ]),
          "Text box 1"
        ),
        "p:spPr",
        "a:xfrm",
        "a:ext"
      )?.attributes.cx
    assert.strictEqual(box(Pptx.slideNumber()), box(Pptx.text("888")))
  })

  it("rejects a date format PowerPoint does not have", () => {
    assert.throws(
      () => Pptx.append(Pptx.empty, [Pptx.slide("Title Only", { title: Pptx.date({ format: "yyyy" as never }) })]),
      "Unknown date format \"yyyy\""
    )
  })
})

it.effect("measures the text of an opened deck in its theme's fonts", () =>
  Effect.gen(function*() {
    const themePath = "ppt/theme/theme1.xml"
    const setFont = (node: Xml.Element): Xml.Element =>
      node.name === "a:latin" ? { ...node, attributes: { typeface: "Rare Sans" } } : mapChildren(node, setFont)
    const rare = {
      ...Pptx.empty,
      package: Opc.setXml(Pptx.empty.package, themePath, setFont(Opc.getXml(Pptx.empty.package, themePath)!))
    }
    const reopened = yield* reopen(rare)
    assert.throws(
      () =>
        Pptx.append(reopened, [
          Pptx.slide("Blank", {
            shapes: [Pptx.textBox({ x: 1, y: 1, width: 2, height: 1, autofit: "shrink" }, ["Text"])]
          })
        ]),
      "Rare Sans"
    )
  }))
