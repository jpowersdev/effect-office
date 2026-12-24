import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import * as Convert from "../src/Convert.ts"
import { child, descend, descendants, el, ownText } from "../src/internal/xml.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Opc from "../src/Opc.ts"
import * as Pptx from "../src/Pptx.ts"
import { changedParts, fixture } from "./utils.ts"

const titles = (presentation: Pptx.Presentation) => presentation.pipe(Pptx.nodes, Arr.map((node) => node.title))

it.layer(NodeServices.layer)("Pptx", (it) => {
  it.effect("rewrites nothing when nothing is edited", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.pptx")
      const deck = yield* Pptx.decode(bytes)
      const saved = yield* Pptx.encode(deck)
      const changed = yield* changedParts(bytes, saved)
      assert.deepStrictEqual(changed, [])
    }))

  it.effect("removes the notes of a slide along with it", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.pptx")
      const deck = yield* Pptx.decode(bytes)
      const edited = deck.pipe(Pptx.flatMap((node) => node.title === "One" ? [] : [node]))
      const removed = Arr.filter(deck.package.parts.keys(), (path) => !edited.package.parts.has(path)).sort()
      assert.deepStrictEqual(removed, [
        "ppt/notesSlides/_rels/notesSlide1.xml.rels",
        "ppt/notesSlides/notesSlide1.xml",
        "ppt/slides/_rels/slide1.xml.rels",
        "ppt/slides/slide1.xml"
      ])
    }))

  it.effect("copies a slide that is returned twice", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.pptx")
      const deck = yield* Pptx.decode(bytes)
      const edited = deck.pipe(Pptx.flatMap((node) => [node, node]))
      const paths = edited.pipe(Pptx.nodes, Arr.map((node) => node.path))
      assert.deepStrictEqual(titles(edited), ["One", "One", "Two {{name}}", "Two {{name}}"])
      assert.strictEqual(new Set(paths).size, 4)
      assert.deepStrictEqual(Opc.related(edited.package, paths[1]!, "slideLayout").length, 1)
    }))

  it.effect("fills the layouts of a deck from elsewhere", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.pptx")
      const deck = yield* Pptx.decode(bytes)
      const edited = deck.pipe(Pptx.append([Pptx.slide("Title and Content", { title: "New", body: ["a", "b"] })]))
      assert.strictEqual(Pptx.nodes(edited)[2]?.text, "New\na\nb")
    }))

  it("says which layouts exist when one is missing", () => {
    assert.throws(() => Pptx.append(Pptx.empty, [Pptx.slide("Nope", {})]), /only: Title Slide/)
  })

  it("writes slide backgrounds and styled rounded text boxes", () => {
    const deck = Pptx.empty.pipe(
      Pptx.append([
        Pptx.slide("Blank", {
          background: "09090B",
          shapes: [
            Pptx.textBox({
              x: 1,
              y: 1,
              width: 4,
              height: 1,
              fill: "18181B",
              border: { color: "27272A", width: 1 },
              rounded: true,
              align: "center",
              valign: "middle",
              padding: 0.1
            }, [Pptx.text("Hello", { color: "FAFAFA" })])
          ]
        })
      ])
    )
    const slidePath = Pptx.nodes(deck)[0]!.path
    const xml = Opc.getXml(deck.package, slidePath)!
    assert.strictEqual(descendants(xml, "p:bg").length, 1)
    assert.strictEqual(descendants(xml, "a:prstGeom")[0]?.attributes.prst, "roundRect")
    assert.strictEqual(descendants(xml, "a:pPr")[0]?.attributes.algn, "ctr")
  })

  it("embeds and deduplicates images across slides, and cleans them up when slides are removed", () => {
    const png = new Uint8Array([
      0x89,
      0x50,
      0x4e,
      0x47,
      0x0d,
      0x0a,
      0x1a,
      0x0a,
      0x00,
      0x00,
      0x00,
      0x0d,
      0x49,
      0x48,
      0x44,
      0x52,
      0x00,
      0x00,
      0x00,
      0x04,
      0x00,
      0x00,
      0x00,
      0x02
    ])
    const deck = Pptx.empty.pipe(
      Pptx.append([
        Pptx.slide("Title Only", { title: "One", shapes: [Pptx.image(png, { x: 1, y: 1, width: 2, alt: "Mark" })] }),
        Pptx.slide("Title Only", { title: "Two", shapes: [Pptx.image(png, { x: 2, y: 2, width: 1 })] })
      ])
    )
    const media = Arr.filter(Arr.fromIterable(deck.package.parts.keys()), (path) => path.startsWith("ppt/media/"))
    assert.deepStrictEqual(media, ["ppt/media/image1.png"])
    const slide1 = Opc.getXml(deck.package, Pptx.nodes(deck)[0]!.path)!
    const ext = descendants(slide1, "a:ext")[0]!
    assert.strictEqual(ext.attributes.cx, "1828800")
    assert.strictEqual(ext.attributes.cy, "914400")
    const stripped = deck.pipe(Pptx.flatMap(() => []))
    const remaining = Arr.filter(
      Arr.fromIterable(stripped.package.parts.keys()),
      (path) => path.startsWith("ppt/media/")
    )
    assert.deepStrictEqual(remaining, [])
  })

  it.effect("renders tables on slides and round-trips through encode/decode", () =>
    Effect.gen(function*() {
      const deck = Pptx.empty.pipe(
        Pptx.append([
          Pptx.slide("Title Only", {
            title: "Benchmarks",
            shapes: [
              Pptx.table(
                { x: 0.7, y: 1.6, width: 11.9, height: 2.2, header: true, stripeFill: "F8FAFC" },
                [
                  ["Module", "Status"],
                  ["Docx", "Ready"],
                  ["Pptx", "Ready"]
                ]
              )
            ]
          })
        ])
      )
      const bytes = yield* Pptx.encode(deck)
      const reopened = yield* Pptx.decode(bytes)
      const node = Pptx.nodes(reopened)[0]!
      assert.include(node.text, "Module")
      assert.include(node.text, "Ready")
      const edited = reopened.pipe(Pptx.replaceText("Ready", "Shipped"))
      assert.include(Pptx.nodes(edited)[0]!.text, "Shipped")
    }))

  it.effect("reads, writes, updates, and replaces text inside speaker notes", () =>
    Effect.gen(function*() {
      const deck = Pptx.empty.pipe(
        Pptx.append([
          Pptx.slide("Title Only", {
            title: "Agenda {{quarter}}",
            notes: "Remind team about {{quarter}} targets.\nKeep under 5 minutes."
          })
        ])
      )
      const bytes = yield* Pptx.encode(deck)
      const reopened = yield* Pptx.decode(bytes)
      const node = Pptx.nodes(reopened)[0]!
      assert.strictEqual(Pptx.notes(reopened, node), "Remind team about {{quarter}} targets.\nKeep under 5 minutes.")

      const replaced = Pptx.replaceText(reopened, "{{quarter}}", "Q4")
      assert.strictEqual(Pptx.nodes(replaced)[0]!.title, "Agenda Q4")
      assert.strictEqual(
        Pptx.notes(replaced, Pptx.nodes(replaced)[0]!),
        "Remind team about Q4 targets.\nKeep under 5 minutes."
      )

      const updated = Pptx.setNotes(replaced, Pptx.nodes(replaced)[0]!, "Updated speaker notes")
      const updatedBytes = yield* Pptx.encode(updated)
      const reopened2 = yield* Pptx.decode(updatedBytes)
      assert.strictEqual(Pptx.notes(reopened2, Pptx.nodes(reopened2)[0]!), "Updated speaker notes")
    }))

  it.effect("supports preset shape geometry, rotation, opacity, click hyperlinks, and transitions", () =>
    Effect.gen(function*() {
      const deck = Pptx.empty.pipe(
        Pptx.append([
          Pptx.slide("Blank", {
            transition: { kind: "fade", speed: "fast" },
            shapes: [
              Pptx.textBox(
                {
                  x: 1,
                  y: 1,
                  width: 3,
                  height: 1.5,
                  geometry: "rightArrow",
                  fill: "2563EB",
                  opacity: 0.75,
                  rotation: 15,
                  link: "https://effect.website"
                },
                [[Pptx.text("Next ", { bold: true }), Pptx.text("old", { strike: true })]]
              )
            ]
          })
        ])
      )
      const bytes = yield* Pptx.encode(deck)
      const reopened = yield* Pptx.decode(bytes)
      const slidePath = Pptx.nodes(reopened)[0]!.path
      const xml = Opc.getXml(reopened.package, slidePath)!
      assert.strictEqual(descendants(xml, "a:prstGeom")[0]?.attributes.prst, "rightArrow")
      assert.strictEqual(descendants(xml, "a:xfrm")[0]?.attributes.rot, "900000")
      assert.strictEqual(descendants(xml, "a:alpha")[0]?.attributes.val, "75000")
      assert.strictEqual(descendants(xml, "a:hlinkClick").length, 1)
      const tr = descendants(xml, "p:transition")[0]!
      assert.strictEqual(tr.attributes.spd, "fast")
      assert.strictEqual(descendants(tr, "p:fade").length, 1)
      assert.isTrue(descendants(xml, "a:rPr").some((r) => r.attributes.strike === "sngStrike"))
    }))

  it.effect("writes spanning table cells (colSpan and rowSpan), layoutInfo, and core metadata", () =>
    Effect.gen(function*() {
      const deck = Pptx.empty.pipe(
        Pptx.setMetadata({ title: "Q4 Review", author: "Team", keywords: "finance, q4" }),
        Pptx.append([
          Pptx.slide("Title Only", {
            title: "Summary",
            shapes: [
              Pptx.table(
                { x: 0.5, y: 1.5, width: 12, height: 3, header: true },
                [
                  [Pptx.cell("Region", { rowSpan: 2 }), Pptx.cell("H2", { colSpan: 2, align: "center" })],
                  ["Q3", "Q4"],
                  ["North", Pptx.cell("120", { fill: "DBEAFE", bold: true }), "140"]
                ]
              )
            ]
          })
        ])
      )
      const bytes = yield* Pptx.encode(deck)
      const reopened = yield* Pptx.decode(bytes)
      const meta = Pptx.metadata(reopened)
      assert.strictEqual(meta.title, "Q4 Review")
      assert.strictEqual(meta.author, "Team")
      assert.strictEqual(meta.keywords, "finance, q4")

      const info = Pptx.layoutInfo(reopened)
      const titleContent = info.find((l) => l.name === "Title and Content")
      assert.isDefined(titleContent)
      assert.include(titleContent!.placeholders, "title")

      const slideXml = Opc.getXml(reopened.package, Pptx.nodes(reopened)[0]!.path)!
      const tcs = descendants(slideXml, "a:tc")
      assert.isTrue(tcs.some((c) => c.attributes.rowSpan === "2"))
      assert.isTrue(tcs.some((c) => c.attributes.gridSpan === "2"))
      assert.isTrue(tcs.some((c) => c.attributes.hMerge === "1"))
      assert.isTrue(tcs.some((c) => c.attributes.vMerge === "1"))

      // Footer/obj-only notes slide returns undefined from Pptx.notes, preserves non-body shapes,
      // and inserts the appended body placeholder before trailing p:extLst
      const footerSlide = Pptx.nodes(reopened)[0]!
      const footerNotesXml = el("p:notes", {
        "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "xmlns:p": "http://schemas.openxmlformats.org/presentationml/2006/main"
      }, [
        el("p:cSld", {}, [
          el("p:spTree", {}, [
            el("p:nvGrpSpPr", {}, [
              el("p:cNvPr", { id: "1", name: "" }),
              el("p:cNvGrpSpPr"),
              el("p:nvPr")
            ]),
            el("p:grpSpPr", {}, [el("a:xfrm")]),
            el("p:sp", {}, [
              el("p:nvSpPr", {}, [
                el("p:cNvPr", { id: "3", name: "Footer Placeholder 1" }),
                el("p:cNvSpPr"),
                el("p:nvPr", {}, [el("p:ph", { type: "ftr", idx: "10" })])
              ]),
              el("p:spPr"),
              el("p:txBody", {}, [
                el("a:bodyPr"),
                el("a:lstStyle"),
                el("a:p", {}, [el("a:r", {}, [el("a:t", {}, ["Confidential Footer"])])])
              ])
            ]),
            el("p:sp", {}, [
              el("p:nvSpPr", {}, [
                el("p:cNvPr", { id: "4", name: "Custom Object" }),
                el("p:cNvSpPr"),
                el("p:nvPr", {}, [el("p:ph", { type: "obj", idx: "2" })])
              ]),
              el("p:spPr"),
              el("p:txBody", {}, [
                el("a:bodyPr"),
                el("a:lstStyle"),
                el("a:p", {}, [el("a:r", {}, [el("a:t", {}, ["Custom"])])])
              ])
            ]),
            el("p:extLst", {}, [el("p:ext", { uri: "{00000000-0000-0000-0000-000000000000}" })])
          ])
        ])
      ])
      const pkgWithFooterNotes = Opc.relate(
        Opc.addPart(reopened.package, footerSlide.path, {
          path: "ppt/notesSlides/notesSlide1.xml",
          type: "notesSlide",
          contentType: "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
          xml: footerNotesXml
        }),
        "ppt/notesSlides/notesSlide1.xml",
        "slide",
        footerSlide.path
      )
      const deckWithFooterOnly: Pptx.Presentation = { ...reopened, package: pkgWithFooterNotes }
      assert.isUndefined(Pptx.notes(deckWithFooterOnly, footerSlide))
      const withSpeakerNotes = Pptx.setNotes(deckWithFooterOnly, footerSlide, "Talk track")
      assert.strictEqual(Pptx.notes(withSpeakerNotes, footerSlide), "Talk track")
      const updatedNotesXml = Opc.getXml(withSpeakerNotes.package, "ppt/notesSlides/notesSlide1.xml")!
      const allNotesTexts = descendants(updatedNotesXml, "a:t").map(ownText)
      assert.include(allNotesTexts, "Confidential Footer")
      assert.include(allNotesTexts, "Custom")
      assert.include(allNotesTexts, "Talk track")
      const spTree = descendants(updatedNotesXml, "p:spTree")[0]!
      const spTreeElChildren = spTree.children.filter((c) => typeof c !== "string")
      assert.strictEqual(spTreeElChildren[spTreeElChildren.length - 1]?.name, "p:extLst")

      // Vertical merge widening, overlapping merge clamping, and fractional span truncation in Pptx.table
      const wideTblDeck = Pptx.empty.pipe(
        Pptx.append([
          Pptx.slide("Title Only", {
            title: "Merged",
            shapes: [
              Pptx.table(
                { x: 0.5, y: 1.5, width: 9, height: 2 },
                [[Pptx.cell("A", { rowSpan: 2 })], ["B", "C"]]
              ),
              Pptx.table(
                { x: 0.5, y: 4, width: 9, height: 2 },
                [["A", Pptx.cell("B", { rowSpan: 2 })], [Pptx.cell("C", { colSpan: 2 }), "D"]]
              ),
              Pptx.table(
                { x: 0.5, y: 6.2, width: 9, height: 1 },
                [[Pptx.cell("Frac", { colSpan: 1.5 }), "AfterFrac"]]
              )
            ]
          })
        ])
      )
      const wideSlideXml = Opc.getXml(wideTblDeck.package, Pptx.nodes(wideTblDeck)[0]!.path)!
      const wideCellTexts = descendants(wideSlideXml, "a:t").map(ownText)
      assert.include(wideCellTexts, "A")
      assert.include(wideCellTexts, "B")
      assert.include(wideCellTexts, "C")
      assert.include(wideCellTexts, "D")
      assert.include(wideCellTexts, "Frac")
      assert.include(wideCellTexts, "AfterFrac")
      assert.isFalse(descendants(wideSlideXml, "a:tc").some((tc) => tc.attributes.gridSpan === "1.5"))
      assert.isFalse(descendants(wideSlideXml, "a:tc").some((tc) => tc.attributes.gridSpan === "2"))
      assert.throws(() =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title Only", {
              title: "Inf",
              shapes: [
                Pptx.table(
                  { x: 0.5, y: 1.5, width: 9, height: 2 },
                  [[Pptx.cell("X", { colSpan: Number.POSITIVE_INFINITY })]]
                )
              ]
            })
          ])
        )
      )
      assert.throws(() =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title Only", {
              title: "Huge",
              shapes: [
                Pptx.table(
                  { x: 0.5, y: 1.5, width: 9, height: 2 },
                  [[Pptx.cell("X", { colSpan: 1_000_000_000 })]]
                )
              ]
            })
          ])
        )
      )
      assert.throws(() =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title Only", {
              title: "PadBomb",
              shapes: [
                Pptx.table(
                  { x: 0.5, y: 1.5, width: 9, height: 2 },
                  [[Pptx.cell("X", { colSpan: 1024 })], ...Arr.makeBy(1000, () => [])]
                )
              ]
            })
          ])
        )
      )
    }))

  it.effect("exposes structured layoutInfo slots and inherits missing boxes from slideMaster", () =>
    Effect.gen(function*() {
      const builtIn = Pptx.layoutInfo(Pptx.empty)
      const names = Arr.map(builtIn, (l) => l.name)
      assert.deepStrictEqual(names, [
        "Title Slide",
        "Title and Content",
        "Title Only",
        "Blank",
        "Section Header",
        "Two Content",
        "Comparison",
        "Picture with Caption"
      ])
      // Built-in heading/caption placeholders suppress bullets via a:buNone
      const compLayoutXml = Opc.getXml(Pptx.empty.package, "ppt/slideLayouts/slideLayout7.xml")!
      assert.strictEqual(descendants(compLayoutXml, "a:buNone").length, 2)
      const picLayoutXml = Opc.getXml(Pptx.empty.package, "ppt/slideLayouts/slideLayout8.xml")!
      assert.strictEqual(descendants(picLayoutXml, "a:buNone").length, 1)
      const comparison = builtIn.find((l) => l.name === "Comparison")!
      assert.deepStrictEqual(comparison.placeholders, [
        "title",
        "body",
        "obj",
        "body",
        "obj",
        "dt",
        "ftr",
        "sldNum"
      ])
      assert.deepStrictEqual(
        Arr.map(comparison.slots, (s) => ({ name: s.name, type: s.type, idx: s.idx })),
        [
          { name: "Title", type: "title", idx: undefined },
          { name: "Left Heading", type: "body", idx: 1 },
          { name: "Left Content", type: "obj", idx: 2 },
          { name: "Right Heading", type: "body", idx: 3 },
          { name: "Right Content", type: "obj", idx: 4 },
          { name: "Date", type: "dt", idx: 10 },
          { name: "Footer", type: "ftr", idx: 11 },
          { name: "Slide Number", type: "sldNum", idx: 12 }
        ]
      )
      assert.isDefined(comparison.slots[2]?.box)

      // Real PowerPoint template: Title and Content omits xfrm on layout and inherits from slideMaster
      const foreignBytes = yield* fixture("foreign.pptx")
      const foreign = yield* Pptx.decode(foreignBytes)
      const foreignInfo = Pptx.layoutInfo(foreign)
      const titleAndContent = foreignInfo.find((l) => l.name === "Title and Content")!
      const titleSlot = titleAndContent.slots.find((s) => s.type === "title")!
      const contentSlot = titleAndContent.slots.find((s) => s.idx === 1)!
      const dateSlot = titleAndContent.slots.find((s) => s.type === "dt")!
      assert.isDefined(titleSlot.box)
      assert.isDefined(contentSlot.box)
      assert.isDefined(dateSlot.box)
      assert.closeTo(titleSlot.box!.x, 0.5, 0.01)
      assert.closeTo(contentSlot.box!.width, 9, 0.01)
      // Date placeholder (idx=10) inherits from master dt (idx=2) by type, not by idx
      assert.closeTo(dateSlot.box!.y, 6.95, 0.05)

      const picLayout = foreignInfo.find((l) => l.name === "Picture with Caption")!
      assert.deepStrictEqual(
        Arr.map(picLayout.slots.slice(0, 3), (s) => ({ name: s.name, type: s.type, idx: s.idx })),
        [
          { name: "Title 1", type: "title", idx: undefined },
          { name: "Picture Placeholder 2", type: "pic", idx: 1 },
          { name: "Text Placeholder 3", type: "body", idx: 2 }
        ]
      )
    }))

  it.effect("populates multi-placeholder layouts by name, idx, and unique type with text, tables, and images", () =>
    Effect.gen(function*() {
      // 4x2 (2:1) PNG header
      const widePng = new Uint8Array([
        0x89,
        0x50,
        0x4e,
        0x47,
        0x0d,
        0x0a,
        0x1a,
        0x0a,
        0x00,
        0x00,
        0x00,
        0x0d,
        0x49,
        0x48,
        0x44,
        0x52,
        0x00,
        0x00,
        0x00,
        0x04,
        0x00,
        0x00,
        0x00,
        0x02
      ])
      // 2x4 (1:2) PNG header
      const tallPng = new Uint8Array([
        0x89,
        0x50,
        0x4e,
        0x47,
        0x0d,
        0x0a,
        0x1a,
        0x0a,
        0x00,
        0x00,
        0x00,
        0x0d,
        0x49,
        0x48,
        0x44,
        0x52,
        0x00,
        0x00,
        0x00,
        0x02,
        0x00,
        0x00,
        0x00,
        0x04
      ])

      const deck = Pptx.empty.pipe(
        Pptx.append([
          // By shape name + mixed rich-text paragraphs + undefined skipping
          Pptx.slide("Two Content", {
            title: "Before vs After",
            placeholders: {
              "Left Content": [[Pptx.text("Old ", { bold: true }), "approach"], "Mutable state"],
              "Right Content": Pptx.placeholderTable(
                [
                  ["Metric", "Value"],
                  ["Deps", Pptx.cell("0", { bold: true })]
                ],
                { header: true }
              ),
              unused: undefined
            }
          }),
          // By numeric idx on 5-slot Comparison layout
          Pptx.slide("Comparison", {
            title: "Q3 vs Q4",
            placeholders: {
              1: Pptx.text("Q3", { bold: true }),
              2: ["$1.2M revenue", "42% margin"],
              3: "Q4",
              4: ["$1.5M revenue", "46% margin"]
            }
          }),
          // By unique type: Picture with Caption (contain, default)
          Pptx.slide("Picture with Caption", {
            placeholders: {
              title: "Architecture",
              pic: Pptx.placeholderImage(widePng, { alt: "Wide diagram" }),
              body: ["Zero runtime deps", "Pure TypeScript"]
            }
          }),
          // Picture with Caption: cover (crops horizontally for wide image into ~1.45:1 slot)
          Pptx.slide("Picture with Caption", {
            title: "Cover Wide",
            placeholders: {
              1: Pptx.placeholderImage(widePng, { fit: "cover" }),
              2: "Cropped wide"
            }
          }),
          // Picture with Caption: cover (crops vertically for tall image) + stretch
          Pptx.slide("Picture with Caption", {
            title: "Cover Tall",
            placeholders: {
              1: Pptx.placeholderImage(tallPng, { fit: "cover" }),
              2: "Cropped tall"
            }
          }),
          Pptx.slide("Picture with Caption", {
            title: "Stretch",
            placeholders: {
              1: Pptx.placeholderImage(widePng, { fit: "stretch" })
            }
          }),
          // Mixing body (fills idx=1) + placeholders[2] (fills idx=2)
          Pptx.slide("Two Content", {
            title: "Mixed",
            body: ["Left via body"],
            placeholders: { 2: ["Right via idx"] }
          })
        ])
      )

      const bytes = yield* Pptx.encode(deck)
      const reopened = yield* Pptx.decode(bytes)
      const slideNodes = Pptx.nodes(reopened)
      assert.strictEqual(slideNodes.length, 7)

      // Slide 1: Two Content (text + table)
      assert.strictEqual(slideNodes[0]!.title, "Before vs After")
      assert.include(slideNodes[0]!.text, "Old approach")
      assert.include(slideNodes[0]!.text, "Mutable state")
      assert.include(slideNodes[0]!.text, "Metric")
      const s1Xml = Opc.getXml(reopened.package, slideNodes[0]!.path)!
      const s1Frame = descendants(s1Xml, "p:graphicFrame")[0]!
      const s1Ph = descend(s1Frame, "p:nvGraphicFramePr", "p:nvPr", "p:ph")!
      assert.strictEqual(s1Ph.attributes.idx, "2")
      assert.strictEqual(descend(s1Frame, "p:xfrm", "a:off")?.attributes.x, String(Math.round(6.83 * 914_400)))

      // Slide 2: Comparison (4 content slots)
      assert.strictEqual(slideNodes[1]!.title, "Q3 vs Q4")
      assert.include(slideNodes[1]!.text, "$1.2M revenue")
      assert.include(slideNodes[1]!.text, "$1.5M revenue")
      const s2Xml = Opc.getXml(reopened.package, slideNodes[1]!.path)!
      const s2Idxs = Arr.map(descendants(s2Xml, "p:ph"), (p) => p.attributes.idx)
      assert.deepStrictEqual(s2Idxs, [undefined, "1", "2", "3", "4"])

      // Slide 3: Picture with Caption (contain preserves 2:1 aspect centered inside 7.4 x 5.1 box)
      assert.strictEqual(slideNodes[2]!.title, "Architecture")
      const s3Xml = Opc.getXml(reopened.package, slideNodes[2]!.path)!
      const s3Pic = descendants(s3Xml, "p:pic")[0]!
      assert.strictEqual(descend(s3Pic, "p:nvPicPr", "p:nvPr", "p:ph")?.attributes.type, "pic")
      assert.strictEqual(descend(s3Pic, "p:nvPicPr", "p:cNvPr")?.attributes.descr, "Wide diagram")
      const s3Ext = descend(s3Pic, "p:spPr", "a:xfrm", "a:ext")!
      const s3Off = descend(s3Pic, "p:spPr", "a:xfrm", "a:off")!
      assert.closeTo(Number(s3Ext.attributes.cx) / 914_400, 7.4, 0.01)
      assert.closeTo(Number(s3Ext.attributes.cy) / 914_400, 3.7, 0.01)
      assert.closeTo(Number(s3Off.attributes.y) / 914_400, 1.7 + (5.1 - 3.7) / 2, 0.01)

      // Slide 4: cover wide -> l/r crop on a:srcRect and empty p:spPr
      const s4Xml = Opc.getXml(reopened.package, slideNodes[3]!.path)!
      const s4Pic = descendants(s4Xml, "p:pic")[0]!
      const s4Crop = descend(s4Pic, "p:blipFill", "a:srcRect")!
      assert.isDefined(s4Crop.attributes.l)
      assert.strictEqual(s4Crop.attributes.l, s4Crop.attributes.r)
      assert.strictEqual(child(s4Pic, "p:spPr")?.children.length, 0)

      // Slide 5: cover tall -> t/b crop on a:srcRect and empty p:spPr
      const s5Xml = Opc.getXml(reopened.package, slideNodes[4]!.path)!
      const s5Pic = descendants(s5Xml, "p:pic")[0]!
      const s5Crop = descend(s5Pic, "p:blipFill", "a:srcRect")!
      assert.isDefined(s5Crop.attributes.t)
      assert.strictEqual(s5Crop.attributes.t, s5Crop.attributes.b)

      // Slide 6: stretch -> no a:srcRect and empty p:spPr
      const s6Xml = Opc.getXml(reopened.package, slideNodes[5]!.path)!
      const s6Pic = descendants(s6Xml, "p:pic")[0]!
      assert.isUndefined(descend(s6Pic, "p:blipFill", "a:srcRect"))
      assert.strictEqual(child(s6Pic, "p:spPr")?.children.length, 0)

      // Slide 7: mixed body + placeholders[2]
      assert.include(slideNodes[6]!.text, "Left via body")
      assert.include(slideNodes[6]!.text, "Right via idx")

      // Image deduplication across placeholder slides (widePng reused 3x + tallPng 1x = 2 files)
      const media = Arr.filter(Arr.fromIterable(reopened.package.parts.keys()), (p) => p.startsWith("ppt/media/"))
      assert.strictEqual(media.length, 2)

      // Convert.pptxToMarkdown reads multi-placeholder text and placeholder tables
      const md = reopened.pipe(Convert.pptxToMarkdown, Markdown.encodeString)
      assert.include(md, "## Q3 vs Q4")
      assert.include(md, "| **Metric** | **Value** |")

      // Real foreign.pptx Comparison + Picture with Caption templates
      const foreignBytes = yield* fixture("foreign.pptx")
      const foreign = yield* Pptx.decode(foreignBytes)
      const editedForeign = foreign.pipe(
        Pptx.append([
          Pptx.slide("Comparison", {
            title: "Foreign Compare",
            placeholders: {
              "Text Placeholder 2": "Column A",
              "Content Placeholder 3": ["Item A1", "Item A2"],
              "Text Placeholder 4": "Column B",
              "Content Placeholder 5": Pptx.placeholderTable([["K", "V"], ["x", "1"]], { header: true })
            }
          }),
          Pptx.slide("Picture with Caption", {
            title: "Foreign Pic",
            placeholders: {
              pic: Pptx.placeholderImage(widePng, { alt: "Hero" }),
              body: "Caption under picture"
            }
          })
        ])
      )
      const editedBytes = yield* Pptx.encode(editedForeign)
      const foreignRoundTrip = yield* Pptx.decode(editedBytes)
      const lastTwo = Pptx.nodes(foreignRoundTrip).slice(-2)
      assert.strictEqual(lastTwo[0]!.title, "Foreign Compare")
      assert.include(lastTwo[0]!.text, "Item A2")
      assert.include(lastTwo[0]!.text, "Column B")
      assert.strictEqual(lastTwo[1]!.title, "Foreign Pic")
      assert.include(lastTwo[1]!.text, "Caption under picture")
    }))

  it("rejects unknown, ambiguous, duplicate, and incompatible placeholder fills", () => {
    const png = new Uint8Array([
      0x89,
      0x50,
      0x4e,
      0x47,
      0x0d,
      0x0a,
      0x1a,
      0x0a,
      0x00,
      0x00,
      0x00,
      0x0d,
      0x49,
      0x48,
      0x44,
      0x52,
      0x00,
      0x00,
      0x00,
      0x02,
      0x00,
      0x00,
      0x00,
      0x02
    ])
    // Unknown placeholder key lists available slots
    assert.throws(
      () => Pptx.append(Pptx.empty, [Pptx.slide("Two Content", { placeholders: { Nope: "x" } })]),
      /Left Content.*Right Content/
    )
    // Ambiguous type ("obj" matches both Left Content and Right Content)
    assert.throws(
      () => Pptx.append(Pptx.empty, [Pptx.slide("Two Content", { placeholders: { obj: "x" } })]),
      /matches multiple slots/
    )
    // Duplicate fill: title + placeholders.Title
    assert.throws(
      () => Pptx.append(Pptx.empty, [Pptx.slide("Two Content", { title: "A", placeholders: { Title: "B" } })]),
      /filled more than once/
    )
    // Duplicate fill: body + placeholders[1]
    assert.throws(
      () => Pptx.append(Pptx.empty, [Pptx.slide("Two Content", { body: ["A"], placeholders: { 1: ["B"] } })]),
      /filled more than once/
    )
    // Duplicate fill: name + idx for same slot
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Two Content", { placeholders: { "Left Content": "A", 1: "B" } })
        ]),
      /filled more than once/
    )
    // Incompatible content: image in title, table in pic, text in pic
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Title Only", { placeholders: { title: Pptx.placeholderImage(png) } })
        ]),
      /cannot hold an image/
    )
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Picture with Caption", {
            placeholders: { pic: Pptx.placeholderTable([["A"]]) }
          })
        ]),
      /cannot hold a table/
    )
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Picture with Caption", { placeholders: { pic: "plain text" } })
        ]),
      /cannot hold text/
    )
    // Invalid columnWidths on PlaceholderTable
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Two Content", {
            placeholders: { 1: Pptx.placeholderTable([["A", "B"]], { columnWidths: [2, 0] }) }
          })
        ]),
      /positive finite/
    )
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Two Content", {
            placeholders: { 1: Pptx.placeholderTable([["A", "B"]], { columnWidths: [Number.MAX_VALUE, 1] }) }
          })
        ]),
      /positive finite/
    )
    // Partial columnWidths exceeding placeholder width or rounding to 0 EMUs
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Two Content", {
            placeholders: { 1: Pptx.placeholderTable([["A", "B"]], { columnWidths: [6] }) }
          })
        ]),
      /must be less than placeholder width/
    )
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Two Content", {
            placeholders: { 1: Pptx.placeholderTable([["A", "B"]], { columnWidths: [1, 20_000_000] }) }
          })
        ]),
      /at least 1 EMU/
    )
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Two Content", {
            placeholders: { 1: Pptx.placeholderTable([["A", "B"]], { columnWidths: [5.7499999] }) }
          })
        ]),
      /at least 1 EMU/
    )
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Blank", {
            shapes: [Pptx.table({ x: Number.MAX_VALUE, y: 1, width: 4, height: 1 }, [["A"]])]
          })
        ]),
      /safe EMU bounds/
    )
    // Body placeholders (like Comparison headings / Caption) reject images and tables
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Comparison", { placeholders: { "Left Heading": Pptx.placeholderImage(png) } })
        ]),
      /cannot hold an image/
    )
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Comparison", { placeholders: { "Left Heading": Pptx.placeholderTable([["A"]]) } })
        ]),
      /cannot hold a table/
    )
    // Table dimension bounds: 1..1000 rows and columns
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Two Content", { placeholders: { 1: Pptx.placeholderTable([]) } })
        ]),
      /at least 1 row/
    )
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Two Content", {
            placeholders: { 1: Pptx.placeholderTable(Arr.makeBy(1001, () => ["x"])) }
          })
        ]),
      /exceeds the maximum/
    )
    assert.throws(
      () =>
        Pptx.append(Pptx.empty, [
          Pptx.slide("Two Content", {
            placeholders: { 1: Pptx.placeholderTable([[Pptx.cell("x", { colSpan: 1001 })]]) }
          })
        ]),
      /finite number <= 1000/
    )
  })

  it.effect("preserves layout reading order, ph attributes, default idx=0, rectangular merges, and lenient master decode", () =>
    Effect.gen(function*() {
      // 1. Reading order follows layout slots even when numeric keys precede string keys in JS objects
      const orderedDeck = Pptx.empty.pipe(
        Pptx.append([
          Pptx.slide("Two Content", {
            placeholders: {
              Title: "Header",
              1: "Left",
              2: "Right"
            }
          }),
          // Default idx=0 resolves the omitted-idx Title placeholder
          Pptx.slide("Title Only", {
            placeholders: { 0: "Zero Title" }
          }),
          // Rectangular 2x2 merge + proportional columnWidths + partial columnWidths + bounded row height
          Pptx.slide("Two Content", {
            title: "Tables",
            placeholders: {
              1: Pptx.placeholderTable(
                [[Pptx.cell("A", { colSpan: 2, rowSpan: 2 })], []],
                { columnWidths: [6, 6] }
              ),
              2: Pptx.placeholderTable([["L", "R"]], { columnWidths: [4] })
            }
          })
        ])
      )
      const slide0 = Pptx.nodes(orderedDeck)[0]!
      assert.strictEqual(slide0.text, "Header\nLeft\nRight")
      const md = orderedDeck.pipe(Convert.pptxToMarkdown, Markdown.encodeString)
      assert.isTrue(md.startsWith("# Header\n"))
      assert.strictEqual(Pptx.nodes(orderedDeck)[1]!.title, "Zero Title")

      // Verify rectangular merge attributes & fitted widths/heights on slide 3
      const tblSlideXml = Opc.getXml(orderedDeck.package, Pptx.nodes(orderedDeck)[2]!.path)!
      const frames = descendants(tblSlideXml, "p:graphicFrame")
      assert.strictEqual(frames.length, 2)
      const frame1Tcs = descendants(frames[0]!, "a:tc")
      assert.strictEqual(frame1Tcs[0]!.attributes.gridSpan, "2")
      assert.strictEqual(frame1Tcs[0]!.attributes.rowSpan, "2")
      assert.strictEqual(frame1Tcs[1]!.attributes.rowSpan, "2")
      assert.strictEqual(frame1Tcs[1]!.attributes.hMerge, "1")
      assert.strictEqual(frame1Tcs[2]!.attributes.gridSpan, "2")
      assert.strictEqual(frame1Tcs[2]!.attributes.vMerge, "1")
      assert.strictEqual(frame1Tcs[3]!.attributes.hMerge, "1")
      assert.strictEqual(frame1Tcs[3]!.attributes.vMerge, "1")
      // Scaled [6, 6] fits 5.75" exactly, and 2 rows use 0.45" each (0.9" total, not 5")
      const f1Grid = Arr.map(descendants(frames[0]!, "a:gridCol"), (g) => Number(g.attributes.w))
      assert.closeTo((f1Grid[0]! + f1Grid[1]!) / 914_400, 5.75, 0.01)
      const f1Cy = Number(descend(frames[0]!, "p:xfrm", "a:ext")?.attributes.cy) / 914_400
      assert.closeTo(f1Cy, 0.9, 0.01)
      // Partial [4] in 5.75" produces [4, 1.75]
      const f2Grid = Arr.map(descendants(frames[1]!, "a:gridCol"), (g) => Number(g.attributes.w) / 914_400)
      assert.closeTo(f2Grid[0]!, 4, 0.01)
      assert.closeTo(f2Grid[1]!, 1.75, 0.01)

      // 2. Preserve orient and sz attributes from foreign.pptx layouts
      const foreignBytes = yield* fixture("foreign.pptx")
      const foreign = yield* Pptx.decode(foreignBytes)
      const withVert = foreign.pipe(
        Pptx.append([
          Pptx.slide("Title and Vertical Text", {
            title: "Vert",
            placeholders: { 1: ["Vertical text"] }
          }),
          Pptx.slide("Two Content", {
            title: "Halves",
            placeholders: { 1: ["Left"], 2: ["Right"] }
          })
        ])
      )
      const vertSlideXml = Opc.getXml(withVert.package, Pptx.nodes(withVert)[2]!.path)!
      const vertPhs = descendants(vertSlideXml, "p:ph")
      assert.isTrue(vertPhs.some((p) => p.attributes.orient === "vert"))
      const halvesXml = Opc.getXml(withVert.package, Pptx.nodes(withVert)[3]!.path)!
      assert.isTrue(descendants(halvesXml, "p:ph").some((p) => p.attributes.sz === "half"))

      // 3. Lenient slideMaster decode: missing or malformed slideMaster does not fail Pptx.decode
      const withoutMasterParts = new Map(foreign.package.parts)
      withoutMasterParts.delete("ppt/slideMasters/slideMaster1.xml")
      const missingMasterBytes = yield* Opc.encode({ parts: withoutMasterParts })
      const decodedMissingMaster = yield* Pptx.decode(missingMasterBytes)
      assert.isAtLeast(Pptx.layouts(decodedMissingMaster).length, 1)

      const brokenMasterParts = new Map(foreign.package.parts)
      brokenMasterParts.set("ppt/slideMasters/slideMaster1.xml", {
        bytes: new TextEncoder().encode("<p:sldMaster")
      })
      const brokenMasterBytes = yield* Opc.encode({ parts: brokenMasterParts })
      const decodedBrokenMaster = yield* Pptx.decode(brokenMasterBytes)
      assert.isAtLeast(Pptx.layouts(decodedBrokenMaster).length, 1)

      // 4. Master box inheritance does not match a title placeholder with colliding idx=2 for an obj slot
      const masterXml = Opc.getXml(Pptx.empty.package, "ppt/slideMasters/slideMaster1.xml")!
      const titleSp = descendants(masterXml, "p:sp")[0]!
      const bodySp = descendants(masterXml, "p:sp")[1]!
      const modifiedMaster = el("p:sldMaster", masterXml.attributes, [
        el("p:cSld", {}, [
          el("p:spTree", {}, [
            el("p:nvGrpSpPr", {}, [el("p:cNvPr", { id: "1", name: "" }), el("p:cNvGrpSpPr"), el("p:nvPr")]),
            el("p:grpSpPr"),
            // Master title with idx="2" at y=0.4"
            el("p:sp", {}, [
              el("p:nvSpPr", {}, [
                el("p:cNvPr", { id: "2", name: "Title" }),
                el("p:cNvSpPr"),
                el("p:nvPr", {}, [el("p:ph", { type: "title", idx: "2" })])
              ]),
              child(titleSp, "p:spPr")!,
              child(titleSp, "p:txBody")!
            ]),
            // Master body at y=1.8"
            bodySp
          ])
        ])
      ])
      const noXfrmLayout = el("p:sldLayout", {
        "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "xmlns:p": "http://schemas.openxmlformats.org/presentationml/2006/main"
      }, [
        el("p:cSld", { name: "NoXfrm" }, [
          el("p:spTree", {}, [
            el("p:nvGrpSpPr", {}, [el("p:cNvPr", { id: "1", name: "" }), el("p:cNvGrpSpPr"), el("p:nvPr")]),
            el("p:grpSpPr"),
            el("p:sp", {}, [
              el("p:nvSpPr", {}, [
                el("p:cNvPr", { id: "3", name: "Right Slot" }),
                el("p:cNvSpPr"),
                el("p:nvPr", {}, [el("p:ph", { idx: "2" })])
              ]),
              el("p:spPr"),
              el("p:txBody", {}, [el("a:bodyPr"), el("a:lstStyle"), el("a:p")])
            ])
          ])
        ])
      ])
      const customPkg = Opc.setXml(
        Opc.setXml(Pptx.empty.package, "ppt/slideMasters/slideMaster1.xml", modifiedMaster),
        "ppt/slideLayouts/slideLayout6.xml",
        noXfrmLayout
      )
      const customDeck: Pptx.Presentation = { ...Pptx.empty, package: customPkg }
      const noXfrmSlot = Pptx.layoutInfo(customDeck).find((l) => l.name === "NoXfrm")!.slots[0]!
      // Inherits body box (y=1.8"), NOT title box (y=0.4")
      assert.closeTo(noXfrmSlot.box!.y, 1.8, 0.01)

      // 5. Two masters with identically named layouts resolve the one matching requested placeholders
      const secondLayout = el("p:sldLayout", {
        "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "xmlns:p": "http://schemas.openxmlformats.org/presentationml/2006/main"
      }, [
        el("p:cSld", { name: "Title Only" }, [
          el("p:spTree", {}, [
            el("p:nvGrpSpPr", {}, [el("p:cNvPr", { id: "1", name: "" }), el("p:cNvGrpSpPr"), el("p:nvPr")]),
            el("p:grpSpPr"),
            el("p:sp", {}, [
              el("p:nvSpPr", {}, [
                el("p:cNvPr", { id: "2", name: "Special Slot" }),
                el("p:cNvSpPr"),
                el("p:nvPr", {}, [el("p:ph", { type: "obj", idx: "7" })])
              ]),
              el("p:spPr"),
              el("p:txBody", {}, [el("a:bodyPr"), el("a:lstStyle"), el("a:p")])
            ])
          ])
        ])
      ])
      const withSecondMaster = Opc.addPart(Pptx.empty.package, "ppt/presentation.xml", {
        path: "ppt/slideMasters/slideMaster2.xml",
        type: "slideMaster",
        contentType: "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
        xml: masterXml
      })
      const secondMasterPkg = Opc.addPart(withSecondMaster, "ppt/slideMasters/slideMaster2.xml", {
        path: "ppt/slideLayouts/slideLayout99.xml",
        type: "slideLayout",
        contentType: "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
        xml: secondLayout
      })
      const twoMasterDeck: Pptx.Presentation = { ...Pptx.empty, package: secondMasterPkg }
      const filledSecond = twoMasterDeck.pipe(
        Pptx.append([Pptx.slide("Title Only", { placeholders: { "Special Slot": "Matched Master 2" } })])
      )
      assert.strictEqual(Pptx.nodes(filledSecond)[0]!.text, "Matched Master 2")
      assert.deepStrictEqual(
        Opc.related(filledSecond.package, Pptx.nodes(filledSecond)[0]!.path, "slideLayout"),
        ["ppt/slideLayouts/slideLayout99.xml"]
      )

      // 6. Same-named layout fallback also accounts for table width fitting
      const wideTwoContent = el("p:sldLayout", {
        "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "xmlns:p": "http://schemas.openxmlformats.org/presentationml/2006/main"
      }, [
        el("p:cSld", { name: "Two Content" }, [
          el("p:spTree", {}, [
            el("p:nvGrpSpPr", {}, [el("p:cNvPr", { id: "1", name: "" }), el("p:cNvGrpSpPr"), el("p:nvPr")]),
            el("p:grpSpPr"),
            el("p:sp", {}, [
              el("p:nvSpPr", {}, [
                el("p:cNvPr", { id: "2", name: "Left Content" }),
                el("p:cNvSpPr"),
                el("p:nvPr", {}, [el("p:ph", { type: "obj", idx: "1" })])
              ]),
              el("p:spPr", {}, [
                el("a:xfrm", {}, [
                  el("a:off", { x: String(Math.round(0.75 * 914_400)), y: String(Math.round(1.8 * 914_400)) }),
                  el("a:ext", { cx: String(Math.round(11.83 * 914_400)), cy: String(Math.round(5 * 914_400)) })
                ])
              ]),
              el("p:txBody", {}, [el("a:bodyPr"), el("a:lstStyle"), el("a:p")])
            ])
          ])
        ])
      ])
      const wideCandidatePkg = Opc.addPart(withSecondMaster, "ppt/slideMasters/slideMaster2.xml", {
        path: "ppt/slideLayouts/slideLayout100.xml",
        type: "slideLayout",
        contentType: "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
        xml: wideTwoContent
      })
      const wideCandidateDeck: Pptx.Presentation = { ...Pptx.empty, package: wideCandidatePkg }
      const fittedWide = wideCandidateDeck.pipe(
        Pptx.append([
          Pptx.slide("Two Content", {
            placeholders: { 1: Pptx.placeholderTable([["A", "B"]], { columnWidths: [6] }) }
          })
        ])
      )
      assert.deepStrictEqual(
        Opc.related(fittedWide.package, Pptx.nodes(fittedWide)[0]!.path, "slideLayout"),
        ["ppt/slideLayouts/slideLayout100.xml"]
      )
      const wideGrid = Arr.map(
        descendants(Opc.getXml(fittedWide.package, Pptx.nodes(fittedWide)[0]!.path)!, "a:gridCol"),
        (g) => Number(g.attributes.w) / 914_400
      )
      assert.closeTo(wideGrid[0]!, 6, 0.01)
      assert.closeTo(wideGrid[1]!, 5.83, 0.01)

      // 7. Unparseable idx="+1" is not treated as omitted idx=0
      const weirdIdxLayout = el("p:sldLayout", {
        "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "xmlns:p": "http://schemas.openxmlformats.org/presentationml/2006/main"
      }, [
        el("p:cSld", { name: "WeirdIdx" }, [
          el("p:spTree", {}, [
            el("p:nvGrpSpPr", {}, [el("p:cNvPr", { id: "1", name: "" }), el("p:cNvGrpSpPr"), el("p:nvPr")]),
            el("p:grpSpPr"),
            el("p:sp", {}, [
              el("p:nvSpPr", {}, [
                el("p:cNvPr", { id: "2", name: "Title" }),
                el("p:cNvSpPr"),
                el("p:nvPr", {}, [el("p:ph", { type: "title" })])
              ]),
              el("p:spPr"),
              el("p:txBody", {}, [el("a:bodyPr"), el("a:lstStyle"), el("a:p")])
            ]),
            el("p:sp", {}, [
              el("p:nvSpPr", {}, [
                el("p:cNvPr", { id: "3", name: "Content" }),
                el("p:cNvSpPr"),
                el("p:nvPr", {}, [el("p:ph", { type: "obj", idx: "+1" })])
              ]),
              el("p:spPr"),
              el("p:txBody", {}, [el("a:bodyPr"), el("a:lstStyle"), el("a:p")])
            ])
          ])
        ])
      ])
      const weirdIdxDeck: Pptx.Presentation = {
        ...Pptx.empty,
        package: Opc.setXml(Pptx.empty.package, "ppt/slideLayouts/slideLayout6.xml", weirdIdxLayout)
      }
      const weirdFilled = weirdIdxDeck.pipe(
        Pptx.append([Pptx.slide("WeirdIdx", { placeholders: { 0: "Resolved Title" } })])
      )
      assert.strictEqual(Pptx.nodes(weirdFilled)[0]!.title, "Resolved Title")
    }))

  const tinyPng = Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC",
    "base64"
  )

  it.effect("builds OOXML click-to-reveal timing, chained triggers, and preserves timing across edits", () =>
    Effect.gen(function*() {
      const deck = Pptx.empty.pipe(
        Pptx.append([
          // 1. reveal: "by-paragraph" with transition and an empty spacer paragraph
          Pptx.slide("Title and Content", {
            title: "Agenda",
            body: ["First bullet", "", "Third bullet"],
            transition: { kind: "fade" },
            reveal: "by-paragraph"
          }),
          // 2. reveal: "fly-in-by-paragraph" (presetID=2, ppt_x/ppt_y anims)
          Pptx.slide("Title and Content", {
            title: "Fly In Bullets",
            body: ["Fly 1", "Fly 2"],
            reveal: "fly-in-by-paragraph"
          }),
          // 3. Two Content + image + filled TextBox: afterPrevious cumulative delay, withPrevious, animBg
          Pptx.slide("Two Content", {
            title: "Split Reveal",
            placeholders: {
              "Left Content": ["Point A", "Point B"],
              "Right Content": Pptx.placeholderImage(tinyPng, { alt: "diagram" })
            },
            shapes: [
              Pptx.textBox({ x: 1, y: 6.2, width: 5, height: 0.6, fill: "1E293B" }, ["Callout line"]),
              Pptx.textBox({ x: 6.5, y: 6.2, width: 3, height: 0.6, fill: "334155" }, [""])
            ],
            animations: [
              { target: "Left Content", byParagraph: true, effect: "wipe", durationMs: 300 },
              { target: "Right Content", effect: "fade", trigger: "afterPrevious", durationMs: 400, delayMs: 150 },
              { target: { shape: 0 }, effect: "appear", trigger: "withPrevious" },
              { target: { shape: 1 }, effect: "fade", trigger: "afterPrevious", durationMs: 250 }
            ]
          }),
          // 4. Auto-start on slide entry ("afterPrevious" on first step) + "body" shorthand + fromParagraph
          Pptx.slide("Title and Content", {
            title: "Auto Start",
            body: ["Immediate bullet", "Follow-up bullet"],
            animations: [
              { target: "body", byParagraph: true, effect: "fade", trigger: "afterPrevious", fromParagraph: 1 }
            ]
          }),
          // 5. Empty/no-op animations and reveal on empty rich-text omit <p:timing>
          Pptx.slide("Title and Content", {
            title: "Empty",
            body: [[]],
            reveal: "by-paragraph",
            animations: []
          })
        ])
      )

      const bytes = yield* Pptx.encode(deck)
      const reopened = yield* Pptx.decode(bytes)
      const slideNodes = Pptx.nodes(reopened)
      assert.strictEqual(slideNodes.length, 5)

      // Slide 1: skips empty middle paragraph while keeping pRg indices 0 and 2; p:transition precedes p:timing
      const s1Xml = Opc.getXml(reopened.package, slideNodes[0]!.path)!
      const s1ChildNames = Arr.filter(s1Xml.children, (c) => typeof c !== "string").map((c) => c.name)
      assert.deepStrictEqual(s1ChildNames, ["p:cSld", "p:clrMapOvr", "p:transition", "p:timing"])
      const s1Timing = child(s1Xml, "p:timing")!
      const s1Ids = Arr.map(descendants(s1Timing, "p:cTn"), (c) => c.attributes.id)
      assert.strictEqual(new Set(s1Ids).size, s1Ids.length)
      assert.deepStrictEqual(Pptx.animations(reopened, slideNodes[0]!), [
        { shapeId: 3, shapeName: "Content", paragraphRange: { start: 0, end: 0 }, effect: "appear", trigger: "click" },
        { shapeId: 3, shapeName: "Content", paragraphRange: { start: 2, end: 2 }, effect: "appear", trigger: "click" }
      ])

      // Slide 2: fly-in-by-paragraph -> presetID=2 with ppt_x and ppt_y animations
      assert.deepStrictEqual(Pptx.animations(reopened, slideNodes[1]!), [
        {
          shapeId: 3,
          shapeName: "Content",
          paragraphRange: { start: 0, end: 0 },
          effect: "flyIn",
          trigger: "click",
          durationMs: 500
        },
        {
          shapeId: 3,
          shapeName: "Content",
          paragraphRange: { start: 1, end: 1 },
          effect: "flyIn",
          trigger: "click",
          durationMs: 500
        }
      ])
      assert.strictEqual(
        descendants(child(Opc.getXml(reopened.package, slideNodes[1]!.path)!, "p:timing")!, "p:anim").length,
        4
      )

      // Slide 3: multi-chain cumulative delays (0 -> 300 -> 850) and bldP animBg/omission for image & empty shape
      const s3Xml = Opc.getXml(reopened.package, slideNodes[2]!.path)!
      const s3MainSeq = Arr.filter(
        descendants(child(s3Xml, "p:timing")!, "p:cTn"),
        (n) => n.attributes.nodeType === "mainSeq"
      )[0]!
      const s3Click2Chains = child(
        descend(child(s3MainSeq, "p:childTnLst")!.children[1] as Xml.Element, "p:cTn")!,
        "p:childTnLst"
      )!.children
      assert.deepStrictEqual(
        Arr.map(s3Click2Chains, (ch) => descend(ch as Xml.Element, "p:cTn", "p:stCondLst", "p:cond")?.attributes.delay),
        ["0", "300", "850"]
      )
      // spid 3 (text byParagraph), spid 5 (filled text box -> animBg="1"); spid 4 (image) & spid 6 (blank box) omitted
      assert.deepStrictEqual(
        Arr.map(
          descendants(child(s3Xml, "p:timing")!, "p:bldP"),
          (b) => [b.attributes.spid, b.attributes.build, b.attributes.animBg]
        ),
        [
          ["3", "p", undefined],
          ["5", undefined, "1"]
        ]
      )

      // Slide 4: auto-start first click group uses delay="indefinite" + evt="onBegin" tn="2"
      const s4Xml = Opc.getXml(reopened.package, slideNodes[3]!.path)!
      const s4MainSeq = Arr.filter(
        descendants(child(s4Xml, "p:timing")!, "p:cTn"),
        (n) => n.attributes.nodeType === "mainSeq"
      )[0]!
      const firstConds = descendants(
        child(descend(s4MainSeq, "p:childTnLst", "p:par", "p:cTn")!, "p:stCondLst")!,
        "p:cond"
      )
      assert.strictEqual(firstConds.length, 2)
      assert.strictEqual(firstConds[0]!.attributes.delay, "indefinite")
      assert.strictEqual(firstConds[1]!.attributes.evt, "onBegin")
      assert.strictEqual(child(firstConds[1]!, "p:tn")?.attributes.val, "2")

      // Slide 5: empty rich-text body + reveal emits no <p:timing>
      assert.isUndefined(child(Opc.getXml(reopened.package, slideNodes[4]!.path)!, "p:timing"))

      // replaceText and slide duplication preserve <p:timing>
      const replaced = reopened.pipe(
        Pptx.replaceText("First bullet", "Updated first bullet"),
        Pptx.flatMap((node) => node.title === "Agenda" ? [node, node] : [node])
      )
      const replacedNodes = Pptx.nodes(replaced)
      assert.strictEqual(Pptx.animations(replaced, replacedNodes[0]!).length, 2)
      assert.strictEqual(Pptx.animations(replaced, replacedNodes[1]!).length, 2)
    }))

  it("resolves standard body/title shorthands consistently and excludes chrome placeholders from reveal", () => {
    // 1. Built-in Comparison layout has two type="body" headings; target: "body" matches Slide.body
    const compDeck = Pptx.empty.pipe(
      Pptx.append([
        Pptx.slide("Comparison", {
          title: "Compare",
          body: ["Intro heading"],
          animations: [{ target: "body", effect: "fade" }]
        })
      ])
    )
    assert.deepStrictEqual(Pptx.animations(compDeck, Pptx.nodes(compDeck)[0]!), [
      { shapeId: 3, shapeName: "Left Heading", effect: "fade", trigger: "click", durationMs: 500 }
    ])

    // 2. Content-with-Caption layout (title, obj, body, ftr): Slide.body fills obj, NOT body caption; reveal skips ftr
    const captionLayout = el("p:sldLayout", {
      "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "xmlns:p": "http://schemas.openxmlformats.org/presentationml/2006/main"
    }, [
      el("p:cSld", { name: "Content with Caption" }, [
        el("p:spTree", {}, [
          el("p:nvGrpSpPr", {}, [el("p:cNvPr", { id: "1", name: "" }), el("p:cNvGrpSpPr"), el("p:nvPr")]),
          el("p:grpSpPr"),
          el("p:sp", {}, [
            el("p:nvSpPr", {}, [
              el("p:cNvPr", { id: "2", name: "Title" }),
              el("p:cNvSpPr"),
              el("p:nvPr", {}, [el("p:ph", { type: "title" })])
            ]),
            el("p:spPr"),
            el("p:txBody", {}, [el("a:bodyPr"), el("a:lstStyle"), el("a:p")])
          ]),
          el("p:sp", {}, [
            el("p:nvSpPr", {}, [
              el("p:cNvPr", { id: "3", name: "Main Content" }),
              el("p:cNvSpPr"),
              el("p:nvPr", {}, [el("p:ph", { type: "obj", idx: "1" })])
            ]),
            el("p:spPr"),
            el("p:txBody", {}, [el("a:bodyPr"), el("a:lstStyle"), el("a:p")])
          ]),
          el("p:sp", {}, [
            el("p:nvSpPr", {}, [
              el("p:cNvPr", { id: "4", name: "Caption" }),
              el("p:cNvSpPr"),
              el("p:nvPr", {}, [el("p:ph", { type: "body", idx: "2" })])
            ]),
            el("p:spPr"),
            el("p:txBody", {}, [el("a:bodyPr"), el("a:lstStyle"), el("a:p")])
          ]),
          el("p:sp", {}, [
            el("p:nvSpPr", {}, [
              el("p:cNvPr", { id: "5", name: "Footer" }),
              el("p:cNvSpPr"),
              el("p:nvPr", {}, [el("p:ph", { type: "ftr", idx: "10" })])
            ]),
            el("p:spPr"),
            el("p:txBody", {}, [el("a:bodyPr"), el("a:lstStyle"), el("a:p")])
          ])
        ])
      ])
    ])
    const customDeck: Pptx.Presentation = {
      ...Pptx.empty,
      package: Opc.setXml(Pptx.empty.package, "ppt/slideLayouts/slideLayout6.xml", captionLayout)
    }
    const populated = customDeck.pipe(
      Pptx.append([
        // body only -> target: "body" animates Main Content (obj), not unfilled Caption (body)
        Pptx.slide("Content with Caption", {
          title: "Body Only",
          body: ["Bullet 1"],
          animations: [{ target: "body" }]
        }),
        // body + Caption -> target: "body" still animates Main Content (obj), not Caption
        Pptx.slide("Content with Caption", {
          title: "Body And Caption",
          body: ["Bullet 1"],
          placeholders: { Caption: "Caption text" },
          animations: [{ target: "body" }]
        }),
        // reveal excludes Footer (ftr) chrome placeholder
        Pptx.slide("Content with Caption", {
          title: "Reveal Skips Footer",
          body: ["Bullet 1"],
          placeholders: { Footer: "Confidential" },
          reveal: "by-paragraph"
        })
      ])
    )
    const nodes = Pptx.nodes(populated)
    assert.strictEqual(Pptx.animations(populated, nodes[0]!)[0]!.shapeName, "Main Content")
    assert.strictEqual(Pptx.animations(populated, nodes[1]!)[0]!.shapeName, "Main Content")
    assert.deepStrictEqual(
      Pptx.animations(populated, nodes[2]!).map((a) => a.shapeName),
      ["Main Content"]
    )
  })

  it(
    "parses foreign timing trees (mc:AlternateContent, groups/connectors, trigger conditions, non-appear presets)",
    () => {
      const base = Pptx.empty.pipe(Pptx.append([Pptx.slide("Title Only", { title: "Foreign" })]))
      const slidePath = Pptx.nodes(base)[0]!.path
      const slideXml = Opc.getXml(base.package, slidePath)!
      const withExtraShapes = el(slideXml.name, slideXml.attributes, [
        el("p:cSld", {}, [
          el("p:spTree", {}, [
            el("p:nvGrpSpPr", {}, [el("p:cNvPr", { id: "1", name: "" }), el("p:cNvGrpSpPr"), el("p:nvPr")]),
            el("p:grpSpPr"),
            el("p:sp", {}, [
              el("p:nvSpPr", {}, [el("p:cNvPr", { id: "2", name: "Trigger Button" }), el("p:cNvSpPr"), el("p:nvPr")]),
              el("p:spPr"),
              el("p:txBody", {}, [el("a:bodyPr"), el("a:lstStyle"), el("a:p")])
            ]),
            el("p:grpSp", {}, [
              el("p:nvGrpSpPr", {}, [
                el("p:cNvPr", { id: "10", name: "Diagram Group" }),
                el("p:cNvGrpSpPr"),
                el("p:nvPr")
              ]),
              el("p:grpSpPr"),
              el("p:cxnSp", {}, [
                el("p:nvCxnSpPr", {}, [
                  el("p:cNvPr", { id: "11", name: "Arrow Connector" }),
                  el("p:cNvCxnSpPr"),
                  el("p:nvPr")
                ]),
                el("p:spPr")
              ])
            ])
          ])
        ]),
        el("p:clrMapOvr", {}, [el("a:masterClrMapping")]),
        el("mc:AlternateContent", {}, [
          el("mc:Choice", { Requires: "p14" }, [
            el("p:timing", {}, [
              el("p:tnLst", {}, [
                el("p:par", {}, [
                  el("p:cTn", { id: "1", dur: "indefinite", nodeType: "tmRoot" }, [
                    el("p:childTnLst", {}, [
                      el("p:seq", {}, [
                        el("p:cTn", { id: "2", dur: "indefinite", nodeType: "mainSeq" }, [
                          el("p:childTnLst", {}, [
                            el("p:par", {}, [
                              el("p:cTn", { id: "3", presetID: "3", presetClass: "entr", nodeType: "clickEffect" }, [
                                // Start condition references shape 2; behavior targets connector shape 11 with Blinds (presetID 3)
                                el("p:stCondLst", {}, [
                                  el("p:cond", { evt: "onClick", delay: "0" }, [
                                    el("p:tgtEl", {}, [el("p:spTgt", { spid: "2" })])
                                  ])
                                ]),
                                el("p:childTnLst", {}, [
                                  el("p:set", {}, [
                                    el("p:cBhvr", {}, [
                                      el("p:cTn", { id: "4", dur: "1", fill: "hold" }),
                                      el("p:tgtEl", {}, [el("p:spTgt", { spid: "11" })]),
                                      el("p:attrNameLst", {}, [el("p:attrName", {}, ["style.visibility"])])
                                    ]),
                                    el("p:to", {}, [el("p:strVal", { val: "visible" })])
                                  ]),
                                  el("p:animMotion", { path: "M 0 0 L 0.5 0" }, [
                                    el("p:cBhvr", {}, [
                                      el("p:cTn", { id: "5", dur: "750" }),
                                      el("p:tgtEl", {}, [el("p:spTgt", { spid: "11" })])
                                    ])
                                  ])
                                ])
                              ])
                            ])
                          ])
                        ])
                      ])
                    ])
                  ])
                ])
              ])
            ])
          ]),
          el("mc:Fallback", {}, [
            el("p:timing", {}, [
              el("p:tnLst", {}, [
                el("p:par", {}, [
                  el("p:cTn", { id: "1", dur: "indefinite", nodeType: "tmRoot" }, [
                    el("p:childTnLst", {}, [
                      el("p:seq", {}, [
                        el("p:cTn", { id: "2", dur: "indefinite", nodeType: "mainSeq" }, [
                          el("p:childTnLst", {}, [
                            el("p:par", {}, [
                              el("p:cTn", { id: "3", presetID: "1", presetClass: "entr", nodeType: "clickEffect" }, [
                                el("p:childTnLst", {}, [
                                  el("p:set", {}, [
                                    el("p:cBhvr", {}, [
                                      el("p:cTn", { id: "4", dur: "1" }),
                                      el("p:tgtEl", {}, [el("p:spTgt", { spid: "2" })])
                                    ])
                                  ])
                                ])
                              ])
                            ])
                          ])
                        ])
                      ])
                    ])
                  ])
                ])
              ])
            ])
          ])
        ])
      ])
      const foreignDeck: Pptx.Presentation = {
        ...base,
        package: Opc.setXml(base.package, slidePath, withExtraShapes)
      }
      // Reads mc:Choice (not double-counted with Fallback), ignores stCondLst spTgt, resolves grouped connector name & animMotion dur, classifies presetID 3 as "other"
      assert.deepStrictEqual(Pptx.animations(foreignDeck, Pptx.nodes(foreignDeck)[0]!), [
        {
          shapeId: 11,
          shapeName: "Arrow Connector",
          effect: "other",
          trigger: "click",
          durationMs: 750
        }
      ])

      // Interactive-only sequence (no mainSeq) returns []
      const interactiveOnly = el(slideXml.name, slideXml.attributes, [
        ...slideXml.children,
        el("p:timing", {}, [
          el("p:tnLst", {}, [
            el("p:par", {}, [
              el("p:cTn", { id: "1", dur: "indefinite", nodeType: "tmRoot" }, [
                el("p:childTnLst", {}, [
                  el("p:seq", {}, [
                    el("p:cTn", { id: "2", dur: "indefinite", nodeType: "interactiveSeq" }, [
                      el("p:childTnLst", {}, [
                        el("p:par", {}, [
                          el("p:cTn", { id: "3", presetID: "1", presetClass: "entr", nodeType: "clickEffect" }, [
                            el("p:childTnLst", {}, [
                              el("p:set", {}, [
                                el("p:cBhvr", {}, [
                                  el("p:cTn", { id: "4", dur: "1" }),
                                  el("p:tgtEl", {}, [el("p:spTgt", { spid: "2" })])
                                ])
                              ])
                            ])
                          ])
                        ])
                      ])
                    ])
                  ])
                ])
              ])
            ])
          ])
        ])
      ])
      const interactiveDeck: Pptx.Presentation = {
        ...base,
        package: Opc.setXml(base.package, slidePath, interactiveOnly)
      }
      assert.deepStrictEqual(Pptx.animations(interactiveDeck, Pptx.nodes(interactiveDeck)[0]!), [])

      // Nested mc:AlternateContent inside mainSeq and wrapping behaviors, plus p:cmd non-appear and undated p:anim before timed p:animEffect
      const nestedAltXml = el(slideXml.name, slideXml.attributes, [
        ...slideXml.children,
        el("p:timing", {}, [
          el("p:tnLst", {}, [
            el("p:par", {}, [
              el("p:cTn", { id: "1", dur: "indefinite", nodeType: "tmRoot" }, [
                el("p:childTnLst", {}, [
                  el("p:seq", {}, [
                    el("p:cTn", { id: "2", dur: "indefinite", nodeType: "mainSeq" }, [
                      el("p:childTnLst", {}, [
                        el("mc:AlternateContent", {}, [
                          el("mc:Choice", { Requires: "p14" }, [
                            el("p:par", {}, [
                              el("p:cTn", { id: "3", nodeType: "clickEffect" }, [
                                el("mc:AlternateContent", {}, [
                                  el("mc:Choice", { Requires: "p14" }, [
                                    el("p:childTnLst", {}, [
                                      el("mc:AlternateContent", {}, [
                                        el("mc:Choice", { Requires: "p14" }, [
                                          el("p:anim", {}, [
                                            el("mc:AlternateContent", {}, [
                                              el("mc:Choice", { Requires: "p14" }, [
                                                el("p:cBhvr", {}, [
                                                  el("p:cTn", { id: "4", dur: "indefinite" }),
                                                  el("p:tgtEl", {}, [el("p:spTgt", { spid: "2" })])
                                                ])
                                              ])
                                            ])
                                          ]),
                                          el("p:animEffect", { transition: "in", filter: "fade" }, [
                                            el("mc:AlternateContent", {}, [
                                              el("mc:Choice", { Requires: "p14" }, [
                                                el("p:cBhvr", {}, [
                                                  el("p:cTn", { id: "5", dur: "420" }),
                                                  el("p:tgtEl", {}, [el("p:spTgt", { spid: "2" })])
                                                ])
                                              ])
                                            ])
                                          ])
                                        ]),
                                        el("mc:Fallback", {}, [
                                          el("p:set", {}, [
                                            el("p:cBhvr", {}, [
                                              el("p:cTn", { id: "6", dur: "1" }),
                                              el("p:tgtEl", {}, [el("p:spTgt", { spid: "2" })])
                                            ])
                                          ])
                                        ])
                                      ])
                                    ])
                                  ])
                                ])
                              ])
                            ])
                          ]),
                          el("mc:Fallback", {}, [
                            el("p:par", {}, [
                              el("p:cTn", { id: "7", presetID: "1", presetClass: "entr", nodeType: "clickEffect" }, [
                                el("p:childTnLst", {}, [
                                  el("p:set", {}, [
                                    el("p:cBhvr", {}, [
                                      el("p:cTn", { id: "8", dur: "1" }),
                                      el("p:tgtEl", {}, [el("p:spTgt", { spid: "2" })])
                                    ])
                                  ])
                                ])
                              ])
                            ])
                          ])
                        ]),
                        // p:set + p:cmd without preset must report "other", not "appear"
                        el("p:par", {}, [
                          el("p:cTn", { id: "9", nodeType: "clickEffect" }, [
                            el("p:childTnLst", {}, [
                              el("p:set", {}, [
                                el("p:cBhvr", {}, [
                                  el("p:cTn", { id: "10", dur: "1" }),
                                  el("p:tgtEl", {}, [el("p:spTgt", { spid: "2" })]),
                                  el("p:attrNameLst", {}, [el("p:attrName", {}, ["style.visibility"])])
                                ]),
                                el("p:to", {}, [el("p:strVal", { val: "visible" })])
                              ]),
                              el("p:cmd", { type: "call", cmd: "playFrom(0.0)" }, [
                                el("p:cBhvr", {}, [
                                  el("p:cTn", { id: "11", dur: "1" }),
                                  el("p:tgtEl", {}, [el("p:spTgt", { spid: "2" })])
                                ])
                              ])
                            ])
                          ])
                        ])
                      ])
                    ])
                  ])
                ])
              ])
            ])
          ])
        ])
      ])
      const nestedAltDeck: Pptx.Presentation = {
        ...base,
        package: Opc.setXml(base.package, slidePath, nestedAltXml)
      }
      assert.deepStrictEqual(Pptx.animations(nestedAltDeck, Pptx.nodes(nestedAltDeck)[0]!), [
        { shapeId: 2, shapeName: "Title", effect: "fade", trigger: "click", durationMs: 420 },
        { shapeId: 2, shapeName: "Title", effect: "other", trigger: "click" }
      ])
    }
  )

  it("validates animation options, duplicate targets, ranges, ST_TLTime overflow, and runtime enums", () => {
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title and Content", {
              title: "Conflict",
              body: ["A"],
              reveal: "by-paragraph",
              animations: [{ target: "body" }]
            })
          ])
        ),
      /both reveal and animations/i
    )
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title and Content", {
              body: ["A", "B"],
              animations: [
                { target: "body" },
                { target: "Content", byParagraph: true }
              ]
            })
          ])
        ),
      /already animated/i
    )
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Two Content", {
              placeholders: { "Left Content": Pptx.placeholderImage(tinyPng) },
              animations: [{ target: "Left Content", byParagraph: true }]
            })
          ])
        ),
      /byParagraph animation requires a text/i
    )
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title and Content", {
              body: ["A", "B"],
              animations: [{ target: "body", fromParagraph: 1 }]
            })
          ])
        ),
      /fromParagraph requires byParagraph/i
    )
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title and Content", {
              body: ["Only one"],
              animations: [{ target: "body", byParagraph: true, fromParagraph: 1 }]
            })
          ])
        ),
      /out of range.*1 paragraph/i
    )
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title and Content", {
              body: ["", "   "],
              animations: [{ target: "body", byParagraph: true }]
            })
          ])
        ),
      /no visible text/i
    )
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title and Content", {
              title: "Unfilled",
              animations: [{ target: "body" }]
            })
          ])
        ),
      /not filled/i
    )
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title Only", {
              title: "Bad shape",
              animations: [{ target: { shape: 0 } }]
            })
          ])
        ),
      /shape index 0 does not exist/i
    )
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title and Content", {
              body: ["A"],
              animations: [{ target: "body", durationMs: 0 }]
            })
          ])
        ),
      /durationMs/i
    )
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title and Content", {
              body: ["A"],
              animations: [{ target: "body", delayMs: -1 }]
            })
          ])
        ),
      /delayMs/i
    )
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title and Content", {
              body: ["A"],
              animations: [{ target: "body", effect: "zoom" as Pptx.AnimationEffect }]
            })
          ])
        ),
      /Unsupported animation effect/i
    )
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title and Content", {
              body: ["A"],
              reveal: "bogus" as Pptx.SlideReveal
            })
          ])
        ),
      /Unsupported slide reveal preset/i
    )
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title and Content", {
              body: [],
              animations: [{ target: "body", byParagraph: true }]
            })
          ])
        ),
      /no visible text/i
    )
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title and Content", {
              body: ["A"],
              animations: [{ target: undefined as unknown as string }]
            })
          ])
        ),
      /Animation target must be/i
    )
    // Same-named layout fallback does not mask layout-independent freeform shape errors
    const altTwoContent = el("p:sldLayout", {
      "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "xmlns:p": "http://schemas.openxmlformats.org/presentationml/2006/main"
    }, [
      el("p:cSld", { name: "Two Content" }, [
        el("p:spTree", {}, [
          el("p:nvGrpSpPr", {}, [el("p:cNvPr", { id: "1", name: "" }), el("p:cNvGrpSpPr"), el("p:nvPr")]),
          el("p:grpSpPr")
        ])
      ])
    ])
    const master2 = el("p:sldMaster", {
      "xmlns:a": "http://schemas.openxmlformats.org/drawingml/2006/main",
      "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "xmlns:p": "http://schemas.openxmlformats.org/presentationml/2006/main"
    }, [
      el("p:cSld", {}, [
        el("p:spTree", {}, [
          el("p:nvGrpSpPr", {}, [el("p:cNvPr", { id: "1", name: "" }), el("p:cNvGrpSpPr"), el("p:nvPr")]),
          el("p:grpSpPr")
        ])
      ])
    ])
    const withAltMaster = Opc.addPart(Pptx.empty.package, "ppt/presentation.xml", {
      path: "ppt/slideMasters/slideMaster2.xml",
      type: "slideMaster",
      contentType: "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
      xml: master2
    })
    const withAltLayout = Opc.addPart(withAltMaster, "ppt/slideMasters/slideMaster2.xml", {
      path: "ppt/slideLayouts/slideLayout98.xml",
      type: "slideLayout",
      contentType: "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
      xml: altTwoContent
    })
    const dupLayoutDeck: Pptx.Presentation = { ...Pptx.empty, package: withAltLayout }
    assert.throws(
      () =>
        dupLayoutDeck.pipe(
          Pptx.append([
            Pptx.slide("Two Content", {
              placeholders: { "Missing Slot": "x" },
              shapes: [Pptx.textBox({ x: 1, y: 1, width: 3, height: 1 }, ["Only one"])],
              animations: [{ target: { shape: 0 }, byParagraph: true, fromParagraph: 1 }]
            })
          ])
        ),
      /fromParagraph \(1\) is out of range/i
    )
    assert.throws(
      () =>
        dupLayoutDeck.pipe(
          Pptx.append([
            Pptx.slide("Two Content", {
              placeholders: { "Missing Slot": "x" },
              shapes: [Pptx.textBox({ x: 1, y: 1, width: 3, height: 1 }, ["Only one"])],
              animations: [{ target: { shape: 0 } }, { target: { shape: 0 } }]
            })
          ])
        ),
      /already animated/i
    )
    // ST_TLTime uint32 overflow (> 4_294_967_295 ms)
    assert.throws(
      () =>
        Pptx.empty.pipe(
          Pptx.append([
            Pptx.slide("Title and Content", {
              body: Arr.makeBy(3600, (i) => `Item ${i}`),
              animations: [{
                target: "body",
                byParagraph: true,
                effect: "fade",
                trigger: "afterPrevious",
                durationMs: 600_000,
                delayMs: 600_000
              }]
            })
          ])
        ),
      /ST_TLTime/i
    )
  })
})
