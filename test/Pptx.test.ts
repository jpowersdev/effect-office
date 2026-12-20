import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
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
        "Section Header",
        "Two Content",
        "Comparison",
        "Title Only",
        "Blank",
        "Picture with Caption"
      ])
      const comparison = builtIn.find((l) => l.name === "Comparison")!
      assert.deepStrictEqual(comparison.placeholders, ["title", "body", "obj", "body", "obj"])
      assert.deepStrictEqual(
        Arr.map(comparison.slots, (s) => ({ name: s.name, type: s.type, idx: s.idx })),
        [
          { name: "Title", type: "title", idx: undefined },
          { name: "Left Heading", type: "body", idx: 1 },
          { name: "Left Content", type: "obj", idx: 2 },
          { name: "Right Heading", type: "body", idx: 3 },
          { name: "Right Content", type: "obj", idx: 4 }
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
  })
})
