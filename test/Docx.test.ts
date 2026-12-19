import { NodeServices } from "@effect/platform-node"
import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Docx from "../src/Docx.ts"
import { childrenNamed, descendants, el, elements } from "../src/internal/xml.ts"
import * as Opc from "../src/Opc.ts"
import { changedParts, fixture } from "./utils.ts"

it.layer(NodeServices.layer)("Docx", (it) => {
  it.effect("rewrites nothing when nothing is edited", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.docx")
      const doc = yield* Docx.decode(bytes)
      const saved = yield* Docx.encode(doc)
      const changed = yield* changedParts(bytes, saved)
      assert.deepStrictEqual(changed, [])
    }))

  it.effect("replaces text across runs, tables and headers, and rewrites only those parts", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.docx")
      const doc = yield* Docx.decode(bytes)
      const edited = doc.pipe(Docx.replaceText("{{name}}", "Ada"))
      const saved = yield* Docx.encode(edited)
      assert.deepStrictEqual(edited.pipe(Docx.nodes, Arr.map((node) => node.text)), [
        "Existing heading",
        "Dear Ada, welcome.",
        "one",
        "Ada\tx"
      ])
      const changed = yield* changedParts(bytes, saved)
      assert.deepStrictEqual(changed, ["word/document.xml", "word/header1.xml"])
    }))

  it.effect("uses the heading style a document already has", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.docx")
      const doc = yield* Docx.decode(bytes)
      const edited = doc.pipe(Docx.append([Docx.heading(1, "More")]))
      const styles = Opc.related(doc.package, doc.main, "styles")[0]!
      assert.strictEqual(Opc.getXml(edited.package, styles), Opc.getXml(doc.package, styles))
    }))

  it("keeps, removes and inserts blocks with flatMap", () => {
    const doc = Docx.empty.pipe(
      Docx.append([Docx.paragraph("a"), Docx.paragraph("b")]),
      Docx.flatMap((node) => node.text === "a" ? [node, Docx.paragraph("new")] : [])
    )
    assert.deepStrictEqual(doc.pipe(Docx.nodes, Arr.map((node) => node.text)), ["a", "new"])
  })

  it.effect("links to a URL once, however often it is used", () =>
    Effect.gen(function*() {
      const url = "https://effect.website/docs"
      const doc = Docx.empty.pipe(Docx.append([
        Docx.paragraph(["See ", Docx.link("the docs", url), " and ", Docx.link("again", url)]),
        Docx.paragraph(Docx.link("down", "#end"))
      ]))
      const reopened = yield* Docx.encode(doc).pipe(Effect.flatMap(Docx.decode))
      assert.deepStrictEqual(reopened.pipe(Docx.nodes, Arr.map((node) => node.text)), [
        "See the docs and again",
        "down"
      ])
      const rels = Opc.getXml(reopened.package, "word/_rels/document.xml.rels")!
      const external = Arr.filter(elements(rels), (rel) => rel.attributes.TargetMode === "External")
      assert.deepStrictEqual(Arr.map(external, (rel) => rel.attributes.Target), [url])
      const links = descendants(Opc.getXml(reopened.package, reopened.main)!, "w:hyperlink")
      const id = external[0]!.attributes.Id
      assert.deepStrictEqual(Arr.map(links, (link) => link.attributes["r:id"] ?? link.attributes["w:anchor"]), [
        id,
        id,
        "end"
      ])
    }))

  it("gives nested and later bookmarks ids of their own", () => {
    const doc = Docx.empty.pipe(
      Docx.append([Docx.bookmark("outer", [Docx.heading(1, "a"), Docx.bookmark("inner", [Docx.paragraph("b")])])]),
      Docx.append([Docx.bookmark("later", [Docx.paragraph("c")])])
    )
    const main = Opc.getXml(doc.package, doc.main)!
    const starts = Arr.map(descendants(main, "w:bookmarkStart"), (node) => node.attributes["w:id"])
    const ends = Arr.map(descendants(main, "w:bookmarkEnd"), (node) => node.attributes["w:id"])
    assert.strictEqual(new Set(starts).size, 3)
    assert.deepStrictEqual(new Set(ends), new Set(starts))
  })

  it("shares one list definition between lists, and restarts numbering", () => {
    const list = Docx.numbered(["a", "b"])
    const doc = Docx.empty.pipe(Docx.append([list, Docx.paragraph("between"), list]))
    const numbering = Opc.getXml(doc.package, "word/numbering.xml")!
    assert.strictEqual(childrenNamed(numbering, "w:abstractNum").length, 1)
    assert.strictEqual(childrenNamed(numbering, "w:num").length, 2)
    assert.strictEqual(descendants(numbering, "w:startOverride").length, 2)
  })

  it("throws for a style that neither the document nor the library has", () => {
    const blocks = [Docx.paragraph(Docx.text("x", { style: "Code" }))]
    assert.throws(() => Docx.append(Docx.empty, blocks), /no character style "Code", only: Hyperlink/)
    assert.throws(() => Docx.setStyle(Docx.empty, "Quote", { basedOn: "Nrmal" }), /no paragraph style "Nrmal"/)
    const doc = Docx.empty.pipe(Docx.setStyle("Code", { type: "character" }), Docx.append(blocks))
    assert.deepStrictEqual(doc.pipe(Docx.nodes, Arr.map((node) => node.text)), ["x"])
  })

  it("bases the styles it adds on Normal, so that they follow its font", () => {
    const doc = Docx.empty.pipe(
      Docx.setStyle("Normal", { font: "Arial" }),
      Docx.append([Docx.title("a"), Docx.heading(2, "b"), Docx.bullets(["c"])])
    )
    const bases = Arr.map(
      descendants(Opc.getXml(doc.package, "word/styles.xml")!, "w:basedOn"),
      (node) => node.attributes["w:val"]
    )
    assert.deepStrictEqual(bases, ["Normal", "Normal", "Normal"])
  })

  it("replaces a style under the id it has", () => {
    const doc = Docx.empty.pipe(
      Docx.setStyle("Quote", { basedOn: "Normal", italic: true }),
      Docx.append([Docx.paragraph("q", { style: "quote" })]),
      Docx.setStyle("Quote", { bold: true })
    )
    const quotes = Arr.filter(
      childrenNamed(Opc.getXml(doc.package, "word/styles.xml")!, "w:style"),
      (style) => style.attributes["w:styleId"] === "Quote"
    )
    assert.strictEqual(quotes.length, 1)
    assert.strictEqual(descendants(quotes[0]!, "w:b").length, 1)
    assert.strictEqual(descendants(quotes[0]!, "w:i").length, 0)
  })

  it("renders paragraph shading, borders, indents and striped tables", () => {
    const doc = Docx.empty.pipe(
      Docx.setStyle("Callout", {
        basedOn: "Normal",
        fill: "ECFDF5",
        indent: { left: 10, right: 10 },
        leftBorder: { color: "10B981", width: 3 },
        bottomBorder: { color: "CBD5E1", width: 0.5 }
      }),
      Docx.append([
        Docx.paragraph("Note", { style: "Callout" }),
        Docx.pageBreak,
        Docx.heading(1, "Next page", { pageBreakBefore: true }),
        Docx.table([["A", "B"], ["1", "2"], ["3", "4"]], {
          header: true,
          headerFill: "0F172A",
          headerColor: "FFFFFF",
          stripeFill: "F8FAFC"
        })
      ])
    )
    const styles = Opc.getXml(doc.package, "word/styles.xml")!
    assert.strictEqual(descendants(styles, "w:shd")[0]?.attributes["w:fill"], "ECFDF5")
    assert.strictEqual(descendants(styles, "w:left")[0]?.attributes["w:color"], "10B981")
    assert.strictEqual(descendants(styles, "w:bottom")[0]?.attributes["w:color"], "CBD5E1")
    const main = Opc.getXml(doc.package, doc.main)!
    assert.strictEqual(descendants(main, "w:pageBreakBefore").length, 1)
    assert.strictEqual(descendants(main, "w:br")[0]?.attributes["w:type"], "page")
    assert.deepStrictEqual(
      Arr.map(descendants(main, "w:shd"), (node) => node.attributes["w:fill"]),
      ["0F172A", "0F172A", "F8FAFC", "F8FAFC"]
    )
  })

  it("embeds PNG images with aspect-ratio height and deduplicates identical bytes", () => {
    // Minimal 2x1 PNG header (dimensions at bytes 16..23)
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
      0x01
    ])
    const doc = Docx.empty.pipe(
      Docx.append([
        Docx.image(png, { width: 100, alt: "Logo" }),
        Docx.title([Docx.image(png, { width: 50 }), " Heading"])
      ])
    )
    const media = Arr.filter(Arr.fromIterable(doc.package.parts.keys()), (path) => path.startsWith("word/media/"))
    assert.deepStrictEqual(media, ["word/media/image1.png"])
    const main = Opc.getXml(doc.package, doc.main)!
    const extents = descendants(main, "wp:extent")
    assert.deepStrictEqual(
      Arr.map(extents, (node) => [node.attributes.cx, node.attributes.cy]),
      [["1270000", "635000"], ["635000", "317500"]]
    )
    assert.throws(() => Docx.append(Docx.empty, [Docx.image(new Uint8Array([1, 2, 3]))]), /Only PNG and JPEG/)
  })

  it.effect("opens .dotx templates and .docm macro files without disturbing vbaProject.bin", () =>
    Effect.gen(function*() {
      const macroBytes = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 1, 2, 3, 4])
      const [withMacro] = Opc.addBinary(Docx.empty.package, Docx.empty.main, {
        prefix: "word/vbaProject",
        extension: "bin",
        type: "vbaProject",
        contentType: "application/vnd.ms-office.vbaProject",
        bytes: macroBytes
      })
      const templatePkg = Opc.setContentType(
        withMacro,
        Docx.empty.main,
        "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"
      )
      const encoded = yield* Opc.encode(templatePkg)
      const doc = yield* Docx.decode(encoded)
      const edited = doc.pipe(Docx.append([Docx.paragraph("Filled")]), Docx.asDocument)
      const saved = yield* Docx.encode(edited)
      const pkg = yield* Opc.decode(saved)
      assert.deepStrictEqual(pkg.parts.get("word/vbaProject1.bin")?.bytes, macroBytes)
      const overrides = descendants(Opc.getXml(pkg, "[Content_Types].xml")!, "Override")
      const mainType = Arr.filter(overrides, (node) => node.attributes.PartName === "/word/document.xml")[0]?.attributes
        .ContentType
      assert.strictEqual(mainType, "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")
    }))

  it.effect("sets and reads headers and footers with page number fields and replaceText", () =>
    Effect.gen(function*() {
      const doc = Docx.empty.pipe(
        Docx.setHeader([Docx.paragraph("Effect Office — {{edition}}", { align: "right" })]),
        Docx.setFooter([
          Docx.paragraph(["Page ", Docx.field("page"), " of ", Docx.field("pages")], { align: "center" })
        ]),
        Docx.append([Docx.title("Report")])
      )
      const bytes = yield* doc.pipe(Docx.replaceText("{{edition}}", "Q4"), Docx.encode)
      const reopened = yield* Docx.decode(bytes)
      assert.strictEqual(Docx.header(reopened), "Effect Office — Q4")
      assert.strictEqual(Docx.footer(reopened), "Page 1 of 1")
      const footerPath = Opc.related(reopened.package, reopened.main, "footer")[0]!
      const fields = descendants(Opc.getXml(reopened.package, footerPath)!, "w:fldSimple")
      assert.deepStrictEqual(
        Arr.map(fields, (f) => f.attributes["w:instr"]),
        [" PAGE ", " NUMPAGES "]
      )
    }))

  it.effect("rejects a file of another format", () =>
    Effect.gen(function*() {
      const bytes = yield* fixture("foreign.xlsx")
      const error = yield* Effect.flip(Docx.decode(bytes))
      assert.strictEqual(error.reason._tag, "Unsupported")
    }))

  it.effect("configures page setup, section breaks, and first-page headers/footers", () =>
    Effect.gen(function*() {
      const doc = Docx.empty.pipe(
        Docx.setPageSetup({
          size: "a4",
          orientation: "landscape",
          margins: { top: 54, right: 36, bottom: 54, left: 36 },
          columns: { count: 2, space: 24 },
          differentFirstPage: true
        }),
        Docx.setFirstHeader([Docx.paragraph("Cover Header")]),
        Docx.setFirstFooter([Docx.paragraph("Cover Footer")]),
        Docx.setHeader([Docx.paragraph("Running Header")]),
        Docx.append([
          Docx.title("Cover"),
          Docx.sectionBreak({ size: "letter", orientation: "portrait" }),
          Docx.paragraph("Landscape two-column body")
        ])
      )
      const reopened = yield* doc.pipe(Docx.encode, Effect.flatMap(Docx.decode))
      const setup = Docx.pageSetup(reopened)
      assert.strictEqual(setup.orientation, "landscape")
      assert.strictEqual(setup.columns?.count, 2)
      assert.strictEqual(setup.columns?.space, 24)
      assert.strictEqual(setup.differentFirstPage, true)
      assert.strictEqual(setup.margins?.top, 54)
      assert.strictEqual(setup.margins?.left, 36)
      assert.strictEqual(Docx.header(reopened), "Running Header")
      assert.strictEqual(Docx.firstHeader(reopened), "Cover Header")
      assert.strictEqual(Docx.firstFooter(reopened), "Cover Footer")
      assert.strictEqual(Docx.footer(reopened), undefined)
      assert.isTrue((setup.size as { width: number; height: number }).width > 800)
      const sectPrs = descendants(Opc.getXml(reopened.package, reopened.main)!, "w:sectPr")
      assert.strictEqual(sectPrs.length, 2)
    }))

  it.effect("renders colSpan/rowSpan tables and edits individual decoded table cells", () =>
    Effect.gen(function*() {
      const doc = Docx.empty.pipe(
        Docx.append([
          Docx.table(
            [
              [Docx.cell("Quarter Summary", {
                colSpan: 3,
                align: "center",
                fill: "0F172A",
                color: "FFFFFF",
                bold: true
              })],
              [
                Docx.cell("North", { rowSpan: 2, vAlign: "center", fill: "F1F5F9" }),
                "Q3",
                Docx.cell("$100k", { align: "right", border: { color: "CBD5E1", width: 1 } })
              ],
              ["Q4", Docx.cell("$140k", { align: "right" })]
            ],
            { widths: [120, 100, 120] }
          )
        ])
      )
      const reopened = yield* doc.pipe(Docx.encode, Effect.flatMap(Docx.decode))
      const tbl = Docx.nodes(reopened)[0]!
      assert.strictEqual(tbl.kind, "Table")
      assert.strictEqual(descendants(tbl.element, "w:gridSpan")[0]?.attributes["w:val"], "3")
      const vMerges = descendants(tbl.element, "w:vMerge")
      assert.strictEqual(vMerges.length, 2)
      assert.strictEqual(vMerges[0]?.attributes["w:val"], "restart")
      assert.strictEqual(vMerges[1]?.attributes["w:val"], undefined)
      assert.deepStrictEqual(Docx.tableRows(tbl), [
        ["Quarter Summary"],
        ["North", "Q3", "$100k"],
        ["", "Q4", "$140k"]
      ])

      const updated = reopened.pipe(
        Docx.flatMap((n) => n.kind === "Table" ? [Docx.setTableCell(n, 2, 2, "$155k")] : [n])
      )
      const reopened2 = yield* updated.pipe(Docx.encode, Effect.flatMap(Docx.decode))
      assert.strictEqual(Docx.tableRows(Docx.nodes(reopened2)[0]!)[2]?.[2], "$155k")
      assert.strictEqual(Docx.tableRows(Docx.nodes(reopened2)[0]!)[1]?.[2], "$100k")
    }))

  it.effect("renders nested lists, headings 4-6, strikethrough/highlight, tab stops, and fields", () =>
    Effect.gen(function*() {
      const doc = Docx.empty.pipe(
        Docx.append([
          Docx.heading(4, "Section 4"),
          Docx.heading(6, "Section 6"),
          Docx.paragraph(
            [
              Docx.text("Deprecated", { strike: true, highlight: "yellow" }),
              "\t",
              Docx.field("date"),
              " ",
              Docx.field("title"),
              " ",
              Docx.field("author"),
              " ",
              Docx.field("toc")
            ],
            {
              indent: { firstLine: 18 },
              tabs: [{ position: 360, align: "right", leader: "dot" }],
              topBorder: { color: "185ABD", width: 1 }
            }
          ),
          Docx.bullets([
            {
              content: "Level 0",
              items: [
                { content: "Level 1", items: ["Level 2"] }
              ]
            }
          ]),
          Docx.numbered([
            { content: "Step 1", items: ["Substep a", "Substep b"] }
          ])
        ])
      )
      const reopened = yield* doc.pipe(Docx.encode, Effect.flatMap(Docx.decode))
      const xml = Opc.getXml(reopened.package, reopened.main)!
      const ilvls = Arr.map(descendants(xml, "w:ilvl"), (el) => el.attributes["w:val"])
      assert.deepStrictEqual(ilvls, ["0", "1", "2", "0", "1", "1"])
      assert.strictEqual(descendants(xml, "w:strike").length, 1)
      assert.strictEqual(descendants(xml, "w:highlight")[0]?.attributes["w:val"], "yellow")
      assert.strictEqual(descendants(xml, "w:tabs").length, 1)
      assert.strictEqual(descendants(xml, "w:fldSimple").length, 4)
    }))

  it.effect("adds and reads footnotes, comments, and tracked changes with acceptTrackedChanges", () =>
    Effect.gen(function*() {
      const doc = Docx.empty.pipe(
        Docx.append([
          Docx.paragraph([
            "Main claim",
            Docx.footnote("Source: internal benchmark 2026."),
            " and ",
            Docx.comment("reviewed clause", "Looks good to legal.", { author: "Ada", date: "2026-05-01T12:00:00Z" }),
            " with ",
            Docx.deleted("old", { author: "Grace" }),
            Docx.inserted("new", { author: "Grace", date: "2026-05-02T09:00:00Z" }),
            " terms."
          ])
        ])
      )
      const reopened = yield* doc.pipe(Docx.encode, Effect.flatMap(Docx.decode))
      assert.deepStrictEqual(Docx.footnotes(reopened), [{ id: 1, text: "Source: internal benchmark 2026." }])
      assert.deepStrictEqual(Docx.comments(reopened), [{
        id: 0,
        author: "Ada",
        date: "2026-05-01T12:00:00Z",
        text: "Looks good to legal."
      }])
      const changes = Docx.trackedChanges(reopened)
      assert.strictEqual(changes.length, 2)
      assert.deepStrictEqual(Arr.map(changes, (c) => [c.kind, c.text]), [
        ["insert", "new"],
        ["delete", "old"]
      ])

      const accepted = Docx.acceptTrackedChanges(reopened)
      assert.deepStrictEqual(Docx.trackedChanges(accepted), [])
      assert.strictEqual(Docx.nodes(accepted)[0]?.text, "Main claim and reviewed clause with new terms.")

      // Structural deletions: w:trPr/w:del drops deleted table rows (and empty tables),
      // and w:pPr/w:rPr/w:del merges paragraphs into the surviving following paragraph.
      const baseStruct = Docx.empty
      const structXml = Opc.getXml(baseStruct.package, baseStruct.main)!
      const structBody = elements(structXml).find((c) => c.name === "w:body")!
      const mkCell = (txt: string) => el("w:tc", {}, [el("w:p", {}, [el("w:r", {}, [el("w:t", {}, [txt])])])])
      const twoRowTbl = el("w:tbl", {}, [
        el("w:tr", {}, [mkCell("keep")]),
        el("w:tr", {}, [
          el("w:trPr", {}, [el("w:del", { "w:id": "10", "w:author": "Alice" })]),
          mkCell("deleted-secret")
        ])
      ])
      const allDelTbl = el("w:tbl", {}, [
        el("w:tr", {}, [
          el("w:trPr", {}, [el("w:del", { "w:id": "11", "w:author": "Alice" })]),
          mkCell("gone")
        ])
      ])
      const sdtSurvivingTbl = el("w:tbl", {}, [
        el("w:tr", {}, [
          el("w:trPr", {}, [el("w:del", { "w:id": "13", "w:author": "Alice" })]),
          mkCell("deleted-direct-row")
        ]),
        el("w:sdt", {}, [
          el("w:sdtContent", {}, [
            el("w:tr", {}, [mkCell("surviving-sdt-row")])
          ])
        ])
      ])
      const mergedP1 = el("w:p", {}, [
        el("w:pPr", {}, [el("w:rPr", {}, [el("w:del", { "w:id": "12", "w:author": "Alice" })])]),
        el("w:r", {}, [el("w:t", {}, ["First "])])
      ])
      const mergedP2 = el("w:p", {}, [
        el("w:pPr", {}, [el("w:pStyle", { "w:val": "Heading1" })]),
        el("w:r", {}, [el("w:t", {}, ["Second"])])
      ])
      const structDoc: Docx.Document = {
        ...baseStruct,
        package: Opc.setXml(baseStruct.package, baseStruct.main, {
          ...structXml,
          children: [
            {
              ...structBody,
              children: [twoRowTbl, allDelTbl, sdtSurvivingTbl, mergedP1, mergedP2, ...structBody.children]
            }
          ]
        })
      }
      const acceptedStruct = Docx.acceptTrackedChanges(structDoc)
      const acceptedStructXml = Opc.getXml(acceptedStruct.package, acceptedStruct.main)!
      assert.strictEqual(descendants(acceptedStructXml, "w:tbl").length, 2)
      assert.strictEqual(descendants(acceptedStructXml, "w:tr").length, 2)
      const acceptedNodes = Docx.nodes(acceptedStruct)
      const firstNode = acceptedNodes[0]!
      assert.strictEqual(firstNode.kind, "Table")
      assert.deepStrictEqual(Docx.tableRows(firstNode), [["keep"]])
      assert.strictEqual(acceptedNodes[1]?.kind, "Table")
      assert.isTrue(acceptedNodes[1]!.text.includes("surviving-sdt-row"))
      assert.strictEqual(acceptedNodes[2]?.kind, "Paragraph")
      assert.strictEqual(descendants(acceptedNodes[2]!.element, "w:pStyle")[0]?.attributes["w:val"], "Heading1")
      assert.strictEqual(acceptedNodes[2]?.text, "First Second")
      const fullText = Arr.join(Arr.map(acceptedNodes, (n) => n.text), "\n")
      assert.isFalse(fullText.includes("deleted-secret"))
      assert.isFalse(fullText.includes("deleted-direct-row"))
      assert.isFalse(fullText.includes("gone"))

      // setTableCell traverses wrapped rows and wrapped cells identically to tableRows
      const wrappedTbl = el("w:tbl", {}, [
        el("w:sdt", {}, [
          el("w:sdtContent", {}, [
            el("w:tr", {}, [
              mkCell("r0c0"),
              el("w:sdt", {}, [el("w:sdtContent", {}, [mkCell("r0c1")])])
            ])
          ])
        ]),
        el("w:tr", {}, [mkCell("r1c0"), mkCell("r1c1")])
      ])
      const wrappedNode: Docx.Node = {
        _tag: "Node",
        kind: "Table",
        style: undefined,
        text: "",
        element: wrappedTbl
      }
      assert.deepStrictEqual(Docx.tableRows(wrappedNode), [["r0c0", "r0c1"], ["r1c0", "r1c1"]])
      const editedRow0 = Docx.setTableCell(wrappedNode, 0, 1, "EDIT0")
      assert.deepStrictEqual(Docx.tableRows(editedRow0), [["r0c0", "EDIT0"], ["r1c0", "r1c1"]])
      assert.strictEqual(descendants(editedRow0.element, "w:sdt").length, 2)
      const editedRow1 = Docx.setTableCell(editedRow0, 1, 0, "EDIT1")
      assert.deepStrictEqual(Docx.tableRows(editedRow1), [["r0c0", "EDIT0"], ["EDIT1", "r1c1"]])

      // Overlapping horizontal + vertical merges clamp colSpan cleanly without dropping cells,
      // and non-finite spans throw cleanly.
      const overlapDoc = Docx.empty.pipe(
        Docx.append([
          Docx.table([
            ["A", Docx.cell("B", { rowSpan: 2 })],
            [Docx.cell("C", { colSpan: 2 }), "D"]
          ])
        ])
      )
      const overlapTbl = Docx.nodes(overlapDoc)[0]!
      assert.deepStrictEqual(Docx.tableRows(overlapTbl), [["A", "B", ""], ["C", "", "D"]])
      assert.throws(() =>
        Docx.empty.pipe(Docx.append([Docx.table([[Docx.cell("Bad", { colSpan: Number.POSITIVE_INFINITY })]])]))
      )
      assert.throws(() => Docx.empty.pipe(Docx.append([Docx.table([[Docx.cell("Huge", { colSpan: 1_000_000_000 })]])])))
      assert.throws(() =>
        Docx.empty.pipe(
          Docx.append([Docx.table([[Docx.cell("Wide", { colSpan: 1024 })], ...Arr.makeBy(1000, () => [])])])
        )
      )
    }))

  it.effect("supports floating anchored images and core document metadata", () =>
    Effect.gen(function*() {
      const png = new Uint8Array([
        0x89,
        0x50,
        0x4e,
        0x47,
        0x0d,
        0x0a,
        0x1a,
        0x0a,
        0,
        0,
        0,
        13,
        0x49,
        0x48,
        0x44,
        0x52,
        0,
        0,
        0,
        2,
        0,
        0,
        0,
        1,
        8,
        2,
        0,
        0,
        0
      ])
      const doc = Docx.empty.pipe(
        Docx.setMetadata({
          title: "Q4 Board Deck",
          author: "Ada Lovelace",
          subject: "Finance",
          keywords: "q4, board",
          description: "Quarterly financial summary"
        }),
        Docx.append([
          Docx.image(png, {
            width: 96,
            alt: "Floating logo",
            floating: { horizontal: "right", vertical: "top", wrap: "square" }
          })
        ])
      )
      const reopened = yield* doc.pipe(Docx.encode, Effect.flatMap(Docx.decode))
      assert.deepStrictEqual(Docx.metadata(reopened), {
        title: "Q4 Board Deck",
        author: "Ada Lovelace",
        subject: "Finance",
        keywords: "q4, board",
        description: "Quarterly financial summary"
      })
      const xml = Opc.getXml(reopened.package, reopened.main)!
      assert.strictEqual(descendants(xml, "wp:anchor").length, 1)
      assert.strictEqual(descendants(xml, "wp:wrapSquare").length, 1)
    }))
})
