import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import * as Convert from "../src/Convert.ts"
import * as Document from "../src/Document.ts"
import * as Docx from "../src/Docx.ts"
import * as Epub from "../src/Epub.ts"
import { mathText, parseTex, toTex } from "../src/internal/math.ts"
import { mathmlToTex, texToMathml } from "../src/internal/mathml.ts"
import { ommlToTex, texToOmml } from "../src/internal/omml.ts"
import { child, descendants, el, elements, mapChildren, withChildren } from "../src/internal/xml.ts"
import { readZipFiles } from "../src/internal/zip.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Odt from "../src/Odt.ts"
import * as Opc from "../src/Opc.ts"
import * as Pdf from "../src/Pdf.ts"
import * as Pptx from "../src/Pptx.ts"

const { cell, math, mathBlock, paragraph, table } = Document

type Content = ReadonlyArray<Xml.Element | string>

const m = (name: string, ...content: Content) => el(`m:${name}`, {}, content)
const val = (name: string, value: string) => el(`m:${name}`, { "m:val": value })
const r = (text: string, ...properties: ReadonlyArray<Xml.Element>) =>
  m("r", ...(properties.length === 0 ? [] : [m("rPr", ...properties)]), m("t", text))
const e = (...content: Content) => m("e", ...content)

const word = (...content: Content) => ommlToTex(m("oMath", ...content))

const withoutTex = (element: Xml.Element): Xml.Element =>
  withChildren(
    element,
    Arr.flatMap(
      element.children,
      (node): Content => typeof node === "string" ? [node] : node.name === "annotation" ? [] : [withoutTex(node)]
    )
  )

const samples = [
  "E = mc^2",
  "x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}",
  "\\sqrt[3]{x}",
  "\\sum_{i=1}^n i^2",
  "\\int_0^{\\infty} e^{-x^2}\\,dx",
  "\\lim_{x\\to0} \\frac{\\sin x}{x} = 1",
  "\\left( \\frac{a}{b} \\right)",
  "\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}",
  "\\begin{cases} 1 & x > 0 \\\\ 0 & \\text{otherwise} \\end{cases}",
  "\\begin{aligned} a &= b \\\\ &= c \\end{aligned}",
  "\\hat{x} + \\vec{v} + \\overline{AB}",
  "\\underbrace{a + b}_{n}",
  "\\binom{n}{k}",
  "\\mathbf{F} = m\\mathbf{a}",
  "x \\in \\mathbb{R}",
  "f''(x)"
]

describe("equations", () => {
  describe("in a Word file", () => {
    it("reads sums and integrals with their limits", () => {
      assert.strictEqual(
        word(m(
          "nary",
          m("naryPr", val("chr", "∑"), val("limLoc", "undOvr")),
          m("sub", r("i=1")),
          m("sup", r("n")),
          e(m("sSup", e(r("i")), m("sup", r("2"))))
        )),
        "\\sum_{i=1}^n i^2"
      )
      assert.strictEqual(word(m("nary", m("sub", r("0")), m("sup", r("1")), e(r("x")))), "\\int_0^1 x")
    })

    it("reads brackets, and what is between them, as tall as they need to be", () => {
      assert.strictEqual(word(m("d", e(r("x")))), "(x)")
      assert.strictEqual(
        word(m("d", m("dPr", val("begChr", "["), val("endChr", "]")), e(m("f", m("num", r("1")), m("den", r("2")))))),
        "\\left[ \\frac{1}{2} \\right]"
      )
      const lines = m("eqArr", e(r("1&x>0")), e(r("0&x<0")))
      assert.strictEqual(
        word(m("d", m("dPr", val("begChr", "{"), val("endChr", "")), e(lines))),
        "\\begin{cases} 1 & x > 0 \\\\ 0 & x < 0 \\end{cases}"
      )
    })

    it("reads a matrix in brackets", () => {
      const line = (...cells: ReadonlyArray<string>) => m("mr", ...Arr.map(cells, (text) => e(r(text))))
      assert.strictEqual(
        word(m("d", e(m("m", line("a", "b"), line("c", "d"))))),
        "\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}"
      )
    })

    it("reads function names, and letters with something over them as letters", () => {
      const lim = m("limLow", e(r("lim", val("sty", "p"))), m("lim", r("x→0")))
      assert.strictEqual(word(m("func", m("fName", lim), e(r("x")))), "\\lim_{x\\to0} x")
      assert.strictEqual(word(m("func", m("fName", r("sin", val("sty", "p"))), e(r("x")))), "\\sin x")
      assert.strictEqual(word(m("limUpp", e(r("ab")), m("lim", r("n")))), "\\overset{n}{ab}")
    })

    it("reads a brace, whether it is a character of its own or a limit", () => {
      const brace = m("groupChr", m("groupChrPr", val("chr", "⏟")), e(r("a+b")))
      assert.strictEqual(word(m("limLow", e(brace), m("lim", r("n")))), "\\underbrace{a + b}_n")
      assert.strictEqual(word(m("limLow", e(r("a+b")), m("lim", r("⏟")))), "\\underbrace{a + b}")
    })

    it("reads plain text, styles and primes", () => {
      assert.strictEqual(word(r("if ", m("nor")), r("x")), "\\text{if }x")
      assert.strictEqual(word(r("v", m("nor"), val("sty", "b"))), "\\textbf{v}")
      assert.strictEqual(word(r("R", val("scr", "double-struck"))), "\\mathbb{R}")
      assert.strictEqual(word(r("f″")), "f''")
      assert.strictEqual(word(r("f'(x)")), "f'(x)")
    })

    it.effect("is part of the line it is in, or on its own", () =>
      Effect.gen(function*() {
        const base = Docx.append(Docx.empty, [Docx.paragraph("placeholder")])
        const words = (text: string) => el("w:r", {}, [el("w:t", { "xml:space": "preserve" }, [text])])
        const content = [
          el("w:p", {}, [words("Mass is "), m("oMath", r("E=m")), words(".")]),
          el("w:p", {}, [m("oMathPara", m("oMath", r("a+b")))])
        ]
        const root = mapChildren(
          Opc.getXml(base.package, base.main)!,
          (body) => body.name === "w:body" ? withChildren(body, [...content, child(body, "w:sectPr")!]) : body
        )
        const doc = yield* Docx.encode({ ...base, package: Opc.setXml(base.package, base.main, root) }).pipe(
          Effect.flatMap(Docx.decode)
        )
        assert.deepStrictEqual(Convert.docxToDocument(doc).blocks, [
          paragraph(["Mass is ", math("E = m"), "."]),
          mathBlock("a + b")
        ])
        assert.strictEqual(Docx.plainText(doc), "Mass is E = m.\na + b")
      }))
  })

  describe("in MathML", () => {
    const mathml = (...content: Content) => mathmlToTex(el("math", {}, content))
    const mi = (text: string, attributes = {}) => el("mi", attributes, [text])

    it("reads an accent written with a combining character", () => {
      assert.strictEqual(mathml(el("mover", {}, [mi("x"), el("mo", {}, ["\u0302"])])), "\\hat{x}")
    })

    it("reads the alignment of a table from its cells", () => {
      const mtd = (align: string, text: string) => el("mtd", { style: `text-align: ${align}` }, [mi(text)])
      assert.strictEqual(
        mathml(el("mtable", {}, [el("mtr", {}, [mtd("left", "a"), mtd("right", "b")])])),
        "\\begin{array}{lr} a & b \\end{array}"
      )
    })

    it("prefers the TeX that the page carries", () => {
      const annotation = el("annotation", { encoding: "application/x-tex" }, ["\\alpha + 1"])
      assert.strictEqual(mathml(el("semantics", {}, [mi("a"), annotation])), "\\alpha + 1")
    })
  })

  for (const tex of samples) {
    it(`is the same after Word and MathML: ${tex}`, () => {
      const expected = toTex(parseTex(tex))
      assert.strictEqual(ommlToTex(m("oMath", ...texToOmml(tex))), expected)
      assert.strictEqual(mathmlToTex(withoutTex(texToMathml(tex, true))), expected)
    })
  }

  it("keeps commands that it does not know", () => {
    assert.strictEqual(toTex(parseTex("\\foo{x} + 1")), "\\foo{x} + 1")
  })

  it("reads broken TeX without failing", () => {
    assert.strictEqual(toTex(parseTex("\\frac{a")), "\\frac{a}{}")
    assert.strictEqual(toTex(parseTex("a}^")), "a{}^{}")
  })

  it("is one line of text where nothing else is possible", () => {
    assert.strictEqual(mathText("x^2 + \\frac{a+b}{2} \\leq \\sqrt{y}"), "x² + (a + b)/2 ≤ √y")
  })

  describe("in a document", () => {
    const doc = Document.make([
      paragraph(["Mass is ", math("E = mc^2"), "."]),
      mathBlock("\\frac{a}{b}"),
      table(["Name", "Value"], [["Size", cell([paragraph([math("|x|")])])]])
    ])

    it.effect("are the same after a trip through Word, OpenDocument, HTML and EPUB", () =>
      Effect.gen(function*() {
        const docx = yield* doc.pipe(Convert.documentToDocx, Docx.encode, Effect.flatMap(Docx.decode))
        const odt = yield* doc.pipe(Convert.documentToOdt, Odt.encode, Effect.flatMap(Odt.decode))
        assert.deepStrictEqual(Convert.docxToDocument(docx).blocks, doc.blocks)
        assert.deepStrictEqual(Convert.odtToDocument(odt).blocks, doc.blocks)
        assert.deepStrictEqual(Convert.htmlToDocument(Convert.documentToHtml(doc)).blocks, doc.blocks)
        const epub = yield* doc.pipe(Convert.documentToEpub, Epub.encode, Effect.flatMap(Epub.decode))
        const read = Convert.epubToDocument(epub)
        assert.deepStrictEqual(Arr.filter(read.blocks, (block) => block._tag === "MathBlock"), [doc.blocks[1]])
      }))

    it.effect("mark the chapters of a book that have them, which readers ask for", () =>
      Effect.gen(function*() {
        const plain = Document.make([Document.heading(1, "Plain"), paragraph("No math")])
        const properties = (book: Document.Document) =>
          book.pipe(
            Convert.documentToEpub,
            Epub.encode,
            Effect.flatMap(readZipFiles),
            Effect.map((files) => {
              const opf = Arr.findFirst(Arr.fromIterable(files), ([path]) => path.endsWith(".opf"))
              return opf._tag === "Some" && new TextDecoder().decode(opf.value[1]).includes("properties=\"mathml\"")
            })
          )
        const isMarked = [yield* properties(doc), yield* properties(plain)]
        assert.deepStrictEqual(isMarked, [true, false])
      }))

    it("are between dollar signs in Markdown, also in a table and next to a price", () => {
      const text = doc.pipe(Convert.documentToMarkdown, Markdown.encodeString)
      assert.include(text, "Mass is $E = mc^2$.")
      assert.include(text, "$$\n\\frac{a}{b}\n$$")
      assert.deepStrictEqual(Convert.markdownToDocument(Markdown.decodeString(text)).blocks, doc.blocks)
      const price = Document.make([paragraph(["It costs $5, or ", math("\\text{\\$}x"), "."])])
      const read = price.pipe(Convert.documentToMarkdown, Markdown.encodeString, Markdown.decodeString)
      assert.deepStrictEqual(Convert.markdownToDocument(read).blocks, price.blocks)
    })

    it.effect("are text in a PDF", () =>
      Effect.gen(function*() {
        const pdf = yield* Convert.documentToPdf(Document.make([
          paragraph(["Mass is ", math("E = mc^2"), "."]),
          mathBlock("\\alpha \\leq \\frac{a}{b}")
        ])).pipe(Pdf.encode, Effect.flatMap(Pdf.decode))
        const pages = yield* Pdf.extractText(pdf)
        const text = Arr.join(pages, "\n")
        assert.include(text, "Mass is E = mc2.")
        assert.include(text, "α ≤ a/b")
      }))
  })

  it.effect("are read from slides", () =>
    Effect.gen(function*() {
      const deck = Pptx.empty.pipe(Pptx.append([
        Pptx.slide("Blank", { shapes: [Pptx.textBox({ x: 1, y: 1, width: 4, height: 1 }, ["Mass"])] })
      ]))
      const path = Arr.lastNonEmpty(Pptx.nodes(deck) as Arr.NonEmptyReadonlyArray<Pptx.Node>).path
      const add = (element: Xml.Element): Xml.Element =>
        element.name === "a:p"
          ? withChildren(element, [
            ...elements(element),
            el("a14:m", { "xmlns:a14": "http://schemas.microsoft.com/office/drawing/2010/main" }, [
              m("oMath", ...texToOmml("x^2"))
            ])
          ])
          : mapChildren(element, add)
      const next = { ...deck, package: Opc.setXml(deck.package, path, add(Opc.getXml(deck.package, path)!)) }
      assert.strictEqual(descendants(Opc.getXml(next.package, path)!, "m:oMath").length, 1)
      const read = yield* next.pipe(Pptx.encode, Effect.flatMap(Pptx.decode), Effect.map(Convert.pptxToDocument))
      assert.deepStrictEqual(
        Arr.filter(read.blocks, (block) => block._tag === "Paragraph"),
        [paragraph(["Mass", math("x^2")])]
      )
    }))
})
