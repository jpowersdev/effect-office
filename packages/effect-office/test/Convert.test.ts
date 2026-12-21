import { assert, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Zip from "effect/encoding/Zip"
import { pipe } from "effect/Function"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import * as fs from "node:fs"
import * as vm from "node:vm"
import * as Convert from "../src/Convert.ts"
import * as Document from "../src/Document.ts"
import * as Docx from "../src/Docx.ts"
import * as Eml from "../src/Eml.ts"
import * as Epub from "../src/Epub.ts"
import { descendants, el } from "../src/internal/xml.ts"
import { writeZipFiles } from "../src/internal/zip.ts"
import * as Markdown from "../src/Markdown.ts"
import * as Odp from "../src/Odp.ts"
import * as Ods from "../src/Ods.ts"
import * as Odt from "../src/Odt.ts"
import { OfficeError } from "../src/OfficeError.ts"
import * as Opc from "../src/Opc.ts"
import * as Pdf from "../src/Pdf.ts"
import * as Pptx from "../src/Pptx.ts"
import * as Xlsx from "../src/Xlsx.ts"

const sampleMarkdown = `# Hello **Effect**

A paragraph with *italic*, \`inline code\`, and a [link](https://effect.website).

> A short callout note.

## Summary

| Name | Status |
| :--- | ---: |
| \`Docx\` | Ready |
| \`Pdf\` | Ready |

\`\`\`ts
const x = 1
\`\`\`

- First item
- Second item

---

1. Step one
2. Step two
`

// 1x1 red PNG
const tinyPng = new Uint8Array([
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
  0x01,
  0x00,
  0x00,
  0x00,
  0x01,
  0x08,
  0x02,
  0x00,
  0x00,
  0x00,
  0x90,
  0x77,
  0x53,
  0xde,
  0x00,
  0x00,
  0x00,
  0x0c,
  0x49,
  0x44,
  0x41,
  0x54,
  0x78,
  0x9c,
  0x63,
  0xf8,
  0xcf,
  0xc0,
  0x00,
  0x00,
  0x03,
  0x01,
  0x01,
  0x00,
  0xc9,
  0xfe,
  0x92,
  0xef,
  0x00,
  0x00,
  0x00,
  0x00,
  0x49,
  0x45,
  0x4e,
  0x44,
  0xae,
  0x42,
  0x60,
  0x82
])

const tinyPngDataUrl = `data:image/png;base64,${Buffer.from(tinyPng).toString("base64")}`

it.effect("converts Markdown to Docx, Pdf, and escaped HTML", () =>
  Effect.gen(function*() {
    const doc = Markdown.decodeString(sampleMarkdown)

    const docxBytes = yield* doc.pipe(Convert.markdownToDocx, Docx.encode)
    const reopenedDocx = yield* Docx.decode(docxBytes)
    const docxTexts = reopenedDocx.pipe(Docx.nodes, Arr.map((n) => n.text))
    assert.include(docxTexts, "Hello Effect")
    assert.include(docxTexts, "A short callout note.")

    const pdfBytes = yield* doc.pipe(Convert.markdownToPdf, Pdf.encode)
    const reopenedPdf = yield* Pdf.decode(pdfBytes)
    assert.strictEqual(Pdf.pages(reopenedPdf).length, 1)
    assert.strictEqual(reopenedPdf.metadata.title, "Hello Effect")

    const html = doc.pipe(Convert.markdownToHtml)
    assert.include(doc.pipe(Convert.markdownToHtml({ styled: true })), "style=")
    assert.include(html, "<h1>Hello <strong>Effect</strong></h1>")
    assert.include(
      html,
      "<p>A paragraph with <em>italic</em>, <code>inline code</code>, and a <a href=\"https://effect.website\">link</a>.</p>"
    )

    // GFM strikethrough and task lists round-trip cleanly between Markdown and HTML
    const gfm = Markdown.decodeString("Keep ~~old~~:\n\n- [x] Shipped\n- [ ] Next\n")
    const gfmHtml = Convert.markdownToHtml(gfm)
    assert.include(gfmHtml, "<del>old</del>")
    assert.include(gfmHtml, "<input type=\"checkbox\" checked disabled> Shipped")
    assert.include(gfmHtml, "<input type=\"checkbox\" disabled> Next")
    assert.strictEqual(Markdown.encodeString(Convert.htmlToMarkdown(gfmHtml)), Markdown.encodeString(gfm))
    assert.include(html, "<blockquote>\n<p>A short callout note.</p>\n</blockquote>")
    assert.include(html, "<th style=\"text-align:left\">Name</th><th style=\"text-align:right\">Status</th>")
    assert.include(html, "<pre><code class=\"language-ts\">const x = 1</code></pre>")
    assert.include(html, "<ul>\n<li>First item</li>\n<li>Second item</li>\n</ul>")
    assert.include(html, "<hr>")
    assert.include(html, "<ol>\n<li>Step one</li>\n<li>Step two</li>\n</ol>")
  }))

it.effect("converts Docx to Markdown, HTML, and Pdf", () =>
  Effect.gen(function*() {
    const sourceDocx = Docx.empty.pipe(
      Docx.setStyle("Code", { type: "character", font: "Courier New", size: 9 }),
      Docx.setStyle("Code Block", { basedOn: "Normal", font: "Courier New", size: 9 }),
      Docx.setStyle("Callout", { basedOn: "Normal", italic: true }),
      Docx.append([
        Docx.title("Effect Guide"),
        Docx.paragraph([
          "Read ",
          Docx.text("typed", { bold: true }),
          " and ",
          Docx.text("composable", { italic: true }),
          " ",
          Docx.text("Effect.gen", { style: "Code" }),
          " at ",
          Docx.link("effect.website", "https://effect.website"),
          "."
        ]),
        Docx.paragraph("A concise callout.", { style: "Callout" }),
        Docx.heading(1, "Modules"),
        Docx.bullets(["Docx", "Pdf"]),
        Docx.numbered(["Decode", "Transform"]),
        Docx.table([["Name", "Kind"], ["Docx", "Word"], ["Pdf", "Layout"]], { header: true }),
        Docx.paragraph("const n = 42", { style: "Code Block" }),
        Docx.image(tinyPng, { width: 24, alt: "Red dot" }),
        Docx.paragraph("", { bottomBorder: { color: "CBD5E1", width: 0.75 } })
      ])
    )

    const bytes = yield* Docx.encode(sourceDocx)
    const reopened = yield* Docx.decode(bytes)

    const md = Convert.docxToMarkdown(reopened)
    const mdText = Markdown.encodeString(md)
    assert.include(mdText, "# Effect Guide")
    assert.include(mdText, "**typed**")
    assert.include(mdText, "*composable*")
    assert.include(mdText, "`Effect.gen`")
    assert.include(mdText, "[effect.website](https://effect.website)")
    assert.include(mdText, "> A concise callout.")
    assert.include(mdText, "# Modules")
    assert.include(mdText, "- Docx\n- Pdf")
    assert.include(mdText, "1. Decode\n2. Transform")
    assert.include(mdText, "| Name")
    assert.include(mdText, "```\nconst n = 42\n```")
    assert.include(mdText, "![Red dot](word/media/image1.png)")
    assert.include(mdText, "---")

    const html = Convert.docxToHtml(reopened)
    assert.include(html, "<h1>Effect Guide</h1>")
    assert.include(html, "<strong>typed</strong>")
    assert.include(html, "<a href=\"https://effect.website\">effect.website</a>")
    assert.include(html, "<blockquote>\n<p>A concise callout.</p>\n</blockquote>")
    assert.include(html, "<img src=\"word/media/image1.png\" alt=\"Red dot\">")

    const pdfBytes = yield* reopened.pipe(Convert.docxToPdf, Pdf.encode)
    const pdf = yield* Pdf.decode(pdfBytes)
    assert.strictEqual(Pdf.pages(pdf).length, 1)
    assert.strictEqual(pdf.metadata.title, "Effect Guide")
  }))

it.effect("converts semantic HTML to Markdown, Docx, and Pdf while stripping scripts and styles", () =>
  Effect.gen(function*() {
    const html = `<!doctype html>
<html>
<head>
  <title>Release Notes</title>
  <style>body { color: red; }</style>
  <script>alert("xss")</script>
</head>
<body>
  <div class="wrapper">
    <h1>Effect &amp; Friends</h1>
    <p>Hi <b>Ada</b> &mdash; see <i>docs</i>, <del>old</del>, <code>Effect.run</code>, and <a href="https://effect.website">home</a>.</p>
    <blockquote><p>Untouched parts stay verbatim.</p></blockquote>
    <ul>
      <li>Top item<ul><li>Nested item</li></ul></li>
      <li>Second item</li>
    </ul>
    <table>
      <thead><tr><th style="text-align:left">Format</th><th style="text-align:right">Status</th></tr></thead>
      <tbody><tr><td><code>Html</code></td><td>Ready</td></tr></tbody>
    </table>
    <pre><code class="language-ts">const x = 1 &lt; 2</code></pre>
    <p><img src="${tinyPngDataUrl}" alt="Mark"></p>
    <hr>
  </div>
</body>
</html>`

    const md = Convert.htmlToMarkdown(html)
    const mdText = Markdown.encodeString(md)
    assert.notInclude(mdText, "alert")
    assert.notInclude(mdText, "color: red")
    assert.include(mdText, "# Effect & Friends")
    assert.include(mdText, "**Ada** \u2014 see *docs*")
    assert.include(mdText, "`Effect.run`")
    assert.include(mdText, "[home](https://effect.website)")
    assert.include(mdText, "> Untouched parts stay verbatim.")
    assert.include(mdText, "- Top item")
    assert.include(mdText, "-   Nested item")
    assert.include(mdText, "```ts\nconst x = 1 < 2\n```")
    assert.include(mdText, "---")

    const docxBytes = yield* Convert.htmlToDocx(html).pipe(Docx.encode)
    const reopenedDocx = yield* Docx.decode(docxBytes)
    const texts = reopenedDocx.pipe(Docx.nodes, Arr.map((n) => n.text))
    assert.include(texts, "Effect & Friends")
    assert.include(texts, "Untouched parts stay verbatim.")
    assert.strictEqual(Docx.metadata(reopenedDocx).title, "Release Notes")
    const roundTrippedHtml = Convert.docxToHtml(reopenedDocx)
    assert.include(roundTrippedHtml, "<del>old</del>")
    assert.include(roundTrippedHtml, "<ul>\n<li>Nested item</li>\n</ul>")

    const pdfBytes = yield* Convert.htmlToPdf(html).pipe(Pdf.encode)
    const reopenedPdf = yield* Pdf.decode(pdfBytes)
    assert.strictEqual(Pdf.pages(reopenedPdf).length, 1)
    assert.strictEqual(reopenedPdf.metadata.title, "Release Notes")
  }))

it.effect("escapes HTML in Convert.markdownToHtml and round-trips through Eml", () =>
  Effect.gen(function*() {
    const body = Markdown.decodeString(
      "Hi **Ada & Grace**, see `<script>` and ![logo \"1\"](https://example.com/a?x=1&y=2).\n"
    )
    const html = Convert.markdownToHtml(body)
    assert.strictEqual(
      html,
      "<p>Hi <strong>Ada &amp; Grace</strong>, see <code>&lt;script&gt;</code> and <img src=\"https://example.com/a?x=1&amp;y=2\" alt=\"logo &quot;1&quot;\">.</p>"
    )

    const bytes = yield* Eml.make({
      from: "events@effect.website",
      to: "ada@example.com",
      subject: "Invite",
      text: Markdown.encodeString(body),
      html
    }).pipe(Eml.encode)
    const reopened = yield* Eml.decode(bytes)
    assert.strictEqual(Eml.html(reopened), html)

    const roundTripped = Convert.htmlToMarkdown(Eml.html(reopened) ?? "")
    assert.include(Markdown.encodeString(roundTripped), "Ada & Grace")

    // Styled HTML table cells escape theme CSS to prevent attribute injection
    const styledTblHtml = Convert.markdownToHtml(Markdown.decodeString("| A | B |\n| --- | --- |\n| 1 | 2 |\n"), {
      styled: true,
      theme: { borderColor: "red\" data-test=\"changed" }
    })
    assert.include(styledTblHtml, "<th style=")
    assert.notInclude(styledTblHtml, "data-test=\"changed\"")
    assert.include(styledTblHtml, "&quot; data-test=&quot;changed")
  }))

it.effect("converts examples/why-effect.docx cleanly to Markdown and HTML", () =>
  Effect.gen(function*() {
    const bytes = fs.readFileSync(`${import.meta.dirname}/../../../examples/why-effect.docx`)
    const doc = yield* Docx.decode(new Uint8Array(bytes))
    const md = doc.pipe(Convert.docxToMarkdown, Markdown.encodeString)
    const html = Convert.docxToHtml(doc)
    assert.include(md, "Why Effect")
    assert.include(md, "https://effect.website")
    assert.include(html, "<table>")
    assert.include(html, "<a href=\"https://effect.website\">")
  }))

it.effect("appends Markdown and HTML onto an existing Docx template without clobbering styles", () =>
  Effect.gen(function*() {
    const template = Docx.empty.pipe(
      Docx.setStyle("Normal", { font: "Georgia", size: 12, color: "111111" }),
      Docx.setStyle("Title", { basedOn: "Normal", size: 26, bold: true, color: "7C3AED" }),
      Docx.append([Docx.paragraph("Cover header")])
    )
    const md = Markdown.decodeString("# Branded Report\n\nBody with `code`.\n")
    const filled = template.pipe(
      Convert.appendMarkdownToDocx(md),
      Convert.appendHtmlToDocx("<p>Closing <strong>note</strong>.</p>")
    )
    const bytes = yield* Docx.encode(filled)
    const reopened = yield* Docx.decode(bytes)
    const texts = reopened.pipe(Docx.nodes, Arr.map((n) => n.text))
    assert.include(texts, "Cover header")
    assert.include(texts, "Branded Report")
    assert.include(texts, "Body with code.")
    assert.include(texts, "Closing note.")
  }))

it.effect("extracts Pptx slides and Xlsx sheets to Markdown and styled/standalone HTML", () =>
  Effect.gen(function*() {
    const pptxBytes = fs.readFileSync(`${import.meta.dirname}/../../../examples/effect-ui.pptx`)
    const deck = yield* Pptx.decode(new Uint8Array(pptxBytes))
    const deckMd = deck.pipe(Convert.pptxToMarkdown, Markdown.encodeString)
    assert.include(deckMd, "effect/ui")
    assert.include(deckMd, "---")
    const deckHtml = Convert.pptxToHtml(deck, { standalone: true, styled: true })
    assert.include(deckHtml, "<!doctype html>")
    assert.include(deckHtml, "font-family:")
    assert.include(deckHtml, "<hr")

    const xlsxBytes = fs.readFileSync(`${import.meta.dirname}/../../../examples/fibers.xlsx`)
    const wb = yield* Xlsx.decode(new Uint8Array(xlsxBytes))
    const sheetMd = wb.pipe(Convert.xlsxSheetToMarkdown("Fibers"), Markdown.encodeString)
    assert.include(sheetMd, "| Service")
    assert.include(sheetMd, "----:")
    const sheetHtml = wb.pipe(Convert.xlsxSheetToHtml("Fibers", { styled: true }))
    assert.include(sheetHtml, "<table style=")
    assert.include(sheetHtml, "text-align:right;")
  }))

it.effect("flows YAML frontmatter metadata into Pdf, Epub, and standalone HTML, and converts CSV tables", () =>
  Effect.gen(function*() {
    const md = Markdown.decodeString("---\ntitle: Annual Report\nauthor: Ada Lovelace\n---\n\nHello world.\n")
    const pdf = Convert.markdownToPdf(md)
    assert.strictEqual(pdf.metadata.title, "Annual Report")
    assert.strictEqual(pdf.metadata.author, "Ada Lovelace")

    const epub = Convert.markdownToEpub(md)
    assert.strictEqual(epub.metadata.title, "Annual Report")
    assert.strictEqual(epub.metadata.author, "Ada Lovelace")

    const html = Convert.markdownToHtml(md, { standalone: true })
    assert.include(html, "<title>Annual Report</title>")

    const docx = Convert.markdownToDocx(md)
    assert.strictEqual(Docx.metadata(docx).title, "Annual Report")
    assert.strictEqual(Docx.metadata(docx).author, "Ada Lovelace")

    const csv = "Module,Tests\nDocx,15\nPdf,6\n"
    const csvMd = yield* Convert.csvToMarkdown(csv)
    const csvMdText = Markdown.encodeString(csvMd)
    assert.include(csvMdText, "| Module | Tests |")
    assert.include(csvMdText, "----:")
    const csvHtml = yield* Convert.csvToHtml(csv, { styled: true })
    assert.include(csvHtml, "text-align:right;")
  }))

it("annotates built Convert exports with /*#__PURE__*/ via babel-plugin-annotate-pure-calls", () => {
  const pkg = JSON.parse(fs.readFileSync(`${import.meta.dirname}/../package.json`, "utf8")) as {
    readonly scripts?: { readonly build?: string }
  }
  assert.include(pkg.scripts?.build ?? "", "annotate-pure-calls")
  const distPath = `${import.meta.dirname}/../dist/Convert.js`
  if (fs.existsSync(distPath)) {
    const built = fs.readFileSync(distPath, "utf8")
    const unannotated = built.match(/=\s*dual\(/g) ?? []
    assert.deepStrictEqual(unannotated, [])
    assert.include(built, "/*#__PURE__*/dual(")
  }
})

it.effect("supports custom HtmlTheme tokens, odpToMarkdown/Html, odtToPdf, and epubToPdf", () =>
  Effect.gen(function*() {
    const md = Markdown.decodeString("# Branded\n\nSee [docs](https://effect.website) and `code`.\n")
    const themed = Convert.markdownToHtml(md, {
      theme: {
        accentColor: "#7c3aed",
        headingColor: "#111827",
        backgroundColor: "#fafafa"
      }
    })
    assert.include(themed, "color:#7c3aed;")
    assert.include(themed, "color:#111827;")
    assert.include(themed, "background:#fafafa;")

    const deck = Odp.empty.pipe(
      Odp.append([
        Odp.slide({
          title: "Intro",
          body: ["First bullet"],
          notes: "Speaker tip",
          shapes: [Odp.table({ x: 1, y: 8, width: 18, height: 5 }, [["Metric", "Value"], ["Latency", "12ms"]])]
        }),
        Odp.slide({ title: "Next", body: ["Second bullet"] })
      ])
    )
    const deckMd = deck.pipe(Convert.odpToMarkdown, Markdown.encodeString)
    assert.include(deckMd, "## Intro")
    assert.include(deckMd, "| Metric  | Value |")
    assert.include(deckMd, "| Latency | 12ms  |")
    assert.include(deckMd, "> Speaker tip")
    assert.include(deckMd, "---")
    const deckHtml = Convert.odpToHtml(deck)
    assert.include(deckHtml, "<blockquote>")
    assert.include(deckHtml, "<table>")

    // Data-last dual forms for csvToMarkdown / csvToHtml and escaped HtmlTheme quotes
    const pipedCsvHtml = yield* pipe("A;B\n1;2\n", Convert.csvToHtml({ delimiter: ";", styled: true }))
    assert.include(pipedCsvHtml, "<table style=")
    const pipedCsvMd = yield* pipe("A;B\n1;2\n", Convert.csvToMarkdown({ delimiter: ";" }))
    assert.include(Markdown.encodeString(pipedCsvMd), "| A   | B   |")
    const quotedTheme = Convert.markdownToHtml(md, {
      theme: { fontFamily: "\"Inter\", sans-serif" }
    })
    assert.include(quotedTheme, "&quot;Inter&quot;")

    // Executable URL schemes in reference links / images are stripped in HTML output while safe URLs (including cid:) stay
    const unsafeMd = Markdown.decodeString(
      "See [click][x], [ok][y], ![bad](data:text/html,<script>alert(1)</script>), ![cid](cid:logo123), and ![dot](" +
        tinyPngDataUrl +
        ").\n\n[x]: javascript:void(0)\n[y]: https://effect.website\n"
    )
    const safeHtml = Convert.markdownToHtml(unsafeMd)
    assert.notInclude(safeHtml, "javascript:")
    assert.notInclude(safeHtml, "data:text/html")
    assert.include(safeHtml, "<a>click</a>")
    assert.include(safeHtml, "<a href=\"https://effect.website\">ok</a>")
    assert.include(safeHtml, "<img src=\"cid:logo123\" alt=\"cid\">")
    assert.include(safeHtml, `src="${tinyPngDataUrl}"`)

    // LibreOffice-style nested text:list > text:list-item > text:p inside ODP slides survives conversion
    const loOdpBytes = yield* Odp.empty.pipe(
      Odp.append([Odp.slide({ title: "LO Deck", body: ["Direct"] })]),
      Odp.encode
    )
    const loDeck = yield* Odp.decode(loOdpBytes)
    const loContentPart = loDeck.pkg.parts.get("content.xml")!
    const loXml = loContentPart.xml!
    const patchLoList = (node: typeof loXml): typeof loXml =>
      node.name === "draw:text-box" && JSON.stringify(node).includes("Direct")
        ? {
          ...node,
          children: [el("text:list", {}, [el("text:list-item", {}, [el("text:p", {}, ["Nested LO Bullet"])])])]
        }
        : { ...node, children: node.children.map((c) => typeof c === "string" ? c : patchLoList(c)) }
    const patchedParts = new Map(loDeck.pkg.parts)
    patchedParts.set("content.xml", { ...loContentPart, xml: patchLoList(loXml) })
    const loDeckPatched: Odp.Presentation = { ...loDeck, pkg: { ...loDeck.pkg, parts: patchedParts } }
    assert.include(loDeckPatched.pipe(Convert.odpToMarkdown, Markdown.encodeString), "Nested LO Bullet")
    assert.include(Convert.odpToHtml(loDeckPatched), "Nested LO Bullet")

    const odtDoc = Odt.empty.pipe(Odt.append([Odt.heading(1, "ODT PDF"), Odt.paragraph("Hello PDF")]))
    const odtPdf = yield* odtDoc.pipe(Convert.odtToPdf, Pdf.encode)
    const decodedOdtPdf = yield* Pdf.decode(odtPdf)
    const odtText = yield* Pdf.extractText(decodedOdtPdf)
    assert.include(Arr.join(odtText, "\n"), "ODT PDF")

    const epubBook = Epub.empty.pipe(
      Epub.append([
        Epub.chapter("Ch 1", "<h1>Book PDF</h1><p>Content</p>", "ch-1", [
          Epub.chapter("Sec 1.1", "<h2>Nested Section</h2><p>Child content</p>", "sec-1")
        ])
      ])
    )
    const epubMd = epubBook.pipe(Convert.epubToMarkdown, Markdown.encodeString)
    assert.include(epubMd, "Nested Section")
    const epubPdf = yield* epubBook.pipe(Convert.epubToPdf, Pdf.encode)
    const decodedEpubPdf = yield* Pdf.decode(epubPdf)
    const epubText = yield* Pdf.extractText(decodedEpubPdf)
    assert.include(Arr.join(epubText, "\n"), "Book PDF")
    assert.include(Arr.join(epubText, "\n"), "Nested Section")

    const nestedOdt = Odt.empty.pipe(
      Odt.setMetadata({ title: "Nested ODT" }),
      Odt.append([Odt.bullets([{ text: "Parent", items: ["Child A", "Child B"] }])])
    )
    const nestedOdtHtml = Convert.odtToHtml(nestedOdt, { standalone: true })
    assert.include(nestedOdtHtml, "<title>Nested ODT</title>")
    assert.include(nestedOdtHtml, "<p>Parent</p>")
    assert.include(nestedOdtHtml, "<ul>\n<li>Child A</li>")

    // ODT and ODP grouped table rows (table:table-row-group) survive text extraction and conversion
    const groupedOdtBase = Odt.empty.pipe(Odt.append([Odt.table([["H"], ["Body"]], { header: true })]))
    const groupedOdtPart = groupedOdtBase.pkg.parts.get("content.xml")!
    const groupedOdtXml = groupedOdtPart.xml!
    const wrapRowInGroup = (node: typeof groupedOdtXml): typeof groupedOdtXml =>
      node.name === "table:table"
        ? {
          ...node,
          children: node.children.map((c) =>
            typeof c !== "string" && c.name === "table:table-row" ? el("table:table-row-group", {}, [c]) : c
          )
        }
        : { ...node, children: node.children.map((c) => typeof c === "string" ? c : wrapRowInGroup(c)) }
    const groupedOdt: Odt.Document = {
      ...groupedOdtBase,
      pkg: {
        ...groupedOdtBase.pkg,
        parts: new Map([...groupedOdtBase.pkg.parts, ["content.xml", {
          ...groupedOdtPart,
          xml: wrapRowInGroup(groupedOdtXml)
        }]])
      }
    }
    assert.include(Odt.nodes(groupedOdt)[0]!.text, "Body")
    assert.include(groupedOdt.pipe(Convert.odtToMarkdown, Markdown.encodeString), "Body")
    assert.include(Convert.odtToHtml(groupedOdt), "<td>Body</td>")

    const groupedOdpBase = Odp.empty.pipe(
      Odp.append([Odp.slide({ shapes: [Odp.table({ x: 1, y: 1, width: 10, height: 4 }, [["H"], ["SlideBody"]])] })])
    )
    const groupedOdpPart = groupedOdpBase.pkg.parts.get("content.xml")!
    const groupedOdpXml = groupedOdpPart.xml!
    const groupedOdp: Odp.Presentation = {
      ...groupedOdpBase,
      pkg: {
        ...groupedOdpBase.pkg,
        parts: new Map([...groupedOdpBase.pkg.parts, ["content.xml", {
          ...groupedOdpPart,
          xml: wrapRowInGroup(groupedOdpXml)
        }]])
      }
    }
    assert.include(groupedOdp.pipe(Convert.odpToMarkdown, Markdown.encodeString), "SlideBody")

    // ODT table extraction expands repeated rows & >64 repeated columns and fails cleanly on repeat bombs
    const repeatOdtBase = Odt.empty.pipe(Odt.append([Odt.table([["H"], ["Body"]], { header: true })]))
    const repeatOdtPart = repeatOdtBase.pkg.parts.get("content.xml")!
    const repeatOdtXml = repeatOdtPart.xml!
    const addRowRepeat = (node: typeof repeatOdtXml, count: string): typeof repeatOdtXml =>
      node.name === "table:table"
        ? {
          ...node,
          children: node.children.map((c) =>
            typeof c !== "string" && c.name === "table:table-row"
              ? { ...c, attributes: { ...c.attributes, "table:number-rows-repeated": count } }
              : c
          )
        }
        : { ...node, children: node.children.map((c) => typeof c === "string" ? c : addRowRepeat(c, count)) }
    const repeatOdt: Odt.Document = {
      ...repeatOdtBase,
      pkg: {
        ...repeatOdtBase.pkg,
        parts: new Map([...repeatOdtBase.pkg.parts, ["content.xml", {
          ...repeatOdtPart,
          xml: addRowRepeat(repeatOdtXml, "3")
        }]])
      }
    }
    assert.strictEqual(Odt.nodes(repeatOdt)[0]!.text, "H\nBody\nBody\nBody")
    assert.strictEqual(Convert.odtToHtml(repeatOdt).match(/<td>Body<\/td>/g)?.length, 3)
    const bombOdt: Odt.Document = {
      ...repeatOdtBase,
      pkg: {
        ...repeatOdtBase.pkg,
        parts: new Map([...repeatOdtBase.pkg.parts, ["content.xml", {
          ...repeatOdtPart,
          xml: addRowRepeat(repeatOdtXml, "1000000")
        }]])
      }
    }
    assert.throws(() => Odt.nodes(bombOdt))
    assert.throws(() => Convert.odtToHtml(bombOdt))

    // Sparse ODS rectangular conversion enforces cell budget before allocating
    const sparseConvXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:spreadsheet><table:table table:name=\"WideSparse\">",
      "<table:table-row table:number-rows-repeated=\"99999\"><table:table-cell/></table:table-row>",
      "<table:table-row><table:table-cell table:number-columns-repeated=\"16383\"/><table:table-cell office:value-type=\"float\" office:value=\"1\"><text:p>1</text:p></table:table-cell></table:table-row>",
      "</table:table></office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const sparseConvWb = yield* Ods.empty.pipe(
      Ods.addSheet("WideSparse", [[1]]),
      Ods.encode,
      Effect.flatMap(Ods.decode),
      Effect.flatMap((decoded) =>
        Ods.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", { bytes: new TextEncoder().encode(sparseConvXml) }]])
          }
        })
      ),
      Effect.flatMap(Ods.decode)
    )
    assert.strictEqual(Ods.rows(sparseConvWb, "WideSparse").length, 100_000)
    assert.throws(() => Convert.odsSheetToHtml(sparseConvWb, "WideSparse"))
    assert.throws(() => Convert.odsSheetToMarkdown(sparseConvWb, "WideSparse"))

    // Oversized CSV conversions fail in the typed error channel with OfficeError (not a defect)
    const oversizedCsv = `${"x,".repeat(999)}x${"\nx".repeat(500)}`
    const csvHtmlResult = yield* Effect.result(Convert.csvToHtml(oversizedCsv))
    assert.isTrue(Result.isFailure(csvHtmlResult))
    if (Result.isFailure(csvHtmlResult)) {
      assert.isTrue(Schema.is(OfficeError)(csvHtmlResult.failure))
    }
    const csvMdResult = yield* Effect.result(Convert.csvToMarkdown(oversizedCsv))
    assert.isTrue(Result.isFailure(csvMdResult))
    if (Result.isFailure(csvMdResult)) {
      assert.isTrue(Schema.is(OfficeError)(csvMdResult.failure))
    }

    // ODT expanded-text budget rejects 6,000-char cell repeated 100,000 times with Unsupported instead of RangeError
    const bigTextOdtBase = Odt.empty.pipe(Odt.append([Odt.table([["H"], ["a".repeat(6000)]], { header: true })]))
    const bigTextOdtPart = bigTextOdtBase.pkg.parts.get("content.xml")!
    const bigTextOdt: Odt.Document = {
      ...bigTextOdtBase,
      pkg: {
        ...bigTextOdtBase.pkg,
        parts: new Map([...bigTextOdtBase.pkg.parts, ["content.xml", {
          ...bigTextOdtPart,
          xml: addRowRepeat(bigTextOdtPart.xml!, "100000")
        }]])
      }
    }
    assert.throws(() => Odt.nodes(bigTextOdt))
    assert.throws(() => Convert.odtToHtml(bigTextOdt))

    // ODT conversion enforces a cumulative rectangular cell budget across multiple tables
    const multiRectOdtXml = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">",
      "<office:body><office:text>",
      ...Arr.makeBy(
        2,
        () =>
          "<table:table><table:table-row><table:table-cell table:number-columns-repeated=\"600\"><text:p>h</text:p></table:table-cell></table:table-row><table:table-row table:number-rows-repeated=\"499\"><table:table-cell><text:p>x</text:p></table:table-cell></table:table-row></table:table>"
      ),
      "</office:text></office:body></office:document-content>"
    ].join("")
    const multiRectOdt = yield* Odt.empty.pipe(
      Odt.encode,
      Effect.flatMap(Odt.decode),
      Effect.flatMap((decoded) =>
        Odt.encode({
          ...decoded,
          pkg: {
            ...decoded.pkg,
            parts: new Map([...decoded.pkg.parts, ["content.xml", {
              bytes: new TextEncoder().encode(multiRectOdtXml)
            }]])
          }
        })
      ),
      Effect.flatMap(Odt.decode)
    )
    assert.throws(() => Convert.odtToMarkdown(multiRectOdt))

    // Markdown table serialization falls back to compact GFM instead of amplifying a single wide cell across all rows
    const wideMdWb = Ods.empty.pipe(
      Ods.addSheet("WideMd", [[`a${" ".repeat(10_000)}z`], ...Arr.makeBy(1000, () => ["x"])])
    )
    const wideMdOut = wideMdWb.pipe(Convert.odsSheetToMarkdown("WideMd"), Markdown.encodeString)
    assert.isBelow(wideMdOut.length, 50_000)
    assert.include(wideMdOut, "| --- |\n| x |")

    // Compact Markdown table preserves short body rows without quadratic expansion
    const sparseWideMdInput = `${"|h".repeat(1000)}|\n${"|---".repeat(1000)}|\n${"|x|\n".repeat(1000)}`
    const sparseWideMdOut = Markdown.encodeString(Markdown.decodeString(sparseWideMdInput))
    assert.isBelow(sparseWideMdOut.length, 50_000)

    // HTML-to-DOCX and HTML-to-ODT preserve multi-paragraph list items and blocks following nested lists in source order
    const richListHtml = "<ul><li><p>alpha</p><p>beta</p><ul><li>gamma</li></ul><p>delta</p></li></ul>"
    const richListDocx = Convert.htmlToDocx(richListHtml)
    assert.deepStrictEqual(
      richListDocx.pipe(Docx.nodes, Arr.map((n) => n.text)),
      ["alpha", "beta", "gamma", "delta"]
    )
    const richListOdt = Convert.htmlToMarkdown(richListHtml).pipe(Convert.markdownToOdt)
    const richListOdtText = richListOdt.pipe(Odt.nodes, Arr.map((n) => n.text), Arr.join("\n"))
    assert.include(richListOdtText, "alpha")
    assert.include(richListOdtText, "beta")
    assert.include(richListOdtText, "gamma")
    assert.include(richListOdtText, "delta")

    // Merged DOCX table headers (w:gridSpan) expand logical columns so body cells are not dropped in Markdown conversion
    const mergedHdrDocx = Docx.empty.pipe(
      Docx.append([
        Docx.table([[Docx.cell("Combined", { colSpan: 2 })], ["alpha", "beta"]])
      ])
    )
    const mergedHdrMd = mergedHdrDocx.pipe(Convert.docxToMarkdown, Markdown.encodeString)
    assert.include(mergedHdrMd, "Combined")
    assert.include(mergedHdrMd, "alpha")
    assert.include(mergedHdrMd, "beta")

    // Rich ordered lists continue numbering after multi-block items and preserve leading tables inside list items
    const richOlDocx = Convert.htmlToDocx("<ol><li><p>A</p><p>B</p></li><li>C</li></ol>")
    assert.deepStrictEqual(richOlDocx.pipe(Docx.nodes, Arr.map((n) => n.text)), ["A", "B", "C"])
    const richOlNumXml = Opc.getXml(richOlDocx.package, "word/numbering.xml")!
    assert.deepStrictEqual(
      Arr.map(descendants(richOlNumXml, "w:startOverride"), (s) => s.attributes["w:val"]),
      ["1", "2"]
    )

    const tblInLiDocx = Convert.htmlToDocx(
      "<ol><li><table><tr><th>h</th></tr><tr><td>v</td></tr></table></li><li>last</li></ol>"
    )
    const tblInLiNodes = Docx.nodes(tblInLiDocx)
    assert.strictEqual(tblInLiNodes[0]?.kind, "Paragraph")
    assert.strictEqual(tblInLiNodes[0]!.text, "")
    assert.strictEqual(tblInLiNodes[1]?.kind, "Table")
    assert.include(tblInLiNodes[1]!.text, "h")
    assert.include(tblInLiNodes[1]!.text, "v")
    assert.strictEqual(tblInLiNodes[2]?.text, "last")
    const tblInLiNumXml = Opc.getXml(tblInLiDocx.package, "word/numbering.xml")!
    assert.deepStrictEqual(
      Arr.map(descendants(tblInLiNumXml, "w:startOverride"), (s) => s.attributes["w:val"]),
      ["1", "2"]
    )
    const tblInLiHtml = Convert.docxToHtml(tblInLiDocx)
    assert.include(tblInLiHtml, "<ol>\n<li></li>\n</ol>\n<table>")
    assert.include(tblInLiHtml, "<ol start=\"2\">\n<li>last</li>\n</ol>")

    // Mixed nested lists preserve nested bullet vs ordered marker types across HTML <-> DOCX round-trip
    const mixedNestedDocx = Convert.htmlToDocx("<ol><li>A<ul><li>B</li></ul></li><li>C</li></ol>")
    const mixedNestedHtml = Convert.docxToHtml(mixedNestedDocx)
    assert.include(mixedNestedHtml, "<ol>")
    assert.include(mixedNestedHtml, "<ul>\n<li>B</li>\n</ul>")
    assert.include(mixedNestedHtml, "<li>C</li>")

    // DOCX reading preserves w:startOverride and independent numId boundaries when converting to HTML
    const splitListsDocx = Docx.empty.pipe(
      Docx.append([
        Docx.numbered(["A"], { start: 7 }),
        Docx.numbered(["B"])
      ])
    )
    const splitListsHtml = Convert.docxToHtml(splitListsDocx)
    assert.strictEqual(splitListsHtml, "<ol start=\"7\">\n<li>A</li>\n</ol>\n<ol>\n<li>B</li>\n</ol>")
    // Round-tripping HTML <ol start="7"> back through DOCX preserves startOverride="7"
    const startRoundTrip = Convert.htmlToDocx(splitListsHtml)
    assert.strictEqual(Convert.docxToHtml(startRoundTrip), splitListsHtml)
    // Rich ordered list continuation also preserves resumed start="2" on HTML read-back
    assert.include(Convert.docxToHtml(richOlDocx), "<ol start=\"2\">\n<li>C</li>\n</ol>")

    // Empty numbered items survive HTML <-> DOCX conversion without shifting subsequent item numbers
    const emptyItemDocx = Docx.empty.pipe(Docx.append([Docx.numbered(["", "B"], { start: 7 })]))
    const emptyItemHtml = Convert.docxToHtml(emptyItemDocx)
    assert.strictEqual(emptyItemHtml, "<ol start=\"7\">\n<li></li>\n<li>B</li>\n</ol>")
    assert.strictEqual(Convert.docxToHtml(Convert.htmlToDocx(emptyItemHtml)), emptyItemHtml)

    // Nested lists containing multi-paragraph items preserve their nesting level in DOCX
    const richNestedDocx = Convert.htmlToDocx("<ol><li>A<ul><li><p>B</p><p>C</p></li></ul></li><li>D</li></ol>")
    const richNestedDocXml = Opc.getXml(richNestedDocx.package, richNestedDocx.main)!
    assert.deepStrictEqual(
      Arr.map(descendants(richNestedDocXml, "w:ilvl"), (el) => el.attributes["w:val"]),
      ["0", "1", "0"]
    )
    assert.deepStrictEqual(richNestedDocx.pipe(Docx.nodes, Arr.map((n) => n.text)), ["A", "B", "C", "D"])

    // Oversized list start values fall back to 1 rather than emitting scientific notation or >32-bit ST_DecimalNumber
    const hugeStartDocx = Convert.htmlToDocx("<ol start=\"99999999999999999999999\"><li>A</li></ol>")
    const hugeStartNumXml = Opc.getXml(hugeStartDocx.package, "word/numbering.xml")!
    assert.deepStrictEqual(
      Arr.map(descendants(hugeStartNumXml, "w:startOverride"), (s) => s.attributes["w:val"]),
      ["1"]
    )
    assert.strictEqual(Convert.docxToHtml(hugeStartDocx), "<ol>\n<li>A</li>\n</ol>")
    const bigDirectDocx = Docx.empty.pipe(Docx.append([Docx.numbered(["A"], { start: 3_000_000_000 })]))
    assert.deepStrictEqual(
      Arr.map(
        descendants(Opc.getXml(bigDirectDocx.package, "word/numbering.xml")!, "w:startOverride"),
        (s) => s.attributes["w:val"]
      ),
      ["1"]
    )

    // List item containing only a nested list preserves its parent marker across HTML <-> DOCX round-trip
    const nestedOnlyDocx = Convert.htmlToDocx("<ol><li><ul><li>child</li></ul></li><li>B</li></ol>")
    const nestedOnlyHtml = Convert.docxToHtml(nestedOnlyDocx)
    assert.strictEqual(nestedOnlyHtml, "<ol>\n<li>\n<ul>\n<li>child</li>\n</ul>\n</li>\n<li>B</li>\n</ol>")

    // ODT reader preserves empty list items so ordered numbering is not shifted
    const emptyOdtList = Odt.empty.pipe(Odt.append([Odt.numbered(["A", "", "C"])]))
    assert.strictEqual(Convert.odtToHtml(emptyOdtList), "<ol>\n<li>A</li>\n<li></li>\n<li>C</li>\n</ol>")
  }))

it.effect("routes conversions through public Document IR and auto-detecting Convert.decodeDocument/encodeDocument/convert", () =>
  Effect.gen(function*() {
    const enc = new TextEncoder()
    const dec = new TextDecoder()

    // 1. Underline, superscript, subscript, and blockquote callouts round-trip through HTML and Document IR
    const richHtml =
      "<p><u>under</u> x<sup>2</sup> H<sub>2</sub>O</p><blockquote data-callout=\"warning\"><p>Careful</p></blockquote>"
    const richDoc = Convert.htmlToDocument(richHtml)
    assert.isTrue(Document.isDocument(richDoc))
    assert.strictEqual(
      Convert.documentToHtml(richDoc),
      "<p><u>under</u> x<sup>2</sup> H<sub>2</sub>O</p>\n<blockquote data-callout=\"warning\">\n<p>Careful</p>\n</blockquote>"
    )
    const richDocx = Convert.documentToDocx(richDoc)
    assert.isTrue(descendants(Opc.getXml(richDocx.package, richDocx.main)!, "w:u").length >= 1)

    // 2. Polymorphic Convert.toDocument handles all decoded formats including Eml with inline cid: image
    const png1x1 = new Uint8Array([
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
      0x01,
      0x00,
      0x00,
      0x00,
      0x01,
      0x08,
      0x06,
      0x00,
      0x00,
      0x00,
      0x1f,
      0x15,
      0xc4,
      0x89,
      0x00,
      0x00,
      0x00,
      0x0a,
      0x49,
      0x44,
      0x41,
      0x54,
      0x78,
      0x9c,
      0x63,
      0x00,
      0x01,
      0x00,
      0x00,
      0x05,
      0x00,
      0x01,
      0x0d,
      0x0a,
      0x2d,
      0xb4,
      0x00,
      0x00,
      0x00,
      0x00,
      0x49,
      0x45,
      0x4e,
      0x44,
      0xae,
      0x42,
      0x60,
      0x82
    ])
    const email = Eml.make({
      from: "alice@example.com",
      to: "bob@example.com",
      subject: "Quarterly Update",
      html: "<p>See logo: <img src=\"cid:logo@example.com\" alt=\"Logo\"></p>",
      inline: [{ cid: "logo@example.com", contentType: "image/png", bytes: png1x1 }]
    })
    const emailDoc = Convert.toDocument(email)
    assert.strictEqual(emailDoc.metadata?.title, "Quarterly Update")
    assert.strictEqual(Document.headings(emailDoc)[0]?.text, "Quarterly Update")
    const emailImgs = Document.images(emailDoc)
    assert.strictEqual(emailImgs.length, 1)
    assert.deepStrictEqual(emailImgs[0]?.bytes, png1x1)

    // Plain-text EML also decodes cleanly via Convert.convert(bytes, "markdown")
    const plainEmlBytes = yield* Eml.encode(
      Eml.make({
        from: "a@example.com",
        to: "b@example.com",
        subject: "Hello",
        text: "Line one\nLine two\n\nSecond para"
      })
    )
    const emlMdBytes = yield* Convert.convert(plainEmlBytes, "markdown")
    const emlMdText = dec.decode(emlMdBytes)
    assert.include(emlMdText, "# Hello")
    assert.include(emlMdText, "Second para")

    // 3. Auto-detecting Convert.convert across DOCX, HTML, Markdown (filename hint), multi-sheet XLSX, and PDF
    const docxBytes = yield* Docx.empty.pipe(
      Docx.setMetadata({ title: "Status Report", author: "Ada" }),
      Docx.append([Docx.heading(1, "Status Report"), Docx.paragraph("All systems green.")]),
      Docx.encode
    )
    const docxToPdfBytes = yield* Convert.convert(docxBytes, "pdf")
    const pdfBack = yield* Pdf.decode(docxToPdfBytes)
    const pdfDoc = yield* Convert.pdfToDocument(pdfBack)
    assert.include(Document.plainText(pdfDoc), "Status Report")
    assert.include(Document.plainText(pdfDoc), "All systems green.")

    const docxToEpubBytes = yield* Convert.convert(docxBytes, "epub", { epub: { language: "en" } })
    const epubBack = yield* Epub.decode(docxToEpubBytes)
    assert.strictEqual(epubBack.metadata.title, "Status Report")

    const mdBytes = enc.encode("# Launch\n\nShipped **0.4.0**.")
    const mdToHtmlBytes = yield* Convert.convert(mdBytes, "html", {
      filename: "launch.md",
      html: { standalone: true }
    })
    assert.include(dec.decode(mdToHtmlBytes), "<!doctype html>")
    assert.include(dec.decode(mdToHtmlBytes), "<strong>0.4.0</strong>")

    // Multi-sheet XLSX emits headed sections when sheet is omitted, or single sheet when specified
    const multiSheetXlsx = yield* Xlsx.empty.pipe(
      Xlsx.addSheet("Summary", [["Metric", "Val"], ["Users", 42]]),
      Xlsx.addSheet("Details", [["Region", "Sales"], ["North", 100]]),
      Xlsx.encode
    )
    const allSheetsDoc = yield* Convert.decodeDocument(multiSheetXlsx)
    assert.deepStrictEqual(Document.headings(allSheetsDoc), [
      { level: 2, text: "Summary" },
      { level: 2, text: "Details" }
    ])
    const oneSheetDoc = yield* Convert.decodeDocument(multiSheetXlsx, { sheet: "Details" })
    assert.strictEqual(Document.headings(oneSheetDoc).length, 0)
    assert.include(Document.plainText(oneSheetDoc), "North\t100")

    // appendDocumentToDocx preserves existing template content
    const template = Docx.empty.pipe(Docx.append([Docx.paragraph("Header note")]))
    const appended = Convert.appendDocumentToDocx(template, Document.make([Document.paragraph("Injected body")]))
    assert.deepStrictEqual(appended.pipe(Docx.nodes, Arr.map((n) => n.text)), ["Header note", "Injected body"])

    // Typed OfficeError failures on unknown plain text without hint and non-document formats (ICS)
    const unknownRes = yield* Convert.decodeDocument(enc.encode("just text")).pipe(Effect.result)
    assert.isTrue(Result.isFailure(unknownRes))
    if (Result.isFailure(unknownRes)) {
      assert.isTrue(Schema.is(OfficeError)(unknownRes.failure))
      assert.strictEqual(unknownRes.failure.reason._tag, "Unsupported")
    }
    const icsRes = yield* Convert.decodeDocument(enc.encode("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR\r\n"))
      .pipe(
        Effect.result
      )
    assert.isTrue(Result.isFailure(icsRes))
    if (Result.isFailure(icsRes)) assert.strictEqual(icsRes.failure.reason._tag, "Unsupported")

    // 4. Round 1 review hardening checks:
    // - Untrusted malformed heading level cannot inject HTML attributes
    const spoofedHeading = Document.make([
      { _tag: "Heading", level: "2 data-x=1" as unknown as 2, children: [Document.text("Hi")] }
    ])
    assert.strictEqual(Convert.documentToHtml(spoofedHeading), "<h6>Hi</h6>")

    // - Markdown unwraps u/sup/sub BEFORE normalizing adjacent bold/italic/code runs
    assert.strictEqual(
      Markdown.encodeString(Convert.htmlToMarkdown("<b>H</b><sub><b>2</b></sub><b>O</b>")).trim(),
      "**H2O**"
    )
    assert.strictEqual(
      Markdown.encodeString(Convert.htmlToMarkdown("<em>x</em><sup><em>2</em></sup>")).trim(),
      "*x2*"
    )
    assert.strictEqual(
      Markdown.encodeString(Convert.htmlToMarkdown("<code>a</code><sub><code>b</code></sub>")).trim(),
      "`ab`"
    )

    // - Headerless table converts to valid GFM Markdown table without dropping cells
    const headerlessMd = Document.make([Document.table([], [["a", "b"]])]).pipe(
      Convert.documentToMarkdown,
      Markdown.encodeString
    )
    const reparsedHeaderless = Markdown.decodeString(headerlessMd)
    assert.strictEqual(reparsedHeaderless.blocks[0]?._tag, "Table")

    // - Underlined standalone link and PNG image still produce PDF link annotation & image
    const underlinedLinkPdf = yield* Convert.htmlToPdf("<p><u><a href=\"https://example.com/x\">click</a></u></p>")
      .pipe(
        Pdf.encode
      )
    assert.include(new TextDecoder("latin1").decode(underlinedLinkPdf), "https://example.com/x")
    const underlinedImgPdf = Convert.htmlToPdf(`<p><u><img src="${tinyPngDataUrl}" alt="pic"></u></p>`)
    const underlinedImgText = (yield* Pdf.extractText(underlinedImgPdf)).join("")
    assert.notInclude(underlinedImgText, "pic")

    // - DOCX preserves superscript & subscript via w:vertAlign
    const supSubDocx = Convert.htmlToDocx("<p>x<sup>2</sup> + H<sub>2</sub>O</p>")
    const supSubXml = Opc.getXml(supSubDocx.package, supSubDocx.main)!
    assert.deepStrictEqual(
      Arr.map(descendants(supSubXml, "w:vertAlign"), (v) => v.attributes["w:val"]),
      ["superscript", "subscript"]
    )
    assert.include(Convert.docxToHtml(supSubDocx), "<sup>2</sup>")
    assert.include(Convert.docxToHtml(supSubDocx), "<sub>2</sub>")

    // - EPUB preserves language + embedded assets on round-trip, and deduplicates distinct images by bytes (not URL)
    const pngAlt = new Uint8Array(tinyPng)
    const frEpub = yield* Epub.empty.pipe(
      Epub.setMetadata({ title: "Bonjour", author: "Camille", language: "fr" }),
      Epub.addAsset({ path: "images/logo.png", mediaType: "image/png", bytes: png1x1 }),
      Epub.append([Epub.chapter("Ch 1", "<p><img src=\"images/logo.png\" alt=\"Logo\"></p>")]),
      Epub.encode
    )
    const frRoundTripBytes = yield* Convert.convert(frEpub, "epub")
    const frRoundTrip = yield* Epub.decode(frRoundTripBytes)
    assert.strictEqual(frRoundTrip.metadata.language, "fr")
    assert.strictEqual(frRoundTrip.assets.length, 1)

    const docxImgA = Docx.empty.pipe(Docx.append([Docx.image(png1x1, { width: 10, alt: "A" })]))
    const docxImgB = Docx.empty.pipe(Docx.append([Docx.image(pngAlt, { width: 10, alt: "B" })]))
    const mergedEpub = docxImgA.pipe(
      Convert.docxToDocument,
      Document.concat(Convert.docxToDocument(docxImgB)),
      Convert.documentToEpub
    )
    assert.strictEqual(mergedEpub.assets.length, 2)

    // - Percent-encoded cid: resolves and renders as data: URI in HTML
    const encodedCidEmail = Eml.make({
      from: "a@example.com",
      to: "b@example.com",
      subject: "CID Test",
      html: "<p><img src=\"cid:logo%40example.com\" alt=\"Logo\"></p>",
      inline: [{ cid: "logo@example.com", contentType: "image/png", bytes: png1x1 }]
    })
    const cidDoc = Convert.emlToDocument(encodedCidEmail)
    assert.isDefined(Document.images(cidDoc)[0]?.bytes)
    assert.include(Convert.documentToHtml(cidDoc), "src=\"data:image/png;base64,")

    // - Cross-realm Uint8Array works in Convert.convert
    const crossRealmBytes = vm.runInNewContext("new Uint8Array([35, 32, 72, 105])") as Uint8Array
    const crossRealmHtml = yield* Convert.convert(crossRealmBytes, "html", { format: "markdown" })
    assert.strictEqual(dec.decode(crossRealmHtml), "<h1>Hi</h1>")

    // - Deeply nested Markdown returns typed OfficeError from decodeDocument (no stack overflow)
    const deepMdRes = yield* Convert.decodeDocument(enc.encode(`${"> ".repeat(5_000)}quoted`), {
      format: "markdown"
    }).pipe(Effect.result)
    assert.isTrue(Result.isFailure(deepMdRes))
    if (Result.isFailure(deepMdRes)) assert.strictEqual(deepMdRes.failure.reason._tag, "Unsupported")

    // - Multi-sheet ODS enforces shared 500k cell budget across sheets
    const twoBigOdsSheets = [
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
      "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\">",
      "<office:body><office:spreadsheet>",
      "<table:table table:name=\"S1\"><table:table-row table:number-rows-repeated=\"500\"><table:table-cell table:number-columns-repeated=\"501\" office:value-type=\"string\"><text:p>x</text:p></table:table-cell></table:table-row></table:table>",
      "<table:table table:name=\"S2\"><table:table-row table:number-rows-repeated=\"500\"><table:table-cell table:number-columns-repeated=\"501\" office:value-type=\"string\"><text:p>x</text:p></table:table-cell></table:table-row></table:table>",
      "</office:spreadsheet></office:body></office:document-content>"
    ].join("")
    const bigOdsBytes = yield* writeZipFiles([
      Zip.file("mimetype", enc.encode("application/vnd.oasis.opendocument.spreadsheet"), { method: "Store" }),
      Zip.file("content.xml", enc.encode(twoBigOdsSheets))
    ])
    const bigOdsRes = yield* Convert.decodeDocument(bigOdsBytes).pipe(Effect.result)
    assert.isTrue(Result.isFailure(bigOdsRes))
    if (Result.isFailure(bigOdsRes)) assert.strictEqual(bigOdsRes.failure.reason._tag, "Unsupported")

    // - Chart sheet in XLSX workbook is skipped cleanly during decodeDocument
    const chartWbBase = Xlsx.empty.pipe(Xlsx.addSheet("Data", [["K", "V"], ["x", 1]]))
    const chartPkg = Opc.addPart(chartWbBase.package, chartWbBase.main, {
      path: "xl/chartsheets/sheet1.xml",
      type: "chartsheet",
      contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml",
      xml: el("chartsheet", { xmlns: "http://schemas.openxmlformats.org/spreadsheetml/2006/main" })
    })
    const chartRelId = Opc.relationships(chartPkg, chartWbBase.main).find((r) => r.type === "chartsheet")!.id
    const chartMainXml = Opc.getXml(chartPkg, chartWbBase.main)!
    const chartWb: Xlsx.Workbook = {
      ...chartWbBase,
      package: Opc.setXml(chartPkg, chartWbBase.main, {
        ...chartMainXml,
        children: chartMainXml.children.map((ch) =>
          typeof ch !== "string" && ch.name === "sheets"
            ? {
              ...ch,
              children: [
                ...ch.children,
                el("sheet", {
                  name: "Chart1",
                  sheetId: "2",
                  "r:id": chartRelId,
                  "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                })
              ]
            }
            : ch
        )
      })
    }
    const chartWbBytes = yield* Xlsx.encode(chartWb)
    const chartDecoded = yield* Convert.decodeDocument(chartWbBytes)
    assert.include(Document.plainText(chartDecoded), "x\t1")

    // - Metadata round-trips: explicit sheet keeps workbook metadata, PDF keeps subject
    const metaXlsx = yield* Xlsx.empty.pipe(
      Xlsx.setMetadata({ title: "Report", author: "Alice" }),
      Xlsx.addSheet("Summary", [["A"], [1]]),
      Xlsx.encode
    )
    const explicitSheetDoc = yield* Convert.decodeDocument(metaXlsx, { sheet: "Summary" })
    assert.strictEqual(explicitSheetDoc.metadata?.title, "Report")
    assert.strictEqual(explicitSheetDoc.metadata?.author, "Alice")

    const subjPdfBytes = yield* Convert.encodeDocument(
      Document.make([Document.paragraph("Body")], { subject: "Quarterly" }),
      "pdf"
    )
    const subjPdf = yield* Pdf.decode(subjPdfBytes)
    assert.strictEqual(subjPdf.metadata.subject, "Quarterly")

    // - Untyped Pdf.Document passed to toDocument throws typed OfficeError instead of raw TypeError
    assert.throws(() => Convert.toDocument(Pdf.empty as unknown as Convert.ConvertibleDocument))

    // Round 2 hardening checks:
    // - Ragged table padding in Markdown rejects excessive implicit expansion with typed OfficeError
    const wideRow = `<tr>${"<td>x</td>".repeat(1_000)}</tr>`
    const narrowRows = "<tr><td>y</td></tr>".repeat(600)
    const raggedHtml = enc.encode(`<table>${wideRow}${narrowRows}</table>`)
    const raggedMdRes = yield* Convert.convert(raggedHtml, "markdown", { format: "html" }).pipe(Effect.result)
    assert.isTrue(Result.isFailure(raggedMdRes))
    if (Result.isFailure(raggedMdRes)) assert.strictEqual(raggedMdRes.failure.reason._tag, "Unsupported")

    // - DOCX and PPTX preserve subject & description on read and across Document conversions
    const metaDocxBytes = yield* Docx.empty.pipe(
      Docx.setMetadata({ title: "Spec", author: "Ada", subject: "Architecture", description: "Detailed overview" }),
      Docx.append([Docx.paragraph("Hello")]),
      Docx.encode
    )
    const decodedMetaDocx = yield* Convert.decodeDocument(metaDocxBytes)
    assert.strictEqual(decodedMetaDocx.metadata?.subject, "Architecture")
    assert.strictEqual(decodedMetaDocx.metadata?.description, "Detailed overview")
    const docxToEpubMeta = yield* Convert.convert(metaDocxBytes, "epub").pipe(Effect.flatMap(Epub.decode))
    assert.strictEqual(docxToEpubMeta.metadata.description, "Detailed overview")

    const metaPptx = Pptx.empty.pipe(
      Pptx.setMetadata({ title: "Deck", author: "Bob", subject: "Q4", description: "Board review" }),
      Pptx.append([Pptx.slide("Title Slide", { title: "Intro" })])
    )
    const decodedMetaPptx = Convert.pptxToDocument(metaPptx)
    assert.strictEqual(decodedMetaPptx.metadata?.subject, "Q4")
    assert.strictEqual(decodedMetaPptx.metadata?.description, "Board review")

    // - EPUB resolves relative images against chapter subdirectory (including percent-encoding)
    const nestedEpubZip = yield* writeZipFiles([
      Zip.file("mimetype", enc.encode("application/epub+zip"), { method: "Store" }),
      Zip.file(
        "META-INF/container.xml",
        enc.encode(
          "<?xml version=\"1.0\"?><container version=\"1.0\" xmlns=\"urn:oasis:names:tc:opendocument:xmlns:container\"><rootfiles><rootfile full-path=\"OEBPS/content.opf\" media-type=\"application/oebps-package+xml\"/></rootfiles></container>"
        )
      ),
      Zip.file(
        "OEBPS/content.opf",
        enc.encode(
          "<?xml version=\"1.0\"?><package xmlns=\"http://www.idpf.org/2007/opf\" version=\"3.0\"><metadata xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>Nested</dc:title><dc:language>en</dc:language></metadata><manifest><item id=\"c1\" href=\"text/chapter-1.xhtml\" media-type=\"application/xhtml+xml\"/><item id=\"img1\" href=\"text/img/a%20b.png\" media-type=\"image/png\"/></manifest><spine><itemref idref=\"c1\"/></spine></package>"
        )
      ),
      Zip.file(
        "OEBPS/text/chapter-1.xhtml",
        enc.encode(
          "<?xml version=\"1.0\"?><html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>Ch 1</title></head><body><p><img src=\"img/a%20b.png\" alt=\"Pic\"/></p></body></html>"
        )
      ),
      Zip.file("OEBPS/text/img/a b.png", png1x1)
    ])
    const nestedEpubDoc = yield* Convert.decodeDocument(nestedEpubZip)
    assert.isDefined(Document.images(nestedEpubDoc)[0]?.bytes)
    const nestedEpubRoundTrip = yield* Convert.convert(nestedEpubZip, "epub").pipe(Effect.flatMap(Epub.decode))
    assert.strictEqual(nestedEpubRoundTrip.assets.length, 1)

    // - Markdown quote depth check shares parser newline and fenced-code semantics
    const crDeepQuote = yield* Convert.decodeDocument(enc.encode(`hi\r${"> ".repeat(129)}x`), {
      format: "markdown"
    }).pipe(Effect.result)
    assert.isTrue(Result.isFailure(crDeepQuote))
    if (Result.isFailure(crDeepQuote)) assert.strictEqual(crDeepQuote.failure.reason._tag, "Unsupported")

    const fencedQuoteCode = yield* Convert.decodeDocument(
      enc.encode(`> \`\`\`\n> ${"> ".repeat(130)}literal\n> \`\`\``),
      { format: "markdown" }
    )
    assert.strictEqual(fencedQuoteCode.blocks[0]?._tag, "Blockquote")

    // Round 3 hardening checks:
    // - UTF-16LE and UTF-16BE Markdown decode cleanly via BOM-aware text decoding
    const mdText = "# Hello"
    const utf16LeMd = new Uint8Array(2 + mdText.length * 2)
    utf16LeMd[0] = 0xff
    utf16LeMd[1] = 0xfe
    const utf16BeMd = new Uint8Array(2 + mdText.length * 2)
    utf16BeMd[0] = 0xfe
    utf16BeMd[1] = 0xff
    for (let i = 0; i < mdText.length; i++) {
      utf16LeMd[2 + i * 2] = mdText.charCodeAt(i)
      utf16BeMd[2 + i * 2 + 1] = mdText.charCodeAt(i)
    }
    const leHtml = yield* Convert.convert(utf16LeMd, "html", { filename: "notes.md" })
    const beHtml = yield* Convert.convert(utf16BeMd, "html", { filename: "notes.md" })
    assert.strictEqual(dec.decode(leHtml), "<h1>Hello</h1>")
    assert.strictEqual(dec.decode(beHtml), "<h1>Hello</h1>")

    // - EPUB archive filenames with literal # and %20 do not get double URL-decoded
    const specialEpubZip = yield* writeZipFiles([
      Zip.file("mimetype", enc.encode("application/epub+zip"), { method: "Store" }),
      Zip.file(
        "META-INF/container.xml",
        enc.encode(
          "<?xml version=\"1.0\"?><container version=\"1.0\" xmlns=\"urn:oasis:names:tc:opendocument:xmlns:container\"><rootfiles><rootfile full-path=\"OEBPS/content.opf\" media-type=\"application/oebps-package+xml\"/></rootfiles></container>"
        )
      ),
      Zip.file(
        "OEBPS/content.opf",
        enc.encode(
          "<?xml version=\"1.0\"?><package xmlns=\"http://www.idpf.org/2007/opf\" version=\"3.0\"><metadata xmlns:dc=\"http://purl.org/dc/elements/1.1/\"><dc:title>Special</dc:title><dc:language>en</dc:language></metadata><manifest><item id=\"c1\" href=\"text/ch1.xhtml\" media-type=\"application/xhtml+xml\"/><item id=\"i1\" href=\"text/img/p%23ic.png\" media-type=\"image/png\"/><item id=\"i2\" href=\"text/img/pic%2520.png\" media-type=\"image/png\"/></manifest><spine><itemref idref=\"c1\"/></spine></package>"
        )
      ),
      Zip.file(
        "OEBPS/text/ch1.xhtml",
        enc.encode(
          "<?xml version=\"1.0\"?><html xmlns=\"http://www.w3.org/1999/xhtml\"><head><title>Ch 1</title></head><body><p><img src=\"img/p%23ic.png\" alt=\"Hash\"/><img src=\"img/pic%2520.png\" alt=\"Pct\"/></p></body></html>"
        )
      ),
      Zip.file("OEBPS/text/img/p#ic.png", png1x1),
      Zip.file("OEBPS/text/img/pic%20.png", pngAlt)
    ])
    const specialEpubDoc = yield* Convert.decodeDocument(specialEpubZip)
    const specialImgs = Document.images(specialEpubDoc)
    assert.strictEqual(specialImgs.length, 2)
    assert.isDefined(specialImgs[0]?.bytes)
    assert.isDefined(specialImgs[1]?.bytes)
  }))
