/**
 * Create and edit Word documents.
 *
 * A `Document` is an immutable value and every edit returns a new one. New content
 * is described with blocks. Content that is already in a document comes back as a
 * `Node`, which keeps its XML untouched.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import { dual, pipe } from "effect/Function"
import * as Num from "effect/Number"
import type * as Pipeable from "effect/Pipeable"
import * as Record from "effect/Record"
import * as Str from "effect/String"
import { makeFile, openFile } from "./internal/file.ts"
import { inspectImage } from "./internal/images.ts"
import * as Replace from "./internal/replace.ts"
import { child, childrenNamed, descendants, el, elements, mapChildren, ownText, withChildren } from "./internal/xml.ts"
import { NotFound, OfficeError, Unsupported } from "./OfficeError.ts"
import * as Opc from "./Opc.ts"
import type * as RichText from "./RichText.ts"

/**
 * A Word document.
 *
 * **Details**
 *
 * `main` is the path of the part that holds the body, usually `word/document.xml`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Document extends Pipeable.Pipeable {
  readonly _tag: "Document"
  readonly package: Opc.Package
  readonly main: string
}

/**
 * Formatting of a piece of text.
 *
 * **Details**
 *
 * `style` is the name of a character style, such as `"Hyperlink"`. Word formats
 * complex scripts, such as Arabic and Hebrew, separately. Bold, italic and size
 * apply to them as well unless `complexScript` is `false`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface TextStyle extends RichText.TextStyle {
  readonly style?: string | undefined
  readonly complexScript?: boolean | undefined
}

/**
 * Text with one formatting throughout.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Text extends TextStyle {
  readonly _tag: "Text"
  readonly text: string
}

/**
 * Text that opens a URL, or a bookmark of the same document when the URL is `#name`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Link {
  readonly _tag: "Link"
  readonly url: string
  readonly content: string | Text | ReadonlyArray<string | Text>
}

/**
 * A dynamic Word field, such as current page number (`"page"`) or total page
 * count (`"pages"`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Field {
  readonly _tag: "Field"
  readonly kind: "page" | "pages"
  readonly style?: TextStyle | undefined
}

/**
 * Content of one paragraph: plain text, formatted text, links, inline images, fields, or several in a row.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Content = string | Text | Link | Image | Field | ReadonlyArray<string | Text | Link | Image | Field>

/**
 * A border line on one side of a paragraph, in points.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ParagraphBorder {
  readonly color: string
  readonly width: number
  readonly space?: number | undefined
}

/**
 * Layout of a paragraph.
 *
 * **Details**
 *
 * Spaces and indents are in points. `lineHeight` is a multiple of single spacing.
 * `fill` is a hex RGB background color. `contextualSpacing` leaves out the space
 * between paragraphs of the same style. `outlineLevel` starts at 0, which is the
 * level of `"heading 1"`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ParagraphFormat {
  readonly align?: "left" | "center" | "right" | "justify" | undefined
  readonly spaceBefore?: number | undefined
  readonly spaceAfter?: number | undefined
  readonly lineHeight?: number | undefined
  readonly indent?: {
    readonly left?: number | undefined
    readonly right?: number | undefined
  } | undefined
  readonly fill?: string | undefined
  readonly leftBorder?: ParagraphBorder | undefined
  readonly bottomBorder?: ParagraphBorder | undefined
  readonly contextualSpacing?: boolean | undefined
  readonly keepWithNext?: boolean | undefined
  readonly keepLines?: boolean | undefined
  readonly pageBreakBefore?: boolean | undefined
  readonly outlineLevel?: number | undefined
}

/**
 * Lines and cell padding of a table, in points.
 *
 * **Details**
 *
 * `border` draws every line of the table, with a hex RGB color.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface TableFormat {
  readonly border?: { readonly color: string; readonly width: number } | undefined
  readonly padding?: {
    readonly top?: number | undefined
    readonly left?: number | undefined
    readonly bottom?: number | undefined
    readonly right?: number | undefined
  } | undefined
}

/**
 * Definition of a style.
 *
 * **Details**
 *
 * `type` is `"paragraph"` unless given. `basedOn` and `next` are names of styles of the
 * same document. `next` is the style of the paragraph that Word starts after this one.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Style extends RichText.TextStyle, ParagraphFormat, TableFormat {
  readonly type?: "paragraph" | "character" | "table" | undefined
  readonly basedOn?: string | undefined
  readonly next?: string | undefined
}

/**
 * A page break.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface PageBreak {
  readonly _tag: "PageBreak"
}

/**
 * An inline PNG or JPEG image placed in its own paragraph.
 *
 * **Details**
 *
 * `width` and `height` are in points. When only one is given, the other follows the
 * image's aspect ratio.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Image extends ParagraphFormat {
  readonly _tag: "Image"
  readonly bytes: Uint8Array
  readonly width?: number | undefined
  readonly height?: number | undefined
  readonly alt?: string | undefined
}

/**
 * New content for a document.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Block = Paragraph | List | Table | Bookmark | PageBreak | Image

/**
 * A paragraph, with the name of its style.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Paragraph extends ParagraphFormat {
  readonly _tag: "Paragraph"
  readonly content: Content
  readonly style?: string | undefined
}

/**
 * A bulleted or numbered list, with the name of the style of its paragraphs.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface List {
  readonly _tag: "List"
  readonly kind: "bullet" | "number"
  readonly items: ReadonlyArray<Content>
  readonly style: string
}

/**
 * Options of a table.
 *
 * **Details**
 *
 * `header` makes the first row bold and repeats it on each page, `headerFill` is
 * its hex RGB background, and `headerColor` is its hex RGB text color. `stripeFill`
 * shades alternating data rows. `widths` are the widths of the columns in points,
 * without which the columns share the width of the page. `cell` is the style and
 * layout of the paragraphs in cells. `keepRows` stops a row from breaking across pages.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface TableOptions extends TableFormat {
  readonly style?: string | undefined
  readonly header?: boolean | undefined
  readonly headerFill?: string | undefined
  readonly headerColor?: string | undefined
  readonly stripeFill?: string | undefined
  readonly widths?: ReadonlyArray<number> | undefined
  readonly cell?: ParagraphFormat & { readonly style?: string | undefined } | undefined
  readonly keepRows?: boolean | undefined
}

/**
 * A table.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Table extends TableOptions {
  readonly _tag: "Table"
  readonly rows: ReadonlyArray<ReadonlyArray<Content>>
}

/**
 * Blocks that a link can open by name.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Bookmark {
  readonly _tag: "Bookmark"
  readonly name: string
  readonly blocks: ReadonlyArray<Block | Node>
}

/**
 * A block that is already in a document.
 *
 * **Details**
 *
 * `style` is the name of the style, such as `"heading 1"`, rather than its id, which
 * varies with the language Word ran in. The text of a table has tabs between cells
 * and line breaks between rows.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Node {
  readonly _tag: "Node"
  readonly kind: "Paragraph" | "Table" | "Other"
  readonly style: string | undefined
  readonly text: string
  readonly element: Xml.Element
}

/**
 * Creates formatted text.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const text = (text: string, style?: TextStyle): Text => ({ _tag: "Text", text, ...style })

/**
 * Creates a link to a URL, or to a bookmark of the same document when the URL is `#name`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const link = (content: Link["content"], url: string): Link => ({ _tag: "Link", content, url })

/**
 * Creates a Word field for the current page number (`"page"`) or total page
 * count (`"pages"`), typically used inside headers and footers.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const field = (kind: "page" | "pages", style?: TextStyle): Field => ({
  _tag: "Field",
  kind,
  ...(style === undefined ? {} : { style })
})

/**
 * Creates a paragraph.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const paragraph = (
  content: Content,
  options?: ParagraphFormat & { readonly style?: string | undefined }
): Paragraph => ({ _tag: "Paragraph", content, ...options })

/**
 * Creates a document title.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const title = (content: Content): Paragraph => paragraph(content, { style: "Title" })

/**
 * Creates a heading.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const heading = (level: 1 | 2 | 3, content: Content, options?: ParagraphFormat): Paragraph =>
  paragraph(content, { ...options, style: `heading ${level}` })

/**
 * Creates a bulleted list.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const bullets = (items: ReadonlyArray<Content>, options?: {
  readonly style?: string | undefined
}): List => ({ _tag: "List", kind: "bullet", items, style: options?.style ?? "List Paragraph" })

/**
 * Creates a numbered list, which starts at 1.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const numbered = (items: ReadonlyArray<Content>, options?: {
  readonly style?: string | undefined
}): List => ({ _tag: "List", kind: "number", items, style: options?.style ?? "List Paragraph" })

/**
 * Creates a table. Short rows are filled with empty cells.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const table = (rows: ReadonlyArray<ReadonlyArray<Content>>, options?: TableOptions): Table => ({
  _tag: "Table",
  rows,
  ...options
})

/**
 * Starts the next block on a new page.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const pageBreak: PageBreak = { _tag: "PageBreak" }

/**
 * Creates a PNG or JPEG image block. `width` and `height` are in points.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const image = (
  bytes: Uint8Array,
  options?: ParagraphFormat & {
    readonly width?: number | undefined
    readonly height?: number | undefined
    readonly alt?: string | undefined
  }
): Image => ({ _tag: "Image", bytes, ...options })

/**
 * Names blocks, so that `link` can open them.
 *
 * **Gotchas**
 *
 * Word allows 40 characters in a name and ignores a name that is already taken.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const bookmark = (name: string, blocks: ReadonlyArray<Block | Node>): Bookmark => ({
  _tag: "Bookmark",
  name,
  blocks
})

const w = { "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main" }
const r = { "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships" }
const wordType = (name: string) => `application/vnd.openxmlformats-officedocument.wordprocessingml.${name}+xml`
const val = (name: string, value: string | number) => el(name, { "w:val": String(value) })

const make = (pkg: Opc.Package, main: string): Document => makeFile("Document", pkg, main)

/**
 * A blank US Letter document.
 *
 * **Details**
 *
 * Styles and numbering are added when a block first uses them.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: Document = /*#__PURE__*/ make(
  Opc.addPart(Opc.empty, "", {
    path: "word/document.xml",
    type: "officeDocument",
    contentType: wordType("document.main"),
    xml: el("w:document", { ...w, ...r }, [
      el("w:body", {}, [
        el("w:sectPr", {}, [
          el("w:pgSz", { "w:w": "12240", "w:h": "15840" }),
          el("w:pgMar", {
            "w:top": "1440",
            "w:right": "1440",
            "w:bottom": "1440",
            "w:left": "1440",
            "w:header": "720",
            "w:footer": "720",
            "w:gutter": "0"
          })
        ])
      ])
    ])
  }),
  "word/document.xml"
)

const root = (doc: Document): Xml.Element => Opc.getXml(doc.package, doc.main)!

/**
 * Lists the top-level blocks of a document, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const nodes = (doc: Document): ReadonlyArray<Node> => {
  const names = new Map(
    doc.pipe(styles, Arr.map((style) => [style.attributes["w:styleId"], styleName(style)] as const))
  )
  return Arr.map(bodyOf(doc).content, (element): Node => {
    const isTable = element.name === "w:tbl"
    const reference = isTable
      ? child(child(element, "w:tblPr"), "w:tblStyle")
      : child(child(element, "w:pPr"), "w:pStyle")
    return {
      _tag: "Node",
      kind: isTable ? "Table" : element.name === "w:p" ? "Paragraph" : "Other",
      style: names.get(reference?.attributes["w:val"]),
      text: textOf(element),
      element
    }
  })
}

const textOf = (element: Xml.Element): string => {
  switch (element.name) {
    case "w:t":
      return ownText(element)
    case "w:tab":
      return "\t"
    case "w:br":
    case "w:cr":
      return "\n"
    case "w:pPr":
      return ""
    case "w:tbl":
      return Arr.join(Arr.map(childrenNamed(element, "w:tr"), textOf), "\n")
    case "w:tr":
      return Arr.join(Arr.map(childrenNamed(element, "w:tc"), textOf), "\t")
    case "w:tc":
      return Arr.join(Arr.filter(Arr.map(elements(element), textOf), Str.isNonEmpty), "\n")
    default:
      return Arr.join(Arr.map(elements(element), textOf), "")
  }
}

const bodyOf = (doc: Document) => {
  const body = child(root(doc), "w:body")!
  const all = elements(body)
  const last = all[all.length - 1]
  // The last section's properties close the body, so content goes before them
  return last?.name === "w:sectPr"
    ? { body, content: Arr.dropRight(all, 1), end: [last] }
    : { body, content: all, end: [] }
}

/**
 * Adds blocks at the end of a document.
 *
 * **Details**
 *
 * Throws a `NotFound` `OfficeError` when a block names a style that the document
 * does not have. The styles that this module's own constructors use are added
 * when they are missing.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (blocks: ReadonlyArray<Block | Node>): (self: Document) => Document
  (self: Document, blocks: ReadonlyArray<Block | Node>): Document
} = /*#__PURE__*/ dual(2, (self: Document, blocks: ReadonlyArray<Block | Node>): Document => {
  const context = makeContext(self)
  const added = renderAll(context, blocks)
  return setContent(context.doc, [...bodyOf(self).content, ...added])
})

/**
 * Replaces each top-level block with the blocks that `f` returns for it.
 *
 * **Details**
 *
 * `[node]` keeps a block, `[]` removes it, and `[node, paragraph("…")]` inserts
 * after it. Throws for an unknown style, like `append`.
 *
 * **Gotchas**
 *
 * Return nodes of the same document only. A node refers to styles and images by
 * ids that mean something else in another document.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const flatMap: {
  (f: (node: Node) => ReadonlyArray<Block | Node>): (self: Document) => Document
  (self: Document, f: (node: Node) => ReadonlyArray<Block | Node>): Document
} = /*#__PURE__*/ dual(2, (self: Document, f: (node: Node) => ReadonlyArray<Block | Node>): Document => {
  const context = makeContext(self)
  const content = renderAll(context, Arr.flatMap(nodes(self), (node) => f(node)))
  return setContent(context.doc, content)
})

/**
 * Defines a style, replacing the one that has the name.
 *
 * **Details**
 *
 * `"Normal"` is the style of paragraphs that name none.
 *
 * **Gotchas**
 *
 * Define the styles that `basedOn` and `next` name first.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const setStyle: {
  (name: string, style: Style): (self: Document) => Document
  (self: Document, name: string, style: Style): Document
} = /*#__PURE__*/ dual(3, (self: Document, name: string, style: Style): Document => {
  const context = makeContext(self)
  writeStyle(context, name, style)
  return context.doc
})

/**
 * Reads the plain text of the document's default header, if present.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const header = (doc: Document): string | undefined => readHeaderOrFooter(doc, "header")

/**
 * Reads the plain text of the document's default footer, if present.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const footer = (doc: Document): string | undefined => readHeaderOrFooter(doc, "footer")

const readHeaderOrFooter = (doc: Document, kind: "header" | "footer"): string | undefined => {
  const path = Opc.related(doc.package, doc.main, kind)[0]
  const xml = path === undefined ? undefined : Opc.getXml(doc.package, path)
  if (xml === undefined) return undefined
  return Arr.join(Arr.filter(Arr.map(elements(xml), textOf), Str.isNonEmpty), "\n")
}

/**
 * Sets or replaces the document's default header (`word/header1.xml`).
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const setHeader: {
  (blocks: ReadonlyArray<Block>): (self: Document) => Document
  (self: Document, blocks: ReadonlyArray<Block>): Document
} = /*#__PURE__*/ dual(
  2,
  (self: Document, blocks: ReadonlyArray<Block>): Document => setHeaderOrFooter(self, "header", blocks)
)

/**
 * Sets or replaces the document's default footer (`word/footer1.xml`).
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const setFooter: {
  (blocks: ReadonlyArray<Block>): (self: Document) => Document
  (self: Document, blocks: ReadonlyArray<Block>): Document
} = /*#__PURE__*/ dual(
  2,
  (self: Document, blocks: ReadonlyArray<Block>): Document => setHeaderOrFooter(self, "footer", blocks)
)

const setHeaderOrFooter = (self: Document, kind: "header" | "footer", blocks: ReadonlyArray<Block>): Document => {
  const context = makeContext(self)
  const rendered = renderAll(context, blocks)
  const rootTag = kind === "header" ? "w:hdr" : "w:ftr"
  const refTag = kind === "header" ? "w:headerReference" : "w:footerReference"
  const partXml = el(rootTag, { ...w, ...r }, rendered)

  const existing = Opc.related(context.doc.package, context.doc.main, kind)[0]
  if (existing !== undefined) {
    return make(Opc.setXml(context.doc.package, existing, partXml), context.doc.main)
  }

  const partPath = Opc.freePath(context.doc.package, `word/${kind}`)
  const pkg = Opc.addPart(context.doc.package, context.doc.main, {
    path: partPath,
    type: kind,
    contentType: wordType(kind),
    xml: partXml
  })
  const relId = Arr.filter(Opc.relationships(pkg, context.doc.main), (rel) => rel.path === partPath)[0]!.id
  const docWithPart = make(pkg, context.doc.main)
  const { body, content, end } = bodyOf(docWithPart)
  const sectPr = end[0] ?? el("w:sectPr")
  const declared = root(docWithPart).attributes["xmlns:r"] === r["xmlns:r"]
  const refEl = el(refTag, { ...(declared ? {} : r), "w:type": "default", "r:id": relId })
  const otherRefs = Arr.filter(
    elements(sectPr),
    (node) => !(node.name === refTag && node.attributes["w:type"] === "default")
  )
  const existingRefs = Arr.filter(
    otherRefs,
    (node) => node.name === "w:headerReference" || node.name === "w:footerReference"
  )
  const rest = Arr.filter(
    otherRefs,
    (node) => node.name !== "w:headerReference" && node.name !== "w:footerReference"
  )
  const nextSectPr = withChildren(sectPr, [...existingRefs, refEl, ...rest])
  const nextRoot = mapChildren(
    root(docWithPart),
    (node) => node === body ? withChildren(body, [...content, nextSectPr]) : node
  )
  return make(Opc.setXml(docWithPart.package, docWithPart.main, nextRoot), docWithPart.main)
}

/**
 * Replaces text in the body, tables, headers and footers.
 *
 * **Details**
 *
 * Word splits text into runs wherever formatting or editing history changes, so a
 * match can span several. The replacement takes the formatting of the run that the
 * match starts in. Matches do not cross paragraphs, tabs or line breaks.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const replaceText: {
  (search: string, replacement: string): (self: Document) => Document
  (self: Document, search: string, replacement: string): Document
} = /*#__PURE__*/ dual(3, (self: Document, search: string, replacement: string): Document =>
  make(
    Arr.reduce(textParts(self.package, self.main), self.package, (pkg, path) => {
      const xml = Opc.getXml(pkg, path)
      return xml === undefined ? pkg : Opc.setXml(pkg, path, Replace.replaceText(xml, markup, search, replacement))
    }),
    self.main
  ))

const textParts = (pkg: Opc.Package, main: string): ReadonlyArray<string> => [
  main,
  ...Opc.related(pkg, main, "header"),
  ...Opc.related(pkg, main, "footer")
]

const textElement = (text: string) => el("w:t", { "xml:space": "preserve" }, [text])

const markup: Replace.Markup = {
  paragraph: "w:p",
  text: "w:t",
  breaks: ["w:tab", "w:br", "w:cr"],
  skip: ["w:pPr"],
  make: textElement
}

// -- rendering blocks -------------------------------------------------------

/** The document as rendering adds the styles, lists and links that blocks need. */
interface Context {
  doc: Document
  lastBookmark: number
  lastDrawing: number
}

const makeContext = (doc: Document): Context => ({
  doc,
  lastBookmark: pipe(
    textParts(doc.package, doc.main),
    Arr.flatMap((path) => {
      const xml = Opc.getXml(doc.package, path)
      return xml === undefined ? [] : descendants(xml, "w:bookmarkStart")
    }),
    Arr.reduce(0, (max, node) => Math.max(max, Number(node.attributes["w:id"])))
  ),
  lastDrawing: pipe(
    textParts(doc.package, doc.main),
    Arr.flatMap((path) => {
      const xml = Opc.getXml(doc.package, path)
      return xml === undefined ? [] : descendants(xml, "wp:docPr")
    }),
    Arr.reduce(0, (max, node) => Math.max(max, Number(node.attributes.id)))
  )
})

const setContent = (doc: Document, content: ReadonlyArray<Xml.Element>): Document => {
  const { body, end } = bodyOf(doc)
  const next = mapChildren(root(doc), (node) => node === body ? withChildren(body, [...content, ...end]) : node)
  return make(Opc.setXml(doc.package, doc.main, next), doc.main)
}

const renderAll = (context: Context, blocks: ReadonlyArray<Block | Node>): ReadonlyArray<Xml.Element> =>
  Arr.flatMap(blocks, (block) => render(context, block))

const render = (context: Context, block: Block | Node): ReadonlyArray<Xml.Element> => {
  switch (block._tag) {
    case "Node":
      return [block.element]
    case "Paragraph":
      return [paragraphElement(context, block.content, block)]
    case "List": {
      const list = addList(context, block.kind)
      return Arr.map(block.items, (item) => paragraphElement(context, item, { style: block.style, list }))
    }
    case "Table":
      return [tableElement(context, block)]
    case "Bookmark": {
      const content = renderAll(context, block.blocks)
      const id = String(++context.lastBookmark)
      return [
        el("w:bookmarkStart", { "w:id": id, "w:name": block.name }),
        ...content,
        el("w:bookmarkEnd", { "w:id": id })
      ]
    }
    case "PageBreak":
      return [el("w:p", {}, [el("w:r", {}, [el("w:br", { "w:type": "page" })])])]
    case "Image":
      return [imageElement(context, block)]
  }
}

const drawingNs = "http://schemas.openxmlformats.org/drawingml/2006/main"
const wpNs = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
const picNs = "http://schemas.openxmlformats.org/drawingml/2006/picture"
const ptToEmu = (points: number) => String(Math.round(points * 12_700))

const imageRun = (context: Context, image: Image): Xml.Element => {
  const info = inspectImage(image.bytes)
  const [pkg, relId] = Opc.addBinary(context.doc.package, context.doc.main, {
    prefix: "word/media/image",
    extension: info.extension,
    type: "image",
    contentType: info.contentType,
    bytes: image.bytes
  })
  context.doc = make(pkg, context.doc.main)
  const width = image.width ?? (image.height === undefined
    ? Math.min(468, info.width * 0.75)
    : image.height * (info.width / info.height))
  const height = image.height ?? width * (info.height / info.width)
  if (!Number.isFinite(width) || width <= 0 || !Number.isFinite(height) || height <= 0) {
    throw OfficeError.make({ reason: Unsupported.make({ message: "Image width and height must be positive" }) })
  }
  const cx = ptToEmu(width)
  const cy = ptToEmu(height)
  const id = String(++context.lastDrawing)
  const name = `Image ${id}`
  const descr = image.alt === undefined ? {} : { descr: image.alt }
  const declared = root(context.doc).attributes["xmlns:r"] === r["xmlns:r"]
  const drawing = el("w:drawing", {}, [
    el("wp:inline", { distT: "0", distB: "0", distL: "0", distR: "0", "xmlns:wp": wpNs }, [
      el("wp:extent", { cx, cy }),
      el("wp:effectExtent", { l: "0", t: "0", r: "0", b: "0" }),
      el("wp:docPr", { id, name, ...descr }),
      el("wp:cNvGraphicFramePr", {}, [
        el("a:graphicFrameLocks", { "xmlns:a": drawingNs, noChangeAspect: "1" })
      ]),
      el("a:graphic", { "xmlns:a": drawingNs }, [
        el("a:graphicData", { uri: picNs }, [
          el("pic:pic", { "xmlns:pic": picNs }, [
            el("pic:nvPicPr", {}, [
              el("pic:cNvPr", { id, name, ...descr }),
              el("pic:cNvPicPr")
            ]),
            el("pic:blipFill", {}, [
              el("a:blip", { ...(declared ? {} : r), "r:embed": relId }),
              el("a:stretch", {}, [el("a:fillRect")])
            ]),
            el("pic:spPr", {}, [
              el("a:xfrm", {}, [el("a:off", { x: "0", y: "0" }), el("a:ext", { cx, cy })]),
              el("a:prstGeom", { prst: "rect" }, [el("a:avLst")])
            ])
          ])
        ])
      ])
    ])
  ])
  return el("w:r", {}, [drawing])
}

const imageElement = (context: Context, image: Image): Xml.Element =>
  el("w:p", {}, [
    ...group("w:pPr", paragraphProperties(image)),
    imageRun(context, image)
  ])

const twips = (points: number) => String(Math.round(points * 20))
const optional = <A>(value: A | undefined, f: (value: A) => Xml.Element): ReadonlyArray<Xml.Element> =>
  value === undefined ? [] : [f(value)]
const flag = (name: string, value: boolean | undefined) => optional(value, (on) => on ? el(name) : val(name, 0))
const group = (name: string, children: ReadonlyArray<Xml.Element>) =>
  children.length === 0 ? [] : [el(name, {}, children)]

const tableElement = (context: Context, table: Table): Xml.Element => {
  const style = styleId(context, "table", table.style ?? "Table Grid")
  const columns = Math.max(1, table.widths?.length ?? 0, ...Arr.map(table.rows, (row) => row.length))
  const widths = Arr.makeBy(columns, (column) => table.widths?.[column] ?? Math.floor(468 / columns))
  return el("w:tbl", {}, [
    el("w:tblPr", {}, [
      val("w:tblStyle", style),
      table.widths === undefined
        ? el("w:tblW", { "w:w": "5000", "w:type": "pct" })
        : el("w:tblW", { "w:w": twips(Num.sumAll(widths)), "w:type": "dxa" }),
      ...tableBorders(table),
      ...(table.widths === undefined ? [] : [el("w:tblLayout", { "w:type": "fixed" })]),
      ...tablePadding(table)
    ]),
    el("w:tblGrid", {}, Arr.map(widths, (width) => el("w:gridCol", { "w:w": twips(width) }))),
    ...Arr.map(table.rows, (row, index) => {
      const header = table.header === true && index === 0
      const stripe = !header && table.stripeFill !== undefined &&
        (table.header === true ? index % 2 === 0 : index % 2 === 1)
      const fill = header ? table.headerFill : stripe ? table.stripeFill : undefined
      const base: TextStyle = header
        ? { bold: true, ...(table.headerColor === undefined ? {} : { color: table.headerColor }) }
        : {}
      return el("w:tr", {}, [
        ...group("w:trPr", [
          ...(table.keepRows === true ? [el("w:cantSplit")] : []),
          ...(header ? [el("w:tblHeader")] : [])
        ]),
        ...Arr.map(widths, (width, column) =>
          el("w:tc", {}, [
            el("w:tcPr", {}, [
              el("w:tcW", { "w:w": twips(width), "w:type": "dxa" }),
              ...optional(fill, (fill) => el("w:shd", { "w:val": "clear", "w:color": "auto", "w:fill": fill }))
            ]),
            paragraphElement(context, row[column] ?? "", table.cell ?? {}, base)
          ]))
      ])
    })
  ])
}

const tableBorders = ({ border }: TableFormat): ReadonlyArray<Xml.Element> =>
  optional(border, ({ color, width }) =>
    el(
      "w:tblBorders",
      {},
      Arr.map(["top", "left", "bottom", "right", "insideH", "insideV"], (side) =>
        // Border widths are in eighths of a point
        el(`w:${side}`, {
          "w:val": "single",
          "w:sz": String(Math.round(width * 8)),
          "w:space": "0",
          "w:color": color
        }))
    ))

const tablePadding = ({ padding }: TableFormat): ReadonlyArray<Xml.Element> =>
  padding === undefined ? [] : group(
    "w:tblCellMar",
    Arr.flatMap(
      ["top", "left", "bottom", "right"] as const,
      (side) => optional(padding[side], (points) => el(`w:${side}`, { "w:w": twips(points), "w:type": "dxa" }))
    )
  )

const paragraphElement = (
  context: Context,
  content: Content,
  options: ParagraphFormat & { readonly style?: string | undefined; readonly list?: number | undefined },
  base: TextStyle = {}
): Xml.Element =>
  el("w:p", {}, [
    ...group("w:pPr", [
      ...optional(options.style, (style) => val("w:pStyle", styleId(context, "paragraph", style))),
      ...paragraphProperties(options)
    ]),
    ...Arr.map(inlines(content), (part) => inlineElement(context, part, base))
  ])

const inlines = (content: Content): ReadonlyArray<string | Text | Link | Image | Field> =>
  typeof content === "string" || "_tag" in content ? [content] : content

const inlineElement = (
  context: Context,
  part: string | Text | Link | Image | Field,
  base: TextStyle
): Xml.Element => {
  if (typeof part === "string") return runElement(context, { ...base, _tag: "Text", text: part })
  if (part._tag === "Text") return runElement(context, { ...base, ...part })
  if (part._tag === "Image") return imageRun(context, part)
  if (part._tag === "Field") {
    const instr = part.kind === "page" ? " PAGE " : " NUMPAGES "
    return el("w:fldSimple", { "w:instr": instr }, [
      runElement(context, { ...base, ...part.style, _tag: "Text", text: "1" })
    ])
  }
  const runs = Arr.map(
    inlines(part.content),
    (text) => inlineElement(context, text, { ...base, style: "Hyperlink" })
  )
  if (Str.startsWith("#")(part.url)) return el("w:hyperlink", { "w:anchor": Str.slice(1)(part.url) }, runs)
  const [pkg, id] = Opc.relateExternal(context.doc.package, context.doc.main, "hyperlink", part.url)
  context.doc = make(pkg, context.doc.main)
  const declared = root(context.doc).attributes["xmlns:r"] === r["xmlns:r"]
  return el("w:hyperlink", { ...(declared ? {} : r), "r:id": id }, runs)
}

const runElement = (context: Context, run: Text): Xml.Element =>
  el("w:r", {}, [
    ...group("w:rPr", [
      ...optional(run.style, (style) => val("w:rStyle", styleId(context, "character", style))),
      ...textProperties(run)
    ]),
    ...pipe(
      Str.split(/(\n|\t)/)(run.text),
      Arr.filter(Str.isNonEmpty),
      Arr.map((part) => part === "\n" ? el("w:br") : part === "\t" ? el("w:tab") : textElement(part))
    )
  ])

// The schema fixes the order of properties

const paragraphBorderSide = (side: "left" | "bottom", border: ParagraphBorder): Xml.Element =>
  el(`w:${side}`, {
    "w:val": "single",
    "w:sz": String(Math.round(border.width * 8)),
    "w:space": String(Math.round(border.space ?? 4)),
    "w:color": border.color
  })

const paragraphProperties = (
  format: ParagraphFormat & { readonly list?: number | undefined }
): ReadonlyArray<Xml.Element> => {
  const borders = [
    ...optional(format.leftBorder, (border) => paragraphBorderSide("left", border)),
    ...optional(format.bottomBorder, (border) => paragraphBorderSide("bottom", border))
  ]
  const spacing: { readonly [name: string]: string } = {
    ...(format.spaceBefore === undefined ? {} : { "w:before": twips(format.spaceBefore) }),
    ...(format.spaceAfter === undefined ? {} : { "w:after": twips(format.spaceAfter) }),
    ...(format.lineHeight === undefined
      ? {}
      : { "w:line": String(Math.round(format.lineHeight * 240)), "w:lineRule": "auto" })
  }
  const indent: { readonly [name: string]: string } = {
    ...(format.indent?.left === undefined ? {} : { "w:left": twips(format.indent.left) }),
    ...(format.indent?.right === undefined ? {} : { "w:right": twips(format.indent.right) })
  }
  return [
    ...flag("w:keepNext", format.keepWithNext),
    ...flag("w:keepLines", format.keepLines),
    ...flag("w:pageBreakBefore", format.pageBreakBefore),
    ...optional(format.list, (list) => el("w:numPr", {}, [val("w:ilvl", 0), val("w:numId", list)])),
    ...group("w:pBdr", borders),
    ...optional(format.fill, (fill) => el("w:shd", { "w:val": "clear", "w:color": "auto", "w:fill": fill })),
    ...(Record.keys(spacing).length === 0 ? [] : [el("w:spacing", spacing)]),
    ...(Record.keys(indent).length === 0 ? [] : [el("w:ind", indent)]),
    ...flag("w:contextualSpacing", format.contextualSpacing),
    ...optional(format.align, (align) => val("w:jc", align === "justify" ? "both" : align)),
    ...optional(format.outlineLevel, (level) => val("w:outlineLvl", level))
  ]
}

const textProperties = (style: TextStyle): ReadonlyArray<Xml.Element> => {
  const complex = (elements: ReadonlyArray<Xml.Element>) => style.complexScript === false ? [] : elements
  return [
    ...optional(
      style.font,
      (font) => el("w:rFonts", { "w:ascii": font, "w:hAnsi": font, "w:eastAsia": font, "w:cs": font })
    ),
    ...flag("w:b", style.bold),
    ...complex(flag("w:bCs", style.bold)),
    ...flag("w:i", style.italic),
    ...complex(flag("w:iCs", style.italic)),
    ...optional(style.color, (color) => val("w:color", color)),
    ...optional(style.size, (size) => val("w:sz", Math.round(size * 2))),
    ...complex(optional(style.size, (size) => val("w:szCs", Math.round(size * 2)))),
    ...optional(style.underline, (on) => val("w:u", on ? "single" : "none"))
  ]
}

// -- styles -----------------------------------------------------------------

const styles = (doc: Document): ReadonlyArray<Xml.Element> => {
  const path = Opc.related(doc.package, doc.main, "styles")[0]
  const xml = path === undefined ? undefined : Opc.getXml(doc.package, path)
  return xml === undefined ? [] : childrenNamed(xml, "w:style")
}

type StyleType = NonNullable<Style["type"]>

const styleName = (style: Xml.Element) => child(style, "w:name")?.attributes["w:val"]

const findStyle = (doc: Document, type: StyleType, name: string): Xml.Element | undefined => {
  const lower = Str.toLowerCase(name)
  return doc.pipe(
    styles,
    Arr.filter((style) => style.attributes["w:type"] === type && Str.toLowerCase(styleName(style) ?? "") === lower)
  )[0]
}

/** Finds a style by name, so that a document's own look wins, or adds the library's default for it. */
const styleId = (context: Context, type: StyleType, name: string): string => {
  const found = findStyle(context.doc, type, name)
  if (found !== undefined) return found.attributes["w:styleId"] ?? ""

  const defaults = Arr.filter(Record.toEntries(defaultStyles), ([, style]) => (style.type ?? "paragraph") === type)
  const fallback = Arr.filter(defaults, ([other]) => Str.toLowerCase(other) === Str.toLowerCase(name))[0]
  if (fallback !== undefined) return writeStyle(context, ...fallback)

  const own = context.doc.pipe(styles, Arr.filter((style) => style.attributes["w:type"] === type))
  const names = new Set([...Arr.map(own, (style) => styleName(style) ?? ""), ...Arr.map(defaults, ([other]) => other)])
  const message = `There is no ${type} style "${name}", only: ${Arr.join(names, ", ")}. Add it with setStyle`
  throw OfficeError.make({ reason: NotFound.make({ message }) })
}

/** Adds a style, or replaces the one that has the name, and returns its id. */
const writeStyle = (context: Context, name: string, style: Style): string => {
  const type = style.type ?? "paragraph"
  // This can add other styles, so it comes before choosing an id
  const properties = styleProperties(context, name, style)
  const ids = new Set(context.doc.pipe(styles, Arr.map((style) => style.attributes["w:styleId"])))
  const base = Arr.join(Arr.map(Str.split(" ")(name), Str.capitalize), "")
  let id = findStyle(context.doc, type, name)?.attributes["w:styleId"]
  for (let n = 1; id === undefined; n++) {
    const candidate = n === 1 ? base : `${base}${n}`
    if (!ids.has(candidate)) id = candidate
  }
  const added = el("w:style", { "w:type": type, "w:styleId": id }, properties)
  const isStyle = (node: Xml.Element) => node.name === "w:style" && node.attributes["w:styleId"] === id
  context.doc = updatePart(context.doc, "styles", emptyStyles, (xml) =>
    Arr.some(elements(xml), isStyle)
      ? mapChildren(xml, (node) => isStyle(node) ? withChildren(node, properties) : node)
      : withChildren(xml, [...xml.children, added]))
  return id
}

const styleProperties = (context: Context, name: string, style: Style): ReadonlyArray<Xml.Element> => {
  const type = style.type ?? "paragraph"
  // A style can name itself as the next one before it exists
  const reference = (other: string) =>
    Str.toLowerCase(other) === Str.toLowerCase(name) ? undefined : styleId(context, type, other)
  return [
    val("w:name", name),
    ...optional(style.basedOn === undefined ? undefined : reference(style.basedOn), (id) => val("w:basedOn", id)),
    ...optional(style.next === undefined ? undefined : reference(style.next), (id) => val("w:next", id)),
    ...(type === "paragraph" ? [el("w:qFormat")] : []),
    ...group("w:pPr", paragraphProperties(style)),
    ...group("w:rPr", textProperties(style)),
    ...group("w:tblPr", [...tableBorders(style), ...tablePadding(style)])
  ]
}

const emptyStyles = el("w:styles", w, [
  el("w:docDefaults", {}, [
    el("w:rPrDefault", {}, [el("w:rPr", {}, textProperties({ font: "Calibri", size: 11 }))]),
    el("w:pPrDefault", {}, [el("w:pPr", {}, paragraphProperties({ spaceAfter: 8, lineHeight: 259 / 240 }))])
  ]),
  el("w:style", { "w:type": "paragraph", "w:default": "1", "w:styleId": "Normal" }, [val("w:name", "Normal")])
])

const heading1: Style = {
  basedOn: "Normal",
  keepWithNext: true,
  spaceBefore: 12,
  spaceAfter: 4,
  outlineLevel: 0,
  bold: true,
  size: 18
}

const defaultStyles: { readonly [name: string]: Style } = {
  Normal: {},
  Title: { basedOn: "Normal", keepWithNext: true, spaceBefore: 0, spaceAfter: 4, bold: true, size: 28 },
  "heading 1": heading1,
  "heading 2": { ...heading1, outlineLevel: 1, size: 14 },
  "heading 3": { ...heading1, outlineLevel: 2, size: 12 },
  "List Paragraph": { basedOn: "Normal", contextualSpacing: true },
  Hyperlink: { type: "character", color: "0563C1", underline: true },
  "Table Grid": {
    type: "table",
    spaceAfter: 0,
    border: { color: "auto", width: 0.5 },
    padding: { left: 5.4, right: 5.4 }
  }
}

// -- lists ------------------------------------------------------------------

/** Finds a plain list definition of the document, so that new lists look like its own. */
const listDefinition = (numbering: Xml.Element, kind: List["kind"]): Xml.Element | undefined =>
  Arr.filter(childrenNamed(numbering, "w:abstractNum"), (definition) => {
    const level = child(definition, "w:lvl")
    const format = child(level, "w:numFmt")?.attributes["w:val"]
    const text = child(level, "w:lvlText")?.attributes["w:val"] ?? ""
    // A level that names a style numbers that style's paragraphs, such as headings
    if (level?.attributes["w:ilvl"] !== "0" || child(level, "w:pStyle") !== undefined) return false
    return kind === "bullet"
      ? format === "bullet" && Str.isNonEmpty(Str.trim(text))
      : format === "decimal" && text === "%1."
  })[0]

/** Adds a list with an id of its own, which is what restarts numbering at 1. */
const addList = (context: Context, kind: List["kind"]): number => {
  let id = 1
  context.doc = updatePart(context.doc, "numbering", el("w:numbering", w), (xml) => {
    const nextId = (name: string, attribute: string) =>
      Arr.reduce(childrenNamed(xml, name), 0, (max, node) => Math.max(max, Number(node.attributes[attribute]))) + 1
    id = nextId("w:num", "w:numId")
    const existing = listDefinition(xml, kind)
    const definition = existing ??
      el("w:abstractNum", { "w:abstractNumId": String(nextId("w:abstractNum", "w:abstractNumId")) }, [
        val("w:multiLevelType", "hybridMultilevel"),
        el("w:lvl", { "w:ilvl": "0" }, [
          val("w:start", 1),
          val("w:numFmt", kind === "bullet" ? "bullet" : "decimal"),
          val("w:lvlText", kind === "bullet" ? "•" : "%1."),
          val("w:lvlJc", "left"),
          el("w:pPr", {}, [el("w:ind", { "w:left": "720", "w:hanging": "360" })])
        ])
      ])
    const list = el("w:num", { "w:numId": String(id) }, [
      val("w:abstractNumId", definition.attributes["w:abstractNumId"] ?? ""),
      ...(kind === "bullet" ? [] : [el("w:lvlOverride", { "w:ilvl": "0" }, [val("w:startOverride", 1)])])
    ])
    // The schema fixes the order: definitions, then lists, then a cleanup marker
    const children = elements(xml)
    const isList = (node: Xml.Element) => node.name === "w:num"
    const isEnd = (node: Xml.Element) => node.name === "w:numIdMacAtCleanup"
    return withChildren(xml, [
      ...Arr.filter(children, (node) => !isList(node) && !isEnd(node)),
      ...(existing === undefined ? [definition] : []),
      ...Arr.filter(children, isList),
      list,
      ...Arr.filter(children, isEnd)
    ])
  })
  return id
}

const updatePart = (
  doc: Document,
  type: "styles" | "numbering",
  initial: Xml.Element,
  update: (xml: Xml.Element) => Xml.Element
): Document =>
  make(
    Opc.updateRelated(doc.package, doc.main, {
      path: `word/${type}.xml`,
      type,
      contentType: wordType(type),
      initial,
      update
    }),
    doc.main
  )

/**
 * Marks a document (such as one opened from a `.dotx` template) as a standard
 * `.docx` document by updating its main content type.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const asDocument = (self: Document): Document =>
  make(Opc.setContentType(self.package, self.main, wordType("document.main")), self.main)

/**
 * Reads a Word document.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode: (bytes: Uint8Array) => Effect.Effect<Document, OfficeError> = /*#__PURE__*/ Effect.fn(
  "Docx.decode"
)(
  function*(bytes: Uint8Array) {
    const doc = yield* openFile("Document", bytes, { root: "w:document", xmlns: "xmlns:w", namespace: w["xmlns:w"] })
    if (child(root(doc), "w:body") === undefined) {
      return yield* OfficeError.make({ reason: Unsupported.make({ message: "The document has no body" }) })
    }
    const pkg = yield* Opc.parseParts(doc.package, [
      ...textParts(doc.package, doc.main),
      ...Opc.related(doc.package, doc.main, "styles"),
      ...Opc.related(doc.package, doc.main, "numbering")
    ])
    return make(pkg, doc.main)
  }
)

/**
 * Writes a Word document.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (self: Document): Effect.Effect<Uint8Array, OfficeError> => Opc.encode(self.package)
