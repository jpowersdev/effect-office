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
import { dual } from "effect/Function"
import type * as Pipeable from "effect/Pipeable"
import * as Str from "effect/String"
import { makeFile, openFile } from "./internal/file.ts"
import * as Replace from "./internal/replace.ts"
import { child, childrenNamed, el, elements, mapChildren, ownText, withChildren } from "./internal/xml.ts"
import { OfficeError, Unsupported } from "./OfficeError.ts"
import * as Opc from "./Opc.ts"
import * as RichText from "./RichText.ts"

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
 * New content for a document.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Block = Paragraph | List | Table

/**
 * A paragraph, with the name of its style.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Paragraph {
  readonly _tag: "Paragraph"
  readonly content: RichText.Content
  readonly style?: string | undefined
}

/**
 * A bulleted or numbered list.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface List {
  readonly _tag: "List"
  readonly kind: "bullet" | "number"
  readonly items: ReadonlyArray<RichText.Content>
}

/**
 * A table, whose first row can be a header that repeats on each page.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Table {
  readonly _tag: "Table"
  readonly rows: ReadonlyArray<ReadonlyArray<RichText.Content>>
  readonly header: boolean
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
export const text = RichText.text

/**
 * Creates a paragraph.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const paragraph = (content: RichText.Content, options?: {
  readonly style?: string | undefined
}): Paragraph => ({ _tag: "Paragraph", content, style: options?.style })

/**
 * Creates a document title.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const title = (content: RichText.Content): Paragraph => paragraph(content, { style: "Title" })

/**
 * Creates a heading.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const heading = (level: 1 | 2 | 3, content: RichText.Content): Paragraph =>
  paragraph(content, { style: `heading ${level}` })

/**
 * Creates a bulleted list.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const bullets = (items: ReadonlyArray<RichText.Content>): List => ({ _tag: "List", kind: "bullet", items })

/**
 * Creates a numbered list, which starts at 1.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const numbered = (items: ReadonlyArray<RichText.Content>): List => ({ _tag: "List", kind: "number", items })

/**
 * Creates a table. Short rows are filled with empty cells.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const table = (rows: ReadonlyArray<ReadonlyArray<RichText.Content>>, options?: {
  readonly header?: boolean | undefined
}): Table => ({ _tag: "Table", rows, header: options?.header ?? false })

const w = { "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main" }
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
export const empty: Document = make(
  Opc.addPart(Opc.empty, "", {
    path: "word/document.xml",
    type: "officeDocument",
    contentType: wordType("document.main"),
    xml: el("w:document", w, [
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
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (blocks: ReadonlyArray<Block | Node>): (self: Document) => Document
  (self: Document, blocks: ReadonlyArray<Block | Node>): Document
} = dual(2, (self: Document, blocks: ReadonlyArray<Block | Node>): Document => {
  const [doc, added] = renderAll(self, blocks)
  return setContent(doc, [...bodyOf(doc).content, ...added])
})

/**
 * Replaces each top-level block with the blocks that `f` returns for it.
 *
 * **Details**
 *
 * `[node]` keeps a block, `[]` removes it, and `[node, paragraph("…")]` inserts
 * after it.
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
} = dual(2, (self: Document, f: (node: Node) => ReadonlyArray<Block | Node>): Document => {
  const [doc, content] = renderAll(self, Arr.flatMap(nodes(self), (node) => f(node)))
  return setContent(doc, content)
})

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
} = dual(3, (self: Document, search: string, replacement: string): Document =>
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

type Rendered = readonly [Document, ReadonlyArray<Xml.Element>]

const setContent = (doc: Document, content: ReadonlyArray<Xml.Element>): Document => {
  const { body, end } = bodyOf(doc)
  const next = mapChildren(root(doc), (node) => node === body ? withChildren(body, [...content, ...end]) : node)
  return make(Opc.setXml(doc.package, doc.main, next), doc.main)
}

const renderAll = (doc: Document, blocks: ReadonlyArray<Block | Node>): Rendered =>
  Arr.reduce(blocks, [doc, []] as Rendered, ([doc, out], block) => {
    const [next, added] = render(doc, block)
    return [next, [...out, ...added]]
  })

// Blocks name styles and lists; rendering finds or adds them in the document
const render = (doc: Document, block: Block | Node): Rendered => {
  switch (block._tag) {
    case "Node":
      return [doc, [block.element]]
    case "Paragraph": {
      if (block.style === undefined) return [doc, [paragraphElement(block.content)]]
      const [next, id] = ensureStyle(doc, "paragraph", block.style)
      return [next, [paragraphElement(block.content, [val("w:pStyle", id)])]]
    }
    case "List": {
      const [styled, style] = ensureStyle(doc, "paragraph", "List Paragraph")
      const [next, list] = addList(styled, block.kind)
      const properties = [val("w:pStyle", style), el("w:numPr", {}, [val("w:ilvl", 0), val("w:numId", list)])]
      return [next, Arr.map(block.items, (item) => paragraphElement(item, properties))]
    }
    case "Table": {
      const [next, style] = ensureStyle(doc, "table", "Table Grid")
      const columns = Math.max(1, ...Arr.map(block.rows, (row) => row.length))
      const width = String(Math.floor(9360 / columns))
      return [next, [
        el("w:tbl", {}, [
          el("w:tblPr", {}, [val("w:tblStyle", style), el("w:tblW", { "w:w": "5000", "w:type": "pct" })]),
          el("w:tblGrid", {}, Arr.makeBy(columns, () => el("w:gridCol", { "w:w": width }))),
          ...Arr.map(block.rows, (row, index) => {
            const header = block.header && index === 0
            return el("w:tr", {}, [
              ...(header ? [el("w:trPr", {}, [el("w:tblHeader")])] : []),
              ...Arr.makeBy(columns, (column) =>
                el("w:tc", {}, [
                  el("w:tcPr", {}, [el("w:tcW", { "w:w": width, "w:type": "dxa" })]),
                  paragraphElement(row[column] ?? "", [], header ? { bold: true } : {})
                ]))
            ])
          })
        ])
      ]]
    }
  }
}

const paragraphElement = (
  content: RichText.Content,
  properties: ReadonlyArray<Xml.Element> = [],
  base: RichText.TextStyle = {}
): Xml.Element =>
  el("w:p", {}, [
    ...(properties.length === 0 ? [] : [el("w:pPr", {}, properties)]),
    ...Arr.map(RichText.toTexts(content), (run) => runElement({ ...base, ...run }))
  ])

const runElement = (run: RichText.Text): Xml.Element => {
  const properties = [
    ...(run.bold === true ? [el("w:b")] : []),
    ...(run.italic === true ? [el("w:i")] : []),
    ...(run.color === undefined ? [] : [val("w:color", run.color)]),
    ...(run.size === undefined ? [] : [val("w:sz", run.size * 2)]),
    ...(run.underline === true ? [val("w:u", "single")] : [])
  ]
  const parts = Arr.filter(Str.split(/(\n|\t)/)(run.text), Str.isNonEmpty)
  return el("w:r", {}, [
    ...(properties.length === 0 ? [] : [el("w:rPr", {}, properties)]),
    ...Arr.map(parts, (part) => part === "\n" ? el("w:br") : part === "\t" ? el("w:tab") : textElement(part))
  ])
}

// -- styles -----------------------------------------------------------------

const styles = (doc: Document): ReadonlyArray<Xml.Element> => {
  const path = Opc.related(doc.package, doc.main, "styles")[0]
  const xml = path === undefined ? undefined : Opc.getXml(doc.package, path)
  return xml === undefined ? [] : childrenNamed(xml, "w:style")
}

const styleName = (style: Xml.Element) => child(style, "w:name")?.attributes["w:val"]

/** Finds a style by name, so that a document's own look wins, or adds a default one. */
const ensureStyle = (doc: Document, type: "paragraph" | "table", name: string): readonly [Document, string] => {
  const existing = styles(doc)
  const lower = Str.toLowerCase(name)
  const found = Arr.filter(
    existing,
    (style) => style.attributes["w:type"] === type && Str.toLowerCase(styleName(style) ?? "") === lower
  )[0]
  if (found !== undefined) return [doc, found.attributes["w:styleId"] ?? ""]

  const ids = new Set(Arr.map(existing, (style) => style.attributes["w:styleId"]))
  const base = Arr.join(Arr.map(Str.split(" ")(name), Str.capitalize), "")
  let id = base
  for (let n = 2; ids.has(id); n++) id = `${base}${n}`
  const style = el("w:style", { "w:type": type, "w:styleId": id }, [val("w:name", name), ...defaultStyle(name)])
  return [updatePart(doc, "styles", emptyStyles, (xml) => withChildren(xml, [...xml.children, style])), id]
}

const emptyStyles = el("w:styles", w, [
  el("w:docDefaults", {}, [
    el("w:rPrDefault", {}, [
      el("w:rPr", {}, [
        el("w:rFonts", { "w:ascii": "Calibri", "w:hAnsi": "Calibri", "w:eastAsia": "Calibri", "w:cs": "Calibri" }),
        val("w:sz", 22)
      ])
    ]),
    el("w:pPrDefault", {}, [
      el("w:pPr", {}, [el("w:spacing", { "w:after": "160", "w:line": "259", "w:lineRule": "auto" })])
    ])
  ]),
  el("w:style", { "w:type": "paragraph", "w:default": "1", "w:styleId": "Normal" }, [val("w:name", "Normal")])
])

const defaultStyle = (name: string): ReadonlyArray<Xml.Element> => {
  const headingStyle = (size: number, level?: number) => [
    val("w:qFormat", 1),
    el("w:pPr", {}, [
      el("w:keepNext"),
      el("w:spacing", { "w:before": level === undefined ? "0" : "240", "w:after": "80" }),
      ...(level === undefined ? [] : [val("w:outlineLvl", level)])
    ]),
    el("w:rPr", {}, [el("w:b"), val("w:sz", size * 2)])
  ]
  switch (name) {
    case "Title":
      return headingStyle(28)
    case "heading 1":
      return headingStyle(18, 0)
    case "heading 2":
      return headingStyle(14, 1)
    case "heading 3":
      return headingStyle(12, 2)
    case "List Paragraph":
      return [el("w:pPr", {}, [el("w:contextualSpacing")])]
    case "Table Grid":
      return [
        el("w:pPr", {}, [el("w:spacing", { "w:after": "0" })]),
        el("w:tblPr", {}, [
          el(
            "w:tblBorders",
            {},
            Arr.map(
              ["top", "left", "bottom", "right", "insideH", "insideV"],
              (side) => el(`w:${side}`, { "w:val": "single", "w:sz": "4", "w:space": "0", "w:color": "auto" })
            )
          ),
          el("w:tblCellMar", {}, [
            el("w:left", { "w:w": "108", "w:type": "dxa" }),
            el("w:right", { "w:w": "108", "w:type": "dxa" })
          ])
        ])
      ]
    default:
      return []
  }
}

// -- lists ------------------------------------------------------------------

/** Each list gets its own definition, which is what restarts numbering at 1. */
const addList = (doc: Document, kind: "bullet" | "number"): readonly [Document, number] => {
  let id = 1
  const next = updatePart(doc, "numbering", el("w:numbering", w), (xml) => {
    const nextId = (name: string, attribute: string) =>
      Arr.reduce(childrenNamed(xml, name), 0, (max, node) => Math.max(max, Number(node.attributes[attribute]))) + 1
    const abstractId = nextId("w:abstractNum", "w:abstractNumId")
    id = nextId("w:num", "w:numId")
    const definition = el("w:abstractNum", { "w:abstractNumId": String(abstractId) }, [
      val("w:multiLevelType", "hybridMultilevel"),
      el("w:lvl", { "w:ilvl": "0" }, [
        val("w:start", 1),
        val("w:numFmt", kind === "bullet" ? "bullet" : "decimal"),
        val("w:lvlText", kind === "bullet" ? "•" : "%1."),
        val("w:lvlJc", "left"),
        el("w:pPr", {}, [el("w:ind", { "w:left": "720", "w:hanging": "360" })])
      ])
    ])
    const list = el("w:num", { "w:numId": String(id) }, [val("w:abstractNumId", abstractId)])
    // The schema fixes the order: definitions, then lists, then a cleanup marker
    const children = elements(xml)
    const isList = (node: Xml.Element) => node.name === "w:num"
    const isEnd = (node: Xml.Element) => node.name === "w:numIdMacAtCleanup"
    return withChildren(xml, [
      ...Arr.filter(children, (node) => !isList(node) && !isEnd(node)),
      definition,
      ...Arr.filter(children, isList),
      list,
      ...Arr.filter(children, isEnd)
    ])
  })
  return [next, id]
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
 * Reads a Word document.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode: (bytes: Uint8Array) => Effect.Effect<Document, OfficeError> = Effect.fn("Docx.decode")(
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
