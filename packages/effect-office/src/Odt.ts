/**
 * Create, read, and edit OpenDocument Text (`.odt`) files.
 *
 * A `Document` is an immutable value backed by its OpenDocument package.
 * Existing blocks come back as `Node` values keeping their original XML
 * untouched when kept or reordered via `flatMap`.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import { dual } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Pipeable from "effect/Pipeable"
import * as Str from "effect/String"
import { inspectImage } from "./internal/images.ts"
import { mathText } from "./internal/math.ts"
import { texToMathml } from "./internal/mathml.ts"
import {
  addOdfFormula,
  addOdfMedia,
  collectOdfText,
  decodeOdf,
  encodeOdf,
  ensureOdfNamespaces,
  formulasAsText,
  getBody,
  getStylesXml,
  makeOdfBudget,
  makeOdfPackage,
  mapBody,
  type OdfExpansionBudget,
  type OdfMetadata,
  type OdfPackage,
  readOdfMetadata,
  readOdfTableGrid,
  replaceOdfText,
  setStylesXml,
  writeOdfMetadata
} from "./internal/odf.ts"
import { child, childrenNamed, descendants, el, elements, mapChildren, withChildren } from "./internal/xml.ts"
import { OfficeError, Unsupported } from "./OfficeError.ts"

const mimeType = "application/vnd.oasis.opendocument.text"

/**
 * Document metadata stored in `meta.xml`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type Metadata = OdfMetadata

/**
 * An inline hyperlink (`text:a`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Link {
  readonly _tag: "Link"
  readonly text: string
  readonly url: string
}

/**
 * An inline footnote (`text:note`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Footnote {
  readonly _tag: "Footnote"
  readonly citation: string
  readonly text: string
}

/**
 * An equation, as TeX. With `display` it is on a line of its own, and larger.
 *
 * @stability experimental
 * @category models
 * @since 0.10.0
 */
export interface Equation {
  readonly _tag: "Equation"
  readonly tex: string
  readonly display?: boolean | undefined
}

/**
 * Inline content inside a paragraph.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type Inline = string | Link | Footnote | Equation

/**
 * A heading block (`text:h`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Heading {
  readonly _tag: "Heading"
  readonly level: 1 | 2 | 3 | 4 | 5 | 6
  readonly text: string
}

/**
 * A paragraph block (`text:p`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Paragraph {
  readonly _tag: "Paragraph"
  readonly text: string
  readonly inlines?: ReadonlyArray<Inline> | undefined
}

/**
 * A list item, optionally containing nested child items.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type ListItem =
  | string
  | {
    readonly text: string
    readonly items?: ReadonlyArray<ListItem> | undefined
    readonly ordered?: boolean | undefined
  }

/**
 * A list block (`text:list`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface List {
  readonly _tag: "List"
  readonly ordered: boolean
  readonly items: ReadonlyArray<ListItem>
}

/**
 * A table cell with optional `colSpan` and `rowSpan`. `blocks` are shown in place of `text`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface TableCell {
  readonly _tag: "TableCell"
  readonly text: string
  readonly blocks?: ReadonlyArray<Block> | undefined
  readonly colSpan?: number | undefined
  readonly rowSpan?: number | undefined
}

/**
 * A table block (`table:table`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Table {
  readonly _tag: "Table"
  readonly rows: ReadonlyArray<ReadonlyArray<string | TableCell>>
  readonly header?: boolean | undefined
}

/**
 * An embedded PNG or JPEG image block (`draw:frame` / `draw:image`).
 *
 * **Details**
 *
 * `width` and `height` are in centimeters (default width `10` cm). When
 * `height` is omitted, it follows the image's aspect ratio.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Image {
  readonly _tag: "Image"
  readonly bytes: Uint8Array
  readonly width?: number | undefined
  readonly height?: number | undefined
  readonly alt?: string | undefined
}

/**
 * New content for an OpenDocument text document.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Block = Heading | Paragraph | List | Table | Image

/**
 * A footnote read from an `.odt` document.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface FootnoteInfo {
  readonly id: string | undefined
  readonly citation: string
  readonly text: string
}

/**
 * A top-level block currently in a document, preserving its underlying XML.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Node {
  readonly _tag: "Node"
  readonly kind: "Heading" | "Paragraph" | "List" | "Table" | "Other"
  readonly level?: number | undefined
  readonly text: string
  readonly element: Xml.Element
}

/**
 * An immutable OpenDocument Text (`.odt`) document.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Document extends Pipeable.Pipeable {
  readonly _tag: "OdtDocument"
  readonly pkg: OdfPackage
}

const make = (pkg: OdfPackage): Document => ({
  _tag: "OdtDocument",
  pkg,
  pipe() {
    return Pipeable.pipeArguments(this, arguments)
  }
})

/**
 * An empty OpenDocument Text document.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: Document = make(makeOdfPackage(mimeType, "office:text"))

/**
 * Creates a heading block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const heading = (level: 1 | 2 | 3 | 4 | 5 | 6, text: string): Heading => ({ _tag: "Heading", level, text })

/**
 * Creates an inline hyperlink for use inside `Odt.paragraph`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const link = (text: string, url: string): Link => ({ _tag: "Link", text, url })

/**
 * Creates an inline footnote for use inside `Odt.paragraph`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const footnote = (citation: string, text: string): Footnote => ({ _tag: "Footnote", citation, text })

/**
 * Creates an equation from TeX for use inside `Odt.paragraph`. It is written as a formula, which
 * LibreOffice shows and edits as one of its own.
 *
 * @stability experimental
 * @category constructors
 * @since 0.10.0
 */
export const equation = (tex: string, options?: { readonly display?: boolean | undefined }): Equation => ({
  _tag: "Equation",
  tex,
  ...options
})

/**
 * Creates a paragraph block from plain text or inline segments (`string`, `link`, `footnote`, `equation`).
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const paragraph = (content: string | ReadonlyArray<Inline>): Paragraph => {
  if (typeof content === "string") return { _tag: "Paragraph", text: content }
  const plain = Arr.join(
    Arr.map(content, (seg) => {
      if (typeof seg === "string") return seg
      return seg._tag === "Link" ? seg.text : seg._tag === "Equation" ? mathText(seg.tex) : seg.citation
    }),
    ""
  )
  return { _tag: "Paragraph", text: plain, inlines: content }
}

/**
 * Creates a bulleted list block (supports nested items).
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const bullets = (items: ReadonlyArray<ListItem>): List => ({ _tag: "List", ordered: false, items })

/**
 * Creates a numbered list block (supports nested items).
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const numbered = (items: ReadonlyArray<ListItem>): List => ({ _tag: "List", ordered: true, items })

/**
 * Creates a table cell for `Odt.table` that spans columns or rows, or holds blocks such as
 * paragraphs, lists, images and other tables.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const cell = (
  content: string | ReadonlyArray<Block>,
  options?: { readonly colSpan?: number | undefined; readonly rowSpan?: number | undefined }
): TableCell =>
  typeof content === "string"
    ? { _tag: "TableCell", text: content, ...options }
    : { _tag: "TableCell", text: "", blocks: content, ...options }

/**
 * Creates a table block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const table = (
  rows: ReadonlyArray<ReadonlyArray<string | TableCell>>,
  options?: { readonly header?: boolean | undefined }
): Table => ({ _tag: "Table", rows, ...options })

/**
 * Creates an embedded PNG or JPEG image block. Dimensions are in centimeters.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const image = (
  bytes: Uint8Array,
  options?: {
    readonly width?: number | undefined
    readonly height?: number | undefined
    readonly alt?: string | undefined
  }
): Image => ({ _tag: "Image", bytes, ...options })

const renderList = (ordered: boolean, items: ReadonlyArray<ListItem>): Xml.Element =>
  el(
    "text:list",
    { "text:style-name": ordered ? "Numbering_20_123" : "List_20_1" },
    Arr.map(items, (item) => {
      if (typeof item === "string") {
        return el("text:list-item", {}, [el("text:p", {}, [item])])
      }
      return el("text:list-item", {}, [
        el("text:p", {}, [item.text]),
        ...(item.items !== undefined && item.items.length > 0
          ? [renderList(item.ordered ?? ordered, item.items)]
          : [])
      ])
    })
  )

const renderInlines = (
  pkg: OdfPackage,
  inlines: ReadonlyArray<Inline>,
  footnoteCounter: { next: number }
): readonly [OdfPackage, ReadonlyArray<Xml.Element | string>] => {
  let current = pkg
  const nodes = Arr.map(inlines, (seg): Xml.Element | string => {
    if (typeof seg === "string") return seg
    if (seg._tag === "Link") {
      return el("text:a", { "xlink:type": "simple", "xlink:href": seg.url }, [seg.text])
    }
    if (seg._tag === "Equation") {
      const [next, path] = addOdfFormula(current, texToMathml(seg.tex, seg.display === true))
      current = next
      return el("draw:frame", {
        "text:anchor-type": "as-char",
        "style:vertical-pos": "middle",
        "style:vertical-rel": "text"
      }, [
        el("draw:object", {
          "xlink:href": `./${path}`,
          "xlink:type": "simple",
          "xlink:show": "embed",
          "xlink:actuate": "onLoad"
        })
      ])
    }
    return el("text:note", { "text:id": `ftn${footnoteCounter.next++}`, "text:note-class": "footnote" }, [
      el("text:note-citation", {}, [seg.citation]),
      el("text:note-body", {}, [el("text:p", {}, [seg.text])])
    ])
  })
  return [current, nodes] as const
}

const maxOdtColSpan = 1024
const maxOdtRowSpan = 100_000
const maxOdtCoveredCells = 500_000

const parseOdtSpan = (n: number | undefined, max: number): number => {
  if (n === undefined) return 1
  if (!Number.isFinite(n) || n > max) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: `Table span must be a finite number <= ${max}, got ${n}` })
    })
  }
  return Math.max(1, Math.trunc(n))
}

const renderTable = (
  tbl: Table,
  renderBlocks: (blocks: ReadonlyArray<Block>) => ReadonlyArray<Xml.Element>
): Xml.Element => {
  const isCell = (c: string | TableCell): c is TableCell => typeof c !== "string"
  const occupied = new Set<string>()
  let cols = 1
  let coveredCount = 0
  let authoredCells = 0
  for (let r = 0; r < tbl.rows.length; r++) {
    const row = tbl.rows[r]!
    authoredCells += row.length
    let c = 0
    for (const entry of row) {
      while (occupied.has(`${r},${c}`)) c++
      const rawCs = isCell(entry) ? parseOdtSpan(entry.colSpan, maxOdtColSpan) : 1
      let cs = 1
      while (cs < rawCs && !occupied.has(`${r},${c + cs}`)) cs++
      const rs = isCell(entry)
        ? Num.clamp(parseOdtSpan(entry.rowSpan, maxOdtRowSpan), { minimum: 1, maximum: tbl.rows.length - r })
        : 1
      const addedCovered = rs * cs - 1
      if (addedCovered > maxOdtCoveredCells - coveredCount) {
        throw OfficeError.make({
          reason: Unsupported.make({
            message: `Table spans exceed the maximum covered cell limit (${maxOdtCoveredCells})`
          })
        })
      }
      coveredCount += addedCovered
      for (let dr = 0; dr < rs; dr++) {
        for (let dc = 0; dc < cs; dc++) {
          if (dr === 0 && dc === 0) continue
          occupied.add(`${r + dr},${c + dc}`)
        }
      }
      c += cs
      if (c > cols) cols = c
    }
  }
  if (tbl.rows.length > 0 && cols > Math.floor((authoredCells + maxOdtCoveredCells) / tbl.rows.length)) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message:
          `Table grid (${tbl.rows.length} rows x ${cols} columns) exceeds the maximum implicit padding limit (${maxOdtCoveredCells} cells)`
      })
    })
  }
  const covered = new Set<string>()
  const rowEls = Arr.map(tbl.rows, (row, rIdx) => {
    const cells: Array<Xml.Element> = []
    let src = 0
    for (let c = 0; c < cols; c++) {
      const key = `${rIdx},${c}`
      if (covered.has(key)) {
        cells.push(el("table:covered-table-cell"))
        continue
      }
      const entry = row[src++] ?? ""
      const text = isCell(entry) ? entry.text : entry
      const maxCs = Num.clamp(isCell(entry) ? parseOdtSpan(entry.colSpan, maxOdtColSpan) : 1, {
        minimum: 1,
        maximum: cols - c
      })
      let colSpan = 1
      while (colSpan < maxCs && !covered.has(`${rIdx},${c + colSpan}`)) colSpan++
      const rowSpan = Num.clamp(isCell(entry) ? parseOdtSpan(entry.rowSpan, maxOdtRowSpan) : 1, {
        minimum: 1,
        maximum: tbl.rows.length - rIdx
      })
      for (let dr = 0; dr < rowSpan; dr++) {
        for (let dc = 0; dc < colSpan; dc++) {
          if (dr === 0 && dc === 0) continue
          covered.add(`${rIdx + dr},${c + dc}`)
        }
      }
      const attrs: { readonly [name: string]: string } = {
        "office:value-type": "string",
        ...(colSpan > 1 ? { "table:number-columns-spanned": String(colSpan) } : {}),
        ...(rowSpan > 1 ? { "table:number-rows-spanned": String(rowSpan) } : {})
      }
      const blocks = isCell(entry) && entry.blocks !== undefined && entry.blocks.length > 0 ? entry.blocks : undefined
      cells.push(
        el("table:table-cell", attrs, blocks === undefined ? [el("text:p", {}, [text])] : renderBlocks(blocks))
      )
    }
    return el("table:table-row", {}, cells)
  })
  const bodyRows = tbl.header === true && rowEls.length > 0
    ? [el("table:table-header-rows", {}, [rowEls[0]!]), ...rowEls.slice(1)]
    : rowEls
  return el("table:table", {}, [
    el("table:table-column", { "table:number-columns-repeated": String(cols) }),
    ...bodyRows
  ])
}

const renderBlockWithPkg = (
  pkg: OdfPackage,
  item: Block | Node,
  footnoteCounter: { next: number }
): readonly [OdfPackage, Xml.Element] => {
  switch (item._tag) {
    case "Node":
      return [pkg, item.element] as const
    case "Heading":
      return [pkg, el("text:h", { "text:outline-level": String(item.level) }, [item.text])] as const
    case "Paragraph": {
      if (item.inlines === undefined) return [pkg, el("text:p", {}, [item.text])] as const
      const [next, children] = renderInlines(pkg, item.inlines, footnoteCounter)
      return [next, el("text:p", {}, children)] as const
    }
    case "List":
      return [pkg, renderList(item.ordered, item.items)] as const
    case "Table": {
      let current = pkg
      const table = renderTable(item, (blocks) =>
        Arr.map(blocks, (block) => {
          const [next, element] = renderBlockWithPkg(current, block, footnoteCounter)
          current = next
          return element
        }))
      return [current, table] as const
    }
    case "Image": {
      const info = inspectImage(item.bytes)
      const width = item.width ?? 10
      const height = item.height ?? width * (info.height / info.width)
      const [nextPkg, mediaPath] = addOdfMedia(pkg, item.bytes, info.extension, info.contentType)
      const frame = el(
        "draw:frame",
        {
          "text:anchor-type": "as-char",
          "svg:width": `${width.toFixed(2)}cm`,
          "svg:height": `${height.toFixed(2)}cm`
        },
        [
          el("draw:image", {
            "xlink:href": mediaPath,
            "xlink:type": "simple",
            "xlink:show": "embed",
            "xlink:actuate": "onLoad"
          }),
          ...(item.alt === undefined ? [] : [el("svg:desc", {}, [item.alt])])
        ]
      )
      return [nextPkg, el("text:p", {}, [frame])] as const
    }
  }
}

const nodeText = (elem: Xml.Element, budget: OdfExpansionBudget): string => {
  if (elem.name === "table:table") {
    return Arr.join(Arr.map(readOdfTableGrid(elem, budget), (row) => Arr.join(row, "\t")), "\n")
  }
  if (elem.name === "text:list") {
    return Arr.join(
      Arr.map(descendants(elem, "text:p"), (p) => collectOdfText(p, budget)),
      "\n"
    )
  }
  return collectOdfText(elem, budget)
}

/**
 * Lists top-level content blocks of an `.odt` document.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const nodes = (doc: Document): ReadonlyArray<Node> => {
  const body = getBody(doc.pkg, "office:text")
  const budget = makeOdfBudget()
  return Arr.flatMap(elements(body), (element): ReadonlyArray<Node> => {
    if (element.name === "text:sequence-decls") return []
    const kind: Node["kind"] = element.name === "text:h"
      ? "Heading"
      : element.name === "text:p"
      ? "Paragraph"
      : element.name === "text:list"
      ? "List"
      : element.name === "table:table"
      ? "Table"
      : "Other"
    const levelRaw = element.attributes["text:outline-level"]
    const level = levelRaw === undefined ? undefined : Option.getOrUndefined(Num.parse(levelRaw))
    return [{
      _tag: "Node",
      kind,
      ...(level === undefined ? {} : { level }),
      text: nodeText(formulasAsText(doc.pkg, element), budget),
      element
    }]
  })
}

/**
 * Reads all footnotes (`text:note`) in the document.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const footnotes = (doc: Document): ReadonlyArray<FootnoteInfo> => {
  const budget = makeOdfBudget()
  return Arr.map(descendants(getBody(doc.pkg, "office:text"), "text:note"), (note): FootnoteInfo => {
    const cit = child(note, "text:note-citation")
    const body = child(note, "text:note-body")
    return {
      id: note.attributes["text:id"],
      citation: cit === undefined ? "" : collectOdfText(cit, budget),
      text: body === undefined ? "" : Str.trim(collectOdfText(body, budget))
    }
  })
}

/**
 * Reads the document's metadata (`meta.xml`).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const metadata = (doc: Document): Metadata => readOdfMetadata(doc.pkg)

/**
 * Updates the document's metadata (`meta.xml`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setMetadata: {
  (meta: Metadata): (self: Document) => Document
  (self: Document, meta: Metadata): Document
} = dual(
  2,
  (self: Document, meta: Metadata): Document => make(writeOdfMetadata(self.pkg, meta))
)

const readMasterPart = (doc: Document, tag: "style:header" | "style:footer"): string | undefined => {
  const styles = getStylesXml(doc.pkg)
  const masterStyles = child(styles, "office:master-styles")
  const page = masterStyles === undefined ? undefined : childrenNamed(masterStyles, "style:master-page")[0]
  const part = page === undefined ? undefined : child(page, tag)
  return part === undefined ? undefined : collectOdfText(part, makeOdfBudget())
}

const setMasterPart = (self: Document, tag: "style:header" | "style:footer", text: string): Document => {
  const styles = getStylesXml(self.pkg)
  const partEl = el(tag, {}, [el("text:p", {}, [text])])
  const masterStyles = child(styles, "office:master-styles")
  const updateMasterPage = (page: Xml.Element): Xml.Element => {
    const others = Arr.filter(page.children, (c) => typeof c === "string" || c.name !== tag)
    return withChildren(page, [...others, partEl])
  }
  const updatedStyles = masterStyles === undefined
    ? withChildren(styles, [
      ...styles.children,
      el("office:master-styles", {}, [el("style:master-page", { "style:name": "Standard" }, [partEl])])
    ])
    : mapChildren(styles, (node) => {
      if (node.name !== "office:master-styles") return node
      const pages = childrenNamed(node, "style:master-page")
      if (pages.length === 0) {
        return withChildren(node, [
          ...node.children,
          el("style:master-page", { "style:name": "Standard" }, [partEl])
        ])
      }
      let updatedFirst = false
      return mapChildren(node, (p) => {
        if (!updatedFirst && p.name === "style:master-page") {
          updatedFirst = true
          return updateMasterPage(p)
        }
        return p
      })
    })
  return make(
    setStylesXml(
      self.pkg,
      ensureOdfNamespaces(updatedStyles, [
        partEl,
        el("style:master-page", { "style:name": "Standard" }),
        el("office:master-styles")
      ])
    )
  )
}

/**
 * Reads the document's page header text from `styles.xml`, if present.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const header = (doc: Document): string | undefined => readMasterPart(doc, "style:header")

/**
 * Reads the document's page footer text from `styles.xml`, if present.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const footer = (doc: Document): string | undefined => readMasterPart(doc, "style:footer")

/**
 * Sets the page header text in `styles.xml`.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setHeader: {
  (text: string): (self: Document) => Document
  (self: Document, text: string): Document
} = dual(2, (self: Document, text: string): Document => setMasterPart(self, "style:header", text))

/**
 * Sets the page footer text in `styles.xml`.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setFooter: {
  (text: string): (self: Document) => Document
  (self: Document, text: string): Document
} = dual(2, (self: Document, text: string): Document => setMasterPart(self, "style:footer", text))

/**
 * Appends blocks to the end of an `.odt` document.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (blocks: ReadonlyArray<Block | Node>): (self: Document) => Document
  (self: Document, blocks: ReadonlyArray<Block | Node>): Document
} = dual(2, (self: Document, blocks: ReadonlyArray<Block | Node>): Document => {
  let pkg = self.pkg
  const footnoteCounter = { next: descendants(getBody(pkg, "office:text"), "text:note").length + 1 }
  const rendered: Array<Xml.Element> = []
  for (const block of blocks) {
    const [nextPkg, element] = renderBlockWithPkg(pkg, block, footnoteCounter)
    pkg = nextPkg
    rendered.push(element)
  }
  return make(
    mapBody(
      pkg,
      "office:text",
      (body) => ({
        ...body,
        children: [...body.children, ...rendered]
      }),
      rendered
    )
  )
})

/**
 * Replaces each top-level block with the blocks returned by `f`.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const flatMap: {
  (f: (node: Node) => ReadonlyArray<Block | Node>): (self: Document) => Document
  (self: Document, f: (node: Node) => ReadonlyArray<Block | Node>): Document
} = dual(2, (self: Document, f: (node: Node) => ReadonlyArray<Block | Node>): Document => {
  let pkg = self.pkg
  const footnoteCounter = { next: descendants(getBody(pkg, "office:text"), "text:note").length + 1 }
  const next: Array<Xml.Element> = []
  for (const node of nodes(self)) {
    for (const replacement of f(node)) {
      const [nextPkg, element] = renderBlockWithPkg(pkg, replacement, footnoteCounter)
      pkg = nextPkg
      next.push(element)
    }
  }
  return make(
    mapBody(
      pkg,
      "office:text",
      (body) => ({
        ...body,
        children: [
          ...Arr.filter(elements(body), (e) => e.name === "text:sequence-decls"),
          ...next
        ]
      }),
      next
    )
  )
})

/**
 * Replaces all occurrences of `search` across text content in `content.xml`.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const replaceText: {
  (search: string, replacement: string): (self: Document) => Document
  (self: Document, search: string, replacement: string): Document
} = dual(
  3,
  (self: Document, search: string, replacement: string): Document =>
    make(mapBody(self.pkg, "office:text", (body) => replaceOdfText(body, search, replacement)))
)

/**
 * Reads an OpenDocument Text (`.odt`) file.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode = (bytes: Uint8Array): Effect.Effect<Document, OfficeError> =>
  Effect.map(decodeOdf(bytes, mimeType, "office:text"), make)

/**
 * Writes an OpenDocument Text (`.odt`) file.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (self: Document): Effect.Effect<Uint8Array, OfficeError> => encodeOdf(self.pkg)
