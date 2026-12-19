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
import {
  collectOdfText,
  decodeOdf,
  encodeOdf,
  getBody,
  makeOdfPackage,
  mapBody,
  type OdfPackage,
  replaceOdfText
} from "./internal/odf.ts"
import { childrenNamed, el, elements } from "./internal/xml.ts"
import type { OfficeError } from "./OfficeError.ts"

const mimeType = "application/vnd.oasis.opendocument.text"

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
  readonly items: ReadonlyArray<string>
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
  readonly rows: ReadonlyArray<ReadonlyArray<string>>
}

/**
 * New content for an OpenDocument text document.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Block = Heading | Paragraph | List | Table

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
export const empty: Document = /*#__PURE__*/ make(makeOdfPackage(mimeType, "office:text"))

/**
 * Creates a heading block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const heading = (level: 1 | 2 | 3 | 4 | 5 | 6, text: string): Heading => ({ _tag: "Heading", level, text })

/**
 * Creates a paragraph block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const paragraph = (text: string): Paragraph => ({ _tag: "Paragraph", text })

/**
 * Creates a bulleted list block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const bullets = (items: ReadonlyArray<string>): List => ({ _tag: "List", ordered: false, items })

/**
 * Creates a numbered list block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const numbered = (items: ReadonlyArray<string>): List => ({ _tag: "List", ordered: true, items })

/**
 * Creates a table block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const table = (rows: ReadonlyArray<ReadonlyArray<string>>): Table => ({ _tag: "Table", rows })

const renderBlock = (item: Block | Node): Xml.Element => {
  switch (item._tag) {
    case "Node":
      return item.element
    case "Heading":
      return el("text:h", { "text:outline-level": String(item.level) }, [item.text])
    case "Paragraph":
      return el("text:p", {}, [item.text])
    case "List":
      return el(
        "text:list",
        { "text:style-name": item.ordered ? "Numbering_20_123" : "List_20_1" },
        Arr.map(item.items, (text) => el("text:list-item", {}, [el("text:p", {}, [text])]))
      )
    case "Table": {
      const cols = Math.max(1, ...Arr.map(item.rows, (r) => r.length))
      return el("table:table", {}, [
        el("table:table-column", { "table:number-columns-repeated": String(cols) }),
        ...Arr.map(item.rows, (row) =>
          el(
            "table:table-row",
            {},
            Arr.makeBy(
              cols,
              (c) => el("table:table-cell", { "office:value-type": "string" }, [el("text:p", {}, [row[c] ?? ""])])
            )
          ))
      ])
    }
  }
}

const nodeText = (elem: Xml.Element): string => {
  if (elem.name === "table:table") {
    return Arr.join(
      Arr.map(
        childrenNamed(elem, "table:table-row"),
        (row) => Arr.join(Arr.map(childrenNamed(row, "table:table-cell"), collectOdfText), "\t")
      ),
      "\n"
    )
  }
  if (elem.name === "text:list") {
    return Arr.join(Arr.map(childrenNamed(elem, "text:list-item"), collectOdfText), "\n")
  }
  return collectOdfText(elem)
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
      text: nodeText(element),
      element
    }]
  })
}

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
} = /*#__PURE__*/ dual(2, (self: Document, blocks: ReadonlyArray<Block | Node>): Document =>
  make(
    mapBody(self.pkg, "office:text", (body) => ({
      ...body,
      children: [...body.children, ...Arr.map(blocks, renderBlock)]
    }))
  ))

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
} = /*#__PURE__*/ dual(2, (self: Document, f: (node: Node) => ReadonlyArray<Block | Node>): Document => {
  const next = Arr.flatMap(nodes(self), (node) => Arr.map(f(node), renderBlock))
  return make(
    mapBody(self.pkg, "office:text", (body) => ({
      ...body,
      children: [
        ...Arr.filter(elements(body), (e) => e.name === "text:sequence-decls"),
        ...next
      ]
    }))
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
} = /*#__PURE__*/ dual(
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
