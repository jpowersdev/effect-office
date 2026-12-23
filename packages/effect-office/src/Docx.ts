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
import * as Option from "effect/Option"
import type * as Pipeable from "effect/Pipeable"
import * as Predicate from "effect/Predicate"
import * as Record from "effect/Record"
import * as Str from "effect/String"
import { type CoreMetadata, corePropsPath, readCoreMetadata, writeCoreMetadata } from "./internal/coreProps.ts"
import {
  blockElements,
  noteElements,
  resolveAlternates,
  rowCellElements,
  tableRowElements,
  textOf
} from "./internal/docxText.ts"
import { makeFile, openFile } from "./internal/file.ts"
import { inspectImage } from "./internal/images.ts"
import { mathNamespace, texToOmml } from "./internal/omml.ts"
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
  readonly vertAlign?: "superscript" | "subscript" | undefined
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
 * A dynamic Word field, such as current page number (`"page"`), total page
 * count (`"pages"`), `"date"`, `"title"`, `"author"`, or `"toc"`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Field {
  readonly _tag: "Field"
  readonly kind: "page" | "pages" | "date" | "title" | "author" | "toc"
  readonly style?: TextStyle | undefined
}

/**
 * An inline footnote reference and its footnote body.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Footnote {
  readonly _tag: "Footnote"
  readonly content: Content
}

/**
 * An inline comment anchored to a span of text.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Comment {
  readonly _tag: "Comment"
  readonly content: Content
  readonly text: string
  readonly author: string
  readonly date?: string | undefined
}

/**
 * A tracked insertion or deletion run (`w:ins` / `w:del`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface TrackedChange {
  readonly _tag: "TrackedChange"
  readonly kind: "insert" | "delete"
  readonly text: string
  readonly author: string
  readonly date?: string | undefined
  readonly style?: TextStyle | undefined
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
 * A single inline element inside a paragraph.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type Inline = string | Text | Link | Image | Field | Footnote | Comment | TrackedChange | Equation

/**
 * Content of one paragraph: plain text, formatted text, links, inline images,
 * fields, footnotes, comments, tracked changes, equations, or several in a row.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Content = Inline | ReadonlyArray<Inline>

/**
 * A custom tab stop on a paragraph, with `position` in points.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface TabStop {
  readonly position: number
  readonly align?: "left" | "center" | "right" | "decimal" | undefined
  readonly leader?: "none" | "dot" | "hyphen" | "underscore" | undefined
}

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
    readonly firstLine?: number | undefined
    readonly hanging?: number | undefined
  } | undefined
  readonly fill?: string | undefined
  readonly topBorder?: ParagraphBorder | undefined
  readonly leftBorder?: ParagraphBorder | undefined
  readonly bottomBorder?: ParagraphBorder | undefined
  readonly rightBorder?: ParagraphBorder | undefined
  readonly tabs?: ReadonlyArray<TabStop> | undefined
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
 * Floating positioning options for an anchored Word image (`wp:anchor`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface ImageAnchor {
  readonly horizontal?: number | "left" | "center" | "right" | undefined
  readonly vertical?: number | "top" | "center" | "bottom" | undefined
  readonly wrap?: "square" | "tight" | "none" | "topAndBottom" | undefined
  readonly behindDoc?: boolean | undefined
}

/**
 * An inline or floating PNG/JPEG image.
 *
 * **Details**
 *
 * `width` and `height` are in points. When only one is given, the other follows the
 * image's aspect ratio. Provide `floating` to anchor the image with text wrapping.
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
  readonly floating?: ImageAnchor | undefined
}

/**
 * Page dimensions, orientation, margins (in points), columns, and header flags
 * for a document section (`w:sectPr`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface PageSetup {
  readonly size?: "letter" | "a4" | "legal" | { readonly width: number; readonly height: number } | undefined
  readonly orientation?: "portrait" | "landscape" | undefined
  readonly margins?: {
    readonly top?: number | undefined
    readonly right?: number | undefined
    readonly bottom?: number | undefined
    readonly left?: number | undefined
    readonly header?: number | undefined
    readonly footer?: number | undefined
  } | undefined
  readonly columns?: {
    readonly count: number
    readonly space?: number | undefined
  } | undefined
  readonly differentFirstPage?: boolean | undefined
}

/**
 * A section break that ends the preceding section with its own page setup.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface SectionBreak {
  readonly _tag: "SectionBreak"
  readonly kind: "nextPage" | "continuous"
  readonly setup?: PageSetup | undefined
}

/**
 * Document core metadata stored in `docProps/core.xml`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type Metadata = CoreMetadata

/**
 * New content for a document.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Block = Paragraph | List | Table | Bookmark | PageBreak | Image | SectionBreak

/**
 * An item in a bulleted or numbered list, optionally containing nested sub-items.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type ListItem =
  | Content
  | {
    readonly content: Content
    readonly items?: ReadonlyArray<ListItem | List> | undefined
  }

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
  readonly items: ReadonlyArray<ListItem>
  readonly style: string
  readonly start?: number | undefined
  readonly level?: number | undefined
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
 * What a table cell can hold: the content of one paragraph, or blocks such as paragraphs,
 * lists, images and other tables.
 *
 * @stability experimental
 * @category models
 * @since 0.10.0
 */
export type CellContent = Content | ReadonlyArray<Exclude<Block, SectionBreak>>

/**
 * A table cell with optional span, alignment, shading, and borders.
 *
 * **Details**
 *
 * Paragraphs in a cell take the table's `cell` options and the cell's `align`, `bold` and
 * `color` where they have none of their own. A table in a cell is as wide as the cell unless
 * it has `widths`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface TableCell {
  readonly _tag: "TableCell"
  readonly content: CellContent
  readonly colSpan?: number | undefined
  readonly rowSpan?: number | undefined
  readonly fill?: string | undefined
  readonly color?: string | undefined
  readonly bold?: boolean | undefined
  readonly align?: ParagraphFormat["align"] | undefined
  readonly vAlign?: "top" | "center" | "bottom" | undefined
  readonly border?: TableFormat["border"] | undefined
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
  readonly rows: ReadonlyArray<ReadonlyArray<Content | TableCell>>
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
 * Creates a Word field (`"page"`, `"pages"`, `"date"`, `"title"`, `"author"`, or `"toc"`).
 * `"date"`, `"title"`, `"author"`, and `"toc"` emit empty cached field values that Word
 * populates when fields are updated.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const field = (kind: Field["kind"], style?: TextStyle): Field => ({
  _tag: "Field",
  kind,
  ...(style === undefined ? {} : { style })
})

/**
 * Creates an inline footnote reference whose body is written to `word/footnotes.xml`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const footnote = (content: Content): Footnote => ({ _tag: "Footnote", content })

/**
 * Creates an equation from TeX, which Word shows and edits as one of its own.
 *
 * **Details**
 *
 * `display` puts the equation on a line of its own. TeX that has no equal in Word, such as a
 * command from a package, is written as text.
 *
 * **Example** (Reading an equation back)
 *
 * ```ts import.meta.vitest
 * import { Convert, Docx } from "@jpowersdev/effect-office"
 *
 * const doc = Docx.append(Docx.empty, [
 *   Docx.paragraph(["The area is ", Docx.equation("\\pi r^2"), "."]),
 *   Docx.paragraph(Docx.equation("x = \\frac{a}{b}", { display: true }))
 * ])
 *
 * Docx.plainText(doc) // => "The area is πr².\nx = a/b"
 * Convert.docxToDocument(doc).blocks[1] // => { _tag: "MathBlock", tex: "x = \\frac{a}{b}" }
 * ```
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
 * Wraps inline content in a Word comment written to `word/comments.xml`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const comment = (
  content: Content,
  text: string,
  options: { readonly author: string; readonly date?: string | undefined }
): Comment => ({
  _tag: "Comment",
  content,
  text,
  author: options.author,
  ...(options.date === undefined ? {} : { date: options.date })
})

/**
 * Creates a tracked insertion (`w:ins`) inline run.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const inserted = (
  text: string,
  options: { readonly author: string; readonly date?: string | undefined; readonly style?: TextStyle | undefined }
): TrackedChange => ({
  _tag: "TrackedChange",
  kind: "insert",
  text,
  author: options.author,
  ...(options.date === undefined ? {} : { date: options.date }),
  ...(options.style === undefined ? {} : { style: options.style })
})

/**
 * Creates a tracked deletion (`w:del`) inline run.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const deleted = (
  text: string,
  options: { readonly author: string; readonly date?: string | undefined; readonly style?: TextStyle | undefined }
): TrackedChange => ({
  _tag: "TrackedChange",
  kind: "delete",
  text,
  author: options.author,
  ...(options.date === undefined ? {} : { date: options.date }),
  ...(options.style === undefined ? {} : { style: options.style })
})

/**
 * Creates a styled or spanning table cell (`colSpan` / `rowSpan`), or one that holds blocks.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const cell = (
  content: CellContent,
  options?: Omit<TableCell, "_tag" | "content">
): TableCell => ({ _tag: "TableCell", content, ...options })

/**
 * Creates a section break with optional page setup for the preceding section.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const sectionBreak = (
  setup?: PageSetup,
  kind: "nextPage" | "continuous" = "nextPage"
): SectionBreak => ({
  _tag: "SectionBreak",
  kind,
  ...(setup === undefined ? {} : { setup })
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
export const heading = (level: 1 | 2 | 3 | 4 | 5 | 6, content: Content, options?: ParagraphFormat): Paragraph =>
  paragraph(content, { ...options, style: `heading ${level}` })

/**
 * Creates a bulleted list (supports nested sub-items).
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const bullets = (items: ReadonlyArray<ListItem>, options?: {
  readonly style?: string | undefined
  readonly level?: number | undefined
}): List => ({
  _tag: "List",
  kind: "bullet",
  items,
  style: options?.style ?? "List Paragraph",
  ...(options?.level === undefined ? {} : { level: options.level })
})

/**
 * Creates a numbered list starting at 1 (supports nested sub-items).
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const numbered = (items: ReadonlyArray<ListItem>, options?: {
  readonly style?: string | undefined
  readonly start?: number | undefined
  readonly level?: number | undefined
}): List => ({
  _tag: "List",
  kind: "number",
  items,
  style: options?.style ?? "List Paragraph",
  ...(options?.start === undefined ? {} : { start: options.start }),
  ...(options?.level === undefined ? {} : { level: options.level })
})

/**
 * Creates a table. Short rows are filled with empty cells. Cells may be plain
 * `Content` or `Docx.cell(...)` with `colSpan`, `rowSpan`, fills, and borders.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const table = (rows: ReadonlyArray<ReadonlyArray<Content | TableCell>>, options?: TableOptions): Table => ({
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
    readonly floating?: ImageAnchor | undefined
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
export const empty: Document = make(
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

/**
 * Reads all the text of a document's body.
 *
 * **Details**
 *
 * Each paragraph and table row is on a line of its own, with tabs between the cells of a
 * row. Text in content controls and text boxes is included, and tracked deletions are left
 * out. Use {@link header}, {@link footer}, {@link footnotes}, {@link endnotes} and
 * {@link comments} for the text outside the body.
 *
 * **Example** (Reading the text of a document)
 *
 * ```ts import.meta.vitest
 * import { Docx } from "@jpowersdev/effect-office"
 *
 * const doc = Docx.empty.pipe(
 *   Docx.append([Docx.title("Rounds"), Docx.table([["Unit", "Beds"], ["4 West", "24"]])])
 * )
 *
 * Docx.plainText(doc) // => "Rounds\nUnit\tBeds\n4 West\t24"
 * ```
 *
 * @stability experimental
 * @category accessors
 * @since 0.7.0
 */
export const plainText = (doc: Document): string => {
  const body = child(root(doc), "w:body")
  return body === undefined ? "" : Arr.join(Arr.map(blockElements(body), textOf), "\n")
}

/**
 * Reads cell text from a decoded `Table` `Node` as a 2D array of strings.
 * Returns an empty array for non-table nodes.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const tableRows = (node: Node): ReadonlyArray<ReadonlyArray<string>> =>
  node.kind !== "Table"
    ? []
    : Arr.map(
      tableRowElements(node.element),
      (tr) => Arr.map(rowCellElements(tr), textOf)
    )

const replaceTableCellText = (tcNode: Xml.Element, value: string): Xml.Element => {
  const tcPr = child(tcNode, "w:tcPr")
  const firstP = child(tcNode, "w:p")
  const pPr = firstP === undefined ? undefined : child(firstP, "w:pPr")
  const firstR = firstP === undefined ? undefined : child(firstP, "w:r")
  const rPr = firstR === undefined ? undefined : child(firstR, "w:rPr")
  const runChildren = [
    ...(rPr === undefined ? [] : [rPr]),
    ...pipe(
      Str.split(/(\n|\t)/)(value),
      Arr.filter(Str.isNonEmpty),
      Arr.map((part) => part === "\n" ? el("w:br") : part === "\t" ? el("w:tab") : textElement(part))
    )
  ]
  const newP = el("w:p", {}, [
    ...(pPr === undefined ? [] : [pPr]),
    el("w:r", {}, runChildren)
  ])
  return withChildren(tcNode, [...(tcPr === undefined ? [] : [tcPr]), newP])
}

/**
 * Replaces the text of a single cell (`row`, `col`, 0-based) inside an existing
 * decoded `Table` `Node`, keeping table borders, widths, and all other cells verbatim.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setTableCell: {
  (row: number, col: number, text: string): (self: Node) => Node
  (self: Node, row: number, col: number, text: string): Node
} = dual(4, (self: Node, row: number, col: number, value: string): Node => {
  if (self.kind !== "Table") return self
  const editCellInRow = (node: Xml.Element, state: { colIndex: number }): Xml.Element =>
    mapChildren(node, (ch) => {
      if (ch.name === "w:tc") {
        state.colIndex++
        return state.colIndex === col ? replaceTableCellText(ch, value) : ch
      }
      if (ch.name === "w:tbl" || ch.name === "w:tr" || ch.name === "w:del") return ch
      return editCellInRow(ch, state)
    })
  let rowIndex = -1
  const editRowInTable = (node: Xml.Element): Xml.Element =>
    mapChildren(node, (ch) => {
      if (ch.name === "w:tr") {
        rowIndex++
        return rowIndex === row ? editCellInRow(ch, { colIndex: -1 }) : ch
      }
      if (ch.name === "w:tbl" || ch.name === "w:tc" || ch.name === "w:del") return ch
      return editRowInTable(ch)
    })
  const nextElement = editRowInTable(self.element)
  return { ...self, text: textOf(nextElement), element: nextElement }
})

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
} = dual(2, (self: Document, blocks: ReadonlyArray<Block | Node>): Document => {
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
} = dual(2, (self: Document, f: (node: Node) => ReadonlyArray<Block | Node>): Document => {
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
} = dual(3, (self: Document, name: string, style: Style): Document => {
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
export const footer = (doc: Document): string | undefined => readHeaderOrFooter(doc, "footer", "default")

/**
 * Reads the plain text of the document's first-page header (`w:type="first"`), if present.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const firstHeader = (doc: Document): string | undefined => readHeaderOrFooter(doc, "header", "first")

/**
 * Reads the plain text of the document's first-page footer (`w:type="first"`), if present.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const firstFooter = (doc: Document): string | undefined => readHeaderOrFooter(doc, "footer", "first")

const readHeaderOrFooter = (
  doc: Document,
  kind: "header" | "footer",
  variant: "default" | "first" = "default"
): string | undefined => {
  const refTag = kind === "header" ? "w:headerReference" : "w:footerReference"
  const { end } = bodyOf(doc)
  const sectPr = end[0]
  const refs = sectPr === undefined ? [] : childrenNamed(sectPr, refTag)
  const ref = Arr.filter(refs, (node) => (node.attributes["w:type"] ?? "default") === variant)[0]
  const relId = ref?.attributes["r:id"]
  const byRef = relId === undefined
    ? undefined
    : Arr.filter(Opc.relationships(doc.package, doc.main), (rel) => rel.id === relId)[0]?.path
  const path = byRef ??
    (variant === "default" && refs.length === 0 ? Opc.related(doc.package, doc.main, kind)[0] : undefined)
  const xml = path === undefined ? undefined : Opc.getXml(doc.package, path)
  if (xml === undefined) return undefined
  return textOf(xml)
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
} = dual(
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
} = dual(
  2,
  (self: Document, blocks: ReadonlyArray<Block>): Document => setHeaderOrFooter(self, "footer", blocks)
)

/**
 * Sets or replaces the document's first-page header (`word/header*.xml`, with `w:titlePg`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setFirstHeader: {
  (blocks: ReadonlyArray<Block>): (self: Document) => Document
  (self: Document, blocks: ReadonlyArray<Block>): Document
} = dual(
  2,
  (self: Document, blocks: ReadonlyArray<Block>): Document => setHeaderOrFooter(self, "header", blocks, "first")
)

/**
 * Sets or replaces the document's first-page footer (`word/footer*.xml`, with `w:titlePg`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setFirstFooter: {
  (blocks: ReadonlyArray<Block>): (self: Document) => Document
  (self: Document, blocks: ReadonlyArray<Block>): Document
} = dual(
  2,
  (self: Document, blocks: ReadonlyArray<Block>): Document => setHeaderOrFooter(self, "footer", blocks, "first")
)

const sectPrTrailingAfterTitlePg = new Set([
  "w:textDirection",
  "w:bidi",
  "w:rtlGutter",
  "w:docGrid",
  "w:printerSettings",
  "w:sectPrChange"
])

const ensureTitlePg = (children: ReadonlyArray<Xml.Element>): ReadonlyArray<Xml.Element> => {
  if (Arr.some(children, (node) => node.name === "w:titlePg")) return children
  const insertAt = Arr.findFirstIndex(children, (node) => sectPrTrailingAfterTitlePg.has(node.name))
  if (Option.isNone(insertAt)) return [...children, el("w:titlePg")]
  return [...Arr.take(children, insertAt.value), el("w:titlePg"), ...Arr.drop(children, insertAt.value)]
}

const setHeaderOrFooter = (
  self: Document,
  kind: "header" | "footer",
  blocks: ReadonlyArray<Block>,
  variant: "default" | "first" = "default"
): Document => {
  const existingRelId = Arr.filter(
    childrenNamed(bodyOf(self).end[0] ?? el("w:sectPr"), kind === "header" ? "w:headerReference" : "w:footerReference"),
    (node) => (node.attributes["w:type"] ?? "default") === variant
  )[0]?.attributes["r:id"]
  const existingPath = existingRelId === undefined
    ? undefined
    : Arr.filter(Opc.relationships(self.package, self.main), (rel) => rel.id === existingRelId)[0]?.path
  const partPath = existingPath ?? Opc.freePath(self.package, `word/${kind}`)
  const context = makeContext(self, partPath)
  const rendered = renderAll(context, blocks)
  const rootTag = kind === "header" ? "w:hdr" : "w:ftr"
  const refTag = kind === "header" ? "w:headerReference" : "w:footerReference"
  const partXml = el(rootTag, { ...w, ...r }, rendered)

  if (existingPath !== undefined) {
    let nextDoc = make(Opc.setXml(context.doc.package, existingPath, partXml), context.doc.main)
    if (variant === "first") {
      const { body, content, end } = bodyOf(nextDoc)
      const sectPr = end[0]
      if (sectPr !== undefined && !Arr.some(elements(sectPr), (node) => node.name === "w:titlePg")) {
        const nextSectPr = withChildren(sectPr, ensureTitlePg(elements(sectPr)))
        const nextRoot = mapChildren(
          root(nextDoc),
          (node) => node === body ? withChildren(body, [...content, nextSectPr]) : node
        )
        nextDoc = make(Opc.setXml(nextDoc.package, nextDoc.main, nextRoot), nextDoc.main)
      }
    }
    return nextDoc
  }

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
  const refEl = el(refTag, { ...(declared ? {} : r), "w:type": variant, "r:id": relId })
  const otherRefs = Arr.filter(
    elements(sectPr),
    (node) => !(node.name === refTag && (node.attributes["w:type"] ?? "default") === variant)
  )
  const existingRefs = Arr.filter(
    otherRefs,
    (node) => node.name === "w:headerReference" || node.name === "w:footerReference"
  )
  const rest = Arr.filter(
    otherRefs,
    (node) => node.name !== "w:headerReference" && node.name !== "w:footerReference"
  )
  const finalRest = variant === "first" ? ensureTitlePg(rest) : rest
  const nextSectPr = withChildren(sectPr, [...existingRefs, refEl, ...finalRest])
  const nextRoot = mapChildren(
    root(docWithPart),
    (node) => node === body ? withChildren(body, [...content, nextSectPr]) : node
  )
  return make(Opc.setXml(docWithPart.package, docWithPart.main, nextRoot), docWithPart.main)
}

/**
 * Reads the document's core metadata (`docProps/core.xml`).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const metadata = (doc: Document): Metadata => readCoreMetadata(doc.package)

/**
 * Updates core metadata properties (`docProps/core.xml`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setMetadata: {
  (patch: Metadata): (self: Document) => Document
  (self: Document, patch: Metadata): Document
} = dual(
  2,
  (self: Document, patch: Metadata): Document => make(writeCoreMetadata(self.package, patch), self.main)
)

const pageSizes = {
  letter: { width: 612, height: 792 },
  a4: { width: 595.28, height: 841.89 },
  legal: { width: 612, height: 1008 }
} as const

const fromTwips = (value: string | undefined): number | undefined => {
  if (value === undefined) return undefined
  const n = Number(value)
  return Number.isFinite(n) ? n / 20 : undefined
}

const buildSectPr = (
  existing: Xml.Element | undefined,
  setup: PageSetup,
  kind?: "nextPage" | "continuous"
): Xml.Element => {
  const prev = existing === undefined ? [] : elements(existing)
  const refs = Arr.filter(prev, (n) => n.name === "w:headerReference" || n.name === "w:footerReference")
  const prevPgSz = child(existing, "w:pgSz")
  const prevPgMar = child(existing, "w:pgMar")
  const prevCols = child(existing, "w:cols")
  const prevTitlePg = child(existing, "w:titlePg")
  const others = Arr.filter(
    prev,
    (n) =>
      n.name !== "w:headerReference" &&
      n.name !== "w:footerReference" &&
      n.name !== "w:type" &&
      n.name !== "w:pgSz" &&
      n.name !== "w:pgMar" &&
      n.name !== "w:cols" &&
      n.name !== "w:titlePg"
  )

  const dims = setup.size === undefined
    ? undefined
    : typeof setup.size === "string"
    ? pageSizes[setup.size]
    : setup.size
  const orient = setup.orientation ??
    (prevPgSz?.attributes["w:orient"] === "landscape" ? "landscape" : undefined)
  const baseW = dims !== undefined ? dims.width : fromTwips(prevPgSz?.attributes["w:w"]) ?? 612
  const baseH = dims !== undefined ? dims.height : fromTwips(prevPgSz?.attributes["w:h"]) ?? 792
  const longSide = Math.max(baseW, baseH)
  const shortSide = Math.min(baseW, baseH)
  const finalW = orient === "landscape" ? longSide : dims !== undefined ? baseW : shortSide
  const finalH = orient === "landscape" ? shortSide : dims !== undefined ? baseH : longSide

  const pgSz = el("w:pgSz", {
    "w:w": twips(finalW),
    "w:h": twips(finalH),
    ...(orient === "landscape" ? { "w:orient": "landscape" } : {})
  })

  const curMar = prevPgMar?.attributes ?? {}
  const m = setup.margins
  const pgMar = el("w:pgMar", {
    "w:top": m?.top !== undefined ? twips(m.top) : curMar["w:top"] ?? "1440",
    "w:right": m?.right !== undefined ? twips(m.right) : curMar["w:right"] ?? "1440",
    "w:bottom": m?.bottom !== undefined ? twips(m.bottom) : curMar["w:bottom"] ?? "1440",
    "w:left": m?.left !== undefined ? twips(m.left) : curMar["w:left"] ?? "1440",
    "w:header": m?.header !== undefined ? twips(m.header) : curMar["w:header"] ?? "720",
    "w:footer": m?.footer !== undefined ? twips(m.footer) : curMar["w:footer"] ?? "720",
    "w:gutter": curMar["w:gutter"] ?? "0"
  })

  const cols = setup.columns !== undefined
    ? [
      el("w:cols", {
        "w:num": String(Math.max(1, Math.round(setup.columns.count))),
        "w:space": twips(setup.columns.space ?? 36)
      })
    ]
    : prevCols !== undefined
    ? [prevCols]
    : []

  const titlePg = setup.differentFirstPage === true
    ? [el("w:titlePg")]
    : setup.differentFirstPage === false
    ? []
    : prevTitlePg !== undefined
    ? [prevTitlePg]
    : []

  const typeEl = kind === undefined ? [] : [val("w:type", kind)]
  return el("w:sectPr", {}, [...refs, ...typeEl, pgSz, pgMar, ...cols, ...titlePg, ...others])
}

/**
 * Reads the final section's page setup (size, orientation, margins in points,
 * column count, and `differentFirstPage`).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const pageSetup = (doc: Document): PageSetup => {
  const sectPr = bodyOf(doc).end[0]
  if (sectPr === undefined) return {}
  const pgSz = child(sectPr, "w:pgSz")
  const pgMar = child(sectPr, "w:pgMar")
  const cols = child(sectPr, "w:cols")
  const width = fromTwips(pgSz?.attributes["w:w"])
  const height = fromTwips(pgSz?.attributes["w:h"])
  const orientation: PageSetup["orientation"] = pgSz?.attributes["w:orient"] === "landscape" ? "landscape" : "portrait"
  const margins = pgMar === undefined
    ? undefined
    : {
      top: fromTwips(pgMar.attributes["w:top"]),
      right: fromTwips(pgMar.attributes["w:right"]),
      bottom: fromTwips(pgMar.attributes["w:bottom"]),
      left: fromTwips(pgMar.attributes["w:left"]),
      header: fromTwips(pgMar.attributes["w:header"]),
      footer: fromTwips(pgMar.attributes["w:footer"])
    }
  const colNum = cols?.attributes["w:num"] === undefined ? undefined : Number(cols.attributes["w:num"])
  return {
    ...(width !== undefined && height !== undefined ? { size: { width, height } } : {}),
    orientation,
    ...(margins === undefined ? {} : { margins }),
    ...(colNum !== undefined && Number.isFinite(colNum)
      ? { columns: { count: colNum, space: fromTwips(cols?.attributes["w:space"]) } }
      : {}),
    differentFirstPage: child(sectPr, "w:titlePg") !== undefined
  }
}

/**
 * Configures page dimensions, orientation, margins, columns, or first-page
 * header settings for the document's section (`w:sectPr`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setPageSetup: {
  (setup: PageSetup): (self: Document) => Document
  (self: Document, setup: PageSetup): Document
} = dual(2, (self: Document, setup: PageSetup): Document => {
  const { body, content, end } = bodyOf(self)
  const nextSectPr = buildSectPr(end[0], setup)
  const nextRoot = mapChildren(
    root(self),
    (node) => node === body ? withChildren(body, [...content, nextSectPr]) : node
  )
  return make(Opc.setXml(self.package, self.main, nextRoot), self.main)
})

const readNotes = (
  doc: Document,
  kind: "footnote" | "endnote"
): ReadonlyArray<{ readonly id: number; readonly text: string }> => {
  const path = Opc.related(doc.package, doc.main, `${kind}s`)[0]
  const xml = path === undefined ? undefined : Opc.getXml(doc.package, path)
  if (xml === undefined) return []
  return Arr.flatMap(
    Arr.fromIterable(noteElements(xml, `w:${kind}`)),
    ([key, note]) => {
      const id = Number(key)
      return Number.isFinite(id) && id > 0 ? [{ id, text: Str.trim(textOf(note)) }] : []
    }
  )
}

/**
 * Lists footnotes stored in `word/footnotes.xml` (excluding Word's built-in separator entries).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const footnotes = (doc: Document): ReadonlyArray<{ readonly id: number; readonly text: string }> =>
  readNotes(doc, "footnote")

/**
 * Lists endnotes stored in `word/endnotes.xml` (excluding Word's built-in separator entries).
 *
 * @stability experimental
 * @category accessors
 * @since 0.7.0
 */
export const endnotes = (doc: Document): ReadonlyArray<{ readonly id: number; readonly text: string }> =>
  readNotes(doc, "endnote")

/**
 * Lists comments stored in `word/comments.xml`.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const comments = (doc: Document): ReadonlyArray<{
  readonly id: number
  readonly author: string
  readonly date: string | undefined
  readonly text: string
}> => {
  const path = Opc.related(doc.package, doc.main, "comments")[0]
  const xml = path === undefined ? undefined : Opc.getXml(doc.package, path)
  if (xml === undefined) return []
  return Arr.map(childrenNamed(xml, "w:comment"), (c) => ({
    id: Number(c.attributes["w:id"] ?? 0),
    author: c.attributes["w:author"] ?? "",
    date: c.attributes["w:date"],
    text: textOf(c)
  }))
}

/**
 * Lists tracked insertions (`w:ins`) and deletions (`w:del`) across body, headers, and footers.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const trackedChanges = (doc: Document): ReadonlyArray<{
  readonly kind: "insert" | "delete"
  readonly id: string
  readonly author: string
  readonly date: string | undefined
  readonly text: string
}> =>
  Arr.flatMap(textParts(doc.package, doc.main), (path) => {
    const part = Opc.getXml(doc.package, path)
    if (part === undefined) return []
    const xml = resolveAlternates(part)
    const ins = Arr.map(descendants(xml, "w:ins"), (elNode) => ({
      kind: "insert" as const,
      id: elNode.attributes["w:id"] ?? "",
      author: elNode.attributes["w:author"] ?? "",
      date: elNode.attributes["w:date"],
      text: textOf(elNode)
    }))
    const del = Arr.map(descendants(xml, "w:del"), (elNode) => ({
      kind: "delete" as const,
      id: elNode.attributes["w:id"] ?? "",
      author: elNode.attributes["w:author"] ?? "",
      date: elNode.attributes["w:date"],
      text: Arr.join(Arr.map(descendants(elNode, "w:delText"), ownText), "")
    }))
    return [...ins, ...del]
  })

const hasDeletedTableRowMark = (tr: Xml.Element): boolean => {
  const trPr = child(tr, "w:trPr")
  return trPr !== undefined && child(trPr, "w:del") !== undefined
}

const hasDeletedParagraphMark = (p: Xml.Element): boolean => {
  const pPr = child(p, "w:pPr")
  const rPr = pPr === undefined ? undefined : child(pPr, "w:rPr")
  return rPr !== undefined && child(rPr, "w:del") !== undefined
}

const acceptChangesInXml = (node: Xml.Element): Xml.Element => {
  const nextChildren: Array<Xml.Element | string> = []
  let i = 0
  while (i < node.children.length) {
    const childNode = node.children[i]!
    if (typeof childNode === "string") {
      nextChildren.push(childNode)
      i++
      continue
    }
    if (childNode.name === "w:del") {
      // Accepted deletion: drop entirely
      i++
      continue
    }
    if (childNode.name === "w:ins") {
      // Accepted insertion: unwrap children into parent
      for (const inner of acceptChangesInXml(childNode).children) {
        nextChildren.push(inner)
      }
      i++
      continue
    }
    if (childNode.name === "w:tbl") {
      const hadRows = tableRowElements(childNode).length > 0
      const acceptedTbl = acceptChangesInXml(childNode)
      if (!hadRows || tableRowElements(acceptedTbl).length > 0) {
        nextChildren.push(acceptedTbl)
      }
      i++
      continue
    }
    if (childNode.name === "w:tr" && hasDeletedTableRowMark(childNode)) {
      // Accepted row deletion (w:trPr/w:del): drop the entire table row
      i++
      continue
    }
    if (childNode.name === "w:p" && hasDeletedParagraphMark(childNode)) {
      // Accepted deleted paragraph mark (w:pPr/w:rPr/w:del): merge content into the surviving following paragraph
      const acceptedFirst = acceptChangesInXml(childNode)
      let survivingPPr = child(acceptedFirst, "w:pPr")
      const mergedContent: Array<Xml.Element | string> = Arr.filter(
        acceptedFirst.children,
        (c) => typeof c === "string" || c.name !== "w:pPr"
      )
      let consumedUntil = i + 1
      let probe = i + 1
      while (probe < node.children.length) {
        const following = node.children[probe]!
        if (typeof following === "string") {
          probe++
          continue
        }
        if (following.name !== "w:p") break
        const followingDeleted = hasDeletedParagraphMark(following)
        const acceptedFollowing = acceptChangesInXml(following)
        survivingPPr = child(acceptedFollowing, "w:pPr")
        for (const c of acceptedFollowing.children) {
          if (typeof c === "string" || c.name !== "w:pPr") mergedContent.push(c)
        }
        probe++
        consumedUntil = probe
        if (!followingDeleted) break
      }
      const mergedChildren = survivingPPr === undefined ? mergedContent : [survivingPPr, ...mergedContent]
      nextChildren.push(withChildren(acceptedFirst, mergedChildren))
      i = consumedUntil
      continue
    }
    nextChildren.push(acceptChangesInXml(childNode))
    i++
  }
  return withChildren(node, nextChildren)
}

/**
 * Accepts tracked insertions and deletions (`w:ins` unwrapped, `w:del` removed,
 * deleted table rows `w:trPr/w:del` dropped, and deleted paragraph marks
 * `w:pPr/w:rPr/w:del` merged into the following paragraph) across body, tables,
 * headers, and footers. Formatting revisions and move markers are left untouched.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const acceptTrackedChanges = (self: Document): Document =>
  make(
    Arr.reduce(textParts(self.package, self.main), self.package, (pkg, path) => {
      const xml = Opc.getXml(pkg, path)
      return xml === undefined ? pkg : Opc.setXml(pkg, path, acceptChangesInXml(xml))
    }),
    self.main
  )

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

/** The document as rendering adds the styles, lists, footnotes, comments and links that blocks need. */
interface Context {
  doc: Document
  /** The part being written, which the links and images in it belong to. */
  part: string
  lastBookmark: number
  lastDrawing: number
  lastFootnote: number
  lastComment: number
  lastRevision: number
}

const makeContext = (doc: Document, part = doc.main): Context => ({
  doc,
  part,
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
  ),
  lastFootnote: doc.pipe(footnotes, Arr.reduce(0, (max, fn) => Math.max(max, fn.id))),
  lastComment: doc.pipe(comments, Arr.reduce(-1, (max, c) => Math.max(max, c.id))),
  lastRevision: pipe(
    textParts(doc.package, doc.main),
    Arr.flatMap((path) => {
      const xml = Opc.getXml(doc.package, path)
      return xml === undefined ? [] : [...descendants(xml, "w:ins"), ...descendants(xml, "w:del")]
    }),
    Arr.reduce(0, (max, node) => Math.max(max, Number(node.attributes["w:id"]) || 0))
  )
})

/** The declaration of the `r` prefix, when the part being written does not make it already. */
const relationshipNamespace = (context: Context): Readonly<Record<string, string>> => {
  const xml = Opc.getXml(context.doc.package, context.part)
  // A part that is yet to be added declares the prefix
  return xml === undefined || xml.attributes["xmlns:r"] === r["xmlns:r"] ? {} : r
}

const setContent = (doc: Document, content: ReadonlyArray<Xml.Element>): Document => {
  const { body, end } = bodyOf(doc)
  const next = mapChildren(root(doc), (node) => node === body ? withChildren(body, [...content, ...end]) : node)
  return make(Opc.setXml(doc.package, doc.main, next), doc.main)
}

const renderAll = (context: Context, blocks: ReadonlyArray<Block | Node>): ReadonlyArray<Xml.Element> =>
  Arr.flatMap(blocks, (block) => render(context, block))

const isNestedList = (item: ListItem | List): item is List =>
  Predicate.isObject(item) && !Arr.isArray(item) && "_tag" in item && item._tag === "List"

const clampListLevel = (level: number | undefined, fallback: number): number =>
  level !== undefined && Number.isInteger(level) ? Num.clamp(level, { minimum: 0, maximum: 8 }) : fallback

const renderListItems = (
  context: Context,
  items: ReadonlyArray<ListItem | List>,
  list: number,
  style: string,
  level: number,
  base: TextStyle
): ReadonlyArray<Xml.Element> =>
  Arr.flatMap(items, (item): ReadonlyArray<Xml.Element> => {
    if (isNestedList(item)) {
      const subLevel = clampListLevel(item.level, Num.clamp(level, { minimum: 0, maximum: 8 }))
      const subList = addList(context, item.kind, item.start, subLevel)
      return renderListItems(context, item.items, subList, item.style, subLevel, base)
    }
    const isNested = Predicate.isObject(item) && !Arr.isArray(item) && !("_tag" in item) && "content" in item
    if (!isNested) {
      return [paragraphElement(context, item as Content, { style, list, listLevel: level }, base)]
    }
    const nested = item as { readonly content: Content; readonly items?: ReadonlyArray<ListItem | List> | undefined }
    const head = paragraphElement(context, nested.content, { style, list, listLevel: level }, base)
    if (nested.items === undefined || nested.items.length === 0) return [head]
    return [head, ...renderListItems(context, nested.items, list, style, Math.min(8, level + 1), base)]
  })

const render = (context: Context, block: Block | Node, base: TextStyle = {}): ReadonlyArray<Xml.Element> => {
  switch (block._tag) {
    case "Node":
      return [block.element]
    case "Paragraph":
      return [paragraphElement(context, block.content, block, base)]
    case "List": {
      const baseLevel = clampListLevel(block.level, 0)
      const list = addList(context, block.kind, block.start, baseLevel)
      return renderListItems(context, block.items, list, block.style, baseLevel, base)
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
    case "SectionBreak":
      return [
        el("w:p", {}, [el("w:pPr", {}, [buildSectPr(bodyOf(context.doc).end[0], block.setup ?? {}, block.kind)])])
      ]
  }
}

const drawingNs = "http://schemas.openxmlformats.org/drawingml/2006/main"
const wpNs = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
const picNs = "http://schemas.openxmlformats.org/drawingml/2006/picture"
const ptToEmu = (points: number) => String(Math.round(points * 12_700))

const imageRun = (context: Context, image: Image): Xml.Element => {
  const info = inspectImage(image.bytes)
  const [pkg, relId] = Opc.addBinary(context.doc.package, context.part, {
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
  const graphic = el("a:graphic", { "xmlns:a": drawingNs }, [
    el("a:graphicData", { uri: picNs }, [
      el("pic:pic", { "xmlns:pic": picNs }, [
        el("pic:nvPicPr", {}, [
          el("pic:cNvPr", { id, name, ...descr }),
          el("pic:cNvPicPr")
        ]),
        el("pic:blipFill", {}, [
          el("a:blip", { ...relationshipNamespace(context), "r:embed": relId }),
          el("a:stretch", {}, [el("a:fillRect")])
        ]),
        el("pic:spPr", {}, [
          el("a:xfrm", {}, [el("a:off", { x: "0", y: "0" }), el("a:ext", { cx, cy })]),
          el("a:prstGeom", { prst: "rect" }, [el("a:avLst")])
        ])
      ])
    ])
  ])
  const wrapDrawing = image.floating === undefined
    ? el("wp:inline", { distT: "0", distB: "0", distL: "0", distR: "0", "xmlns:wp": wpNs }, [
      el("wp:extent", { cx, cy }),
      el("wp:effectExtent", { l: "0", t: "0", r: "0", b: "0" }),
      el("wp:docPr", { id, name, ...descr }),
      el("wp:cNvGraphicFramePr", {}, [
        el("a:graphicFrameLocks", { "xmlns:a": drawingNs, noChangeAspect: "1" })
      ]),
      graphic
    ])
    : (() => {
      const anchor = image.floating
      const posH = typeof anchor.horizontal === "number"
        ? el("wp:positionH", { relativeFrom: "column" }, [el("wp:posOffset", {}, [ptToEmu(anchor.horizontal)])])
        : el("wp:positionH", { relativeFrom: "column" }, [el("wp:align", {}, [anchor.horizontal ?? "right"])])
      const posV = typeof anchor.vertical === "number"
        ? el("wp:positionV", { relativeFrom: "paragraph" }, [el("wp:posOffset", {}, [ptToEmu(anchor.vertical)])])
        : el("wp:positionV", { relativeFrom: "paragraph" }, [el("wp:align", {}, [anchor.vertical ?? "top"])])
      const wrapMode = anchor.wrap ?? "square"
      const wrapEl = wrapMode === "none"
        ? el("wp:wrapNone")
        : wrapMode === "topAndBottom"
        ? el("wp:wrapTopAndBottom")
        : wrapMode === "tight"
        ? el("wp:wrapTight", { wrapText: "bothSides" }, [
          el("wp:wrapPolygon", { edited: "0" }, [
            el("wp:start", { x: "0", y: "0" }),
            el("wp:lineTo", { x: "0", y: "21600" }),
            el("wp:lineTo", { x: "21600", y: "21600" }),
            el("wp:lineTo", { x: "21600", y: "0" }),
            el("wp:lineTo", { x: "0", y: "0" })
          ])
        ])
        : el("wp:wrapSquare", { wrapText: "bothSides" })
      return el("wp:anchor", {
        distT: "0",
        distB: "0",
        distL: "114300",
        distR: "114300",
        simplePos: "0",
        relativeHeight: "251658240",
        behindDoc: anchor.behindDoc === true ? "1" : "0",
        locked: "0",
        layoutInCell: "1",
        allowOverlap: "1",
        "xmlns:wp": wpNs
      }, [
        el("wp:simplePos", { x: "0", y: "0" }),
        posH,
        posV,
        el("wp:extent", { cx, cy }),
        el("wp:effectExtent", { l: "0", t: "0", r: "0", b: "0" }),
        wrapEl,
        el("wp:docPr", { id, name, ...descr }),
        el("wp:cNvGraphicFramePr", {}, [
          el("a:graphicFrameLocks", { "xmlns:a": drawingNs, noChangeAspect: "1" })
        ]),
        graphic
      ])
    })()
  const drawing = el("w:drawing", {}, [wrapDrawing])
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

const isTableCell = (value: Content | TableCell): value is TableCell => Predicate.isTagged(value, "TableCell")

const cellBorderXml = (border: TableFormat["border"]): ReadonlyArray<Xml.Element> =>
  optional(border, ({ color, width }) =>
    el(
      "w:tcBorders",
      {},
      Arr.map(["top", "left", "bottom", "right"], (side) =>
        el(`w:${side}`, {
          "w:val": "single",
          "w:sz": String(Math.round(width * 8)),
          "w:space": "0",
          "w:color": color
        }))
    ))

const maxTableColSpan = 1024
const maxTableRowSpan = 100_000
const maxTableCoveredCells = 500_000

const parseTableSpan = (n: number | undefined, max: number): number => {
  if (n === undefined) return 1
  if (!Number.isFinite(n) || n > max) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: `Table span must be a finite number <= ${max}, got ${n}` })
    })
  }
  return Math.max(1, Math.trunc(n))
}

const isColOccupiedByVSpan = (spans: ReadonlyMap<number, { readonly colSpan: number }>, col: number): boolean => {
  for (const [start, s] of spans.entries()) {
    if (col >= start && col < start + s.colSpan) return true
  }
  return false
}

const isCellBlocks = (content: CellContent): content is Exclude<CellContent, Content> =>
  Arr.isArray(content) && Arr.some(content as ReadonlyArray<Inline | Block>, (part) =>
    typeof part !== "string" &&
    (part._tag === "Paragraph" || part._tag === "List" || part._tag === "Table" || part._tag === "Bookmark" ||
      part._tag === "PageBreak"))

const cellElements = (
  context: Context,
  content: CellContent,
  format: ParagraphFormat & { readonly style?: string | undefined },
  base: TextStyle
): ReadonlyArray<Xml.Element> => {
  if (!isCellBlocks(content)) return [paragraphElement(context, content, format, base)]
  const written = Arr.flatMap(
    content,
    (block) => render(context, block._tag === "Paragraph" ? { ...format, ...block } : block, base)
  )
  // Word needs a paragraph at the end of a cell
  return written[written.length - 1]?.name === "w:p" ? written : [...written, el("w:p")]
}

const tableElement = (context: Context, table: Table): Xml.Element => {
  const style = styleId(context, "table", table.style ?? "Table Grid")
  // Compute grid column count accounting for non-overlapping colSpan and vertical merge occupancy
  const occupied = new Set<string>()
  let maxCols = Math.max(1, table.widths?.length ?? 0)
  let coveredCount = 0
  let authoredCells = 0
  for (let r = 0; r < table.rows.length; r++) {
    const row = table.rows[r]!
    authoredCells += row.length
    let col = 0
    for (const raw of row) {
      while (occupied.has(`${r},${col}`)) col++
      const rawCs = isTableCell(raw) ? parseTableSpan(raw.colSpan, maxTableColSpan) : 1
      let cs = 1
      while (cs < rawCs && !occupied.has(`${r},${col + cs}`)) cs++
      const rs = isTableCell(raw)
        ? Num.clamp(parseTableSpan(raw.rowSpan, maxTableRowSpan), { minimum: 1, maximum: table.rows.length - r })
        : 1
      const addedCovered = rs * cs - 1
      if (addedCovered > maxTableCoveredCells - coveredCount) {
        throw OfficeError.make({
          reason: Unsupported.make({
            message: `Table spans exceed the maximum covered cell limit (${maxTableCoveredCells})`
          })
        })
      }
      coveredCount += addedCovered
      for (let dr = 0; dr < rs; dr++) {
        for (let dc = 0; dc < cs; dc++) {
          if (dr === 0 && dc === 0) continue
          occupied.add(`${r + dr},${col + dc}`)
        }
      }
      col += cs
      if (col > maxCols) maxCols = col
    }
  }
  if (table.rows.length > 0 && maxCols > Math.floor((authoredCells + maxTableCoveredCells) / table.rows.length)) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message:
          `Table grid (${table.rows.length} rows x ${maxCols} columns) exceeds the maximum implicit padding limit (${maxTableCoveredCells} cells)`
      })
    })
  }
  const widths = Arr.makeBy(maxCols, (column) => table.widths?.[column] ?? Math.floor(468 / maxCols))

  const rowVSpans = new Map<number, { remaining: number; colSpan: number; fill: string | undefined }>()
  const renderedRows: Array<Xml.Element> = []
  for (let index = 0; index < table.rows.length; index++) {
    const row = table.rows[index]!
    const header = table.header === true && index === 0
    const stripe = !header && table.stripeFill !== undefined &&
      (table.header === true ? index % 2 === 0 : index % 2 === 1)
    const rowFill = header ? table.headerFill : stripe ? table.stripeFill : undefined
    const base: TextStyle = header
      ? { bold: true, ...(table.headerColor === undefined ? {} : { color: table.headerColor }) }
      : {}

    const cells: Array<Xml.Element> = []
    let col = 0
    let idx = 0
    while (col < maxCols) {
      const active = rowVSpans.get(col)
      if (active !== undefined) {
        const spanWidth = Num.sumAll(widths.slice(col, col + active.colSpan))
        cells.push(
          el("w:tc", {}, [
            el("w:tcPr", {}, [
              el("w:tcW", { "w:w": twips(spanWidth), "w:type": "dxa" }),
              ...(active.colSpan > 1 ? [val("w:gridSpan", active.colSpan)] : []),
              el("w:vMerge"),
              ...optional(active.fill, (f) => el("w:shd", { "w:val": "clear", "w:color": "auto", "w:fill": f }))
            ]),
            paragraphElement(context, "", table.cell ?? {}, base)
          ])
        )
        if (active.remaining <= 1) rowVSpans.delete(col)
        else rowVSpans.set(col, { ...active, remaining: active.remaining - 1 })
        col += active.colSpan
        continue
      }

      const raw = row[idx++]
      const tc: TableCell | undefined = raw !== undefined && isTableCell(raw) ? raw : undefined
      const content: CellContent = tc !== undefined ? tc.content : (raw !== undefined && !isTableCell(raw) ? raw : "")
      const maxCs = Num.clamp(parseTableSpan(tc?.colSpan, maxTableColSpan), { minimum: 1, maximum: maxCols - col })
      let colSpan = 1
      while (colSpan < maxCs && !isColOccupiedByVSpan(rowVSpans, col + colSpan)) colSpan++
      const rowSpan = Num.clamp(parseTableSpan(tc?.rowSpan, maxTableRowSpan), {
        minimum: 1,
        maximum: table.rows.length - index
      })
      const fill = tc?.fill ?? rowFill
      const cellBase: TextStyle = {
        ...base,
        ...(tc?.bold === undefined ? {} : { bold: tc.bold }),
        ...(tc?.color === undefined ? {} : { color: tc.color })
      }
      const cellParaFormat = {
        ...table.cell,
        ...(tc?.align === undefined ? {} : { align: tc.align })
      }
      const spanWidth = Num.sumAll(widths.slice(col, col + colSpan))
      if (rowSpan > 1) {
        rowVSpans.set(col, { remaining: rowSpan - 1, colSpan, fill })
      }
      cells.push(
        el("w:tc", {}, [
          el("w:tcPr", {}, [
            el("w:tcW", { "w:w": twips(spanWidth), "w:type": "dxa" }),
            ...(colSpan > 1 ? [val("w:gridSpan", colSpan)] : []),
            ...(rowSpan > 1 ? [val("w:vMerge", "restart")] : []),
            ...cellBorderXml(tc?.border),
            ...optional(fill, (f) => el("w:shd", { "w:val": "clear", "w:color": "auto", "w:fill": f })),
            ...optional(tc?.vAlign, (va) => val("w:vAlign", va))
          ]),
          ...cellElements(context, content, cellParaFormat, cellBase)
        ])
      )
      col += colSpan
    }

    renderedRows.push(
      el("w:tr", {}, [
        ...group("w:trPr", [
          ...(table.keepRows === true ? [el("w:cantSplit")] : []),
          ...(header ? [el("w:tblHeader")] : [])
        ]),
        ...cells
      ])
    )
  }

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
    ...renderedRows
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
  options: ParagraphFormat & {
    readonly style?: string | undefined
    readonly list?: number | undefined
    readonly listLevel?: number | undefined
  },
  base: TextStyle = {}
): Xml.Element =>
  el("w:p", {}, [
    ...group("w:pPr", [
      ...optional(options.style, (style) => val("w:pStyle", styleId(context, "paragraph", style))),
      ...paragraphProperties(options)
    ]),
    ...Arr.flatMap(inlines(content), (part) => inlineElements(context, part, base))
  ])

const inlines = (content: Content): ReadonlyArray<Inline> =>
  typeof content === "string" || "_tag" in content ? [content] : content

const emptyFootnotes = el("w:footnotes", { ...w, ...r }, [
  el("w:footnote", { "w:type": "separator", "w:id": "-1" }, [
    el("w:p", {}, [el("w:r", {}, [el("w:separator")])])
  ]),
  el("w:footnote", { "w:type": "continuationSeparator", "w:id": "0" }, [
    el("w:p", {}, [el("w:r", {}, [el("w:continuationSeparator")])])
  ])
])

const addFootnote = (context: Context, content: Content): number => {
  const id = ++context.lastFootnote
  const owner = context.part
  context.part = Opc.related(context.doc.package, context.doc.main, "footnotes")[0] ?? "word/footnotes.xml"
  const noteRuns = Arr.flatMap(inlines(content), (part) => inlineElements(context, part, {}))
  context.part = owner
  const noteEl = el("w:footnote", { "w:id": String(id) }, [
    el("w:p", {}, [
      el("w:r", {}, [
        el("w:rPr", {}, [val("w:vertAlign", "superscript")]),
        el("w:footnoteRef")
      ]),
      el("w:r", {}, [textElement(" ")]),
      ...noteRuns
    ])
  ])
  context.doc = updatePart(
    context.doc,
    "footnotes",
    emptyFootnotes,
    (xml) => withChildren(xml, [...xml.children, noteEl])
  )
  return id
}

const addComment = (context: Context, c: Comment): number => {
  const id = ++context.lastComment
  const attrs: Record<string, string> = {
    "w:id": String(id),
    "w:author": c.author,
    ...(c.date === undefined ? {} : { "w:date": c.date })
  }
  const commentEl = el("w:comment", attrs, [
    el("w:p", {}, [runElement(context, { _tag: "Text", text: c.text })])
  ])
  context.doc = updatePart(
    context.doc,
    "comments",
    el("w:comments", { ...w, ...r }),
    (xml) => withChildren(xml, [...xml.children, commentEl])
  )
  return id
}

const fieldInstruction = (kind: Field["kind"]): { readonly instr: string; readonly fallback: string } => {
  switch (kind) {
    case "page":
      return { instr: " PAGE ", fallback: "1" }
    case "pages":
      return { instr: " NUMPAGES ", fallback: "1" }
    case "date":
      return { instr: " DATE ", fallback: "" }
    case "title":
      return { instr: " TITLE ", fallback: "" }
    case "author":
      return { instr: " AUTHOR ", fallback: "" }
    case "toc":
      return { instr: " TOC \\o \"1-3\" \\h \\z \\u ", fallback: "" }
  }
}

const inlineElements = (
  context: Context,
  part: Inline,
  base: TextStyle
): ReadonlyArray<Xml.Element> => {
  if (typeof part === "string") return [runElement(context, { ...base, _tag: "Text", text: part })]
  if (part._tag === "Text") return [runElement(context, { ...base, ...part })]
  if (part._tag === "Image") return [imageRun(context, part)]
  if (part._tag === "Equation") {
    const children = texToOmml(part.tex, textProperties({ color: base.color, size: base.size }))
    if (children.length === 0) return []
    const namespace = { "xmlns:m": mathNamespace }
    return [
      part.display === true
        ? el("m:oMathPara", namespace, [el("m:oMath", {}, children)])
        : el("m:oMath", namespace, children)
    ]
  }
  if (part._tag === "Field") {
    const { instr, fallback } = fieldInstruction(part.kind)
    return [
      el("w:fldSimple", { "w:instr": instr }, [
        runElement(context, { ...base, ...part.style, _tag: "Text", text: fallback })
      ])
    ]
  }
  if (part._tag === "Footnote") {
    const id = addFootnote(context, part.content)
    return [
      el("w:r", {}, [
        el("w:rPr", {}, [val("w:vertAlign", "superscript")]),
        el("w:footnoteReference", { "w:id": String(id) })
      ])
    ]
  }
  if (part._tag === "Comment") {
    const id = String(addComment(context, part))
    const inner = Arr.flatMap(inlines(part.content), (p) => inlineElements(context, p, base))
    return [
      el("w:commentRangeStart", { "w:id": id }),
      ...inner,
      el("w:commentRangeEnd", { "w:id": id }),
      el("w:r", {}, [el("w:commentReference", { "w:id": id })])
    ]
  }
  if (part._tag === "TrackedChange") {
    const id = String(++context.lastRevision)
    const attrs: Record<string, string> = {
      "w:id": id,
      "w:author": part.author,
      ...(part.date === undefined ? {} : { "w:date": part.date })
    }
    const runStyle = { ...base, ...part.style }
    const rPr = group("w:rPr", [
      ...optional(runStyle.style, (style) => val("w:rStyle", styleId(context, "character", style))),
      ...textProperties(runStyle)
    ])
    if (part.kind === "insert") {
      return [el("w:ins", attrs, [runElement(context, { ...runStyle, _tag: "Text", text: part.text })])]
    }
    return [
      el("w:del", attrs, [
        el("w:r", {}, [...rPr, el("w:delText", { "xml:space": "preserve" }, [part.text])])
      ])
    ]
  }
  const runs = Arr.flatMap(
    inlines(part.content),
    (text) => inlineElements(context, text, { ...base, style: "Hyperlink" })
  )
  if (Str.startsWith("#")(part.url)) return [el("w:hyperlink", { "w:anchor": Str.slice(1)(part.url) }, runs)]
  const [pkg, id] = Opc.relateExternal(context.doc.package, context.part, "hyperlink", part.url)
  context.doc = make(pkg, context.doc.main)
  return [el("w:hyperlink", { ...relationshipNamespace(context), "r:id": id }, runs)]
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

const paragraphBorderSide = (side: "top" | "left" | "bottom" | "right", border: ParagraphBorder): Xml.Element =>
  el(`w:${side}`, {
    "w:val": "single",
    "w:sz": String(Math.round(border.width * 8)),
    "w:space": String(Math.round(border.space ?? 4)),
    "w:color": border.color
  })

const paragraphProperties = (
  format: ParagraphFormat & { readonly list?: number | undefined; readonly listLevel?: number | undefined }
): ReadonlyArray<Xml.Element> => {
  const borders = [
    ...optional(format.topBorder, (border) => paragraphBorderSide("top", border)),
    ...optional(format.leftBorder, (border) => paragraphBorderSide("left", border)),
    ...optional(format.bottomBorder, (border) => paragraphBorderSide("bottom", border)),
    ...optional(format.rightBorder, (border) => paragraphBorderSide("right", border))
  ]
  const tabs = format.tabs === undefined || format.tabs.length === 0
    ? []
    : [
      el(
        "w:tabs",
        {},
        Arr.map(format.tabs, (tab) =>
          el("w:tab", {
            "w:val": tab.align ?? "left",
            "w:pos": twips(tab.position),
            ...(tab.leader === undefined || tab.leader === "none" ? {} : { "w:leader": tab.leader })
          }))
      )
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
    ...(format.indent?.right === undefined ? {} : { "w:right": twips(format.indent.right) }),
    ...(format.indent?.firstLine === undefined ? {} : { "w:firstLine": twips(format.indent.firstLine) }),
    ...(format.indent?.hanging === undefined ? {} : { "w:hanging": twips(format.indent.hanging) })
  }
  return [
    ...flag("w:keepNext", format.keepWithNext),
    ...flag("w:keepLines", format.keepLines),
    ...flag("w:pageBreakBefore", format.pageBreakBefore),
    ...optional(format.list, (list) => el("w:numPr", {}, [val("w:ilvl", format.listLevel ?? 0), val("w:numId", list)])),
    ...group("w:pBdr", borders),
    ...optional(format.fill, (fill) => el("w:shd", { "w:val": "clear", "w:color": "auto", "w:fill": fill })),
    ...tabs,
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
    ...flag("w:strike", style.strike),
    ...optional(style.color, (color) => val("w:color", color)),
    ...optional(style.size, (size) => val("w:sz", Math.round(size * 2))),
    ...complex(optional(style.size, (size) => val("w:szCs", Math.round(size * 2)))),
    ...optional(style.highlight, (hl) => val("w:highlight", hl)),
    ...optional(style.underline, (on) => val("w:u", on ? "single" : "none")),
    ...optional(style.vertAlign, (va) => val("w:vertAlign", va))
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
  "heading 4": { ...heading1, outlineLevel: 3, size: 11, italic: true },
  "heading 5": { ...heading1, outlineLevel: 4, size: 10.5 },
  "heading 6": { ...heading1, outlineLevel: 5, size: 10, italic: true },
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
const listDefinition = (numbering: Xml.Element, kind: List["kind"], targetLevel = 0): Xml.Element | undefined =>
  Arr.filter(childrenNamed(numbering, "w:abstractNum"), (definition) => {
    const lvls = childrenNamed(definition, "w:lvl")
    const level = Arr.filter(lvls, (l) => l.attributes["w:ilvl"] === "0")[0]
    const format = child(level, "w:numFmt")?.attributes["w:val"]
    const text = child(level, "w:lvlText")?.attributes["w:val"] ?? ""
    // A level that names a style numbers that style's paragraphs, such as headings
    if (level === undefined || child(level, "w:pStyle") !== undefined) return false
    const matchesLevel0 = kind === "bullet"
      ? format === "bullet" && Str.isNonEmpty(Str.trim(text))
      : format === "decimal" && text === "%1."
    if (!matchesLevel0) return false
    if (targetLevel <= 0) return true
    const sub = Arr.filter(lvls, (l) => l.attributes["w:ilvl"] === String(targetLevel))[0]
    if (sub === undefined || child(sub, "w:pStyle") !== undefined) return false
    const subFmt = child(sub, "w:numFmt")?.attributes["w:val"]
    return kind === "bullet" ? subFmt === "bullet" : subFmt !== undefined && subFmt !== "bullet" && subFmt !== "none"
  })[0]

const bulletGlyphs = ["•", "◦", "▪"] as const
const numberFormats = ["decimal", "lowerLetter", "lowerRoman"] as const

const abstractListLevels = (kind: List["kind"]): ReadonlyArray<Xml.Element> =>
  Arr.makeBy(9, (lvl) =>
    el("w:lvl", { "w:ilvl": String(lvl) }, [
      val("w:start", 1),
      val("w:numFmt", kind === "bullet" ? "bullet" : numberFormats[lvl % 3]!),
      val("w:lvlText", kind === "bullet" ? bulletGlyphs[lvl % 3]! : `%${lvl + 1}.`),
      val("w:lvlJc", "left"),
      el("w:pPr", {}, [el("w:ind", { "w:left": String(720 * (lvl + 1)), "w:hanging": "360" })])
    ]))

const maxListStart = 2_147_483_647

/** Adds a list with an id of its own, which is what restarts numbering at `start` (default 1). */
const addList = (context: Context, kind: List["kind"], start = 1, level = 0): number => {
  const startVal = Number.isInteger(start) && start >= 0 && start <= maxListStart ? start : 1
  const ilvl = Num.clamp(level, { minimum: 0, maximum: 8 })
  let id = 1
  context.doc = updatePart(context.doc, "numbering", el("w:numbering", w), (xml) => {
    const nextId = (name: string, attribute: string) =>
      Arr.reduce(childrenNamed(xml, name), 0, (max, node) => Math.max(max, Number(node.attributes[attribute]))) + 1
    id = nextId("w:num", "w:numId")
    const existing = listDefinition(xml, kind, ilvl)
    const definition = existing ??
      el("w:abstractNum", { "w:abstractNumId": String(nextId("w:abstractNum", "w:abstractNumId")) }, [
        val("w:multiLevelType", "hybridMultilevel"),
        ...abstractListLevels(kind)
      ])
    const list = el("w:num", { "w:numId": String(id) }, [
      val("w:abstractNumId", definition.attributes["w:abstractNumId"] ?? ""),
      ...(kind === "bullet"
        ? []
        : [el("w:lvlOverride", { "w:ilvl": String(ilvl) }, [val("w:startOverride", startVal)])])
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
  type: "styles" | "numbering" | "footnotes" | "comments",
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
export const decode: (bytes: Uint8Array) => Effect.Effect<Document, OfficeError> = Effect.fn(
  "Docx.decode"
)(
  function*(bytes: Uint8Array) {
    const doc = yield* openFile("Document", bytes, { root: "w:document", xmlns: "xmlns:w", namespace: w["xmlns:w"] })
    if (child(root(doc), "w:body") === undefined) {
      return yield* OfficeError.make({ reason: Unsupported.make({ message: "The document has no body" }) })
    }
    const corePath = corePropsPath(doc.package)
    const pkg = yield* Opc.parseParts(doc.package, [
      ...textParts(doc.package, doc.main),
      ...Opc.related(doc.package, doc.main, "styles"),
      ...Opc.related(doc.package, doc.main, "numbering"),
      ...Opc.related(doc.package, doc.main, "footnotes"),
      ...Opc.related(doc.package, doc.main, "endnotes"),
      ...Opc.related(doc.package, doc.main, "comments"),
      ...(corePath === undefined ? [] : [corePath])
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
