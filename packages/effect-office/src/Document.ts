/**
 * Format-agnostic semantic document intermediate representation (`Document`)
 * shared across prose, office, publishing, and media conversions.
 *
 * **Details**
 *
 * `Document` models portable document structure — headings, paragraphs, inline
 * formatting, links, images, code blocks, blockquotes/callouts, nested lists,
 * checklists, tables, horizontal rules, and metadata — without coupling to any
 * single file format. Format adapters in `Convert` read into and write
 * out of `Document` in O(N) adapters instead of O(N²) pairwise converters.
 *
 * @stability experimental
 * @since 0.3.0
 */
import * as Arr from "effect/Array"
import { dual } from "effect/Function"
import * as Pipeable from "effect/Pipeable"
import * as Predicate from "effect/Predicate"
import * as Str from "effect/String"
import { mathText } from "./internal/math.ts"
import { placeCells } from "./internal/spans.ts"

/**
 * Plain text inline run.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Text {
  readonly _tag: "Text"
  readonly text: string
}

/**
 * Bold / strong inline span.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Strong {
  readonly _tag: "Strong"
  readonly children: ReadonlyArray<Inline>
}

/**
 * Italic / emphasized inline span.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Emphasis {
  readonly _tag: "Emphasis"
  readonly children: ReadonlyArray<Inline>
}

/**
 * Underlined inline span.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Underline {
  readonly _tag: "Underline"
  readonly children: ReadonlyArray<Inline>
}

/**
 * Strikethrough inline span.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Strike {
  readonly _tag: "Strike"
  readonly children: ReadonlyArray<Inline>
}

/**
 * Superscript inline span.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Superscript {
  readonly _tag: "Superscript"
  readonly children: ReadonlyArray<Inline>
}

/**
 * Subscript inline span.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Subscript {
  readonly _tag: "Subscript"
  readonly children: ReadonlyArray<Inline>
}

/**
 * Inline monospace code span.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Code {
  readonly _tag: "Code"
  readonly code: string
}

/**
 * Inline hyperlink.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Link {
  readonly _tag: "Link"
  readonly url: string
  readonly title?: string | undefined
  readonly children: ReadonlyArray<Inline>
}

/**
 * Inline or standalone image reference, optionally carrying raw image bytes.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Image {
  readonly _tag: "Image"
  readonly url: string
  readonly alt: string
  readonly title?: string | undefined
  readonly bytes?: Uint8Array | undefined
  readonly mimeType?: string | undefined
}

/**
 * A note, at the place in the text that refers to it.
 *
 * **Details**
 *
 * Notes have no number of their own. Each format numbers them in the order they appear, and
 * a note that is used in several places is numbered once where the format allows it.
 *
 * @stability experimental
 * @category models
 * @since 0.7.0
 */
export interface Footnote {
  readonly _tag: "Footnote"
  readonly children: ReadonlyArray<Inline>
}

/**
 * An equation in a line of text, as TeX.
 *
 * @see {@link MathBlock} for an equation on a line of its own
 *
 * @stability experimental
 * @category models
 * @since 0.10.0
 */
export interface MathInline {
  readonly _tag: "Math"
  readonly tex: string
}

/**
 * Explicit hard line break within a paragraph or inline sequence.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface HardBreak {
  readonly _tag: "HardBreak"
}

/**
 * Any inline semantic node.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export type Inline =
  | Text
  | Strong
  | Emphasis
  | Underline
  | Strike
  | Superscript
  | Subscript
  | Code
  | Link
  | Image
  | HardBreak
  | Footnote
  | MathInline

/**
 * Shorthand input accepted by inline and block constructors.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export type InlineInput = string | Inline | ReadonlyArray<string | Inline>

/**
 * Heading depth (`1` through `6`).
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export type HeadingLevel = 1 | 2 | 3 | 4 | 5 | 6

/**
 * Optional callout / admonition semantic kind for a blockquote.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export type CalloutKind = "note" | "tip" | "important" | "warning" | "caution"

/**
 * Table column horizontal alignment.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export type Align = "left" | "center" | "right" | undefined

/**
 * Heading block (`h1`–`h6`).
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Heading {
  readonly _tag: "Heading"
  readonly level: HeadingLevel
  readonly children: ReadonlyArray<Inline>
}

/**
 * Paragraph block.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Paragraph {
  readonly _tag: "Paragraph"
  readonly children: ReadonlyArray<Inline>
}

/**
 * Fenced or preformatted code block.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface CodeBlock {
  readonly _tag: "CodeBlock"
  readonly language?: string | undefined
  readonly code: string
}

/**
 * An equation on a line of its own, as TeX.
 *
 * @see {@link MathInline} for an equation in a line of text
 *
 * @stability experimental
 * @category models
 * @since 0.10.0
 */
export interface MathBlock {
  readonly _tag: "MathBlock"
  readonly tex: string
}

/**
 * Blockquote or semantic callout/admonition block.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Blockquote {
  readonly _tag: "Blockquote"
  readonly callout?: CalloutKind | undefined
  readonly blocks: ReadonlyArray<Block>
}

/**
 * Ordered, unordered, or task list block supporting nested blocks per item.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface List {
  readonly _tag: "List"
  readonly ordered: boolean
  readonly start?: number | undefined
  readonly items: ReadonlyArray<ReadonlyArray<Block>>
  readonly checked?: ReadonlyArray<boolean | undefined> | undefined
}

/**
 * Cells of a table that are shown as one.
 *
 * **Details**
 *
 * `row` and `column` count from 0 and give the top-left cell, whose content is shown. Row 0
 * is the header row, and row 1 is the first of the table's `rows`.
 *
 * @stability experimental
 * @category models
 * @since 0.8.0
 */
export interface MergedCells {
  readonly row: number
  readonly column: number
  readonly rowSpan: number
  readonly colSpan: number
}

/**
 * What a table cell can be made from: a line of text, or blocks such as paragraphs, lists and
 * other tables.
 *
 * @stability experimental
 * @category models
 * @since 0.10.0
 */
export type CellInput = InlineInput | Block | ReadonlyArray<Block>

/**
 * A table cell that can span columns and rows, for {@link table}.
 *
 * @stability experimental
 * @category models
 * @since 0.8.0
 */
export interface TableCell {
  readonly _tag: "TableCell"
  readonly content: CellInput
  readonly colSpan?: number | undefined
  readonly rowSpan?: number | undefined
}

/**
 * Structured table block with header row, column alignments, and body rows.
 *
 * **Details**
 *
 * `headers` and `rows` have a cell for every column, also where cells are merged. Those that
 * an area in `merged` covers, other than its top-left cell, are empty.
 *
 * A cell holds blocks, as a list item does: one paragraph for a line of text, and none when
 * it is empty. {@link blocksText} gives its text. Formats whose cells hold only text, such as
 * Markdown, get the text of the blocks on one line.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Table {
  readonly _tag: "Table"
  readonly headers: ReadonlyArray<ReadonlyArray<Block>>
  readonly align: ReadonlyArray<Align>
  readonly rows: ReadonlyArray<ReadonlyArray<ReadonlyArray<Block>>>
  readonly merged?: ReadonlyArray<MergedCells> | undefined
}

/**
 * Horizontal thematic break / section divider.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Rule {
  readonly _tag: "Rule"
}

/**
 * Any block-level semantic node.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export type Block =
  | Heading
  | Paragraph
  | CodeBlock
  | Blockquote
  | List
  | Table
  | Rule
  | MathBlock

/**
 * Portable document-level metadata.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Metadata {
  readonly title?: string | undefined
  readonly author?: string | undefined
  readonly subject?: string | undefined
  readonly description?: string | undefined
  readonly language?: string | undefined
  readonly keywords?: ReadonlyArray<string> | undefined
}

/**
 * A format-agnostic semantic document consisting of optional metadata and an
 * ordered sequence of blocks.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface Document extends Pipeable.Pipeable {
  readonly _tag: "SemanticDocument"
  readonly metadata?: Metadata | undefined
  readonly blocks: ReadonlyArray<Block>
}

/**
 * Heading outline entry returned by {@link headings}.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface HeadingEntry {
  readonly level: HeadingLevel
  readonly text: string
}

/**
 * Link summary entry returned by {@link links}.
 *
 * @stability experimental
 * @category models
 * @since 0.3.0
 */
export interface LinkEntry {
  readonly url: string
  readonly text: string
  readonly title?: string | undefined
}

// -- Predicates -------------------------------------------------------------

/**
 * Returns `true` when `u` is a semantic {@link Document}.
 *
 * @stability experimental
 * @category refinements
 * @since 0.3.0
 */
export const isDocument = (u: unknown): u is Document =>
  Predicate.isTagged(u, "SemanticDocument") &&
  Arr.isArray((u as { readonly blocks?: unknown }).blocks) &&
  typeof (u as { readonly pipe?: unknown }).pipe === "function"

// -- Constructors -----------------------------------------------------------

const toInlines = (input: InlineInput): ReadonlyArray<Inline> => {
  if (typeof input === "string") return input.length === 0 ? [] : [{ _tag: "Text", text: input }]
  if (Arr.isArray(input)) {
    return Arr.flatMap(
      input as ReadonlyArray<string | Inline>,
      (part): ReadonlyArray<Inline> =>
        typeof part === "string" ? (part.length === 0 ? [] : [{ _tag: "Text", text: part }]) : [part]
    )
  }
  return [input as Inline]
}

/**
 * Creates a semantic {@link Document} from blocks and optional metadata.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const make = (blocks: ReadonlyArray<Block>, metadata?: Metadata): Document => ({
  _tag: "SemanticDocument",
  ...(metadata === undefined ? {} : { metadata }),
  blocks,
  pipe() {
    return Pipeable.pipeArguments(this, arguments)
  }
})

/**
 * An empty semantic document.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const empty: Document = make([])

/**
 * Creates a plain {@link Text} inline node.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const text = (value: string): Text => ({ _tag: "Text", text: value })

/**
 * Creates a bold {@link Strong} inline node.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const strong = (content: InlineInput): Strong => ({ _tag: "Strong", children: toInlines(content) })

/**
 * Creates an italic {@link Emphasis} inline node.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const emphasis = (content: InlineInput): Emphasis => ({ _tag: "Emphasis", children: toInlines(content) })

/**
 * Creates an {@link Underline} inline node.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const underline = (content: InlineInput): Underline => ({ _tag: "Underline", children: toInlines(content) })

/**
 * Creates a strikethrough {@link Strike} inline node.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const strike = (content: InlineInput): Strike => ({ _tag: "Strike", children: toInlines(content) })

/**
 * Creates a {@link Superscript} inline node.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const superscript = (content: InlineInput): Superscript => ({
  _tag: "Superscript",
  children: toInlines(content)
})

/**
 * Creates a {@link Subscript} inline node.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const subscript = (content: InlineInput): Subscript => ({ _tag: "Subscript", children: toInlines(content) })

/**
 * Creates an inline {@link Code} span.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const code = (value: string): Code => ({ _tag: "Code", code: value })

/**
 * Creates a {@link Link} inline node.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const link = (
  content: InlineInput,
  url: string,
  options?: { readonly title?: string | undefined }
): Link => ({
  _tag: "Link",
  url,
  ...(options?.title === undefined ? {} : { title: options.title }),
  children: toInlines(content)
})

/**
 * Creates an {@link Image} inline node.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const image = (
  url: string,
  options?: {
    readonly alt?: string | undefined
    readonly title?: string | undefined
    readonly bytes?: Uint8Array | undefined
    readonly mimeType?: string | undefined
  }
): Image => ({
  _tag: "Image",
  url,
  alt: options?.alt ?? "",
  ...(options?.title === undefined ? {} : { title: options.title }),
  ...(options?.bytes === undefined ? {} : { bytes: options.bytes }),
  ...(options?.mimeType === undefined ? {} : { mimeType: options.mimeType })
})

/**
 * Creates a note, which belongs where the text refers to it.
 *
 * **Example** (Adding a note to a paragraph)
 *
 * ```ts import.meta.vitest
 * import { Convert, Document, Markdown } from "@jpowersdev/effect-office"
 *
 * const doc = Document.make([
 *   Document.paragraph(["Beds are full", Document.footnote("As of 7 am."), "."])
 * ])
 *
 * Markdown.encodeString(Convert.documentToMarkdown(doc)) // => "Beds are full[^1].\n\n[^1]: As of 7 am.\n"
 * ```
 *
 * @stability experimental
 * @category constructors
 * @since 0.7.0
 */
export const footnote = (content: InlineInput): Footnote => ({ _tag: "Footnote", children: toInlines(content) })

/**
 * Creates an equation in a line of text, from TeX.
 *
 * **Details**
 *
 * The equation is the TeX between the `$` signs, without them. It becomes an equation that can be
 * edited in Word and OpenDocument files, MathML in web pages and books, and `$…$` in Markdown.
 * PDF files have it as text on one line.
 *
 * **Example** (Writing an equation)
 *
 * ```ts import.meta.vitest
 * import { Convert, Document, Markdown } from "@jpowersdev/effect-office"
 *
 * const doc = Document.make([Document.paragraph(["Mass is ", Document.math("E = mc^2"), "."])])
 *
 * Markdown.encodeString(Convert.documentToMarkdown(doc)) // => "Mass is $E = mc^2$.\n"
 * Document.plainText(doc) // => "Mass is E = mc²."
 * ```
 *
 * @see {@link mathBlock} for an equation on a line of its own
 *
 * @stability experimental
 * @category constructors
 * @since 0.10.0
 */
export const math = (tex: string): MathInline => ({ _tag: "Math", tex })

/**
 * Explicit hard line break inline singleton.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const hardBreak: HardBreak = { _tag: "HardBreak" }

/**
 * Creates a {@link Heading} block (`h1`–`h6`).
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const heading = (level: HeadingLevel, content: InlineInput): Heading => ({
  _tag: "Heading",
  level,
  children: toInlines(content)
})

/**
 * Creates a {@link Paragraph} block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const paragraph = (content: InlineInput): Paragraph => ({
  _tag: "Paragraph",
  children: toInlines(content)
})

/**
 * Creates a {@link CodeBlock}.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const codeBlock = (value: string, language?: string): CodeBlock => ({
  _tag: "CodeBlock",
  ...(language === undefined ? {} : { language }),
  code: value
})

/**
 * Creates an equation on a line of its own, from TeX.
 *
 * @see {@link math} for an equation in a line of text
 *
 * @stability experimental
 * @category constructors
 * @since 0.10.0
 */
export const mathBlock = (tex: string): MathBlock => ({ _tag: "MathBlock", tex })

/**
 * Creates a {@link Blockquote} (or callout when `options.callout` is set).
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const blockquote = (
  blocks: ReadonlyArray<Block>,
  options?: { readonly callout?: CalloutKind | undefined }
): Blockquote => ({
  _tag: "Blockquote",
  ...(options?.callout === undefined ? {} : { callout: options.callout }),
  blocks
})

/**
 * Creates a {@link List} block with full nested block items.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const list = (
  items: ReadonlyArray<ReadonlyArray<Block>>,
  options?: {
    readonly ordered?: boolean | undefined
    readonly start?: number | undefined
    readonly checked?: ReadonlyArray<boolean | undefined> | undefined
  }
): List => ({
  _tag: "List",
  ordered: options?.ordered ?? false,
  ...(options?.start === undefined ? {} : { start: options.start }),
  items,
  ...(options?.checked === undefined ? {} : { checked: options.checked })
})

/**
 * Creates an unordered bullet {@link List} from inline items.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const bulletList = (items: ReadonlyArray<InlineInput>): List => ({
  _tag: "List",
  ordered: false,
  items: Arr.map(items, (item) => [paragraph(item)])
})

/**
 * Creates an ordered numbered {@link List} from inline items.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const orderedList = (items: ReadonlyArray<InlineInput>, start?: number): List => ({
  _tag: "List",
  ordered: true,
  ...(start === undefined ? {} : { start }),
  items: Arr.map(items, (item) => [paragraph(item)])
})

/**
 * Creates a table cell that spans columns or rows.
 *
 * @see {@link table} for where such cells go
 *
 * @stability experimental
 * @category constructors
 * @since 0.8.0
 */
export const cell = (
  content: CellInput,
  options?: { readonly colSpan?: number | undefined; readonly rowSpan?: number | undefined }
): TableCell => ({ _tag: "TableCell", content, ...options })

const isTableCell = (input: CellInput | TableCell): input is TableCell =>
  typeof input !== "string" && "_tag" in input && input._tag === "TableCell"

const blockTags: Readonly<Record<Block["_tag"], true>> = {
  Heading: true,
  Paragraph: true,
  CodeBlock: true,
  Blockquote: true,
  List: true,
  Table: true,
  Rule: true,
  MathBlock: true
}

const isBlock = (part: string | Inline | Block): part is Block => typeof part !== "string" && part._tag in blockTags

/** The blocks of a cell: those given, or a paragraph of the text. */
const toCellBlocks = (input: CellInput): ReadonlyArray<Block> => {
  const parts: ReadonlyArray<string | Inline | Block> = Arr.isArray(input)
    ? input as ReadonlyArray<string | Inline | Block>
    : [input as string | Inline | Block]
  if (parts.length > 0 && Arr.every(parts, isBlock)) return parts
  const children = toInlines(input as InlineInput)
  return children.length === 0 ? [] : [{ _tag: "Paragraph", children }]
}

const spanOf = (span: number | undefined): number =>
  span === undefined || Number.isNaN(span) ? 1 : Math.max(1, Math.trunc(span))

/**
 * Creates a {@link Table} block.
 *
 * **Details**
 *
 * A row leaves out the cells that a {@link cell} with a `colSpan` or `rowSpan` covers, as in
 * HTML.
 *
 * **Example** (Merging cells)
 *
 * ```ts import.meta.vitest
 * import { Document } from "@jpowersdev/effect-office"
 *
 * const block = Document.table(
 *   ["Region", Document.cell("Sales", { colSpan: 2 })],
 *   [[Document.cell("East", { rowSpan: 2 }), "Q1", "10"], ["Q2", "12"]]
 * )
 *
 * block.merged?.[0] // => { row: 0, column: 1, rowSpan: 1, colSpan: 2 }
 * block.merged?.[1] // => { row: 1, column: 0, rowSpan: 2, colSpan: 1 }
 * block.rows[1]?.map(Document.blocksText) // => ["", "Q2", "12"]
 * ```
 *
 * **Example** (A list in a cell)
 *
 * ```ts import.meta.vitest
 * import { Document } from "@jpowersdev/effect-office"
 *
 * const checks = Document.list([[Document.paragraph("Doors")], [Document.paragraph("Carts")]])
 * const block = Document.table(["Shift", "Checks"], [["Night", [Document.paragraph("First:"), checks]]])
 *
 * block.rows[0]?.map(Document.blocksText) // => ["Night", "First:\nDoors\nCarts"]
 * ```
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const table = (
  headers: ReadonlyArray<CellInput | TableCell>,
  rows: ReadonlyArray<ReadonlyArray<CellInput | TableCell>>,
  align?: ReadonlyArray<Align>
): Table => {
  const grid = placeCells<ReadonlyArray<Block>>(
    Arr.map([headers, ...rows], (cells) =>
      Arr.map(cells, (input) =>
        isTableCell(input)
          ? { value: toCellBlocks(input.content), colSpan: spanOf(input.colSpan), rowSpan: spanOf(input.rowSpan) }
          : { value: toCellBlocks(input), colSpan: 1, rowSpan: 1 })),
    []
  )
  const placed = grid.rows[0] ?? []
  return {
    _tag: "Table",
    headers: placed,
    align: align ?? Arr.makeBy(placed.length, () => undefined),
    rows: Arr.drop(grid.rows, 1),
    ...(grid.merged.length === 0 ? {} : { merged: grid.merged })
  }
}

/**
 * Horizontal rule block singleton.
 *
 * @stability experimental
 * @category constructors
 * @since 0.3.0
 */
export const rule: Rule = { _tag: "Rule" }

// -- Normalization & Plain Text ---------------------------------------------

/**
 * Extracts plain text from an inline node sequence.
 *
 * @stability experimental
 * @category accessors
 * @since 0.3.0
 */
export const inlinesText = (inlines: ReadonlyArray<Inline>): string =>
  Arr.join(
    Arr.map(inlines, (node): string => {
      switch (node._tag) {
        case "Text":
          return node.text
        case "Code":
          return node.code
        case "Image":
          return node.alt
        case "HardBreak":
          return "\n"
        case "Footnote":
          return ""
        case "Math":
          return mathText(node.tex)
        case "Strong":
        case "Emphasis":
        case "Underline":
        case "Strike":
        case "Superscript":
        case "Subscript":
        case "Link":
          return inlinesText(node.children)
      }
    }),
    ""
  )

type InlineWrapperTag = "Strong" | "Emphasis" | "Underline" | "Strike" | "Superscript" | "Subscript"

const isInlineWrapper = (
  node: Inline
): node is Strong | Emphasis | Underline | Strike | Superscript | Subscript =>
  node._tag === "Strong" ||
  node._tag === "Emphasis" ||
  node._tag === "Underline" ||
  node._tag === "Strike" ||
  node._tag === "Superscript" ||
  node._tag === "Subscript"

const mergeNormalizedInto = (target: Array<Inline>, incoming: ReadonlyArray<Inline>): void => {
  if (incoming.length === 0) return
  let start = 0
  if (target.length > 0) {
    const prev = target[target.length - 1]!
    const first = incoming[0]!
    if (prev._tag === "Text" && first._tag === "Text") {
      target[target.length - 1] = { _tag: "Text", text: `${prev.text}${first.text}` }
      start = 1
    } else if (prev._tag === "Code" && first._tag === "Code") {
      target[target.length - 1] = { _tag: "Code", code: `${prev.code}${first.code}` }
      start = 1
    } else if (isInlineWrapper(prev) && prev._tag === first._tag) {
      const mergedChildren = prev.children as Array<Inline>
      mergeNormalizedInto(mergedChildren, (first as typeof prev).children)
      start = 1
    } else if (
      prev._tag === "Link" &&
      first._tag === "Link" &&
      prev.url === first.url &&
      prev.title === first.title
    ) {
      const mergedChildren = prev.children as Array<Inline>
      mergeNormalizedInto(mergedChildren, first.children)
      start = 1
    }
  }
  for (let i = start; i < incoming.length; i++) {
    target.push(incoming[i]!)
  }
}

/**
 * Merges adjacent compatible inline nodes and drops empty runs in linear time.
 *
 * @stability experimental
 * @category normalization
 * @since 0.3.0
 */
export const normalizeInlines = (inlines: ReadonlyArray<Inline>): ReadonlyArray<Inline> => {
  const out: Array<Inline> = []
  let i = 0
  while (i < inlines.length) {
    const node = inlines[i]!
    if (node._tag === "Text") {
      if (node.text.length === 0) {
        i++
        continue
      }
      const parts = [node.text]
      let j = i + 1
      while (j < inlines.length && inlines[j]!._tag === "Text") {
        const nextText = (inlines[j]! as Text).text
        if (nextText.length > 0) parts.push(nextText)
        j++
      }
      const combined = parts.length === 1 ? parts[0]! : Arr.join(parts, "")
      const prev = out[out.length - 1]
      if (prev !== undefined && prev._tag === "Text") {
        out[out.length - 1] = { _tag: "Text", text: `${prev.text}${combined}` }
      } else {
        out.push({ _tag: "Text", text: combined })
      }
      i = j
      continue
    }
    if (node._tag === "Code") {
      if (node.code.length === 0) {
        i++
        continue
      }
      const parts = [node.code]
      let j = i + 1
      while (j < inlines.length && inlines[j]!._tag === "Code") {
        const nextCode = (inlines[j]! as Code).code
        if (nextCode.length > 0) parts.push(nextCode)
        j++
      }
      const combined = parts.length === 1 ? parts[0]! : Arr.join(parts, "")
      const prev = out[out.length - 1]
      if (prev !== undefined && prev._tag === "Code") {
        out[out.length - 1] = { _tag: "Code", code: `${prev.code}${combined}` }
      } else {
        out.push({ _tag: "Code", code: combined })
      }
      i = j
      continue
    }
    if (isInlineWrapper(node)) {
      const tag: InlineWrapperTag = node._tag
      const combined: Array<Inline> = [...node.children]
      let j = i + 1
      while (j < inlines.length && inlines[j]!._tag === tag) {
        for (const ch of (inlines[j]! as typeof node).children) combined.push(ch)
        j++
      }
      const children = normalizeInlines(combined) as Array<Inline>
      if (children.length > 0) {
        const prev = out[out.length - 1]
        if (prev !== undefined && prev._tag === tag) {
          mergeNormalizedInto(prev.children as Array<Inline>, children)
        } else {
          out.push({ _tag: tag, children })
        }
      }
      i = j
      continue
    }
    if (node._tag === "Link") {
      const combined: Array<Inline> = [...node.children]
      let j = i + 1
      while (j < inlines.length) {
        const next = inlines[j]!
        if (next._tag === "Link" && next.url === node.url && next.title === node.title) {
          for (const ch of next.children) combined.push(ch)
          j++
        } else {
          break
        }
      }
      const children = normalizeInlines(combined) as Array<Inline>
      if (children.length > 0) {
        const prev = out[out.length - 1]
        if (prev !== undefined && prev._tag === "Link" && prev.url === node.url && prev.title === node.title) {
          mergeNormalizedInto(prev.children as Array<Inline>, children)
        } else {
          out.push({
            _tag: "Link",
            url: node.url,
            ...(node.title === undefined ? {} : { title: node.title }),
            children
          })
        }
      }
      i = j
      continue
    }
    out.push(node)
    i++
  }
  return out
}

const normalizeBlock = (block: Block): Block => {
  switch (block._tag) {
    case "Heading":
      return { ...block, children: normalizeInlines(block.children) }
    case "Paragraph":
      return { ...block, children: normalizeInlines(block.children) }
    case "Blockquote":
      return { ...block, blocks: Arr.map(block.blocks, normalizeBlock) }
    case "List":
      return { ...block, items: Arr.map(block.items, (item) => Arr.map(item, normalizeBlock)) }
    case "Table":
      return {
        ...block,
        headers: Arr.map(block.headers, Arr.map(normalizeBlock)),
        rows: Arr.map(block.rows, Arr.map(Arr.map(normalizeBlock)))
      }
    case "CodeBlock":
    case "Rule":
    case "MathBlock":
      return block
  }
}

/**
 * Recursively normalizes all inline sequences across a {@link Document}.
 *
 * @stability experimental
 * @category normalization
 * @since 0.3.0
 */
export const normalize = (doc: Document): Document => make(Arr.map(doc.blocks, normalizeBlock), doc.metadata)

const renderBlockText = (block: Block): string => {
  switch (block._tag) {
    case "Heading":
    case "Paragraph":
      return inlinesText(block.children)
    case "CodeBlock":
      return block.code
    case "Blockquote":
      return blocksText(block.blocks)
    case "List":
      return Arr.join(
        Arr.filter(Arr.map(block.items, blocksText), Str.isNonEmpty),
        "\n"
      )
    case "Table": {
      const lines: Array<string> = []
      if (block.headers.length > 0) {
        const headerLine = Arr.join(Arr.map(block.headers, blocksText), "\t")
        if (Str.isNonEmpty(Str.trim(headerLine))) lines.push(headerLine)
      }
      for (const row of block.rows) {
        const rowLine = Arr.join(Arr.map(row, blocksText), "\t")
        if (Str.isNonEmpty(Str.trim(rowLine))) lines.push(rowLine)
      }
      return Arr.join(lines, "\n")
    }
    case "Rule":
      return ""
    case "MathBlock":
      return mathText(block.tex)
  }
}

/**
 * Extracts plain text from a block sequence, separated by newlines.
 *
 * @stability experimental
 * @category accessors
 * @since 0.3.0
 */
export const blocksText = (blocks: ReadonlyArray<Block>): string =>
  Arr.join(Arr.filter(Arr.map(blocks, renderBlockText), Str.isNonEmpty), "\n")

/**
 * Extracts plain text from an entire {@link Document}.
 *
 * **Details**
 *
 * Leaves out notes, which {@link footnotes} collects.
 *
 * @stability experimental
 * @category accessors
 * @since 0.3.0
 */
export const plainText = (doc: Document): string => blocksText(doc.blocks)

// -- Inspection Accessors ---------------------------------------------------

/**
 * Lists all headings in document order as outline entries.
 *
 * @stability experimental
 * @category accessors
 * @since 0.3.0
 */
export const headings = (doc: Document): ReadonlyArray<HeadingEntry> => {
  const out: Array<HeadingEntry> = []
  const visit = (blocks: ReadonlyArray<Block>): void => {
    for (const block of blocks) {
      if (block._tag === "Heading") {
        out.push({ level: block.level, text: inlinesText(block.children) })
      } else if (block._tag === "Blockquote") {
        visit(block.blocks)
      } else if (block._tag === "List") {
        for (const item of block.items) visit(item)
      } else if (block._tag === "Table") {
        for (const row of [block.headers, ...block.rows]) for (const cell of row) visit(cell)
      }
    }
  }
  visit(doc.blocks)
  return out
}

const collectFromInlines = (
  inlines: ReadonlyArray<Inline>,
  onNode: (node: Inline) => void
): void => {
  for (const node of inlines) {
    onNode(node)
    switch (node._tag) {
      case "Strong":
      case "Emphasis":
      case "Underline":
      case "Strike":
      case "Superscript":
      case "Subscript":
      case "Link":
      case "Footnote":
        collectFromInlines(node.children, onNode)
        break
      default:
        break
    }
  }
}

const visitAllInlines = (blocks: ReadonlyArray<Block>, onNode: (node: Inline) => void): void => {
  for (const block of blocks) {
    switch (block._tag) {
      case "Heading":
      case "Paragraph":
        collectFromInlines(block.children, onNode)
        break
      case "Blockquote":
        visitAllInlines(block.blocks, onNode)
        break
      case "List":
        for (const item of block.items) visitAllInlines(item, onNode)
        break
      case "Table":
        for (const row of [block.headers, ...block.rows]) for (const cell of row) visitAllInlines(cell, onNode)
        break
      case "CodeBlock":
      case "Rule":
      case "MathBlock":
        break
    }
  }
}

/**
 * Lists all hyperlinks across a {@link Document} in document order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.3.0
 */
export const links = (doc: Document): ReadonlyArray<LinkEntry> => {
  const out: Array<LinkEntry> = []
  visitAllInlines(doc.blocks, (node) => {
    if (node._tag === "Link") {
      out.push({
        url: node.url,
        text: inlinesText(node.children),
        ...(node.title === undefined ? {} : { title: node.title })
      })
    }
  })
  return out
}

/**
 * Collects every note in a {@link Document}, in the order the text refers to them.
 *
 * @stability experimental
 * @category accessors
 * @since 0.7.0
 */
export const footnotes = (doc: Document): ReadonlyArray<Footnote> => {
  const out = new Set<Footnote>()
  visitAllInlines(doc.blocks, (node) => {
    if (node._tag === "Footnote") out.add(node)
  })
  return Arr.fromIterable(out)
}

/**
 * Lists all {@link Image} nodes across a {@link Document} in document order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.3.0
 */
export const images = (doc: Document): ReadonlyArray<Image> => {
  const out: Array<Image> = []
  visitAllInlines(doc.blocks, (node) => {
    if (node._tag === "Image") out.push(node)
  })
  return out
}

// -- Transformations --------------------------------------------------------

/**
 * Replaces or merges document metadata on a {@link Document}.
 *
 * @stability experimental
 * @category transformations
 * @since 0.3.0
 */
export const setMetadata: {
  (metadata: Metadata): (self: Document) => Document
  (self: Document, metadata: Metadata): Document
} = dual(2, (self: Document, metadata: Metadata): Document => make(self.blocks, { ...self.metadata, ...metadata }))

/**
 * Appends additional blocks to the end of a {@link Document}.
 *
 * @stability experimental
 * @category transformations
 * @since 0.3.0
 */
export const append: {
  (blocks: ReadonlyArray<Block>): (self: Document) => Document
  (self: Document, blocks: ReadonlyArray<Block>): Document
} = dual(
  2,
  (self: Document, blocks: ReadonlyArray<Block>): Document => make([...self.blocks, ...blocks], self.metadata)
)

/**
 * Concatenates two {@link Document} values, preserving `self`'s metadata (with
 * missing fields filled from `that`).
 *
 * @stability experimental
 * @category transformations
 * @since 0.3.0
 */
export const concat: {
  (that: Document): (self: Document) => Document
  (self: Document, that: Document): Document
} = dual(2, (self: Document, that: Document): Document => {
  const metadata = self.metadata === undefined && that.metadata === undefined
    ? undefined
    : { ...that.metadata, ...self.metadata }
  return make([...self.blocks, ...that.blocks], metadata)
})

/**
 * Transforms every top-level block of a {@link Document}.
 *
 * @stability experimental
 * @category transformations
 * @since 0.3.0
 */
export const mapBlocks: {
  (f: (block: Block, index: number) => Block): (self: Document) => Document
  (self: Document, f: (block: Block, index: number) => Block): Document
} = dual(
  2,
  (self: Document, f: (block: Block, index: number) => Block): Document => make(Arr.map(self.blocks, f), self.metadata)
)

/**
 * Replaces each top-level block of a {@link Document} with zero or more blocks.
 *
 * @stability experimental
 * @category transformations
 * @since 0.3.0
 */
export const flatMapBlocks: {
  (f: (block: Block, index: number) => ReadonlyArray<Block>): (self: Document) => Document
  (self: Document, f: (block: Block, index: number) => ReadonlyArray<Block>): Document
} = dual(
  2,
  (self: Document, f: (block: Block, index: number) => ReadonlyArray<Block>): Document =>
    make(Arr.flatMap(self.blocks, f), self.metadata)
)

const mapInlineList = (
  inlines: ReadonlyArray<Inline>,
  f: (node: Inline) => Inline
): ReadonlyArray<Inline> =>
  Arr.map(inlines, (node): Inline => {
    switch (node._tag) {
      case "Strong":
      case "Emphasis":
      case "Underline":
      case "Strike":
      case "Superscript":
      case "Subscript":
        return f({ _tag: node._tag, children: mapInlineList(node.children, f) })
      case "Link":
      case "Footnote":
        return f({ ...node, children: mapInlineList(node.children, f) })
      default:
        return f(node)
    }
  })

const mapBlockInlines = (block: Block, f: (node: Inline) => Inline): Block => {
  switch (block._tag) {
    case "Heading":
      return { ...block, children: mapInlineList(block.children, f) }
    case "Paragraph":
      return { ...block, children: mapInlineList(block.children, f) }
    case "Blockquote":
      return { ...block, blocks: Arr.map(block.blocks, (b) => mapBlockInlines(b, f)) }
    case "List":
      return { ...block, items: Arr.map(block.items, (item) => Arr.map(item, (b) => mapBlockInlines(b, f))) }
    case "Table":
      return {
        ...block,
        headers: Arr.map(block.headers, Arr.map((b) => mapBlockInlines(b, f))),
        rows: Arr.map(block.rows, Arr.map(Arr.map((b) => mapBlockInlines(b, f))))
      }
    case "CodeBlock":
    case "Rule":
    case "MathBlock":
      return block
  }
}

/**
 * Recursively transforms every inline node inside a {@link Document} (bottom-up).
 *
 * @stability experimental
 * @category transformations
 * @since 0.3.0
 */
export const mapInlines: {
  (f: (node: Inline) => Inline): (self: Document) => Document
  (self: Document, f: (node: Inline) => Inline): Document
} = dual(
  2,
  (self: Document, f: (node: Inline) => Inline): Document =>
    make(Arr.map(self.blocks, (b) => mapBlockInlines(b, f)), self.metadata)
)
