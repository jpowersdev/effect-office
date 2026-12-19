/**
 * Create, merge, reorder, and edit PDF files.
 *
 * A `Document` is an immutable value. Pages decoded from an existing PDF come
 * back as `PageNode` values whose objects and streams stay intact when kept,
 * duplicated, reordered, or merged via `flatMap` and `merge`. New pages are
 * described with plain blocks and laid out using the standard PDF fonts.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Effect from "effect/Effect"
import * as Hex from "effect/encoding/Hex"
import { dual } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Pipeable from "effect/Pipeable"
import * as Result from "effect/Result"
import * as Str from "effect/String"
import { inspectImage } from "./internal/images.ts"
import {
  collectReachable,
  decodePdfString,
  decodePngForPdf,
  deflateZlib,
  isArray,
  isDict,
  isName,
  isRef,
  isString,
  parsePdf,
  pdfArray,
  pdfDict,
  pdfName,
  pdfRef,
  pdfStream,
  pdfString,
  type PdfValue,
  remapRefs,
  writePdf
} from "./internal/pdfObjects.ts"
import { extractExistingPageText } from "./internal/pdfText.ts"
import { utf8Encode } from "./internal/text.ts"
import {
  buildToUnicodeCmap,
  encodeFontHex,
  measureParsedFontText,
  type ParsedFont,
  parseFont,
  subsetTrueType
} from "./internal/ttf.ts"
import { OfficeError, Unsupported } from "./OfficeError.ts"

/**
 * Document metadata stored in the PDF `/Info` dictionary.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Metadata {
  readonly title?: string | undefined
  readonly author?: string | undefined
  readonly subject?: string | undefined
}

/**
 * Formatting options for a PDF paragraph block.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ParagraphOptions {
  readonly font?: "sans" | "mono" | "serif" | (string & {}) | undefined
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
  readonly size?: number | undefined
  readonly color?: string | undefined
  readonly align?: "left" | "center" | "right" | undefined
  readonly spaceBefore?: number | undefined
  readonly spaceAfter?: number | undefined
  readonly lineHeight?: number | undefined
  readonly fill?: string | undefined
  readonly leftBorder?: string | undefined
}

/**
 * A text paragraph block.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Paragraph extends ParagraphOptions {
  readonly _tag: "Paragraph"
  readonly text: string
}

/**
 * A bulleted or numbered list block.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface List {
  readonly _tag: "List"
  readonly kind: "bullet" | "number"
  readonly items: ReadonlyArray<string>
  readonly start?: number | undefined
}

/**
 * A table block.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Table {
  readonly _tag: "Table"
  readonly rows: ReadonlyArray<ReadonlyArray<string>>
  readonly header?: boolean | undefined
  readonly headerFill?: string | undefined
  readonly headerColor?: string | undefined
  readonly stripeFill?: string | undefined
  readonly borderColor?: string | undefined
  readonly widths?: ReadonlyArray<number> | undefined
}

/**
 * A PNG or JPEG image block. Dimensions are in points.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Image {
  readonly _tag: "Image"
  readonly bytes: Uint8Array
  readonly width?: number | undefined
  readonly height?: number | undefined
  readonly align?: "left" | "center" | "right" | undefined
  readonly spaceAfter?: number | undefined
}

/**
 * A horizontal divider rule.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Rule {
  readonly _tag: "Rule"
  readonly color?: string | undefined
  readonly width?: number | undefined
  readonly spaceBefore?: number | undefined
  readonly spaceAfter?: number | undefined
}

/**
 * Content block for a generated PDF page.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Block = Paragraph | List | Table | Image | Rule

/**
 * A new PDF page described by blocks. Dimensions and margin are in points
 * (US Letter defaults to `612 x 792`, margin `54`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Page {
  readonly _tag: "Page"
  readonly width: number
  readonly height: number
  readonly margin: number
  readonly blocks: ReadonlyArray<Block>
  readonly footer?: string | undefined
}

/**
 * Options for flowing blocks across multiple pages.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface FlowOptions {
  readonly width?: number | undefined
  readonly height?: number | undefined
  readonly margin?: number | undefined
  readonly footer?: string | ((page: number, total: number) => string) | undefined
}

interface ExistingPageData {
  readonly _tag: "Existing"
  readonly objects: ReadonlyMap<number, PdfValue>
  readonly pageId: number
  readonly width: number
  readonly height: number
  readonly rotation: number
}

type PageItem = Page | ExistingPageData

/**
 * A page currently in a PDF document. Return it from `flatMap` to keep or
 * duplicate it without re-encoding its original objects or streams.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface PageNode {
  readonly _tag: "PageNode"
  readonly index: number
  readonly width: number
  readonly height: number
  readonly rotation: number
  readonly item: PageItem
}

/**
 * A PDF document.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Document extends Pipeable.Pipeable {
  readonly _tag: "Document"
  readonly items: ReadonlyArray<PageItem>
  readonly metadata: Metadata
  readonly fonts: ReadonlyMap<string, Uint8Array>
}

const make = (
  items: ReadonlyArray<PageItem>,
  metadata: Metadata = {},
  fonts: ReadonlyMap<string, Uint8Array> = new Map()
): Document => ({
  _tag: "Document",
  items,
  metadata,
  fonts,
  pipe() {
    return Pipeable.pipeArguments(this, arguments)
  }
})

/**
 * An empty PDF document with no pages.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: Document = /*#__PURE__*/ make([])

/**
 * Creates a PDF page from blocks.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const page = (
  blocks: ReadonlyArray<Block>,
  options?: {
    readonly width?: number | undefined
    readonly height?: number | undefined
    readonly margin?: number | undefined
    readonly footer?: string | undefined
  }
): Page => ({
  _tag: "Page",
  width: options?.width ?? 612,
  height: options?.height ?? 792,
  margin: options?.margin ?? 54,
  blocks,
  ...(options?.footer === undefined ? {} : { footer: options.footer })
})

/**
 * Flows blocks across as many pages as needed, splitting long paragraphs,
 * lists, and tables (repeating header rows on continuation pages).
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const flow = (blocks: ReadonlyArray<Block>, options?: FlowOptions): ReadonlyArray<Page> =>
  flowWithFonts(blocks, options, new Map())

const flowWithFonts = (
  blocks: ReadonlyArray<Block>,
  options: FlowOptions | undefined,
  parsedFonts: ReadonlyMap<string, ParsedFont>
): ReadonlyArray<Page> => {
  const width = options?.width ?? 612
  const height = options?.height ?? 792
  const margin = options?.margin ?? 54
  const contentWidth = width - margin * 2
  const bottomLimit = margin
  const usableHeight = height - margin * 2

  const pagesOut: Array<Array<Block>> = []
  let current: Array<Block> = []
  let y = height - margin

  const flushPage = () => {
    pagesOut.push(current)
    current = []
    y = height - margin
  }

  for (const block of blocks) {
    switch (block._tag) {
      case "Paragraph": {
        const custom = block.font === undefined ? undefined : parsedFonts.get(block.font)
        const font = pickFont(block)
        const size = block.size ?? 10
        const lineHeight = size * (block.lineHeight ?? 1.35)
        const padX = block.fill !== undefined || block.leftBorder !== undefined ? 10 : 0
        const padY = block.fill !== undefined || block.leftBorder !== undefined ? 6 : 0
        const spaceBefore = current.length === 0 ? 0 : (block.spaceBefore ?? 0)
        const spaceAfter = block.spaceAfter ?? 7
        const lines = custom !== undefined
          ? wrapCustomText(block.text, custom, size, contentWidth - padX * 2)
          : wrapText(block.text, font, size, contentWidth - padX * 2)
        const boxHeight = lines.length * lineHeight + padY * 2

        if (y - spaceBefore - boxHeight >= bottomLimit) {
          current.push(current.length === 0 ? { ...block, spaceBefore: 0 } : block)
          y -= spaceBefore + boxHeight + spaceAfter
          break
        }
        if (current.length > 0 && boxHeight <= usableHeight) {
          flushPage()
          current.push({ ...block, spaceBefore: 0 })
          y -= boxHeight + spaceAfter
          break
        }
        // Split multi-line paragraph across pages
        let remaining = lines
        let firstChunk = true
        while (remaining.length > 0) {
          const lead = firstChunk && current.length > 0 ? spaceBefore : 0
          const available = y - lead - bottomLimit - padY * 2
          const fit = Math.floor(available / lineHeight)
          if (fit < 1) {
            if (current.length > 0) {
              flushPage()
              continue
            }
            const chunk = Arr.take(remaining, 1)
            remaining = Arr.drop(remaining, 1)
            current.push({
              ...block,
              text: Arr.join(chunk, "\n"),
              spaceBefore: 0,
              spaceAfter: remaining.length === 0 ? spaceAfter : 0
            })
            y -= chunk.length * lineHeight + padY * 2 + (remaining.length === 0 ? spaceAfter : 0)
            firstChunk = false
            continue
          }
          const chunk = Arr.take(remaining, fit)
          remaining = Arr.drop(remaining, fit)
          const isLast = remaining.length === 0
          current.push({
            ...block,
            text: Arr.join(chunk, "\n"),
            spaceBefore: lead,
            spaceAfter: isLast ? spaceAfter : 0
          })
          y -= lead + chunk.length * lineHeight + padY * 2 + (isLast ? spaceAfter : 0)
          firstChunk = false
          if (!isLast) flushPage()
        }
        break
      }
      case "List": {
        const font: FontKey = "F1"
        const size = 10
        const lineHeight = size * 1.35
        const indent = 16
        const baseStart = block.start ?? 1
        let chunk: Array<string> = []
        let chunkStart = baseStart

        const flushListChunk = () => {
          if (chunk.length === 0) return
          current.push({
            _tag: "List",
            kind: block.kind,
            items: chunk,
            ...(block.kind === "number" ? { start: chunkStart } : {})
          })
          chunk = []
        }

        for (let i = 0; i < block.items.length; i++) {
          const item = block.items[i]!
          const itemLines = wrapText(item, font, size, contentWidth - indent)
          const itemHeight = itemLines.length * lineHeight + 3
          if (y - itemHeight < bottomLimit && (current.length > 0 || chunk.length > 0)) {
            flushListChunk()
            flushPage()
            chunkStart = baseStart + i
          }
          chunk.push(item)
          y -= itemHeight
        }
        flushListChunk()
        y -= 5
        break
      }
      case "Table": {
        const cols = Math.max(1, block.widths?.length ?? 0, ...Arr.map(block.rows, (r) => r.length))
        const widths = Arr.makeBy(cols, (c) => block.widths?.[c] ?? contentWidth / cols)
        const size = 9.2
        const lineHeight = size * 1.3
        const padX = 6
        const padY = 5
        const rowHeight = (row: ReadonlyArray<string>, isHeader: boolean): number => {
          const font: FontKey = isHeader ? "F2" : "F1"
          const wrapped = Arr.map(widths, (w, c) => wrapText(row[c] ?? "", font, size, Math.max(20, w - padX * 2)))
          const maxLines = Math.max(1, ...Arr.map(wrapped, (l) => l.length))
          return maxLines * lineHeight + padY * 2
        }

        const hasHeader = block.header === true && block.rows.length > 0
        const headerRow = hasHeader ? block.rows[0]! : undefined
        const headerH = headerRow === undefined ? 0 : rowHeight(headerRow, true)
        const bodyRows = hasHeader ? Arr.drop(block.rows, 1) : block.rows

        if (bodyRows.length === 0) {
          if (headerRow !== undefined) {
            if (y - headerH < bottomLimit && current.length > 0) flushPage()
            current.push(block)
            y -= headerH + 10
          }
          break
        }

        let chunkRows: Array<ReadonlyArray<string>> = []
        const startChunk = () => {
          chunkRows = headerRow === undefined ? [] : [headerRow]
          if (headerRow !== undefined) y -= headerH
        }
        const flushTableChunk = () => {
          if (chunkRows.length === 0) return
          current.push({ ...block, rows: chunkRows })
          chunkRows = []
        }

        const firstBodyH = rowHeight(bodyRows[0]!, false)
        if (y - headerH - firstBodyH < bottomLimit && current.length > 0) flushPage()
        startChunk()

        for (const row of bodyRows) {
          const h = rowHeight(row, false)
          if (y - h < bottomLimit && chunkRows.length > (headerRow === undefined ? 0 : 1)) {
            flushTableChunk()
            flushPage()
            startChunk()
          }
          chunkRows.push(row)
          y -= h
        }
        flushTableChunk()
        y -= 10
        break
      }
      case "Image": {
        const info = inspectImage(block.bytes)
        const imgW = block.width ?? (block.height === undefined
          ? Math.min(contentWidth, info.width * 0.75)
          : block.height * (info.width / info.height))
        const imgH = block.height ?? imgW * (info.height / info.width)
        const spaceAfter = block.spaceAfter ?? 10
        if (y - imgH < bottomLimit && current.length > 0) flushPage()
        current.push(block)
        y -= imgH + spaceAfter
        break
      }
      case "Rule": {
        const spaceBefore = current.length === 0 ? 0 : (block.spaceBefore ?? 4)
        const spaceAfter = block.spaceAfter ?? 10
        if (y - spaceBefore - 2 < bottomLimit && current.length > 0) flushPage()
        current.push(current.length === 0 ? { ...block, spaceBefore: 0 } : block)
        y -= spaceBefore + spaceAfter
        break
      }
    }
  }

  if (current.length > 0 || pagesOut.length === 0) pagesOut.push(current)

  const total = pagesOut.length
  return Arr.map(pagesOut, (pageBlocks, index): Page => {
    const footer = options?.footer === undefined
      ? undefined
      : typeof options.footer === "function"
      ? options.footer(index + 1, total)
      : options.footer
    return page(pageBlocks, { width, height, margin, ...(footer === undefined ? {} : { footer }) })
  })
}

/**
 * Creates a paragraph block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const paragraph = (text: string, options?: ParagraphOptions): Paragraph => ({
  _tag: "Paragraph",
  text,
  ...options
})

/**
 * Creates a document title block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const title = (text: string): Paragraph =>
  paragraph(text, { bold: true, size: 22, color: "0F172A", spaceAfter: 6 })

/**
 * Creates a heading block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const heading = (level: 1 | 2, text: string): Paragraph =>
  paragraph(text, {
    bold: true,
    size: level === 1 ? 14 : 11.5,
    color: "0F172A",
    spaceBefore: level === 1 ? 14 : 10,
    spaceAfter: 5
  })

/**
 * Creates a bulleted list block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const bullets = (items: ReadonlyArray<string>): List => ({ _tag: "List", kind: "bullet", items })

/**
 * Creates a numbered list block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const numbered = (items: ReadonlyArray<string>): List => ({ _tag: "List", kind: "number", items })

/**
 * Creates a table block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const table = (
  rows: ReadonlyArray<ReadonlyArray<string>>,
  options?: Omit<Table, "_tag" | "rows">
): Table => ({ _tag: "Table", rows, ...options })

/**
 * Creates a PNG or JPEG image block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const image = (
  bytes: Uint8Array,
  options?: Omit<Image, "_tag" | "bytes">
): Image => ({ _tag: "Image", bytes, ...options })

/**
 * Creates a horizontal divider rule.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const rule = (options?: Omit<Rule, "_tag">): Rule => ({ _tag: "Rule", ...options })

/**
 * Lists the pages of a PDF document, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const pages = (self: Document): ReadonlyArray<PageNode> =>
  Arr.map(self.items, (item, index): PageNode => ({
    _tag: "PageNode",
    index,
    width: item.width,
    height: item.height,
    rotation: item._tag === "Existing" ? item.rotation : 0,
    item
  }))

const extractBlockPageText = (pageSpec: Page): string => {
  const lines: Array<string> = []
  for (const block of pageSpec.blocks) {
    switch (block._tag) {
      case "Paragraph":
        if (block.text.length > 0) lines.push(block.text)
        break
      case "List": {
        const start = block.start ?? 1
        for (let i = 0; i < block.items.length; i++) {
          lines.push(block.kind === "bullet" ? `• ${block.items[i]!}` : `${start + i}. ${block.items[i]!}`)
        }
        break
      }
      case "Table":
        for (const row of block.rows) lines.push(Arr.join(row, "\t"))
        break
      case "Image":
      case "Rule":
        break
    }
  }
  if (pageSpec.footer !== undefined && pageSpec.footer.length > 0) lines.push(pageSpec.footer)
  return Arr.join(lines, "\n")
}

/**
 * Extracts plain text from each page of a PDF document, in order.
 *
 * **Details**
 *
 * Supports newly created block pages as well as decoded PDFs with compressed
 * content streams, WinAnsi encoding, `Tj`/`TJ` operators, and font
 * `/ToUnicode` CMaps.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const extractText: (self: Document) => Effect.Effect<ReadonlyArray<string>, OfficeError> = /*#__PURE__*/ Effect
  .fn(
    "Pdf.extractText"
  )(function*(self: Document) {
    const out: Array<string> = []
    for (const item of self.items) {
      if (item._tag === "Page") {
        out.push(extractBlockPageText(item))
      } else {
        const pageText = yield* extractExistingPageText(item.objects, item.pageId)
        out.push(pageText)
      }
    }
    return out
  })

/**
 * Extracts all plain text from a PDF document, joining pages with a blank line.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const text = (self: Document): Effect.Effect<string, OfficeError> =>
  self.pipe(extractText, Effect.map((perPage) => Arr.join(perPage, "\n\n")))

/**
 * Sets document metadata (`/Info` dictionary).
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const setMetadata: {
  (metadata: Metadata): (self: Document) => Document
  (self: Document, metadata: Metadata): Document
} = /*#__PURE__*/ dual(
  2,
  (self: Document, metadata: Metadata): Document => make(self.items, { ...self.metadata, ...metadata }, self.fonts)
)

/**
 * Registers a TrueType (`.ttf`) or OpenType/CFF (`.otf`) font on the document
 * under `name` so paragraphs can reference `font: name` with full Unicode
 * rendering, `/ToUnicode` text extraction, and automatic TrueType subsetting.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const registerFont: {
  (name: string, bytes: Uint8Array): (self: Document) => Document
  (self: Document, name: string, bytes: Uint8Array): Document
} = /*#__PURE__*/ dual(3, (self: Document, name: string, bytes: Uint8Array): Document => {
  const nextFonts = new Map(self.fonts)
  nextFonts.set(name, bytes)
  return make(self.items, self.metadata, nextFonts)
})

/**
 * Appends pages to the end of a PDF document.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (items: ReadonlyArray<Page | PageNode>): (self: Document) => Document
  (self: Document, items: ReadonlyArray<Page | PageNode>): Document
} = /*#__PURE__*/ dual(2, (self: Document, items: ReadonlyArray<Page | PageNode>): Document =>
  make(
    [
      ...self.items,
      ...Arr.map(items, (item) => item._tag === "PageNode" ? item.item : item)
    ],
    self.metadata,
    self.fonts
  ))

/**
 * Flows blocks across pages using the exact glyph metrics of any fonts
 * registered via `registerFont`, then appends those pages to the document.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const appendFlow: {
  (blocks: ReadonlyArray<Block>, options?: FlowOptions): (self: Document) => Effect.Effect<Document, OfficeError>
  (self: Document, blocks: ReadonlyArray<Block>, options?: FlowOptions): Effect.Effect<Document, OfficeError>
} = /*#__PURE__*/ dual(
  (args) => !Arr.isArray(args[0]),
  Effect.fnUntraced(function*(self: Document, blocks: ReadonlyArray<Block>, options?: FlowOptions) {
    const parsedFonts = new Map<string, ParsedFont>()
    for (const [name, fontBytes] of self.fonts) {
      const parsed = yield* parseFont(fontBytes)
      parsedFonts.set(name, parsed)
    }
    return append(self, flowWithFonts(blocks, options, parsedFonts))
  })
)

/**
 * Replaces each page with the pages returned by `f`.
 *
 * **Details**
 *
 * `[page]` keeps a page intact, `[]` removes it, `[page, page]` duplicates it,
 * and `[page, Pdf.page([...])]` inserts a new page after it.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const flatMap: {
  (f: (page: PageNode) => ReadonlyArray<Page | PageNode>): (self: Document) => Document
  (self: Document, f: (page: PageNode) => ReadonlyArray<Page | PageNode>): Document
} = /*#__PURE__*/ dual(2, (self: Document, f: (page: PageNode) => ReadonlyArray<Page | PageNode>): Document =>
  make(
    Arr.flatMap(pages(self), (node) => Arr.map(f(node), (item) => item._tag === "PageNode" ? item.item : item)),
    self.metadata,
    self.fonts
  ))

/**
 * Merges multiple PDF documents into one, keeping every page's objects intact.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const merge = (documents: ReadonlyArray<Document>): Document => {
  const mergedFonts = new Map<string, Uint8Array>()
  for (const doc of documents) {
    for (const [k, v] of doc.fonts) mergedFonts.set(k, v)
  }
  return make(
    Arr.flatMap(documents, (doc) => doc.items),
    documents[0]?.metadata ?? {},
    mergedFonts
  )
}

// -- Decoding existing PDFs -------------------------------------------------

const boxDimensions = (box: PdfValue | undefined): readonly [number, number] | undefined => {
  if (!isArray(box) || box.items.length < 4) return undefined
  const [x0, y0, x1, y1] = box.items
  if (typeof x0 !== "number" || typeof y0 !== "number" || typeof x1 !== "number" || typeof y1 !== "number") {
    return undefined
  }
  return [Math.abs(x1 - x0), Math.abs(y1 - y0)]
}

/**
 * Reads an existing PDF document so its pages can be inspected, reordered,
 * duplicated, removed, or merged.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode: (bytes: Uint8Array) => Effect.Effect<Document, OfficeError> = /*#__PURE__*/ Effect.fn(
  "Pdf.decode"
)(
  function*(bytes: Uint8Array) {
    const parsed = yield* parsePdf(bytes)
    const root = parsed.objects.get(parsed.rootId)
    const pagesRef = isDict(root) ? root.entries.get("Pages") : undefined
    if (!isRef(pagesRef)) {
      return yield* OfficeError.make({ reason: Unsupported.make({ message: "PDF catalog is missing /Pages" }) })
    }

    const collected: Array<ExistingPageData> = []
    const walk = (id: number, inheritedBox: readonly [number, number]): void => {
      const obj = parsed.objects.get(id)
      if (!isDict(obj)) return
      const type = obj.entries.get("Type")
      const box = boxDimensions(obj.entries.get("MediaBox")) ?? inheritedBox
      if (isName(type) && type.value === "Pages") {
        const kids = obj.entries.get("Kids")
        if (isArray(kids)) {
          for (const kid of kids.items) {
            if (isRef(kid)) walk(kid.id, box)
          }
        }
      } else if (isName(type) && type.value === "Page") {
        const rot = obj.entries.get("Rotate")
        collected.push({
          _tag: "Existing",
          objects: parsed.objects,
          pageId: id,
          width: box[0],
          height: box[1],
          rotation: typeof rot === "number" ? rot : 0
        })
      }
    }
    walk(pagesRef.id, [612, 792])

    const info = parsed.infoId === undefined ? undefined : parsed.objects.get(parsed.infoId)
    const readInfo = (key: string): string | undefined => {
      const val = isDict(info) ? info.entries.get(key) : undefined
      return isString(val) ? decodePdfString(val) : undefined
    }
    const metadata: Metadata = {
      ...(readInfo("Title") === undefined ? {} : { title: readInfo("Title") }),
      ...(readInfo("Author") === undefined ? {} : { author: readInfo("Author") }),
      ...(readInfo("Subject") === undefined ? {} : { subject: readInfo("Subject") })
    }
    return make(collected, metadata)
  }
)

// -- Layout & Encoding ------------------------------------------------------

type FontKey = "F1" | "F2" | "F3" | "F4" | "F5" | "F6"

const standardFonts: ReadonlyArray<readonly [FontKey, string]> = [
  ["F1", "Helvetica"],
  ["F2", "Helvetica-Bold"],
  ["F3", "Helvetica-Oblique"],
  ["F4", "Courier"],
  ["F5", "Courier-Bold"],
  ["F6", "Times-Roman"]
]

const pickFont = (options?: ParagraphOptions): FontKey => {
  if (options?.font === "mono") return options.bold === true ? "F5" : "F4"
  if (options?.font === "serif") return "F6"
  if (options?.bold === true) return "F2"
  if (options?.italic === true) return "F3"
  return "F1"
}

// WinAnsi character encoding map for common typography outside ASCII
const winAnsiMap: Readonly<Record<number, number>> = {
  0x2013: 0x96, // en-dash
  0x2014: 0x97, // em-dash
  0x2018: 0x91, // left single quote
  0x2019: 0x92, // right single quote
  0x201c: 0x93, // left double quote
  0x201d: 0x94, // right double quote
  0x2022: 0x95, // bullet
  0x2026: 0x85, // ellipsis
  0x20ac: 0x80 // euro
}

const toWinAnsi = (text: string): string => {
  let out = ""
  for (const ch of text) {
    const code = Option.getOrElse(Str.charCodeAt(0)(ch), () => 0x3f)
    const mapped = winAnsiMap[code] ?? (Num.between(code, { minimum: 32, maximum: 255 }) ? code : 0x3f)
    if (mapped === 0x5c || mapped === 0x28 || mapped === 0x29) {
      out += `\\${String.fromCharCode(mapped)}`
    } else if (mapped > 126) {
      out += `\\${Str.padStart(3, "0")(mapped.toString(8))}`
    } else {
      out += String.fromCharCode(mapped)
    }
  }
  return out
}

const approxCharWidth = (font: FontKey, ch: string): number => {
  if (font === "F4" || font === "F5") return 0.6
  const scale = font === "F2" ? 1.05 : 1.0
  if (ch === " " || ch === "i" || ch === "l" || ch === "I" || ch === "." || ch === "," || ch === ":" || ch === ";") {
    return 0.28 * scale
  }
  if (ch === "t" || ch === "f" || ch === "r" || ch === "j" || ch === "!" || ch === "(" || ch === ")" || ch === "-") {
    return 0.34 * scale
  }
  if (ch === "m" || ch === "w" || ch === "M" || ch === "W" || ch === "—" || ch === "…") {
    return 0.84 * scale
  }
  if (/[A-Z]/.test(ch)) return 0.68 * scale
  return 0.54 * scale
}

const measureText = (text: string, font: FontKey, size: number): number => {
  let units = 0
  for (const ch of text) units += approxCharWidth(font, ch)
  return units * size
}

const wrapText = (text: string, font: FontKey, size: number, maxWidth: number): ReadonlyArray<string> => {
  const out: Array<string> = []
  for (const paragraphLine of Str.split("\n")(text)) {
    if (paragraphLine.length === 0) {
      out.push("")
      continue
    }
    if (font === "F4" || font === "F5") {
      out.push(paragraphLine)
      continue
    }
    const words = Str.split(" ")(paragraphLine)
    let current = ""
    for (const word of words) {
      const candidate = current.length === 0 ? word : `${current} ${word}`
      if (measureText(candidate, font, size) <= maxWidth || current.length === 0) {
        current = candidate
      } else {
        out.push(current)
        current = word
      }
    }
    if (current.length > 0) out.push(current)
  }
  return out
}

const hexToRgb = (hex: string): string => {
  const decoded = Hex.decode(hex)
  if (Result.isFailure(decoded) || decoded.success.length < 3) return "0.000 0.000 0.000"
  const [r, g, b] = decoded.success
  return `${(r! / 255).toFixed(3)} ${(g! / 255).toFixed(3)} ${(b! / 255).toFixed(3)}`
}

const num = (n: number) => Number.isInteger(n) ? String(n) : n.toFixed(2)

interface CustomFontState {
  readonly key: string
  readonly type0Id: number
  readonly parsed: ParsedFont
  readonly usedGlyphs: Map<number, string>
}

interface EncoderState {
  nextId: number
  readonly objects: Map<number, PdfValue>
  readonly fontIds: Map<FontKey, number>
  readonly customFonts: Map<string, CustomFontState>
  readonly imageCache: Array<{ readonly bytes: Uint8Array; readonly id: number }>
}

const alloc = (state: EncoderState, value: PdfValue): number => {
  const id = state.nextId++
  state.objects.set(id, value)
  return id
}

const ensureFont = (state: EncoderState, key: FontKey): number => {
  const existing = state.fontIds.get(key)
  if (existing !== undefined) return existing
  const baseFont = Arr.filter(standardFonts, ([k]) => k === key)[0]![1]
  const id = alloc(
    state,
    pdfDict([
      ["Type", pdfName("Font")],
      ["Subtype", pdfName("Type1")],
      ["BaseFont", pdfName(baseFont)],
      ["Encoding", pdfName("WinAnsiEncoding")]
    ])
  )
  state.fontIds.set(key, id)
  return id
}

const ensureImage = (state: EncoderState, bytes: Uint8Array): Effect.Effect<number, OfficeError> =>
  Effect.gen(function*() {
    const cached = Arr.filter(state.imageCache, (item) => Bytes.Equivalence(item.bytes, bytes))[0]
    if (cached !== undefined) return cached.id
    const info = inspectImage(bytes)
    if (info.extension === "jpeg") {
      const id = alloc(
        state,
        pdfStream(
          [
            ["Type", pdfName("XObject")],
            ["Subtype", pdfName("Image")],
            ["Width", info.width],
            ["Height", info.height],
            ["ColorSpace", pdfName("DeviceRGB")],
            ["BitsPerComponent", 8],
            ["Filter", pdfName("DCTDecode")]
          ],
          bytes
        )
      )
      state.imageCache.push({ bytes, id })
      return id
    }
    const png = yield* decodePngForPdf(bytes)
    const rgbCompressed = yield* deflateZlib(png.rgb)
    const alphaCompressed = png.alpha === undefined ? undefined : yield* deflateZlib(png.alpha)
    const smaskId = alphaCompressed === undefined
      ? undefined
      : alloc(
        state,
        pdfStream(
          [
            ["Type", pdfName("XObject")],
            ["Subtype", pdfName("Image")],
            ["Width", png.width],
            ["Height", png.height],
            ["ColorSpace", pdfName("DeviceGray")],
            ["BitsPerComponent", 8],
            ["Filter", pdfName("FlateDecode")]
          ],
          alphaCompressed
        )
      )
    const entries: Array<readonly [string, PdfValue]> = [
      ["Type", pdfName("XObject")],
      ["Subtype", pdfName("Image")],
      ["Width", png.width],
      ["Height", png.height],
      ["ColorSpace", pdfName("DeviceRGB")],
      ["BitsPerComponent", 8],
      ["Filter", pdfName("FlateDecode")],
      ...(smaskId === undefined ? [] : [["SMask", pdfRef(smaskId)] as const])
    ]
    const id = alloc(state, pdfStream(entries, rgbCompressed))
    state.imageCache.push({ bytes, id })
    return id
  })

const wrapCustomText = (text: string, font: ParsedFont, size: number, maxWidth: number): ReadonlyArray<string> => {
  const out: Array<string> = []
  for (const paragraphLine of Str.split("\n")(text)) {
    if (paragraphLine.length === 0) {
      out.push("")
      continue
    }
    const words = Str.split(" ")(paragraphLine)
    let current = ""
    for (const word of words) {
      const candidate = current.length === 0 ? word : `${current} ${word}`
      if (measureParsedFontText(font, candidate, size) <= maxWidth || current.length === 0) {
        current = candidate
      } else {
        out.push(current)
        current = word
      }
    }
    if (current.length > 0) out.push(current)
  }
  return out
}

const finalizeCustomFont = (
  state: EncoderState,
  custom: CustomFontState
): Effect.Effect<void, OfficeError> =>
  Effect.gen(function*() {
    const parsed = custom.parsed
    const scale = 1000 / parsed.unitsPerEm
    const toPdfUnits = (v: number) => Math.round(v * scale)

    const usedGids = Arr.sort(Arr.fromIterable(custom.usedGlyphs.keys()), Num.Order)
    const widthEntries: Array<PdfValue> = []
    for (const gid of usedGids) {
      const adv = parsed.advanceWidths[gid] ?? parsed.advanceWidths[0] ?? Math.round(parsed.unitsPerEm * 0.5)
      widthEntries.push(gid, pdfArray([toPdfUnits(adv)]))
    }

    let fontFileKey: "FontFile2" | "FontFile3"
    let fontFileId: number
    let cidSubtype: "CIDFontType2" | "CIDFontType0"
    let baseName = parsed.postScriptName

    if (parsed.format === "truetype") {
      const subsetBytes = subsetTrueType(parsed, new Set(usedGids))
      const compressed = yield* deflateZlib(subsetBytes)
      fontFileKey = "FontFile2"
      cidSubtype = "CIDFontType2"
      baseName = `EOFFCE+${parsed.postScriptName}`
      fontFileId = alloc(
        state,
        pdfStream(
          [
            ["Filter", pdfName("FlateDecode")],
            ["Length1", subsetBytes.length]
          ],
          compressed
        )
      )
    } else {
      const cffRec = parsed.tables.get("CFF ")!
      const cffBytes = parsed.bytes.subarray(cffRec.offset, cffRec.offset + cffRec.length)
      const compressed = yield* deflateZlib(cffBytes)
      fontFileKey = "FontFile3"
      cidSubtype = "CIDFontType0"
      fontFileId = alloc(
        state,
        pdfStream(
          [
            ["Subtype", pdfName("CIDFontType0C")],
            ["Filter", pdfName("FlateDecode")]
          ],
          compressed
        )
      )
    }

    const descriptorId = alloc(
      state,
      pdfDict([
        ["Type", pdfName("FontDescriptor")],
        ["FontName", pdfName(baseName)],
        ["Flags", 32],
        ["FontBBox", pdfArray(Arr.map(parsed.bbox, toPdfUnits))],
        ["ItalicAngle", parsed.italicAngle],
        ["Ascent", toPdfUnits(parsed.ascent)],
        ["Descent", toPdfUnits(parsed.descent)],
        ["CapHeight", toPdfUnits(parsed.capHeight)],
        ["StemV", 80],
        [fontFileKey, pdfRef(fontFileId)]
      ])
    )

    const cidFontEntries: Array<readonly [string, PdfValue]> = [
      ["Type", pdfName("Font")],
      ["Subtype", pdfName(cidSubtype)],
      ["BaseFont", pdfName(baseName)],
      [
        "CIDSystemInfo",
        pdfDict([
          ["Registry", pdfString("Adobe")],
          ["Ordering", pdfString("Identity")],
          ["Supplement", 0]
        ])
      ],
      ["FontDescriptor", pdfRef(descriptorId)],
      ["DW", toPdfUnits(parsed.advanceWidths[0] ?? Math.round(parsed.unitsPerEm * 0.5))],
      ["W", pdfArray(widthEntries)]
    ]
    if (cidSubtype === "CIDFontType2") {
      cidFontEntries.push(["CIDToGIDMap", pdfName("Identity")])
    }
    const cidFontId = alloc(state, pdfDict(cidFontEntries))

    const cmapRaw = buildToUnicodeCmap(custom.usedGlyphs)
    const cmapCompressed = yield* deflateZlib(cmapRaw)
    const toUnicodeId = alloc(state, pdfStream([["Filter", pdfName("FlateDecode")]], cmapCompressed))

    state.objects.set(
      custom.type0Id,
      pdfDict([
        ["Type", pdfName("Font")],
        ["Subtype", pdfName("Type0")],
        ["BaseFont", pdfName(baseName)],
        ["Encoding", pdfName("Identity-H")],
        ["DescendantFonts", pdfArray([pdfRef(cidFontId)])],
        ["ToUnicode", pdfRef(toUnicodeId)]
      ])
    )
  })

const renderNewPage = (
  state: EncoderState,
  pageSpec: Page,
  pagesId: number
): Effect.Effect<number, OfficeError> =>
  Effect.gen(function*() {
    const ops: Array<string> = []
    const usedFonts = new Set<FontKey>()
    const usedCustomFonts = new Set<string>()
    const usedImages: Array<readonly [string, number]> = []
    const contentWidth = pageSpec.width - pageSpec.margin * 2
    let y = pageSpec.height - pageSpec.margin

    const drawTextLine = (text: string, x: number, baselineY: number, font: FontKey, size: number, color: string) => {
      usedFonts.add(font)
      ops.push(
        `BT /${font} ${num(size)} Tf ${hexToRgb(color)} rg 1 0 0 1 ${num(x)} ${num(baselineY)} Tm (${
          toWinAnsi(text)
        }) Tj ET`
      )
    }

    const drawCustomTextLine = (
      text: string,
      x: number,
      baselineY: number,
      custom: CustomFontState,
      size: number,
      color: string
    ) => {
      usedCustomFonts.add(custom.key)
      const hex = encodeFontHex(custom.parsed, text, custom.usedGlyphs)
      ops.push(
        `BT /${custom.key} ${num(size)} Tf ${hexToRgb(color)} rg 1 0 0 1 ${num(x)} ${num(baselineY)} Tm <${hex}> Tj ET`
      )
    }

    const drawRect = (x: number, bottomY: number, w: number, h: number, fillHex: string) => {
      ops.push(`q ${hexToRgb(fillHex)} rg ${num(x)} ${num(bottomY)} ${num(w)} ${num(h)} re f Q`)
    }

    const drawLine = (x1: number, y1: number, x2: number, y2: number, colorHex: string, lineWidth = 0.5) => {
      ops.push(`q ${hexToRgb(colorHex)} RG ${num(lineWidth)} w ${num(x1)} ${num(y1)} m ${num(x2)} ${num(y2)} l S Q`)
    }

    for (const block of pageSpec.blocks) {
      switch (block._tag) {
        case "Paragraph": {
          const custom = block.font === undefined ? undefined : state.customFonts.get(block.font)
          const font = pickFont(block)
          const size = block.size ?? 10
          const color = block.color ?? "1E293B"
          const lineHeight = size * (block.lineHeight ?? 1.35)
          const padX = block.fill !== undefined || block.leftBorder !== undefined ? 10 : 0
          const padY = block.fill !== undefined || block.leftBorder !== undefined ? 6 : 0
          y -= block.spaceBefore ?? 0
          const lines = custom !== undefined
            ? wrapCustomText(block.text, custom.parsed, size, contentWidth - padX * 2)
            : wrapText(block.text, font, size, contentWidth - padX * 2)
          const boxHeight = lines.length * lineHeight + padY * 2
          const boxBottom = y - boxHeight
          if (block.fill !== undefined) {
            drawRect(pageSpec.margin, boxBottom, contentWidth, boxHeight, block.fill)
          }
          if (block.leftBorder !== undefined) {
            drawRect(pageSpec.margin, boxBottom, 2.5, boxHeight, block.leftBorder)
          }
          let cursorY = y - padY - size * 0.85
          for (const lineText of lines) {
            const width = custom !== undefined
              ? measureParsedFontText(custom.parsed, lineText, size)
              : measureText(lineText, font, size)
            const x = block.align === "center"
              ? pageSpec.margin + (contentWidth - width) / 2
              : block.align === "right"
              ? pageSpec.margin + contentWidth - padX - width
              : pageSpec.margin + padX
            if (custom !== undefined) {
              drawCustomTextLine(lineText, x, cursorY, custom, size, color)
            } else {
              drawTextLine(lineText, x, cursorY, font, size, color)
            }
            cursorY -= lineHeight
          }
          y = boxBottom - (block.spaceAfter ?? 7)
          break
        }
        case "List": {
          const font: FontKey = "F1"
          const size = 10
          const lineHeight = size * 1.35
          const indent = 16
          const start = block.start ?? 1
          for (const [index, item] of block.items.entries()) {
            const marker = block.kind === "bullet" ? "•" : `${start + index}.`
            const lines = wrapText(item, font, size, contentWidth - indent)
            drawTextLine(marker, pageSpec.margin + 4, y - size * 0.85, font, size, "0F172A")
            let cursorY = y - size * 0.85
            for (const lineText of lines) {
              drawTextLine(lineText, pageSpec.margin + indent, cursorY, font, size, "1E293B")
              cursorY -= lineHeight
            }
            y -= lines.length * lineHeight + 3
          }
          y -= 5
          break
        }
        case "Table": {
          const cols = Math.max(1, block.widths?.length ?? 0, ...Arr.map(block.rows, (r) => r.length))
          const widths = Arr.makeBy(cols, (c) => block.widths?.[c] ?? contentWidth / cols)
          const totalWidth = Num.sumAll(widths)
          const borderColor = block.borderColor ?? "CBD5E1"
          const size = 9.2
          const lineHeight = size * 1.3
          const padX = 6
          const padY = 5
          for (const [rowIndex, row] of block.rows.entries()) {
            const isHeader = block.header === true && rowIndex === 0
            const font: FontKey = isHeader ? "F2" : "F1"
            const textColor = isHeader ? (block.headerColor ?? "FFFFFF") : "1E293B"
            const wrapped = Arr.map(widths, (w, c) => wrapText(row[c] ?? "", font, size, Math.max(20, w - padX * 2)))
            const maxLines = Math.max(1, ...Arr.map(wrapped, (l) => l.length))
            const rowHeight = maxLines * lineHeight + padY * 2
            const rowBottom = y - rowHeight
            const fill = isHeader
              ? block.headerFill ?? "0F172A"
              : block.stripeFill !== undefined && (block.header === true ? rowIndex % 2 === 0 : rowIndex % 2 === 1)
              ? block.stripeFill
              : undefined
            if (fill !== undefined) drawRect(pageSpec.margin, rowBottom, totalWidth, rowHeight, fill)
            let x = pageSpec.margin
            for (let c = 0; c < cols; c++) {
              const colW = widths[c]!
              let lineY = y - padY - size * 0.85
              for (const cellLine of wrapped[c]!) {
                drawTextLine(cellLine, x + padX, lineY, font, size, textColor)
                lineY -= lineHeight
              }
              drawLine(x, y, x, rowBottom, borderColor)
              x += colW
            }
            drawLine(x, y, x, rowBottom, borderColor)
            drawLine(pageSpec.margin, y, pageSpec.margin + totalWidth, y, borderColor)
            drawLine(pageSpec.margin, rowBottom, pageSpec.margin + totalWidth, rowBottom, borderColor)
            y = rowBottom
          }
          y -= 10
          break
        }
        case "Image": {
          const info = inspectImage(block.bytes)
          const width = block.width ?? (block.height === undefined
            ? Math.min(contentWidth, info.width * 0.75)
            : block.height * (info.width / info.height))
          const height = block.height ?? width * (info.height / info.width)
          const imgId = yield* ensureImage(state, block.bytes)
          const imgName = `Im${usedImages.length + 1}`
          usedImages.push([imgName, imgId])
          const x = block.align === "center"
            ? pageSpec.margin + (contentWidth - width) / 2
            : block.align === "right"
            ? pageSpec.margin + contentWidth - width
            : pageSpec.margin
          const bottomY = y - height
          ops.push(`q ${num(width)} 0 0 ${num(height)} ${num(x)} ${num(bottomY)} cm /${imgName} Do Q`)
          y = bottomY - (block.spaceAfter ?? 10)
          break
        }
        case "Rule": {
          y -= block.spaceBefore ?? 4
          drawLine(pageSpec.margin, y, pageSpec.margin + contentWidth, y, block.color ?? "CBD5E1", block.width ?? 0.75)
          y -= block.spaceAfter ?? 10
          break
        }
      }
    }

    if (pageSpec.footer !== undefined && pageSpec.footer.length > 0) {
      const footerSize = 8.5
      const footerWidth = measureText(pageSpec.footer, "F1", footerSize)
      const footerX = pageSpec.margin + (contentWidth - footerWidth) / 2
      const footerY = Math.max(18, pageSpec.margin * 0.45)
      drawTextLine(pageSpec.footer, footerX, footerY, "F1", footerSize, "64748B")
    }

    const contentRaw = utf8Encode(Arr.join(ops, "\n"))
    const contentCompressed = yield* deflateZlib(contentRaw)
    const contentId = alloc(state, pdfStream([["Filter", pdfName("FlateDecode")]], contentCompressed))

    const fontDictEntries: Array<readonly [string, PdfValue]> = Arr.map(
      Arr.fromIterable(usedFonts).sort(),
      (k): readonly [string, PdfValue] => [k, pdfRef(ensureFont(state, k))]
    )
    for (const custom of state.customFonts.values()) {
      if (usedCustomFonts.has(custom.key)) {
        fontDictEntries.push([custom.key, pdfRef(custom.type0Id)])
      }
    }
    const resourceEntries: Array<readonly [string, PdfValue]> = []
    if (fontDictEntries.length > 0) resourceEntries.push(["Font", pdfDict(fontDictEntries)])
    if (usedImages.length > 0) {
      resourceEntries.push(["XObject", pdfDict(Arr.map(usedImages, ([n, id]) => [n, pdfRef(id)] as const))])
    }

    return alloc(
      state,
      pdfDict([
        ["Type", pdfName("Page")],
        ["Parent", pdfRef(pagesId)],
        ["MediaBox", pdfArray([0, 0, pageSpec.width, pageSpec.height])],
        ["Resources", pdfDict(resourceEntries)],
        ["Contents", pdfRef(contentId)]
      ])
    )
  })

const importExistingPage = (state: EncoderState, existing: ExistingPageData, pagesId: number): number => {
  const reachable = collectReachable(existing.objects, [existing.pageId])
  const idMap = new Map<number, number>()
  for (const oldId of Arr.sort(Arr.fromIterable(reachable), Num.Order)) {
    idMap.set(oldId, state.nextId++)
  }
  for (const [oldId, newId] of idMap) {
    const raw = existing.objects.get(oldId)
    if (raw === undefined) continue
    let remapped = remapRefs(raw, idMap)
    if (oldId === existing.pageId && isDict(remapped)) {
      const entries = new Map(remapped.entries)
      entries.set("Parent", pdfRef(pagesId))
      if (!entries.has("MediaBox")) {
        entries.set("MediaBox", pdfArray([0, 0, existing.width, existing.height]))
      }
      remapped = { _tag: "Dict", entries }
    }
    state.objects.set(newId, remapped)
  }
  return idMap.get(existing.pageId)!
}

/**
 * Serializes a PDF document to bytes.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode: (self: Document) => Effect.Effect<Uint8Array, OfficeError> = /*#__PURE__*/ Effect.fn("Pdf.encode")(
  function*(self: Document) {
    const state: EncoderState = {
      nextId: 3, // 1 = Catalog, 2 = Pages
      objects: new Map(),
      fontIds: new Map(),
      customFonts: new Map(),
      imageCache: []
    }
    let customFontIndex = 1
    for (const [name, fontBytes] of self.fonts) {
      const parsed = yield* parseFont(fontBytes)
      const type0Id = state.nextId++
      state.customFonts.set(name, {
        key: `CF${customFontIndex++}`,
        type0Id,
        parsed,
        usedGlyphs: new Map()
      })
    }
    const pagesId = 2
    const pageIds: Array<number> = []
    for (const item of self.items) {
      if (item._tag === "Existing") {
        pageIds.push(importExistingPage(state, item, pagesId))
      } else {
        const renderedId = yield* renderNewPage(state, item, pagesId)
        pageIds.push(renderedId)
      }
    }
    for (const custom of state.customFonts.values()) {
      if (custom.usedGlyphs.size > 0) {
        yield* finalizeCustomFont(state, custom)
      }
    }
    state.objects.set(
      1,
      pdfDict([
        ["Type", pdfName("Catalog")],
        ["Pages", pdfRef(pagesId)]
      ])
    )
    state.objects.set(
      pagesId,
      pdfDict([
        ["Type", pdfName("Pages")],
        ["Kids", pdfArray(Arr.map(pageIds, (id) => pdfRef(id)))],
        ["Count", pageIds.length]
      ])
    )
    const infoEntries: Array<readonly [string, PdfValue]> = [["Producer", pdfString("effect-office")]]
    if (self.metadata.title !== undefined) infoEntries.push(["Title", pdfString(self.metadata.title)])
    if (self.metadata.author !== undefined) infoEntries.push(["Author", pdfString(self.metadata.author)])
    if (self.metadata.subject !== undefined) infoEntries.push(["Subject", pdfString(self.metadata.subject)])
    const infoId = alloc(state, pdfDict(infoEntries))
    return writePdf(state.objects, 1, infoId)
  }
)
