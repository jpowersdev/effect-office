/**
 * Create, merge, reorder, inspect, and edit PDF files.
 *
 * A `Document` is an immutable value. Pages decoded from an existing PDF come
 * back as `PageNode` values whose objects and streams stay intact when kept,
 * duplicated, reordered, rotated, cropped, stamped, or merged via `flatMap`
 * and `merge`. New pages are laid out from blocks and vector drawings using
 * standard PDF fonts or subsetted TTF/OTF fonts.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Hex from "effect/encoding/Hex"
import { dual } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Pipeable from "effect/Pipeable"
import * as Predicate from "effect/Predicate"
import * as Record from "effect/Record"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import * as Str from "effect/String"
import { inspectImage } from "./internal/images.ts"
import { breakLines } from "./internal/lineBreak.ts"
import {
  builtinEncoding,
  type Face,
  glyphsOf,
  measureLine,
  parsedFace,
  showOperand,
  standardFace,
  type StandardFontName
} from "./internal/pdfFonts.ts"
import { pageAnnotations, placeImages, signatureFields } from "./internal/pdfInspect.ts"
import { infoEntries, readMetadata } from "./internal/pdfMetadata.ts"
import {
  collectReachable,
  decodePdfString,
  decodePngForPdf,
  decodeStreamData,
  deflateZlib,
  isArray,
  isDict,
  isName,
  isRef,
  isStream,
  isString,
  parsePdf,
  pdfArray,
  type PdfDict,
  pdfDict,
  pdfName,
  pdfRef,
  pdfStream,
  pdfString,
  pdfTextString,
  type PdfValue,
  remapRefs,
  writePdf
} from "./internal/pdfObjects.ts"
import { extractExistingPageText, extractPageGlyphs, interpretPage } from "./internal/pdfText.ts"
import { positionText, visibleBox } from "./internal/pdfTextLayout.ts"
import { utf8Encode } from "./internal/text.ts"
import { buildToUnicodeCmap, type ParsedFont, parseFont, subsetTrueType } from "./internal/ttf.ts"
import { NotFound, OfficeError, Unsupported } from "./OfficeError.ts"

/**
 * Document metadata: the fields of the PDF `/Info` dictionary.
 *
 * **Details**
 *
 * `decode` reads `/Info`, and takes anything it lacks from the document's XMP metadata
 * (`dc:title`, `dc:creator`, `dc:description`, `pdf:Keywords`, `xmp:CreatorTool`,
 * `pdf:Producer`, `xmp:CreateDate` and `xmp:ModifyDate`). `encode` writes `/Info` only.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Metadata {
  readonly title?: string | undefined
  readonly author?: string | undefined
  readonly subject?: string | undefined
  /** Keywords, as one string. */
  readonly keywords?: string | undefined
  /** The application the document was made in. */
  readonly creator?: string | undefined
  /** The library or application that wrote the PDF. */
  readonly producer?: string | undefined
  /** When the document was created. */
  readonly creationDate?: DateTime.Utc | undefined
  /** When the document was last changed. */
  readonly modificationDate?: DateTime.Utc | undefined
}

/**
 * Formatting options for a PDF paragraph block.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ParagraphOptions {
  /**
   * A standard font family (`"sans"` is Helvetica, `"serif"` Times, `"mono"` Courier,
   * `"symbol"` Symbol and `"dingbats"` ZapfDingbats), or the name of a font added with
   * `registerFont`.
   */
  readonly font?: StandardFamily | (string & {}) | undefined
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
  /** Optional clickable URL (or `"#page:N"` internal 1-based page target). */
  readonly link?: string | undefined
}

/**
 * The standard PDF font families: Helvetica (`"sans"`), Times (`"serif"`), Courier
 * (`"mono"`), each with bold, italic and bold italic faces, and Symbol and ZapfDingbats.
 *
 * **Gotchas**
 *
 * The standard fonts are not embedded and show only the characters of their encoding
 * (WinAnsi for the text families); other characters show as `?`. Register a font with
 * `registerFont` for anything else. Symbol and ZapfDingbats have no bold or italic faces.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type StandardFamily = "sans" | "serif" | "mono" | "symbol" | "dingbats"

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
 * A styled or column-spanning PDF table cell.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface TableCell {
  readonly _tag: "TableCell"
  readonly text: string
  readonly colSpan?: number | undefined
  readonly fill?: string | undefined
  readonly color?: string | undefined
  readonly bold?: boolean | undefined
  readonly align?: "left" | "center" | "right" | undefined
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
  readonly rows: ReadonlyArray<ReadonlyArray<string | TableCell>>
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
 * A single vector drawing primitive inside a `Drawing` block or `Stamp`.
 * Coordinates are local to the drawing box (origin at bottom-left, in points).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type DrawOp =
  | {
    readonly op: "rect"
    readonly x: number
    readonly y: number
    readonly width: number
    readonly height: number
    readonly radius?: number | undefined
    readonly fill?: string | undefined
    readonly stroke?: string | undefined
    readonly lineWidth?: number | undefined
    readonly dash?: ReadonlyArray<number> | undefined
    readonly opacity?: number | undefined
  }
  | {
    readonly op: "circle"
    readonly cx: number
    readonly cy: number
    readonly r: number
    readonly fill?: string | undefined
    readonly stroke?: string | undefined
    readonly lineWidth?: number | undefined
    readonly dash?: ReadonlyArray<number> | undefined
    readonly opacity?: number | undefined
  }
  | {
    readonly op: "line"
    readonly x1: number
    readonly y1: number
    readonly x2: number
    readonly y2: number
    readonly stroke: string
    readonly lineWidth?: number | undefined
    readonly dash?: ReadonlyArray<number> | undefined
    readonly opacity?: number | undefined
  }
  | {
    readonly op: "path"
    readonly segments: ReadonlyArray<
      | { readonly cmd: "M" | "L"; readonly x: number; readonly y: number }
      | {
        readonly cmd: "C"
        readonly x1: number
        readonly y1: number
        readonly x2: number
        readonly y2: number
        readonly x: number
        readonly y: number
      }
      | { readonly cmd: "Z" }
    >
    readonly fill?: string | undefined
    readonly stroke?: string | undefined
    readonly lineWidth?: number | undefined
    readonly dash?: ReadonlyArray<number> | undefined
    readonly opacity?: number | undefined
  }
  | {
    readonly op: "text"
    readonly text: string
    readonly x: number
    readonly y: number
    readonly size?: number | undefined
    readonly font?: StandardFamily | undefined
    readonly bold?: boolean | undefined
    readonly italic?: boolean | undefined
    readonly color?: string | undefined
    readonly rotate?: number | undefined
    readonly opacity?: number | undefined
  }

/**
 * A vector canvas block rendered at the current flow cursor.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Drawing {
  readonly _tag: "Drawing"
  readonly width: number
  readonly height: number
  readonly ops: ReadonlyArray<DrawOp>
  readonly align?: "left" | "center" | "right" | undefined
  readonly spaceAfter?: number | undefined
}

/**
 * A clickable link annotation rectangle on a page (PDF coordinates, origin bottom-left).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface LinkAnnotation {
  readonly rect: readonly [number, number, number, number]
  readonly url: string
}

/**
 * A bookmark entry in the PDF document outline (`/Outlines`).
 * `page` is a 0-based page index.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface OutlineItem {
  readonly title: string
  readonly page: number
  readonly children?: ReadonlyArray<OutlineItem> | undefined
}

/**
 * Overlay stamp/watermark specification for `Pdf.stamp`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface StampOptions {
  readonly text?: string | undefined
  readonly x?: number | undefined
  readonly y?: number | undefined
  readonly size?: number | undefined
  readonly color?: string | undefined
  readonly rotate?: number | undefined
  readonly opacity?: number | undefined
  readonly ops?: ReadonlyArray<DrawOp> | undefined
  /** 0-based page indices to stamp (defaults to all pages). */
  readonly pages?: ReadonlyArray<number> | undefined
}

/**
 * An AcroForm field extracted from a decoded PDF.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface FormField {
  readonly name: string
  readonly type: "text" | "checkbox" | "radio" | "choice" | "button" | "signature"
  /** For a signature field, whether it holds a signature. */
  readonly value: string | boolean | undefined
  readonly options?: ReadonlyArray<string> | undefined
}

/**
 * An embedded image extracted from a decoded PDF page.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface ExtractedImage {
  readonly page: number
  readonly name: string
  readonly width: number
  readonly height: number
  readonly format: "jpeg" | "raw-rgb" | "raw-gray"
  readonly bytes: Uint8Array
}

/**
 * Content block for a generated PDF page.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Block = Paragraph | List | Table | Image | Rule | Drawing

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
  readonly rotation?: number | undefined
  readonly cropBox?: readonly [number, number, number, number] | undefined
  readonly annotations?: ReadonlyArray<LinkAnnotation> | undefined
  readonly stamps?: ReadonlyArray<StampOptions> | undefined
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
  readonly columns?: number | undefined
  readonly columnGap?: number | undefined
  readonly footer?: string | ((page: number, total: number) => string) | undefined
}

interface ExistingPageData {
  readonly _tag: "Existing"
  readonly objects: ReadonlyMap<number, PdfValue>
  readonly pageId: number
  readonly width: number
  readonly height: number
  readonly rotation: number
  readonly cropBox?: readonly [number, number, number, number] | undefined
  readonly inheritedResources?: PdfValue | undefined
  readonly stamps?: ReadonlyArray<StampOptions> | undefined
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

interface SourceCatalog {
  readonly objects: ReadonlyMap<number, PdfValue>
  readonly rootId: number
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
  readonly outlines: ReadonlyArray<OutlineItem>
  readonly sourceObjects?: ReadonlyMap<number, PdfValue> | undefined
  readonly sourceRootId?: number | undefined
  readonly sourceCatalogs?: ReadonlyArray<SourceCatalog> | undefined
}

const make = (
  items: ReadonlyArray<PageItem>,
  metadata: Metadata = {},
  fonts: ReadonlyMap<string, Uint8Array> = new Map(),
  outlines: ReadonlyArray<OutlineItem> = [],
  sourceObjects?: ReadonlyMap<number, PdfValue>,
  sourceRootId?: number,
  sourceCatalogs?: ReadonlyArray<SourceCatalog>
): Document => ({
  _tag: "Document",
  items,
  metadata,
  fonts,
  outlines,
  ...(sourceObjects === undefined ? {} : { sourceObjects }),
  ...(sourceRootId === undefined ? {} : { sourceRootId }),
  ...(sourceCatalogs === undefined ? {} : { sourceCatalogs }),
  pipe() {
    return Pipeable.pipeArguments(this, arguments)
  }
})

const catalogsOf = (self: Document): ReadonlyArray<SourceCatalog> => {
  if (self.sourceCatalogs !== undefined && self.sourceCatalogs.length > 0) return self.sourceCatalogs
  if (self.sourceObjects !== undefined && self.sourceRootId !== undefined) {
    return [{ objects: self.sourceObjects, rootId: self.sourceRootId }]
  }
  return []
}

/**
 * An empty PDF document with no pages.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: Document = make([])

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
    readonly rotation?: number | undefined
    readonly cropBox?: readonly [number, number, number, number] | undefined
    readonly annotations?: ReadonlyArray<LinkAnnotation> | undefined
  }
): Page => ({
  _tag: "Page",
  width: options?.width ?? 612,
  height: options?.height ?? 792,
  margin: options?.margin ?? 54,
  blocks,
  ...(options?.footer === undefined ? {} : { footer: options.footer }),
  ...(options?.rotation === undefined ? {} : { rotation: options.rotation }),
  ...(options?.cropBox === undefined ? {} : { cropBox: options.cropBox }),
  ...(options?.annotations === undefined ? {} : { annotations: options.annotations })
})

/**
 * Creates a styled or spanning table cell (`colSpan`, `fill`, `color`, `bold`, `align`).
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const cell = (
  text: string,
  options?: Omit<TableCell, "_tag" | "text">
): TableCell => ({ _tag: "TableCell", text, ...options })

/**
 * Creates a vector drawing block rendered at the current flow cursor.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const drawing = (
  width: number,
  height: number,
  ops: ReadonlyArray<DrawOp>,
  options?: { readonly align?: "left" | "center" | "right" | undefined; readonly spaceAfter?: number | undefined }
): Drawing => ({
  _tag: "Drawing",
  width,
  height,
  ops,
  ...(options?.align === undefined ? {} : { align: options.align }),
  ...(options?.spaceAfter === undefined ? {} : { spaceAfter: options.spaceAfter })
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

/**
 * A font selection for measuring text: a standard family or a registered font name,
 * the face, and the size in points.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface TextStyle {
  readonly font?: StandardFamily | (string & {}) | undefined
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
  /** The size in points; 10 when left out. */
  readonly size?: number | undefined
}

/**
 * Options for laying text out in lines: the style, the width to wrap to, and the line
 * height as a multiple of the size.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface TextLayoutOptions extends TextStyle {
  /** Wrap to this width in points; without it, only newlines break lines. */
  readonly width?: number | undefined
  /** The line height as a multiple of the size; 1.35 when left out. */
  readonly lineHeight?: number | undefined
}

/**
 * Text broken into lines as a paragraph lays it out, with each line's width, the widest
 * line, and the total height.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface TextLayout {
  readonly lines: ReadonlyArray<{ readonly text: string; readonly width: number }>
  readonly width: number
  readonly height: number
  readonly lineHeight: number
}

/**
 * The vertical metrics of a font at a size, in points: ascent above the baseline, descent
 * below it (negative), the gap the font asks for between lines, and cap and x heights.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface FontMetrics {
  readonly ascent: number
  readonly descent: number
  readonly lineGap: number
  readonly capHeight: number
  readonly xHeight: number
}

/**
 * Measures text exactly as the PDF writer lays it out: glyph widths and kerning from the
 * font, and the line breaking paragraphs use.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface TextMetrics {
  /** Returns the width of one line of text in points, kerned. */
  readonly width: (text: string, style?: TextStyle) => number
  /** Breaks text into lines the way a paragraph does and measures them. */
  readonly layout: (text: string, options?: TextLayoutOptions) => TextLayout
  /** Returns a font's vertical metrics at the style's size. */
  readonly font: (style?: TextStyle) => FontMetrics
}

const makeTextMetrics = (parsedFonts: ReadonlyMap<string, ParsedFont>): TextMetrics => {
  const faceFor = (style: TextStyle | undefined): Face => {
    const custom = style?.font === undefined ? undefined : parsedFonts.get(style.font)
    return custom === undefined ? faceOf(pickFont(style)) : parsedFace(custom)
  }
  const width = (text: string, style?: TextStyle): number => measureLine(faceFor(style), text, style?.size ?? 10)
  return {
    width,
    layout: (text, options) => {
      const size = options?.size ?? 10
      const lineHeight = size * (options?.lineHeight ?? 1.35)
      const face = faceFor(options)
      const measure = (line: string) => measureLine(face, line, size)
      const lines = Arr.map(
        breakLines(text, measure, options?.width ?? Number.POSITIVE_INFINITY),
        (line) => ({ text: line, width: measure(line) })
      )
      return {
        lines,
        width: Arr.reduce(lines, 0, (widest, line) => Math.max(widest, line.width)),
        height: lines.length * lineHeight,
        lineHeight
      }
    },
    font: (style) => {
      const face = faceFor(style)
      const scale = (style?.size ?? 10) / face.unitsPerEm
      return {
        ascent: face.ascent * scale,
        descent: face.descent * scale,
        lineGap: face.lineGap * scale,
        capHeight: face.capHeight * scale,
        xHeight: face.xHeight * scale
      }
    }
  }
}

/**
 * Text metrics for the standard fonts, which need no document.
 *
 * **When to use**
 *
 * Use to size table rows, labels or boxes before drawing them, as pdfkit's
 * `widthOfString` and `heightOfString` do.
 *
 * **Example** (Sizing a wrapped label)
 *
 * ```ts import.meta.vitest
 * import { Pdf } from "@jpowersdev/effect-office"
 *
 * const label = Pdf.standardTextMetrics.layout("Night shift charge nurse", { size: 9, width: 60 })
 * label.lines.map((line) => line.text) // => ["Night shift", "charge nurse"]
 * ```
 *
 * @see textMetrics for fonts added with `registerFont`
 * @stability experimental
 * @category constants
 * @since 0.6.0
 */
export const standardTextMetrics: TextMetrics = makeTextMetrics(new Map())

/**
 * Returns text metrics that know the document's registered fonts as well as the standard
 * ones.
 *
 * **Gotchas**
 *
 * A style naming a font the document has not registered measures as Helvetica, as a
 * paragraph with that font would show.
 *
 * @see standardTextMetrics when only the standard fonts are needed
 * @stability experimental
 * @category accessors
 * @since 0.6.0
 */
export const textMetrics = (self: Document): Effect.Effect<TextMetrics, OfficeError> =>
  Effect.gen(function*() {
    const parsedFonts = new Map<string, ParsedFont>()
    for (const [name, fontBytes] of self.fonts) {
      const parsed = yield* parseFont(fontBytes)
      parsedFonts.set(name, parsed)
    }
    return makeTextMetrics(parsedFonts)
  })

const cellTextOf = (c: string | TableCell | undefined): string =>
  c === undefined ? "" : typeof c === "string" ? c : c.text

const cellColSpan = (c: string | TableCell | undefined): number => {
  if (c === undefined || typeof c === "string" || c.colSpan === undefined) return 1
  if (!Number.isFinite(c.colSpan) || c.colSpan > 1024) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: `Table colSpan must be a finite number <= 1024, got ${c.colSpan}` })
    })
  }
  return Math.max(1, Math.trunc(c.colSpan))
}

const tableColumnCount = (block: Table, paddingBudget?: { remaining: number }): number => {
  let cols = Math.max(1, block.widths?.length ?? 0)
  let authoredSlots = 0
  for (const r of block.rows) {
    let rowCols = 0
    for (const c of r) rowCols += cellColSpan(c)
    authoredSlots += rowCols
    if (rowCols > cols) cols = rowCols
  }
  if (block.rows.length > 0) {
    const limit = paddingBudget === undefined ? 500_000 : paddingBudget.remaining
    if (cols > Math.floor((authoredSlots + limit) / block.rows.length)) {
      throw OfficeError.make({
        reason: Unsupported.make({
          message: `PDF table (${block.rows.length} rows x ${cols} columns) exceeds the maximum implicit padding limit`
        })
      })
    }
    if (paddingBudget !== undefined) {
      const implicitPadding = Math.max(0, block.rows.length * cols - authoredSlots)
      paddingBudget.remaining -= implicitPadding
    }
  }
  return cols
}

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
  const tablePaddingBudget = { remaining: 500_000 }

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
        const cols = tableColumnCount(block, tablePaddingBudget)
        const widths = Arr.makeBy(cols, (c) => block.widths?.[c] ?? contentWidth / cols)
        const size = 9.2
        const lineHeight = size * 1.3
        const padX = 6
        const padY = 5
        const rowHeight = (row: ReadonlyArray<string | TableCell>, isHeader: boolean): number => {
          let col = 0
          let maxLines = 1
          for (const raw of row) {
            if (col >= cols) break
            const span = Num.clamp(cellColSpan(raw), { minimum: 1, maximum: cols - col })
            const w = Num.sumAll(widths.slice(col, col + span))
            const bold = isHeader || (typeof raw !== "string" && raw.bold === true)
            const font: FontKey = bold ? "F2" : "F1"
            const lines = wrapText(cellTextOf(raw), font, size, Math.max(20, w - padX * 2))
            maxLines = Math.max(maxLines, lines.length)
            col += span
          }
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

        let chunkRows: Array<ReadonlyArray<string | TableCell>> = []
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
      case "Drawing": {
        const spaceAfter = block.spaceAfter ?? 10
        if (y - block.height < bottomLimit && current.length > 0) flushPage()
        current.push(block)
        y -= block.height + spaceAfter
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
  rows: ReadonlyArray<ReadonlyArray<string | TableCell>>,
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
        for (const row of block.rows) lines.push(Arr.join(Arr.map(row, cellTextOf), "\t"))
        break
      case "Drawing":
        for (const op of block.ops) {
          if (op.op === "text" && op.text.length > 0) lines.push(op.text)
        }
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
export const extractText: (self: Document) => Effect.Effect<ReadonlyArray<string>, OfficeError> = Effect
  .fn(
    "Pdf.extractText"
  )(function*(self: Document) {
    const out: Array<string> = []
    for (const item of self.items) {
      if (item._tag === "Page") {
        out.push(extractBlockPageText(item))
      } else {
        const pageText = yield* extractExistingPageText(item.objects, item.pageId, item.inheritedResources)
        out.push(pageText)
      }
    }
    return out
  })

/**
 * The pages a reader asked for, as decoded pages. Pages built in the document have no
 * positions until they are laid out, so a document with any is encoded and decoded first.
 */
const laidOutPages = Effect.fnUntraced(function*(self: Document, pages: ReadonlyArray<number> | undefined) {
  const numbers = pages ?? Arr.makeBy(self.items.length, Num.increment)
  const missing = Arr.filter(numbers, (n) => !Number.isInteger(n) || n < 1 || n > self.items.length)
  if (missing.length > 0) {
    return yield* OfficeError.make({
      reason: NotFound.make({
        message: `The document has ${self.items.length} pages; there is no page ${
          Arr.join(Arr.map(missing, String), ", ")
        }`
      })
    })
  }
  const laidOut = Arr.some(numbers, (n) => self.items[n - 1]!._tag === "Page")
    ? yield* encode(self).pipe(Effect.flatMap(decode))
    : self
  const pageNumbers = pageNumbersOf(laidOut)
  const rootIds = new Map(
    laidOut.pipe(catalogsOf, Arr.map((catalog) => [catalog.objects, catalog.rootId] as const))
  )
  return Arr.flatMap(numbers, (number) => {
    const item = laidOut.items[number - 1]
    return item === undefined || item._tag !== "Existing" ? [] : [{
      item,
      number,
      rootId: rootIds.get(item.objects),
      pageNumber: (pageId: number) => pageNumbers.get(item.objects)?.get(pageId)
    }]
  })
})

/** Each source file's page objects and the page numbers they have in the document. */
const pageNumbersOf = (self: Document): ReadonlyMap<ReadonlyMap<number, PdfValue>, ReadonlyMap<number, number>> => {
  const pageNumbers = new Map<ReadonlyMap<number, PdfValue>, Map<number, number>>()
  Arr.forEach(self.items, (item, i) => {
    if (item._tag !== "Existing") return
    const forObjects = pageNumbers.get(item.objects) ?? new Map<number, number>()
    if (!forObjects.has(item.pageId)) forObjects.set(item.pageId, i + 1)
    pageNumbers.set(item.objects, forObjects)
  })
  return pageNumbers
}

/**
 * One drawn character on a page and the box it fills, in points, in the page as a viewer
 * shows it (origin at the top left).
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface TextGlyph {
  readonly text: string
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}

/**
 * A run of text drawn in one font and size along one baseline, without a gap wide enough
 * to separate columns or table cells.
 *
 * **Details**
 *
 * Coordinates are in points in the page as a viewer shows it: the crop box with the page's
 * rotation applied, origin at the top left and y growing down. `x`, `y`, `width` and
 * `height` bound the run from the font's descent to its ascent. `baseline` is where the
 * first glyph sits. `angle` is the baseline's direction in degrees, counterclockwise, so
 * ordinary text has angle 0. Gaps between words become single spaces in `text`, and
 * `glyphs` lists the characters actually drawn.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface TextRun {
  readonly text: string
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly baseline: readonly [x: number, y: number]
  /** The font size in points, after any scaling the page applies. */
  readonly size: number
  /** The font's PostScript name, without a subset prefix, or "" when the file names none. */
  readonly font: string
  readonly angle: number
  readonly glyphs: ReadonlyArray<TextGlyph>
}

/**
 * The runs that share a baseline, read along it, with the box around them. `text` joins
 * the runs with a space.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface TextLine {
  readonly text: string
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly angle: number
  readonly runs: ReadonlyArray<TextRun>
}

/**
 * The positioned text of one page: its runs in the order the page draws them, and the
 * same runs grouped into lines from top to bottom.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface PageText {
  /** The page number, from 1. */
  readonly page: number
  /** The page's size in points as a viewer shows it, after rotation. */
  readonly width: number
  readonly height: number
  readonly runs: ReadonlyArray<TextRun>
  readonly lines: ReadonlyArray<TextLine>
}

/**
 * Reads where each piece of text sits on the page, for pulling tables, form values or
 * labelled fields out of a PDF by position.
 *
 * **When to use**
 *
 * Use when the layout carries meaning, as in reports and tables, where plain `text` loses
 * which value sits in which column. Use `text` when reading order is enough.
 *
 * **Details**
 *
 * Pages built in this document and not yet encoded are laid out first, so their positions
 * are the ones `encode` writes. Text in form XObjects is included; text in annotations is
 * not.
 *
 * **Gotchas**
 *
 * A run ends at a gap wider than 0.6 of the font size, so a table's cells come out as
 * separate runs while words in a sentence stay together. Justified text with very wide
 * spaces can split into several runs on one line; `lines` joins them again.
 *
 * **Example** (Reading a page's lines)
 *
 * ```ts import.meta.vitest
 * import { Effect } from "effect"
 * import { Pdf } from "@jpowersdev/effect-office"
 *
 * const doc = Pdf.empty.pipe(Pdf.append([Pdf.page([Pdf.paragraph("Unit 4 West")])]))
 * const [page] = Effect.runSync(Pdf.textContent(doc))
 * page?.lines.map((line) => line.text) // => ["Unit 4 West"]
 * ```
 *
 * @see text for plain text in reading order
 * @stability experimental
 * @category accessors
 * @since 0.6.0
 */
export const textContent: {
  (options?: { readonly pages?: ReadonlyArray<number> | undefined }): (
    self: Document
  ) => Effect.Effect<ReadonlyArray<PageText>, OfficeError>
  (
    self: Document,
    options?: { readonly pages?: ReadonlyArray<number> | undefined }
  ): Effect.Effect<ReadonlyArray<PageText>, OfficeError>
} = dual(
  (args) => Predicate.isTagged(args[0], "Document"),
  Effect.fnUntraced(function*(
    self: Document,
    options?: { readonly pages?: ReadonlyArray<number> | undefined }
  ) {
    const pages = yield* laidOutPages(self, options?.pages)
    const out: Array<PageText> = []
    for (const { item, number } of pages) {
      const glyphs = yield* extractPageGlyphs(item.objects, item.pageId, item.inheritedResources)
      const box = visibleBox(item.objects, item.pageId, item.cropBox)
      out.push({ page: number, ...positionText(glyphs, box, item.rotation) })
    }
    return out
  })
)

/**
 * An image a page paints, where it sits, and how the file stores it.
 *
 * **Details**
 *
 * `x`, `y`, `width` and `height` bound the image in points in the page as a viewer shows
 * it, as `textContent` measures text. `pixelWidth` and `pixelHeight` are its size in
 * pixels. `data` holds the bytes as the file stores them, still encoded with `filters`: for
 * a `"jpeg"` image, that is a JPEG file. `mask` marks a stencil mask, which paints the
 * current colour through its pixels and has no colour space. An image painted twice is
 * listed twice.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface PageImage {
  /** The page number, from 1. */
  readonly page: number
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  /** The image's name in the page's resources; inline images have none. */
  readonly name: string | undefined
  /** Whether the image is written inline in the content stream (`BI` … `EI`). */
  readonly inline: boolean
  readonly pixelWidth: number
  readonly pixelHeight: number
  readonly bitsPerComponent: number | undefined
  /** The colour space family, such as `"DeviceRGB"`, `"ICCBased"` or `"Indexed"`. */
  readonly colorSpace: string | undefined
  readonly mask: boolean
  readonly format: "jpeg" | "jpeg2000" | "jbig2" | "ccitt" | "raw"
  readonly filters: ReadonlyArray<string>
  readonly data: Uint8Array
}

/**
 * Lists the images each page paints, with their position and storage, without decoding
 * them.
 *
 * **When to use**
 *
 * Use to tell a scanned page from a born-digital one (a page-sized image and little or no
 * text), to pull out photos or logos, or to check what a document embeds.
 *
 * **Details**
 *
 * Images inside form XObjects and inline images are included; images in annotations are
 * not. Pages built in this document and not yet encoded are laid out first.
 *
 * @see textContent to find how much text a page has
 * @stability experimental
 * @category accessors
 * @since 0.6.0
 */
export const images: {
  (options?: { readonly pages?: ReadonlyArray<number> | undefined }): (
    self: Document
  ) => Effect.Effect<ReadonlyArray<PageImage>, OfficeError>
  (
    self: Document,
    options?: { readonly pages?: ReadonlyArray<number> | undefined }
  ): Effect.Effect<ReadonlyArray<PageImage>, OfficeError>
} = dual(
  (args) => Predicate.isTagged(args[0], "Document"),
  Effect.fnUntraced(function*(self: Document, options?: { readonly pages?: ReadonlyArray<number> | undefined }) {
    const pages = yield* laidOutPages(self, options?.pages)
    const out: Array<PageImage> = []
    for (const { item, number } of pages) {
      const painted = yield* interpretPage(item.objects, item.pageId, item.inheritedResources)
      const box = visibleBox(item.objects, item.pageId, item.cropBox)
      for (const image of placeImages(painted.images, box, item.rotation)) out.push({ page: number, ...image })
    }
    return out
  })
)

/**
 * An annotation on a page: a link, a form field's widget, a comment, a highlight and so on.
 *
 * **Details**
 *
 * `type` is the annotation's subtype as the file names it (`"Link"`, `"Widget"`, `"Text"`,
 * `"Highlight"`, `"FreeText"`, `"Stamp"` and others). The box is in points in the page as a
 * viewer shows it. A link has `uri` when it opens a web address and `destination` when it
 * goes to a page of this document. A widget has `field`, the full name of the form field
 * it shows. `author` and `modified` are the comment author and date viewers show.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Annotation {
  /** The page number, from 1. */
  readonly page: number
  readonly type: string
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly contents?: string | undefined
  readonly author?: string | undefined
  readonly modified?: DateTime.Utc | undefined
  readonly uri?: string | undefined
  /** The page number a link goes to, when it is a page of this document. */
  readonly destination?: number | undefined
  readonly field?: string | undefined
  /** Whether the file marks the annotation hidden. */
  readonly hidden: boolean
}

/**
 * Lists the annotations on each page.
 *
 * **Details**
 *
 * Pages built in this document and not yet encoded are laid out first, so their links
 * appear as `encode` writes them.
 *
 * @see formFields for form field values
 * @stability experimental
 * @category accessors
 * @since 0.6.0
 */
export const annotations: {
  (options?: { readonly pages?: ReadonlyArray<number> | undefined }): (
    self: Document
  ) => Effect.Effect<ReadonlyArray<Annotation>, OfficeError>
  (
    self: Document,
    options?: { readonly pages?: ReadonlyArray<number> | undefined }
  ): Effect.Effect<ReadonlyArray<Annotation>, OfficeError>
} = dual(
  (args) => Predicate.isTagged(args[0], "Document"),
  Effect.fnUntraced(function*(self: Document, options?: { readonly pages?: ReadonlyArray<number> | undefined }) {
    const pages = yield* laidOutPages(self, options?.pages)
    return Arr.flatMap(pages, ({ item, number, pageNumber, rootId }) => {
      const box = visibleBox(item.objects, item.pageId, item.cropBox)
      return Arr.map(
        pageAnnotations(item.objects, item.pageId, rootId, box, item.rotation, pageNumber),
        (annotation): Annotation => ({ page: number, ...annotation })
      )
    })
  })
)

/**
 * A signature field and, when it is signed, what the signature says about itself.
 *
 * **Details**
 *
 * `signer`, `date`, `reason`, `location` and `contactInfo` are what the signing
 * application wrote into the signature. They are not verified: the signature's
 * cryptography and certificates are not checked. `subFilter` names the signature format,
 * such as `"adbe.pkcs7.detached"` or `"ETSI.CAdES.detached"`.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Signature {
  readonly field: string
  readonly signed: boolean
  readonly signer?: string | undefined
  readonly date?: DateTime.Utc | undefined
  readonly reason?: string | undefined
  readonly location?: string | undefined
  readonly contactInfo?: string | undefined
  readonly subFilter?: string | undefined
  /** The page number the field's widget is on, when it is a page of this document. */
  readonly page?: number | undefined
}

/**
 * Lists the document's signature fields, signed or not.
 *
 * **Gotchas**
 *
 * Signatures are not verified. A signature that is listed as signed may not be valid, and
 * any change `encode` writes invalidates the signatures of a decoded document.
 *
 * @see formFields for every form field
 * @stability experimental
 * @category accessors
 * @since 0.6.0
 */
export const signatures = (self: Document): ReadonlyArray<Signature> => {
  const pageNumbers = pageNumbersOf(self)
  // Each widget annotation's page, for fields whose widgets don't say
  const widgetPages = new Map<ReadonlyMap<number, PdfValue>, Map<number, number>>()
  Arr.forEach(self.items, (item, i) => {
    if (item._tag !== "Existing") return
    const widgets = widgetPages.get(item.objects) ?? new Map<number, number>()
    const page = item.objects.get(item.pageId)
    const annots = isDict(page) ? resolveObj(item.objects, page.entries.get("Annots")) : undefined
    if (isArray(annots)) {
      for (const annot of annots.items) if (isRef(annot) && !widgets.has(annot.id)) widgets.set(annot.id, i + 1)
    }
    widgetPages.set(item.objects, widgets)
  })
  return Arr.flatMap(
    catalogsOf(self),
    ({ objects, rootId }) =>
      Arr.map(signatureFields(objects, rootId), ({ pageId, widgetIds, ...signature }): Signature => {
        const widgets = widgetPages.get(objects)
        const byPage = pageId === undefined ? undefined : pageNumbers.get(objects)?.get(pageId)
        const byWidget = Arr.findFirst(widgetIds, (id) => widgets?.has(id) === true).pipe(
          Option.flatMapNullishOr((id) => widgets?.get(id)),
          Option.getOrUndefined
        )
        return { ...signature, page: byPage ?? byWidget }
      })
  )
}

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
 * Reads the document's metadata (`/Info` dictionary).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const metadata = (self: Document): Metadata => self.metadata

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
} = dual(
  2,
  (self: Document, metadata: Metadata): Document =>
    make(
      self.items,
      { ...self.metadata, ...metadata },
      self.fonts,
      self.outlines,
      self.sourceObjects,
      self.sourceRootId,
      self.sourceCatalogs
    )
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
} = dual(3, (self: Document, name: string, bytes: Uint8Array): Document => {
  const nextFonts = new Map(self.fonts)
  nextFonts.set(name, bytes)
  return make(
    self.items,
    self.metadata,
    nextFonts,
    self.outlines,
    self.sourceObjects,
    self.sourceRootId,
    self.sourceCatalogs
  )
})

/**
 * Returns the document's outline bookmarks (`/Outlines`).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const outline = (self: Document): ReadonlyArray<OutlineItem> => self.outlines

/**
 * Sets the document outline bookmarks (`/Outlines`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setOutline: {
  (items: ReadonlyArray<OutlineItem>): (self: Document) => Document
  (self: Document, items: ReadonlyArray<OutlineItem>): Document
} = dual(
  2,
  (self: Document, items: ReadonlyArray<OutlineItem>): Document =>
    make(
      self.items,
      self.metadata,
      self.fonts,
      items,
      self.sourceObjects,
      self.sourceRootId,
      self.sourceCatalogs
    )
)

/**
 * Returns a copy of a `PageNode` rotated to `degrees` (`0`, `90`, `180`, or `270`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const rotate: {
  (degrees: 0 | 90 | 180 | 270): (node: PageNode) => PageNode
  (node: PageNode, degrees: 0 | 90 | 180 | 270): PageNode
} = dual(2, (node: PageNode, degrees: 0 | 90 | 180 | 270): PageNode => ({
  ...node,
  rotation: degrees,
  item: { ...node.item, rotation: degrees }
}))

/**
 * Sets the `/CropBox` (`[x, y, width, height]` in points) on a `PageNode`.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setCropBox: {
  (box: readonly [number, number, number, number]): (node: PageNode) => PageNode
  (node: PageNode, box: readonly [number, number, number, number]): PageNode
} = dual(2, (node: PageNode, box: readonly [number, number, number, number]): PageNode => ({
  ...node,
  item: { ...node.item, cropBox: box }
}))

/**
 * Stamps text watermarks or vector drawings onto existing or newly generated pages
 * without rewriting their original content streams.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const stamp: {
  (options: StampOptions): (self: Document) => Document
  (self: Document, options: StampOptions): Document
} = dual(2, (self: Document, options: StampOptions): Document => {
  const targetPages = options.pages === undefined ? undefined : new Set(options.pages)
  const items = Arr.map(self.items, (item, index): PageItem => {
    if (targetPages !== undefined && !targetPages.has(index)) return item
    const nextStamps = [...(item.stamps ?? []), options]
    return { ...item, stamps: nextStamps }
  })
  return make(
    items,
    self.metadata,
    self.fonts,
    self.outlines,
    self.sourceObjects,
    self.sourceRootId,
    self.sourceCatalogs
  )
})

const resolveObj = (objects: ReadonlyMap<number, PdfValue>, val: PdfValue | undefined): PdfValue | undefined =>
  isRef(val) ? objects.get(val.id) : val

/**
 * Lists AcroForm fields (`/AcroForm /Fields`) from a decoded PDF.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const formFields = (self: Document): ReadonlyArray<FormField> => {
  const catalogs = catalogsOf(self)
  if (catalogs.length === 0) return []
  const out: Array<FormField> = []
  for (const { objects, rootId } of catalogs) {
    const catalog = objects.get(rootId)
    const acroForm = isDict(catalog) ? resolveObj(objects, catalog.entries.get("AcroForm")) : undefined
    const fieldsVal = isDict(acroForm) ? resolveObj(objects, acroForm.entries.get("Fields")) : undefined
    if (!isArray(fieldsVal)) continue

    const visited = new Set<number>()
    const walk = (
      fieldRef: PdfValue,
      prefix: string,
      inheritedFt: string | undefined,
      inheritedFf: number,
      depth = 0
    ) => {
      if (depth > 64) return
      if (isRef(fieldRef)) {
        if (visited.has(fieldRef.id)) return
        visited.add(fieldRef.id)
      }
      const dict = resolveObj(objects, fieldRef)
      if (!isDict(dict)) return
      const tVal = dict.entries.get("T")
      const localName = isString(tVal) ? decodePdfString(tVal) : ""
      const fullName = prefix.length === 0 ? localName : localName.length === 0 ? prefix : `${prefix}.${localName}`
      const ftVal = dict.entries.get("FT")
      const ft = isName(ftVal) ? ftVal.value : inheritedFt
      const ffVal = dict.entries.get("Ff")
      const ff = typeof ffVal === "number" ? ffVal : inheritedFf
      const kidsVal = resolveObj(objects, dict.entries.get("Kids"))
      if (isArray(kidsVal) && kidsVal.items.length > 0) {
        const hasChildField = Arr.some(kidsVal.items, (k) => {
          const kd = resolveObj(objects, k)
          return isDict(kd) && kd.entries.has("T")
        })
        if (hasChildField) {
          for (const kid of kidsVal.items) walk(kid, fullName, ft, ff, depth + 1)
          return
        }
      }
      if (fullName.length === 0) return
      const vVal = resolveObj(objects, dict.entries.get("V"))
      const type: FormField["type"] = ft === "Tx"
        ? "text"
        : ft === "Ch"
        ? "choice"
        : ft === "Sig"
        ? "signature"
        : ft === "Btn"
        ? (ff & 0x10000) !== 0
          ? "button"
          : (ff & 0x8000) !== 0
          ? "radio"
          : "checkbox"
        : "button"
      let value: string | boolean | undefined
      if (type === "signature") {
        value = isDict(vVal)
      } else if (type === "checkbox") {
        if (isName(vVal)) value = vVal.value !== "Off"
        else value = false
      } else if (isString(vVal)) {
        value = decodePdfString(vVal)
      } else if (isName(vVal)) {
        value = vVal.value
      } else if (isArray(vVal)) {
        const items = Arr.flatMap(vVal.items, (item) => {
          const resolved = resolveObj(objects, item)
          if (isString(resolved)) return [decodePdfString(resolved)]
          if (isName(resolved)) return [resolved.value]
          return []
        })
        if (items.length > 0) value = Arr.join(items, ", ")
      }
      const optVal = resolveObj(objects, dict.entries.get("Opt"))
      const options = isArray(optVal)
        ? Arr.flatMap(optVal.items, (o) => {
          if (isString(o)) return [decodePdfString(o)]
          if (isArray(o) && isString(o.items[0])) return [decodePdfString(o.items[0])]
          return []
        })
        : undefined
      out.push({ name: fullName, type, value, ...(options === undefined ? {} : { options }) })
    }
    for (const fieldRef of fieldsVal.items) walk(fieldRef, "", undefined, 0)
  }
  return out
}

/**
 * Fills AcroForm text, choice, checkbox, and radio fields on a decoded PDF,
 * updating `/V` (and `/AS` on button widgets). Non-flattened output sets
 * `/NeedAppearances` so viewers regenerate appearances; pass `{ flatten: true }`
 * to draw filled values (Helvetica text / `"X"` for checked boxes) directly onto
 * page streams and remove interactive widget annotations. Signature fields are
 * left as they are.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const fillForm: {
  (
    values: { readonly [field: string]: string | boolean },
    options?: { readonly flatten?: boolean | undefined }
  ): (self: Document) => Document
  (
    self: Document,
    values: { readonly [field: string]: string | boolean },
    options?: { readonly flatten?: boolean | undefined }
  ): Document
} = dual(
  (args) => Predicate.isTagged(args[0], "Document") && "items" in args[0] && Arr.isArray(args[0].items),
  (
    self: Document,
    values: { readonly [field: string]: string | boolean },
    options?: { readonly flatten?: boolean | undefined }
  ): Document => {
    const catalogs = catalogsOf(self)
    if (catalogs.length === 0) return self
    const flatten = options?.flatten === true
    let curItems: ReadonlyArray<PageItem> = self.items
    const nextCatalogs: Array<{ readonly objects: ReadonlyMap<number, PdfValue>; readonly rootId: number }> = []
    for (const { objects: srcObjects, rootId: srcRootId } of catalogs) {
      const objects = new Map(srcObjects)
      const catalog = objects.get(srcRootId)
      const acroRef = isDict(catalog) ? catalog.entries.get("AcroForm") : undefined
      const acroForm = resolveObj(objects, acroRef)
      const fieldsVal = isDict(acroForm) ? resolveObj(objects, acroForm.entries.get("Fields")) : undefined
      if (!isArray(fieldsVal)) {
        nextCatalogs.push({ objects: srcObjects, rootId: srcRootId })
        continue
      }

      const flattenedWidgets = new Set<number>()
      const flattenStampsByPage = new Map<number, Array<DrawOp>>()

      const pageIdToIndices = new Map<number, Array<number>>()
      Arr.forEach(curItems, (item, idx) => {
        if (item._tag === "Existing" && item.objects === srcObjects) {
          const list = pageIdToIndices.get(item.pageId)
          if (list === undefined) pageIdToIndices.set(item.pageId, [idx])
          else list.push(idx)
        }
      })

      const detectOnState = (widgetDict: PdfDict): string => {
        const ap = resolveObj(objects, widgetDict.entries.get("AP"))
        const normal = isDict(ap) ? resolveObj(objects, ap.entries.get("N")) : undefined
        if (isDict(normal)) {
          for (const k of normal.entries.keys()) {
            if (k !== "Off") return k
          }
        }
        return "Yes"
      }

      const findWidgetPages = (widgetDict: PdfDict, widgetId: number | undefined): ReadonlyArray<number> => {
        const pRef = widgetDict.entries.get("P")
        if (isRef(pRef)) {
          const idxs = pageIdToIndices.get(pRef.id)
          if (idxs !== undefined && idxs.length > 0) return idxs
        }
        if (widgetId !== undefined) {
          for (const [pid, idxs] of pageIdToIndices) {
            const pObj = objects.get(pid)
            const annots = isDict(pObj) ? resolveObj(objects, pObj.entries.get("Annots")) : undefined
            if (isArray(annots) && Arr.some(annots.items, (a) => isRef(a) && a.id === widgetId)) {
              return idxs
            }
          }
        }
        return []
      }

      const stampWidget = (
        widgetDict: PdfDict,
        widgetId: number | undefined,
        display: string
      ): boolean => {
        const pageIndices = findWidgetPages(widgetDict, widgetId)
        const rect = resolveObj(objects, widgetDict.entries.get("Rect"))
        if (pageIndices.length === 0 || !isArray(rect) || rect.items.length < 4) return false
        const [x0, y0, , y1] = rect.items
        if (typeof x0 !== "number" || typeof y0 !== "number" || typeof y1 !== "number") return false
        if (widgetId !== undefined) flattenedWidgets.add(widgetId)
        if (display.length > 0) {
          const fontSize = Num.clamp((y1 - y0) * 0.65, { minimum: 8, maximum: 14 })
          const drawOp: DrawOp = {
            op: "text",
            text: display,
            x: x0 + 2,
            y: y0 + (y1 - y0 - fontSize) / 2 + 2,
            size: fontSize,
            color: "0F172A"
          }
          for (const pageIdx of pageIndices) {
            const ops = flattenStampsByPage.get(pageIdx) ?? []
            ops.push(drawOp)
            flattenStampsByPage.set(pageIdx, ops)
          }
        }
        return true
      }

      const visitedFields = new Set<number>()
      const updateField = (
        refVal: PdfValue,
        prefix: string,
        inheritedFt: string | undefined,
        inheritedFf: number,
        depth = 0
      ): { readonly updatedRef: PdfValue; readonly flattened: boolean } => {
        if (depth > 64) return { updatedRef: refVal, flattened: false }
        const objId = isRef(refVal) ? refVal.id : undefined
        if (objId !== undefined) {
          if (visitedFields.has(objId)) return { updatedRef: refVal, flattened: false }
          visitedFields.add(objId)
        }
        const dict = resolveObj(objects, refVal)
        if (!isDict(dict)) return { updatedRef: refVal, flattened: false }
        const tVal = dict.entries.get("T")
        const localName = isString(tVal) ? decodePdfString(tVal) : ""
        const fullName = prefix.length === 0 ? localName : localName.length === 0 ? prefix : `${prefix}.${localName}`
        const ftVal = dict.entries.get("FT")
        const ft = isName(ftVal) ? ftVal.value : inheritedFt
        const ffVal = dict.entries.get("Ff")
        const ff = typeof ffVal === "number" ? ffVal : inheritedFf
        const kidsVal = resolveObj(objects, dict.entries.get("Kids"))
        const hasChildField = isArray(kidsVal) && kidsVal.items.length > 0 && Arr.some(kidsVal.items, (k) => {
          const kd = resolveObj(objects, k)
          return isDict(kd) && kd.entries.has("T")
        })
        if (hasChildField && isArray(kidsVal)) {
          const nextKids: Array<PdfValue> = []
          let allFlattened = true
          for (const kid of kidsVal.items) {
            const res = updateField(kid, fullName, ft, ff, depth + 1)
            if (!res.flattened) {
              nextKids.push(res.updatedRef)
              allFlattened = false
            }
          }
          if (allFlattened && flatten) return { updatedRef: refVal, flattened: true }
          const entries = new Map(dict.entries)
          entries.set("Kids", pdfArray(nextKids))
          const updatedDict: PdfDict = { _tag: "Dict", entries }
          if (objId !== undefined) {
            objects.set(objId, updatedDict)
            return { updatedRef: refVal, flattened: false }
          }
          return { updatedRef: updatedDict, flattened: false }
        }

        const separateWidgets: ReadonlyArray<{ readonly id: number | undefined; readonly dict: PdfDict }> =
          isArray(kidsVal) && kidsVal.items.length > 0
            ? Arr.flatMap(kidsVal.items, (k) => {
              const kd = resolveObj(objects, k)
              return isDict(kd) ? [{ id: isRef(k) ? k.id : undefined, dict: kd }] : []
            })
            : []
        const widgets = separateWidgets.length > 0 ? separateWidgets : [{ id: objId, dict }]

        // A value is never written into a signature field
        const hasNewVal = ft !== "Sig" && Record.has(values, fullName) && values[fullName] !== undefined
        if (!hasNewVal && !flatten) return { updatedRef: refVal, flattened: false }

        const isRadio = ft === "Btn" && (ff & 0x8000) !== 0
        const isPushButton = ft === "Btn" && (ff & 0x10000) !== 0
        const isCheckbox = (ft === "Btn" && !isRadio && !isPushButton) ||
          (!isRadio && typeof values[fullName] === "boolean")
        const radiosInUnison = (ff & 0x2000000) !== 0
        let resolvedVal: string | boolean | undefined = hasNewVal ? values[fullName] : undefined
        let updatedFieldDict: PdfDict = dict
        const apStateNames = (wDict: PdfDict): ReadonlySet<string> => {
          const ap = resolveObj(objects, wDict.entries.get("AP"))
          const n = isDict(ap) ? resolveObj(objects, ap.entries.get("N")) : undefined
          return isDict(n) ? new Set(n.entries.keys()) : new Set()
        }
        const resolveButtonStates = (
          val: string | boolean | undefined,
          respectExistingAs: boolean
        ): { readonly fieldState: string; readonly widgetStates: ReadonlyArray<string> } => {
          if (isRadio) {
            const targetName = typeof val === "string" && val.length > 0
              ? val
              : val === true && widgets.length > 0
              ? detectOnState(widgets[0]!.dict)
              : "Off"
            if (targetName === "Off") {
              return { fieldState: "Off", widgetStates: Arr.map(widgets, () => "Off") }
            }
            const existingSelectedIdx = respectExistingAs
              ? Option.getOrElse(
                Arr.findFirstIndex(widgets, (w) => {
                  const asVal = resolveObj(objects, w.dict.entries.get("AS"))
                  return isName(asVal) && asVal.value === targetName
                }),
                () => -1
              )
              : -1
            let pickedOne = false
            const widgetStates = Arr.map(widgets, (w, idx) => {
              const onState = detectOnState(w.dict)
              if (onState !== targetName) return "Off"
              if (radiosInUnison) return onState
              if (existingSelectedIdx >= 0) {
                return idx === existingSelectedIdx ? onState : "Off"
              }
              if (!pickedOne) {
                pickedOne = true
                return onState
              }
              return "Off"
            })
            return { fieldState: targetName, widgetStates }
          }
          const checked = val === true || (typeof val === "string" && val.length > 0 && val !== "Off")
          const allApKeys = new Set<string>()
          for (const w of widgets) {
            for (const k of apStateNames(w.dict)) {
              if (k !== "Off") allApKeys.add(k)
            }
          }
          const onState = widgets.length > 0 ? detectOnState(widgets[0]!.dict) : "Yes"
          const fieldState = !checked
            ? "Off"
            : typeof val === "string" && (allApKeys.size === 0 || allApKeys.has(val))
            ? val
            : onState
          const explicitString = typeof val === "string"
          if (checked && respectExistingAs) {
            const existingAsStates = Arr.map(widgets, (w) => {
              const asVal = resolveObj(objects, w.dict.entries.get("AS"))
              return isName(asVal) && asVal.value !== "Off" ? asVal.value : "Off"
            })
            if (Arr.some(existingAsStates, (s) => s !== "Off")) {
              return { fieldState, widgetStates: existingAsStates }
            }
          }
          const widgetStates = Arr.map(widgets, (w) => {
            const wOn = detectOnState(w.dict)
            const wKeys = apStateNames(w.dict)
            if (!checked) return "Off"
            if (explicitString && allApKeys.size > 0) return wKeys.has(fieldState) ? fieldState : "Off"
            if (explicitString) return fieldState
            return wOn
          })
          return { fieldState, widgetStates }
        }

        let resolvedMultiVals: ReadonlyArray<string> | undefined = undefined
        if (!hasNewVal) {
          const existingV = resolveObj(objects, dict.entries.get("V"))
          if (isString(existingV)) {
            resolvedVal = decodePdfString(existingV)
          } else if (isName(existingV)) {
            resolvedVal = existingV.value
          } else if (isArray(existingV)) {
            const items = Arr.flatMap(existingV.items, (item) => {
              const resolved = resolveObj(objects, item)
              if (isString(resolved)) return [decodePdfString(resolved)]
              if (isName(resolved)) return [resolved.value]
              return []
            })
            if (items.length > 0) resolvedMultiVals = items
          }
        }

        const buttonStates = (isRadio || isCheckbox) && resolvedVal !== undefined
          ? resolveButtonStates(resolvedVal, !hasNewVal)
          : undefined

        if (hasNewVal) {
          const entries = new Map(dict.entries)
          const updateSeparateWidgets = (
            updateFn: (wDict: PdfDict, idx: number) => PdfDict
          ): void => {
            if (!isArray(kidsVal)) return
            let hasInline = false
            let wIdx = 0
            const nextKids: Array<PdfValue> = []
            for (const k of kidsVal.items) {
              const kd = resolveObj(objects, k)
              if (!isDict(kd)) {
                nextKids.push(k)
                continue
              }
              const updatedW = updateFn(kd, wIdx++)
              if (isRef(k)) {
                objects.set(k.id, updatedW)
                nextKids.push(k)
              } else {
                hasInline = true
                nextKids.push(updatedW)
              }
            }
            if (hasInline) entries.set("Kids", pdfArray(nextKids))
          }
          if (buttonStates !== undefined) {
            entries.set("V", pdfName(buttonStates.fieldState))
            if (separateWidgets.length === 0) {
              entries.set("AS", pdfName(buttonStates.widgetStates[0] ?? buttonStates.fieldState))
            } else {
              updateSeparateWidgets((wDict, idx) => {
                const wEntries = new Map(wDict.entries)
                wEntries.set("AS", pdfName(buttonStates.widgetStates[idx] ?? "Off"))
                return { _tag: "Dict", entries: wEntries }
              })
            }
          } else {
            entries.set("V", pdfTextString(String(resolvedVal)))
            if (ft === "Ch") entries.delete("I")
            entries.delete("AP")
            if (separateWidgets.length > 0) {
              updateSeparateWidgets((wDict) => {
                const wEntries = new Map(wDict.entries)
                wEntries.delete("AP")
                return { _tag: "Dict", entries: wEntries }
              })
            }
          }
          updatedFieldDict = { _tag: "Dict", entries }
          if (objId !== undefined) objects.set(objId, updatedFieldDict)
        }

        if (flatten) {
          const choiceDisplayMap = new Map<string, string>()
          if (ft === "Ch") {
            const optVal = resolveObj(objects, dict.entries.get("Opt"))
            if (isArray(optVal)) {
              for (const rawOpt of optVal.items) {
                const o = resolveObj(objects, rawOpt)
                if (isArray(o) && o.items.length >= 2) {
                  const exp = resolveObj(objects, o.items[0])
                  const disp = resolveObj(objects, o.items[1])
                  if (isString(exp) && isString(disp)) {
                    choiceDisplayMap.set(decodePdfString(exp), decodePdfString(disp))
                  }
                }
              }
            }
          }
          const formatChoiceValue = (v: string): string => choiceDisplayMap.get(v) ?? v
          let anyStamped = false
          for (let i = 0; i < widgets.length; i++) {
            const w = widgets[i]!
            let display = ""
            if (buttonStates !== undefined) {
              display = (buttonStates.widgetStates[i] ?? "Off") !== "Off" ? "X" : ""
            } else if (resolvedMultiVals !== undefined) {
              display = Arr.join(Arr.map(resolvedMultiVals, formatChoiceValue), ", ")
            } else if (resolvedVal !== undefined) {
              const text = String(resolvedVal)
              display = ft === "Ch" ? formatChoiceValue(text) : text
            }
            if (stampWidget(w.dict, w.id, display)) anyStamped = true
          }
          return { updatedRef: objId !== undefined ? refVal : updatedFieldDict, flattened: anyStamped }
        }
        return { updatedRef: objId !== undefined ? refVal : updatedFieldDict, flattened: false }
      }

      const remainingFields: Array<PdfValue> = []
      for (const f of fieldsVal.items) {
        const res = updateField(f, "", undefined, 0)
        if (!res.flattened) remainingFields.push(res.updatedRef)
      }

      if (isDict(acroForm)) {
        const nextAcro = new Map(acroForm.entries)
        nextAcro.set("NeedAppearances", true)
        nextAcro.set("Fields", pdfArray(remainingFields))
        const updatedAcro: PdfValue = { _tag: "Dict", entries: nextAcro }
        if (isRef(acroRef)) {
          objects.set(acroRef.id, updatedAcro)
        } else if (isDict(catalog)) {
          const nextCat = new Map(catalog.entries)
          nextCat.set("AcroForm", updatedAcro)
          objects.set(srcRootId, { _tag: "Dict", entries: nextCat })
        }
      }

      if (flatten && flattenedWidgets.size > 0) {
        for (const pid of pageIdToIndices.keys()) {
          const pObj = objects.get(pid)
          if (!isDict(pObj)) continue
          const annots = resolveObj(objects, pObj.entries.get("Annots"))
          if (!isArray(annots)) continue
          const kept = Arr.filter(annots.items, (a) => !(isRef(a) && flattenedWidgets.has(a.id)))
          const nextEntries = new Map(pObj.entries)
          if (kept.length === 0) nextEntries.delete("Annots")
          else nextEntries.set("Annots", pdfArray(kept))
          objects.set(pid, { _tag: "Dict", entries: nextEntries })
        }
      }

      curItems = Arr.map(curItems, (item, idx): PageItem => {
        if (item._tag !== "Existing" || item.objects !== srcObjects) return item
        const extraOps = flattenStampsByPage.get(idx)
        return {
          ...item,
          objects,
          ...(extraOps === undefined ? {} : { stamps: [...(item.stamps ?? []), { ops: extraOps }] })
        }
      })
      nextCatalogs.push({ objects, rootId: srcRootId })
    }
    return make(
      curItems,
      self.metadata,
      self.fonts,
      self.outlines,
      nextCatalogs.length === 1 ? nextCatalogs[0]!.objects : undefined,
      nextCatalogs.length === 1 ? nextCatalogs[0]!.rootId : undefined,
      nextCatalogs.length > 0 ? nextCatalogs : undefined
    )
  }
)

/**
 * Extracts embedded images (`/XObject` `/Subtype /Image`) from decoded PDF pages.
 *
 * **Gotchas**
 *
 * Lists the images in each page's resources, whether the page paints them or not, misses
 * inline images and images in form XObjects, and counts pages from 0.
 *
 * @deprecated Use `images`, which lists what each page paints, where, and how it is stored.
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const extractImages: (self: Document) => Effect.Effect<ReadonlyArray<ExtractedImage>, OfficeError> = Effect.fn(
  "Pdf.extractImages"
)(function*(self: Document) {
  const out: Array<ExtractedImage> = []
  for (let pageIndex = 0; pageIndex < self.items.length; pageIndex++) {
    const item = self.items[pageIndex]!
    if (item._tag !== "Existing") continue
    const pageObj = item.objects.get(item.pageId)
    if (!isDict(pageObj)) continue
    const resources = resolveObj(item.objects, pageObj.entries.get("Resources") ?? item.inheritedResources)
    const xObjects = isDict(resources) ? resolveObj(item.objects, resources.entries.get("XObject")) : undefined
    if (!isDict(xObjects)) continue
    for (const [name, refVal] of xObjects.entries) {
      const obj = resolveObj(item.objects, refVal)
      if (!isStream(obj)) continue
      const subtype = obj.dict.entries.get("Subtype")
      if (!isName(subtype) || subtype.value !== "Image") continue
      const width = obj.dict.entries.get("Width")
      const height = obj.dict.entries.get("Height")
      if (typeof width !== "number" || typeof height !== "number") continue
      const filter = obj.dict.entries.get("Filter")
      const filterName = isName(filter)
        ? filter.value
        : isArray(filter) && isName(filter.items[0])
        ? filter.items[0].value
        : undefined
      if (filterName === "DCTDecode") {
        out.push({ page: pageIndex, name, width, height, format: "jpeg", bytes: obj.data })
      } else {
        const decoded = yield* decodeStreamData(obj)
        const cs = obj.dict.entries.get("ColorSpace")
        const format: ExtractedImage["format"] = isName(cs) && cs.value === "DeviceGray" ? "raw-gray" : "raw-rgb"
        out.push({ page: pageIndex, name, width, height, format, bytes: decoded })
      }
    }
  }
  return out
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
} = dual(2, (self: Document, items: ReadonlyArray<Page | PageNode>): Document =>
  make(
    [
      ...self.items,
      ...Arr.map(items, (item) => item._tag === "PageNode" ? item.item : item)
    ],
    self.metadata,
    self.fonts,
    self.outlines,
    self.sourceObjects,
    self.sourceRootId,
    self.sourceCatalogs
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
} = dual(
  (args) => !Arr.isArray(args[0]),
  Effect.fnUntraced(function*(self: Document, blocks: ReadonlyArray<Block>, options?: FlowOptions) {
    const parsedFonts = new Map<string, ParsedFont>()
    for (const [name, fontBytes] of self.fonts) {
      const parsed = yield* parseFont(fontBytes)
      parsedFonts.set(name, parsed)
    }
    const flowed = yield* Effect.try({
      try: () => flowWithFonts(blocks, options, parsedFonts),
      catch: (cause) =>
        Schema.is(OfficeError)(cause)
          ? cause
          : OfficeError.make({ reason: Unsupported.make({ message: String(cause) }) })
    })
    return append(self, flowed)
  })
)

const remapOutlines = (
  items: ReadonlyArray<OutlineItem>,
  mapPageIndex: (idx: number) => number | undefined
): ReadonlyArray<OutlineItem> => {
  const rootOut: Array<OutlineItem> = []
  interface Frame {
    readonly items: ReadonlyArray<OutlineItem>
    index: number
    readonly out: Array<OutlineItem>
    readonly attachTo?: {
      readonly item: OutlineItem
      readonly target: Array<OutlineItem>
      readonly nextPage: number
    }
  }
  const stack: Array<Frame> = [{ items, index: 0, out: rootOut }]
  while (stack.length > 0) {
    const frame = stack[stack.length - 1]!
    if (frame.index >= frame.items.length) {
      stack.pop()
      if (frame.attachTo !== undefined) {
        frame.attachTo.target.push({
          title: frame.attachTo.item.title,
          page: frame.attachTo.nextPage,
          ...(frame.out.length > 0 ? { children: frame.out } : {})
        })
      }
      continue
    }
    const item = frame.items[frame.index++]!
    const nextPage = mapPageIndex(item.page)
    const children = item.children
    if (children !== undefined && children.length > 0) {
      if (nextPage === undefined) {
        stack.push({ items: children, index: 0, out: frame.out })
      } else {
        stack.push({ items: children, index: 0, out: [], attachTo: { item, target: frame.out, nextPage } })
      }
    } else if (nextPage !== undefined) {
      frame.out.push({ title: item.title, page: nextPage })
    }
  }
  return rootOut
}

const mapInternalPageUrl = (
  url: string,
  mapZeroBased: (pageIdx: number) => number | undefined
): string | undefined => {
  const m = /^#page:(\d+)$/.exec(url)
  if (m === null) return url
  const pageNum = Number(m[1]!)
  if (!Number.isInteger(pageNum) || pageNum < 1) return url
  const nextIdx = mapZeroBased(pageNum - 1)
  return nextIdx === undefined ? undefined : `#page:${nextIdx + 1}`
}

const mapPageItemLinks = (
  item: PageItem,
  mapZeroBased: (pageIdx: number) => number | undefined
): PageItem => {
  if (item._tag !== "Page") return item
  const nextBlocks = Arr.map(item.blocks, (b): Block => {
    if (b._tag !== "Paragraph" || b.link === undefined) return b
    const mapped = mapInternalPageUrl(b.link, mapZeroBased)
    if (mapped === b.link) return b
    if (mapped === undefined) {
      const { link: _dropped, ...rest } = b
      return rest
    }
    return { ...b, link: mapped }
  })
  const nextAnnots = item.annotations === undefined
    ? undefined
    : Arr.flatMap(item.annotations, (a) => {
      const mapped = mapInternalPageUrl(a.url, mapZeroBased)
      return mapped === undefined ? [] : [{ ...a, url: mapped }]
    })
  return {
    ...item,
    blocks: nextBlocks,
    ...(nextAnnots === undefined ? {} : { annotations: nextAnnots })
  }
}

/**
 * Replaces each page with the pages returned by `f`, remapping document
 * outlines to their updated page indices.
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
} = dual(2, (self: Document, f: (page: PageNode) => ReadonlyArray<Page | PageNode>): Document => {
  const nextItems: Array<PageItem> = []
  const fromExistingNode: Array<boolean> = []
  const oldToNew = new Map<number, number>()
  const records: Array<{
    readonly nodeIndex: number
    readonly replacements: ReadonlyArray<Page | PageNode>
    readonly firstNextIndex: number
  }> = []
  for (const node of pages(self)) {
    const replacements = f(node)
    const firstNextIndex = nextItems.length
    records.push({ nodeIndex: node.index, replacements, firstNextIndex })
    for (const replacement of replacements) {
      const nextIndex = nextItems.length
      if (replacement._tag === "PageNode" && !oldToNew.has(replacement.index)) {
        oldToNew.set(replacement.index, nextIndex)
      }
      fromExistingNode.push(replacement._tag === "PageNode")
      nextItems.push(replacement._tag === "PageNode" ? replacement.item : replacement)
    }
  }
  for (const rec of records) {
    if (!oldToNew.has(rec.nodeIndex) && Arr.some(rec.replacements, (r) => r._tag === "Page")) {
      oldToNew.set(rec.nodeIndex, rec.firstNextIndex)
    }
  }
  const originalCount = records.length
  const countDelta = nextItems.length - originalCount
  const mapPageIndex = (idx: number): number | undefined => idx >= originalCount ? idx + countDelta : oldToNew.get(idx)
  const remappedItems = Arr.map(
    nextItems,
    (item, i) => fromExistingNode[i] === true ? mapPageItemLinks(item, mapPageIndex) : item
  )
  const nextOutlines = self.outlines.length === 0 ? self.outlines : remapOutlines(self.outlines, mapPageIndex)
  return make(
    remappedItems,
    self.metadata,
    self.fonts,
    nextOutlines,
    self.sourceObjects,
    self.sourceRootId,
    self.sourceCatalogs
  )
})

const shiftOutlines = (items: ReadonlyArray<OutlineItem>, offset: number): ReadonlyArray<OutlineItem> => {
  if (offset === 0) return items
  const rootOut: Array<OutlineItem> = []
  interface Frame {
    readonly items: ReadonlyArray<OutlineItem>
    index: number
    readonly out: Array<OutlineItem>
    readonly attachTo?: { readonly title: string; readonly page: number; readonly target: Array<OutlineItem> }
  }
  const stack: Array<Frame> = [{ items, index: 0, out: rootOut }]
  while (stack.length > 0) {
    const frame = stack[stack.length - 1]!
    if (frame.index >= frame.items.length) {
      stack.pop()
      if (frame.attachTo !== undefined) {
        frame.attachTo.target.push({
          title: frame.attachTo.title,
          page: frame.attachTo.page,
          children: frame.out
        })
      }
      continue
    }
    const item = frame.items[frame.index++]!
    if (item.children !== undefined) {
      stack.push({
        items: item.children,
        index: 0,
        out: [],
        attachTo: { title: item.title, page: item.page + offset, target: frame.out }
      })
    } else {
      frame.out.push({ title: item.title, page: item.page + offset })
    }
  }
  return rootOut
}

/**
 * Merges multiple PDF documents into one, keeping every page's objects and
 * AcroForm fields intact.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const merge = (documents: ReadonlyArray<Document>): Document => {
  const mergedFonts = new Map<string, Uint8Array>()
  const mergedOutlines: Array<OutlineItem> = []
  const mergedItems: Array<PageItem> = []
  const seenSources = new Set<ReadonlyMap<number, PdfValue>>()
  const mergedCatalogs: Array<SourceCatalog> = []
  let pageOffset = 0
  for (const doc of documents) {
    for (const [k, v] of doc.fonts) mergedFonts.set(k, v)
    for (const o of shiftOutlines(doc.outlines, pageOffset)) mergedOutlines.push(o)
    const offset = pageOffset
    for (const item of doc.items) {
      mergedItems.push(offset === 0 ? item : mapPageItemLinks(item, (idx) => idx + offset))
    }
    for (const cat of catalogsOf(doc)) {
      if (!seenSources.has(cat.objects)) {
        seenSources.add(cat.objects)
        mergedCatalogs.push(cat)
      }
    }
    pageOffset += doc.items.length
  }
  return make(
    mergedItems,
    documents[0]?.metadata ?? {},
    mergedFonts,
    mergedOutlines,
    mergedCatalogs.length === 1 ? mergedCatalogs[0]!.objects : undefined,
    mergedCatalogs.length === 1 ? mergedCatalogs[0]!.rootId : undefined,
    mergedCatalogs.length > 0 ? mergedCatalogs : undefined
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

const readOutlines = (
  objects: ReadonlyMap<number, PdfValue>,
  rootId: number,
  pageIdToIndex: ReadonlyMap<number, number>
): ReadonlyArray<OutlineItem> => {
  const catalog = objects.get(rootId)
  const outlinesDict = isDict(catalog) ? resolveObj(objects, catalog.entries.get("Outlines")) : undefined
  if (!isDict(outlinesDict)) return []
  const visited = new Set<number>()
  const rootItems: Array<OutlineItem> = []
  const stack: Array<{ nextRef: PdfValue | undefined; readonly target: Array<OutlineItem> }> = [
    { nextRef: outlinesDict.entries.get("First"), target: rootItems }
  ]
  while (stack.length > 0) {
    const frame = stack[stack.length - 1]!
    const cur = frame.nextRef
    if (!isRef(cur) || visited.has(cur.id)) {
      stack.pop()
      continue
    }
    visited.add(cur.id)
    const node = objects.get(cur.id)
    if (!isDict(node)) {
      stack.pop()
      continue
    }
    frame.nextRef = node.entries.get("Next")
    const titleVal = node.entries.get("Title")
    const title = isString(titleVal) ? decodePdfString(titleVal) : ""
    let pageIdx = 0
    const dest = resolveObj(objects, node.entries.get("Dest"))
    if (isArray(dest) && isRef(dest.items[0])) {
      pageIdx = pageIdToIndex.get(dest.items[0].id) ?? 0
    } else {
      const action = resolveObj(objects, node.entries.get("A"))
      const d = isDict(action) ? resolveObj(objects, action.entries.get("D")) : undefined
      if (isArray(d) && isRef(d.items[0])) pageIdx = pageIdToIndex.get(d.items[0].id) ?? 0
    }
    const firstChild = node.entries.get("First")
    if (isRef(firstChild) && !visited.has(firstChild.id) && isDict(objects.get(firstChild.id))) {
      const childArr: Array<OutlineItem> = []
      frame.target.push({ title, page: pageIdx, children: childArr })
      stack.push({ nextRef: firstChild, target: childArr })
    } else {
      frame.target.push({ title, page: pageIdx })
    }
  }
  return rootItems
}

/**
 * Reads an existing PDF document so its pages can be inspected, reordered,
 * duplicated, removed, stamped, form-filled, or merged. Pass `{ password }`
 * to decrypt standard RC4-40/RC4-128/AES-128/AES-256 (V1–V5 / R2–R6) password-protected PDFs.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode: (
  bytes: Uint8Array,
  options?: { readonly password?: string | undefined }
) => Effect.Effect<Document, OfficeError> = Effect.fn("Pdf.decode")(
  function*(bytes: Uint8Array, options?: { readonly password?: string | undefined }) {
    const parsed = yield* parsePdf(bytes, options)
    const root = parsed.objects.get(parsed.rootId)
    const pagesRef = isDict(root) ? root.entries.get("Pages") : undefined
    if (!isRef(pagesRef)) {
      return yield* OfficeError.make({ reason: Unsupported.make({ message: "PDF catalog is missing /Pages" }) })
    }

    const collected: Array<ExistingPageData> = []
    const pageIdToIndex = new Map<number, number>()
    const visitedPages = new Set<number>()
    const pageStack: Array<{
      readonly id: number
      readonly inheritedBox: readonly [number, number]
      readonly inheritedRotation: number
      readonly inheritedResources: PdfValue | undefined
    }> = [{ id: pagesRef.id, inheritedBox: [612, 792], inheritedRotation: 0, inheritedResources: undefined }]
    while (pageStack.length > 0) {
      const { id, inheritedBox, inheritedResources, inheritedRotation } = pageStack.pop()!
      if (visitedPages.has(id)) continue
      visitedPages.add(id)
      const obj = parsed.objects.get(id)
      if (!isDict(obj)) continue
      const type = obj.entries.get("Type")
      const box = boxDimensions(obj.entries.get("MediaBox")) ?? inheritedBox
      const rotVal = obj.entries.get("Rotate")
      const rotation = typeof rotVal === "number" ? rotVal : inheritedRotation
      const resources = obj.entries.get("Resources") ?? inheritedResources
      if (isName(type) && type.value === "Pages") {
        const kids = obj.entries.get("Kids")
        if (isArray(kids)) {
          for (let i = kids.items.length - 1; i >= 0; i--) {
            const kid = kids.items[i]
            if (isRef(kid)) {
              pageStack.push({
                id: kid.id,
                inheritedBox: box,
                inheritedRotation: rotation,
                inheritedResources: resources
              })
            }
          }
        }
      } else if (isName(type) && type.value === "Page") {
        pageIdToIndex.set(id, collected.length)
        const ownResources = obj.entries.get("Resources")
        collected.push({
          _tag: "Existing",
          objects: parsed.objects,
          pageId: id,
          width: box[0],
          height: box[1],
          rotation,
          ...(ownResources === undefined && inheritedResources !== undefined ? { inheritedResources } : {})
        })
      }
    }

    const metadata: Metadata = yield* readMetadata(parsed.objects, parsed.infoId, parsed.rootId)
    const outlines = readOutlines(parsed.objects, parsed.rootId, pageIdToIndex)
    return make(collected, metadata, new Map(), outlines, parsed.objects, parsed.rootId)
  }
)

// -- Layout & Encoding ------------------------------------------------------

type FontKey =
  | "F1"
  | "F2"
  | "F3"
  | "F4"
  | "F5"
  | "F6"
  | "F7"
  | "F8"
  | "F9"
  | "F10"
  | "F11"
  | "F12"
  | "F13"
  | "F14"

const standardFonts: ReadonlyArray<readonly [FontKey, StandardFontName]> = [
  ["F1", "Helvetica"],
  ["F2", "Helvetica-Bold"],
  ["F3", "Helvetica-Oblique"],
  ["F4", "Courier"],
  ["F5", "Courier-Bold"],
  ["F6", "Times-Roman"],
  ["F7", "Helvetica-BoldOblique"],
  ["F8", "Courier-Oblique"],
  ["F9", "Courier-BoldOblique"],
  ["F10", "Times-Bold"],
  ["F11", "Times-Italic"],
  ["F12", "Times-BoldItalic"],
  ["F13", "Symbol"],
  ["F14", "ZapfDingbats"]
]

const standardFontName = (key: FontKey): StandardFontName => Arr.filter(standardFonts, ([k]) => k === key)[0]![1]

const faceOf = (key: FontKey): Face => standardFace(standardFontName(key))

// Regular, bold, italic and bold italic for each family
const fontFaces: Readonly<Record<"sans" | "mono" | "serif", readonly [FontKey, FontKey, FontKey, FontKey]>> = {
  sans: ["F1", "F2", "F3", "F7"],
  mono: ["F4", "F5", "F8", "F9"],
  serif: ["F6", "F10", "F11", "F12"]
}

const pickFont = (
  options?: {
    readonly font?: string | undefined
    readonly bold?: boolean | undefined
    readonly italic?: boolean | undefined
  }
): FontKey => {
  if (options?.font === "symbol") return "F13"
  if (options?.font === "dingbats") return "F14"
  const [regular, bold, italic, boldItalic] = options?.font === "mono"
    ? fontFaces.mono
    : options?.font === "serif"
    ? fontFaces.serif
    : fontFaces.sans
  if (options?.bold === true) return options.italic === true ? boldItalic : bold
  return options?.italic === true ? italic : regular
}

const measureText = (text: string, font: FontKey, size: number): number => measureLine(faceOf(font), text, size)

const wrapText = (text: string, font: FontKey, size: number, maxWidth: number): ReadonlyArray<string> =>
  breakLines(text, (line) => measureText(line, font, size), maxWidth)

/** A `TJ` operation that shows a line in a standard font, kerned. */
const showText = (text: string, font: FontKey): string => `${showOperand(faceOf(font), text)} TJ`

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
  readonly extGStates: Map<string, { readonly name: string; readonly id: number }>
  readonly pendingInternalLinks: Array<{ readonly annotId: number; readonly targetPage: number }>
  readonly tablePaddingBudget: { remaining: number }
}

const ensureOpacity = (
  state: EncoderState,
  opacity: number,
  usedGs: Map<string, number>,
  gsPrefix = "GS"
): string => {
  const clamped = Num.clamp(opacity, { minimum: 0, maximum: 1 })
  const key = `${gsPrefix}:${clamped.toFixed(3)}`
  let entry = state.extGStates.get(key)
  if (entry === undefined) {
    const name = `${gsPrefix}${state.extGStates.size + 1}`
    const id = alloc(
      state,
      pdfDict([
        ["Type", pdfName("ExtGState")],
        ["ca", Number(clamped.toFixed(3))],
        ["CA", Number(clamped.toFixed(3))]
      ])
    )
    entry = { name, id }
    state.extGStates.set(key, entry)
  }
  usedGs.set(entry.name, entry.id)
  return entry.name
}

const renderDrawOp = (
  state: EncoderState,
  drawOp: DrawOp,
  originX: number,
  originY: number,
  usedFonts: Set<FontKey>,
  usedGs: Map<string, number>,
  fontNameFor?: (fk: FontKey) => string,
  gsPrefix?: string
): string => {
  const parts: Array<string> = ["q"]
  if (drawOp.opacity !== undefined && drawOp.opacity < 1) {
    parts.push(`/${ensureOpacity(state, drawOp.opacity, usedGs, gsPrefix)} gs`)
  }
  const paintOp = (fill: string | undefined, stroke: string | undefined): string =>
    fill !== undefined && stroke !== undefined ? "B" : fill !== undefined ? "f" : stroke !== undefined ? "S" : "n"
  switch (drawOp.op) {
    case "rect": {
      if (drawOp.fill !== undefined) parts.push(`${hexToRgb(drawOp.fill)} rg`)
      if (drawOp.stroke !== undefined) {
        parts.push(`${hexToRgb(drawOp.stroke)} RG ${num(drawOp.lineWidth ?? 1)} w`)
        if (drawOp.dash !== undefined && drawOp.dash.length > 0) {
          parts.push(`[${Arr.join(Arr.map(drawOp.dash, num), " ")}] 0 d`)
        }
      }
      const x = originX + drawOp.x
      const y = originY + drawOp.y
      const w = drawOp.width
      const h = drawOp.height
      const rad = drawOp.radius === undefined
        ? 0
        : Num.clamp(drawOp.radius, { minimum: 0, maximum: Math.min(w, h) / 2 })
      if (rad <= 0) {
        parts.push(`${num(x)} ${num(y)} ${num(w)} ${num(h)} re ${paintOp(drawOp.fill, drawOp.stroke)}`)
      } else {
        const k = rad * 0.55228475
        parts.push(
          `${num(x + rad)} ${num(y)} m`,
          `${num(x + w - rad)} ${num(y)} l`,
          `${num(x + w - rad + k)} ${num(y)} ${num(x + w)} ${num(y + rad - k)} ${num(x + w)} ${num(y + rad)} c`,
          `${num(x + w)} ${num(y + h - rad)} l`,
          `${num(x + w)} ${num(y + h - rad + k)} ${num(x + w - rad + k)} ${num(y + h)} ${num(x + w - rad)} ${
            num(y + h)
          } c`,
          `${num(x + rad)} ${num(y + h)} l`,
          `${num(x + rad - k)} ${num(y + h)} ${num(x)} ${num(y + h - rad + k)} ${num(x)} ${num(y + h - rad)} c`,
          `${num(x)} ${num(y + rad)} l`,
          `${num(x)} ${num(y + rad - k)} ${num(x + rad - k)} ${num(y)} ${num(x + rad)} ${num(y)} c`,
          `h ${paintOp(drawOp.fill, drawOp.stroke)}`
        )
      }
      break
    }
    case "circle": {
      if (drawOp.fill !== undefined) parts.push(`${hexToRgb(drawOp.fill)} rg`)
      if (drawOp.stroke !== undefined) {
        parts.push(`${hexToRgb(drawOp.stroke)} RG ${num(drawOp.lineWidth ?? 1)} w`)
        if (drawOp.dash !== undefined && drawOp.dash.length > 0) {
          parts.push(`[${Arr.join(Arr.map(drawOp.dash, num), " ")}] 0 d`)
        }
      }
      const cx = originX + drawOp.cx
      const cy = originY + drawOp.cy
      const r = drawOp.r
      const k = r * 0.55228475
      parts.push(
        `${num(cx + r)} ${num(cy)} m`,
        `${num(cx + r)} ${num(cy + k)} ${num(cx + k)} ${num(cy + r)} ${num(cx)} ${num(cy + r)} c`,
        `${num(cx - k)} ${num(cy + r)} ${num(cx - r)} ${num(cy + k)} ${num(cx - r)} ${num(cy)} c`,
        `${num(cx - r)} ${num(cy - k)} ${num(cx - k)} ${num(cy - r)} ${num(cx)} ${num(cy - r)} c`,
        `${num(cx + k)} ${num(cy - r)} ${num(cx + r)} ${num(cy - k)} ${num(cx + r)} ${num(cy)} c`,
        `h ${paintOp(drawOp.fill, drawOp.stroke)}`
      )
      break
    }
    case "line": {
      parts.push(`${hexToRgb(drawOp.stroke)} RG ${num(drawOp.lineWidth ?? 1)} w`)
      if (drawOp.dash !== undefined && drawOp.dash.length > 0) {
        parts.push(`[${Arr.join(Arr.map(drawOp.dash, num), " ")}] 0 d`)
      }
      parts.push(
        `${num(originX + drawOp.x1)} ${num(originY + drawOp.y1)} m ${num(originX + drawOp.x2)} ${
          num(originY + drawOp.y2)
        } l S`
      )
      break
    }
    case "path": {
      if (drawOp.fill !== undefined) parts.push(`${hexToRgb(drawOp.fill)} rg`)
      if (drawOp.stroke !== undefined) {
        parts.push(`${hexToRgb(drawOp.stroke)} RG ${num(drawOp.lineWidth ?? 1)} w`)
        if (drawOp.dash !== undefined && drawOp.dash.length > 0) {
          parts.push(`[${Arr.join(Arr.map(drawOp.dash, num), " ")}] 0 d`)
        }
      }
      for (const seg of drawOp.segments) {
        if (seg.cmd === "M") parts.push(`${num(originX + seg.x)} ${num(originY + seg.y)} m`)
        else if (seg.cmd === "L") parts.push(`${num(originX + seg.x)} ${num(originY + seg.y)} l`)
        else if (seg.cmd === "C") {
          parts.push(
            `${num(originX + seg.x1)} ${num(originY + seg.y1)} ${num(originX + seg.x2)} ${num(originY + seg.y2)} ${
              num(originX + seg.x)
            } ${num(originY + seg.y)} c`
          )
        } else {
          parts.push("h")
        }
      }
      parts.push(paintOp(drawOp.fill, drawOp.stroke))
      break
    }
    case "text": {
      const font = pickFont({ font: drawOp.font, bold: drawOp.bold, italic: drawOp.italic })
      usedFonts.add(font)
      const fontResName = fontNameFor === undefined ? font : fontNameFor(font)
      const size = drawOp.size ?? 10
      const color = drawOp.color ?? "0F172A"
      const x = originX + drawOp.x
      const y = originY + drawOp.y
      const rad = ((drawOp.rotate ?? 0) * Math.PI) / 180
      const cos = Math.cos(rad)
      const sin = Math.sin(rad)
      parts.push(
        `BT /${fontResName} ${num(size)} Tf ${hexToRgb(color)} rg ${cos.toFixed(4)} ${sin.toFixed(4)} ${
          (-sin).toFixed(4)
        } ${cos.toFixed(4)} ${num(x)} ${num(y)} Tm ${showText(drawOp.text, font)} ET`
      )
      break
    }
  }
  parts.push("Q")
  return Arr.join(parts, " ")
}

const renderStamps = (
  state: EncoderState,
  stamps: ReadonlyArray<StampOptions>,
  pageWidth: number,
  pageHeight: number,
  usedFonts: Set<FontKey>,
  usedGs: Map<string, number>,
  fontNameFor?: (fk: FontKey) => string,
  gsPrefix?: string
): ReadonlyArray<string> => {
  const out: Array<string> = []
  for (const s of stamps) {
    if (s.text !== undefined && s.text.length > 0) {
      const size = s.size ?? 42
      const x = s.x ?? pageWidth * 0.22
      const y = s.y ?? pageHeight * 0.42
      out.push(
        renderDrawOp(
          state,
          {
            op: "text",
            text: s.text,
            x,
            y,
            size,
            bold: true,
            color: s.color ?? "64748B",
            rotate: s.rotate ?? 0,
            opacity: s.opacity ?? 0.3
          },
          0,
          0,
          usedFonts,
          usedGs,
          fontNameFor,
          gsPrefix
        )
      )
    }
    if (s.ops !== undefined) {
      for (const op of s.ops) {
        out.push(renderDrawOp(state, op, 0, 0, usedFonts, usedGs, fontNameFor, gsPrefix))
      }
    }
  }
  return out
}

const alloc = (state: EncoderState, value: PdfValue): number => {
  const id = state.nextId++
  state.objects.set(id, value)
  return id
}

const ensureFont = (state: EncoderState, key: FontKey): number => {
  const existing = state.fontIds.get(key)
  if (existing !== undefined) return existing
  const baseFont = standardFontName(key)
  // Symbol and ZapfDingbats keep their own encoding
  const ownEncoding = baseFont === "Symbol" || baseFont === "ZapfDingbats"
  // Readers don't know their glyphs' Unicode values, so map every code
  const toUnicode = ownEncoding
    ? [
      [
        "ToUnicode",
        pdfRef(alloc(state, pdfStream([], buildToUnicodeCmap(builtinEncoding(baseFont), 1))))
      ] as const
    ]
    : []
  const id = alloc(
    state,
    pdfDict([
      ["Type", pdfName("Font")],
      ["Subtype", pdfName("Type1")],
      ["BaseFont", pdfName(baseFont)],
      ...(ownEncoding ? toUnicode : [["Encoding", pdfName("WinAnsiEncoding")] as const])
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

const wrapCustomText = (text: string, font: ParsedFont, size: number, maxWidth: number): ReadonlyArray<string> =>
  breakLines(text, (line) => measureLine(parsedFace(font), line, size), maxWidth)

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

const encodePdfUri = (url: string): string => {
  let ascii = true
  for (let i = 0; i < url.length; i++) {
    if (Option.getOrElse(Str.charCodeAt(i)(url), () => 0) > 0x7f) {
      ascii = false
      break
    }
  }
  if (ascii) return url
  try {
    return new URL(url).href
  } catch {
    // Percent-encode only non-ASCII UTF-8 bytes so relative URLs preserve existing %XX escapes and lone surrogates never throw
    let out = ""
    for (const ch of url) {
      const cp = Option.getOrElse(Str.codePointAt(0)(ch), () => 0)
      if (cp <= 0x7f) {
        out += ch
      } else {
        for (const b of utf8Encode(ch)) {
          out += `%${Str.padStart(2, "0")(Str.toUpperCase(b.toString(16)))}`
        }
      }
    }
    return out
  }
}

const cropBoxToPdfRect = ([x, y, width, height]: readonly [number, number, number, number]): ReadonlyArray<number> => [
  x,
  y,
  x + width,
  y + height
]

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
    const usedGs = new Map<string, number>()
    const linkAnnots: Array<LinkAnnotation> = [...(pageSpec.annotations ?? [])]
    const contentWidth = pageSpec.width - pageSpec.margin * 2
    let y = pageSpec.height - pageSpec.margin

    const drawTextLine = (text: string, x: number, baselineY: number, font: FontKey, size: number, color: string) => {
      usedFonts.add(font)
      ops.push(
        `BT /${font} ${num(size)} Tf ${hexToRgb(color)} rg 1 0 0 1 ${num(x)} ${num(baselineY)} Tm ${
          showText(text, font)
        } ET`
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
      const face = parsedFace(custom.parsed)
      for (const glyph of glyphsOf(face, text)) {
        if (!custom.usedGlyphs.has(glyph.id)) custom.usedGlyphs.set(glyph.id, glyph.char)
      }
      ops.push(
        `BT /${custom.key} ${num(size)} Tf ${hexToRgb(color)} rg 1 0 0 1 ${num(x)} ${num(baselineY)} Tm ${
          showOperand(face, text)
        } TJ ET`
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
          if (block.link !== undefined) {
            linkAnnots.push({
              rect: [pageSpec.margin, boxBottom, pageSpec.margin + contentWidth, y],
              url: block.link
            })
          }
          if (block.fill !== undefined) {
            drawRect(pageSpec.margin, boxBottom, contentWidth, boxHeight, block.fill)
          }
          if (block.leftBorder !== undefined) {
            drawRect(pageSpec.margin, boxBottom, 2.5, boxHeight, block.leftBorder)
          }
          let cursorY = y - padY - size * 0.85
          for (const lineText of lines) {
            const width = custom !== undefined
              ? measureLine(parsedFace(custom.parsed), lineText, size)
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
          const cols = tableColumnCount(block, state.tablePaddingBudget)
          const widths = Arr.makeBy(cols, (c) => block.widths?.[c] ?? contentWidth / cols)
          const totalWidth = Num.sumAll(widths)
          const borderColor = block.borderColor ?? "CBD5E1"
          const size = 9.2
          const lineHeight = size * 1.3
          const padX = 6
          const padY = 5
          for (const [rowIndex, row] of block.rows.entries()) {
            const isHeader = block.header === true && rowIndex === 0
            const defaultFont: FontKey = isHeader ? "F2" : "F1"
            const defaultColor = isHeader ? (block.headerColor ?? "FFFFFF") : "1E293B"
            const rowFill = isHeader
              ? block.headerFill ?? "0F172A"
              : block.stripeFill !== undefined && (block.header === true ? rowIndex % 2 === 0 : rowIndex % 2 === 1)
              ? block.stripeFill
              : undefined

            const cellInfos: Array<{
              readonly x: number
              readonly w: number
              readonly lines: ReadonlyArray<string>
              readonly font: FontKey
              readonly color: string
              readonly fill: string | undefined
              readonly align: "left" | "center" | "right"
            }> = []
            let col = 0
            let cx = pageSpec.margin
            let maxLines = 1
            for (let idx = 0; col < cols; idx++) {
              const raw = row[idx]
              const tc = raw !== undefined && typeof raw !== "string" ? raw : undefined
              const span = Num.clamp(cellColSpan(raw), { minimum: 1, maximum: cols - col })
              const w = Num.sumAll(widths.slice(col, col + span))
              const font: FontKey = tc?.bold === true ? "F2" : defaultFont
              const color = tc?.color ?? defaultColor
              const lines = wrapText(cellTextOf(raw), font, size, Math.max(20, w - padX * 2))
              if (lines.length > maxLines) maxLines = lines.length
              cellInfos.push({
                x: cx,
                w,
                lines,
                font,
                color,
                fill: tc?.fill ?? rowFill,
                align: tc?.align ?? "left"
              })
              cx += w
              col += span
            }
            const rowHeight = maxLines * lineHeight + padY * 2
            const rowBottom = y - rowHeight
            for (const ci of cellInfos) {
              if (ci.fill !== undefined) drawRect(ci.x, rowBottom, ci.w, rowHeight, ci.fill)
              let lineY = y - padY - size * 0.85
              for (const cellLine of ci.lines) {
                const lw = measureText(cellLine, ci.font, size)
                const tx = ci.align === "center"
                  ? ci.x + (ci.w - lw) / 2
                  : ci.align === "right"
                  ? ci.x + ci.w - padX - lw
                  : ci.x + padX
                drawTextLine(cellLine, tx, lineY, ci.font, size, ci.color)
                lineY -= lineHeight
              }
              drawLine(ci.x, y, ci.x, rowBottom, borderColor)
            }
            drawLine(pageSpec.margin + totalWidth, y, pageSpec.margin + totalWidth, rowBottom, borderColor)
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
        case "Drawing": {
          const x = block.align === "center"
            ? pageSpec.margin + (contentWidth - block.width) / 2
            : block.align === "right"
            ? pageSpec.margin + contentWidth - block.width
            : pageSpec.margin
          const bottomY = y - block.height
          for (const op of block.ops) {
            ops.push(renderDrawOp(state, op, x, bottomY, usedFonts, usedGs))
          }
          y = bottomY - (block.spaceAfter ?? 10)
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

    if (pageSpec.stamps !== undefined && pageSpec.stamps.length > 0) {
      for (const sOp of renderStamps(state, pageSpec.stamps, pageSpec.width, pageSpec.height, usedFonts, usedGs)) {
        ops.push(sOp)
      }
    }

    const contentRaw = utf8Encode(Arr.join(ops, "\n"))
    const contentCompressed = yield* deflateZlib(contentRaw)
    const contentId = alloc(state, pdfStream([["Filter", pdfName("FlateDecode")]], contentCompressed))

    const annotIds: Array<number> = []
    for (const annot of linkAnnots) {
      const pageMatch = /^#page:(\d+)$/.exec(annot.url)
      if (pageMatch !== null) {
        const annotId = alloc(
          state,
          pdfDict([
            ["Type", pdfName("Annot")],
            ["Subtype", pdfName("Link")],
            ["Rect", pdfArray([...annot.rect])],
            ["Border", pdfArray([0, 0, 0])]
          ])
        )
        state.pendingInternalLinks.push({ annotId, targetPage: Math.max(0, Number(pageMatch[1]) - 1) })
        annotIds.push(annotId)
      } else {
        annotIds.push(
          alloc(
            state,
            pdfDict([
              ["Type", pdfName("Annot")],
              ["Subtype", pdfName("Link")],
              ["Rect", pdfArray([...annot.rect])],
              ["Border", pdfArray([0, 0, 0])],
              [
                "A",
                pdfDict([
                  ["Type", pdfName("Action")],
                  ["S", pdfName("URI")],
                  ["URI", pdfString(encodePdfUri(annot.url))]
                ])
              ]
            ])
          )
        )
      }
    }

    const fontDictEntries: Array<readonly [string, PdfValue]> = Arr.map(
      Arr.sort(Arr.fromIterable(usedFonts), Str.Order),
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
    if (usedGs.size > 0) {
      resourceEntries.push(["ExtGState", pdfDict(Arr.map([...usedGs], ([n, id]) => [n, pdfRef(id)] as const))])
    }

    const pageEntries: Array<readonly [string, PdfValue]> = [
      ["Type", pdfName("Page")],
      ["Parent", pdfRef(pagesId)],
      ["MediaBox", pdfArray([0, 0, pageSpec.width, pageSpec.height])],
      ...(pageSpec.cropBox === undefined ? [] : [["CropBox", pdfArray(cropBoxToPdfRect(pageSpec.cropBox))] as const]),
      ...(pageSpec.rotation === undefined || pageSpec.rotation === 0 ? [] : [["Rotate", pageSpec.rotation] as const]),
      ["Resources", pdfDict(resourceEntries)],
      ["Contents", pdfRef(contentId)],
      ...(annotIds.length === 0 ? [] : [["Annots", pdfArray(Arr.map(annotIds, (id) => pdfRef(id)))] as const])
    ]
    return alloc(state, pdfDict(pageEntries))
  })

const importExistingPage = (
  state: EncoderState,
  existing: ExistingPageData,
  pagesId: number,
  sharedIdMap?: Map<number, number>
): Effect.Effect<number, OfficeError> =>
  Effect.gen(function*() {
    const startIds: Array<number> = [existing.pageId]
    if (existing.inheritedResources !== undefined) {
      const resObj = existing.inheritedResources
      if (isRef(resObj)) startIds.push(resObj.id)
      else if (isDict(resObj)) {
        const tmpObjects = new Map(existing.objects)
        tmpObjects.set(-1, resObj)
        for (const id of collectReachable(tmpObjects, [-1])) {
          if (id !== -1) startIds.push(id)
        }
      }
    }
    const reachable = collectReachable(existing.objects, startIds)
    const idMap = sharedIdMap ?? new Map<number, number>()
    const toCopy: Array<number> = []
    for (const oldId of Arr.sort(Arr.fromIterable(reachable), Num.Order)) {
      if (!idMap.has(oldId)) {
        idMap.set(oldId, state.nextId++)
        toCopy.push(oldId)
      } else if (!state.objects.has(idMap.get(oldId)!)) {
        toCopy.push(oldId)
      }
    }
    for (const oldId of toCopy) {
      const newId = idMap.get(oldId)!
      const raw = existing.objects.get(oldId)
      if (raw === undefined) continue
      const remapped = remapRefs(raw, idMap)
      state.objects.set(newId, remapped)
    }

    const newPageId = idMap.get(existing.pageId)!
    const pageObj = state.objects.get(newPageId)
    if (isDict(pageObj)) {
      const entries = new Map(pageObj.entries)
      entries.set("Parent", pdfRef(pagesId))
      if (!entries.has("MediaBox")) {
        entries.set("MediaBox", pdfArray([0, 0, existing.width, existing.height]))
      }
      if (!entries.has("Resources") && existing.inheritedResources !== undefined) {
        entries.set("Resources", remapRefs(existing.inheritedResources, idMap))
      }
      if (existing.rotation !== 0) {
        entries.set("Rotate", existing.rotation)
      } else {
        entries.delete("Rotate")
      }
      if (existing.cropBox !== undefined) {
        entries.set("CropBox", pdfArray(cropBoxToPdfRect(existing.cropBox)))
      }
      if (existing.stamps !== undefined && existing.stamps.length > 0) {
        const existingRes = resolveObj(state.objects, entries.get("Resources"))
        const resEntries = new Map<string, PdfValue>(isDict(existingRes) ? existingRes.entries : [])
        const existingFont = resolveObj(state.objects, resEntries.get("Font"))
        const fontMap = new Map<string, PdfValue>(isDict(existingFont) ? existingFont.entries : [])
        const existingGs = resolveObj(state.objects, resEntries.get("ExtGState"))
        const gsMap = new Map<string, PdfValue>(isDict(existingGs) ? existingGs.entries : [])

        let fontPrefix = "EoF_"
        while (Arr.some(standardFonts, ([k]) => fontMap.has(`${fontPrefix}${k}`))) {
          fontPrefix = `_${fontPrefix}`
        }
        let gsPrefix = "EoGS"
        while (Arr.some([...gsMap.keys()], (k) => Str.startsWith(gsPrefix)(k))) {
          gsPrefix = `_${gsPrefix}`
        }

        const stampFonts = new Set<FontKey>()
        const stampGs = new Map<string, number>()
        const stampOps = renderStamps(
          state,
          existing.stamps,
          existing.width,
          existing.height,
          stampFonts,
          stampGs,
          (fk) => `${fontPrefix}${fk}`,
          gsPrefix
        )
        if (stampOps.length > 0) {
          const qId = alloc(state, pdfStream([], utf8Encode("q\n")))
          const QId = alloc(state, pdfStream([], utf8Encode("\nQ\n")))
          const overlayCompressed = yield* deflateZlib(utf8Encode(Arr.join(stampOps, "\n")))
          const overlayId = alloc(state, pdfStream([["Filter", pdfName("FlateDecode")]], overlayCompressed))
          const prevContents = entries.get("Contents")
          const resolvedContents = resolveObj(state.objects, prevContents)
          const prevList: Array<PdfValue> = prevContents === undefined
            ? []
            : isArray(resolvedContents)
            ? [...resolvedContents.items]
            : [prevContents]
          entries.set("Contents", pdfArray([pdfRef(qId), ...prevList, pdfRef(QId), pdfRef(overlayId)]))

          if (stampFonts.size > 0) {
            for (const fk of stampFonts) {
              fontMap.set(`${fontPrefix}${fk}`, pdfRef(ensureFont(state, fk)))
            }
            resEntries.set("Font", { _tag: "Dict", entries: fontMap })
          }
          if (stampGs.size > 0) {
            for (const [n, id] of stampGs) gsMap.set(n, pdfRef(id))
            resEntries.set("ExtGState", { _tag: "Dict", entries: gsMap })
          }
          entries.set("Resources", { _tag: "Dict", entries: resEntries })
        }
      }
      state.objects.set(newPageId, { _tag: "Dict", entries })
    }
    return newPageId
  })

const buildOutlines = (
  state: EncoderState,
  items: ReadonlyArray<OutlineItem>,
  pageIds: ReadonlyArray<number>
): number | undefined => {
  if (items.length === 0 || pageIds.length === 0) return undefined
  const rootId = state.nextId++
  interface LevelFrame {
    readonly nodes: ReadonlyArray<OutlineItem>
    readonly ids: ReadonlyArray<number>
    readonly parentId: number
    index: number
    totalCount: number
    readonly subCounts: Array<number>
    readonly subFirsts: Array<number | undefined>
    readonly subLasts: Array<number | undefined>
  }
  const makeFrame = (nodes: ReadonlyArray<OutlineItem>, parentId: number): LevelFrame => ({
    nodes,
    ids: Arr.map(nodes, () => state.nextId++),
    parentId,
    index: 0,
    totalCount: 0,
    subCounts: Arr.map(nodes, () => 0),
    subFirsts: Arr.map(nodes, () => undefined),
    subLasts: Arr.map(nodes, () => undefined)
  })
  const rootFrame = makeFrame(items, rootId)
  const stack: Array<LevelFrame> = [rootFrame]
  while (stack.length > 0) {
    const frame = stack[stack.length - 1]!
    if (frame.index < frame.nodes.length) {
      const i = frame.index++
      const item = frame.nodes[i]!
      const id = frame.ids[i]!
      if (item.children !== undefined && item.children.length > 0) {
        const childFrame = makeFrame(item.children, id)
        frame.subFirsts[i] = childFrame.ids[0]
        frame.subLasts[i] = childFrame.ids[childFrame.ids.length - 1]
        stack.push(childFrame)
      }
      continue
    }
    stack.pop()
    let totalCount = 0
    for (let i = 0; i < frame.nodes.length; i++) {
      const item = frame.nodes[i]!
      const id = frame.ids[i]!
      const targetPage = pageIds[Num.clamp(item.page, { minimum: 0, maximum: pageIds.length - 1 })]!
      const subCount = frame.subCounts[i]!
      const subFirst = frame.subFirsts[i]
      const subLast = frame.subLasts[i]
      totalCount += 1 + subCount
      const entries: Array<readonly [string, PdfValue]> = [
        ["Title", pdfTextString(item.title)],
        ["Parent", pdfRef(frame.parentId)],
        ["Dest", pdfArray([pdfRef(targetPage), pdfName("Fit")])],
        ...(i > 0 ? [["Prev", pdfRef(frame.ids[i - 1]!)] as const] : []),
        ...(i + 1 < frame.nodes.length ? [["Next", pdfRef(frame.ids[i + 1]!)] as const] : []),
        ...(subFirst === undefined || subLast === undefined
          ? []
          : [
            ["First", pdfRef(subFirst)] as const,
            ["Last", pdfRef(subLast)] as const,
            ["Count", subCount] as const
          ])
      ]
      state.objects.set(id, pdfDict(entries))
    }
    frame.totalCount = totalCount
    if (stack.length > 0) {
      const parent = stack[stack.length - 1]!
      parent.subCounts[parent.index - 1] = totalCount
    }
  }
  state.objects.set(
    rootId,
    pdfDict([
      ["Type", pdfName("Outlines")],
      ["First", pdfRef(rootFrame.ids[0]!)],
      ["Last", pdfRef(rootFrame.ids[rootFrame.ids.length - 1]!)],
      ["Count", rootFrame.totalCount]
    ])
  )
  return rootId
}

const sanitizeSourceGraphForRetainedPages = (
  srcObjects: ReadonlyMap<number, PdfValue>,
  retainedPageIds: ReadonlySet<number>,
  srcRootId?: number
): {
  readonly objects: ReadonlyMap<number, PdfValue>
  readonly droppedPageIds: ReadonlySet<number>
  readonly droppedWidgetIds: ReadonlySet<number>
  readonly prunedAcroForm: PdfValue | undefined
} => {
  const droppedPageIds = new Set<number>()
  for (const [id, val] of srcObjects) {
    if (isDict(val)) {
      const typeVal = val.entries.get("Type")
      if (isName(typeVal) && typeVal.value === "Page" && !retainedPageIds.has(id)) {
        droppedPageIds.add(id)
      }
    }
  }
  const catalogId = srcRootId ?? (() => {
    for (const [id, val] of srcObjects) {
      if (isDict(val)) {
        const typeVal = val.entries.get("Type")
        if (isName(typeVal) && typeVal.value === "Catalog") return id
      }
    }
    return undefined
  })()
  const rawCatalog = catalogId === undefined ? undefined : srcObjects.get(catalogId)
  const rawAcroForm = isDict(rawCatalog) ? rawCatalog.entries.get("AcroForm") : undefined
  if (droppedPageIds.size === 0) {
    return { objects: srcObjects, droppedPageIds, droppedWidgetIds: new Set(), prunedAcroForm: rawAcroForm }
  }

  const retainedAnnotIds = new Set<number>()
  for (const pageId of retainedPageIds) {
    const pageObj = srcObjects.get(pageId)
    if (!isDict(pageObj)) continue
    const annots = resolveObj(srcObjects, pageObj.entries.get("Annots"))
    if (isArray(annots)) {
      for (const a of annots.items) {
        if (isRef(a)) retainedAnnotIds.add(a.id)
      }
    }
  }

  const droppedWidgetIds = new Set<number>()
  for (const pageId of droppedPageIds) {
    const pageObj = srcObjects.get(pageId)
    if (!isDict(pageObj)) continue
    const annots = resolveObj(srcObjects, pageObj.entries.get("Annots"))
    if (isArray(annots)) {
      for (const a of annots.items) {
        if (isRef(a) && !retainedAnnotIds.has(a.id)) droppedWidgetIds.add(a.id)
      }
    }
  }
  for (const [id, val] of srcObjects) {
    if (isDict(val)) {
      const pVal = val.entries.get("P")
      if (isRef(pVal) && droppedPageIds.has(pVal.id)) {
        droppedWidgetIds.add(id)
      }
    }
  }

  const isDroppedWidget = (val: PdfValue): boolean => {
    if (isRef(val)) return droppedWidgetIds.has(val.id)
    if (isDict(val)) {
      const pVal = val.entries.get("P")
      return isRef(pVal) && droppedPageIds.has(pVal.id)
    }
    return false
  }

  const stripDroppedRefs = (val: PdfValue): PdfValue => {
    if (val === null || typeof val !== "object") return val
    switch (val._tag) {
      case "Ref":
        return droppedPageIds.has(val.id) ? null : val
      case "Array":
        return pdfArray(Arr.map(val.items, stripDroppedRefs))
      case "Dict": {
        const nextEntries = new Map<string, PdfValue>()
        for (const [k, v] of val.entries) {
          if (k === "P" && isRef(v) && droppedPageIds.has(v.id)) continue
          if (k === "Dest") {
            if (isRef(v) && droppedPageIds.has(v.id)) continue
            if (isArray(v) && isRef(v.items[0]) && droppedPageIds.has(v.items[0].id)) continue
          }
          if (k === "Kids" && isArray(v)) {
            const kept = Arr.filter(v.items, (kid) => !isDroppedWidget(kid))
            nextEntries.set(k, pdfArray(Arr.map(kept, stripDroppedRefs)))
            continue
          }
          nextEntries.set(k, stripDroppedRefs(v))
        }
        return { _tag: "Dict", entries: nextEntries }
      }
      case "Stream": {
        const nextDict = stripDroppedRefs(val.dict)
        return isDict(nextDict) ? { _tag: "Stream", dict: nextDict, data: val.data } : val
      }
      default:
        return val
    }
  }

  const sanitized = new Map<number, PdfValue>()
  for (const [id, val] of srcObjects) {
    if (droppedPageIds.has(id) || droppedWidgetIds.has(id)) continue
    sanitized.set(id, stripDroppedRefs(val))
  }

  // Prune any AcroForm field containers whose widgets/children all disappeared BEFORE importing any pages
  // so surviving sibling widgets cannot pull removed child field values (/V) via /Parent -> /Kids
  const prunedFieldIds = new Set<number>()
  let changed = true
  while (changed) {
    changed = false
    for (const [id, val] of sanitized) {
      if (!isDict(val)) continue
      const typeVal = val.entries.get("Type")
      if (isName(typeVal) && (typeVal.value === "Pages" || typeVal.value === "Catalog")) continue
      const orig = srcObjects.get(id)
      const origKids = isDict(orig) ? resolveObj(srcObjects, orig.entries.get("Kids")) : undefined
      if (!isArray(origKids) || origKids.items.length === 0) continue
      const curKids = val.entries.get("Kids")
      if (!isArray(curKids)) continue
      const filteredKids = Arr.filter(curKids.items, (kid) => !(isRef(kid) && prunedFieldIds.has(kid.id)))
      if (filteredKids.length === 0) {
        prunedFieldIds.add(id)
        sanitized.delete(id)
        changed = true
      } else if (filteredKids.length !== curKids.items.length) {
        const nextEntries = new Map(val.entries)
        nextEntries.set("Kids", pdfArray(filteredKids))
        sanitized.set(id, { _tag: "Dict", entries: nextEntries })
        changed = true
      }
    }
  }

  const allDroppedWidgetsAndFields = new Set<number>([...droppedWidgetIds, ...prunedFieldIds])
  const sanitizedCatalog = catalogId === undefined ? undefined : sanitized.get(catalogId)
  const sanitizedAcroRef = isDict(sanitizedCatalog) ? sanitizedCatalog.entries.get("AcroForm") : undefined
  const prunedAcroForm = sanitizedAcroRef === undefined
    ? undefined
    : pruneAcroFormFields(sanitized, sanitizedAcroRef, droppedPageIds, allDroppedWidgetsAndFields)
  return { objects: sanitized, droppedPageIds, droppedWidgetIds: allDroppedWidgetsAndFields, prunedAcroForm }
}

const pruneAcroFormFields = (
  objects: Map<number, PdfValue>,
  acroRef: PdfValue,
  droppedPageIds: ReadonlySet<number>,
  droppedWidgetIds: ReadonlySet<number>
): PdfValue | undefined => {
  const isDroppedWidget = (val: PdfValue): boolean => {
    if (isRef(val)) return droppedWidgetIds.has(val.id)
    if (isDict(val)) {
      const pVal = val.entries.get("P")
      return isRef(pVal) && droppedPageIds.has(pVal.id)
    }
    return false
  }
  const visitedPrune = new Set<number>()
  const pruneNode = (refVal: PdfValue, depth = 0): PdfValue | undefined => {
    if (isDroppedWidget(refVal)) return undefined
    if (depth > 64) return refVal
    if (isRef(refVal)) {
      if (visitedPrune.has(refVal.id)) return undefined
      visitedPrune.add(refVal.id)
    }
    const dict = resolveObj(objects, refVal)
    if (!isDict(dict)) return undefined
    const kidsVal = resolveObj(objects, dict.entries.get("Kids"))
    if (isArray(kidsVal)) {
      const prunedKids: Array<PdfValue> = []
      for (const kid of kidsVal.items) {
        const kept = pruneNode(kid, depth + 1)
        if (kept !== undefined) prunedKids.push(kept)
      }
      if (prunedKids.length === 0) {
        if (isRef(refVal)) objects.delete(refVal.id)
        return undefined
      }
      const entries = new Map(dict.entries)
      entries.set("Kids", pdfArray(prunedKids))
      const updated: PdfDict = { _tag: "Dict", entries }
      if (isRef(refVal)) {
        objects.set(refVal.id, updated)
        return refVal
      }
      return updated
    }
    return refVal
  }

  const acroDict = resolveObj(objects, acroRef)
  if (!isDict(acroDict)) return undefined
  const fieldsVal = resolveObj(objects, acroDict.entries.get("Fields"))
  if (!isArray(fieldsVal)) return acroRef
  const keptFields: Array<PdfValue> = []
  for (const f of fieldsVal.items) {
    const kept = pruneNode(f)
    if (kept !== undefined) keptFields.push(kept)
  }
  if (keptFields.length === 0) return undefined
  const nextAcroEntries = new Map(acroDict.entries)
  nextAcroEntries.set("Fields", pdfArray(keptFields))
  const updatedAcro: PdfDict = { _tag: "Dict", entries: nextAcroEntries }
  if (isRef(acroRef)) {
    objects.set(acroRef.id, updatedAcro)
    return acroRef
  }
  return updatedAcro
}

/**
 * Serializes a PDF document to bytes.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode: (self: Document) => Effect.Effect<Uint8Array, OfficeError> = Effect.fn("Pdf.encode")(
  function*(self: Document) {
    const state: EncoderState = {
      nextId: 3, // 1 = Catalog, 2 = Pages
      objects: new Map(),
      fontIds: new Map(),
      customFonts: new Map(),
      imageCache: [],
      extGStates: new Map(),
      pendingInternalLinks: [],
      tablePaddingBudget: { remaining: 500_000 }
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
    // Pre-compute retained pages per source object graph so removed pages can never leak via /P, /Dest, or AcroForm
    const retainedBySource = new Map<ReadonlyMap<number, PdfValue>, Set<number>>()
    for (const item of self.items) {
      if (item._tag === "Existing") {
        let set = retainedBySource.get(item.objects)
        if (set === undefined) {
          set = new Set<number>()
          retainedBySource.set(item.objects, set)
        }
        set.add(item.pageId)
      }
    }
    const sourceCatalogs = catalogsOf(self)
    const sourceRootByObjects = new Map(Arr.map(sourceCatalogs, (c) => [c.objects, c.rootId] as const))
    const sanitizedBySource = new Map<
      ReadonlyMap<number, PdfValue>,
      {
        readonly objects: ReadonlyMap<number, PdfValue>
        readonly droppedPageIds: ReadonlySet<number>
        readonly droppedWidgetIds: ReadonlySet<number>
        readonly prunedAcroForm: PdfValue | undefined
      }
    >()
    const getSanitized = (src: ReadonlyMap<number, PdfValue>) => {
      let cached = sanitizedBySource.get(src)
      if (cached === undefined) {
        const rootId = sourceRootByObjects.get(src)
        cached = sanitizeSourceGraphForRetainedPages(src, retainedBySource.get(src) ?? new Set(), rootId)
        sanitizedBySource.set(src, cached)
      }
      return cached
    }

    // Pre-allocate destination IDs for every retained page per source so forward links (/Dest, /GoTo) remap cleanly
    const sharedMaps = new Map<ReadonlyMap<number, PdfValue>, Map<number, number>>()
    for (const [src, retainedPages] of retainedBySource) {
      const m = new Map<number, number>()
      for (const oldPageId of Arr.sort(Arr.fromIterable(retainedPages), Num.Order)) {
        m.set(oldPageId, state.nextId++)
      }
      sharedMaps.set(src, m)
    }

    const pageUseCount = new Map<ReadonlyMap<number, PdfValue>, Map<number, number>>()
    for (const item of self.items) {
      if (item._tag === "Existing") {
        const sanitized = getSanitized(item.objects)
        let sourceCounts = pageUseCount.get(item.objects)
        if (sourceCounts === undefined) {
          sourceCounts = new Map<number, number>()
          pageUseCount.set(item.objects, sourceCounts)
        }
        const seenCount = sourceCounts.get(item.pageId) ?? 0
        sourceCounts.set(item.pageId, seenCount + 1)
        const sourceShared = sharedMaps.get(item.objects)!
        let idMapForPage: Map<number, number>
        if (seenCount === 0) {
          idMapForPage = sourceShared
        } else {
          // Seed duplicate page with retained page mappings (excluding itself) so cross-page links stay valid
          idMapForPage = new Map<number, number>()
          const retainedPages = retainedBySource.get(item.objects)!
          for (const pid of retainedPages) {
            if (pid !== item.pageId) idMapForPage.set(pid, sourceShared.get(pid)!)
          }
        }
        const sanitizedItem: ExistingPageData = sanitized.objects === item.objects
          ? item
          : { ...item, objects: sanitized.objects }
        const importedId = yield* importExistingPage(state, sanitizedItem, pagesId, idMapForPage)
        pageIds.push(importedId)
      } else {
        const renderedId = yield* renderNewPage(state, item, pagesId)
        pageIds.push(renderedId)
      }
    }
    for (const pending of state.pendingInternalLinks) {
      const annot = state.objects.get(pending.annotId)
      if (isDict(annot) && pageIds.length > 0) {
        const target = pageIds[Num.clamp(pending.targetPage, { minimum: 0, maximum: pageIds.length - 1 })]!
        const entries = new Map(annot.entries)
        entries.set("Dest", pdfArray([pdfRef(target), pdfName("Fit")]))
        state.objects.set(pending.annotId, { _tag: "Dict", entries })
      }
    }
    for (const custom of state.customFonts.values()) {
      if (custom.usedGlyphs.size > 0) {
        yield* finalizeCustomFont(state, custom)
      }
    }

    const outlinesId = buildOutlines(state, self.outlines, pageIds)

    let acroFormVal: PdfValue | undefined
    const importedAcroForms: Array<PdfValue> = []
    for (const { objects: srcObjects } of sourceCatalogs) {
      if (!retainedBySource.has(srcObjects)) continue
      const sanitized = getSanitized(srcObjects)
      const prunedAcroRef = sanitized.prunedAcroForm
      if (prunedAcroRef === undefined) continue
      const idMap = sharedMaps.get(srcObjects) ?? new Map<number, number>()
      let reachable: ReadonlySet<number>
      if (isRef(prunedAcroRef)) {
        reachable = collectReachable(sanitized.objects, [prunedAcroRef.id])
      } else {
        const tmpObjects = new Map(sanitized.objects)
        tmpObjects.set(-1, prunedAcroRef)
        const all = collectReachable(tmpObjects, [-1])
        const filtered = new Set<number>()
        for (const id of all) {
          if (id !== -1) filtered.add(id)
        }
        reachable = filtered
      }
      const toCopy: Array<number> = []
      for (const oldId of Arr.sort(Arr.fromIterable(reachable), Num.Order)) {
        if (!idMap.has(oldId)) {
          idMap.set(oldId, state.nextId++)
          toCopy.push(oldId)
        } else if (!state.objects.has(idMap.get(oldId)!)) {
          toCopy.push(oldId)
        }
      }
      for (const oldId of toCopy) {
        const raw = sanitized.objects.get(oldId)
        if (raw !== undefined) state.objects.set(idMap.get(oldId)!, remapRefs(raw, idMap))
      }
      importedAcroForms.push(remapRefs(prunedAcroRef, idMap))
    }
    if (importedAcroForms.length === 1) {
      acroFormVal = importedAcroForms[0]
    } else if (importedAcroForms.length > 1) {
      const mergedFields: Array<PdfValue> = []
      const mergedDrFonts = new Map<string, PdfValue>()
      const rewriteDaFonts = (da: string, renames: ReadonlyMap<string, string>): string => {
        if (renames.size === 0) return da
        const re = /\/([^\s/<>()[\]{}%]+)(\s+[-+]?(?:\d+\.?\d*|\.\d+)\s+Tf\b)/g
        let out = ""
        let last = 0
        for (let m = re.exec(da); m !== null; m = re.exec(da)) {
          out += Str.slice(last, m.index)(da)
          const next = renames.get(m[1]!)
          out += next === undefined ? m[0] : `/${next}${m[2]!}`
          last = m.index + m[0].length
        }
        return out + Str.slice(last)(da)
      }
      let needAppearances = false
      let defaultDa: PdfValue | undefined
      for (const formVal of importedAcroForms) {
        const formDict = resolveObj(state.objects, formVal)
        if (!isDict(formDict)) continue
        const fontRenameMap = new Map<string, string>()
        const dr = resolveObj(state.objects, formDict.entries.get("DR"))
        const drFont = isDict(dr) ? resolveObj(state.objects, dr.entries.get("Font")) : undefined
        if (isDict(drFont)) {
          for (const [k, v] of drFont.entries) {
            if (!mergedDrFonts.has(k)) {
              mergedDrFonts.set(k, v)
            } else {
              let suffix = 2
              let candidate = `${k}_${suffix}`
              while (mergedDrFonts.has(candidate) || drFont.entries.has(candidate)) {
                suffix++
                candidate = `${k}_${suffix}`
              }
              mergedDrFonts.set(candidate, v)
              fontRenameMap.set(k, candidate)
            }
          }
        }
        const rawFormDa = resolveObj(state.objects, formDict.entries.get("DA"))
        const formDaStr = isString(rawFormDa) ? rewriteDaFonts(decodePdfString(rawFormDa), fontRenameMap) : undefined
        const formQVal = formDict.entries.get("Q")
        if (formDict.entries.get("NeedAppearances") === true) needAppearances = true
        if (defaultDa === undefined && formDaStr !== undefined) defaultDa = pdfTextString(formDaStr)
        const fArr = resolveObj(state.objects, formDict.entries.get("Fields"))
        if (isArray(fArr)) {
          const needsFieldUpdate = fontRenameMap.size > 0 || formDaStr !== undefined || formQVal !== undefined
          const visitedFieldIds = new Set<number>()
          const updateSubtree = (rootFieldVal: PdfValue): PdfValue => {
            if (!needsFieldUpdate) return rootFieldVal
            interface FieldFrame {
              readonly val: PdfValue
              readonly isRoot: boolean
              readonly targetId: number | undefined
              readonly dict: PdfDict
              readonly kids: ReadonlyArray<PdfValue> | undefined
              kidIndex: number
              readonly nextKids: Array<PdfValue>
              kidsChanged: boolean
            }
            const makeFrame = (val: PdfValue, isRoot: boolean): FieldFrame | undefined => {
              const targetId = isRef(val) ? val.id : undefined
              if (targetId !== undefined) {
                if (visitedFieldIds.has(targetId)) return undefined
                visitedFieldIds.add(targetId)
              }
              const dict = resolveObj(state.objects, val)
              if (!isDict(dict)) return undefined
              const kidsVal = resolveObj(state.objects, dict.entries.get("Kids"))
              return {
                val,
                isRoot,
                targetId,
                dict,
                kids: isArray(kidsVal) ? kidsVal.items : undefined,
                kidIndex: 0,
                nextKids: [],
                kidsChanged: false
              }
            }
            const rootFrame = makeFrame(rootFieldVal, true)
            if (rootFrame === undefined) return rootFieldVal
            const stack: Array<FieldFrame> = [rootFrame]
            let result: PdfValue = rootFieldVal
            while (stack.length > 0) {
              const frame = stack[stack.length - 1]!
              if (frame.kids !== undefined && frame.kidIndex < frame.kids.length) {
                const kid = frame.kids[frame.kidIndex++]!
                const childFrame = makeFrame(kid, false)
                if (childFrame === undefined) {
                  frame.nextKids.push(kid)
                } else {
                  stack.push(childFrame)
                }
                continue
              }
              stack.pop()
              let changed = frame.kidsChanged
              const nextEntries = new Map(frame.dict.entries)
              const ownDa = resolveObj(state.objects, frame.dict.entries.get("DA"))
              if (isString(ownDa) && fontRenameMap.size > 0) {
                const origDa = decodePdfString(ownDa)
                const nextDa = rewriteDaFonts(origDa, fontRenameMap)
                if (nextDa !== origDa) {
                  nextEntries.set("DA", pdfTextString(nextDa))
                  changed = true
                }
              } else if (frame.isRoot && ownDa === undefined && formDaStr !== undefined) {
                nextEntries.set("DA", pdfTextString(formDaStr))
                changed = true
              }
              if (frame.isRoot && !frame.dict.entries.has("Q") && formQVal !== undefined) {
                nextEntries.set("Q", formQVal)
                changed = true
              }
              if (frame.kidsChanged) {
                nextEntries.set("Kids", pdfArray(frame.nextKids))
              }
              let updatedVal: PdfValue = frame.val
              if (changed) {
                const updatedDict: PdfDict = { _tag: "Dict", entries: nextEntries }
                if (frame.targetId !== undefined) {
                  state.objects.set(frame.targetId, updatedDict)
                } else {
                  updatedVal = updatedDict
                }
              }
              if (stack.length > 0) {
                const parent = stack[stack.length - 1]!
                if (updatedVal !== frame.val) parent.kidsChanged = true
                parent.nextKids.push(updatedVal)
              } else {
                result = updatedVal
              }
            }
            return result
          }
          for (const f of fArr.items) mergedFields.push(updateSubtree(f))
        }
        if (isRef(formVal)) state.objects.delete(formVal.id)
      }
      if (mergedFields.length > 0) {
        const entries: Array<readonly [string, PdfValue]> = [
          ["Fields", pdfArray(mergedFields)],
          ...(needAppearances ? [["NeedAppearances", true] as const] : []),
          ...(defaultDa === undefined ? [] : [["DA", defaultDa] as const]),
          ...(mergedDrFonts.size === 0
            ? []
            : [["DR", pdfDict([["Font", { _tag: "Dict", entries: mergedDrFonts }]])] as const])
        ]
        acroFormVal = pdfRef(alloc(state, pdfDict(entries)))
      }
    }

    const catalogEntries: Array<readonly [string, PdfValue]> = [
      ["Type", pdfName("Catalog")],
      ["Pages", pdfRef(pagesId)],
      ...(outlinesId === undefined ? [] : [["Outlines", pdfRef(outlinesId)] as const]),
      ...(acroFormVal === undefined ? [] : [["AcroForm", acroFormVal] as const])
    ]
    state.objects.set(1, pdfDict(catalogEntries))
    state.objects.set(
      pagesId,
      pdfDict([
        ["Type", pdfName("Pages")],
        ["Kids", pdfArray(Arr.map(pageIds, (id) => pdfRef(id)))],
        ["Count", pageIds.length]
      ])
    )
    const info = infoEntries(self.metadata)
    if (info.length === 0) return writePdf(state.objects, 1)
    const infoId = alloc(state, pdfDict(info))
    return writePdf(state.objects, 1, infoId)
  },
  Effect.catchDefect((cause) => Schema.is(OfficeError)(cause) ? Effect.fail(cause) : Effect.die(cause))
)
