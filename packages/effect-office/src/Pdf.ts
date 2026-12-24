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
import type * as Context from "effect/Context"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import { dual } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Order from "effect/Order"
import * as Pipeable from "effect/Pipeable"
import * as Predicate from "effect/Predicate"
import * as Record from "effect/Record"
import * as Schema from "effect/Schema"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import type { Bitmap } from "./Bitmap.ts"
import type { Font, TextOrientation, WritingMode } from "./Font.ts"
import type { Hyphenator } from "./Hyphenation.ts"
import { subsetCff } from "./internal/cffSubset.ts"
import { hasColors } from "./internal/colorGlyphs/colorFont.ts"
import { boundsOf, scaled } from "./internal/colorGlyphs/paint.ts"
import { paintWriter } from "./internal/colorGlyphs/pdfPaint.ts"
import { type Coverage, divideByFont } from "./internal/fontList.ts"
import { middleOf } from "./internal/fontShape.ts"
import { colorsOf, drawableFont, loadFont, sourceBytes, subsetFont } from "./internal/fontSource.ts"
import { inspectImage } from "./internal/images.ts"
import {
  type Corners,
  type Engine as BoxEngine,
  fitContent,
  type LaidBox,
  layout,
  layoutAbsolute,
  limitWidth,
  makeEngine,
  type Measure as BoxMeasure,
  resolveLength,
  type Split as BoxSplit,
  split as splitBox,
  type Turned
} from "./internal/pdfBox.ts"
import {
  builtinEncoding,
  coloredFontSize,
  type EmbeddedFace,
  embeddedFace,
  type Face,
  measureLine,
  showLine,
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
  ReadLimits as PdfReadLimits,
  remapRefs,
  writePdf
} from "./internal/pdfObjects.ts"
import { parseSvgPath, quadratic } from "./internal/pdfPath.ts"
import {
  alignOffset,
  apply,
  fitLines,
  layoutRuns,
  type Line,
  type Matrix,
  minContentWidth,
  multiply,
  rgb,
  type Run,
  type RunStyle,
  transformText,
  writeLine,
  type Writer
} from "./internal/pdfRichText.ts"
import { extractExistingPageText, extractPageGlyphs, interpretPage } from "./internal/pdfText.ts"
import {
  pageBoxes,
  positionText,
  type Rect,
  shownBox,
  shownToUser,
  userUnit,
  viewTransform,
  visibleBox
} from "./internal/pdfTextLayout.ts"
import { type Area, areaMatrix, isVertical, turnBox, turnEdges } from "./internal/pdfVertical.ts"
import { invert } from "./internal/render/geometry.ts"
import type { DrawableFont, FindFont } from "./internal/render/glyphs.ts"
import { hexChannels } from "./internal/render/hex.ts"
import { renderPage as drawPage } from "./internal/render/page.ts"
import { addSoftHyphens } from "./internal/softHyphens.ts"
import { utf8Encode } from "./internal/text.ts"
import { buildToUnicodeCmap, fontError, tableOf } from "./internal/ttf.ts"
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
export interface ParagraphOptions extends TextStyle {
  /**
   * Left out, lines go to the side they are read from: the left, or the right for text from
   * right to left. `"justify"` stretches the spaces of each wrapped line to fill the width,
   * and the last line goes to that side.
   */
  readonly align?: "left" | "center" | "right" | "justify" | undefined
  /**
   * Which way the text runs: `"rtl"` for Hebrew and Arabic. Left out, the first letter of
   * each paragraph decides. Words of the other direction inside it run their own way.
   */
  readonly direction?: "ltr" | "rtl" | undefined
  /** Indent of the first line, in points. */
  readonly indent?: number | undefined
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
  readonly text: Content
}

/**
 * A run of text with its own formatting, inside a paragraph, list item, table cell or
 * drawn text.
 *
 * **Details**
 *
 * The run's style overrides the style of the block around it, field by field. `link` makes
 * the run clickable: a URL, or `"#page:N"` for a page of the document, counted from 1.
 * A `RichText.Text` is a span too, so formatted text written for Word or PowerPoint can be
 * reused here.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Span extends TextStyle {
  readonly _tag: "Text"
  readonly text: string
  readonly link?: string | undefined
  /**
   * Shows the number of the page the text is on (`"page"`) or the number of pages
   * (`"pages"`) in place of `text`. Made by `pageNumber` and `pageCount`.
   */
  readonly field?: "page" | "pages" | undefined
}

/**
 * The text of a paragraph, list item, table cell or drawn text: plain text, a span, or
 * several of them in a row.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type Content = string | Span | ReadonlyArray<string | Span>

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
  readonly items: ReadonlyArray<Content>
  readonly start?: number | undefined
  /** Which way the items run, `"rtl"` with their bullets on the right; left out, the first letter of each decides. */
  readonly direction?: "ltr" | "rtl" | undefined
}

/**
 * A PDF table cell with its own style, or one that spans several columns or rows.
 *
 * **Details**
 *
 * As in HTML, a row leaves out the cells that a cell above or before it spans: each cell
 * goes in the first free column of its row. A `rowSpan` that reaches past the end of the
 * table stops there. When a cell needs more height than the rows it spans, those rows grow
 * in proportion. `valign` places the text in a cell taller than it, at the top unless set.
 *
 * `blocks` are shown in place of `text`: several paragraphs, lists, images, drawings, boxes
 * or other tables. Their text takes the style of the cell where it has none of its own.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface TableCell extends TextStyle {
  readonly _tag: "TableCell"
  readonly text: Content
  readonly blocks?: ReadonlyArray<Block> | undefined
  readonly colSpan?: number | undefined
  readonly rowSpan?: number | undefined
  readonly fill?: string | undefined
  readonly align?: "left" | "center" | "right" | "justify" | undefined
  readonly valign?: "top" | "middle" | "bottom" | undefined
  /** Which way the text runs; left out, as the table does, or else as the first letter of the text says. */
  readonly direction?: "ltr" | "rtl" | undefined
}

/**
 * A table block.
 *
 * **Details**
 *
 * `header` is how many rows at the top are headers, `true` for one. Rows that a header
 * cell spans are headers too. Headers use `headerFill` and `headerColor`, and repeat on
 * each page the table goes on to.
 *
 * `Pdf.flow` keeps rows joined by a `rowSpan` on one page when they fit on one. Otherwise
 * it breaks between them, and the text of a cell that spans the break carries on after it.
 * A row too tall for a page is broken the same way.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Table {
  readonly _tag: "Table"
  readonly rows: ReadonlyArray<ReadonlyArray<Content | TableCell>>
  readonly header?: boolean | number | undefined
  readonly headerFill?: string | undefined
  readonly headerColor?: string | undefined
  readonly stripeFill?: string | undefined
  readonly borderColor?: string | undefined
  readonly widths?: ReadonlyArray<number> | undefined
  /** Which way the table is read: `"rtl"` puts the first column on the right, and its cells run that way too. */
  readonly direction?: "ltr" | "rtl" | undefined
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
 * A gradient fill: linear between two points, or radial between two circles.
 *
 * **Details**
 *
 * Coordinates are in the space of the shape it fills. Each stop places a hex RGB color at
 * an offset from 0 (the start point or inner circle) to 1 (the end point or outer circle).
 * Past the ends, the end colors carry on. A radial gradient's inner circle is at `fx`,
 * `fy` with radius `fr` (the center and 0 when left out).
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type Gradient =
  | {
    readonly type: "linear"
    readonly x1: number
    readonly y1: number
    readonly x2: number
    readonly y2: number
    readonly stops: ReadonlyArray<{ readonly offset: number; readonly color: string }>
  }
  | {
    readonly type: "radial"
    readonly cx: number
    readonly cy: number
    readonly r: number
    readonly fx?: number | undefined
    readonly fy?: number | undefined
    readonly fr?: number | undefined
    readonly stops: ReadonlyArray<{ readonly offset: number; readonly color: string }>
  }

/**
 * How a drawn shape is filled and outlined.
 *
 * **Details**
 *
 * `fill` is a hex RGB color or a `Gradient`; `stroke` is a hex RGB color. A shape with
 * neither is not drawn. `lineWidth` (1 when left out), `dash` (lengths of dashes and gaps),
 * `lineCap`, `lineJoin` and `miterLimit` shape the outline. `fillRule` decides which parts
 * of a path that crosses itself are inside, as in SVG. `opacity` applies to both fill and
 * outline; `fillOpacity` and `strokeOpacity` set them apart.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface ShapeStyle {
  readonly fill?: string | Gradient | undefined
  readonly stroke?: string | undefined
  readonly lineWidth?: number | undefined
  readonly dash?: ReadonlyArray<number> | undefined
  readonly lineCap?: "butt" | "round" | "square" | undefined
  readonly lineJoin?: "miter" | "round" | "bevel" | undefined
  readonly miterLimit?: number | undefined
  readonly fillRule?: "nonzero" | "evenodd" | undefined
  readonly opacity?: number | undefined
  readonly fillOpacity?: number | undefined
  readonly strokeOpacity?: number | undefined
}

/**
 * One segment of a `path` drawing operation: move, line, cubic or quadratic curve, or close.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type PathSegment =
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
  | { readonly cmd: "Q"; readonly x1: number; readonly y1: number; readonly x: number; readonly y: number }
  | { readonly cmd: "Z" }

/**
 * One step of a `group` transform: move, turn (in degrees, about `origin`), scale (about
 * `origin`), or an affine matrix `[a, b, c, d, e, f]` as PDF and SVG write it.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type Transform =
  | { readonly translate: readonly [number, number] }
  | { readonly rotate: number; readonly origin?: readonly [number, number] | undefined }
  | { readonly scale: number | readonly [number, number]; readonly origin?: readonly [number, number] | undefined }
  | { readonly matrix: readonly [number, number, number, number, number, number] }

/**
 * A shape that a `group` clips its drawing to.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type ClipShape = Extract<DrawOp, { readonly op: "rect" | "circle" | "ellipse" | "polygon" | "path" }>

/**
 * A single vector drawing primitive inside a `Drawing` block or `Stamp`.
 *
 * **Details**
 *
 * Coordinates are in points, local to the drawing box, with the origin at its bottom left
 * and y growing up, unless the drawing's `origin` is `"top-left"`. In a stamp they are
 * page coordinates, from the bottom left.
 *
 * - `rect` (with corner `radius`), `circle`, `ellipse`, `polygon` (closed) and `path` are
 *   shapes, styled with `ShapeStyle`. A path is `segments`, or SVG path data in `d` (all
 *   SVG commands, including arcs).
 * - `line` is a straight stroke.
 * - `text` draws one line of text whose baseline starts at `x`, `y` (or ends there, or is
 *   centered on it, with `align`), turned by `rotate` degrees. Text from right to left is
 *   placed the same way: `x` is its left end unless `align` says otherwise.
 * - `textBox` wraps text inside the box at `x`, `y`, `width`, `height`. Text that does not
 *   fit shows past the box unless `overflow` is `"clip"` (lines that don't fit are left
 *   out) or `"ellipsis"` (as `"clip"`, ending the last line with "…").
 * - With a vertical `writingMode`, `text` starts at `x`, `y` and goes down with its middle on
 *   `x` (or ends there, or is centered on it, with `align`). In a `textBox`, `align` then
 *   places lines between the top (`"left"`) and the bottom (`"right"`), and `valign` places
 *   them between the side the first line is on (`"top"`) and the other (`"bottom"`).
 * - `image` draws a PNG or JPEG in a box: stretched to it (`"fill"`), inside it keeping its
 *   shape (`"contain"`, the default), or covering it and cropped (`"cover"`).
 * - `link` makes an area clickable: a URL, or `"#page:N"` for a page of the document.
 * - `group` draws its operations transformed by `transform` (applied in order, as SVG's
 *   `transform` attribute) and clipped to `clip`.
 *
 * Angles turn from the x axis toward the y axis: counterclockwise from the bottom-left
 * origin, clockwise from the top-left one, as in SVG.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type DrawOp =
  | ({
    readonly op: "rect"
    readonly x: number
    readonly y: number
    readonly width: number
    readonly height: number
    readonly radius?: number | undefined
  } & ShapeStyle)
  | ({ readonly op: "circle"; readonly cx: number; readonly cy: number; readonly r: number } & ShapeStyle)
  | ({
    readonly op: "ellipse"
    readonly cx: number
    readonly cy: number
    readonly rx: number
    readonly ry: number
  } & ShapeStyle)
  | ({ readonly op: "polygon"; readonly points: ReadonlyArray<readonly [number, number]> } & ShapeStyle)
  | ({
    readonly op: "path"
    readonly segments?: ReadonlyArray<PathSegment> | undefined
    readonly d?: string | undefined
  } & ShapeStyle)
  | {
    readonly op: "line"
    readonly x1: number
    readonly y1: number
    readonly x2: number
    readonly y2: number
    readonly stroke: string
    readonly lineWidth?: number | undefined
    readonly dash?: ReadonlyArray<number> | undefined
    readonly lineCap?: "butt" | "round" | "square" | undefined
    readonly opacity?: number | undefined
  }
  | ({
    readonly op: "text"
    readonly text: Content
    readonly x: number
    readonly y: number
    readonly align?: "left" | "center" | "right" | undefined
    readonly rotate?: number | undefined
    /** The line height as a multiple of the size, for text with newlines; 1.35 when left out. */
    readonly lineHeight?: number | undefined
    /** Which way the text runs; left out, its first letter decides. */
    readonly direction?: "ltr" | "rtl" | undefined
    /** Whether lines run across or down the page; across when left out. */
    readonly writingMode?: WritingMode | undefined
    readonly opacity?: number | undefined
  } & TextStyle)
  | ({
    readonly op: "textBox"
    readonly text: Content
    readonly x: number
    readonly y: number
    readonly width: number
    readonly height: number
    readonly align?: "left" | "center" | "right" | "justify" | undefined
    readonly valign?: "top" | "middle" | "bottom" | undefined
    /** The line height as a multiple of the size; 1.35 when left out. */
    readonly lineHeight?: number | undefined
    readonly overflow?: "visible" | "clip" | "ellipsis" | undefined
    /** Which way the text runs; left out, its first letter decides. */
    readonly direction?: "ltr" | "rtl" | undefined
    /** Whether lines run across or down the page; across when left out. */
    readonly writingMode?: WritingMode | undefined
    readonly opacity?: number | undefined
  } & TextStyle)
  | {
    readonly op: "image"
    readonly bytes: Uint8Array
    readonly x: number
    readonly y: number
    readonly width: number
    readonly height: number
    readonly fit?: "fill" | "contain" | "cover" | undefined
    readonly align?: "left" | "center" | "right" | undefined
    readonly valign?: "top" | "middle" | "bottom" | undefined
    readonly opacity?: number | undefined
  }
  | {
    readonly op: "link"
    readonly x: number
    readonly y: number
    readonly width: number
    readonly height: number
    readonly url: string
  }
  | {
    readonly op: "group"
    readonly ops: ReadonlyArray<DrawOp>
    readonly transform?: ReadonlyArray<Transform> | undefined
    readonly clip?: ClipShape | undefined
  }

/**
 * A vector canvas block rendered at the current flow cursor.
 *
 * **Details**
 *
 * With `origin: "top-left"`, operations measure y down from the top of the box, as SVG
 * and pdfkit do; text and images still draw upright.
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
  readonly origin?: "bottom-left" | "top-left" | undefined
  readonly align?: "left" | "center" | "right" | undefined
  readonly spaceAfter?: number | undefined
}

/**
 * A length in points, or a percentage of the parent box's content width (for widths) or
 * height (for heights), written like `"50%"`.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type Length = number | `${number}%`

/**
 * One side of a box's border: its width in points, hex RGB color, and line style
 * (`"solid"` when left out).
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface BorderSide {
  readonly width: number
  readonly color: string
  readonly style?: "solid" | "dashed" | "dotted" | undefined
}

/**
 * A box: blocks laid out in a row or a column, with padding, borders, rounded corners and
 * a background, sized and placed as CSS flexbox does.
 *
 * **Details**
 *
 * Children stack in a column unless `direction` is `"row"`. Along that main axis, `gap`
 * separates them and `justify` places them; across it, `align` (or a child box's
 * `alignSelf`) places them, and `"stretch"`, the default, makes a child box as wide as a
 * column or as tall as its row. In a row, a child starts as wide as its content (or its
 * `width`); leftover space goes to children with `grow`, and when they don't fit, children
 * without a `width` shrink, no narrower than their longest word. With `wrap`, a row breaks
 * onto more lines instead.
 *
 * `width` and `height` include padding and border. A child box with `position` leaves the
 * flow and sits that far inside its parent's padding box (or the page, for a box at the top
 * of a page or flow).
 *
 * In a column, blocks keep their `spaceBefore` and `spaceAfter` from their neighbors, as on
 * a page, but not from the box's edges. In a row they don't apply.
 *
 * In `flow`, a box too tall for the page is split between children, and a row by cutting
 * each of its children at the same depth; the part before the break loses its bottom
 * border and padding, the part after loses its top ones. A box with `keepTogether` moves
 * to the next page instead, if it fits there; one with a `height` or `maxHeight`, or a wrapping column,
 * is never split, and one whose content fits but whose bottom padding doesn't stays whole,
 * its padding running into the margin. `breakBefore` starts a new page. A box with `fixed`, at the top of a
 * flow, repeats on every page from the one it appears on: with `position`, at that place
 * on each page; otherwise at the top of each page, above the content (one that comes after
 * content on a page starts on the next page).
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Box {
  readonly _tag: "Box"
  readonly children: ReadonlyArray<Block>
  /** `"column"` (the default) stacks children; `"row"` puts them side by side. */
  readonly direction?: "row" | "column" | undefined
  /**
   * Lays the box out from the right: a row starts on the right, and so does what `"start"`
   * places. Blocks inside run from right to left too, unless they say otherwise. As the page
   * does when left out.
   */
  readonly rightToLeft?: boolean | undefined
  /**
   * Whether the lines in the box run across the page or down it; as those around it when left
   * out. A box whose lines run another way than those around it stays on one page. If the lines
   * are vertical in it and not around it, `height` is how far down they go. Left out, they are as
   * long as their text, and no longer than the page has room for.
   */
  readonly writingMode?: WritingMode | undefined
  /** How children are placed along the main axis when there is room left. */
  readonly justify?: "start" | "center" | "end" | "space-between" | "space-around" | "space-evenly" | undefined
  /** How children are placed across the main axis; `"stretch"` when left out. */
  readonly align?: "stretch" | "start" | "center" | "end" | undefined
  /** How this box is placed across its parent's main axis, in place of the parent's `align`. */
  readonly alignSelf?: "stretch" | "start" | "center" | "end" | undefined
  /** Breaks a row that doesn't fit onto more lines (or a column of set height into more columns). */
  readonly wrap?: boolean | undefined
  /** Space between children, and between wrapped lines, in points. */
  readonly gap?: number | undefined
  /** Space inside the border, in points: one for every side, or each side. */
  readonly padding?:
    | number
    | {
      readonly top?: number | undefined
      readonly right?: number | undefined
      readonly bottom?: number | undefined
      readonly left?: number | undefined
    }
    | undefined
  /** One border for every side, or each side. */
  readonly border?:
    | BorderSide
    | {
      readonly top?: BorderSide | undefined
      readonly right?: BorderSide | undefined
      readonly bottom?: BorderSide | undefined
      readonly left?: BorderSide | undefined
    }
    | undefined
  /** Corner radius in points: one for every corner, or each corner. */
  readonly radius?:
    | number
    | {
      readonly topLeft?: number | undefined
      readonly topRight?: number | undefined
      readonly bottomRight?: number | undefined
      readonly bottomLeft?: number | undefined
    }
    | undefined
  /** Background color, hex RGB. */
  readonly fill?: string | undefined
  readonly width?: Length | undefined
  readonly height?: Length | undefined
  /** The narrowest the box gets, in points or percent of its parent; wins over `maxWidth`. */
  readonly minWidth?: Length | undefined
  /** The widest the box gets, in points or percent of its parent. */
  readonly maxWidth?: Length | undefined
  /** The shortest the box gets, in points. */
  readonly minHeight?: number | undefined
  /** The tallest the box gets, in points; content past it runs over the edge. */
  readonly maxHeight?: number | undefined
  /** This box's share of the space left over in its parent's main axis; 0 when left out. */
  readonly grow?: number | undefined
  /** How much this box gives up, against its siblings, when they don't fit; 1 when left out. */
  readonly shrink?: number | undefined
  /** Takes the box out of the flow and places it this many points inside its parent. */
  readonly position?:
    | {
      readonly top?: number | undefined
      readonly right?: number | undefined
      readonly bottom?: number | undefined
      readonly left?: number | undefined
    }
    | undefined
  /** At the top of a flow: repeats the box on every page from the one it appears on. */
  readonly fixed?: boolean | undefined
  /** In a flow: moves the box to the next page rather than split it, if it fits there. */
  readonly keepTogether?: boolean | undefined
  /** In a flow: starts the box on a new page. */
  readonly breakBefore?: boolean | undefined
  readonly spaceBefore?: number | undefined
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
 * What `Pdf.stamp` draws over a page.
 *
 * **Details**
 *
 * Coordinates are in points on the page as a viewer shows it, cropped and rotated, from
 * its bottom left. `text` is one line of bold text, for a watermark across the page, and
 * `ops` draws anything else.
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
export type Block = Paragraph | List | Table | Image | Rule | Drawing | Box

/**
 * The space between a page's edges and its content, in points: one for every side, or each
 * side (54 for a side left out).
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type Margin =
  | number
  | {
    readonly top?: number | undefined
    readonly right?: number | undefined
    readonly bottom?: number | undefined
    readonly left?: number | undefined
  }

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
  readonly margin: Margin
  readonly blocks: ReadonlyArray<Block>
  readonly footer?: string | undefined
  readonly writingMode?: WritingMode | undefined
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
  readonly margin?: Margin | undefined
  /** Flows the content down this many columns side by side on each page; 1 when left out. */
  readonly columns?: number | undefined
  /** The space between columns, in points; 18 when left out. */
  readonly columnGap?: number | undefined
  readonly footer?: string | ((page: number, total: number) => string) | undefined
  /**
   * Hyphenates the paragraphs, lists and tables that do not set their own `hyphenate`, but
   * not those made with `title` and `heading`.
   */
  readonly hyphenate?: Hyphenator | undefined
  /** Which way the page is read; see `page`. Columns go from right to left with `"rtl"`. */
  readonly direction?: "ltr" | "rtl" | undefined
  /**
   * Whether lines run across the page or down it; see `page`. The columns of a vertical page are
   * one above the other.
   */
  readonly writingMode?: WritingMode | undefined
}

/** A stamp and the page as it was shown when it was stamped. */
interface PlacedStamp extends StampOptions {
  readonly placement?: { readonly matrix: Matrix; readonly width: number; readonly height: number } | undefined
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
  readonly stamps?: ReadonlyArray<PlacedStamp> | undefined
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
 * **Details**
 *
 * `direction` says which way the page is read, for the blocks that do not say it
 * themselves. With `"rtl"`, text runs and starts from the right, bullets sit on the right,
 * the first column of a table and the first child of a row are on the right, and images and
 * drawings keep to the right. Left out, each paragraph runs as its first letter says, and
 * tables and boxes from left to right.
 *
 * `writingMode` makes lines run down the page, from right to left (`"vertical-rl"`, as in Chinese
 * and Japanese) or from left to right (`"vertical-lr"`, as in Mongolian). Blocks then follow each
 * other in that direction too: what is above and below on other pages is to the sides, the rows of
 * a table stand next to each other, and the children of a `"row"` box are one below the other.
 * `align: "left"` is the top of the page and `"right"` the bottom. Widths and heights, margins and
 * what boxes say of their sides are about the page as it is seen. Images, drawings and the
 * footer stay as they are. Letters need a registered font that has them; `textOrientation` and
 * `combineUpright` say how they stand.
 *
 * **Example** (A vertical page)
 *
 * ```ts import.meta.vitest
 * import { Pdf } from "@jpowersdev/effect-office"
 *
 * const page = Pdf.page([
 *   Pdf.paragraph([
 *     Pdf.span("平成"),
 *     Pdf.span("31", { combineUpright: true }),
 *     Pdf.span("年")
 *   ], { font: "Mincho" })
 * ], { writingMode: "vertical-rl" })
 *
 * page.writingMode // => "vertical-rl"
 * ```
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
    readonly margin?: Margin | undefined
    readonly footer?: string | undefined
    readonly rotation?: number | undefined
    readonly cropBox?: readonly [number, number, number, number] | undefined
    readonly annotations?: ReadonlyArray<LinkAnnotation> | undefined
    readonly direction?: "ltr" | "rtl" | undefined
    readonly writingMode?: WritingMode | undefined
  }
): Page => ({
  _tag: "Page",
  width: options?.width ?? 612,
  height: options?.height ?? 792,
  margin: options?.margin ?? 54,
  blocks: Arr.map(blocks, (block) => withDirection(block, options?.direction)),
  ...(options?.footer === undefined ? {} : { footer: options.footer }),
  ...(options?.writingMode === undefined ? {} : { writingMode: options.writingMode }),
  ...(options?.rotation === undefined ? {} : { rotation: options.rotation }),
  ...(options?.cropBox === undefined ? {} : { cropBox: options.cropBox }),
  ...(options?.annotations === undefined ? {} : { annotations: options.annotations })
})

/**
 * Creates a table cell with its own style (`fill`, `color`, `bold`, `align`, `valign`), or
 * one that spans several columns or rows (`colSpan`, `rowSpan`). It holds text, or blocks.
 *
 * **Example** (A list and a table in cells)
 *
 * ```ts import.meta.vitest
 * import { Pdf } from "@jpowersdev/effect-office"
 *
 * const block = Pdf.table([
 *   ["Checks", Pdf.cell([Pdf.paragraph("Before the shift:"), Pdf.bullets(["Doors", "Carts"])])],
 *   ["Beds", Pdf.cell([Pdf.table([["Open", "12"], ["Closed", "3"]])])]
 * ])
 *
 * block.rows.length // => 2
 * ```
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const cell = (
  content: Content | ReadonlyArray<Block>,
  options?: Omit<TableCell, "_tag" | "text" | "blocks">
): TableCell =>
  isBlocks(content)
    ? { _tag: "TableCell", text: "", blocks: content, ...options }
    : { _tag: "TableCell", text: content, ...options }

const isBlocks = (content: Content | ReadonlyArray<Block>): content is ReadonlyArray<Block> =>
  Arr.isArray(content) &&
  Arr.some(content as ReadonlyArray<string | Span | Block>, (part) => typeof part !== "string" && part._tag !== "Text")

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
  options?: {
    readonly origin?: "bottom-left" | "top-left" | undefined
    readonly align?: "left" | "center" | "right" | undefined
    readonly spaceAfter?: number | undefined
  }
): Drawing => ({
  _tag: "Drawing",
  width,
  height,
  ops,
  ...(options?.origin === undefined ? {} : { origin: options.origin }),
  ...(options?.align === undefined ? {} : { align: options.align }),
  ...(options?.spaceAfter === undefined ? {} : { spaceAfter: options.spaceAfter })
})

/**
 * Flows blocks across as many pages as needed, splitting long paragraphs,
 * lists, tables (repeating header rows on continuation pages) and boxes.
 *
 * **Details**
 *
 * With `columns`, the content fills each column of a page in turn. Boxes with `fixed`
 * repeat on every page (see `Box`). `pageNumber` and `pageCount` count the pages of the
 * flow; a page number shows the page its block starts on.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const flow = (blocks: ReadonlyArray<Block>, options?: FlowOptions): ReadonlyArray<Page> =>
  flowWithFonts(blocks, options, new Map())

/**
 * How text looks: its font (a standard family or a registered font name), face, size,
 * color, decoration and spacing. Paragraphs, table cells and drawn text take it as their
 * style, spans override it piece by piece, and text metrics measure with it.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface TextStyle {
  /**
   * A standard font family (`"sans"` is Helvetica, `"serif"` Times, `"mono"` Courier,
   * `"symbol"` Symbol and `"dingbats"` ZapfDingbats), or the name of a font added with
   * `registerFont`. In a list, such as `["Inter", "Emoji"]`, each letter comes from the first
   * font that has it, and emoji from the first that has them in color.
   */
  readonly font?:
    | StandardFamily
    | (string & {})
    | ReadonlyArray<StandardFamily | (string & {})>
    | undefined
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
  /** The size in points; 10 when left out. */
  readonly size?: number | undefined
  /** Hex RGB, such as `"C00000"`. */
  readonly color?: string | undefined
  readonly underline?: boolean | undefined
  readonly strike?: boolean | undefined
  /** A hex RGB color behind the text. */
  readonly highlight?: string | undefined
  /**
   * Space added after each letter, in points; negative tightens the text. Scripts whose
   * letters join, such as Arabic, get none.
   */
  readonly characterSpacing?: number | undefined
  /**
   * Turns OpenType features of a registered font on or off by tag, as CSS's
   * `font-feature-settings` does: `{ tnum: true }` for figures that line up in columns,
   * `{ smcp: true }` for small capitals, `{ liga: false }` to keep letters apart. A number
   * above 1 picks an alternate. Of the features, the standard fonts only have `kern`.
   */
  readonly fontFeatures?: Readonly<Record<string, boolean | number>> | undefined
  /** Changes the case of the text before it is laid out, as CSS's `text-transform` does. */
  readonly textTransform?: "uppercase" | "lowercase" | "capitalize" | "none" | undefined
  /** Draws the text smaller, raised or lowered. */
  readonly vertAlign?: "superscript" | "subscript" | undefined
  /**
   * Lets lines end inside words, with a hyphen, where this divides them. Text is not
   * hyphenated when it is left out, and `false` turns off what a `flow` or the text around
   * it turned on. Words with a hyphen or a digit inside them, addresses, and words with a
   * capital after the first letter stay whole.
   */
  readonly hyphenate?: Hyphenator | false | undefined
  /** How letters stand in vertical lines; `"mixed"` when left out. */
  readonly textOrientation?: TextOrientation | undefined
  /**
   * Writes the text across a vertical line, in the space of one letter, as the two digits of a
   * day are written in Japanese. Text wider than that is squeezed. In other lines it does nothing.
   */
  readonly combineUpright?: boolean | undefined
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
  /** Indent of the first line, in points. */
  readonly indent?: number | undefined
  /** Which way the text runs; left out, the first letter of each paragraph decides. */
  readonly direction?: "ltr" | "rtl" | undefined
  /** Whether lines run across or down the page. Widths are along the lines and heights across them. */
  readonly writingMode?: WritingMode | undefined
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
  /**
   * Each line: its text in the order it is read, its width, its height (the line height
   * times the largest size on the line), and which way its paragraph runs.
   */
  readonly lines: ReadonlyArray<{
    readonly text: string
    readonly width: number
    readonly height: number
    readonly direction: "ltr" | "rtl"
  }>
  readonly width: number
  readonly height: number
  /** The line height for the style's size. */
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
  /** Returns the width of one line of text in points, kerned; the widest line when it has newlines. */
  readonly width: (text: Content, style?: TextStyle) => number
  /** Breaks text into lines the way a paragraph does and measures them. */
  readonly layout: (text: Content, options?: TextLayoutOptions) => TextLayout
  /** Returns a font's vertical metrics at the style's size; those of the first font of a list. */
  readonly font: (style?: TextStyle) => FontMetrics
}

const makeTextMetrics = (parsedFonts: ReadonlyMap<string, EmbeddedFace>): TextMetrics => {
  const laidOut = (content: Content, options: TextLayoutOptions | undefined) => {
    const setting = makeSetting((name) => parsedFonts.get(name), options?.writingMode)
    const text = resolveText(content, options ?? {}, { size: 10, color: "000000" }, setting)
    return layoutRuns(text.runs, {
      width: options?.width,
      indent: options?.indent,
      lineHeight: options?.lineHeight ?? 1.35,
      direction: options?.direction,
      empty: text.empty
    })
  }
  return {
    width: (text, style) => laidOut(text, style).width,
    layout: (text, options) => {
      const laid = laidOut(text, options)
      return {
        lines: Arr.map(laid.lines, (line) => ({
          text: line.text,
          width: line.width,
          height: line.height,
          direction: line.rightToLeft ? "rtl" : "ltr"
        })),
        width: laid.width,
        height: laid.height,
        lineHeight: (options?.size ?? 10) * (options?.lineHeight ?? 1.35)
      }
    },
    font: (style) => {
      const [{ face }] = facesOf(style ?? {}, (name) => parsedFonts.get(name))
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
    const parsedFonts = new Map<string, EmbeddedFace>()
    for (const [name, fontBytes] of self.fonts) {
      const font = yield* loadFont(fontBytes)
      parsedFonts.set(name, embeddedFace(font, hasColors(font) ? colorsOf(font) : undefined))
    }
    return makeTextMetrics(parsedFonts)
  })

const cellTextOf = (c: Content | TableCell | undefined): string =>
  c === undefined
    ? ""
    : !isTableCell(c)
    ? plainText(c)
    : c.blocks === undefined
    ? plainText(c.text, c)
    : Arr.join(Arr.flatMap(c.blocks, blockText), "\n")

const cellColSpan = (c: Content | TableCell | undefined): number => {
  if (c === undefined || !isTableCell(c) || c.colSpan === undefined) return 1
  if (!Number.isFinite(c.colSpan) || c.colSpan > 1024) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: `Table colSpan must be a finite number <= 1024, got ${c.colSpan}` })
    })
  }
  return Math.max(1, Math.trunc(c.colSpan))
}

const cellRowSpan = (c: Content | TableCell | undefined): number => {
  if (c === undefined || !isTableCell(c) || c.rowSpan === undefined) return 1
  if (!Number.isFinite(c.rowSpan)) throw textError(`PDF table rowSpan must be a finite number, got ${c.rowSpan}`)
  return Math.max(1, Math.trunc(c.rowSpan))
}

/** How many rows at the top of a table are headers: those asked for, and any their cells reach into. */
const headerRowCount = (block: Table): number => {
  const asked = block.header === true ? 1 : block.header === false ? 0 : block.header ?? 0
  if (!Number.isInteger(asked) || asked < 0) {
    throw textError(`PDF table header must be a whole number of rows of at least 0, got ${asked}`)
  }
  let count = Math.min(asked, block.rows.length)
  for (let row = 0; row < count; row++) {
    for (const raw of block.rows[row]!) {
      count = Num.clamp(row + cellRowSpan(raw), { minimum: count, maximum: block.rows.length })
    }
  }
  return count
}

/** A cell in its place on a table's grid. Slots that a short row leaves empty have no `raw` cell. */
interface GridCell {
  readonly raw: Content | TableCell | undefined
  readonly row: number
  readonly column: number
  readonly colSpan: number
  readonly rowSpan: number
}

/**
 * Places a table's cells, called for each row in order. As in a browser, a cell goes in the
 * first column that no cell above reaches into, and is cut short where it would run into one.
 * With a finite number of columns, slots left over at the end of a row get empty cells.
 */
const cellPlacer = (block: Table, columns: number): (row: number) => ReadonlyArray<GridCell> => {
  /** The cells that span rows, by first column: the row they end before, and the column. */
  const spanning = new Map<number, { readonly endRow: number; readonly endColumn: number }>()
  let lastEnd = 0
  const covering = (row: number, column: number) => {
    const cover = row < lastEnd ? spanning.get(column) : undefined
    return cover !== undefined && cover.endRow > row ? cover : undefined
  }
  return (row) => {
    const cells: Array<GridCell> = []
    let column = 0
    const skipCovered = () => {
      for (let cover = covering(row, column); cover !== undefined; cover = covering(row, column)) {
        column = cover.endColumn
      }
    }
    const put = (raw: Content | TableCell | undefined) => {
      const wanted = Math.min(cellColSpan(raw), columns - column)
      let colSpan = 1
      while (colSpan < wanted && covering(row, column + colSpan) === undefined) colSpan++
      const rowSpan = Math.min(cellRowSpan(raw), block.rows.length - row)
      cells.push({ raw, row, column, colSpan, rowSpan })
      if (rowSpan > 1) {
        spanning.set(column, { endRow: row + rowSpan, endColumn: column + colSpan })
        lastEnd = Math.max(lastEnd, row + rowSpan)
      }
      column += colSpan
    }
    for (const raw of block.rows[row]!) {
      skipCovered()
      if (column >= columns) break
      put(raw)
    }
    if (Number.isFinite(columns)) {
      for (skipCovered(); column < columns; skipCovered()) put(undefined)
    }
    return cells
  }
}

const tableColumnCount = (block: Table, paddingBudget?: { remaining: number }): number => {
  let cols = Math.max(1, block.widths?.length ?? 0)
  let filledSlots = 0
  const place = cellPlacer(block, Number.POSITIVE_INFINITY)
  for (let row = 0; row < block.rows.length; row++) {
    for (const cell of place(row)) {
      filledSlots += cell.colSpan * cell.rowSpan
      cols = Math.max(cols, cell.column + cell.colSpan)
    }
  }
  if (block.rows.length > 0) {
    const limit = paddingBudget === undefined ? 500_000 : paddingBudget.remaining
    if (cols > Math.floor((filledSlots + limit) / block.rows.length)) {
      throw OfficeError.make({
        reason: Unsupported.make({
          message: `PDF table (${block.rows.length} rows x ${cols} columns) exceeds the maximum implicit padding limit`
        })
      })
    }
    if (paddingBudget !== undefined) {
      paddingBudget.remaining -= Math.max(0, block.rows.length * cols - filledSlots)
    }
  }
  return cols
}

const flowWithFonts = (
  blocks: ReadonlyArray<Block>,
  options: FlowOptions | undefined,
  parsedFonts: ReadonlyMap<string, EmbeddedFace>
): ReadonlyArray<Page> => {
  const hyphenate = options?.hyphenate
  const directed = Arr.map(blocks, (block) => withDirection(block, options?.direction))
  const mode = options?.writingMode ?? "horizontal-tb"
  const content = Arr.map(
    hyphenate === undefined ? directed : Arr.map(directed, (block) => withHyphenation(block, hyphenate)),
    (block) => turnBlock(block, mode, false)
  )
  // Page counts are laid out with a guess at the total, then again with the total found
  let guess = 1
  for (let attempt = 0;; attempt++) {
    const pass = flowPass(content, options, parsedFonts, guess)
    if (!pass.usesFields || pass.pages.length === guess || attempt >= 3) return pass.pages
    guess = pass.pages.length
  }
}

/** The blocks of each cell of a table that holds blocks. */
const cellBlocks = (table: Table): ReadonlyArray<ReadonlyArray<Block>> =>
  Arr.flatMap(
    Arr.flatten(table.rows),
    (cell) => isTableCell(cell) && cell.blocks !== undefined ? [cell.blocks] : []
  )

/** Rejects `fixed` on a box inside another box: only boxes at the top of a flow repeat. */
const checkNotFixed = (children: ReadonlyArray<Block>): void =>
  Arr.forEach(children, (child) => {
    if (child._tag === "Table") Arr.forEach(cellBlocks(child), checkNotFixed)
    if (child._tag !== "Box") return
    if (child.fixed === true) throw textError("PDF box fixed applies only to boxes at the top of a flow")
    checkNotFixed(child.children)
  })

interface FlowedPage {
  readonly top: ReadonlyArray<Block>
  readonly columns: ReadonlyArray<ReadonlyArray<Block>>
  readonly overlay: ReadonlyArray<Block>
  /** Where the columns start, down from the top of the page. */
  readonly columnTop: number
}

/** A page margin as its four sides. */
const marginEdges = (margin: Margin) =>
  typeof margin === "number"
    ? { top: margin, right: margin, bottom: margin, left: margin }
    : { top: margin.top ?? 54, right: margin.right ?? 54, bottom: margin.bottom ?? 54, left: margin.left ?? 54 }

/** Divides blocks that are turned for the way lines run into pages, whose blocks are as seen again. */
const flowPass = (
  blocks: ReadonlyArray<Block>,
  options: FlowOptions | undefined,
  parsedFonts: ReadonlyMap<string, EmbeddedFace>,
  totalGuess: number
): { readonly pages: ReadonlyArray<Page>; readonly usesFields: boolean } => {
  const mode = options?.writingMode ?? "horizontal-tb"
  const pageWidth = options?.width ?? 612
  const pageHeight = options?.height ?? 792
  const margin = options?.margin ?? 54
  // Along the lines, and across them
  const [width, height] = isVertical(mode) ? [pageHeight, pageWidth] : [pageWidth, pageHeight]
  const edges = turnEdges(marginEdges(margin), mode)
  const columns = options?.columns ?? 1
  if (!Number.isInteger(columns) || columns < 1 || columns > 64) {
    throw textError(`PDF flow columns must be a whole number from 1 to 64, got ${columns}`)
  }
  const columnGap = options?.columnGap ?? 18
  if (!Number.isFinite(columnGap) || columnGap < 0) {
    throw textError(`PDF flow column gap must be a finite number of at least 0, got ${columnGap}`)
  }
  const pageContentWidth = width - edges.left - edges.right
  const pageContentHeight = height - edges.top - edges.bottom
  const contentWidth = (pageContentWidth - columnGap * (columns - 1)) / columns
  if (!(contentWidth > 0)) {
    throw textError(`PDF flow has no room for ${columns} columns ${columnGap} pt apart in ${pageContentWidth} pt`)
  }
  const bottomLimit = edges.bottom
  const setting = makeSetting((name) => parsedFonts.get(name), mode, roomOf(pageWidth, pageHeight, margin))
  const engine = engineOf(setting)

  const pagesOut: Array<FlowedPage> = []
  const fixedTop: Array<Box> = []
  const fixedOverlay: Array<Box> = []
  let usesFields = false
  /** The page the block being laid out starts on, once some of it is placed. */
  let startedOn: number | undefined
  let pageTop: Array<Block> = []
  let pageOverlay: Array<Block> = []
  let pageColumns: Array<ReadonlyArray<Block>> = []
  let current: Array<Block> = []
  let placed = 0
  let columnIndex = 0
  let columnTop = height - edges.top
  let y = columnTop
  const tablePaddingBudget = { remaining: 500_000 }

  /** A block with its page number fields filled for the page being laid out. */
  const fill = <B extends Block>(block: B): B => {
    if (!hasFields(block)) return block
    usesFields = true
    return fillFields(block, pagesOut.length + 1, totalGuess) as B
  }

  /** Puts a fixed box at the top of the page, above the columns. */
  const placeTop = (box: Box) => {
    const filled = withHeights(engine, fill(box), pageContentHeight)
    const space = spacingOf(filled)
    const root = rootGeometry(engine, filled, pageContentWidth, pageContentHeight)
    pageTop.push(filled)
    columnTop -= space.before + layout(engine, filled, root.width, root.height).height + space.after
    y = columnTop
  }

  const startPage = () => {
    pageTop = []
    pageColumns = []
    current = []
    placed = 0
    columnIndex = 0
    columnTop = height - edges.top
    y = columnTop
    pageOverlay = Arr.map(fixedOverlay, fill)
    Arr.forEach(fixedTop, placeTop)
  }

  const endPage = () => {
    pagesOut.push({ top: pageTop, columns: [...pageColumns, current], overlay: pageOverlay, columnTop })
  }

  const finishPage = () => {
    endPage()
    startPage()
  }

  /** Moves on to the next column, or the next page after the last column. */
  const flushPage = () => {
    if (columnIndex < columns - 1) {
      pageColumns.push(current)
      current = []
      placed = 0
      columnIndex++
      y = columnTop
      return
    }
    finishPage()
  }

  const place = (block: Block) => {
    startedOn ??= pagesOut.length
    current.push(block)
    placed++
  }

  const flowBox = (box: Box) => {
    if (box.breakBefore === true && (placed > 0 || columnIndex > 0)) finishPage()
    let piece: Box | undefined = withHeights(engine, box, pageContentHeight)
    while (piece !== undefined) {
      const space = spacingOf(piece)
      const before = placed === 0 ? 0 : space.before
      const root = rootGeometry(engine, piece, contentWidth, pageContentHeight)
      const available = y - before - bottomLimit
      let result: BoxSplit | undefined
      if (piece.keepTogether === true) {
        const whole: number = layout(engine, piece, root.width, root.height).height
        result = whole <= available + 1e-6
          ? { head: piece, tail: undefined }
          : placed > 0 && whole <= columnTop - bottomLimit + 1e-6
          ? undefined
          : splitBox(engine, { ...piece, keepTogether: false }, root.width, root.height, available, placed === 0)
      } else {
        result = splitBox(engine, piece, root.width, root.height, available, placed === 0)
      }
      if (result === undefined) {
        flushPage()
        continue
      }
      // A box as wide as its content keeps the width it was split at
      const keepWidth: boolean = result.tail !== undefined && piece.width === undefined
      const head = keepWidth ? { ...result.head as Box, width: root.width } : result.head as Box
      place(placed === 0 ? { ...head, spaceBefore: 0 } : head)
      y -= before + layout(engine, head, root.width, root.height).height + spacingOf(head).after
      piece = result.tail === undefined
        ? undefined
        : keepWidth
        ? { ...result.tail as Box, width: root.width }
        : result.tail as Box
      if (piece !== undefined) flushPage()
    }
  }

  const placeBlock = (block: Block) => {
    switch (block._tag) {
      case "Paragraph": {
        const pad = paragraphPadding(block)
        const spaceBefore = placed === 0 ? 0 : (block.spaceBefore ?? 0)
        const spaceAfter = block.spaceAfter ?? 7
        const { text, laid } = layoutParagraph(block, contentWidth, setting)
        const boxHeight = laid.height + pad.y * 2

        if (y - spaceBefore - boxHeight >= bottomLimit) {
          place(placed === 0 ? { ...block, spaceBefore: 0 } : block)
          y -= spaceBefore + boxHeight + spaceAfter
          break
        }
        if (placed > 0 && boxHeight <= (columnTop - bottomLimit)) {
          flushPage()
          place({ ...block, spaceBefore: 0 })
          y -= boxHeight + spaceAfter
          break
        }
        // Split the paragraph between its lines, across pages
        const lines = laid.lines
        let index = 0
        while (index < lines.length) {
          const lead = index === 0 && placed > 0 ? spaceBefore : 0
          const available = y - lead - bottomLimit - pad.y * 2
          let count = 0
          let height = 0
          while (index + count < lines.length && height + lines[index + count]!.height <= available + 1e-9) {
            height += lines[index + count]!.height
            count++
          }
          if (count === 0) {
            if (placed > 0) {
              flushPage()
              continue
            }
            // Not even one line fits on an empty page: it goes on the page anyway
            height = lines[index]!.height
            count = 1
          }
          const isLast = index + count === lines.length
          const piece = startingAt(lines[index]!, {
            ...block,
            text: sliceSpans(text.spans, lines[index]!.start, lines[index + count - 1]!.end),
            ...(index === 0 ? {} : { indent: 0 }),
            spaceBefore: lead,
            spaceAfter: isLast ? spaceAfter : 0
          })
          // A piece whose last line wrapped carries on; one that ends at a newline ends a paragraph
          const wraps = !isLast && block.align === "justify" && !lines[index + count - 1]!.last
          place(wraps ? continued(piece) : piece)
          y -= lead + height + pad.y * 2 + (isLast ? spaceAfter : 0)
          index += count
          if (!isLast) flushPage()
        }
        break
      }
      case "List": {
        const baseStart = block.start ?? 1
        let chunk: Array<Content> = []
        let chunkStart = baseStart

        const flushListChunk = () => {
          if (chunk.length === 0) return
          place({
            _tag: "List",
            kind: block.kind,
            items: chunk,
            direction: block.direction,
            ...(block.kind === "number" ? { start: chunkStart } : {})
          })
          chunk = []
        }

        for (let i = 0; i < block.items.length; i++) {
          const item = block.items[i]!
          const itemHeight = layoutListItem(block, item, contentWidth, setting).height + 3
          if (y - itemHeight < bottomLimit && (placed > 0 || chunk.length > 0)) {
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
        if (block.rows.length === 0) break
        const widths = tableWidths(block, contentWidth, tablePaddingBudget)
        const rest = tableParts(block)
        let piece: Table | undefined = rest.take(undefined)
        while (piece !== undefined) {
          const result: TableSplit | undefined = splitTable(piece, widths, setting, {
            available: y - bottomLimit,
            page: columnTop - bottomLimit,
            force: placed === 0
          })
          if (result !== undefined && result.tail === undefined && !rest.isEmpty()) {
            piece = rest.take(piece)
            continue
          }
          if (result === undefined) {
            flushPage()
            continue
          }
          place(withColumns(result.head, widths))
          y -= result.height
          piece = result.tail
          if (piece !== undefined) flushPage()
        }
        y -= 10
        break
      }
      case "Image": {
        const imgH = imageSize(block, contentWidth, mode).height
        const spaceAfter = block.spaceAfter ?? 10
        if (y - imgH < bottomLimit && placed > 0) flushPage()
        place(block)
        y -= imgH + spaceAfter
        break
      }
      case "Rule": {
        const spaceBefore = placed === 0 ? 0 : (block.spaceBefore ?? 4)
        const spaceAfter = block.spaceAfter ?? 10
        if (y - spaceBefore - 2 < bottomLimit && placed > 0) flushPage()
        place(placed === 0 ? { ...block, spaceBefore: 0 } : block)
        y -= spaceBefore + spaceAfter
        break
      }
      case "Drawing": {
        const spaceAfter = block.spaceAfter ?? 10
        const { height } = drawingSize(block, mode)
        if (y - height < bottomLimit && placed > 0) flushPage()
        place(block)
        y -= height + spaceAfter
        break
      }
      case "Box": {
        flowBox(block)
        break
      }
    }
  }

  for (const raw of blocks) {
    if (raw._tag === "Table") Arr.forEach(cellBlocks(raw), checkNotFixed)
    if (raw._tag === "Box") {
      checkNotFixed(raw.children)
      if (raw.fixed === true) {
        if (raw.position !== undefined) {
          fixedOverlay.push(raw)
          pageOverlay.push(fill(raw))
        } else {
          fixedTop.push(raw)
          if (placed === 0 && columnIndex === 0) placeTop(raw)
        }
        continue
      }
      if (raw.position !== undefined) {
        pageOverlay.push(fill(raw))
        continue
      }
    }
    if (!hasFields(raw)) {
      placeBlock(raw)
      continue
    }
    // The page a block starts on is known only once it is placed. When it moves on to the
    // next page, take it back and lay it out there, with that page's number.
    const before = { y, placed, columnIndex, pageColumns: [...pageColumns], budget: tablePaddingBudget.remaining }
    const open = { current: [...current], pageTop, pageOverlay, columnTop, pages: pagesOut.length }
    startedOn = undefined
    placeBlock(fill(raw))
    if (startedOn !== undefined && startedOn !== open.pages) {
      pagesOut.length = open.pages
      ;({ columnIndex, pageColumns, placed, y } = before)
      ;({ columnTop, current, pageOverlay, pageTop } = open)
      tablePaddingBudget.remaining = before.budget
      finishPage()
      placeBlock(fill(raw))
    }
  }

  if (placed > 0 || pageColumns.length > 0 || pagesOut.length === 0) endPage()

  const total = pagesOut.length
  const pages = Arr.map(pagesOut, (out, index): Page => {
    const footer = options?.footer === undefined
      ? undefined
      : typeof options.footer === "function"
      ? options.footer(index + 1, total)
      : options.footer
    const body = columns === 1
      ? out.columns[0] ?? []
      : Arr.map(out.columns, (columnBlocks, i) =>
        box(columnBlocks, {
          position: {
            top: height - out.columnTop,
            left: edges.left + (options?.direction === "rtl" ? columns - 1 - i : i) * (contentWidth + columnGap)
          },
          width: contentWidth
        }))
    return page(Arr.map([...out.top, ...body, ...out.overlay], (block) => turnBlock(block, mode, true)), {
      width: pageWidth,
      height: pageHeight,
      margin,
      writingMode: options?.writingMode,
      ...(footer === undefined ? {} : { footer })
    })
  })
  return { pages, usesFields }
}

/**
 * Creates a paragraph block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const paragraph = (text: Content, options?: ParagraphOptions): Paragraph => ({
  _tag: "Paragraph",
  text,
  ...options
})

/**
 * Creates a span: text with its own formatting inside a paragraph, list item, table cell
 * or drawn text.
 *
 * **Example** (A paragraph with a bold word and a link)
 *
 * ```ts import.meta.vitest
 * import { Pdf } from "@jpowersdev/effect-office"
 *
 * const note = Pdf.paragraph([
 *   "Census is ",
 *   Pdf.span("over", { bold: true, color: "C00000" }),
 *   " target. See ",
 *   Pdf.span("the dashboard", { link: "https://example.com", underline: true }),
 *   "."
 * ])
 * Pdf.standardTextMetrics.layout(note.text, { width: 120 }).lines.length // => 2
 * ```
 *
 * @stability experimental
 * @category constructors
 * @since 0.6.0
 */
export const span = (text: string, style?: TextStyle & { readonly link?: string | undefined }): Span => ({
  _tag: "Text",
  text,
  ...style
})

/**
 * Creates a document title block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const title = (text: Content): Paragraph =>
  paragraph(text, { bold: true, size: 22, color: "0F172A", spaceAfter: 6, hyphenate: false })

/**
 * Creates a heading block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const heading = (level: 1 | 2, text: Content): Paragraph =>
  paragraph(text, {
    bold: true,
    size: level === 1 ? 14 : 11.5,
    color: "0F172A",
    spaceBefore: level === 1 ? 14 : 10,
    spaceAfter: 5,
    hyphenate: false
  })

/**
 * Creates a bulleted list block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const bullets = (
  items: ReadonlyArray<Content>,
  options?: { readonly direction?: "ltr" | "rtl" | undefined }
): List => ({ _tag: "List", kind: "bullet", items, ...options })

/**
 * Creates a numbered list block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const numbered = (
  items: ReadonlyArray<Content>,
  options?: { readonly direction?: "ltr" | "rtl" | undefined }
): List => ({ _tag: "List", kind: "number", items, ...options })

/**
 * Creates a table block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const table = (
  rows: ReadonlyArray<ReadonlyArray<Content | TableCell>>,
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
 * Creates a box: blocks laid out in a row or a column, with padding, borders, rounded
 * corners and a background. See `Box` for how children are sized and placed.
 *
 * **Example** (Two cards side by side, the second twice as wide)
 *
 * ```ts import.meta.vitest
 * import { Pdf } from "@jpowersdev/effect-office"
 *
 * const card = (title: string, body: string, grow: number) =>
 *   Pdf.box([Pdf.heading(2, title), Pdf.paragraph(body)], {
 *     grow,
 *     padding: 12,
 *     radius: 6,
 *     fill: "F1F5F9",
 *     border: { left: { width: 3, color: "2563EB" } }
 *   })
 *
 * const pages = Pdf.flow([
 *   Pdf.box([card("Census", "142 of 160 beds filled.", 1), card("Staffing", "Two units need a float nurse.", 2)], {
 *     direction: "row",
 *     gap: 12
 *   })
 * ])
 * pages.length // => 1
 * ```
 *
 * @stability experimental
 * @category constructors
 * @since 0.6.0
 */
export const box = (children: ReadonlyArray<Block>, options?: Omit<Box, "_tag" | "children">): Box => ({
  _tag: "Box",
  children,
  ...options
})

/**
 * A span that shows the number of the page it is on, counted from 1: within the flow it
 * was laid out in, or within the document for a page made with `page`.
 *
 * **Example** (A footer repeated on every page)
 *
 * ```ts import.meta.vitest
 * import { Pdf } from "@jpowersdev/effect-office"
 *
 * const footer = Pdf.box([
 *   Pdf.paragraph(["Page ", Pdf.pageNumber(), " of ", Pdf.pageCount()], { align: "center", size: 8 })
 * ], { fixed: true, position: { left: 54, right: 54, bottom: 24 } })
 *
 * Pdf.flow([footer, Pdf.paragraph("Shift report")]).length // => 1
 * ```
 *
 * @stability experimental
 * @category constructors
 * @since 0.6.0
 */
export const pageNumber = (style?: TextStyle): Span => ({ _tag: "Text", text: "", ...style, field: "page" })

/**
 * A span that shows the number of pages: of the flow it was laid out in, or of the document
 * for a page made with `page`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.6.0
 */
export const pageCount = (style?: TextStyle): Span => ({ _tag: "Text", text: "", ...style, field: "pages" })

/**
 * Lists the pages of a PDF document, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const pages = (self: Document): ReadonlyArray<PageNode> => Arr.map(self.items, pageNode)

const pageNode = (item: PageItem, index: number): PageNode => {
  const rotation = item.rotation ?? 0
  const { height, width } = viewTransform(boxOf(item), rotation)
  return { _tag: "PageNode", index, width, height, rotation, item }
}

/** The part of a page a viewer shows, before rotation. */
const boxOf = (item: PageItem): Rect => {
  if (item._tag === "Existing") return visibleBox(item.objects, item.pageId, item.cropBox)
  const crop = item.cropBox
  return shownBox(
    [0, 0, item.width, item.height],
    crop === undefined ? undefined : [crop[0], crop[1], crop[0] + crop[2], crop[1] + crop[3]]
  )
}

const placementOf = (item: PageItem) => {
  const rotation = item.rotation ?? 0
  const box = boxOf(item)
  const { height, width } = viewTransform(box, rotation)
  return { matrix: shownToUser(box, rotation), width, height }
}

/** The text drawing operations show, in the order they are drawn. */
const drawnText = (ops: ReadonlyArray<DrawOp>): ReadonlyArray<string> =>
  Arr.flatMap(ops, (op) => {
    if (op.op === "group") return drawnText(op.ops)
    if (op.op !== "text" && op.op !== "textBox") return []
    const text = plainText(op.text, op)
    return text.length > 0 ? [text] : []
  })

const blockText = (block: Block): ReadonlyArray<string> => {
  switch (block._tag) {
    case "Paragraph": {
      const text = plainText(block.text, block)
      return text.length > 0 ? [text] : []
    }
    case "List": {
      const start = block.start ?? 1
      return Arr.map(block.items, (item, i) => {
        const text = plainText(item)
        return block.kind === "bullet" ? `• ${text}` : `${start + i}. ${text}`
      })
    }
    case "Table":
      return Arr.map(block.rows, (row) => Arr.join(Arr.map(row, cellTextOf), "\t"))
    case "Drawing":
      return drawnText(block.ops)
    case "Box":
      return Arr.flatMap(block.children, blockText)
    case "Image":
    case "Rule":
      return []
  }
}

const extractBlockPageText = (pageSpec: Page, pageNumber: number, pageCount: number): string => {
  const lines = Arr.flatMap(pageSpec.blocks, (block) => blockText(fillFields(block, pageNumber, pageCount)))
  return Arr.join(
    pageSpec.footer !== undefined && pageSpec.footer.length > 0 ? [...lines, pageSpec.footer] : lines,
    "\n"
  )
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
    for (const [index, item] of self.items.entries()) {
      if (item._tag === "Page") {
        out.push(extractBlockPageText(item, index + 1, self.items.length))
      } else {
        const pageText = yield* extractExistingPageText(item.objects, item.pageId, item.inheritedResources)
        out.push(pageText)
      }
    }
    return out
  })

/**
 * The pages a reader asked for, as decoded pages. Pages built in the document have no
 * positions until they are laid out, and stamps are not part of a page until it is written,
 * so a document with any is encoded and decoded first.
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
  const laidOut = Arr.some(numbers, (n) => {
      const item = self.items[n - 1]!
      return item._tag === "Page" || (item.stamps ?? []).length > 0
    })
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
 * leftmost glyph sits. `angle` is the baseline's direction in degrees, counterclockwise, so
 * ordinary text has angle 0. Gaps between words become single spaces in `text`, and
 * `glyphs` lists the characters actually drawn. Both are in the order they are read, so in
 * Hebrew and Arabic the first glyph is the rightmost, and marks are part of their letter.
 *
 * Vertical text has angle -90, both the letters that stand upright in it and those that lie on
 * their side. Digits written across the line in the space of one letter are one glyph of it.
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
 * The runs that share a baseline, in the order they are read, with the box around them.
 * `text` joins the runs with a space, or in a line with Hebrew or Arabic, where the page has
 * one.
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
 * same runs grouped into lines from top to bottom. Vertical lines go from right to left, or
 * from left to right in Mongolian.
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
 * const [page] = await Effect.runPromise(Pdf.textContent(doc))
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
 * A font that a PDF names but does not bring along.
 *
 * **Details**
 *
 * `name` is the name in the file, such as `"Calibri-Bold"`. The rest is what the file says
 * of the font, or what its name suggests.
 *
 * @stability experimental
 * @category models
 * @since 0.9.0
 */
export interface MissingFont {
  readonly name: string
  readonly bold: boolean
  readonly italic: boolean
  readonly serif: boolean
  readonly monospace: boolean
}

/**
 * How to draw the pages of a PDF.
 *
 * **Details**
 *
 * - `dpi` is the number of pixels an inch, 150 when left out: enough to read a page on a
 *   screen. Use 300 to print.
 * - `width` and `height` make each page as large as fits in that many pixels, and take the
 *   place of `dpi`. One of them is enough.
 * - `background` is the hex colour of the paper, or `"transparent"` for none. It is white
 *   when left out.
 * - `annotations` says whether to draw comments, highlights and form fields. It is on when
 *   left out.
 * - `findFont` looks for the font file, or the `Font`, of a font the PDF does not bring along. When
 *   it is left out or finds nothing, a font like Helvetica, Times or Courier stands in.
 *
 * @stability experimental
 * @category models
 * @since 0.9.0
 */
export interface RenderOptions<E = never, R = never> {
  readonly dpi?: number | undefined
  readonly width?: number | undefined
  readonly height?: number | undefined
  readonly background?: string | undefined
  readonly annotations?: boolean | undefined
  readonly findFont?: ((font: MissingFont) => Effect.Effect<Uint8Array | Font | undefined, E, R>) | undefined
}

/**
 * A page drawn as pixels.
 *
 * **Details**
 *
 * `problems` says what could not be drawn as the file means it, such as an image in a format
 * that is not supported or characters of a font that is missing. It is empty for most pages.
 * To find the pixel of a point that `textContent` or `images` gives, multiply it by the
 * bitmap's width over the page's.
 *
 * @stability experimental
 * @category models
 * @since 0.9.0
 */
export interface PageBitmap extends Bitmap {
  /** The page number, from 1. */
  readonly page: number
  readonly problems: ReadonlyArray<string>
}

const maxPixels = 100_000_000

const renderPages = <E, R>(
  self: Document,
  pages: ReadonlyArray<number> | undefined,
  options: RenderOptions<E, R> | undefined
): Stream.Stream<PageBitmap, OfficeError | E, R> =>
  Stream.unwrap(Effect.gen(function*() {
    const context = yield* Effect.context<R>()
    const laidOut = yield* laidOutPages(self, pages)
    const fonts = new Map<PdfValue, DrawableFont>()
    const look = options?.findFont
    // The error of a search passes through the drawing, which only knows its own
    const findFont = look === undefined
      ? undefined
      : ((font: MissingFont) => Effect.provideContext(look(font), context)) as FindFont
    const background = options?.background ?? "FFFFFF"
    return Stream.fromIterable(laidOut).pipe(
      Stream.mapEffect(
        ({ item, number, rootId }): Effect.Effect<PageBitmap, OfficeError | E> =>
          Effect.gen(function*() {
            const box = visibleBox(item.objects, item.pageId, item.cropBox)
            const view = viewTransform(box, item.rotation)
            const fits = Arr.flatMap(
              [[options?.width, view.width], [options?.height, view.height]] as const,
              ([limit, size]) => limit === undefined ? [] : [limit / size]
            )
            const scale = fits.length > 0
              ? Arr.reduce(fits, Infinity, (a, b) => Math.min(a, b))
              : ((options?.dpi ?? 150) / 72) * userUnit(item.objects, item.pageId)
            const width = Math.max(1, Math.round(view.width * scale))
            const height = Math.max(1, Math.round(view.height * scale))
            const toShown = invert(shownToUser(box, item.rotation))
            if (!(scale > 0) || !(width * height <= maxPixels) || toShown === undefined) {
              return yield* OfficeError.make({
                reason: Unsupported.make({
                  message: scale > 0
                    ? `Page ${number} would be ${width} × ${height} pixels, and at most ${maxPixels} can be drawn. Give a lower dpi, or a width or height`
                    : `Page ${number} cannot be drawn at this size: dpi, width and height must be more than 0`
                })
              })
            }
            const drawn = yield* drawPage({
              objects: item.objects,
              pageId: item.pageId,
              rootId,
              resources: item.inheritedResources,
              matrix: multiply(toShown, [width / view.width, 0, 0, -height / view.height, 0, height]),
              width,
              height,
              background: background === "transparent" ? undefined : hexChannels(background),
              annotations: options?.annotations ?? true,
              findFont,
              fonts
            })
            return { page: number, width, height, ...drawn }
          }),
        { concurrency: 1 }
      )
    )
  }))

/**
 * Draws pages as bitmaps, for previews, thumbnails, or tools that work on images.
 *
 * **When to use**
 *
 * Use to turn a document into pictures. The pages come one at a time, so a long document
 * does not have to fit in memory. Use `renderPage` for a single page.
 *
 * **Details**
 *
 * `pages` lists page numbers from 1; all pages are drawn when it is left out. The other
 * options are those of `RenderOptions`. Pages built in this document and not yet encoded are
 * laid out first.
 *
 * Text, vector drawings, gradients, patterns, transparency and blending, images, annotations
 * and form fields are drawn. Fails with an `OfficeError` when there is no such page, or when
 * a page would be more than 100 million pixels.
 *
 * **Gotchas**
 *
 * Whatever cannot be drawn is left out and listed in the bitmap's `problems`: images that are
 * damaged, and characters no font has, as for Chinese, Japanese and Korean text whose font the
 * file does not bring. Colour profiles are not applied.
 *
 * Drawing takes the processor's full attention. In a server that draws large pages, do it in
 * a worker.
 *
 * **Example** (Making thumbnails of all pages)
 *
 * ```ts import.meta.vitest
 * import { Effect, Stream } from "effect"
 * import { Bitmap, Pdf } from "@jpowersdev/effect-office"
 *
 * const doc = Pdf.empty.pipe(Pdf.append(Pdf.flow([Pdf.title("Unit 4 West"), Pdf.paragraph("Two nurses a shift")])))
 * const thumbnails = await Pdf.render(doc, { width: 120, height: 120 }).pipe(
 *   Stream.mapEffect((page) => Bitmap.encodePng(page)),
 *   Stream.runCollect,
 *   Effect.runPromise
 * )
 * thumbnails.length // => 1
 * ```
 *
 * @see renderPage for one page
 * @stability experimental
 * @category rendering
 * @since 0.9.0
 */
export const render: {
  <E = never, R = never>(
    options?: RenderOptions<E, R> & { readonly pages?: ReadonlyArray<number> | undefined }
  ): (self: Document) => Stream.Stream<PageBitmap, OfficeError | E, R>
  <E = never, R = never>(
    self: Document,
    options?: RenderOptions<E, R> & { readonly pages?: ReadonlyArray<number> | undefined }
  ): Stream.Stream<PageBitmap, OfficeError | E, R>
} = dual(
  (args) => Predicate.isTagged(args[0], "Document"),
  <E, R>(
    self: Document,
    options?: RenderOptions<E, R> & { readonly pages?: ReadonlyArray<number> | undefined }
  ): Stream.Stream<PageBitmap, OfficeError | E, R> => renderPages(self, options?.pages, options)
)

/**
 * Draws one page as a bitmap. Pages are numbered from 1.
 *
 * **Details**
 *
 * The page is drawn as `render` draws it, with the same limits.
 *
 * **Example** (Drawing the first page)
 *
 * ```ts import.meta.vitest
 * import { Effect } from "effect"
 * import { Pdf } from "@jpowersdev/effect-office"
 *
 * const doc = Pdf.empty.pipe(Pdf.append([Pdf.page([Pdf.paragraph("Unit 4 West")], { width: 612, height: 792 })]))
 * const page = await Effect.runPromise(Pdf.renderPage(doc, 1, { dpi: 72 }))
 * const size = [page.width, page.height]
 * size // => [612, 792]
 * ```
 *
 * @see render for several pages
 * @stability experimental
 * @category rendering
 * @since 0.9.0
 */
export const renderPage: {
  <E = never, R = never>(
    page: number,
    options?: RenderOptions<E, R>
  ): (self: Document) => Effect.Effect<PageBitmap, OfficeError | E, R>
  <E = never, R = never>(
    self: Document,
    page: number,
    options?: RenderOptions<E, R>
  ): Effect.Effect<PageBitmap, OfficeError | E, R>
} = dual(
  (args) => Predicate.isTagged(args[0], "Document"),
  <E, R>(
    self: Document,
    page: number,
    options?: RenderOptions<E, R>
  ): Effect.Effect<PageBitmap, OfficeError | E, R> =>
    renderPages(self, [page], options).pipe(Stream.runHead, Effect.map(Option.getOrThrow))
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
 * Registers a font on the document under `name`, for text to use as `font: name`.
 *
 * **Details**
 *
 * Takes a font read with `Font.decode`, or the bytes of a font file: TTF, OTF, TTC, WOFF or
 * WOFF2. Text in the font has its ligatures and kerning, and `fontFeatures` turns on what
 * else it offers. The PDF gets the glyphs it uses, and text can be searched and copied
 * whatever its characters.
 *
 * **Gotchas**
 *
 * - Bytes are read when the document is measured or written, so that is when a file that is not
 *   a font fails.
 * - A variable font is used in its default style. `Font.instance` gives its other weights and
 *   widths, each to be registered under a name of its own.
 * - Characters the font does not have show as empty boxes. A list of fonts in the style of the text,
 *   such as `font: ["Body", "Emoji"]`, takes them from the next font that has them.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const registerFont: {
  (name: string, font: Uint8Array | Font): (self: Document) => Document
  (self: Document, name: string, font: Uint8Array | Font): Document
} = dual(3, (self: Document, name: string, font: Uint8Array | Font): Document => {
  const nextFonts = new Map(self.fonts)
  nextFonts.set(name, sourceBytes(font))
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
} = dual(
  2,
  (node: PageNode, degrees: 0 | 90 | 180 | 270): PageNode => pageNode({ ...node.item, rotation: degrees }, node.index)
)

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
} = dual(
  2,
  (node: PageNode, box: readonly [number, number, number, number]): PageNode =>
    pageNode({ ...node.item, cropBox: box }, node.index)
)

/**
 * Stamps text watermarks or vector drawings onto existing or newly generated pages
 * without rewriting their original content streams.
 *
 * **Details**
 *
 * Pass a function to give each page its own stamp, or `undefined` for none. It gets the
 * page's index and its size as a viewer shows it. A page that is rotated or cropped after
 * it is stamped takes the stamp along.
 *
 * **Example** (Numbering the pages of a document)
 *
 * ```ts import.meta.vitest
 * import { Pdf } from "@jpowersdev/effect-office"
 *
 * const numbered = (document: Pdf.Document) =>
 *   Pdf.stamp(document, (page) => ({
 *     ops: [{
 *       op: "text",
 *       text: `Page ${page.index + 1} of ${document.items.length}`,
 *       x: page.width / 2,
 *       y: 18,
 *       align: "center",
 *       size: 8
 *     }]
 *   }))
 *
 * const document = Pdf.empty.pipe(Pdf.append([Pdf.page([Pdf.paragraph("Report")])]), numbered)
 * document.items.length // => 1
 * ```
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const stamp: {
  (options: StampOptions | ((page: PageNode) => StampOptions | undefined)): (self: Document) => Document
  (self: Document, options: StampOptions | ((page: PageNode) => StampOptions | undefined)): Document
} = dual(2, (
  self: Document,
  options: StampOptions | ((page: PageNode) => StampOptions | undefined)
): Document => {
  const items = Arr.map(self.items, (item, index): PageItem => {
    const own = Predicate.isFunction(options) ? options(pageNode(item, index)) : options
    if (own === undefined || (own.pages !== undefined && !own.pages.includes(index))) return item
    const placed: PlacedStamp = { ...own, placement: placementOf(item) }
    return { ...item, stamps: [...(item.stamps ?? []), placed] }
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
          ...(extraOps === undefined ? {} : {
            // Fields sit where the file puts them, whatever way the page is shown
            stamps: [...(item.stamps ?? []), {
              ops: extraOps,
              placement: { matrix: identity, width: item.width, height: item.height }
            }]
          })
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
    const parsedFonts = new Map<string, EmbeddedFace>()
    for (const [name, fontBytes] of self.fonts) {
      const font = yield* loadFont(fontBytes)
      parsedFonts.set(name, embeddedFace(font, hasColors(font) ? colorsOf(font) : undefined))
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

/**
 * How much a PDF may make the reader do before it fails, so that a small file made to
 * exhaust memory cannot.
 *
 * **Details**
 *
 * `maxStreamBytes` (256 MiB) is the most one compressed stream may decode to, and the most
 * content one page may hold. `maxPageItems` (1,000,000) is the most characters, images and
 * forms one page may draw. A form drawn twice counts twice, with everything in it.
 *
 * **Example** (Reading files from strangers)
 *
 * ```ts import.meta.vitest
 * import { Effect } from "effect"
 * import { Pdf } from "@jpowersdev/effect-office"
 *
 * const readUpload = (bytes: Uint8Array) =>
 *   Pdf.decode(bytes).pipe(
 *     Effect.flatMap(Pdf.text),
 *     Effect.provideService(Pdf.ReadLimits, { maxStreamBytes: 16 * 1024 * 1024, maxPageItems: 100_000 })
 *   )
 * typeof readUpload // => "function"
 * ```
 *
 * @stability experimental
 * @category decoding
 * @since 0.7.0
 */
export const ReadLimits: Context.Reference<{
  readonly maxStreamBytes: number
  readonly maxPageItems: number
}> = PdfReadLimits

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
      readonly inheritedRotation: number
      readonly inheritedResources: PdfValue | undefined
    }> = [{ id: pagesRef.id, inheritedRotation: 0, inheritedResources: undefined }]
    while (pageStack.length > 0) {
      const { id, inheritedResources, inheritedRotation } = pageStack.pop()!
      if (visitedPages.has(id)) continue
      visitedPages.add(id)
      const obj = parsed.objects.get(id)
      if (!isDict(obj)) continue
      const type = obj.entries.get("Type")
      const rotVal = resolveObj(parsed.objects, obj.entries.get("Rotate"))
      const rotation = typeof rotVal === "number" ? rotVal : inheritedRotation
      const resources = obj.entries.get("Resources") ?? inheritedResources
      if (isName(type) && type.value === "Pages") {
        const kids = resolveObj(parsed.objects, obj.entries.get("Kids"))
        if (isArray(kids)) {
          for (let i = kids.items.length - 1; i >= 0; i--) {
            const kid = kids.items[i]
            if (isRef(kid)) {
              pageStack.push({
                id: kid.id,
                inheritedRotation: rotation,
                inheritedResources: resources
              })
            }
          }
        }
      } else if (isName(type) && type.value === "Page") {
        pageIdToIndex.set(id, collected.length)
        const ownResources = obj.entries.get("Resources")
        const { mediaBox } = pageBoxes(parsed.objects, id)
        collected.push({
          _tag: "Existing",
          objects: parsed.objects,
          pageId: id,
          width: mediaBox[2] - mediaBox[0],
          height: mediaBox[3] - mediaBox[1],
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

const pickFont = (font: string | undefined, options?: Pick<TextStyle, "bold" | "italic">): FontKey => {
  if (font === "symbol") return "F13"
  if (font === "dingbats") return "F14"
  const [regular, bold, italic, boldItalic] = font === "mono"
    ? fontFaces.mono
    : font === "serif"
    ? fontFaces.serif
    : fontFaces.sans
  if (options?.bold === true) return options.italic === true ? boldItalic : bold
  return options?.italic === true ? italic : regular
}

const measureText = (text: string, font: FontKey, size: number): number => measureLine(faceOf(font), text, size)

const hexToRgb = rgb

const num = (n: number) => Number.isInteger(n) ? String(n) : n.toFixed(2)

interface CustomFontState {
  readonly key: string
  readonly type0Id: number
  /** The font whose text goes down, once there is some. */
  verticalId: number | undefined
  /** The fonts for glyphs in color. */
  readonly coloredIds: Array<number>
  readonly face: EmbeddedFace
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

// -- Rich text ----------------------------------------------------------------

type FontRef =
  | { readonly _tag: "Standard"; readonly key: FontKey }
  | {
    readonly _tag: "Custom"
    readonly name: string
    readonly goesDown?: boolean | undefined
    /** Which of the fonts for glyphs in color. */
    readonly colored?: number | undefined
  }

/** A font of a style's list, as text is measured and written in it. */
interface ChosenFont extends Coverage {
  readonly font: FontRef
  readonly face: Face
}

/** The fonts of a style: registered ones by name, otherwise a standard face. */
const facesOf = (style: TextStyle, registered: Setting["face"]): Arr.NonEmptyReadonlyArray<ChosenFont> => {
  const chosen = (name: string | undefined): ChosenFont => {
    const face = name === undefined ? undefined : registered(name)
    if (name !== undefined && face !== undefined) {
      return { font: { _tag: "Custom", name }, face, has: face.has, isColored: face.isColored }
    }
    const key = pickFont(name, style)
    const standard = faceOf(key)
    return { font: { _tag: "Standard", key }, face: standard, has: standard.has, isColored: standard.isColored }
  }
  const names = Arr.ensure(style.font ?? [])
  return Arr.isReadonlyArrayNonEmpty(names) ? Arr.map(names, chosen) : [chosen(undefined)]
}

const spansOf = (content: Content): ReadonlyArray<Span> => {
  const parts: ReadonlyArray<string | Span> = typeof content === "string" || "_tag" in content ? [content] : content
  return Arr.map(parts, (part): Span => typeof part === "string" ? { _tag: "Text", text: part } : part)
}

const styleKeys = [
  "font",
  "bold",
  "italic",
  "size",
  "color",
  "underline",
  "strike",
  "highlight",
  "characterSpacing",
  "fontFeatures",
  "textTransform",
  "vertAlign",
  "hyphenate",
  "textOrientation",
  "combineUpright"
] as const

/** The style of `over`, with what it leaves out taken from `base`. */
const mergeStyle = (base: TextStyle, over: TextStyle): TextStyle => {
  const merged: Partial<Record<(typeof styleKeys)[number], unknown>> = {}
  for (const key of styleKeys) {
    const value = over[key] ?? base[key]
    if (value !== undefined) merged[key] = value
  }
  return merged as TextStyle
}

const textError = (message: string) => OfficeError.make({ reason: Unsupported.make({ message }) })

// Word's highlight colors, which formatted text written for Word names rather than gives in hex
const highlightNames: Readonly<Record<string, string>> = {
  black: "000000",
  blue: "0000FF",
  cyan: "00FFFF",
  green: "00FF00",
  magenta: "FF00FF",
  red: "FF0000",
  yellow: "FFFF00",
  white: "FFFFFF",
  darkblue: "000080",
  darkcyan: "008080",
  darkgreen: "008000",
  darkmagenta: "800080",
  darkred: "800000",
  darkyellow: "808000",
  darkgray: "808080",
  lightgray: "C0C0C0"
}

/** A highlight as hex RGB: hex as given, or one of Word's named colors; none for `"none"` or a name it doesn't know. */
const highlightColor = (value: string | undefined): string | undefined => {
  if (value === undefined) return undefined
  if (/^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/.test(value)) return value
  return highlightNames[Str.toLowerCase(value)]
}

/** The size of the part of a page inside its margins. */
interface Room {
  readonly width: number
  readonly height: number
}

const roomOf = (width: number, height: number, margin: Margin): Room => {
  const { bottom, left, right, top } = marginEdges(margin)
  return { width: Math.max(0, width - left - right), height: Math.max(0, height - top - bottom) }
}

/** What blocks are laid out with: the fonts there are, and how lines run. */
interface Setting {
  readonly face: (name: string) => EmbeddedFace | undefined
  readonly mode: WritingMode
  /** The room on the page, which lines are no longer than when nothing else decides. */
  readonly room: Room | undefined
  /** The settings for lines that run another way, on the same page. */
  readonly others: Map<WritingMode, Setting>
}

const makeSetting = (
  face: Setting["face"],
  mode: WritingMode = "horizontal-tb",
  room?: Room,
  others: Map<WritingMode, Setting> = new Map()
): Setting => {
  const setting: Setting = { face, mode, room, others }
  others.set(mode, setting)
  return setting
}

const settingFor = (setting: Setting, mode: WritingMode): Setting =>
  setting.others.get(mode) ?? makeSetting(setting.face, mode, setting.room, setting.others)

/** A block as it is laid out for lines that run one way, or `back` as it is seen on the page. */
const turnBlock = (block: Block, mode: WritingMode, back: boolean): Block => {
  if (!isVertical(mode)) return block
  switch (block._tag) {
    case "Box": {
      const turned = turnBox(block, mode, back) as Box
      // A box whose lines run another way has children of its own kind
      return block.writingMode !== undefined && block.writingMode !== mode
        ? turned
        : { ...turned, children: Arr.map(block.children, (child) => turnBlock(child, mode, back)) }
    }
    case "Table":
      return Arr.some(cellBlocks(block), (blocks) => blocks.length > 0)
        ? {
          ...block,
          rows: Arr.map(block.rows, (row) =>
            Arr.map(row, (c) =>
              isTableCell(c) && c.blocks !== undefined
                ? { ...c, blocks: Arr.map(c.blocks, (child) => turnBlock(child, mode, back)) }
                : c))
        }
        : block
    default:
      return block
  }
}

interface ResolvedText {
  readonly runs: ReadonlyArray<Run<FontRef>>
  /** Each span of the content with its whole style and its text already transformed and hyphenated. */
  readonly spans: ReadonlyArray<Span>
  /** The style of a line with no text. */
  readonly empty: RunStyle<FontRef>
}

/**
 * Resolves content against the style of the block around it: chooses the font of each letter
 * and applies text transforms.
 */
const resolveText = (
  content: Content,
  base: TextStyle,
  defaults: { readonly size: number; readonly color: string },
  setting: Setting
): ResolvedText => {
  const styleOf = (
    style: TextStyle,
    link: string | undefined,
    { face, font }: ChosenFont,
    mainFace: Face
  ): RunStyle<FontRef> => {
    const size = style.size ?? defaults.size
    if (!Number.isFinite(size) || size <= 0) throw textError(`PDF text size must be a positive number, got ${size}`)
    const spacing = style.characterSpacing ?? 0
    if (!Number.isFinite(spacing)) throw textError(`PDF character spacing must be a finite number, got ${spacing}`)
    const shifted = style.vertAlign === "superscript" || style.vertAlign === "subscript"
    // Vertical lines keep the middles of letters together, and these stay on the baseline of the rest
    const middle = shifted && isVertical(setting.mode) ? middleOf(face) / face.unitsPerEm * size * 0.4 : 0
    return {
      font,
      face,
      mainFace,
      size: shifted ? size * 0.6 : size,
      lineSize: size,
      rise: (style.vertAlign === "superscript" ? size * 0.35 : style.vertAlign === "subscript" ? -size * 0.15 : 0) -
        middle,
      color: style.color ?? defaults.color,
      underline: style.underline === true,
      strike: style.strike === true,
      highlight: highlightColor(style.highlight),
      characterSpacing: spacing,
      features: style.fontFeatures,
      link,
      vertical: isVertical(setting.mode) ? style.textOrientation ?? "mixed" : undefined,
      combined: isVertical(setting.mode) && style.combineUpright === true
    }
  }
  /** The styles of a text's letters, each in a font of its list. */
  const divided = (style: TextStyle, link: string | undefined) => {
    const fonts = facesOf(style, setting.face)
    const [main] = fonts
    const known = new Map<ChosenFont, RunStyle<FontRef>>()
    const inFont = (font: ChosenFont): RunStyle<FontRef> => {
      const found = known.get(font)
      if (found !== undefined) return found
      const plain = styleOf(style, link, font, main.face)
      const made = fonts.length === 1 ? plain : { ...plain, inFontFor }
      known.set(font, made)
      return made
    }
    const inFontFor = (text: string) => inFont(divideByFont(fonts, text)[0]?.font ?? main)
    const runsOf = (text: string): ReadonlyArray<Run<FontRef>> => {
      const first = inFont(main)
      // Text in the space of one letter stays in one piece
      if (first.combined) {
        const able = Arr.findFirst(fonts, (font) => font.has(text)).pipe(Option.getOrElse(() => main))
        return [{ text, style: inFont(able) }]
      }
      const runs = divideByFont(fonts, text)
      return runs.length === 0
        ? [{ text, style: first }]
        : Arr.map(runs, (run) => ({ text: run.text, style: inFont(run.font) }))
    }
    return { first: () => inFont(main), runsOf }
  }
  let previous: string | undefined
  const runs: Array<Run<FontRef>> = []
  const spans: Array<Span> = []
  const parts = Arr.map(spansOf(content), (span) => ({ span, style: mergeStyle(base, span) }))
  const texts = addSoftHyphens(
    Arr.map(parts, ({ span, style }) => ({
      text: Str.replace(/\r\n?/g, "\n")(span.text),
      hyphenate: style.hyphenate === false ? undefined : style.hyphenate
    }))
  )
  for (const [index, { span, style }] of parts.entries()) {
    const text = transformText(texts[index]!, style.textTransform, previous)
    const chars = Array.from(text)
    if (chars.length > 0) previous = chars[chars.length - 1]
    runs.push(...divided(style, span.link).runsOf(text))
    spans.push({
      _tag: "Text",
      ...style,
      text,
      textTransform: "none",
      hyphenate: false,
      ...(span.link === undefined ? {} : { link: span.link })
    })
  }
  return { runs, spans, empty: divided(mergeStyle(base, {}), undefined).first() }
}

/** The text content shows, transformed as it is drawn. */
const plainText = (content: Content, base: TextStyle = {}): string => {
  let previous: string | undefined
  return Arr.join(
    Arr.map(spansOf(content), (span) => {
      const text = transformText(span.text, span.textTransform ?? base.textTransform, previous)
      const chars = Array.from(text)
      if (chars.length > 0) previous = chars[chars.length - 1]
      return text
    }),
    ""
  )
}

/** The spans of the characters from `start` to `end` of resolved text. */
const sliceSpans = (spans: ReadonlyArray<Span>, start: number, end: number): ReadonlyArray<Span> => {
  const out: Array<Span> = []
  let at = 0
  for (const span of spans) {
    const chars = Array.from(span.text)
    const from = Math.max(start, at)
    const to = Math.min(end, at + chars.length)
    if (to > from) out.push({ ...span, text: Arr.join(chars.slice(from - at, to - at), "") })
    at += chars.length
  }
  return out
}

// -- Page number fields ---------------------------------------------------------

const mapContent = (content: Content, f: (span: Span) => Span): Content =>
  typeof content === "string"
    ? content
    : "_tag" in content
    ? f(content)
    : Arr.map(content, (part) => typeof part === "string" ? part : f(part))

const mapOpContent = (op: DrawOp, f: (span: Span) => Span): DrawOp =>
  op.op === "text" || op.op === "textBox"
    ? { ...op, text: mapContent(op.text, f) }
    : op.op === "group"
    ? { ...op, ops: Arr.map(op.ops, (inner) => mapOpContent(inner, f)) }
    : op

/** A block with `f` applied to every span of its text, its children's included. */
const mapBlockContent = (block: Block, f: (span: Span) => Span): Block => {
  switch (block._tag) {
    case "Paragraph":
      return { ...block, text: mapContent(block.text, f) }
    case "List":
      return { ...block, items: Arr.map(block.items, (item) => mapContent(item, f)) }
    case "Table":
      return {
        ...block,
        rows: Arr.map(
          block.rows,
          (row) =>
            Arr.map(row, (c) =>
              isTableCell(c)
                ? {
                  ...c,
                  text: mapContent(c.text, f),
                  ...(c.blocks === undefined ? {} : { blocks: Arr.map(c.blocks, (b) => mapBlockContent(b, f)) })
                }
                : mapContent(c, f))
        )
      }
    case "Drawing":
      return { ...block, ops: Arr.map(block.ops, (op) => mapOpContent(op, f)) }
    case "Box":
      return { ...block, children: Arr.map(block.children, (child) => mapBlockContent(child, f)) }
    case "Image":
    case "Rule":
      return block
  }
}

/** A block whose text is hyphenated unless it says otherwise. */
const withHyphenation = (block: Block, hyphenate: Hyphenator | false): Block => {
  const spans = (content: Content): Content =>
    Arr.map(spansOf(content), (span) => ({ ...span, hyphenate: span.hyphenate ?? hyphenate }))
  switch (block._tag) {
    case "Paragraph":
      return { ...block, hyphenate: block.hyphenate ?? hyphenate }
    case "List":
      return { ...block, items: Arr.map(block.items, spans) }
    case "Table":
      return {
        ...block,
        rows: Arr.map(
          block.rows,
          (row) =>
            Arr.map(row, (c) =>
              isTableCell(c)
                ? {
                  ...c,
                  hyphenate: c.hyphenate ?? hyphenate,
                  ...(c.blocks === undefined
                    ? {}
                    : { blocks: Arr.map(c.blocks, (b) => withHyphenation(b, c.hyphenate ?? hyphenate)) })
                }
                : spans(c))
        )
      }
    case "Box":
      return { ...block, children: Arr.map(block.children, (child) => withHyphenation(child, hyphenate)) }
    case "Drawing":
    case "Image":
    case "Rule":
      return block
  }
}

/**
 * A block that runs one way, and all blocks in it, unless they say otherwise. A box or table
 * with a direction of its own passes that on.
 */
const withDirection = (block: Block, direction: "ltr" | "rtl" | undefined): Block => {
  switch (block._tag) {
    case "Paragraph":
    case "List":
      return direction === undefined || block.direction !== undefined ? block : { ...block, direction }
    case "Table": {
      const own = block.direction ?? direction
      const rows = Arr.some(block.rows, (row) => Arr.some(row, (c) => isTableCell(c) && c.blocks !== undefined))
        ? Arr.map(block.rows, (row) =>
          Arr.map(row, (c) =>
            isTableCell(c) && c.blocks !== undefined
              ? { ...c, blocks: Arr.map(c.blocks, (child) => withDirection(child, c.direction ?? own)) }
              : c))
        : block.rows
      return own === block.direction && rows === block.rows ? block : { ...block, rows, direction: own }
    }
    case "Box": {
      const rightToLeft = block.rightToLeft ?? (direction === undefined ? undefined : direction === "rtl")
      const inside = rightToLeft === undefined ? undefined : rightToLeft ? "rtl" : "ltr"
      return { ...block, rightToLeft, children: Arr.map(block.children, (child) => withDirection(child, inside)) }
    }
    case "Image":
    case "Drawing":
      return direction !== "rtl" || block.align !== undefined ? block : { ...block, align: "right" }
    case "Rule":
      return block
  }
}

const contentHasFields = (content: Content): boolean =>
  typeof content !== "string" && Arr.some(spansOf(content), (span) => span.field !== undefined)

const opHasFields = (op: DrawOp): boolean =>
  op.op === "text" || op.op === "textBox"
    ? contentHasFields(op.text)
    : op.op === "group" && Arr.some(op.ops, opHasFields)

const hasFields = (block: Block): boolean => {
  switch (block._tag) {
    case "Paragraph":
      return contentHasFields(block.text)
    case "List":
      return Arr.some(block.items, contentHasFields)
    case "Table":
      return Arr.some(block.rows, (row) => Arr.some(row, (c) =>
        isTableCell(c)
          ? contentHasFields(c.text) || (c.blocks !== undefined && Arr.some(c.blocks, hasFields))
          : contentHasFields(c)))
    case "Drawing":
      return Arr.some(block.ops, opHasFields)
    case "Box":
      return Arr.some(block.children, hasFields)
    case "Image":
    case "Rule":
      return false
  }
}

/** A block with its page number fields showing `page` and `total`. */
const fillFields = (block: Block, page: number, total: number): Block =>
  hasFields(block)
    ? mapBlockContent(block, (span) =>
      span.field === undefined
        ? span
        : { ...span, text: String(span.field === "page" ? page : total), field: undefined })
    : block

/** A piece of a paragraph or table cell that `flow` split off and that carries on past its last line. */
const continues: unique symbol = Symbol.for("effect-office/Pdf/continues")

const carriesOn = (block: Paragraph | TableCell): boolean => Predicate.hasProperty(block, continues)

const continued = <B extends Paragraph | TableCell>(block: B): B => Object.assign({ ...block }, { [continues]: true })

/** The direction of the paragraph that a split-off piece begins in, whose first letters may be in another piece. */
const startsAs: unique symbol = Symbol.for("effect-office/Pdf/startsAs")

const startOf = (block: Paragraph | TableCell): "ltr" | "rtl" | undefined => {
  const starts = Predicate.hasProperty(block, startsAs) ? block[startsAs] : undefined
  return starts === "ltr" || starts === "rtl" ? starts : undefined
}

/** A piece of a block whose text starts with `line`. */
const startingAt = <B extends Paragraph | TableCell>(line: Line<FontRef>, block: B): B =>
  Object.assign({ ...block }, { [startsAs]: line.rightToLeft ? "rtl" : "ltr" })

// -- Page resources -------------------------------------------------------------

/** The resources one content stream uses, named with `prefix` so they don't clash with a page's own. */
interface Resources {
  readonly prefix: string
  readonly fonts: Map<string, FontRef>
  readonly images: Map<string, number>
  readonly gs: Map<string, number>
  readonly shadings: Map<string, number>
  readonly links: Array<LinkAnnotation>
}

const makeResources = (prefix: string): Resources => ({
  prefix,
  fonts: new Map(),
  images: new Map(),
  gs: new Map(),
  shadings: new Map(),
  links: []
})

const fontResource = (state: EncoderState, res: Resources, font: FontRef): string => {
  if (font._tag === "Standard") {
    const name = `${res.prefix}${font.key}`
    res.fonts.set(name, font)
    return name
  }
  const custom = state.customFonts.get(font.name)!
  const form = font.colored !== undefined ? `C${font.colored}` : font.goesDown === true ? "V" : ""
  const name = `${res.prefix}${custom.key}${form}`
  res.fonts.set(name, font)
  return name
}

const textWriter = (state: EncoderState, res: Resources, opacity: number): Writer<FontRef> => ({
  opacity: Num.round(Num.clamp(opacity, { minimum: 0, maximum: 1 }), 3),
  fontName: (font, goesDown, colored) =>
    fontResource(state, res, font._tag === "Custom" ? { ...font, goesDown, colored } : font)
})

const fontObject = (state: EncoderState, font: FontRef): number => {
  if (font._tag === "Standard") return ensureFont(state, font.key)
  const custom = state.customFonts.get(font.name)!
  if (font.colored !== undefined) return custom.coloredIds[font.colored] ??= state.nextId++
  if (font.goesDown !== true) return custom.type0Id
  custom.verticalId ??= state.nextId++
  return custom.verticalId
}

/** The graphics state for an opacity, or none when fully opaque. */
const opacityResource = (state: EncoderState, res: Resources, fill: number, stroke: number): string | undefined => {
  const ca = Num.clamp(fill, { minimum: 0, maximum: 1 })
  const CA = Num.clamp(stroke, { minimum: 0, maximum: 1 })
  if (ca >= 1 && CA >= 1) return undefined
  const key = `${res.prefix}:${ca.toFixed(3)}:${CA.toFixed(3)}`
  let entry = state.extGStates.get(key)
  if (entry === undefined) {
    const name = `${res.prefix}GS${state.extGStates.size + 1}`
    const id = alloc(
      state,
      pdfDict([
        ["Type", pdfName("ExtGState")],
        ["ca", Number(ca.toFixed(3))],
        ["CA", Number(CA.toFixed(3))]
      ])
    )
    entry = { name, id }
    state.extGStates.set(key, entry)
  }
  res.gs.set(entry.name, entry.id)
  return entry.name
}

const imageResource = (state: EncoderState, res: Resources, bytes: Uint8Array) =>
  Effect.map(ensureImage(state, bytes), (id) => {
    for (const [name, existing] of res.images) if (existing === id) return name
    const name = `${res.prefix}Im${res.images.size + 1}`
    res.images.set(name, id)
    return name
  })

const colorComponents = (hex: string): ReadonlyArray<number> => Arr.map(Str.split(" ")(hexToRgb(hex)), (c) => Number(c))

/** A shading for a gradient, painted with `sh` in the space the gradient's coordinates are in. */
const shadingResource = (state: EncoderState, res: Resources, gradient: Gradient): string => {
  if (gradient.stops.length === 0) throw textError("A PDF gradient needs at least one color stop")
  const sorted = Arr.sort(
    Arr.map(gradient.stops, (stop) => ({
      offset: Num.clamp(Number.isFinite(stop.offset) ? stop.offset : 0, { minimum: 0, maximum: 1 }),
      color: colorComponents(stop.color)
    })),
    Order.mapInput(Num.Order, (stop: { readonly offset: number }) => stop.offset)
  )
  const first = sorted[0]!
  const last = sorted[sorted.length - 1]!
  const stops = [
    ...(first.offset > 0 ? [{ offset: 0, color: first.color }] : []),
    ...sorted,
    ...(last.offset < 1 ? [{ offset: 1, color: last.color }] : [])
  ]
  const interpolate = (from: ReadonlyArray<number>, to: ReadonlyArray<number>) =>
    pdfDict([
      ["FunctionType", 2],
      ["Domain", pdfArray([0, 1])],
      ["C0", pdfArray([...from])],
      ["C1", pdfArray([...to])],
      ["N", 1]
    ])
  // One piece between each pair of stops (there are stops at 0 and 1, so at least one);
  // stops at the same offset change color there at once
  const pieces = Arr.filter(
    Arr.makeBy(stops.length - 1, (i) => ({ from: stops[i]!, to: stops[i + 1]! })),
    (piece) => piece.to.offset > piece.from.offset
  )
  const fn = pieces.length === 1 ? interpolate(pieces[0]!.from.color, pieces[0]!.to.color) : pdfDict([
    ["FunctionType", 3],
    ["Domain", pdfArray([0, 1])],
    ["Functions", pdfArray(Arr.map(pieces, (piece) => interpolate(piece.from.color, piece.to.color)))],
    ["Bounds", pdfArray(Arr.map(pieces.slice(1), (piece) => piece.from.offset))],
    ["Encode", pdfArray(Arr.flatMap(pieces, () => [0, 1]))]
  ])
  const coords = gradient.type === "linear"
    ? [gradient.x1, gradient.y1, gradient.x2, gradient.y2]
    : [gradient.fx ?? gradient.cx, gradient.fy ?? gradient.cy, gradient.fr ?? 0, gradient.cx, gradient.cy, gradient.r]
  if (!Arr.every(coords, Number.isFinite)) throw textError("PDF gradient coordinates must be finite numbers")
  const id = alloc(
    state,
    pdfDict([
      ["ShadingType", gradient.type === "linear" ? 2 : 3],
      ["ColorSpace", pdfName("DeviceRGB")],
      ["Coords", pdfArray(coords)],
      ["Function", fn],
      ["Extend", pdfArray([true, true])]
    ])
  )
  const name = `${res.prefix}Sh${res.shadings.size + 1}`
  res.shadings.set(name, id)
  return name
}

/** The `Resources` entries for what a content stream used. */
const resourceEntries = (state: EncoderState, res: Resources): Array<readonly [string, PdfValue]> => {
  const entries: Array<readonly [string, PdfValue]> = []
  const named = (map: ReadonlyMap<string, number>) =>
    pdfDict(
      Arr.map(
        Arr.sort(Arr.fromIterable(map), Order.mapInput(Str.Order, (entry: readonly [string, number]) => entry[0])),
        ([n, id]) => [n, pdfRef(id)] as const
      )
    )
  if (res.fonts.size > 0) {
    const fonts = new Map(Arr.map([...res.fonts], ([n, font]) => [n, fontObject(state, font)] as const))
    entries.push(["Font", named(fonts)])
  }
  if (res.images.size > 0) entries.push(["XObject", named(res.images)])
  if (res.gs.size > 0) entries.push(["ExtGState", named(res.gs)])
  if (res.shadings.size > 0) entries.push(["Shading", named(res.shadings)])
  return entries
}

// -- Drawing ----------------------------------------------------------------------

/** Where drawing operations run: the matrix to page space, and whether y grows down. */
interface DrawFrame {
  readonly ctm: Matrix
  readonly flipped: boolean
}

const identity: Matrix = [1, 0, 0, 1, 0, 0]

const matrixOps = (m: Matrix): string =>
  Arr.join(Arr.map(m, (v, i) => i < 4 ? (Number.isInteger(v) ? String(v) : v.toFixed(4)) : num(v)), " ")

/** The page-space box around a rectangle in operation space. */
const pageRect = (
  ctm: Matrix,
  x: number,
  y: number,
  width: number,
  height: number
): readonly [number, number, number, number] => {
  const corners = [
    apply(ctm, x, y),
    apply(ctm, x + width, y),
    apply(ctm, x, y + height),
    apply(ctm, x + width, y + height)
  ]
  const xs = Arr.map(corners, ([cx]) => cx)
  const ys = Arr.map(corners, ([, cy]) => cy)
  const round = (n: number) => Num.round(n, 2)
  const least = (values: ReadonlyArray<number>) =>
    Arr.reduce(values, Number.POSITIVE_INFINITY, (a, b) => Math.min(a, b))
  const most = (values: ReadonlyArray<number>) => Arr.reduce(values, Number.NEGATIVE_INFINITY, (a, b) => Math.max(a, b))
  return [round(least(xs)), round(least(ys)), round(most(xs)), round(most(ys))]
}

const transformMatrix = (step: Transform): Matrix => {
  const about = (m: Matrix, origin: readonly [number, number] | undefined): Matrix =>
    origin === undefined
      ? m
      : multiply(multiply([1, 0, 0, 1, -origin[0], -origin[1]], m), [1, 0, 0, 1, origin[0], origin[1]])
  if ("translate" in step) return [1, 0, 0, 1, step.translate[0], step.translate[1]]
  if ("rotate" in step) {
    const radians = (step.rotate * Math.PI) / 180
    return about([Math.cos(radians), Math.sin(radians), -Math.sin(radians), Math.cos(radians), 0, 0], step.origin)
  }
  if ("scale" in step) {
    const [sx, sy] = typeof step.scale === "number" ? [step.scale, step.scale] : step.scale
    return about([sx, 0, 0, sy, 0, 0], step.origin)
  }
  return step.matrix
}

const kappa = 0.55228475

const ellipsePath = (cx: number, cy: number, rx: number, ry: number): string => {
  const kx = rx * kappa
  const ky = ry * kappa
  return Arr.join([
    `${num(cx + rx)} ${num(cy)} m`,
    `${num(cx + rx)} ${num(cy + ky)} ${num(cx + kx)} ${num(cy + ry)} ${num(cx)} ${num(cy + ry)} c`,
    `${num(cx - kx)} ${num(cy + ry)} ${num(cx - rx)} ${num(cy + ky)} ${num(cx - rx)} ${num(cy)} c`,
    `${num(cx - rx)} ${num(cy - ky)} ${num(cx - kx)} ${num(cy - ry)} ${num(cx)} ${num(cy - ry)} c`,
    `${num(cx + kx)} ${num(cy - ry)} ${num(cx + rx)} ${num(cy - ky)} ${num(cx + rx)} ${num(cy)} c`,
    "h"
  ], " ")
}

const rectPath = (x: number, y: number, w: number, h: number, radius: number | undefined): string => {
  const rad = radius === undefined ? 0 : Num.clamp(radius, { minimum: 0, maximum: Math.min(w, h) / 2 })
  if (!(rad > 0)) return `${num(x)} ${num(y)} ${num(w)} ${num(h)} re`
  const k = rad * kappa
  return Arr.join([
    `${num(x + rad)} ${num(y)} m`,
    `${num(x + w - rad)} ${num(y)} l`,
    `${num(x + w - rad + k)} ${num(y)} ${num(x + w)} ${num(y + rad - k)} ${num(x + w)} ${num(y + rad)} c`,
    `${num(x + w)} ${num(y + h - rad)} l`,
    `${num(x + w)} ${num(y + h - rad + k)} ${num(x + w - rad + k)} ${num(y + h)} ${num(x + w - rad)} ${num(y + h)} c`,
    `${num(x + rad)} ${num(y + h)} l`,
    `${num(x + rad - k)} ${num(y + h)} ${num(x)} ${num(y + h - rad + k)} ${num(x)} ${num(y + h - rad)} c`,
    `${num(x)} ${num(y + rad)} l`,
    `${num(x)} ${num(y + rad - k)} ${num(x + rad - k)} ${num(y)} ${num(x + rad)} ${num(y)} c`,
    "h"
  ], " ")
}

const segmentsPath = (segments: ReadonlyArray<PathSegment>): string => {
  const parts: Array<string> = []
  let x = 0
  let y = 0
  let startX = 0
  let startY = 0
  for (const seg of segments) {
    switch (seg.cmd) {
      case "M":
        parts.push(`${num(seg.x)} ${num(seg.y)} m`)
        x = startX = seg.x
        y = startY = seg.y
        break
      case "L":
        parts.push(`${num(seg.x)} ${num(seg.y)} l`)
        x = seg.x
        y = seg.y
        break
      case "C":
        parts.push(`${num(seg.x1)} ${num(seg.y1)} ${num(seg.x2)} ${num(seg.y2)} ${num(seg.x)} ${num(seg.y)} c`)
        x = seg.x
        y = seg.y
        break
      case "Q": {
        const c = quadratic(x, y, seg.x1, seg.y1, seg.x, seg.y)
        if (c.cmd === "C") parts.push(`${num(c.x1)} ${num(c.y1)} ${num(c.x2)} ${num(c.y2)} ${num(c.x)} ${num(c.y)} c`)
        x = seg.x
        y = seg.y
        break
      }
      case "Z":
        parts.push("h")
        x = startX
        y = startY
        break
    }
  }
  return Arr.join(parts, " ")
}

/** The path operators that trace a shape. */
const shapePath = (shape: ClipShape): string => {
  switch (shape.op) {
    case "rect":
      return rectPath(shape.x, shape.y, shape.width, shape.height, shape.radius)
    case "circle":
      return ellipsePath(shape.cx, shape.cy, shape.r, shape.r)
    case "ellipse":
      return ellipsePath(shape.cx, shape.cy, shape.rx, shape.ry)
    case "polygon":
      return shape.points.length === 0 ? "" : Arr.join([
        ...Arr.map(shape.points, ([px, py], i) => `${num(px)} ${num(py)} ${i === 0 ? "m" : "l"}`),
        "h"
      ], " ")
    case "path": {
      if (shape.d !== undefined && shape.segments !== undefined) {
        throw textError("A PDF path takes segments or d, not both")
      }
      if (shape.d === undefined) return segmentsPath(shape.segments ?? [])
      return segmentsPath(parseSvgPath(shape.d))
    }
  }
}

const strokeOps = (style: {
  readonly stroke?: string | undefined
  readonly lineWidth?: number | undefined
  readonly dash?: ReadonlyArray<number> | undefined
  readonly lineCap?: "butt" | "round" | "square" | undefined
  readonly lineJoin?: "miter" | "round" | "bevel" | undefined
  readonly miterLimit?: number | undefined
}): ReadonlyArray<string> => {
  if (style.stroke === undefined) return []
  const parts = [`${hexToRgb(style.stroke)} RG ${num(style.lineWidth ?? 1)} w`]
  if (style.dash !== undefined && style.dash.length > 0) parts.push(`[${Arr.join(Arr.map(style.dash, num), " ")}] 0 d`)
  if (style.lineCap !== undefined) parts.push(`${style.lineCap === "butt" ? 0 : style.lineCap === "round" ? 1 : 2} J`)
  if (style.lineJoin !== undefined) {
    parts.push(`${style.lineJoin === "miter" ? 0 : style.lineJoin === "round" ? 1 : 2} j`)
  }
  if (style.miterLimit !== undefined) parts.push(`${num(style.miterLimit)} M`)
  return parts
}

const paintShape = (state: EncoderState, res: Resources, path: string, style: ShapeStyle): string => {
  // A shape with no path draws nothing
  if (path.length === 0) return ""
  const parts: Array<string> = ["q"]
  const gs = opacityResource(
    state,
    res,
    style.fillOpacity ?? style.opacity ?? 1,
    style.strokeOpacity ?? style.opacity ?? 1
  )
  if (gs !== undefined) parts.push(`/${gs} gs`)
  const evenOdd = style.fillRule === "evenodd"
  const { fill, stroke } = style
  if (fill !== undefined && typeof fill !== "string") {
    const shading = shadingResource(state, res, fill)
    parts.push(`q ${path} ${evenOdd ? "W*" : "W"} n /${shading} sh Q`)
    if (stroke !== undefined) parts.push(...strokeOps(style), `${path} S`)
  } else {
    if (fill !== undefined) parts.push(`${hexToRgb(fill)} rg`)
    parts.push(...strokeOps(style))
    const paint = fill !== undefined && stroke !== undefined
      ? (evenOdd ? "B*" : "B")
      : fill !== undefined
      ? (evenOdd ? "f*" : "f")
      : stroke !== undefined
      ? "S"
      : "n"
    parts.push(`${path} ${paint}`)
  }
  parts.push("Q")
  return Arr.join(parts, " ")
}

/** Writes laid-out lines, each at the frame `lineFrame` gives it, and records their links. */
const writeLines = (
  state: EncoderState,
  res: Resources,
  ctm: Matrix,
  lines: ReadonlyArray<Line<FontRef>>,
  lineFrame: (line: Line<FontRef>, index: number) => Matrix,
  opacity = 1
): ReadonlyArray<string> => {
  const writer = textWriter(state, res, opacity)
  return Arr.flatMap(lines, (line, i) => {
    const frame = lineFrame(line, i)
    const written = writeLine(line, frame, writer, ctm)
    for (const link of written.links) {
      res.links.push({ rect: pageRect(multiply(frame, ctm), link.x, link.y, link.width, link.height), url: link.url })
    }
    return written.ops
  })
}

const settingIn = (state: EncoderState, mode: WritingMode | undefined, room?: Room): Setting =>
  makeSetting((name) => state.customFonts.get(name)?.face, mode, room)

const drawOps = (
  state: EncoderState,
  res: Resources,
  ops: ReadonlyArray<DrawOp>,
  frame: DrawFrame
): Effect.Effect<ReadonlyArray<string>, OfficeError> =>
  Effect.forEach(ops, (op) => drawOp(state, res, op, frame), { concurrency: 1 })

const drawOp = (
  state: EncoderState,
  res: Resources,
  op: DrawOp,
  frame: DrawFrame
): Effect.Effect<string, OfficeError> =>
  Effect.gen(function*() {
    switch (op.op) {
      case "rect":
      case "circle":
      case "ellipse":
      case "polygon":
      case "path":
        return paintShape(state, res, shapePath(op), op)
      case "line": {
        const parts: Array<string> = ["q"]
        const gs = opacityResource(state, res, op.opacity ?? 1, op.opacity ?? 1)
        if (gs !== undefined) parts.push(`/${gs} gs`)
        parts.push(...strokeOps(op), `${num(op.x1)} ${num(op.y1)} m ${num(op.x2)} ${num(op.y2)} l S`, "Q")
        return Arr.join(parts, " ")
      }
      case "text": {
        const text = resolveText(op.text, op, { size: 10, color: "0F172A" }, settingIn(state, op.writingMode))
        const laid = layoutRuns(text.runs, {
          lineHeight: op.lineHeight ?? 1.35,
          direction: op.direction,
          empty: text.empty
        })
        const radians = ((op.rotate ?? 0) * Math.PI) / 180
        const cos = Math.cos(radians)
        const sin = Math.sin(radians)
        const origin: Matrix = frame.flipped ? [cos, sin, sin, -cos, op.x, op.y] : [cos, sin, -sin, cos, op.x, op.y]
        // The first baseline sits at x, y; later lines go down from it, or to a side
        const first = laid.lines[0]!
        let top = 0
        const lines = writeLines(state, res, frame.ctm, laid.lines, (line) => {
          const down = top + line.baseline - first.baseline
          top += line.height
          const dx = op.align === "right" ? -line.width : op.align === "center" ? -line.width / 2 : 0
          return op.writingMode === undefined || !isVertical(op.writingMode)
            ? multiply([1, 0, 0, 1, dx, -down], origin)
            : multiply([0, -1, 1, 0, op.writingMode === "vertical-rl" ? -down : down, -dx], origin)
        }, op.opacity)
        const gs = opacityResource(state, res, op.opacity ?? 1, op.opacity ?? 1)
        return Arr.join(["q", ...(gs === undefined ? [] : [`/${gs} gs`]), ...lines, "Q"], " ")
      }
      case "textBox": {
        const text = resolveText(op.text, op, { size: 10, color: "0F172A" }, settingIn(state, op.writingMode))
        const isDown = op.writingMode !== undefined && isVertical(op.writingMode)
        const [along, across] = isDown ? [op.height, op.width] : [op.width, op.height]
        const options = {
          width: along,
          lineHeight: op.lineHeight ?? 1.35,
          align: op.align,
          direction: op.direction,
          empty: text.empty
        }
        const all = layoutRuns(text.runs, options)
        const laid = op.overflow === "clip" || op.overflow === "ellipsis"
          ? fitLines(text.runs, all, options, across, op.overflow === "ellipsis")
          : all
        const share = op.valign === "middle" ? 0.5 : op.valign === "bottom" ? 1 : 0
        let down = (across - laid.height) * share
        const lines = writeLines(state, res, frame.ctm, laid.lines, (line) => {
          const baseline = down + line.baseline
          down += line.height
          const start = alignOffset(line, along, op.align)
          if (isDown) {
            const middle = op.x + (op.writingMode === "vertical-rl" ? op.width - baseline : baseline)
            return frame.flipped ? [0, 1, 1, 0, middle, op.y + start] : [0, -1, 1, 0, middle, op.y + op.height - start]
          }
          const x = op.x + start
          return frame.flipped ? [1, 0, 0, -1, x, op.y + baseline] : [1, 0, 0, 1, x, op.y + op.height - baseline]
        }, op.opacity)
        const gs = opacityResource(state, res, op.opacity ?? 1, op.opacity ?? 1)
        return Arr.join(["q", ...(gs === undefined ? [] : [`/${gs} gs`]), ...lines, "Q"], " ")
      }
      case "image": {
        const info = inspectImage(op.bytes)
        const name = yield* imageResource(state, res, op.bytes)
        const fit = op.fit ?? "contain"
        const scale = fit === "contain"
          ? Math.min(op.width / info.width, op.height / info.height)
          : Math.max(op.width / info.width, op.height / info.height)
        const width = fit === "fill" ? op.width : info.width * scale
        const height = fit === "fill" ? op.height : info.height * scale
        const across = op.align === "left" ? 0 : op.align === "right" ? 1 : 0.5
        const down = op.valign === "top" ? 0 : op.valign === "bottom" ? 1 : 0.5
        const x = op.x + (op.width - width) * across
        const placement: Matrix = frame.flipped
          ? [width, 0, 0, -height, x, op.y + (op.height - height) * down + height]
          : [width, 0, 0, height, x, op.y + (op.height - height) * (1 - down)]
        const parts: Array<string> = ["q"]
        const gs = opacityResource(state, res, op.opacity ?? 1, op.opacity ?? 1)
        if (gs !== undefined) parts.push(`/${gs} gs`)
        if (fit === "cover") parts.push(`${rectPath(op.x, op.y, op.width, op.height, undefined)} W n`)
        parts.push(`${matrixOps(placement)} cm /${name} Do`, "Q")
        return Arr.join(parts, " ")
      }
      case "link": {
        res.links.push({ rect: pageRect(frame.ctm, op.x, op.y, op.width, op.height), url: op.url })
        return ""
      }
      case "group": {
        const parts: Array<string> = ["q"]
        let ctm = frame.ctm
        for (const step of op.transform ?? []) {
          const m = transformMatrix(step)
          if (!Arr.every(m, Number.isFinite)) throw textError("A PDF drawing transform must be made of finite numbers")
          parts.push(`${matrixOps(m)} cm`)
          ctm = multiply(m, ctm)
        }
        if (op.clip !== undefined) {
          // Clipping to a shape with no path leaves nothing to see
          const clip = shapePath(op.clip)
          parts.push(clip.length === 0 ? "0 0 0 0 re W n" : `${clip} ${op.clip.fillRule === "evenodd" ? "W*" : "W"} n`)
        }
        const children = yield* drawOps(state, res, op.ops, { ctm, flipped: frame.flipped })
        parts.push(...children, "Q")
        return Arr.join(parts, " ")
      }
    }
  })

/** Draws a drawing block in the space `place` leads from, which `frame` leads to the page from. */
const drawingOps = (
  state: EncoderState,
  res: Resources,
  block: Drawing,
  place: Matrix,
  frame: Matrix
): Effect.Effect<string, OfficeError> => {
  const flipped = block.origin === "top-left"
  const own = flipped ? multiply([1, 0, 0, -1, 0, block.height], place) : place
  return Effect.map(
    drawOps(state, res, block.ops, { ctm: multiply(own, frame), flipped }),
    (ops) => Arr.join([`q ${matrixOps(own)} cm`, ...ops, "Q"], "\n")
  )
}

const renderStamps = (
  state: EncoderState,
  res: Resources,
  stamps: ReadonlyArray<PlacedStamp>,
  page: PageItem
): Effect.Effect<ReadonlyArray<string>, OfficeError> =>
  Effect.gen(function*() {
    const out: Array<string> = []
    for (const s of stamps) {
      const { height, matrix, width } = s.placement ?? placementOf(page)
      const frame: DrawFrame = { ctm: matrix, flipped: false }
      out.push(`q ${matrixOps(matrix)} cm`)
      if (s.text !== undefined && s.text.length > 0) {
        const watermark = yield* drawOp(state, res, {
          op: "text",
          text: s.text,
          x: s.x ?? width * 0.22,
          y: s.y ?? height * 0.42,
          size: s.size ?? 42,
          bold: true,
          color: s.color ?? "64748B",
          rotate: s.rotate ?? 0,
          opacity: s.opacity ?? 0.3
        }, frame)
        out.push(watermark)
      }
      if (s.ops !== undefined) {
        const drawn = yield* drawOps(state, res, s.ops, frame)
        out.push(...drawn)
      }
      out.push("Q")
    }
    return out
  })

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
      const space = info.channels === 1 ? "DeviceGray" : info.channels === 4 ? "DeviceCMYK" : "DeviceRGB"
      const id = alloc(
        state,
        pdfStream(
          [
            ["Type", pdfName("XObject")],
            ["Subtype", pdfName("Image")],
            ["Width", info.width],
            ["Height", info.height],
            ["ColorSpace", pdfName(space)],
            ["BitsPerComponent", 8],
            ...(info.channels === 4 && info.adobe === true
              ? [["Decode", pdfArray([1, 0, 1, 0, 1, 0, 1, 0])] as const]
              : []),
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

const finalizeCustomFont = (
  state: EncoderState,
  custom: CustomFontState
): Effect.Effect<void, OfficeError> =>
  Effect.gen(function*() {
    const { font, used, usedUpright } = custom.face
    const parsed = yield* Effect.try({ try: () => drawableFont(font), catch: fontError })
    const scale = 1000 / parsed.unitsPerEm
    const toPdfUnits = (v: number) => Math.round(v * scale)

    const codes = Arr.sort([...used.keys()], Num.Order)
    // Glyphs that stand for more than one text have codes past the last glyph
    const extra = Arr.map(Arr.filter(codes, (code) => code >= parsed.numGlyphs), (code) => used.get(code)!.glyph)
    const glyphs = new Set(Arr.map([...used.values()], (item) => item.glyph))
    const widthEntries: Array<PdfValue> = []
    for (const code of codes) {
      widthEntries.push(code, pdfArray([toPdfUnits(parsed.advanceWidths[used.get(code)!.glyph] ?? 0)]))
    }

    let fontFileKey: "FontFile2" | "FontFile3"
    let fontFileId: number
    let cidSubtype: "CIDFontType2" | "CIDFontType0"
    let glyphMap: PdfValue = pdfName("Identity")
    const baseName = `EOFFCE+${parsed.postScriptName}`

    if (parsed.format === "truetype") {
      const subsetBytes = subsetFont(parsed, glyphs, new Map(), false)
      const compressed = yield* deflateZlib(subsetBytes)
      fontFileKey = "FontFile2"
      cidSubtype = "CIDFontType2"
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
      if (extra.length > 0) {
        const map = new Uint8Array((parsed.numGlyphs + extra.length) * 2)
        const view = new DataView(map.buffer)
        for (let glyph = 0; glyph < parsed.numGlyphs; glyph++) view.setUint16(glyph * 2, glyph)
        for (const [i, glyph] of extra.entries()) view.setUint16((parsed.numGlyphs + i) * 2, glyph)
        const packed = yield* deflateZlib(map)
        glyphMap = pdfRef(alloc(state, pdfStream([["Filter", pdfName("FlateDecode")]], packed)))
      }
    } else {
      const whole = tableOf(parsed, "CFF ")!
      const cff = subsetCff(whole, parsed.numGlyphs, glyphs, extra) ?? whole
      const compressed = yield* deflateZlib(cff)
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
    if (usedUpright.size > 0) {
      const { shaping } = parsed
      const upright = Arr.sort(Arr.fromIterable(usedUpright), Num.Order)
      const entries = Arr.flatMap(upright, (code): ReadonlyArray<PdfValue> => {
        const { glyph } = used.get(code)!
        const [x, y] = shaping.vOrigin(glyph)
        return [code, pdfArray(Arr.map([shaping.vAdvance(glyph), x, y], (value) => Num.round(value * scale, 3)))]
      })
      cidFontEntries.push(["W2", pdfArray(entries)])
    }
    if (cidSubtype === "CIDFontType2") {
      cidFontEntries.push(["CIDToGIDMap", glyphMap])
    }
    const cidFontId = alloc(state, pdfDict(cidFontEntries))

    const cmapRaw = buildToUnicodeCmap(new Map(Arr.map([...used], ([code, item]) => [code, item.text] as const)))
    const cmapCompressed = yield* deflateZlib(cmapRaw)
    const toUnicodeId = alloc(state, pdfStream([["Filter", pdfName("FlateDecode")]], cmapCompressed))

    const written = (id: number, encoding: "Identity-H" | "Identity-V") =>
      state.objects.set(
        id,
        pdfDict([
          ["Type", pdfName("Font")],
          ["Subtype", pdfName("Type0")],
          ["BaseFont", pdfName(baseName)],
          ["Encoding", pdfName(encoding)],
          ["DescendantFonts", pdfArray([pdfRef(cidFontId)])],
          ["ToUnicode", pdfRef(toUnicodeId)]
        ])
      )
    written(custom.type0Id, "Identity-H")
    if (custom.verticalId !== undefined) written(custom.verticalId, "Identity-V")
  })

/** Writes the fonts of glyphs in color, whose glyphs are small drawings (Type 3). */
const writeColoredFonts = Effect.fnUntraced(function*(
  state: EncoderState,
  { coloredIds, face: { font, usedColors } }: CustomFontState
) {
  if (usedColors.length === 0) return
  const colors = colorsOf(font)
  const stream = Effect.fnUntraced(function*(
    entries: ReadonlyArray<readonly [string, PdfValue]>,
    data: Uint8Array
  ) {
    const packed = yield* deflateZlib(data)
    return alloc(state, pdfStream([...entries, ["Filter", pdfName("FlateDecode")]], packed))
  })
  const resources = state.nextId++
  const writer = paintWriter({
    add: (value) => alloc(state, value),
    stream,
    picture: (bytes) => ensureImage(state, bytes),
    resources
  })
  // Numbers in a file have too few digits for the size of a unit, so units are a thousandth of the text
  const scale = 1000 / font.unitsPerEm
  const widthOf = (glyph: number): number => Num.round((font.advanceWidths[glyph] ?? 0) * scale, 4)
  // The same drawing for text of every color, unless it takes that color
  const drawings = new Map<string, number>()
  for (const [index, codes] of Arr.chunksOf(usedColors, coloredFontSize).entries()) {
    const id = coloredIds[index]
    if (id === undefined) continue
    const box = { x0: 0, y0: 0, x1: 0, y1: 0 }
    const programs: Array<readonly [string, PdfValue]> = []
    for (const [code, { color, glyph, opacity }] of codes.entries()) {
      const [red = 0, green = 0, blue = 0] = Arr.map(colorComponents(color), (part) => part * 255)
      const read = yield* colors.read(glyph, { red, green, blue, alpha: 1 })
      const paints = scaled(read, scale)
      const bounds = boundsOf(paints)
      if (bounds !== undefined) {
        box.x0 = Math.min(box.x0, Math.floor(bounds.x0))
        box.y0 = Math.min(box.y0, Math.floor(bounds.y0))
        box.x1 = Math.max(box.x1, Math.ceil(bounds.x1))
        box.y1 = Math.max(box.y1, Math.ceil(bounds.y1))
      }
      const painted = yield* writer.write(paints, opacity)
      const content = `${widthOf(glyph)} 0 d0\n${painted}`
      let drawing = drawings.get(content)
      if (drawing === undefined) {
        drawing = yield* stream([], utf8Encode(content))
        drawings.set(content, drawing)
      }
      programs.push([`g${code}`, pdfRef(drawing)])
    }
    const texts = yield* deflateZlib(
      buildToUnicodeCmap(new Map(Arr.map(codes, ({ text }, code) => [code, text] as const)), 1)
    )
    state.objects.set(
      id,
      pdfDict([
        ["Type", pdfName("Font")],
        ["Subtype", pdfName("Type3")],
        ["FontBBox", pdfArray([box.x0, box.y0, box.x1, box.y1])],
        ["FontMatrix", pdfArray([0.001, 0, 0, 0.001, 0, 0])],
        ["CharProcs", pdfDict(programs)],
        [
          "Encoding",
          pdfDict([
            ["Type", pdfName("Encoding")],
            ["Differences", pdfArray([0, ...Arr.map(codes, (_, code) => pdfName(`g${code}`))])]
          ])
        ],
        ["FirstChar", 0],
        ["LastChar", codes.length - 1],
        ["Widths", pdfArray(Arr.map(codes, ({ glyph }) => widthOf(glyph)))],
        ["Resources", pdfRef(resources)],
        ["ToUnicode", pdfRef(alloc(state, pdfStream([["Filter", pdfName("FlateDecode")]], texts)))]
      ])
    )
  }
  state.objects.set(resources, writer.resources())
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

/** A link annotation object for a link: a URL, or `#page:N` resolved once every page has an id. */
const linkAnnotation = (state: EncoderState, annot: LinkAnnotation): number => {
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
    return annotId
  }
  return alloc(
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
}

const tableTextSize = 9.2
const tableLineHeight = 1.3
const tablePadX = 6
const tablePadY = 5

/** A table cell's text, resolved in the style of its row. */
const cellText = (
  raw: Content | TableCell | undefined,
  isHeader: boolean,
  defaultColor: string,
  setting: Setting
): ResolvedText => {
  const tc = raw !== undefined && isTableCell(raw) ? raw : undefined
  const content: Content = raw === undefined ? "" : tc === undefined ? raw as Content : tc.text
  const base: TextStyle = tc === undefined ? { bold: isHeader } : { ...tc, bold: tc.bold ?? isHeader }
  return resolveText(content, base, { size: tableTextSize, color: defaultColor }, setting)
}

const isTableCell = (cell: Content | TableCell): cell is TableCell =>
  typeof cell !== "string" && "_tag" in cell && cell._tag === "TableCell"

const paragraphPadding = (block: Paragraph) =>
  block.fill !== undefined || block.leftBorder !== undefined ? { x: 10, y: 6 } : { x: 0, y: 0 }

/** A paragraph's text laid out across `width` (the content width, before its padding). */
const layoutParagraph = (
  block: Paragraph,
  width: number,
  setting: Setting
) => {
  const text = resolveText(block.text, block, { size: 10, color: "1E293B" }, setting)
  const laid = layoutRuns(text.runs, {
    width: width - paragraphPadding(block).x * 2,
    indent: block.indent,
    lineHeight: block.lineHeight ?? 1.35,
    align: block.align,
    direction: block.direction,
    starts: startOf(block),
    empty: text.empty,
    endsParagraph: !carriesOn(block)
  })
  return { text, laid }
}

const listTextSize = 10
const listIndent = 16

const layoutListItem = (
  block: List,
  item: Content,
  width: number,
  setting: Setting
) => {
  const text = resolveText(item, {}, { size: listTextSize, color: "1E293B" }, setting)
  return layoutRuns(text.runs, {
    width: width - listIndent,
    lineHeight: 1.35,
    direction: block.direction,
    empty: text.empty
  })
}

// -- Boxes ----------------------------------------------------------------------

/** The space a block keeps from its neighbors in a column: on a page, in a flow, in a box. */
const spacingOf = (block: Block): { readonly before: number; readonly after: number } => {
  switch (block._tag) {
    case "Paragraph":
      return { before: block.spaceBefore ?? 0, after: block.spaceAfter ?? 7 }
    case "List":
      return { before: 0, after: block.items.length === 0 ? 5 : 8 }
    case "Table":
      return { before: 0, after: 10 }
    case "Image":
    case "Drawing":
      return { before: 0, after: block.spaceAfter ?? 10 }
    case "Rule":
      return { before: block.spaceBefore ?? 4, after: block.spaceAfter ?? 10 }
    case "Box":
      return { before: block.spaceBefore ?? 0, after: block.spaceAfter ?? 0 }
  }
}

/** The width and height of something on the page as they are laid out: along the lines, and across them. */
const turnSize = ({ height, width }: Room, mode: WritingMode): Room =>
  isVertical(mode) ? { width: height, height: width } : { width, height }

/** The size an image is laid out at, no longer than the lines are unless it was given a size. */
const imageSize = (block: Image, length: number, mode: WritingMode): Room => {
  const info = inspectImage(block.bytes)
  if (block.width !== undefined || block.height !== undefined) {
    const width = block.width ?? block.height! * (info.width / info.height)
    return turnSize({ width, height: block.height ?? width * (info.height / info.width) }, mode)
  }
  const natural = turnSize(info, mode)
  const along = Math.min(length, natural.width * 0.75)
  return { width: along, height: along * (natural.height / natural.width) }
}

const drawingSize = (block: Drawing, mode: WritingMode): Room => turnSize(block, mode)

const tableWidths = (block: Table, width: number, budget?: { remaining: number }): ReadonlyArray<number> => {
  const cols = tableColumnCount(block, budget)
  return Arr.makeBy(cols, (c) => block.widths?.[c] ?? width / cols)
}

/** A cell with its text laid out, `x` from the left of the table. */
interface LaidCell extends GridCell {
  readonly x: number
  readonly width: number
  readonly isHeader: boolean
  readonly align: "left" | "center" | "right" | "justify" | undefined
  readonly content:
    | { readonly _tag: "Text"; readonly spans: ReadonlyArray<Span>; readonly lines: ReadonlyArray<Line<FontRef>> }
    /** The blocks of the cell in a box, which the box layout places and splits. */
    | { readonly _tag: "Blocks"; readonly box: Box }
  /** The height of the text or blocks, before the cell's padding. */
  readonly contentHeight: number
}

interface LaidTable {
  readonly headerRows: number
  /** The heights of the rows that fit. */
  readonly heights: ReadonlyArray<number>
  /** The cells that start in each row, for the rows that fit and the first that doesn't. */
  readonly rows: ReadonlyArray<ReadonlyArray<LaidCell>>
}

/** The color of the bullets and numbers of a list in a cell, which are not part of its items. */
const markerColor: unique symbol = Symbol.for("effect-office/Pdf/markerColor")

const markerColorOf = (block: List): string =>
  Predicate.hasProperty(block, markerColor) && typeof block[markerColor] === "string" ? block[markerColor] : "0F172A"

const cellBox = (children: ReadonlyArray<Block>): Box => ({ _tag: "Box", children })

/** A block in a cell, with the cell's text style and alignment where it has none of its own. */
const inCell = (block: Block, style: TextStyle, align: LaidCell["align"]): Block => {
  switch (block._tag) {
    case "Paragraph":
      return { ...block, ...mergeStyle(style, block), align: block.align ?? align }
    case "List":
      return {
        ...block,
        ...(style.color === undefined ? {} : { [markerColor]: style.color }),
        items: Arr.map(
          block.items,
          (item) => Arr.map(spansOf(item), (span): Span => ({ ...span, ...mergeStyle(style, span) }))
        )
      }
    case "Image":
    case "Drawing":
      return align === undefined || align === "justify" ? block : { ...block, align: block.align ?? align }
    case "Box":
      return { ...block, children: Arr.map(block.children, (child) => inCell(child, style, align)) }
    case "Table":
    case "Rule":
      return block
  }
}

/** Lays out a table's rows as the page draws them: as many as fit in `limit`, and at least `least`. */
const layTable = (
  block: Table,
  widths: ReadonlyArray<number>,
  setting: Setting,
  limit: number = Number.POSITIVE_INFINITY,
  least = 0
): LaidTable => {
  const headerRows = headerRowCount(block)
  const lefts = [0]
  for (const width of widths) lefts.push(lefts[lefts.length - 1]! + width)
  const place = cellPlacer(block, widths.length)
  const layCell = (cell: GridCell): LaidCell => {
    const tc = cell.raw !== undefined && isTableCell(cell.raw) ? cell.raw : undefined
    const isHeader = cell.row < headerRows
    const start = lefts[cell.column]!
    const end = lefts[cell.column + cell.colSpan]!
    const x = block.direction === "rtl" ? lefts[lefts.length - 1]! - end : start
    const width = end - start
    const align = tc?.align
    const color = isHeader ? block.headerColor ?? "FFFFFF" : "1E293B"
    const inner = Math.max(20, width - tablePadX * 2)
    if (tc?.blocks !== undefined) {
      const style = mergeStyle({ size: tableTextSize, color, bold: isHeader }, tc)
      const box = cellBox(Arr.map(tc.blocks, (child) => inCell(child, style, tc.align)))
      const contentHeight = layout(engineOf(setting), box, inner, undefined).height
      return { ...cell, x, width, isHeader, align, content: { _tag: "Blocks", box }, contentHeight }
    }
    const text = cellText(cell.raw, isHeader, color, setting)
    const laid = layoutRuns(text.runs, {
      width: inner,
      lineHeight: tableLineHeight,
      align,
      direction: tc?.direction ?? block.direction,
      starts: tc === undefined ? undefined : startOf(tc),
      empty: text.empty,
      endsParagraph: tc === undefined || !carriesOn(tc)
    })
    return {
      ...cell,
      x,
      width,
      isHeader,
      align,
      content: { _tag: "Text", spans: text.spans, lines: laid.lines },
      contentHeight: laid.height
    }
  }
  const rows: Array<ReadonlyArray<LaidCell>> = []
  /** The cells over several rows, by the last of them. */
  const ending = new Map<number, Array<LaidCell>>()
  let heights: Array<number> = []
  let total = 0
  for (let row = 0; row < block.rows.length; row++) {
    const cells = Arr.map(place(row), layCell)
    rows.push(cells)
    let textHeight = tableTextSize * tableLineHeight
    for (const cell of cells) {
      if (cell.rowSpan === 1) {
        textHeight = Math.max(textHeight, cell.contentHeight)
        continue
      }
      const last = row + cell.rowSpan - 1
      const others = ending.get(last)
      if (others === undefined) ending.set(last, [cell])
      else others.push(cell)
    }
    const height = textHeight + tablePadY * 2
    total += height
    if (total > limit && row >= least) break
    const ends = ending.get(row)
    if (ends === undefined) {
      heights.push(height)
      continue
    }
    // Rows grow to hold the cells that span them, those over the fewest rows first
    const grown = [...heights, height]
    for (const cell of Arr.sortBy(Order.mapInput(Num.Order, (c: LaidCell) => c.rowSpan))(ends)) {
      let spanned = 0
      for (let r = cell.row; r <= row; r++) spanned += grown[r]!
      const needed = cell.contentHeight + tablePadY * 2
      if (needed <= spanned) continue
      for (let r = cell.row; r <= row; r++) grown[r] = grown[r]! * needed / spanned
      total += needed - spanned
    }
    if (total > limit && row >= least) break
    heights = grown
  }
  return { headerRows, heights, rows }
}

const tableHeight = (block: Table, width: number, setting: Setting): number =>
  Num.sumAll(layTable(block, tableWidths(block, width), setting).heights)

/**
 * The width a table needs so nothing wraps (`max`), or so no word breaks. Columns without a
 * set width are each drawn an equal part of the table, so the widest one decides.
 */
const tableIntrinsic = (block: Table, setting: Setting, max: boolean): number => {
  const cols = tableColumnCount(block)
  const natural = Arr.makeBy(cols, () => 0)
  const headerRows = headerRowCount(block)
  const place = cellPlacer(block, cols)
  for (let row = 0; row < block.rows.length; row++) {
    for (const cell of place(row)) {
      if (cell.colSpan > 1) continue
      if (cell.raw !== undefined && isTableCell(cell.raw) && cell.raw.blocks !== undefined) {
        const style = mergeStyle({ size: tableTextSize, bold: row < headerRows }, cell.raw)
        const box = cellBox(Arr.map(cell.raw.blocks, (child) => inCell(child, style, undefined)))
        const engine = engineOf(setting)
        const width = max ? engine.maxContent(box) : engine.minContent(box)
        natural[cell.column] = Math.max(natural[cell.column]!, Math.max(20, width) + tablePadX * 2)
        continue
      }
      const text = cellText(cell.raw, row < headerRows, "1E293B", setting)
      const width = max
        ? layoutRuns(text.runs, { lineHeight: tableLineHeight, empty: text.empty }).width
        : minContentWidth(text.runs)
      natural[cell.column] = Math.max(natural[cell.column]!, Math.max(20, width) + tablePadX * 2)
    }
  }
  const set = Arr.makeBy(cols, (c) => block.widths?.[c])
  const setCount = Arr.filter(set, Predicate.isNotUndefined).length
  const setWidth = Num.sumAll(Arr.map(set, (width) => width ?? 0))
  const widest = Arr.reduce(natural, 0, (m, width, c) => set[c] === undefined ? Math.max(m, width) : m)
  return Math.max(widest * cols, setWidth * cols / Math.max(1, setCount))
}

const leafHeight = (block: Block, width: number, setting: Setting): number => {
  switch (block._tag) {
    case "Paragraph":
      return layoutParagraph(block, width, setting).laid.height + paragraphPadding(block).y * 2
    case "List":
      return Num.sumAll(Arr.map(block.items, (item) => layoutListItem(block, item, width, setting).height)) +
        3 * Math.max(0, block.items.length - 1)
    case "Table":
      return tableHeight(block, width, setting)
    case "Image":
      return imageSize(block, width, setting.mode).height
    case "Drawing":
      return drawingSize(block, setting.mode).height
    case "Rule":
    case "Box":
      return 0
  }
}

const leafIntrinsic = (block: Block, setting: Setting, max: boolean): number => {
  switch (block._tag) {
    case "Paragraph": {
      const pad = paragraphPadding(block).x * 2
      if (max) return layoutParagraph(block, Number.POSITIVE_INFINITY, setting).laid.width + pad
      const text = resolveText(block.text, block, { size: 10, color: "1E293B" }, setting)
      return minContentWidth(text.runs, block.indent ?? 0) + pad
    }
    case "List":
      return Arr.reduce(block.items, 0, (widest, item) => {
        const text = resolveText(item, {}, { size: listTextSize, color: "1E293B" }, setting)
        const width = max
          ? layoutRuns(text.runs, { lineHeight: 1.35, empty: text.empty }).width
          : minContentWidth(text.runs)
        return Math.max(widest, width + listIndent)
      })
    case "Table":
      return tableIntrinsic(block, setting, max)
    case "Image":
      return imageSize(block, Number.POSITIVE_INFINITY, setting.mode).width
    case "Drawing":
      return drawingSize(block, setting.mode).width
    case "Rule":
    case "Box":
      return 0
  }
}

const splitParagraph = (
  block: Paragraph,
  width: number,
  available: number,
  force: boolean,
  setting: Setting
): BoxSplit | undefined => {
  const pad = paragraphPadding(block)
  const { laid, text } = layoutParagraph(block, width, setting)
  const lines = laid.lines
  let count = 0
  let height = 0
  while (count < lines.length && height + lines[count]!.height <= available - pad.y * 2 + 1e-6) {
    height += lines[count]!.height
    count++
  }
  if (count === 0) {
    if (!force) return undefined
    count = 1
  }
  if (count >= lines.length) return { head: block, tail: undefined }
  const last = lines[lines.length - 1]!
  const head = startingAt(lines[0]!, {
    ...block,
    text: sliceSpans(text.spans, lines[0]!.start, lines[count - 1]!.end),
    spaceAfter: 0
  })
  const tail = startingAt(lines[count]!, {
    ...block,
    text: sliceSpans(text.spans, lines[count]!.start, last.end),
    indent: 0,
    spaceBefore: 0
  })
  // A piece whose last line wrapped carries on; one that ends at a newline ends a paragraph
  const wraps = block.align === "justify" && !lines[count - 1]!.last
  return { head: wraps ? continued(head) : head, tail: carriesOn(block) ? continued(tail) : tail }
}

const splitList = (
  block: List,
  width: number,
  available: number,
  force: boolean,
  setting: Setting
): BoxSplit | undefined => {
  let count = 0
  let used = 0
  for (const item of block.items) {
    const height = layoutListItem(block, item, width, setting).height + (count === 0 ? 0 : 3)
    if (used + height > available + 1e-6) break
    used += height
    count++
  }
  if (count === 0) {
    if (!force) return undefined
    count = 1
  }
  if (count >= block.items.length) return { head: block, tail: undefined }
  const start = block.start ?? 1
  const head: List = { ...block, items: block.items.slice(0, count) }
  const tail: List = {
    ...block,
    items: block.items.slice(count),
    ...(block.kind === "number" ? { start: start + count } : {})
  }
  return { head, tail }
}

interface TableSplit {
  readonly head: Table
  /** The height of `head`. */
  readonly height: number
  readonly tail: Table | undefined
}

interface CellCut {
  readonly head: TableCell
  readonly tail: TableCell
  /** Whether all of the content is in `head`. */
  readonly whole: boolean
}

/**
 * Shares out the content of a cell that a page break crosses: what fits in `height` goes in
 * `head`, and with `force` at least a line does.
 */
const cutCell = (cell: LaidCell, height: number, force: boolean, setting: Setting): CellCut => {
  const { colSpan, content } = cell
  const own: Partial<TableCell> = cell.raw !== undefined && isTableCell(cell.raw) ? cell.raw : {}
  const available = height - tablePadY * 2
  if (content._tag === "Blocks") {
    const piece = (blocks: ReadonlyArray<Block>): TableCell => ({
      ...own,
      _tag: "TableCell",
      text: "",
      blocks,
      colSpan
    })
    const width = Math.max(20, cell.width - tablePadX * 2)
    const result = splitBox(engineOf(setting), content.box, width, undefined, available, force)
    if (result === undefined) return { head: piece([]), tail: piece(content.box.children), whole: false }
    const rest = result.tail === undefined ? [] : (result.tail as Box).children
    return { head: piece((result.head as Box).children), tail: piece(rest), whole: rest.length === 0 }
  }
  const { lines, spans } = content
  let count = 0
  let used = 0
  while (count < lines.length) {
    used += lines[count]!.height
    if (!(force && count === 0) && used > available + 1e-6) break
    count++
  }
  const piece = (from: number, to: number): TableCell => {
    const cell: TableCell = { ...own, _tag: "TableCell", colSpan, text: "" }
    return from >= to
      ? cell
      : startingAt(lines[from]!, { ...cell, text: sliceSpans(spans, lines[from]!.start, lines[to - 1]!.end) })
  }
  const whole = count === lines.length
  const head = piece(0, count)
  return {
    head: count > 0 && !whole && !lines[count - 1]!.last ? continued(head) : head,
    tail: piece(count, lines.length),
    whole
  }
}

/**
 * Gives out a long table some rows at a time, never parting rows that a cell joins. `flow`
 * copies the rows that are left on each page, which would take too long with all of them.
 */
const tableParts = (block: Table) => {
  const headerRows = headerRowCount(block)
  let next = 0
  let size = headerRows + 1000
  return {
    isEmpty: () => next === block.rows.length,
    /** The rows of `piece` and then more, at least as many as in the last part. */
    take: (piece: Table | undefined): Table => {
      const start = next
      const wanted = start + size
      size *= 2
      let reach = 0
      while (next < block.rows.length && (next < wanted || next < reach)) {
        for (const raw of block.rows[next]!) reach = Math.max(reach, next + cellRowSpan(raw))
        next++
      }
      next = Math.min(next, block.rows.length)
      if (start === 0 && next === block.rows.length) return block
      return {
        ...(piece ?? block),
        ...(headerRows === 0 ? {} : { header: headerRows }),
        rows: [...(piece?.rows ?? []), ...block.rows.slice(start, next)]
      }
    }
  }
}

/** A piece of a table with the columns of the whole, also when the widest row is in another piece. */
const withColumns = (piece: Table, widths: ReadonlyArray<number>): Table =>
  tableColumnCount(piece) === widths.length ? piece : { ...piece, widths }

/**
 * Splits a table where `available` ends, or gives nothing when none of it fits. Rows that a
 * cell joins stay together, unless they are taller than a whole `page` (when that is known)
 * or have a page to themselves (`force`). Then the table breaks between them, or inside a row
 * when not even one fits, and the text of the cells across the break is shared out.
 *
 * The pieces are not given `widths`, as `withColumns` reads every row and the rest of a long
 * table is split again for each page.
 */
const splitTable = (
  block: Table,
  widths: ReadonlyArray<number>,
  setting: Setting,
  options: { readonly available: number; readonly page?: number | undefined; readonly force: boolean }
): TableSplit | undefined => {
  const headerRows = headerRowCount(block)
  const limit = options.available + 1e-6
  let laid = layTable(block, widths, setting, limit)
  if (laid.heights.length <= headerRows && laid.heights.length < block.rows.length) {
    if (!options.force) return undefined
    laid = layTable(block, widths, setting, limit, headerRows + 1)
  }
  const { heights, rows } = laid
  const fitting = heights.length
  const heightOf = (from: number, to: number) => Num.sumAll(heights.slice(from, to))

  const header = block.rows.slice(0, headerRows)
  const piece = (rows: ReadonlyArray<ReadonlyArray<Content | TableCell>>): Table => ({
    ...block,
    rows,
    ...(headerRows === 0 ? {} : { header: headerRows })
  })
  const breakBefore = (row: number): TableSplit => ({
    head: piece(block.rows.slice(0, row)),
    height: heightOf(0, row),
    tail: piece([...header, ...block.rows.slice(row)])
  })
  // A cell cut short by one above it is written as wide as it is drawn: in the next piece it comes first
  const contentOf = ({ colSpan, raw = "" }: GridCell) =>
    isTableCell(raw) && raw.colSpan !== undefined ? { ...raw, colSpan } : raw

  if (fitting === headerRows + 1 && heightOf(0, fitting) > limit) {
    // Not one row fits on an empty page, so the first is split between its lines
    const cells = rows[headerRows]!
    const cuts = Arr.map(cells, (cell) => cutCell(cell, limit - heightOf(0, headerRows), true, setting))
    if (Arr.some(cells, (cell, i) => cell.rowSpan === 1 && !cuts[i]!.whole)) {
      const head = piece([...header, Arr.map(cuts, (cut) => ({ ...cut.head, rowSpan: 1 }))])
      const rest = Arr.map(cells, (cell, i) => ({ ...cuts[i]!.tail, rowSpan: cell.rowSpan }))
      return {
        head,
        height: Num.sumAll(layTable(head, widths, setting).heights),
        tail: piece([...header, rest, ...block.rows.slice(headerRows + 1)])
      }
    }
  }
  if (fitting === block.rows.length) return { head: block, height: heightOf(0, fitting), tail: undefined }

  // The last row that starts below every cell before it
  let together = headerRows
  let reach = headerRows
  for (let row = headerRows; row <= fitting; row++) {
    if (reach <= row) together = row
    for (const cell of rows[row]!) reach = Math.max(reach, row + cell.rowSpan)
  }
  if (together === fitting) return breakBefore(fitting)
  const joinedFit = () => {
    if (options.page === undefined) return true
    const rest: Table = { ...block, header: headerRows, rows: [...header, ...block.rows.slice(together)] }
    const laid = layTable(rest, widths, setting, options.page + 1e-6)
    let end = headerRows + 1
    for (let row = headerRows; row < Math.min(end, laid.rows.length); row++) {
      for (const cell of laid.rows[row]!) end = Math.max(end, row + cell.rowSpan)
    }
    return end <= laid.heights.length
  }
  if (joinedFit()) {
    if (together > headerRows) return breakBefore(together)
    if (!options.force) return undefined
  }

  // Break inside joined rows: each cell across the break keeps the lines that fit above it
  const headRows = Arr.fromIterable(block.rows.slice(0, fitting))
  const below: Array<{ readonly column: number; readonly content: Content | TableCell }> = Arr.map(
    rows[fitting]!,
    (cell) => ({ column: cell.column, content: contentOf(cell) })
  )
  for (let row = together; row < fitting; row++) {
    const cells = rows[row]!
    if (!Arr.some(cells, (cell) => row + cell.rowSpan > fitting)) continue
    headRows[row] = Arr.map(cells, (cell) => {
      if (row + cell.rowSpan <= fitting) return contentOf(cell)
      const cut = cutCell(cell, heightOf(row, fitting), false, setting)
      below.push({ column: cell.column, content: { ...cut.tail, rowSpan: row + cell.rowSpan - fitting } })
      return { ...cut.head, rowSpan: fitting - row }
    })
  }
  const first = Arr.map(
    Arr.sortBy(Order.mapInput(Num.Order, (cell: { readonly column: number }) => cell.column))(below),
    ({ content }) => content
  )
  return {
    head: piece(headRows),
    height: heightOf(0, fitting),
    tail: piece([...header, first, ...block.rows.slice(fitting + 1)])
  }
}

/** How the box layout measures and splits the blocks inside boxes, as the page draws them. */
const makeMeasure = (setting: Setting): BoxMeasure => {
  const heights = new WeakMap<object, Map<number, number>>()
  const turned = new WeakMap<object, Turned>()
  return {
    turned: (node) => {
      const box = node as Box
      const mode = box.writingMode
      if (mode === undefined || mode === setting.mode) return undefined
      const known = turned.get(box)
      if (known !== undefined) return known
      const isPlaced = (child: Block): child is Box => child._tag === "Box" && child.position !== undefined
      const { align, direction, gap, justify, rightToLeft, wrap } = box
      const inside = Arr.filter(box.children, (child) => !isPlaced(child))
      const found: Turned = {
        engine: engineOf(settingFor(setting, mode)),
        content: {
          _tag: "Box",
          children: Arr.map(inside, (child) => turnBlock(child, mode, false)),
          align,
          direction,
          gap,
          justify,
          rightToLeft,
          wrap
        },
        absolute: Arr.map(
          Arr.filter(box.children, isPlaced),
          (child) => turnBlock({ ...child, writingMode: child.writingMode ?? mode }, setting.mode, false) as Box
        ),
        crosses: isVertical(mode) !== isVertical(setting.mode),
        longest: (isVertical(mode) ? setting.room?.height : setting.room?.width) ?? Number.POSITIVE_INFINITY
      }
      turned.set(box, found)
      return found
    },
    height: (node, width) => {
      const block = node as Block
      const byWidth = heights.get(block) ?? new Map<number, number>()
      heights.set(block, byWidth)
      const known = byWidth.get(width)
      if (known !== undefined) return known
      const height = leafHeight(block, width, setting)
      byWidth.set(width, height)
      return height
    },
    maxContent: (node) => leafIntrinsic(node as Block, setting, true),
    minContent: (node) => leafIntrinsic(node as Block, setting, false),
    spacing: (node) => spacingOf(node as Block),
    split: (node, width, available, force) => {
      const block = node as Block
      switch (block._tag) {
        case "Paragraph":
          return splitParagraph(block, width, available, force, setting)
        case "List":
          return splitList(block, width, available, force, setting)
        case "Table": {
          const widths = tableWidths(block, width)
          const result = splitTable(block, widths, setting, { available, force })
          return result === undefined || result.tail === undefined ? result : {
            head: withColumns(result.head, widths),
            tail: withColumns(result.tail, widths)
          }
        }
        case "Image":
        case "Drawing":
        case "Rule":
        case "Box":
          return leafHeight(block, width, setting) <= available + 1e-6 || force
            ? { head: block, tail: undefined }
            : undefined
      }
    },
    fail: (message) => {
      throw textError(message)
    }
  }
}

const engines = new WeakMap<Setting, BoxEngine>()

/** The box layout for a set of fonts. It remembers what it measured, so nested blocks are measured once. */
const engineOf = (setting: Setting): BoxEngine => {
  const existing = engines.get(setting)
  if (existing !== undefined) return existing
  const engine = makeEngine(makeMeasure(setting))
  engines.set(setting, engine)
  return engine
}

/** A box at the top of a page or column whose heights in percent, of the page's content area, are in points. */
const withHeights = (engine: BoxEngine, box: Box, height: number): Box => {
  // On vertical pages these limits are the widths of the box, which may be in percent
  const { maxHeight, minHeight }: {
    readonly maxHeight?: Length | undefined
    readonly minHeight?: Length | undefined
  } = box
  return typeof box.height === "string" || typeof minHeight === "string" || typeof maxHeight === "string"
    ? {
      ...box,
      height: resolveLength(engine.measure, box.height, height, "height"),
      minHeight: resolveLength(engine.measure, minHeight, height, "minHeight"),
      maxHeight: resolveLength(engine.measure, maxHeight, height, "maxHeight")
    }
    : box
}

/** Where a box at the top of a page or column sits: how far in, how wide, and its set height. */
const rootGeometry = (engine: BoxEngine, block: Box, width: number, height: number) => {
  const own = resolveLength(engine.measure, block.width, width, "width")
  const align = block.alignSelf ?? "stretch"
  const atRight = align === (block.rightToLeft === true ? "start" : "end")
  const w = limitWidth(
    engine.measure,
    block,
    own ?? (align === "stretch" ? width : fitContent(engine, block, width)),
    width
  )
  return {
    x: align === "center"
      ? (width - w) / 2
      : atRight || (align === "stretch" && block.rightToLeft === true)
      ? width - w
      : 0,
    width: w,
    height: resolveLength(engine.measure, block.height, height, "height")
  }
}

/** A path around a rectangle with each corner rounded on its own (PDF coordinates, `y` at the bottom). */
const cornersPath = (x: number, y: number, w: number, h: number, r: Corners): string => {
  const k = kappa
  const top = y + h
  const right = x + w
  return Arr.join([
    `${num(x + r.topLeft)} ${num(top)} m`,
    `${num(right - r.topRight)} ${num(top)} l`,
    ...(r.topRight > 0
      ? [
        `${num(right - r.topRight + k * r.topRight)} ${num(top)} ${num(right)} ${
          num(top - r.topRight + k * r.topRight)
        } ${num(right)} ${num(top - r.topRight)} c`
      ]
      : []),
    `${num(right)} ${num(y + r.bottomRight)} l`,
    ...(r.bottomRight > 0
      ? [
        `${num(right)} ${num(y + r.bottomRight - k * r.bottomRight)} ${
          num(right - r.bottomRight + k * r.bottomRight)
        } ${num(y)} ${num(right - r.bottomRight)} ${num(y)} c`
      ]
      : []),
    `${num(x + r.bottomLeft)} ${num(y)} l`,
    ...(r.bottomLeft > 0
      ? [
        `${num(x + r.bottomLeft - k * r.bottomLeft)} ${num(y)} ${num(x)} ${num(y + r.bottomLeft - k * r.bottomLeft)} ${
          num(x)
        } ${num(y + r.bottomLeft)} c`
      ]
      : []),
    `${num(x)} ${num(top - r.topLeft)} l`,
    ...(r.topLeft > 0
      ? [
        `${num(x)} ${num(top - r.topLeft + k * r.topLeft)} ${num(x + r.topLeft - k * r.topLeft)} ${num(top)} ${
          num(x + r.topLeft)
        } ${num(top)} c`
      ]
      : []),
    "h"
  ], " ")
}

const insetCorners = (r: Corners, by: number): Corners => ({
  topLeft: Math.max(0, r.topLeft - by),
  topRight: Math.max(0, r.topRight - by),
  bottomRight: Math.max(0, r.bottomRight - by),
  bottomLeft: Math.max(0, r.bottomLeft - by)
})

const strokeStyle = (side: BorderSide): string => {
  const w = side.width
  const dash = side.style === "dashed"
    ? `0 J [${num(w * 3)} ${num(w * 2)}] 0 d`
    : side.style === "dotted"
    ? `1 J [0 ${num(w * 2)}] 0 d`
    : "0 J [] 0 d"
  return `${hexToRgb(side.color)} RG ${num(w)} w ${dash}`
}

const sameSide = (a: BorderSide | undefined, b: BorderSide | undefined): boolean =>
  a !== undefined && b !== undefined && a.width === b.width && a.color === b.color &&
  (a.style ?? "solid") === (b.style ?? "solid")

/**
 * The operations that draw a box's borders, `x`, `y` its bottom left. Each side keeps to its
 * own corner-to-corner trapezoid, so sides of different widths and colors meet on the
 * diagonal, as CSS draws them. Between square corners a side is that shape filled, or a
 * dashed line clipped to it. One that turns a rounded corner strokes the box's outline,
 * clipped; a square one can't, since viewers let the outline's other sides show at the
 * clip's edge.
 */
const borderOps = (laid: LaidBox, x: number, y: number): ReadonlyArray<string> => {
  const { borders, borderWidth: bw, height: h, radii, width: w } = laid
  const outline = (side: BorderSide) =>
    cornersPath(
      x + side.width / 2,
      y + side.width / 2,
      w - side.width,
      h - side.width,
      insetCorners(radii, side.width / 2)
    )
  if (
    sameSide(borders.top, borders.right) && sameSide(borders.top, borders.bottom) &&
    sameSide(borders.top, borders.left)
  ) {
    return [`q ${strokeStyle(borders.top!)} ${outline(borders.top!)} S Q`]
  }
  const top = y + h
  const right = x + w
  const polygon = (points: ReadonlyArray<readonly [number, number]>) =>
    Arr.join(Arr.map(points, ([px, py], i) => `${num(px)} ${num(py)} ${i === 0 ? "m" : "l"}`), " ") + " h"
  type Point = readonly [number, number]
  const topLeft: Point = [x, top]
  const topRight: Point = [right, top]
  const bottomRight: Point = [right, y]
  const bottomLeft: Point = [x, y]
  const innerTopLeft: Point = [x + bw.left, top - bw.top]
  const innerTopRight: Point = [right - bw.right, top - bw.top]
  const innerBottomRight: Point = [right - bw.right, y + bw.bottom]
  const innerBottomLeft: Point = [x + bw.left, y + bw.bottom]
  const paint = (
    side: BorderSide | undefined,
    points: readonly [Point, Point, Point, Point],
    [dx, dy]: Point,
    square: boolean
  ): ReadonlyArray<string> => {
    if (side === undefined) return []
    if (!square) return [`q ${polygon(points)} W n ${strokeStyle(side)} ${outline(side)} S Q`]
    if ((side.style ?? "solid") === "solid") return [`q ${hexToRgb(side.color)} rg ${polygon(points)} f Q`]
    const [[x1, y1], [x2, y2]] = points
    const [ox, oy] = [dx * side.width / 2, dy * side.width / 2]
    const line = `${num(x1 + ox)} ${num(y1 + oy)} m ${num(x2 + ox)} ${num(y2 + oy)} l`
    return [`q ${polygon(points)} W n ${strokeStyle(side)} ${line} S Q`]
  }
  const r = radii
  return [
    ...paint(borders.top, [topLeft, topRight, innerTopRight, innerTopLeft], [0, -1], r.topLeft + r.topRight === 0),
    ...paint(
      borders.right,
      [topRight, bottomRight, innerBottomRight, innerTopRight],
      [-1, 0],
      r.topRight + r.bottomRight === 0
    ),
    ...paint(
      borders.bottom,
      [bottomRight, bottomLeft, innerBottomLeft, innerBottomRight],
      [0, 1],
      r.bottomRight + r.bottomLeft === 0
    ),
    ...paint(borders.left, [bottomLeft, topLeft, innerTopLeft, innerBottomLeft], [1, 0], r.bottomLeft + r.topLeft === 0)
  ]
}

const renderNewPage = (
  state: EncoderState,
  pageSpec: Page,
  pagesId: number,
  pageNumber: number,
  pageCount: number
): Effect.Effect<number, OfficeError> =>
  Effect.gen(function*() {
    const ops: Array<string> = []
    const res = makeResources("")
    res.links.push(...(pageSpec.annotations ?? []))
    const pageMode = pageSpec.writingMode ?? "horizontal-tb"
    // Blocks are laid out as if lines ran across the page. The frame leads from there to the page.
    let setting = settingIn(state, pageMode, roomOf(pageSpec.width, pageSpec.height, pageSpec.margin))
    let engine = engineOf(setting)
    let frame = areaMatrix(pageMode, { x: 0, y: 0, width: pageSpec.width, height: pageSpec.height })
    const size = turnSize(pageSpec, pageMode)
    const margins = marginEdges(pageSpec.margin)
    const edges = turnEdges(margins, pageMode)
    const contentWidth = size.width - edges.left - edges.right
    let y = size.height - edges.top

    /** Where a rectangle of the frame is on the page. */
    const areaOf = (x: number, bottom: number, width: number, height: number): Area => {
      const [x1, y1] = apply(frame, x, bottom)
      const [x2, y2] = apply(frame, x + width, bottom + height)
      return { x: Math.min(x1, x2), y: Math.min(y1, y2), width: Math.abs(x2 - x1), height: Math.abs(y2 - y1) }
    }

    /** From the page to the frame, for what is not turned. */
    const fromPage = (matrix: Matrix): Matrix => multiply(matrix, invert(frame)!)

    /** Paints with lines that run another way, in an area of the page. */
    const inArea = (mode: WritingMode, area: Area, paint: Effect.Effect<void, OfficeError>) =>
      Effect.gen(function*() {
        const outer = { engine, frame, setting }
        const inner = areaMatrix(mode, area)
        ops.push(`q ${matrixOps(fromPage(inner))} cm`)
        frame = inner
        setting = settingFor(setting, mode)
        engine = engineOf(setting)
        yield* paint
        ;({ engine, frame, setting } = outer)
        ops.push("Q")
      })

    /** Writes lines downward from `top`, each started where `startOf` says. */
    const drawLines = (lines: ReadonlyArray<Line<FontRef>>, top: number, startOf: (line: Line<FontRef>) => number) => {
      let lineTop = top
      ops.push(...writeLines(state, res, frame, lines, (line) => {
        const bottom = lineTop - line.height
        const baseline = lineTop - line.baseline
        lineTop = bottom
        // The right of a line, which letters on their side have above them, is where the next line is
        return setting.mode === "vertical-lr"
          ? [1, 0, 0, -1, startOf(line), bottom + line.baseline]
          : [1, 0, 0, 1, startOf(line), baseline]
      }))
    }

    const drawTextLine = (text: string, x: number, baselineY: number, font: FontKey, size: number, color: string) => {
      const name = fontResource(state, res, { _tag: "Standard", key: font })
      ops.push(
        `BT ${hexToRgb(color)} rg 1 0 0 1 ${num(x)} ${num(baselineY)} Tm ${
          showLine(faceOf(font), text, size, { color, opacity: 1, pick: () => `/${name} ${num(size)} Tf` })
        } ET`
      )
    }

    const drawRect = (x: number, bottomY: number, w: number, h: number, fillHex: string) => {
      ops.push(`q ${hexToRgb(fillHex)} rg ${num(x)} ${num(bottomY)} ${num(w)} ${num(h)} re f Q`)
    }

    const drawLine = (x1: number, y1: number, x2: number, y2: number, colorHex: string, lineWidth = 0.5) => {
      ops.push(`q ${hexToRgb(colorHex)} RG ${num(lineWidth)} w ${num(x1)} ${num(y1)} m ${num(x2)} ${num(y2)} l S Q`)
    }

    /** Draws a block that is not a box `width` wide from `top` down at `start`; gives its height. */
    const paintLeaf = (block: Block, start: number, top: number, width: number): Effect.Effect<number, OfficeError> =>
      Effect.gen(function*() {
        let x = start
        switch (block._tag) {
          case "Paragraph": {
            const pad = paragraphPadding(block)
            const { laid } = layoutParagraph(block, width, setting)
            const boxHeight = laid.height + pad.y * 2
            const boxBottom = top - boxHeight
            if (block.link !== undefined) {
              const area = areaOf(x, boxBottom, width, boxHeight)
              res.links.push({ rect: [area.x, area.y, area.x + area.width, area.y + area.height], url: block.link })
            }
            if (block.fill !== undefined) drawRect(x, boxBottom, width, boxHeight, block.fill)
            if (block.leftBorder !== undefined) drawRect(x, boxBottom, 2.5, boxHeight, block.leftBorder)
            const textWidth = width - pad.x * 2
            drawLines(laid.lines, top - pad.y, (line) => x + pad.x + alignOffset(line, textWidth, block.align))
            return boxHeight
          }
          case "List": {
            const start = block.start ?? 1
            let itemTop = top
            for (const [index, item] of block.items.entries()) {
              const laid = layoutListItem(block, item, width, setting)
              const first = laid.lines[0]!
              // From right to left the marker is on the right, and the dot after a number on its left
              const isRight = first.rightToLeft
              const number = String(start + index)
              const marker = block.kind === "bullet" ? "•" : isRight ? `.${number}` : `${number}.`
              if (index > 0) itemTop -= 3
              const style = { size: listTextSize, color: markerColorOf(block) }
              const text = resolveText(marker, {}, style, setting)
              const mark = layoutRuns(text.runs, { lineHeight: 1.35, direction: "ltr", empty: text.empty })
              const markerX = isRight ? x + width - 4 - mark.width : x + 4
              drawLines(mark.lines, itemTop - first.baseline + mark.lines[0]!.baseline, () => markerX)
              const textX = isRight ? x : x + listIndent
              drawLines(laid.lines, itemTop, (line) => textX + alignOffset(line, width - listIndent, undefined))
              itemTop -= laid.height
            }
            return top - itemTop
          }
          case "Table": {
            const widths = tableWidths(block, width, state.tablePaddingBudget)
            const { headerRows, heights, rows } = layTable(block, widths, setting)
            const total = Num.sumAll(widths)
            // A table narrower than its place keeps to the side it is read from
            if (block.direction === "rtl") x += width - total
            const right = x + total
            const borderColor = block.borderColor ?? "CBD5E1"
            const tops = [top]
            for (const height of heights) tops.push(tops[tops.length - 1]! - height)
            const stripe = (headerRows + 1) % 2
            for (const cell of Arr.flatten(rows)) {
              const tc = cell.raw !== undefined && isTableCell(cell.raw) ? cell.raw : undefined
              const rowFill = cell.isHeader
                ? block.headerFill ?? "0F172A"
                : cell.row % 2 === stripe
                ? block.stripeFill
                : undefined
              const fill = tc?.fill ?? rowFill
              const bottom = tops[cell.row + cell.rowSpan]!
              if (fill !== undefined) drawRect(x + cell.x, bottom, cell.width, tops[cell.row]! - bottom, fill)
            }
            /** The cells that cross each line between rows. */
            const crossing = new Map<number, Array<LaidCell>>()
            for (const cell of Arr.flatten(rows)) {
              const cellTop = tops[cell.row]!
              const bottom = tops[cell.row + cell.rowSpan]!
              const valign = cell.raw !== undefined && isTableCell(cell.raw) ? cell.raw.valign ?? "top" : "top"
              const spare = cellTop - bottom - tablePadY * 2 - cell.contentHeight
              const contentTop = cellTop - tablePadY - (valign === "top" ? 0 : valign === "bottom" ? spare : spare / 2)
              const left = x + cell.x + tablePadX
              if (cell.content._tag === "Text") {
                const inner = cell.width - tablePadX * 2
                drawLines(cell.content.lines, contentTop, (line) => left + alignOffset(line, inner, cell.align))
              } else {
                const inner = Math.max(20, cell.width - tablePadX * 2)
                yield* paintBox(layout(engine, cell.content.box, inner, undefined), left, contentTop)
              }
              for (let row = cell.row + 1; row < cell.row + cell.rowSpan; row++) {
                const others = crossing.get(row)
                if (others === undefined) crossing.set(row, [cell])
                else others.push(cell)
              }
            }
            for (const cell of Arr.flatten(rows)) {
              drawLine(x + cell.x, tops[cell.row]!, x + cell.x, tops[cell.row + cell.rowSpan]!, borderColor)
            }
            if (rows.length > 0) drawLine(right, top, right, tops[rows.length]!, borderColor)
            for (let row = 0; rows.length > 0 && row <= rows.length; row++) {
              let from = x
              const cells = Arr.sortBy(Order.mapInput(Num.Order, (cell: LaidCell) => cell.x))(crossing.get(row) ?? [])
              for (const cell of cells) {
                if (x + cell.x > from + 1e-6) drawLine(from, tops[row]!, x + cell.x, tops[row]!, borderColor)
                from = x + cell.x + cell.width
              }
              if (right > from + 1e-6) drawLine(from, tops[row]!, right, tops[row]!, borderColor)
            }
            return top - tops[rows.length]!
          }
          case "Image": {
            const size = imageSize(block, width, setting.mode)
            const imgName = yield* imageResource(state, res, block.bytes)
            const left = block.align === "center"
              ? x + (width - size.width) / 2
              : block.align === "right"
              ? x + width - size.width
              : x
            if (isVertical(setting.mode)) {
              const area = areaOf(left, top - size.height, size.width, size.height)
              const placed = fromPage([area.width, 0, 0, area.height, area.x, area.y])
              ops.push(`q ${matrixOps(placed)} cm /${imgName} Do Q`)
              return size.height
            }
            ops.push(
              `q ${num(size.width)} 0 0 ${num(size.height)} ${num(left)} ${num(top - size.height)} cm /${imgName} Do Q`
            )
            return size.height
          }
          case "Rule": {
            drawLine(x, top, x + width, top, block.color ?? "CBD5E1", block.width ?? 0.75)
            return 0
          }
          case "Drawing": {
            const size = drawingSize(block, setting.mode)
            const left = block.align === "center"
              ? x + (width - size.width) / 2
              : block.align === "right"
              ? x + width - size.width
              : x
            const bottom = top - size.height
            const area = areaOf(left, bottom, size.width, size.height)
            const place: Matrix = isVertical(setting.mode)
              ? fromPage([1, 0, 0, 1, area.x, area.y])
              : [1, 0, 0, 1, left, bottom]
            const drawn = yield* drawingOps(state, res, block, place, frame)
            ops.push(drawn)
            return size.height
          }
          case "Box": {
            const laid = layout(engine, block, width, undefined)
            yield* paintBox(laid, x, top)
            return laid.height
          }
        }
      })

    /** Draws a laid-out box with its top left at `x`, `top`, then its children. */
    const paintBox = (laid: LaidBox, x: number, top: number): Effect.Effect<void, OfficeError> =>
      Effect.gen(function*() {
        const bottom = top - laid.height
        if (laid.node.fill !== undefined) {
          ops.push(
            `q ${hexToRgb(laid.node.fill)} rg ${cornersPath(x, bottom, laid.width, laid.height, laid.radii)} f Q`
          )
        }
        ops.push(...borderOps(laid, x, bottom))
        const mode = (laid.node as Box).writingMode
        if (laid.turned !== undefined && mode !== undefined) {
          const { borderWidth, padding, turned } = laid
          const crosses = isVertical(mode) !== isVertical(setting.mode)
          const [width, height] = crosses ? [turned.height, turned.width] : [turned.width, turned.height]
          const contentBottom = top - borderWidth.top - padding.top - height
          const area = areaOf(x + borderWidth.left + padding.left, contentBottom, width, height)
          yield* inArea(mode, area, paintBox(turned, 0, turned.height))
        }
        for (const child of laid.flow) {
          if (child._tag === "Box") yield* paintBox(child, x + child.x, top - child.y)
          else yield* paintLeaf(child.node as Block, x + child.x, top - child.y, child.width)
        }
        for (const child of laid.absolute) yield* paintBox(child, x + child.x, top - child.y)
      })

    if (isVertical(pageMode)) ops.push(`q ${matrixOps(frame)} cm`)
    const blocks = Arr.map(
      pageSpec.blocks,
      (block) => turnBlock(fillFields(block, pageNumber, pageCount), pageMode, false)
    )
    for (const block of blocks) {
      if (block._tag === "Box" && block.position !== undefined) {
        const laid = layoutAbsolute(
          engine,
          block,
          { x: 0, y: 0, width: size.width, height: size.height },
          { x: edges.left, y: edges.top }
        )
        yield* paintBox(laid, laid.x, size.height - laid.y)
        continue
      }
      const space = spacingOf(block)
      y -= space.before
      if (block._tag === "Box") {
        const contentHeight = size.height - edges.top - edges.bottom
        const box = withHeights(engine, block, contentHeight)
        const root = rootGeometry(engine, box, contentWidth, contentHeight)
        const laid = layout(engine, box, root.width, root.height)
        yield* paintBox(laid, edges.left + root.x, y)
        y -= laid.height
      } else {
        y -= yield* paintLeaf(block, edges.left, y, contentWidth)
      }
      y -= space.after
    }

    if (isVertical(pageMode)) ops.push("Q")

    if (pageSpec.footer !== undefined && pageSpec.footer.length > 0) {
      const footerSize = 8.5
      const footerWidth = measureText(pageSpec.footer, "F1", footerSize)
      const footerX = margins.left + (pageSpec.width - margins.left - margins.right - footerWidth) / 2
      const footerY = Math.max(18, margins.bottom * 0.45)
      drawTextLine(pageSpec.footer, footerX, footerY, "F1", footerSize, "64748B")
    }

    if (pageSpec.stamps !== undefined && pageSpec.stamps.length > 0) {
      const stamped = yield* renderStamps(state, res, pageSpec.stamps, pageSpec)
      ops.push(...stamped)
    }

    const contentRaw = utf8Encode(Arr.join(ops, "\n"))
    const contentCompressed = yield* deflateZlib(contentRaw)
    const contentId = alloc(state, pdfStream([["Filter", pdfName("FlateDecode")]], contentCompressed))

    const annotIds = Arr.map(res.links, (annot) => linkAnnotation(state, annot))

    const pageEntries: Array<readonly [string, PdfValue]> = [
      ["Type", pdfName("Page")],
      ["Parent", pdfRef(pagesId)],
      ["MediaBox", pdfArray([0, 0, pageSpec.width, pageSpec.height])],
      ...(pageSpec.cropBox === undefined ? [] : [["CropBox", pdfArray(cropBoxToPdfRect(pageSpec.cropBox))] as const]),
      ...(pageSpec.rotation === undefined || pageSpec.rotation === 0 ? [] : [["Rotate", pageSpec.rotation] as const]),
      ["Resources", pdfDict(resourceEntries(state, res))],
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
      const boxes = pageBoxes(existing.objects, existing.pageId)
      if (!entries.has("MediaBox")) entries.set("MediaBox", pdfArray(boxes.mediaBox))
      if (!entries.has("CropBox") && boxes.cropBox !== undefined) entries.set("CropBox", pdfArray(boxes.cropBox))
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
        const categories = ["Font", "XObject", "ExtGState", "Shading"] as const
        const ownNames = Arr.flatMap(categories, (category) => {
          const dict = resolveObj(state.objects, resEntries.get(category))
          return isDict(dict) ? [...dict.entries.keys()] : []
        })
        // A prefix none of the page's own resource names start with
        let prefix = "Eo"
        while (Arr.some(ownNames, (n) => Str.startsWith(prefix)(n))) prefix = `_${prefix}`
        const res = makeResources(prefix)
        const stampOps = yield* renderStamps(state, res, existing.stamps, existing)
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
          for (const [category, added] of resourceEntries(state, res)) {
            const own = resolveObj(state.objects, resEntries.get(category))
            const merged = new Map<string, PdfValue>(isDict(own) ? own.entries : [])
            if (isDict(added)) { for (const [n, v] of added.entries) merged.set(n, v) }
            resEntries.set(category, { _tag: "Dict", entries: merged })
          }
          entries.set("Resources", { _tag: "Dict", entries: resEntries })
          if (res.links.length > 0) {
            const ownAnnots = resolveObj(state.objects, entries.get("Annots"))
            entries.set(
              "Annots",
              pdfArray([
                ...(isArray(ownAnnots) ? ownAnnots.items : []),
                ...Arr.map(res.links, (annot) => pdfRef(linkAnnotation(state, annot)))
              ])
            )
          }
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
      const font = yield* loadFont(fontBytes)
      const face = embeddedFace(font, hasColors(font) ? colorsOf(font) : undefined)
      const type0Id = state.nextId++
      state.customFonts.set(name, {
        key: `CF${customFontIndex++}`,
        type0Id,
        verticalId: undefined,
        coloredIds: [],
        face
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
    for (const [pageIndex, item] of self.items.entries()) {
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
        const renderedId = yield* renderNewPage(state, item, pagesId, pageIndex + 1, self.items.length)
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
      if (custom.face.used.size > 0) yield* finalizeCustomFont(state, custom)
      yield* writeColoredFonts(state, custom)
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
