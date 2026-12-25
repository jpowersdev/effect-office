/**
 * Create and edit PowerPoint presentations.
 *
 * A `Presentation` is an immutable value and every edit returns a new one. New
 * slides fill the placeholders of a layout. Slides that are already in a
 * presentation come back as a `Node`, which can be kept, moved, copied or removed,
 * and whose placeholders `fillPlaceholders` fills.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import { dual, pipe } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import type * as Pipeable from "effect/Pipeable"
import * as Predicate from "effect/Predicate"
import * as Record from "effect/Record"
import * as Str from "effect/String"
import type * as ChartModel from "./Chart.ts"
import type { Font, MissingFont } from "./Font.ts"
import * as ChartXml from "./internal/chartXml.ts"
import { type CoreMetadata, corePropsPath, readCoreMetadata, writeCoreMetadata } from "./internal/coreProps.ts"
import { makeFile, openFile } from "./internal/file.ts"
import { sourceBytes } from "./internal/fontSource.ts"
import { inspectImage } from "./internal/images.ts"
import { formatNumber } from "./internal/numberFormat.ts"
import * as Fit from "./internal/pptxFit.ts"
import * as Paragraphs from "./internal/pptxParagraph.ts"
import { applySample, sampleLevel, samplesOf } from "./internal/pptxSample.ts"
import * as Sizes from "./internal/pptxSize.ts"
import * as TextStyles from "./internal/pptxStyle.ts"
import { drawSlide, type SlideDrawing } from "./internal/pptxSvg.ts"
import { pruneTiming } from "./internal/pptxTiming.ts"
import type { FindFont } from "./internal/render/glyphs.ts"
import * as Replace from "./internal/replace.ts"
import * as Theme from "./internal/theme.ts"
import { readFontOrThrow } from "./internal/ttf.ts"
import {
  child,
  childrenNamed,
  descend,
  descendants,
  el,
  elements,
  mapChildren,
  ownText,
  updateChild,
  withAttributes,
  withChildren
} from "./internal/xml.ts"
import { NotFound, OfficeError, Unsupported } from "./OfficeError.ts"
import * as Opc from "./Opc.ts"
import * as RichText from "./RichText.ts"
import * as Xlsx from "./Xlsx.ts"

// -- models -----------------------------------------------------------------

/**
 * A PowerPoint presentation.
 *
 * **Details**
 *
 * `main` is the path of the part that lists the slides, usually
 * `ppt/presentation.xml`. `fonts` are the font files registered with `registerFont`
 * to measure text in; they are not written into the file.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Presentation extends Pipeable.Pipeable {
  readonly _tag: "Presentation"
  readonly package: Opc.Package
  readonly main: string
  readonly fonts?: ReadonlyArray<FontFace> | undefined
}

/**
 * A font file registered to measure slide text in: the typeface it is, as slides name it,
 * and its style.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface FontFace {
  readonly typeface: string
  readonly bold: boolean
  readonly italic: boolean
  readonly bytes: Uint8Array
}

/**
 * Outline of a shape on a slide.
 *
 * **Details**
 *
 * `color` is hex RGB, and `width` is in points (default `1`). `dash` draws the line
 * dashed or dotted (default `"solid"`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ShapeBorder {
  readonly color: string
  readonly width?: number | undefined
  readonly dash?: LineDash | undefined
}

/**
 * How a line is dashed.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type LineDash = "solid" | "dot" | "dash" | "dashDot" | "longDash" | "longDashDot" | "longDashDotDot"

/**
 * Preset DrawingML shape geometry for slide shapes.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type ShapeGeometry =
  | "rect"
  | "roundRect"
  | "ellipse"
  | "triangle"
  | "diamond"
  | "rightArrow"
  | "leftArrow"
  | "line"
  | "wedgeRoundRectCallout"

/**
 * Slide transition effect.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface SlideTransition {
  readonly kind: "fade" | "push" | "wipe" | "split" | "cut"
  readonly speed?: "slow" | "med" | "fast" | undefined
}

/**
 * Entrance effect for a slide animation step.
 *
 * **Details**
 *
 * `"flyIn"` enters from the bottom (`presetID="2"`, `presetSubtype="4"`) and
 * `"wipe"` enters from the top (`presetID="22"`, `presetSubtype="1"`).
 *
 * @stability experimental
 * @category models
 * @since 0.5.0
 */
export type AnimationEffect = "appear" | "fade" | "flyIn" | "wipe"

/**
 * When an animation step starts relative to the previous step.
 *
 * **Details**
 *
 * - `"click"` waits for the presenter to advance (default).
 * - `"withPrevious"` joins the preceding step's group and starts at that
 *   group's start time plus its own `delayMs` (or auto-starts on slide entry
 *   when first).
 * - `"afterPrevious"` starts after the longest step in the preceding concurrent
 *   group finishes, plus its own `delayMs` (or auto-starts on slide entry when
 *   first).
 *
 * @stability experimental
 * @category models
 * @since 0.5.0
 */
export type AnimationTrigger = "click" | "withPrevious" | "afterPrevious"

/**
 * Target of a slide animation: a layout placeholder key (shape name, numeric
 * `idx`, unique placeholder `type`, or `"title"` / `"body"` shorthand) or
 * `{ shape }` indexing into `Slide.shapes` (0-based).
 *
 * @stability experimental
 * @category models
 * @since 0.5.0
 */
export type AnimationTarget = string | { readonly shape: number }

/**
 * Shorthand preset for revealing bullets one click at a time on a slide.
 *
 * **Details**
 *
 * Targets every filled content text placeholder (excluding titles and chrome
 * placeholders such as footers, dates, headers, and slide numbers) and every
 * `TextBox` in `Slide.shapes` in reading order, revealing each non-empty
 * paragraph on click with `"appear"`, `"fade"`, or `"flyIn"`.
 *
 * @stability experimental
 * @category models
 * @since 0.5.0
 */
export type SlideReveal =
  | "by-paragraph"
  | "fade-by-paragraph"
  | "fly-in-by-paragraph"

/**
 * An entrance animation on a slide (OOXML `<p:timing>`).
 *
 * **Details**
 *
 * Defaults: `effect: "appear"`, `trigger: "click"`, `durationMs: 500`,
 * `delayMs: 0`. `durationMs` (`1..600_000`) is ignored by `"appear"`, which
 * always uses a 1 ms visibility toggle. `delayMs` accepts `0..600_000`.
 *
 * Set `byParagraph: true` on a text placeholder or text box to reveal each
 * non-empty paragraph (bullet) on its own step. Set `fromParagraph` (0-based,
 * default `0`) to start animating at a later paragraph (Google Slides requires
 * paragraph builds to start at paragraph `0`). Each shape may be targeted at
 * most once per slide.
 *
 * @stability experimental
 * @category models
 * @since 0.5.0
 */
export interface SlideAnimation {
  readonly target: AnimationTarget
  readonly effect?: AnimationEffect | undefined
  readonly trigger?: AnimationTrigger | undefined
  readonly durationMs?: number | undefined
  readonly delayMs?: number | undefined
  readonly byParagraph?: boolean | undefined
  readonly fromParagraph?: number | undefined
}

/**
 * Summary of a main-sequence animation step parsed from a slide's `<p:timing>`.
 *
 * **Details**
 *
 * `paragraphRange` uses 0-based inclusive `start` and `end` indices. Exit,
 * emphasis, motion, and unrecognized entrance effects report `effect: "other"`.
 *
 * @stability experimental
 * @category models
 * @since 0.5.0
 */
export interface SlideAnimationInfo {
  readonly shapeId: number
  readonly shapeName?: string | undefined
  readonly paragraphRange?: { readonly start: number; readonly end: number } | undefined
  readonly effect: AnimationEffect | "other"
  readonly trigger: AnimationTrigger
  readonly durationMs?: number | undefined
  readonly delayMs?: number | undefined
}

/**
 * Presentation core metadata (`docProps/core.xml`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type Metadata = CoreMetadata

/**
 * Formatting of a piece of slide text: everything `RichText.TextStyle` has, plus
 * character spacing and superscript or subscript.
 *
 * **Details**
 *
 * `characterSpacing` is the space added between characters, in points; a negative
 * value tightens the text. `highlight` is a hex RGB color behind the text.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface TextStyle extends RichText.TextStyle {
  readonly characterSpacing?: number | undefined
  readonly vertAlign?: "superscript" | "subscript" | undefined
}

/**
 * Slide text with one formatting throughout.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Text extends TextStyle {
  readonly _tag: "Text"
  readonly text: string
  /**
   * Shows the slide's number (`"slideNumber"`) or the date (`"date"`), as `dateFormat`
   * says, in place of `text`. Made by `slideNumber` and `date`.
   */
  readonly field?: "slideNumber" | "date" | undefined
  readonly dateFormat?: DateFormat | undefined
}

/**
 * How a date or time that updates itself is shown, as a spreadsheet number format.
 *
 * **Details**
 *
 * These are the formats PowerPoint offers. It shows them in the language of the
 * text, which is US English for text written here.
 *
 * @see date to put one on a slide
 * @stability experimental
 * @category models
 * @since 0.11.0
 */
export type DateFormat = Paragraphs.DateFormat

/**
 * How a numbered list shows its numbers, written as the first item's number.
 *
 * **Details**
 *
 * Arabic numerals (`"1."`), lowercase and uppercase letters (`"a."`, `"A."`), and
 * lowercase and uppercase roman numerals (`"i."`, `"I."`), each followed by a period
 * (`"1."`), a closing parenthesis (`"1)"`), or inside parentheses (`"(1)"`).
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type NumberingStyle = Paragraphs.NumberingStyle

/**
 * The bullet or number of a paragraph.
 *
 * **Details**
 *
 * Give `char` for a bullet character, shown in `font` (default `"Arial"`), or
 * `numbered` for a number, counting from `start` (default `1`) and shown in `font`
 * (default the theme's heading font, as PowerPoint numbers lists). `color` is hex RGB,
 * and `size` is a multiple of the text's size, from `0.25` to `4`. Without `char` or
 * `numbered`, the paragraph keeps the bullet its layout gives its level, or else
 * shows `"•"`.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Bullet {
  readonly char?: string | undefined
  readonly font?: string | undefined
  readonly numbered?: NumberingStyle | undefined
  readonly start?: number | undefined
  readonly color?: string | undefined
  readonly size?: number | undefined
}

/**
 * A paragraph of slide text, with its list level, bullet, indents and spacing.
 *
 * **Details**
 *
 * `level` is the list level, from `0` to `8`; each level takes the formatting its
 * layout gives that level, or else indents a further half inch. `bullet: true` shows
 * the layout's bullet for the level, or `"•"` where it has none, and `bullet: false`
 * hides the bullet the layout gives it and starts the text where the bullet was. A paragraph without `bullet` keeps what its
 * layout gives it. A bullet or number hangs to the left of the text, unless `indent`
 * says otherwise.
 *
 * `indent.left` is where the text starts, and `indent.hanging` or
 * `indent.firstLine` moves the first line left or right of it. Indents and spaces are
 * in points, and `lineSpacing` is a multiple of single spacing.
 *
 * Numbered paragraphs that follow one another at the same level count on from one
 * another, as PowerPoint counts them.
 *
 * @see bullets for a bulleted list
 * @see numbered for a numbered list
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Paragraph {
  readonly _tag: "Paragraph"
  readonly content: RichText.Content
  readonly level?: number | undefined
  readonly bullet?: boolean | Bullet | undefined
  readonly align?: "left" | "center" | "right" | "justify" | undefined
  readonly indent?: {
    readonly left?: number | undefined
    readonly hanging?: number | undefined
    readonly firstLine?: number | undefined
  } | undefined
  readonly spaceBefore?: number | undefined
  readonly spaceAfter?: number | undefined
  readonly lineSpacing?: number | undefined
}

/**
 * An item in a bulleted or numbered list, optionally containing nested sub-items.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type ListItem =
  | RichText.Content
  | {
    readonly content: RichText.Content
    readonly items?: ReadonlyArray<ListItem> | undefined
  }

/**
 * Text or vector shape at a fixed place on a slide, measured in inches from the top left.
 *
 * **Details**
 *
 * `fill` is a hex RGB background color, `padding` is the space between the shape's edge
 * and its text, in inches, on every side or on each, `lineSpacing` is a multiple of
 * single spacing, `spaceAfter` is in points, `rotation` is in degrees, `opacity` is
 * `0..1`, and `link` attaches a click hyperlink URL. `align`, `lineSpacing` and
 * `spaceAfter` apply to every paragraph that does not set its own. `wrap: false`
 * keeps each line of text on one line.
 *
 * `autofit: "shrink"` scales the text down until it fits the box, and
 * `autofit: "resize"` grows or shrinks the box's height (and, with `wrap: false`,
 * its width) to fit the text. Both are worked out when the slide is written, because
 * PowerPoint only refits text when it is edited, by measuring the text in the fonts
 * it is shown in: Arial, Times New Roman, Courier New, Calibri and Cambria need
 * nothing, and any other font needs its file registered with `registerFont`.
 *
 * **Gotchas**
 *
 * Autofit throws an `OfficeError` for text in a font it has no widths for, naming
 * the font, rather than measure it as another. The scale it writes is one PowerPoint
 * would accept, but PowerPoint can settle on a step larger when the text is next
 * edited. LibreOffice and other apps fit text their own way when they open the file.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface TextBox {
  readonly _tag: "TextBox"
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly geometry?: ShapeGeometry | undefined
  readonly fill?: string | undefined
  readonly opacity?: number | undefined
  readonly rotation?: number | undefined
  readonly border?: ShapeBorder | undefined
  readonly rounded?: boolean | undefined
  readonly link?: string | undefined
  readonly align?: "left" | "center" | "right" | "justify" | undefined
  readonly valign?: "top" | "middle" | "bottom" | undefined
  readonly padding?: number | Padding | undefined
  readonly wrap?: boolean | undefined
  readonly autofit?: "shrink" | "resize" | undefined
  readonly lineSpacing?: number | undefined
  readonly spaceAfter?: number | undefined
  readonly paragraphs: ReadonlyArray<RichText.Content | Paragraph>
}

/**
 * Space on each side of a box's content, in inches.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Padding {
  readonly top?: number | undefined
  readonly right?: number | undefined
  readonly bottom?: number | undefined
  readonly left?: number | undefined
}

/**
 * A PNG or JPEG image at a fixed place on a slide, measured in inches from the top left.
 *
 * **Details**
 *
 * When `height` is omitted, it follows the image's aspect ratio. When it is given,
 * `fit` says how the image fills the box: `"stretch"` (the default) fills it exactly,
 * `"contain"` shows all of the image as large as fits, centered, and `"cover"` fills
 * the box and crops what is left over, evenly on both sides. `crop` cuts each side of
 * the image first, as a fraction of its width or height.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Image {
  readonly _tag: "Image"
  readonly bytes: Uint8Array
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height?: number | undefined
  readonly alt?: string | undefined
  readonly fit?: ImageFit | undefined
  readonly crop?: Crop | undefined
}

/**
 * How an image fills its box: all of it, centered (`"contain"`), filling the box and
 * cropping what is left over (`"cover"`), or filling the box exactly
 * (`"stretch"`).
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type ImageFit = "contain" | "cover" | "stretch"

/**
 * How much to cut from each side of an image, as a fraction of its width or height.
 *
 * **Details**
 *
 * Each side is from `0` up to `1`, and the two sides of a direction together leave some
 * of the image.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Crop {
  readonly top?: number | undefined
  readonly right?: number | undefined
  readonly bottom?: number | undefined
  readonly left?: number | undefined
}

/**
 * A styled or spanning table cell (`colSpan` / `rowSpan`) for `Pptx.table`.
 *
 * **Details**
 *
 * `border` draws the lines around the cell, side by side, over the table's `border`;
 * `"none"` leaves a side without a line. A line two cells share takes the setting of
 * the cell that comes later in the table, and a line set on part of a merged
 * cell's edge is drawn along all of it. `padding` is in inches, and `valign`
 * defaults to `"middle"`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface TableCell {
  readonly _tag: "TableCell"
  readonly content: RichText.Content
  readonly colSpan?: number | undefined
  readonly rowSpan?: number | undefined
  readonly fill?: string | undefined
  readonly color?: string | undefined
  readonly bold?: boolean | undefined
  readonly align?: "left" | "center" | "right" | undefined
  readonly valign?: "top" | "middle" | "bottom" | undefined
  readonly padding?: number | Padding | undefined
  readonly border?: {
    readonly top?: ShapeBorder | "none" | undefined
    readonly right?: ShapeBorder | "none" | undefined
    readonly bottom?: ShapeBorder | "none" | undefined
    readonly left?: ShapeBorder | "none" | undefined
  } | undefined
}

/**
 * A table placed on a slide, measured in inches from the top left.
 *
 * **Details**
 *
 * `border` draws every line of the table, and `"none"` draws none; without it, the
 * lines are `borderColor` (default `"CBD5E1"`), half a point wide. `columnWidths` and
 * `rowHeights` are in inches; columns and rows without one share what is left of
 * `width` and `height`. A row grows taller in PowerPoint when its text needs it.
 * `padding` is the space inside every cell, in inches (default `0.1` left and right,
 * `0.05` top and bottom).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Table {
  readonly _tag: "Table"
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly rows: ReadonlyArray<ReadonlyArray<RichText.Content | TableCell>>
  readonly header?: boolean | undefined
  readonly headerFill?: string | undefined
  readonly headerColor?: string | undefined
  readonly stripeFill?: string | undefined
  readonly borderColor?: string | undefined
  readonly border?: ShapeBorder | "none" | undefined
  readonly columnWidths?: ReadonlyArray<number> | undefined
  readonly rowHeights?: ReadonlyArray<number> | undefined
  readonly padding?: number | Padding | undefined
}

/**
 * A chart placed on a slide, measured in inches from the top left.
 *
 * **Details**
 *
 * The chart's data is also written into a workbook kept in the presentation, so
 * PowerPoint's Edit Data opens it in Excel. `name` is the shape's name, shown in
 * PowerPoint's selection pane (default `"Chart <n>"`).
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Chart {
  readonly _tag: "Chart"
  readonly chart: ChartModel.Chart
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly name?: string | undefined
}

/**
 * A shape placed on a slide: a text box, an image, a table, or a chart.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Shape = TextBox | Image | Table | Chart

/**
 * Bounding box of a placeholder in inches from the top-left corner of the slide.
 *
 * @stability experimental
 * @category models
 * @since 0.4.0
 */
export interface PlaceholderBox {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}

/**
 * Structured metadata about a single placeholder slot in a slide layout.
 *
 * @stability experimental
 * @category models
 * @since 0.4.0
 */
export interface PlaceholderInfo {
  readonly name: string
  readonly type: string
  readonly idx?: number | undefined
  readonly box?: PlaceholderBox | undefined
}

/**
 * A PNG or JPEG image placed into a slide layout placeholder.
 *
 * **Details**
 *
 * `fit` defaults to `"contain"` (preserves aspect ratio centered inside the
 * placeholder box when the layout or master defines its bounds). `"cover"`
 * center-crops via DrawingML `a:srcRect` to fill the placeholder box without
 * distortion, and `"stretch"` fills the placeholder bounds directly. `crop` cuts each
 * side of the image first, as `Image` does.
 *
 * @stability experimental
 * @category models
 * @since 0.4.0
 */
export interface PlaceholderImage {
  readonly _tag: "PlaceholderImage"
  readonly bytes: Uint8Array
  readonly alt?: string | undefined
  readonly fit?: ImageFit | undefined
  readonly crop?: Crop | undefined
}

/**
 * A table placed into a slide layout placeholder, automatically sized to the
 * placeholder's bounding box.
 *
 * **Details**
 *
 * The options are those of `Table`. Rows without a height are at most 0.45 inches
 * tall, and `columnWidths` are scaled to fill the placeholder's width.
 *
 * @stability experimental
 * @category models
 * @since 0.4.0
 */
export interface PlaceholderTable {
  readonly _tag: "PlaceholderTable"
  readonly rows: ReadonlyArray<ReadonlyArray<RichText.Content | TableCell>>
  readonly header?: boolean | undefined
  readonly headerFill?: string | undefined
  readonly headerColor?: string | undefined
  readonly stripeFill?: string | undefined
  readonly borderColor?: string | undefined
  readonly border?: ShapeBorder | "none" | undefined
  readonly columnWidths?: ReadonlyArray<number> | undefined
  readonly rowHeights?: ReadonlyArray<number> | undefined
  readonly padding?: number | Padding | undefined
}

/**
 * A chart placed into a slide layout placeholder, filling the placeholder's box.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface PlaceholderChart {
  readonly _tag: "PlaceholderChart"
  readonly chart: ChartModel.Chart
}

/**
 * Content accepted when filling a layout placeholder via `Slide.placeholders`.
 *
 * **Details**
 *
 * Pass a `string`, `RichText.Text` or `Paragraph` for a single paragraph, an array of
 * `RichText.Content` or `Paragraph` for multiple paragraphs (each element is one
 * paragraph, matching `Slide.body`), or `placeholderImage`, `placeholderTable` or
 * `placeholderChart` for media, tabular and chart placeholders.
 *
 * @stability experimental
 * @category models
 * @since 0.4.0
 */
export type PlaceholderContent =
  | string
  | RichText.Text
  | Paragraph
  | ReadonlyArray<RichText.Content | Paragraph>
  | PlaceholderImage
  | PlaceholderTable
  | PlaceholderChart

/**
 * A new slide.
 *
 * **Details**
 *
 * `title`, `body`, and `placeholders` fill the placeholders of the layout, which
 * decides where they go and how they look. Each item of `body` is a paragraph.
 * Keys in `placeholders` match a layout slot by exact shape name, numeric `idx`,
 * or unique placeholder `type` (inspectable via `layoutInfo`). `background` is a
 * hex RGB color that covers the slide.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Slide {
  readonly _tag: "Slide"
  readonly layout: string
  readonly background?: string | undefined
  readonly title?: RichText.Content | undefined
  readonly body?: ReadonlyArray<RichText.Content | Paragraph> | undefined
  readonly placeholders?: Readonly<Record<string, PlaceholderContent | undefined>> | undefined
  readonly shapes?: ReadonlyArray<Shape> | undefined
  readonly notes?: string | undefined
  readonly transition?: SlideTransition | undefined
  readonly reveal?: SlideReveal | undefined
  readonly animations?: ReadonlyArray<SlideAnimation> | undefined
}

/**
 * A slide that is already in a presentation.
 *
 * **Details**
 *
 * `text` is all the text on the slide, with one line for each paragraph.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Node {
  readonly _tag: "Node"
  readonly path: string
  readonly layout: string | undefined
  readonly title: string | undefined
  readonly text: string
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
 * Creates text that shows the number of the slide it is on.
 *
 * **Details**
 *
 * PowerPoint keeps the number up to date. Until it opens the file, the number is the
 * one the slide has here, which follows when slides are added, moved or removed.
 *
 * **Example** (Numbering every slide)
 *
 * ```ts
 * import { Pptx } from "@jpowersdev/effect-office"
 *
 * const number = { sldNum: Pptx.slideNumber() }
 *
 * const deck = Pptx.append(Pptx.empty, [
 *   Pptx.slide("Title and Content", { title: "Plan", placeholders: number }),
 *   Pptx.slide("Title and Content", { title: "Budget", placeholders: number })
 * ])
 * ```
 *
 * @see date for the date
 * @stability experimental
 * @category constructors
 * @since 0.11.0
 */
export const slideNumber = (style?: TextStyle): Text => ({
  _tag: "Text",
  text: "",
  ...style,
  field: "slideNumber"
})

/**
 * Creates text that shows the current date or time.
 *
 * **Details**
 *
 * PowerPoint sets it whenever the file is opened. Until then it is the time the
 * file was written by `encode`. `format` is `"m/d/yyyy"` unless given.
 *
 * **Gotchas**
 *
 * It reads as empty text until the presentation is encoded. For a date that stays
 * the same, write it as plain text.
 *
 * @see slideNumber for the slide's number
 * @stability experimental
 * @category constructors
 * @since 0.11.0
 */
export const date = (options?: TextStyle & { readonly format?: DateFormat | undefined }): Text => {
  const { format, ...style } = options ?? {}
  return { _tag: "Text", text: "", ...style, field: "date", ...(format === undefined ? {} : { dateFormat: format }) }
}

/**
 * Creates a paragraph with a list level, bullet, indents or spacing.
 *
 * **Example** (A paragraph without its layout's bullet)
 *
 * ```ts
 * import { Pptx } from "@jpowersdev/effect-office"
 *
 * const note = Pptx.paragraph("Figures are unaudited.", { bullet: false, spaceBefore: 12 })
 * ```
 *
 * @see bullets for a bulleted list
 * @see numbered for a numbered list
 * @stability experimental
 * @category constructors
 * @since 0.6.0
 */
export const paragraph = (content: RichText.Content, options?: Omit<Paragraph, "_tag" | "content">): Paragraph => ({
  _tag: "Paragraph",
  content,
  ...options
})

const isListItemObject = (
  item: ListItem
): item is { readonly content: RichText.Content; readonly items?: ReadonlyArray<ListItem> | undefined } =>
  typeof item === "object" && !Arr.isArray(item) && !("_tag" in item)

const listParagraphs = (
  items: ReadonlyArray<ListItem>,
  level: number,
  bulletAt: (level: number) => Bullet
): ReadonlyArray<Paragraph> =>
  Arr.flatMap(items, (item) =>
    isListItemObject(item)
      ? [
        paragraph(item.content, { level, bullet: bulletAt(level) }),
        ...listParagraphs(item.items ?? [], level + 1, bulletAt)
      ]
      : [paragraph(item, { level, bullet: bulletAt(level) })])

/**
 * Creates the paragraphs of a bulleted list, with sub-items one level further in.
 *
 * **Details**
 *
 * Each item shows the bullet its layout gives its level, or else `"•"` and `"–"` by
 * turns. Pass `bullet` for another character, font, color or size at every level.
 *
 * **Example** (A bulleted list in a text box)
 *
 * ```ts
 * import { Pptx } from "@jpowersdev/effect-office"
 *
 * const box = Pptx.textBox({ x: 1, y: 1, width: 6, height: 3 }, [
 *   Pptx.paragraph("This week", { bullet: false }),
 *   ...Pptx.bullets(["Overtime down 12%", { content: "Two new hires", items: ["RN", "LPN"] }])
 * ])
 * ```
 *
 * @see numbered for a numbered list
 * @stability experimental
 * @category constructors
 * @since 0.6.0
 */
export const bullets = (items: ReadonlyArray<ListItem>, options?: {
  readonly level?: number | undefined
  readonly bullet?: Omit<Bullet, "numbered" | "start"> | undefined
}): ReadonlyArray<Paragraph> => listParagraphs(items, options?.level ?? 0, () => options?.bullet ?? {})

const nestedNumbering: ReadonlyArray<NumberingStyle> = ["1.", "a.", "i."]

/**
 * Creates the paragraphs of a numbered list, with sub-items one level further in.
 *
 * **Details**
 *
 * The list's own items show `style` (default `"1."`) counting from `start` (default
 * `1`). Sub-items count from 1 again under each item, in `"a."`, `"i."` and `"1."`
 * by turns.
 *
 * **Example** (A numbered list with sub-items)
 *
 * ```ts
 * import { Pptx } from "@jpowersdev/effect-office"
 *
 * const steps = Pptx.numbered([
 *   "Export the timecards",
 *   { content: "Check the exceptions", items: ["Missed punches", "Overtime"] },
 *   "Approve"
 * ])
 * ```
 *
 * @see bullets for a bulleted list
 * @stability experimental
 * @category constructors
 * @since 0.6.0
 */
export const numbered = (items: ReadonlyArray<ListItem>, options?: {
  readonly level?: number | undefined
  readonly style?: NumberingStyle | undefined
  readonly start?: number | undefined
}): ReadonlyArray<Paragraph> => {
  const top = options?.level ?? 0
  return listParagraphs(items, top, (level) =>
    level === top
      ? { numbered: options?.style ?? "1.", ...(options?.start === undefined ? {} : { start: options.start }) }
      : { numbered: nestedNumbering[(level - top) % nestedNumbering.length]! })
}

/**
 * Creates a slide from the layout with a name, such as `"Title and Content"`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const slide = (layout: string, options: {
  readonly background?: string | undefined
  readonly title?: RichText.Content | undefined
  readonly body?: ReadonlyArray<RichText.Content | Paragraph> | undefined
  readonly placeholders?: Readonly<Record<string, PlaceholderContent | undefined>> | undefined
  readonly shapes?: ReadonlyArray<Shape> | undefined
  readonly notes?: string | undefined
  readonly transition?: SlideTransition | undefined
  readonly reveal?: SlideReveal | undefined
  readonly animations?: ReadonlyArray<SlideAnimation> | undefined
}): Slide => ({ _tag: "Slide", layout, ...options })

/**
 * Creates an image payload for a layout placeholder in `Slide.placeholders`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.4.0
 */
export const placeholderImage = (
  bytes: Uint8Array,
  options?: {
    readonly alt?: string | undefined
    readonly fit?: ImageFit | undefined
    readonly crop?: Crop | undefined
  }
): PlaceholderImage => ({ _tag: "PlaceholderImage", bytes, ...options })

/**
 * Creates a table payload for a layout placeholder in `Slide.placeholders`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.4.0
 */
export const placeholderTable = (
  rows: ReadonlyArray<ReadonlyArray<RichText.Content | TableCell>>,
  options?: Omit<PlaceholderTable, "_tag" | "rows">
): PlaceholderTable => ({ _tag: "PlaceholderTable", rows, ...options })

/**
 * Creates a styled or spanning table cell for `Pptx.table`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const cell = (
  content: RichText.Content,
  options?: Omit<TableCell, "_tag" | "content">
): TableCell => ({ _tag: "TableCell", content, ...options })

/**
 * Creates a text box or preset geometry shape. Positions, sizes and padding are in inches.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const textBox = (
  box: Omit<TextBox, "_tag" | "paragraphs">,
  paragraphs: ReadonlyArray<RichText.Content | Paragraph>
): TextBox => ({ _tag: "TextBox", ...box, paragraphs })

/**
 * Creates a PNG or JPEG image shape. Positions and sizes are in inches.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const image = (
  bytes: Uint8Array,
  box: {
    readonly x: number
    readonly y: number
    readonly width: number
    readonly height?: number | undefined
    readonly alt?: string | undefined
    readonly fit?: ImageFit | undefined
    readonly crop?: Crop | undefined
  }
): Image => ({ _tag: "Image", bytes, ...box })

/**
 * Creates a table shape. Positions and sizes are in inches.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const table = (
  box: Omit<Table, "_tag" | "rows">,
  rows: ReadonlyArray<ReadonlyArray<RichText.Content | TableCell>>
): Table => ({ _tag: "Table", ...box, rows })

/**
 * Creates a chart shape. Positions and sizes are in inches.
 *
 * **Example** (Adding a chart to a slide)
 *
 * ```ts import.meta.vitest
 * import { Pptx } from "@jpowersdev/effect-office"
 *
 * const shape = Pptx.chart({
 *   type: "column",
 *   categories: ["Q1", "Q2", "Q3"],
 *   series: [{ name: "Revenue", values: [120, 134, 151], numberFormat: "$#,##0" }],
 *   title: "Revenue"
 * }, { x: 1, y: 1.5, width: 8, height: 4.5 })
 * const presentation = Pptx.empty.pipe(Pptx.append([Pptx.slide("Blank", { shapes: [shape] })]))
 *
 * Pptx.charts(presentation, Pptx.nodes(presentation)[0]!)[0]?.chart.title // => "Revenue"
 * ```
 *
 * @stability experimental
 * @category constructors
 * @since 0.6.0
 */
export const chart = (
  chart: ChartModel.Chart,
  box: {
    readonly x: number
    readonly y: number
    readonly width: number
    readonly height: number
    readonly name?: string | undefined
  }
): Chart => ({ _tag: "Chart", chart, ...box })

/**
 * Creates a chart for a layout placeholder, for `Slide.placeholders`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.6.0
 */
export const placeholderChart = (chart: ChartModel.Chart): PlaceholderChart => ({ _tag: "PlaceholderChart", chart })

// -- empty presentation -----------------------------------------------------

const slideType = (name: string) => `application/vnd.openxmlformats-officedocument.presentationml.${name}+xml`

const make = (pkg: Opc.Package, main: string): Presentation => makeFile("Presentation", pkg, main)

/** The presentation with another package, keeping its registered fonts. */
const withPackage = (self: Presentation, pkg: Opc.Package): Presentation => {
  const next = make(pkg, self.main)
  return self.fonts === undefined ? next : { ...next, fonts: self.fonts }
}

const idOf = (pkg: Opc.Package, owner: string, path: string): string =>
  Arr.filter(Opc.relationships(pkg, owner), (rel) => rel.path === path)[0]?.id ?? ""

const main = "ppt/presentation.xml"
const masterPath = "ppt/slideMasters/slideMaster1.xml"

/**
 * A widescreen presentation without slides.
 *
 * **Details**
 *
 * Its built-in layouts are `"Title Slide"`, `"Title and Content"`,
 * `"Title Only"`, `"Blank"`, `"Section Header"`, `"Two Content"`,
 * `"Comparison"`, and `"Picture with Caption"`.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: Presentation = pipe(
  Opc.addPart(Opc.empty, "", {
    path: main,
    type: "officeDocument",
    contentType: slideType("presentation.main"),
    xml: el("p:presentation", Theme.xmlns)
  }),
  (pkg) =>
    Opc.addPart(pkg, main, {
      path: masterPath,
      type: "slideMaster",
      contentType: slideType("slideMaster"),
      xml: Theme.master([])
    }),
  (pkg) =>
    Arr.reduce(Theme.layouts, pkg, (pkg, xml, index) => {
      const path = `ppt/slideLayouts/slideLayout${index + 1}.xml`
      return Opc.relate(
        Opc.addPart(pkg, masterPath, { path, type: "slideLayout", contentType: slideType("slideLayout"), xml }),
        path,
        "slideMaster",
        masterPath
      )
    }),
  (pkg) =>
    Opc.addPart(pkg, masterPath, {
      path: "ppt/theme/theme1.xml",
      type: "theme",
      contentType: "application/vnd.openxmlformats-officedocument.theme+xml",
      xml: Theme.theme
    }),
  (pkg) => {
    const layouts = Arr.map(Opc.related(pkg, masterPath, "slideLayout"), (path) => idOf(pkg, masterPath, path))
    return Opc.setXml(pkg, masterPath, Theme.master(layouts))
  },
  (pkg) =>
    Opc.setXml(
      pkg,
      main,
      el("p:presentation", Theme.xmlns, [
        el("p:sldMasterIdLst", {}, [
          el("p:sldMasterId", { id: "2147483648", "r:id": idOf(pkg, main, masterPath) })
        ]),
        el("p:sldIdLst"),
        el("p:sldSz", { cx: Theme.emu(40 / 3), cy: Theme.emu(7.5) }),
        el("p:notesSz", { cx: Theme.emu(7.5), cy: Theme.emu(10) })
      ])
    ),
  (pkg) => make(pkg, main)
)

// -- reading ----------------------------------------------------------------

const root = (presentation: Presentation): Xml.Element => Opc.getXml(presentation.package, presentation.main)!

interface SlideId {
  readonly path: string
  readonly element: Xml.Element
}

const slideIds = (presentation: Presentation): ReadonlyArray<SlideId> => {
  const paths = new Map(
    Arr.map(Opc.relationships(presentation.package, presentation.main), (rel) => [rel.id, rel.path])
  )
  return Arr.flatMap(elements(child(root(presentation), "p:sldIdLst") ?? el("p:sldIdLst")), (element) => {
    const path = paths.get(relationshipId(element))
    return path === undefined ? [] : [{ path, element }]
  })
}

// The prefix of `r:id` is the producer's choice, and slides also have a plain `id`
const relationshipId = (element: Xml.Element): string =>
  Arr.filter(Record.toEntries(element.attributes), ([name]) => Str.endsWith(":id")(name))[0]?.[1] ?? ""

interface Layout {
  readonly name: string
  readonly path: string
  readonly masterPath: string
  readonly xml: Xml.Element
}

interface InternalSlot extends PlaceholderInfo {
  readonly rawType: string | undefined
  readonly rawIdx: string | undefined
  readonly rawOrient: string | undefined
  readonly rawSz: string | undefined
}

const layoutsOf = (presentation: Presentation): ReadonlyArray<Layout> =>
  pipe(
    Opc.related(presentation.package, presentation.main, "slideMaster"),
    Arr.flatMap((masterPath) =>
      Arr.flatMap(Opc.related(presentation.package, masterPath, "slideLayout"), (path) => {
        const xml = Opc.getXml(presentation.package, path)
        return xml === undefined ? [] : [{ name: child(xml, "p:cSld")?.attributes.name ?? "", path, masterPath, xml }]
      })
    )
  )

const emusPerInch = 914_400

const parseXfrmBox = (xfrm: Xml.Element | undefined): PlaceholderBox | undefined => {
  if (xfrm === undefined) return undefined
  const off = child(xfrm, "a:off")
  const ext = child(xfrm, "a:ext")
  if (off === undefined || ext === undefined) return undefined
  const x = Number(off.attributes.x)
  const y = Number(off.attributes.y)
  const cx = Number(ext.attributes.cx)
  const cy = Number(ext.attributes.cy)
  if (
    !Number.isFinite(x) || !Number.isFinite(y) || !Number.isFinite(cx) || !Number.isFinite(cy) || cx <= 0 || cy <= 0
  ) {
    return undefined
  }
  return {
    x: x / emusPerInch,
    y: y / emusPerInch,
    width: cx / emusPerInch,
    height: cy / emusPerInch
  }
}

const parsePlaceholderIdx = (raw: string | undefined): number | undefined => {
  if (raw === undefined || !/^\d+$/.test(raw)) return undefined
  const n = Number(raw)
  return Number.isSafeInteger(n) ? n : undefined
}

/** The names a kind of shape gives its non-visual properties; none for shapes that fill no placeholder. */
const nonVisual: { readonly [name: string]: string } = {
  "p:sp": "p:nvSpPr",
  "p:pic": "p:nvPicPr",
  "p:graphicFrame": "p:nvGraphicFramePr"
}

const transformOf = (shape: Xml.Element): Xml.Element | undefined =>
  shape.name === "p:graphicFrame" ? child(shape, "p:xfrm") : descend(shape, "p:spPr", "a:xfrm")

const slotOf = (shape: Xml.Element): InternalSlot | undefined => {
  const nv = nonVisual[shape.name]
  const ph = nv === undefined ? undefined : descend(shape, nv, "p:nvPr", "p:ph")
  if (nv === undefined || ph === undefined) return undefined
  const rawType = ph.attributes.type
  const rawIdx = ph.attributes.idx
  const idx = parsePlaceholderIdx(rawIdx)
  const box = parseXfrmBox(transformOf(shape))
  return {
    name: descend(shape, nv, "p:cNvPr")?.attributes.name ?? "",
    type: rawType ?? "obj",
    rawType,
    rawIdx,
    rawOrient: ph.attributes.orient,
    rawSz: ph.attributes.sz,
    ...(idx === undefined ? {} : { idx }),
    ...(box === undefined ? {} : { box })
  }
}

const rawSlotsOf = (xml: Xml.Element): ReadonlyArray<InternalSlot> =>
  Arr.flatMap(
    elements(descend(xml, "p:cSld", "p:spTree") ?? el("p:spTree")),
    (shape) => Option.toArray(Option.fromUndefinedOr(slotOf(shape)))
  )

const chromePlaceholderTypes: ReadonlyArray<string> = ["dt", "ftr", "sldNum", "hdr"]
const contentPlaceholderTypes: ReadonlyArray<string> = ["body", "subTitle", "obj", "pic", "tbl"]

const inheritMasterBox = (
  slot: InternalSlot,
  masterSlots: ReadonlyArray<InternalSlot>
): PlaceholderBox | undefined => {
  if (slot.box !== undefined) return slot.box
  if (slot.type === "title" || slot.type === "ctrTitle") {
    return Arr.filter(masterSlots, (m) => (m.type === "title" || m.type === "ctrTitle") && m.box !== undefined)[0]?.box
  }
  if (Arr.contains(chromePlaceholderTypes, slot.type)) {
    return Arr.filter(masterSlots, (m) => m.type === slot.type && m.box !== undefined)[0]?.box
  }
  const effectiveIdx = slot.rawIdx === undefined ? 0 : slot.idx
  if (slot.type !== "obj") {
    const exactType = Arr.filter(masterSlots, (m) => m.type === slot.type && m.box !== undefined)
    const exactWithIdx = effectiveIdx === undefined
      ? undefined
      : Arr.filter(exactType, (m) => (m.rawIdx === undefined ? 0 : m.idx) === effectiveIdx)[0]
    if (exactWithIdx?.box !== undefined) return exactWithIdx.box
    if (exactType[0]?.box !== undefined) return exactType[0].box
  }
  const compatibleMasters = Arr.filter(
    masterSlots,
    (m) => Arr.contains(contentPlaceholderTypes, m.type) && m.box !== undefined
  )
  const byIdx = effectiveIdx === undefined
    ? undefined
    : Arr.filter(compatibleMasters, (m) => (m.rawIdx === undefined ? 0 : m.idx) === effectiveIdx)[0]
  if (byIdx?.box !== undefined) return byIdx.box
  return Arr.filter(compatibleMasters, (m) => m.type === "body" || m.type === "obj")[0]?.box
}

const masterOf = (presentation: Presentation, layout: Layout): string =>
  Opc.related(presentation.package, layout.path, "slideMaster")[0] ?? layout.masterPath

/** The placeholder shapes of a layout, in the order of its slots. */
const placeholderShapesOf = (xml: Xml.Element): ReadonlyArray<Xml.Element> =>
  Arr.filter(
    elements(descend(xml, "p:cSld", "p:spTree") ?? el("p:spTree")),
    (shape) => slotOf(shape) !== undefined
  )

const slotsOfLayout = (presentation: Presentation, layout: Layout): ReadonlyArray<InternalSlot> => {
  const masterPath = masterOf(presentation, layout)
  const masterXml = Opc.getXml(presentation.package, masterPath)
  const masterSlots = masterXml === undefined ? [] : rawSlotsOf(masterXml)
  return Arr.map(rawSlotsOf(layout.xml), (slot): InternalSlot => {
    const box = inheritMasterBox(slot, masterSlots)
    return box === undefined ? slot : { ...slot, box }
  })
}

/**
 * Metadata about a slide layout and its placeholders.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface LayoutInfo {
  readonly name: string
  readonly placeholders: ReadonlyArray<string>
  readonly slots: ReadonlyArray<PlaceholderInfo>
}

/**
 * Lists the names of the layouts that slides can use.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const layouts = (presentation: Presentation): ReadonlyArray<string> =>
  presentation.pipe(layoutsOf, Arr.map((layout) => layout.name))

/**
 * Lists each slide layout along with its placeholder types and structured slot
 * metadata (`name`, `type`, `idx`, and resolved `box` in inches).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const layoutInfo = (presentation: Presentation): ReadonlyArray<LayoutInfo> =>
  presentation.pipe(
    layoutsOf,
    Arr.map((layout): LayoutInfo => {
      const slots = slotsOfLayout(presentation, layout)
      return {
        name: layout.name,
        placeholders: Arr.map(slots, (slot) => slot.type),
        slots: Arr.map(slots, ({ name, type, idx, box }): PlaceholderInfo => ({
          name,
          type,
          ...(idx === undefined ? {} : { idx }),
          ...(box === undefined ? {} : { box })
        }))
      }
    })
  )

/**
 * The size of a presentation's slides: a preset, or a width and height in inches.
 *
 * **Details**
 *
 * | Preset         | Size (inches)  | PowerPoint calls it    |
 * | -------------- | -------------- | ---------------------- |
 * | `"widescreen"` | 13.333 × 7.5   | Widescreen             |
 * | `"16:9"`       | 10 × 5.625     | On-screen Show (16:9)  |
 * | `"16:10"`      | 10 × 6.25      | On-screen Show (16:10) |
 * | `"4:3"`        | 10 × 7.5       | On-screen Show (4:3)   |
 * | `"a4"`         | 10.833 × 7.5   | A4 Paper               |
 * | `"letter"`     | 10 × 7.5       | Letter Paper           |
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type SlideSize =
  | "widescreen"
  | "16:9"
  | "16:10"
  | "4:3"
  | "a4"
  | "letter"
  | { readonly width: number; readonly height: number }

// Width and height in EMUs, and the size's name in `p:sldSz`
const presetSizes: { readonly [preset: string]: readonly [number, number, string | undefined] } = {
  widescreen: [12_192_000, 6_858_000, undefined],
  "16:9": [9_144_000, 5_143_500, "screen16x9"],
  "16:10": [9_144_000, 5_715_000, "screen16x10"],
  "4:3": [9_144_000, 6_858_000, "screen4x3"],
  a4: [9_906_000, 6_858_000, "A4"],
  letter: [9_144_000, 6_858_000, "letter"]
}

// PowerPoint's limits on a slide's width and height: 1 to 56 inches
const minSlideEmu = 914_400
const maxSlideEmu = 51_206_400

/**
 * Returns the width and height of the presentation's slides, in inches.
 *
 * @see setSlideSize to change it
 * @stability experimental
 * @category accessors
 * @since 0.6.0
 */
export const slideSize = (presentation: Presentation): { readonly width: number; readonly height: number } => {
  const size = child(root(presentation), "p:sldSz")?.attributes
  const cx = Number(size?.cx)
  const cy = Number(size?.cy)
  return {
    width: (Number.isFinite(cx) && cx > 0 ? cx : 12_192_000) / emusPerInch,
    height: (Number.isFinite(cy) && cy > 0 ? cy : 6_858_000) / emusPerInch
  }
}

/**
 * Registers a font for the text of slides: to measure it in when text is fitted to its box
 * (`autofit`), and to draw it with `svg`.
 *
 * **Details**
 *
 * `typeface` is the name slides give the font, such as `"Aptos"`, matched without
 * regard to case. `font` is a font read with `Font.decode`, or the bytes of a TTF, OTF or
 * TTC file; read WOFF and WOFF2 files with `Font.decode` first. A font is one face, so register the bold and italic ones too for
 * text in those styles. Arial, Times New Roman, Courier New, Calibri and Cambria need
 * no file. The fonts are not written into the presentation, so
 * register them again on a presentation read from a file.
 *
 * **Gotchas**
 *
 * Throws an `OfficeError` when given bytes that are not a font file it can read.
 *
 * @stability experimental
 * @category editing
 * @since 0.6.0
 */
export const registerFont: {
  (
    typeface: string,
    font: Uint8Array | Font,
    options?: { readonly bold?: boolean | undefined; readonly italic?: boolean | undefined }
  ): (self: Presentation) => Presentation
  (
    self: Presentation,
    typeface: string,
    font: Uint8Array | Font,
    options?: { readonly bold?: boolean | undefined; readonly italic?: boolean | undefined }
  ): Presentation
} = dual(
  (args) => Predicate.isTagged(args[0], "Presentation"),
  (
    self: Presentation,
    typeface: string,
    font: Uint8Array | Font,
    options?: { readonly bold?: boolean | undefined; readonly italic?: boolean | undefined }
  ): Presentation => {
    if (Str.trim(typeface).length === 0) throw unsupported("A registered font needs the typeface slides name it by")
    const bytes = sourceBytes(font)
    fontMetricsOf(bytes)
    const face: FontFace = { typeface, bold: options?.bold ?? false, italic: options?.italic ?? false, bytes }
    const key = Fit.faceKey(face.typeface, face.bold, face.italic)
    const others = Arr.filter(
      self.fonts ?? [],
      (other) => Fit.faceKey(other.typeface, other.bold, other.italic) !== key
    )
    return { ...self, fonts: [...others, face] }
  }
)

const parsedFonts = new WeakMap<Uint8Array, Fit.Metrics>()

/** The measure of a font file, read once. Throws when the file is not a font it can read. */
const fontMetricsOf = (bytes: Uint8Array): Fit.Metrics => {
  const cached = parsedFonts.get(bytes)
  if (cached !== undefined) return cached
  const metrics = Fit.fontMetrics(readFontOrThrow(bytes))
  parsedFonts.set(bytes, metrics)
  return metrics
}

/** The registered fonts of a presentation, ready to measure in. */
const fontsOf = (presentation: Presentation): Fit.Fonts =>
  new Map(
    Arr.map(
      presentation.fonts ?? [],
      (font) => [Fit.faceKey(font.typeface, font.bold, font.italic), fontMetricsOf(font.bytes)] as const
    )
  )

/** The message for text in a face autofit cannot measure. */
const missingFontMessage = (missing: Fit.MissingFont): string => {
  const style = missing.bold && missing.italic
    ? "bold italic"
    : missing.bold
    ? "bold"
    : missing.italic
    ? "italic"
    : "regular"
  const options = missing.bold || missing.italic
    ? `, { ${Arr.join([...(missing.bold ? ["bold: true"] : []), ...(missing.italic ? ["italic: true"] : [])], ", ")} }`
    : ""
  return `Autofit cannot measure text in "${missing.typeface}" (${style}) without its font file; register it with registerFont(presentation, "${missing.typeface}", bytes${options})`
}

/**
 * Changes the size of the presentation's slides, scaling what is already on them.
 *
 * **Details**
 *
 * The shapes of every slide, layout and master move and stretch with the slide, so
 * layouts fill the new size and slides keep their arrangement. Pictures keep their
 * shape: they grow or shrink by the smaller of the two changes, centered where they
 * would have gone. Tables resize their columns and rows. Text keeps its size, and
 * notes pages are not changed. Pass `scale: false` to change only the size.
 *
 * **Gotchas**
 *
 * Throws when a width or height is not from 1 to 56 inches, PowerPoint's limits.
 * Shapes inside a group stretch with the group, pictures included.
 *
 * **Example** (A 4:3 deck)
 *
 * ```ts
 * import { Pptx } from "@jpowersdev/effect-office"
 *
 * const deck = Pptx.empty.pipe(Pptx.setSlideSize("4:3"))
 * Pptx.slideSize(deck) // => { width: 10, height: 7.5 }
 * ```
 *
 * @see slideSize to read it
 * @stability experimental
 * @category editing
 * @since 0.6.0
 */
export const setSlideSize: {
  (size: SlideSize, options?: { readonly scale?: boolean | undefined }): (self: Presentation) => Presentation
  (self: Presentation, size: SlideSize, options?: { readonly scale?: boolean | undefined }): Presentation
} = dual(
  (args) => Predicate.isTagged(args[0], "Presentation"),
  (self: Presentation, size: SlideSize, options?: { readonly scale?: boolean | undefined }): Presentation => {
    const [cx, cy, type] = typeof size === "string"
      ? presetSizes[size] ?? (() => {
        throw unsupported(`Unknown slide size "${size}"`)
      })()
      : [Math.round(size.width * emusPerInch), Math.round(size.height * emusPerInch), undefined]
    for (const value of [cx, cy]) {
      if (!(Number.isFinite(value) && value >= minSlideEmu && value <= maxSlideEmu)) {
        throw unsupported(`A slide's width and height are from 1 to 56 inches, got ${value / emusPerInch}`)
      }
    }
    const before = slideSize(self)
    const sx = cx / (before.width * emusPerInch)
    const sy = cy / (before.height * emusPerInch)
    const attributes: Record<string, string> = {
      cx: String(cx),
      cy: String(cy),
      ...(type === undefined ? {} : { type })
    }
    const presentation = updateChild(
      root(self),
      "p:sldSz",
      [
        "p:notesSz",
        "p:smartTags",
        "p:embeddedFontLst",
        "p:custShowLst",
        "p:photoAlbum",
        "p:custDataLst",
        "p:kinsoku",
        "p:defaultTextStyle",
        "p:modifyVerifier",
        "p:extLst"
      ],
      () => el("p:sldSz", attributes)
    )
    let pkg = Opc.setXml(self.package, self.main, presentation)
    if (options?.scale !== false && (sx !== 1 || sy !== 1)) {
      const masters = Opc.related(self.package, self.main, "slideMaster")
      const parts = [
        ...masters,
        ...Arr.flatMap(masters, (path) => Opc.related(self.package, path, "slideLayout")),
        ...Opc.related(self.package, self.main, "slide")
      ]
      for (const path of new Set(parts)) {
        const xml = Opc.getXml(pkg, path)
        if (xml !== undefined) pkg = Opc.setXml(pkg, path, Sizes.scaleSlidePart(xml, sx, sy))
      }
    }
    return withPackage(self, pkg)
  }
)

/**
 * Reads the presentation's core metadata (`docProps/core.xml`).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const metadata = (presentation: Presentation): Metadata => readCoreMetadata(presentation.package)

/**
 * Updates the presentation's core metadata (`docProps/core.xml`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setMetadata: {
  (meta: Metadata): (self: Presentation) => Presentation
  (self: Presentation, meta: Metadata): Presentation
} = dual(
  2,
  (self: Presentation, meta: Metadata): Presentation => withPackage(self, writeCoreMetadata(self.package, meta))
)

const notesBodyShape = (id: string, text: string): Xml.Element =>
  el("p:sp", {}, [
    el("p:nvSpPr", {}, [
      el("p:cNvPr", { id, name: "Notes Placeholder 1" }),
      el("p:cNvSpPr", {}, [el("a:spLocks", { noGrp: "1" })]),
      el("p:nvPr", {}, [el("p:ph", { type: "body", idx: "1" })])
    ]),
    el("p:spPr"),
    el("p:txBody", {}, [
      el("a:bodyPr"),
      el("a:lstStyle"),
      ...Arr.map(Str.split("\n")(text), (line) => Paragraphs.paragraphElement(line, undefined))
    ])
  ])

const nextShapeId = (xml: Xml.Element): number => {
  let maxId = 1
  for (const cNvPr of descendants(xml, "p:cNvPr")) {
    const n = Number(cNvPr.attributes.id)
    if (Number.isInteger(n) && n > maxId) maxId = n
  }
  return maxId + 1
}

const notesSlideXml = (text: string): Xml.Element =>
  el("p:notes", Theme.xmlns, [
    el("p:cSld", {}, [
      el("p:spTree", {}, [
        el("p:nvGrpSpPr", {}, [
          el("p:cNvPr", { id: "1", name: "" }),
          el("p:cNvGrpSpPr"),
          el("p:nvPr")
        ]),
        el("p:grpSpPr", {}, [
          el("a:xfrm", {}, [
            el("a:off", { x: "0", y: "0" }),
            el("a:ext", { cx: "0", cy: "0" }),
            el("a:chOff", { x: "0", y: "0" }),
            el("a:chExt", { cx: "0", cy: "0" })
          ])
        ]),
        notesBodyShape("2", text)
      ])
    ]),
    el("p:clrMapOvr", {}, [el("a:masterClrMapping")])
  ])

const isNotesBody = (shape: Xml.Element): boolean => placeholderOf(shape)?.attributes.type === "body"

const updateNotesBodyXml = (existingXml: Xml.Element, text: string): Xml.Element => {
  const newParagraphs = Arr.map(Str.split("\n")(text), (line) => Paragraphs.paragraphElement(line, undefined))
  let updated = false
  const mapped = mapChildren(existingXml, (node) => {
    if (node.name !== "p:cSld") return node
    return mapChildren(node, (cSldChild) => {
      if (cSldChild.name !== "p:spTree") return cSldChild
      return mapChildren(cSldChild, (sp) => {
        if (updated || sp.name !== "p:sp" || !isNotesBody(sp)) return sp
        updated = true
        return updateChild(sp, "p:txBody", [], (txBody) => {
          const bodyPr = child(txBody, "a:bodyPr") ?? el("a:bodyPr")
          const lstStyle = child(txBody, "a:lstStyle") ?? el("a:lstStyle")
          return el("p:txBody", {}, [bodyPr, lstStyle, ...newParagraphs])
        })
      })
    })
  })
  if (updated) return mapped
  // Preserve existing shapes (footers, headers, slide thumbnails) and insert before trailing p:extLst
  let appended = false
  const bodyShape = notesBodyShape(String(nextShapeId(existingXml)), text)
  const withAppended = mapChildren(existingXml, (node) => {
    if (node.name !== "p:cSld") return node
    return mapChildren(node, (cSldChild) => {
      if (cSldChild.name !== "p:spTree") return cSldChild
      appended = true
      const extIdx = Arr.findFirstIndex(cSldChild.children, (ch) => typeof ch !== "string" && ch.name === "p:extLst")
      const nextChildren = Option.isNone(extIdx)
        ? [...cSldChild.children, bodyShape]
        : [
          ...cSldChild.children.slice(0, extIdx.value),
          bodyShape,
          ...cSldChild.children.slice(extIdx.value)
        ]
      return withChildren(cSldChild, nextChildren)
    })
  })
  return appended ? withAppended : notesSlideXml(text)
}

const attachNotesPart = (pkg: Opc.Package, slidePath: string, text: string): Opc.Package => {
  const existing = Opc.related(pkg, slidePath, "notesSlide")[0]
  if (existing !== undefined) {
    const existingXml = Opc.getXml(pkg, existing)
    return Opc.setXml(
      pkg,
      existing,
      existingXml === undefined ? notesSlideXml(text) : updateNotesBodyXml(existingXml, text)
    )
  }
  const xml = notesSlideXml(text)
  const notesPath = Opc.freePath(pkg, "ppt/notesSlides/notesSlide")
  const withNotes = Opc.addPart(pkg, slidePath, {
    path: notesPath,
    type: "notesSlide",
    contentType: slideType("notesSlide"),
    xml
  })
  return Opc.relate(withNotes, notesPath, "slide", slidePath)
}

/**
 * Reads the speaker notes text attached to a slide, or `undefined` if none exist.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const notes: {
  (slide: Node): (self: Presentation) => string | undefined
  (self: Presentation, slide: Node): string | undefined
} = dual(2, (self: Presentation, slide: Node): string | undefined => {
  const notesPath = Opc.related(self.package, slide.path, "notesSlide")[0]
  if (notesPath === undefined) return undefined
  const xml = Opc.getXml(self.package, notesPath)
  if (xml === undefined) return undefined
  const body = Arr.filter(shapesOf(xml), isNotesBody)[0]
  return body === undefined ? undefined : textOf(body)
})

/**
 * A chart on a slide, with its shape's name and box in inches from the top left.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface SlideChart {
  readonly name: string
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly chart: ChartModel.Chart
}

/**
 * Reads the charts on a slide, in the order they are drawn.
 *
 * **Details**
 *
 * The data comes from the copy that the chart keeps of it, which PowerPoint updates
 * whenever the data is edited. A chart that is in a group is placed within the
 * group.
 *
 * **Gotchas**
 *
 * Charts of kinds that `Chart` has no model for (radar, bubble, stock and surface
 * charts) are left out. So are the parts of a chart it has no field for, such as
 * trendlines and 3-D effects, and plots it cannot draw together with the chart's
 * main one, such as a line over horizontal bars. A title that PowerPoint or Excel
 * fills in by itself reads as the text it shows.
 *
 * @stability experimental
 * @category accessors
 * @since 0.6.0
 */
export const charts: {
  (slide: Node): (self: Presentation) => ReadonlyArray<SlideChart>
  (self: Presentation, slide: Node): ReadonlyArray<SlideChart>
} = dual(2, (self: Presentation, slide: Node): ReadonlyArray<SlideChart> => {
  const xml = Opc.getXml(self.package, slide.path)
  if (xml === undefined) return []
  const rels = Opc.relationships(self.package, slide.path)
  return Arr.flatMap(descendants(xml, "p:graphicFrame"), (frame): ReadonlyArray<SlideChart> => {
    const reference = descend(frame, "a:graphic", "a:graphicData", "c:chart")
    const id = reference === undefined
      ? undefined
      : Arr.filter(Record.toEntries(reference.attributes), ([name]) => Str.endsWith(":id")(name))[0]?.[1]
    const path = Arr.filter(rels, (rel) => rel.id === id)[0]?.path
    const chartXml = path === undefined ? undefined : Opc.getXml(self.package, path)
    const read = chartXml === undefined ? undefined : ChartXml.readChart(chartXml)
    const box = parseXfrmBox(child(frame, "p:xfrm"))
    if (read === undefined || box === undefined) return []
    const name = descend(frame, "p:nvGraphicFramePr", "p:cNvPr")?.attributes.name ?? ""
    return [{ name, ...box, chart: read }]
  })
})

/**
 * How to draw a slide.
 *
 * **Details**
 *
 * - `findFont` looks for the font file, or the `Font`, of a font that the slide's text is in and that
 *   is not registered with `registerFont`. When it is left out or finds nothing, a font like
 *   Helvetica, Times or Courier stands in.
 * - `fallbackFonts` are tried in order for characters that the text's own font does not have,
 *   such as Chinese or emoji.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export interface SvgOptions<E = never, R = never> {
  readonly findFont?: ((font: MissingFont) => Effect.Effect<Uint8Array | Font | undefined, E, R>) | undefined
  readonly fallbackFonts?: ReadonlyArray<Uint8Array | Font> | undefined
}

/**
 * A slide drawn as SVG.
 *
 * **Details**
 *
 * `svg` is a whole SVG document, `width` and `height` pixels large as browsers count them, 96 to
 * the inch. `problems` says what could not be drawn as PowerPoint shows it, such as a font there is
 * no file of. It is empty for a slide that is drawn in full.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export interface SlideSvg {
  readonly svg: string
  readonly width: number
  readonly height: number
  readonly problems: ReadonlyArray<string>
}

/**
 * Draws a slide as an SVG document, for previews, thumbnails and pages that show a deck.
 *
 * **When to use**
 *
 * Use to show slides without PowerPoint. The SVG needs nothing else: pictures are in it, and text
 * is drawn as outlines, so it looks the same on every computer.
 *
 * **Details**
 *
 * Draws the background, what the slide's master and layout put on it, shapes, text, pictures,
 * tables, charts and SmartArt, with the colors and fonts of the theme. Lines break where PowerPoint
 * breaks them when the text's fonts are registered with `registerFont`, or found by `findFont`.
 *
 * Fails with an `OfficeError` when the slide is not in the presentation, or when a font that is
 * given cannot be read.
 *
 * **Gotchas**
 *
 * What cannot be drawn is left out and listed in `problems`: unsupported chart kinds, text bent to
 * a shape, 3-D looks, and pictures in Windows' own formats (EMF and WMF). Animations and
 * transitions do not show, and hidden slides are drawn like any other.
 *
 * **Example** (Drawing every slide)
 *
 * ```ts import.meta.vitest
 * import { Effect } from "effect"
 * import { Pptx } from "@jpowersdev/effect-office"
 *
 * const deck = Pptx.empty.pipe(
 *   Pptx.append([Pptx.slide("Title Slide", { title: "Unit 4 West", body: ["Staffing for next week"] })])
 * )
 * const slides = await Effect.runPromise(
 *   Effect.forEach(Pptx.nodes(deck), (slide) => Pptx.svg(deck, slide), { concurrency: 1 })
 * )
 * slides[0]?.width // => 1280
 * slides[0]?.problems // => []
 * ```
 *
 * @see registerFont to draw text in its own font
 * @stability experimental
 * @category rendering
 * @since 0.14.0
 */
export const svg: {
  <E = never, R = never>(
    slide: Node,
    options?: SvgOptions<E, R>
  ): (self: Presentation) => Effect.Effect<SlideSvg, OfficeError | E, R>
  <E = never, R = never>(
    self: Presentation,
    slide: Node,
    options?: SvgOptions<E, R>
  ): Effect.Effect<SlideSvg, OfficeError | E, R>
} = dual(
  (args) => Predicate.isTagged(args[0], "Presentation"),
  Effect.fnUntraced(function*<E, R>(self: Presentation, slide: Node, options?: SvgOptions<E, R>) {
    if (Opc.getXml(self.package, slide.path) === undefined) {
      return yield* OfficeError.make({
        reason: NotFound.make({ message: `The presentation has no slide ${slide.path}` })
      })
    }
    const context = yield* Effect.context<R>()
    const look = options?.findFont
    const drawing: Effect.Effect<SlideDrawing, OfficeError | E> = drawSlide(self.package, self.main, slide.path, {
      registered: self.fonts ?? [],
      // The error of a search passes through the drawing, which only knows its own
      findFont: look === undefined
        ? undefined
        : ((font: MissingFont) => Effect.provideContext(look(font), context)) as FindFont,
      fallbacks: options?.fallbackFonts ?? []
    })
    const drawn = yield* drawing
    return {
      svg: drawn.svg,
      width: Math.round(drawn.width * 4 / 3),
      height: Math.round(drawn.height * 4 / 3),
      problems: drawn.problems
    }
  })
)

/**
 * Sets or replaces the speaker notes on an existing slide.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setNotes: {
  (slide: Node, text: string): (self: Presentation) => Presentation
  (self: Presentation, slide: Node, text: string): Presentation
} = dual(
  3,
  (self: Presentation, slide: Node, text: string): Presentation =>
    withPackage(self, attachNotesPart(self.package, slide.path, text))
)

// -- filling the placeholders of existing slides ----------------------------

/**
 * A placeholder of a slide that is already in a presentation, with what it holds.
 *
 * **Details**
 *
 * `name`, `idx` and `type` are what `fillPlaceholders` finds it by, and `box` is where
 * it is, in inches. `content` is `"empty"` for a placeholder without text, and for one
 * that the layout has and the slide does not show. `"other"` is content such as
 * SmartArt or a video. `text` is all the text in it, with one line for each paragraph.
 *
 * @stability experimental
 * @category models
 * @since 0.11.0
 */
export interface SlidePlaceholder extends PlaceholderInfo {
  readonly content: "empty" | "text" | "image" | "table" | "chart" | "other"
  readonly text: string
}

interface SlideSlot extends InternalSlot {
  /** The shape on the slide, and the child of the shape tree that it is or is in. */
  readonly shape: Xml.Element | undefined
  readonly node: Xml.Element | undefined
  readonly layoutShape: Xml.Element | undefined
  readonly layoutBox: PlaceholderBox | undefined
}

/**
 * A slide's shape that fills a placeholder. PowerPoint writes one with an equation in
 * two versions; the first is the one it shows.
 */
const filledShape = (node: Xml.Element): Xml.Element | undefined => {
  if (node.name !== "mc:AlternateContent") return slotOf(node) === undefined ? undefined : node
  for (const branch of elements(node)) {
    const shape = Arr.filter(elements(branch), (inner) => slotOf(inner) !== undefined)[0]
    if (shape === undefined) continue
    // Namespaces can be declared around the versions
    const declared = Record.filter(
      { ...node.attributes, ...branch.attributes },
      (_, name) => Str.startsWith("xmlns")(name)
    )
    return { ...shape, attributes: { ...declared, ...shape.attributes } }
  }
  return undefined
}

/** The layout placeholder that a slide's placeholder takes its place and formatting from. */
const layoutSlotIndex = (slot: InternalSlot, layoutSlots: ReadonlyArray<InternalSlot>): number | undefined => {
  const find = (matches: (candidate: InternalSlot) => boolean) =>
    Option.getOrUndefined(Arr.findFirstIndex(layoutSlots, matches))
  const isTitleType = (type: string) => Arr.contains(titleSlotTypes, type)
  const isChrome = (type: string) => Arr.contains(chromePlaceholderTypes, type)
  if (isTitleType(slot.type)) return find((candidate) => isTitleType(candidate.type))
  if (isChrome(slot.type)) return find((candidate) => candidate.type === slot.type)
  const isContent = (candidate: InternalSlot) => !isTitleType(candidate.type) && !isChrome(candidate.type)
  return find((candidate) => isContent(candidate) && (candidate.idx ?? 0) === (slot.idx ?? 0)) ??
    (slot.idx === undefined ? find((candidate) => candidate.type === slot.type) : undefined)
}

const near = (a: number, b: number): boolean => Math.abs(a - b) < 0.02

/**
 * Whether a picture, table or chart is where filling the placeholder put it, rather
 * than where someone moved it: a picture is centered at its own shape, and a table is
 * as tall as its rows.
 */
const isPlacedIn = (box: PlaceholderBox, area: PlaceholderBox): boolean => {
  const centered = near(box.x + box.width / 2, area.x + area.width / 2) &&
    near(box.y + box.height / 2, area.y + area.height / 2)
  return (centered && (near(box.width, area.width) || near(box.height, area.height))) ||
    (near(box.x, area.x) && near(box.y, area.y) && near(box.width, area.width))
}

/** The placeholders of a slide: those of its layout in order, then any the layout does not have. */
const slideSlots = (
  presentation: Presentation,
  xml: Xml.Element,
  layout: Layout | undefined
): ReadonlyArray<SlideSlot> => {
  const layoutSlots = layout === undefined ? [] : slotsOfLayout(presentation, layout)
  const layoutShapes = layout === undefined ? [] : placeholderShapesOf(layout.xml)
  const masterXml = layout === undefined
    ? undefined
    : Opc.getXml(presentation.package, masterOf(presentation, layout))
  const masterSlots = masterXml === undefined ? [] : rawSlotsOf(masterXml)
  const onLayout = new Map<number, SlideSlot>()
  const extra: Array<SlideSlot> = []
  for (const node of elements(descend(xml, "p:cSld", "p:spTree") ?? el("p:spTree"))) {
    const shape = filledShape(node)
    const slot = shape === undefined ? undefined : slotOf(shape)
    if (shape === undefined || slot === undefined) continue
    const index = layoutSlotIndex(slot, layoutSlots)
    const layoutBox = index === undefined
      ? inheritMasterBox({ ...slot, box: undefined }, masterSlots)
      : layoutSlots[index]!.box
    const own = slot.box
    const moved = own !== undefined &&
      (layoutBox === undefined || shape.name === "p:sp" || !isPlacedIn(own, layoutBox))
    const box = moved ? own : layoutBox
    const { box: _, ...rest } = slot
    const found: SlideSlot = {
      ...rest,
      ...(box === undefined ? {} : { box }),
      shape,
      node,
      layoutShape: index === undefined ? undefined : layoutShapes[index],
      layoutBox: moved ? undefined : layoutBox
    }
    if (index === undefined || onLayout.has(index)) extra.push(found)
    else onLayout.set(index, found)
  }
  return [
    ...Arr.map(layoutSlots, (slot, index): SlideSlot =>
      onLayout.get(index) ??
        { ...slot, shape: undefined, node: undefined, layoutShape: layoutShapes[index], layoutBox: slot.box }),
    ...extra
  ]
}

const layoutOfSlide = (presentation: Presentation, path: string): Layout | undefined => {
  const layoutPath = Opc.related(presentation.package, path, "slideLayout")[0]
  return presentation.pipe(layoutsOf, Arr.filter((layout) => layout.path === layoutPath))[0]
}

const slidePosition = (presentation: Presentation, path: string): Option.Option<number> =>
  presentation.pipe(slideIds, Arr.findFirstIndex((slide) => slide.path === path))

const slideXml = (presentation: Presentation, slide: Node): Xml.Element => {
  const xml = Option.isSome(slidePosition(presentation, slide.path))
    ? Opc.getXml(presentation.package, slide.path)
    : undefined
  if (xml === undefined) throw notFound(`The presentation has no slide "${slide.path}"`)
  return xml
}

const contentOf = (shape: Xml.Element | undefined, text: string): SlidePlaceholder["content"] => {
  if (shape === undefined) return "empty"
  if (shape.name === "p:sp") return Str.isEmpty(Str.trim(text)) && !hasEquation(shape) ? "empty" : "text"
  if (shape.name === "p:pic") return isMedia(shape) ? "other" : "image"
  const data = descend(shape, "a:graphic", "a:graphicData")
  return child(data, "a:tbl") !== undefined ? "table" : child(data, "c:chart") !== undefined ? "chart" : "other"
}

const hasEquation = (shape: Xml.Element): boolean => descendants(shape, "m:oMath").length > 0

const isMedia = (picture: Xml.Element): boolean =>
  Arr.some(
    elements(descend(picture, "p:nvPicPr", "p:nvPr") ?? el("p:nvPr")),
    (node) => Arr.contains(["a:videoFile", "a:audioFile", "a:audioCd", "a:wavAudioFile", "a:quickTimeFile"], node.name)
  )

/**
 * Lists the placeholders of a slide that is already in a presentation, with what
 * each one holds.
 *
 * **Details**
 *
 * They come in the order of the slide's layout, including those the slide does not
 * show, followed by any that the layout does not have. The names are the slide's own,
 * which can differ from those `layoutInfo` lists for the layout.
 *
 * **Gotchas**
 *
 * Throws when the slide is not in the presentation.
 *
 * @see fillPlaceholders to fill them
 * @stability experimental
 * @category accessors
 * @since 0.11.0
 */
export const placeholders: {
  (slide: Node): (self: Presentation) => ReadonlyArray<SlidePlaceholder>
  (self: Presentation, slide: Node): ReadonlyArray<SlidePlaceholder>
} = dual(2, (self: Presentation, slide: Node): ReadonlyArray<SlidePlaceholder> =>
  Arr.map(
    slideSlots(self, slideXml(self, slide), layoutOfSlide(self, slide.path)),
    ({ box, idx, name, shape, type }): SlidePlaceholder => {
      const text = shape === undefined ? "" : textOf(shape)
      return {
        name,
        type,
        ...(idx === undefined ? {} : { idx }),
        ...(box === undefined ? {} : { box }),
        content: contentOf(shape, text),
        text
      }
    }
  ))

const autofitNames: ReadonlyArray<string> = ["a:noAutofit", "a:normAutofit", "a:spAutoFit"]

/** Replaces the text of a shape, keeping the shape, its box and the look of its text. */
const replaceShapeText = (
  shape: Xml.Element,
  items: ReadonlyArray<Paragraphs.ParagraphItem>,
  inherited: TextStyles.TextContext,
  box: PlaceholderBox | undefined,
  fonts: Fit.Fonts
): Xml.Element => {
  const body = child(shape, "p:txBody") ?? el("p:txBody")
  const samples = samplesOf(body)
  const context = TextStyles.withLevels(
    TextStyles.shapeContext(inherited, shape),
    new Map(Arr.map(Arr.fromIterable(samples), ([level, sample]) => [level, sampleLevel(sample)] as const))
  )
  const written = Arr.map(items.length === 0 ? [""] : items, (item) => Paragraphs.writeParagraph(item, context))
  const fitted = placeholderFit(context, box, written, fonts)
  const bodyPr = child(body, "a:bodyPr") ?? el("a:bodyPr")
  // The scale that was there fitted the old text
  const autofit = fitted.bodyChildren[0] ??
    (child(bodyPr, "a:normAutofit") === undefined ? undefined : el("a:normAutofit"))
  const others = Arr.filter(elements(bodyPr), (node) => !Arr.contains(autofitNames, node.name))
  const warp = Arr.filter(others, (node) => node.name === "a:prstTxWarp")
  const nextBodyPr = autofit === undefined
    ? bodyPr
    : withChildren(bodyPr, [...warp, autofit, ...Arr.filter(others, (node) => node.name !== "a:prstTxWarp")])
  const nextBody = el("p:txBody", body.attributes, [
    nextBodyPr,
    child(body, "a:lstStyle") ?? el("a:lstStyle"),
    ...Arr.map(written, ({ element, layout }) => applySample(element, samples.get(layout.level)))
  ])
  const resized = fitted.properties[0]
  return pipe(
    updateChild(shape, "p:txBody", ["p:extLst"], () => nextBody),
    (next) =>
      resized === undefined
        ? next
        : updateChild(
          next,
          "p:spPr",
          ["p:style", "p:txBody"],
          (properties = el("p:spPr")) =>
            updateChild(
              properties,
              "a:xfrm",
              Arr.map(elements(properties), (node) => node.name),
              (xfrm) => el("a:xfrm", xfrm?.attributes ?? {}, resized.children)
            )
        )
  )
}

/** Shows another picture in the frame of one that was there: its outline, effects, shape and rotation. */
const reframePicture = (before: Xml.Element, after: Xml.Element): Xml.Element => {
  const frame = child(before, "p:spPr") ?? el("p:spPr")
  const placed = child(after, "p:spPr")!
  const rotation = descend(frame, "a:xfrm")?.attributes.rot
  const xfrm = child(placed, "a:xfrm")
  const kept = Arr.filter(elements(frame), (node) => node.name !== "a:xfrm")
  const style = Arr.filter(elements(before), (node) => node.name === "p:style")
  return withChildren(after, [
    ...Arr.filter(elements(after), (node) => node.name !== "p:spPr"),
    el("p:spPr", frame.attributes, [
      ...(xfrm === undefined ? [] : [rotation === undefined ? xfrm : withAttributes(xfrm, { rot: rotation })]),
      ...(kept.length === 0 ? Arr.filter(elements(placed), (node) => node.name !== "a:xfrm") : kept)
    ]),
    ...style
  ])
}

const namespacedValues = (element: Xml.Element): ReadonlyArray<string> => [
  ...Arr.flatMap(
    Record.toEntries(element.attributes),
    ([name, value]) => Str.includes(":")(name) && !Str.startsWith("xmlns")(name) ? [value] : []
  ),
  ...Arr.flatMap(elements(element), namespacedValues)
]

/** Removes the parts that only the replaced shapes linked to, such as an old picture. */
const dropUnusedParts = (pkg: Opc.Package, path: string, replaced: ReadonlyArray<Xml.Element>): Opc.Package => {
  const used = new Set(namespacedValues(Opc.getXml(pkg, path)!))
  const dropped = new Set(Arr.filter(Arr.flatMap(replaced, namespacedValues), (id) => !used.has(id)))
  const rels = Opc.relationships(pkg, path)
  const keptPaths = new Set(Arr.flatMap(rels, (rel) => dropped.has(rel.id) ? [] : [rel.path]))
  return Opc.unlink(
    pkg,
    path,
    Arr.flatMap(rels, (rel) => dropped.has(rel.id) && !keptPaths.has(rel.path) ? [rel.path] : [])
  )
}

/**
 * Fills placeholders of a slide that is already in a presentation, replacing what
 * they hold.
 *
 * **When to use**
 *
 * Use to complete a template whose slides are already laid out, such as a report with
 * a sample of every slide. For a new slide on a layout, use `slide` with `append`.
 *
 * **Details**
 *
 * `title`, `body` and `placeholders` are those of `slide`. The keys in `placeholders`
 * match a name, `idx` or unique type that `placeholders` lists for the slide, and the
 * placeholders that are not named stay as they are. One that the layout has and the
 * slide does not show is added, but a key that also matches one it shows means that one.
 *
 * Text takes the look of the text it replaces: each paragraph has the formatting of the
 * first one at its list level, as far as all of that paragraph's text shares it, unless
 * it sets its own. Text is then fitted to its box as the slide asks. A picture that
 * replaces a picture keeps its frame, while tables and charts look as they are given.
 * Everything goes where the slide has its placeholder.
 *
 * The placeholder's animations stay. Those of paragraphs, or of parts of a table or
 * chart, that are no longer there are removed.
 *
 * **Gotchas**
 *
 * Throws when the slide is not in the presentation, or has no such placeholder, or the
 * placeholder cannot hold the content, such as text in one for pictures.
 *
 * **Example** (Copying a sample slide for each region)
 *
 * ```ts
 * import { Pptx } from "@jpowersdev/effect-office"
 * import * as Arr from "effect/Array"
 *
 * const regions = [
 *   { name: "North", points: ["Sales up 12%", "Two new stores"] },
 *   { name: "South", points: ["Sales up 4%"] }
 * ]
 *
 * const template = Pptx.append(Pptx.empty, [
 *   Pptx.slide("Title and Content", { title: "Region", body: ["Points"] })
 * ])
 *
 * const copies = Pptx.flatMap(template, (sample) => Arr.map(regions, () => sample))
 *
 * const deck = Arr.reduce(Arr.zip(Pptx.nodes(copies), regions), copies, (deck, [slide, region]) =>
 *   Pptx.fillPlaceholders(deck, slide, { title: region.name, body: region.points }))
 * ```
 *
 * @see placeholders to list what a slide has
 * @stability experimental
 * @category editing
 * @since 0.11.0
 */
export const fillPlaceholders: {
  (slide: Node, fills: {
    readonly title?: RichText.Content | undefined
    readonly body?: ReadonlyArray<RichText.Content | Paragraph> | undefined
    readonly placeholders?: Readonly<Record<string, PlaceholderContent | undefined>> | undefined
  }): (self: Presentation) => Presentation
  (self: Presentation, slide: Node, fills: {
    readonly title?: RichText.Content | undefined
    readonly body?: ReadonlyArray<RichText.Content | Paragraph> | undefined
    readonly placeholders?: Readonly<Record<string, PlaceholderContent | undefined>> | undefined
  }): Presentation
} = dual(3, (self: Presentation, slide: Node, options: {
  readonly title?: RichText.Content | undefined
  readonly body?: ReadonlyArray<RichText.Content | Paragraph> | undefined
  readonly placeholders?: Readonly<Record<string, PlaceholderContent | undefined>> | undefined
}): Presentation => {
  const xml = slideXml(self, slide)
  const layout = layoutOfSlide(self, slide.path)
  const slots = slideSlots(self, xml, layout)
  const { fills } = resolveLayoutFills(
    layout === undefined ? "slide" : `slide on layout "${layout.name}"`,
    slots,
    options,
    (index) => slots[index]!.shape !== undefined
  )
  if (fills.size === 0) return self
  const masterPath = layout === undefined ? "" : masterOf(self, layout)
  const fonts = fontsOf(self)
  let pkg = self.package
  let nextId = nextShapeId(xml)
  const replaced = new Map<Xml.Element, Xml.Element>()
  const added: Array<Xml.Element> = []
  const changed = new Map<string, number | undefined>()

  Arr.forEach(slots, (slot, index) => {
    const fill = fills.get(index)
    if (fill === undefined) return
    const { box, node, shape: before } = slot
    const properties = before === undefined ? undefined : descend(before, nonVisual[before.name]!, "p:cNvPr")
    const id = parsePlaceholderIdx(properties?.attributes.id) ?? nextId++
    const name = slot.name.length > 0 ? slot.name : undefined
    const reference = placeholderRef(slot)
    // One in the place its layout gives it goes on taking its box from there
    const ownBox = box !== undefined && slot.layoutBox === undefined
    let after: Xml.Element
    if (fill._tag === "TextFill") {
      const start = before?.name === "p:sp" ? before : shape(
        id,
        fill.fallbackName,
        el("p:cNvSpPr", {}, [el("a:spLocks", { noGrp: "1" })]),
        [reference],
        ownBox ? [Theme.transform(box)] : [],
        [],
        {},
        [],
        name
      )
      const inherited = TextStyles.placeholderContext(self.package, self.main, masterPath, slot.layoutShape ?? start)
      after = replaceShapeText(start, fill.paragraphs, inherited, box, fonts)
      changed.set(String(id), Math.max(1, fill.paragraphs.length))
    } else {
      changed.set(String(id), undefined)
      if (fill._tag === "ImageFill") {
        const [updated, picture] = placeholderPicture(pkg, slide.path, fill.value, box, reference, name, ownBox)
        pkg = updated
        after = before?.name === "p:pic" && !isMedia(before) ? reframePicture(before, picture(id)) : picture(id)
      } else {
        const frame = box ?? fallbackSlideBox(self)
        if (fill._tag === "TableFill") {
          after = buildTableShape({ ...fill.value, ...frame, _tag: "Table" }, [reference], name, true)(id)
        } else {
          const [updated, relId] = addChartPart(pkg, slide.path, fill.value.chart)
          pkg = updated
          after = chartFrame(relId, frame, [reference], name)(id)
        }
      }
    }
    if (node === undefined) added.push(after)
    else replaced.set(node, after)
  })

  const filled = mapChildren(
    xml,
    (part) =>
      part.name !== "p:cSld" ? part : updateChild(part, "p:spTree", [], (tree = Theme.shapeTree([])) => {
        const isExtension = (item: Xml.Element) => item.name === "p:extLst"
        const shapes = Arr.filter(elements(tree), (item) => !isExtension(item))
        return withChildren(tree, [
          ...Arr.map(shapes, (item) => replaced.get(item) ?? item),
          ...added,
          ...Arr.filter(elements(tree), isExtension)
        ])
      })
  )
  const next = pruneTiming(filled, changed) ?? filled
  const position = Option.getOrElse(slidePosition(self, slide.path), () => 0)
  return withPackage(
    self,
    pipe(
      Opc.setXml(pkg, slide.path, next),
      (updated) => dropUnusedParts(updated, slide.path, Arr.fromIterable(replaced.keys())),
      (updated) => numberSlide(updated, slide.path, firstSlideNumber(self) + position)
    )
  )
})

const parseTimingTrigger = (nodeType: string | undefined): AnimationTrigger | undefined =>
  nodeType === "clickEffect"
    ? "click"
    : nodeType === "withEffect"
    ? "withPrevious"
    : nodeType === "afterEffect"
    ? "afterPrevious"
    : undefined

const animationBehaviorNames: ReadonlyArray<string> = [
  "p:animEffect",
  "p:anim",
  "p:animMotion",
  "p:animScale",
  "p:animRot",
  "p:animClr"
]

const allBehaviorNames: ReadonlyArray<string> = [...animationBehaviorNames, "p:set", "p:cmd"]

const unwrapAlternateElements = (container: Xml.Element): ReadonlyArray<Xml.Element> => {
  const out: Array<Xml.Element> = []
  const push = (node: Xml.Element): void => {
    if (node.name === "mc:AlternateContent") {
      const branch = childrenNamed(node, "mc:Choice")[0] ?? child(node, "mc:Fallback")
      if (branch !== undefined) {
        for (const inner of elements(branch)) push(inner)
      }
    } else {
      out.push(node)
    }
  }
  for (const ch of elements(container)) push(ch)
  return out
}

const timingChild = (node: Xml.Element | undefined, name: string): Xml.Element | undefined =>
  node === undefined ? undefined : Arr.filter(unwrapAlternateElements(node), (ch) => ch.name === name)[0]

const timingDescend = (node: Xml.Element | undefined, ...names: ReadonlyArray<string>): Xml.Element | undefined =>
  Arr.reduce(names, node, (cur, name) => timingChild(cur, name))

const timingDescendants = (root: Xml.Element, name: string): ReadonlyArray<Xml.Element> => {
  const out: Array<Xml.Element> = []
  const walk = (node: Xml.Element): void => {
    for (const ch of unwrapAlternateElements(node)) {
      if (ch.name === name) out.push(ch)
      walk(ch)
    }
  }
  walk(root)
  return out
}

const collectEffectBehaviors = (ctn: Xml.Element): ReadonlyArray<Xml.Element> => {
  const out: Array<Xml.Element> = []
  const walkList = (list: Xml.Element | undefined): void => {
    if (list === undefined) return
    for (const node of unwrapAlternateElements(list)) {
      if (Arr.contains(allBehaviorNames, node.name)) {
        out.push(node)
      } else if (node.name === "p:par" || node.name === "p:seq" || node.name === "p:excl") {
        const innerCtn = timingChild(node, "p:cTn")
        if (innerCtn !== undefined && parseTimingTrigger(innerCtn.attributes.nodeType) === undefined) {
          walkList(timingChild(innerCtn, "p:childTnLst"))
        }
      }
    }
  }
  walkList(timingChild(ctn, "p:childTnLst"))
  return out
}

const parseTimingEffect = (ctn: Xml.Element, behaviors: ReadonlyArray<Xml.Element>): AnimationEffect | "other" => {
  const presetClass = ctn.attributes.presetClass
  if (presetClass !== undefined && presetClass !== "entr") return "other"
  const presetId = ctn.attributes.presetID
  if (presetId !== undefined) {
    if (presetId === "1") return "appear"
    if (presetId === "2") return "flyIn"
    if (presetId === "10") return "fade"
    if (presetId === "22") return "wipe"
    return "other"
  }
  const nonSetBehaviors = Arr.filter(behaviors, (b) => b.name !== "p:set")
  const animEffect = Arr.filter(nonSetBehaviors, (b) => b.name === "p:animEffect")[0]
  if (animEffect !== undefined) {
    if (animEffect.attributes.transition !== "in") return "other"
    const filter = animEffect.attributes.filter ?? ""
    if (filter === "fade") return "fade"
    if (Str.startsWith("wipe")(filter)) return "wipe"
    return "other"
  }
  if (nonSetBehaviors.length > 0) return "other"
  const sets = Arr.filter(behaviors, (b) => b.name === "p:set")
  if (
    Arr.some(
      sets,
      (s) =>
        timingDescend(s, "p:cBhvr", "p:attrNameLst", "p:attrName") !== undefined &&
        ownText(timingDescend(s, "p:cBhvr", "p:attrNameLst", "p:attrName")) === "style.visibility" &&
        timingDescend(s, "p:to", "p:strVal")?.attributes.val === "visible"
    )
  ) {
    return "appear"
  }
  return "other"
}

const findSlideTiming = (xml: Xml.Element): Xml.Element | undefined =>
  Arr.filter(unwrapAlternateElements(xml), (node) => node.name === "p:timing")[0]

const slideShapeNames = (xml: Xml.Element): ReadonlyMap<number, string> => {
  const spTree = descend(xml, "p:cSld", "p:spTree")
  const names = new Map<number, string>()
  if (spTree === undefined) return names
  const visit = (container: Xml.Element): void => {
    for (const node of elements(container)) {
      const cNvPr = node.name === "p:sp"
        ? descend(node, "p:nvSpPr", "p:cNvPr")
        : node.name === "p:pic"
        ? descend(node, "p:nvPicPr", "p:cNvPr")
        : node.name === "p:graphicFrame"
        ? descend(node, "p:nvGraphicFramePr", "p:cNvPr")
        : node.name === "p:cxnSp"
        ? descend(node, "p:nvCxnSpPr", "p:cNvPr")
        : node.name === "p:grpSp"
        ? descend(node, "p:nvGrpSpPr", "p:cNvPr")
        : undefined
      const id = parsePlaceholderIdx(cNvPr?.attributes.id)
      const name = cNvPr?.attributes.name
      if (id !== undefined && name !== undefined && name.length > 0) {
        names.set(id, name)
      }
      if (node.name === "p:grpSp") visit(node)
    }
  }
  visit(spTree)
  return names
}

/**
 * Reads the main-sequence animation steps defined in a slide's `<p:timing>`
 * tree (including `mc:AlternateContent`-wrapped timing), in playback order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.5.0
 */
export const animations: {
  (slide: Node): (self: Presentation) => ReadonlyArray<SlideAnimationInfo>
  (self: Presentation, slide: Node): ReadonlyArray<SlideAnimationInfo>
} = dual(2, (self: Presentation, slide: Node): ReadonlyArray<SlideAnimationInfo> => {
  const xml = Opc.getXml(self.package, slide.path)
  if (xml === undefined) return []
  const timing = findSlideTiming(xml)
  if (timing === undefined) return []
  const mainSeq = Arr.filter(timingDescendants(timing, "p:cTn"), (n) => n.attributes.nodeType === "mainSeq")[0]
  if (mainSeq === undefined) return []
  const shapeNames = slideShapeNames(xml)
  const out: Array<SlideAnimationInfo> = []
  for (const ctn of timingDescendants(mainSeq, "p:cTn")) {
    const trigger = parseTimingTrigger(ctn.attributes.nodeType)
    if (trigger === undefined) continue
    const behaviors = collectEffectBehaviors(ctn)
    let spTgt: Xml.Element | undefined
    for (const behavior of behaviors) {
      const candidate = timingDescend(behavior, "p:cBhvr", "p:tgtEl", "p:spTgt")
      if (candidate !== undefined) {
        spTgt = candidate
        break
      }
    }
    const shapeId = parsePlaceholderIdx(spTgt?.attributes.spid)
    if (shapeId === undefined) continue
    const pRg = spTgt === undefined ? undefined : timingDescend(spTgt, "p:txEl", "p:pRg")
    const pStart = parsePlaceholderIdx(pRg?.attributes.st)
    const pEnd = parsePlaceholderIdx(pRg?.attributes.end)
    const paragraphRange = pStart !== undefined && pEnd !== undefined
      ? { start: pStart, end: pEnd }
      : undefined
    let animDur: number | undefined
    for (const behavior of behaviors) {
      if (!Arr.contains(animationBehaviorNames, behavior.name)) continue
      const parsed = parsePlaceholderIdx(timingDescend(behavior, "p:cBhvr", "p:cTn")?.attributes.dur)
      if (parsed !== undefined) {
        animDur = parsed
        break
      }
    }
    const startDelay = parsePlaceholderIdx(timingDescend(ctn, "p:stCondLst", "p:cond")?.attributes.delay)
    const shapeName = shapeNames.get(shapeId)
    out.push({
      shapeId,
      ...(shapeName === undefined ? {} : { shapeName }),
      ...(paragraphRange === undefined ? {} : { paragraphRange }),
      effect: parseTimingEffect(ctn, behaviors),
      trigger,
      ...(animDur === undefined ? {} : { durationMs: animDur }),
      ...(startDelay === undefined || startDelay === 0 ? {} : { delayMs: startDelay })
    })
  }
  return out
})

const shapesOf = (xml: Xml.Element): ReadonlyArray<Xml.Element> =>
  childrenNamed(descend(xml, "p:cSld", "p:spTree") ?? el("p:spTree"), "p:sp")

const placeholderOf = (shape: Xml.Element): Xml.Element | undefined => descend(shape, "p:nvSpPr", "p:nvPr", "p:ph")

const isTitle = (shape: Xml.Element): boolean =>
  Arr.contains(["title", "ctrTitle"], placeholderOf(shape)?.attributes.type ?? "")

const textOf = (element: Xml.Element): string =>
  pipe(
    descendants(element, "a:p"),
    Arr.map((paragraph) =>
      pipe(
        elements(paragraph),
        Arr.map((node) => node.name === "a:br" ? "\n" : ownText(child(node, "a:t"))),
        Arr.join("")
      )
    ),
    Arr.join("\n")
  )

/**
 * Lists the slides of a presentation, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const nodes = (presentation: Presentation): ReadonlyArray<Node> => {
  const names = new Map(presentation.pipe(layoutsOf, Arr.map((layout) => [layout.path, layout.name] as const)))
  return presentation.pipe(
    slideIds,
    Arr.map(({ path }): Node => {
      const xml = Opc.getXml(presentation.package, path)!
      const title = Arr.filter(shapesOf(xml), isTitle)[0]
      const layout = Opc.related(presentation.package, path, "slideLayout")[0]
      return {
        _tag: "Node",
        path,
        layout: layout === undefined ? undefined : names.get(layout),
        title: title === undefined ? undefined : textOf(title),
        text: textOf(xml)
      }
    })
  )
}

// -- editing ----------------------------------------------------------------

/**
 * Adds slides at the end of a presentation.
 *
 * **Gotchas**
 *
 * Throws when the presentation has no such layout, or the layout has no
 * placeholder for the title or body.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (slides: ReadonlyArray<Slide | Node>): (self: Presentation) => Presentation
  (self: Presentation, slides: ReadonlyArray<Slide | Node>): Presentation
} = dual(
  2,
  (self: Presentation, slides: ReadonlyArray<Slide | Node>): Presentation =>
    self.pipe(nodes, Arr.appendAll(slides), (all) => setSlides(self, all))
)

/**
 * Replaces each slide with the slides that `f` returns for it.
 *
 * **Details**
 *
 * `[node]` keeps a slide, `[]` removes it along with its notes, and
 * `[node, slide(…)]` inserts after it. A node that is returned again is copied,
 * without its notes and comments.
 *
 * **Gotchas**
 *
 * - Return nodes of the same presentation only.
 * - Throws in the same cases as `append`.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const flatMap: {
  (f: (node: Node) => ReadonlyArray<Slide | Node>): (self: Presentation) => Presentation
  (self: Presentation, f: (node: Node) => ReadonlyArray<Slide | Node>): Presentation
} = dual(
  2,
  (self: Presentation, f: (node: Node) => ReadonlyArray<Slide | Node>): Presentation =>
    self.pipe(nodes, Arr.flatMap((node) => f(node)), (slides) => setSlides(self, slides))
)

/**
 * Replaces text on every slide and in the speaker notes.
 *
 * **Details**
 *
 * A match can span runs of different formatting, and the replacement takes the
 * formatting of the run that the match starts in. Matches do not cross paragraphs
 * or line breaks.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const replaceText: {
  (search: string, replacement: string): (self: Presentation) => Presentation
  (self: Presentation, search: string, replacement: string): Presentation
} = dual(3, (self: Presentation, search: string, replacement: string): Presentation =>
  withPackage(
    self,
    self.pipe(
      textParts,
      Arr.reduce(self.package, (pkg, path) => {
        const xml = Opc.getXml(pkg, path)
        return xml === undefined ? pkg : Opc.setXml(pkg, path, Replace.replaceText(xml, markup, search, replacement))
      })
    )
  ))

const textParts = (presentation: Presentation): ReadonlyArray<string> => {
  const slides = Opc.related(presentation.package, presentation.main, "slide")
  return [...slides, ...Arr.flatMap(slides, (path) => Opc.related(presentation.package, path, "notesSlide"))]
}

const markup: Replace.Markup = {
  paragraph: "a:p",
  text: "a:t",
  breaks: ["a:br"],
  skip: ["a:pPr", "a:endParaRPr"],
  make: (text) => el("a:t", {}, [text])
}

/** Makes the presentation consist of `slides`, reusing the parts of those it already has. */
const setSlides = (self: Presentation, slides: ReadonlyArray<Slide | Node>): Presentation => {
  const existing = slideIds(self)
  const byPath = new Map(Arr.map(existing, (slide) => [slide.path, slide.element]))
  const used = new Set<string>()
  // Ids below 256 are reserved
  let nextId = Arr.reduce(existing, 255, (max, slide) => Math.max(max, Number(slide.element.attributes.id))) + 1
  let pkg = self.package
  const ids = Arr.map(slides, (slide) => {
    const kept = slide._tag === "Node" && !used.has(slide.path) ? byPath.get(slide.path) : undefined
    if (slide._tag === "Node" && kept !== undefined) {
      used.add(slide.path)
      return kept
    }
    const path = Opc.freePath(pkg, "ppt/slides/slide")
    pkg = slide._tag === "Node"
      ? copySlide(pkg, self.main, slide.path, path)
      : addSlide(pkg, self, slide, path)
    return el("p:sldId", {
      id: String(nextId++),
      "r:id": idOf(pkg, self.main, path),
      "xmlns:r": Theme.relationships
    })
  })
  // Slides that are new or have moved show their new number
  const paths = new Map(Arr.map(Opc.relationships(pkg, self.main), (rel) => [rel.id, rel.path]))
  const firstNumber = firstSlideNumber(self)
  Arr.forEach(ids, (element, index) => {
    if (existing[index]?.element !== element) {
      pkg = numberSlide(pkg, paths.get(relationshipId(element))!, firstNumber + index)
    }
  })
  const removed = Arr.filter(existing, (slide) => !used.has(slide.path))
  const removedIds = new Set(Arr.map(removed, (slide) => slide.element.attributes.id))
  const main = updateChild(
    removeFromSections(root(self), removedIds),
    "p:sldIdLst",
    ["p:sldSz", "p:notesSz"],
    (list) => withChildren(list ?? el("p:sldIdLst"), ids)
  )
  return withPackage(
    self,
    Opc.unlink(Opc.setXml(pkg, self.main, main), self.main, Arr.map(removed, (slide) => slide.path))
  )
}

const firstSlideNumber = (presentation: Presentation): number =>
  Option.getOrElse(Num.parse(root(presentation).attributes.firstSlideNum ?? ""), () => 1)

const setFieldText = (field: Xml.Element, text: string): Xml.Element =>
  updateChild(field, "a:t", [], () => el("a:t", {}, [text]))

/** Shows a number in the slide number fields of a slide. */
const numberSlide = (pkg: Opc.Package, path: string, number: number): Opc.Package => {
  const xml = Opc.getXml(pkg, path)
  if (xml === undefined) return pkg
  const text = String(number)
  const visit = (node: Xml.Element): Xml.Element =>
    node.name !== "a:fld"
      ? mapChildren(node, visit)
      : node.attributes.type === "slidenum" && ownText(child(node, "a:t")) !== text
      ? setFieldText(node, text)
      : node
  return Opc.setXml(pkg, path, visit(xml))
}

// Sections list their slides by id too, in an extension
const removeFromSections = (element: Xml.Element, ids: ReadonlySet<string | undefined>): Xml.Element => {
  const mapped = mapChildren(element, (node) => removeFromSections(node, ids))
  const isRemoved = (node: Xml.Element | string) =>
    typeof node !== "string" && node.name === "p14:sldId" && ids.has(node.attributes.id)
  return Arr.some(mapped.children, isRemoved)
    ? withChildren(mapped, Arr.filter(mapped.children, (node) => !isRemoved(node)))
    : mapped
}

const addSlidePart = (pkg: Opc.Package, main: string, path: string, xml: Xml.Element): Opc.Package =>
  Opc.addPart(pkg, main, { path, type: "slide", contentType: slideType("slide"), xml })

const copySlide = (pkg: Opc.Package, main: string, from: string, to: string): Opc.Package =>
  // Notes and comments point back at their slide, so a copy cannot share them; nor can two slides share a chart
  Opc.copyRelationships(addSlidePart(pkg, main, to, Opc.getXml(pkg, from)!), from, to, ["notesSlide", "comments"], {
    copy: ["chart"]
  })

const notFound = (message: string) => OfficeError.make({ reason: NotFound.make({ message }) })

const unsupported = (message: string) => OfficeError.make({ reason: Unsupported.make({ message }) })

const titleSlotTypes: ReadonlyArray<string> = ["title", "ctrTitle"]
const bodySlotTypes: ReadonlyArray<string> = ["body", "subTitle", "obj"]
const imageSlotTypes: ReadonlyArray<string> = ["pic", "obj"]
const tableSlotTypes: ReadonlyArray<string> = ["tbl", "obj"]
const chartSlotTypes: ReadonlyArray<string> = ["chart", "obj"]
const nonTextSlotTypes: ReadonlyArray<string> = ["pic", "tbl", "chart", "dgm", "media", "clipArt"]

const formatSlot = (slot: InternalSlot): string => {
  const parts = [`type: ${slot.type}`, ...(slot.idx === undefined ? [] : [`idx: ${slot.idx}`])]
  return slot.name.length > 0 ? `"${slot.name}" (${Arr.join(", ")(parts)})` : `(${Arr.join(", ")(parts)})`
}

const placeholderRef = (slot: InternalSlot): Xml.Element =>
  el("p:ph", {
    ...(slot.rawType === undefined ? {} : { type: slot.rawType }),
    ...(slot.rawOrient === undefined ? {} : { orient: slot.rawOrient }),
    ...(slot.rawSz === undefined ? {} : { sz: slot.rawSz }),
    ...(slot.rawIdx === undefined ? {} : { idx: slot.rawIdx })
  })

const isSafeInches = (value: number): boolean =>
  Number.isFinite(value) && Number.isSafeInteger(Math.round(value * emusPerInch))

const isSafePositiveInches = (value: number): boolean =>
  isSafeInches(value) && value > 0 && Math.round(value * emusPerInch) >= 1

const fallbackSlideBox = (presentation: Presentation): PlaceholderBox => {
  const sldSz = child(root(presentation), "p:sldSz")
  const cx = Number(sldSz?.attributes.cx)
  const cy = Number(sldSz?.attributes.cy)
  if (Number.isFinite(cx) && Number.isFinite(cy) && cx > 0 && cy > 0) {
    const slideW = cx / emusPerInch
    const slideH = cy / emusPerInch
    const x = Math.min(0.75, slideW * 0.08)
    const y = Math.min(1.8, slideH * 0.24)
    return {
      x,
      y,
      width: Math.max(1, slideW - x * 2),
      height: Math.max(1, slideH - y - Math.min(0.75, slideH * 0.1))
    }
  }
  return { x: 0.75, y: 1.8, width: 11.83, height: 5 }
}

interface CoveredCell {
  readonly hMerge: boolean
  readonly vMerge: boolean
  readonly gridSpan?: number | undefined
  readonly rowSpan?: number | undefined
}

type TableLine = ShapeBorder | "none"

const dashes: { readonly [dash in LineDash]: string } = {
  solid: "solid",
  dot: "sysDot",
  dash: "dash",
  dashDot: "dashDot",
  longDash: "lgDash",
  longDashDot: "lgDashDot",
  longDashDotDot: "lgDashDotDot"
}

const checkLine = (line: TableLine): void => {
  if (line === "none") return
  if (!/^[0-9A-Fa-f]{6}$/.test(line.color)) throw unsupported(`A line color is hex RGB, got "${line.color}"`)
  if (line.width !== undefined && !Num.between(line.width, { minimum: 0, maximum: 1584 })) {
    throw unsupported(`A line is from 0 to 1584 points wide, got ${line.width}`)
  }
  if (line.dash !== undefined && !(line.dash in dashes)) throw unsupported(`Unknown line dash "${String(line.dash)}"`)
}

/** An outline, or a table cell's side, as DrawingML `a:ln` (or `a:lnL` and the like). */
const lineElement = (name: string, line: TableLine): Xml.Element =>
  line === "none"
    ? el(name, { w: "0" }, [el("a:noFill")])
    : el(name, { w: String(Math.round((line.width ?? 1) * 12_700)) }, [
      el("a:solidFill", {}, [el("a:srgbClr", { val: line.color })]),
      ...(line.dash === undefined || line.dash === "solid" ? [] : [el("a:prstDash", { val: dashes[line.dash] })])
    ])

interface Sides {
  readonly top: number
  readonly right: number
  readonly bottom: number
  readonly left: number
}

const defaultCellPadding: Sides = { top: 0.05, right: 0.1, bottom: 0.05, left: 0.1 }

const paddingOf = (padding: number | Padding | undefined, base: Sides): Sides => {
  const sides = typeof padding === "number"
    ? { top: padding, right: padding, bottom: padding, left: padding }
    : {
      top: padding?.top ?? base.top,
      right: padding?.right ?? base.right,
      bottom: padding?.bottom ?? base.bottom,
      left: padding?.left ?? base.left
    }
  for (const value of [sides.top, sides.right, sides.bottom, sides.left]) {
    if (!(value !== undefined && value >= 0 && isSafeInches(value))) {
      throw unsupported(`Padding must be a finite number of inches, at least 0, got ${value}`)
    }
  }
  return sides
}

/** Each row's height in inches: its own, or a share of what is left of the table's height. */
const tableRowHeights = (tbl: Table, fitToBox: boolean): ReadonlyArray<number> => {
  const count = tbl.rows.length
  const given = Arr.take(tbl.rowHeights ?? [], count)
  for (const h of given) {
    if (!isSafePositiveInches(h)) {
      throw unsupported(`Table row height must be a positive finite number within safe EMU bounds, got ${h}`)
    }
  }
  const rest = count - given.length
  if (rest === 0) return given
  const left = tbl.height - Num.sumAll(given)
  if (!(left > 0)) {
    throw unsupported(
      `Specified rowHeights sum (${
        Num.sumAll(given)
      }") must be less than the table's height (${tbl.height}") when other rows remain`
    )
  }
  const share = fitToBox ? Math.min(0.45, left / rest) : left / rest
  return Arr.makeBy(count, (r) => given[r] ?? share)
}

const buildTableShape = (
  tbl: Table,
  placeholder: ReadonlyArray<Xml.Element>,
  exactName?: string,
  fitToBox = false
): (id: number) => Xml.Element => {
  const isTableCell = (c: RichText.Content | TableCell): c is TableCell => Predicate.isTagged(c, "TableCell")
  const maxPptxRows = 1000
  const maxPptxCols = 1000
  const maxPptxCoveredCells = 500_000
  if (tbl.rows.length === 0) {
    throw unsupported("Table must have at least 1 row")
  }
  if (tbl.rows.length > maxPptxRows) {
    throw unsupported(`Table row count (${tbl.rows.length}) exceeds the maximum (${maxPptxRows})`)
  }
  if (!isSafeInches(tbl.x) || !isSafeInches(tbl.y)) {
    throw unsupported("Table x and y coordinates must be finite numbers within safe EMU bounds")
  }
  if (!isSafePositiveInches(tbl.width) || !isSafePositiveInches(tbl.height)) {
    throw unsupported("Table width and height must be positive finite numbers within safe EMU bounds")
  }
  if (tbl.columnWidths !== undefined) {
    for (const w of tbl.columnWidths) {
      if (!isSafePositiveInches(w)) {
        throw unsupported(`Table column width must be a positive finite number within safe EMU bounds, got ${w}`)
      }
    }
  }
  const parsePptxSpan = (n: number | undefined, max: number): number => {
    if (n === undefined) return 1
    if (!Number.isFinite(n) || n > max) {
      throw unsupported(`Table span must be a finite number <= ${max}, got ${n}`)
    }
    return Math.max(1, Math.trunc(n))
  }
  const occupied = new Set<string>()
  let cols = Math.max(1, tbl.columnWidths?.length ?? 0)
  let coveredCount = 0
  let authoredCells = 0
  for (let r = 0; r < tbl.rows.length; r++) {
    const row = tbl.rows[r]!
    authoredCells += row.length
    let c = 0
    for (const entry of row) {
      while (occupied.has(`${r},${c}`)) c++
      const rawCs = isTableCell(entry) ? parsePptxSpan(entry.colSpan, maxPptxCols) : 1
      let cs = 1
      while (cs < rawCs && !occupied.has(`${r},${c + cs}`)) cs++
      const rs = isTableCell(entry)
        ? Num.clamp(parsePptxSpan(entry.rowSpan, maxPptxRows), { minimum: 1, maximum: tbl.rows.length - r })
        : 1
      const addedCovered = rs * cs - 1
      if (addedCovered > maxPptxCoveredCells - coveredCount) {
        throw unsupported(`Table spans exceed the maximum covered cell limit (${maxPptxCoveredCells})`)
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
  if (cols > maxPptxCols) {
    throw unsupported(`Table column count (${cols}) exceeds the maximum (${maxPptxCols})`)
  }
  if (cols > Math.floor((authoredCells + maxPptxCoveredCells) / tbl.rows.length)) {
    throw unsupported(
      `Table grid (${tbl.rows.length} rows x ${cols} columns) exceeds the maximum implicit padding limit (${maxPptxCoveredCells} cells)`
    )
  }
  let colWidths: ReadonlyArray<number>
  if (fitToBox && tbl.columnWidths !== undefined && tbl.columnWidths.length > 0) {
    if (tbl.columnWidths.length >= cols) {
      const slice = Arr.take(tbl.columnWidths, cols)
      const total = Num.sumAll(slice)
      colWidths = Arr.map(slice, (w) => (w / total) * tbl.width)
    } else {
      const sumProvided = Num.sumAll(tbl.columnWidths)
      if (sumProvided >= tbl.width) {
        throw unsupported(
          `Specified columnWidths sum (${sumProvided}") must be less than placeholder width (${tbl.width}") when additional columns remain`
        )
      }
      const remaining = (tbl.width - sumProvided) / (cols - tbl.columnWidths.length)
      colWidths = Arr.makeBy(cols, (c) => tbl.columnWidths?.[c] ?? remaining)
    }
  } else {
    colWidths = Arr.makeBy(cols, (c) => tbl.columnWidths?.[c] ?? tbl.width / cols)
  }
  const rowHeights = tableRowHeights(tbl, fitToBox)
  const frameHeight = Num.sumAll(rowHeights)
  for (const w of colWidths) {
    if (!isSafePositiveInches(w)) {
      throw unsupported(`Fitted table column width must round to at least 1 EMU, got ${w}`)
    }
  }
  if (!isSafePositiveInches(frameHeight)) {
    throw unsupported("Fitted table row height must round to at least 1 EMU")
  }
  const tableLine: TableLine = tbl.border ?? { color: tbl.borderColor ?? "CBD5E1", width: 0.5 }
  checkLine(tableLine)
  const tablePadding = paddingOf(tbl.padding, defaultCellPadding)
  // horizontal[r][c] is the line above row r in column c; vertical[r][c] the line left of column c in row r
  const horizontal = Arr.makeBy(tbl.rows.length + 1, () => Arr.makeBy(cols, (): TableLine => tableLine))
  const vertical = Arr.makeBy(tbl.rows.length, () => Arr.makeBy(cols + 1, (): TableLine => tableLine))
  // Which cell last set each line, so a later cell's line wins a merged cell's whole edge
  const horizontalOrder = Arr.makeBy(tbl.rows.length + 1, () => Arr.makeBy(cols, () => -1))
  const verticalOrder = Arr.makeBy(tbl.rows.length, () => Arr.makeBy(cols + 1, () => -1))
  let cellOrder = 0
  interface Placed {
    readonly row: number
    readonly column: number
    readonly rowSpan: number
    readonly colSpan: number
  }
  type Slot =
    | { readonly _tag: "Covered"; readonly anchor: Placed; readonly covered: CoveredCell }
    | {
      readonly _tag: "Cell"
      readonly anchor: Placed
      readonly cell: TableCell | undefined
      readonly content: RichText.Content
      readonly fill: string | undefined
      readonly isHeader: boolean
    }
  const covered = new Map<string, { readonly anchor: Placed; readonly covered: CoveredCell }>()
  const slots = Arr.map(tbl.rows, (row, rowIndex): ReadonlyArray<Slot> => {
    const isHeader = tbl.header === true && rowIndex === 0
    const isStripe = !isHeader && tbl.stripeFill !== undefined &&
      (tbl.header === true ? rowIndex % 2 === 0 : rowIndex % 2 === 1)
    const defaultFill = isHeader ? (tbl.headerFill ?? "0F172A") : isStripe ? tbl.stripeFill : undefined
    const out: Array<Slot> = []
    let srcIndex = 0
    for (let c = 0; c < cols; c++) {
      const cov = covered.get(`${rowIndex},${c}`)
      if (cov !== undefined) {
        out.push({ _tag: "Covered", ...cov })
        continue
      }
      const rawEntry = row[srcIndex++] ?? ""
      const cellObj = isTableCell(rawEntry) ? rawEntry : undefined
      const rawContent: RichText.Content = cellObj === undefined ? (rawEntry as RichText.Content) : cellObj.content
      const maxCs = Num.clamp(parsePptxSpan(cellObj?.colSpan, maxPptxCols), { minimum: 1, maximum: cols - c })
      let colSpan = 1
      while (colSpan < maxCs && !covered.has(`${rowIndex},${c + colSpan}`)) colSpan++
      const rowSpan = Num.clamp(parsePptxSpan(cellObj?.rowSpan, maxPptxRows), {
        minimum: 1,
        maximum: tbl.rows.length - rowIndex
      })
      const anchor: Placed = { row: rowIndex, column: c, rowSpan, colSpan }
      for (let dr = 0; dr < rowSpan; dr++) {
        for (let dc = 0; dc < colSpan; dc++) {
          if (dr === 0 && dc === 0) continue
          covered.set(`${rowIndex + dr},${c + dc}`, {
            anchor,
            covered: {
              hMerge: dc > 0,
              vMerge: dr > 0,
              ...(dr > 0 && dc === 0 && colSpan > 1 ? { gridSpan: colSpan } : {}),
              ...(dr === 0 && dc > 0 && rowSpan > 1 ? { rowSpan } : {})
            }
          })
        }
      }
      const sides = cellObj?.border
      if (sides !== undefined) {
        for (const side of [sides.top, sides.right, sides.bottom, sides.left]) {
          if (side !== undefined) checkLine(side)
        }
        const setLine = (
          lines: Array<Array<TableLine>>,
          orders: Array<Array<number>>,
          r: number,
          col: number,
          line: TableLine | undefined
        ) => {
          if (line === undefined) return
          lines[r]![col] = line
          orders[r]![col] = cellOrder
        }
        for (let dc = 0; dc < colSpan; dc++) {
          setLine(horizontal, horizontalOrder, rowIndex, c + dc, sides.top)
          setLine(horizontal, horizontalOrder, rowIndex + rowSpan, c + dc, sides.bottom)
        }
        for (let dr = 0; dr < rowSpan; dr++) {
          setLine(vertical, verticalOrder, rowIndex + dr, c, sides.left)
          setLine(vertical, verticalOrder, rowIndex + dr, c + colSpan, sides.right)
        }
      }
      cellOrder++
      out.push({
        _tag: "Cell",
        anchor,
        cell: cellObj,
        content: rawContent,
        fill: cellObj?.fill ?? defaultFill,
        isHeader
      })
    }
    return out
  })
  // A merged cell's edge is one line, so the part set last is drawn along all of it
  const unify = (
    lines: Array<Array<TableLine>>,
    orders: Array<Array<number>>,
    edge: Arr.NonEmptyReadonlyArray<readonly [number, number]>
  ) => {
    const [wr, wc] = Arr.reduce(
      Arr.tailNonEmpty(edge),
      Arr.headNonEmpty(edge),
      (best, at) => orders[at[0]]![at[1]]! > orders[best[0]]![best[1]]! ? at : best
    )
    const line = lines[wr]![wc]!
    Arr.forEach(edge, ([r, c]) => {
      lines[r]![c] = line
    })
  }
  for (const row of slots) {
    for (const slot of row) {
      if (slot._tag !== "Cell") continue
      const { row: top, column: left, rowSpan, colSpan } = slot.anchor
      if (colSpan > 1) {
        const across = Arr.makeBy(colSpan, (dc) => left + dc)
        unify(horizontal, horizontalOrder, Arr.map(across, (c) => [top, c] as const))
        unify(horizontal, horizontalOrder, Arr.map(across, (c) => [top + rowSpan, c] as const))
      }
      if (rowSpan > 1) {
        const down = Arr.makeBy(rowSpan, (dr) => top + dr)
        unify(vertical, verticalOrder, Arr.map(down, (r) => [r, left] as const))
        unify(vertical, verticalOrder, Arr.map(down, (r) => [r, left + colSpan] as const))
      }
    }
  }
  // The lines of the grid cell at (row, column), drawn only on the edges of its merged cell
  const linesAt = (anchor: Placed, row: number, column: number): ReadonlyArray<Xml.Element> => {
    const top = anchor.row
    const left = anchor.column
    const bottom = top + anchor.rowSpan
    const right = left + anchor.colSpan
    const isAnchor = row === top && column === left
    return [
      lineElement("a:lnL", column === left ? vertical[row]![left]! : "none"),
      lineElement("a:lnR", isAnchor ? vertical[row]![right]! : column === right - 1 ? vertical[row]![right]! : "none"),
      lineElement("a:lnT", row === top ? horizontal[top]![column]! : "none"),
      lineElement(
        "a:lnB",
        isAnchor ? horizontal[bottom]![column]! : row === bottom - 1 ? horizontal[bottom]![column]! : "none"
      )
    ]
  }
  const rowElements = Arr.map(slots, (cells, rowIndex) =>
    el(
      "a:tr",
      { h: Theme.emu(rowHeights[rowIndex]!) },
      Arr.map(cells, (slot, column) => {
        if (slot._tag === "Covered") {
          const cov = slot.covered
          const mergeAttrs: { readonly [name: string]: string } = {
            ...(cov.gridSpan === undefined ? {} : { gridSpan: String(cov.gridSpan) }),
            ...(cov.rowSpan === undefined ? {} : { rowSpan: String(cov.rowSpan) }),
            ...(cov.hMerge ? { hMerge: "1" } : {}),
            ...(cov.vMerge ? { vMerge: "1" } : {})
          }
          return el("a:tc", mergeAttrs, [
            el("a:txBody", {}, [el("a:bodyPr"), el("a:lstStyle"), el("a:p")]),
            el("a:tcPr", {}, linesAt(slot.anchor, rowIndex, column))
          ])
        }
        const { anchor, cell, isHeader } = slot
        const runs = Arr.map(RichText.toTexts(slot.content), (run) => ({
          ...run,
          bold: run.bold ?? cell?.bold ?? (isHeader ? true : undefined),
          color: run.color ?? cell?.color ?? (isHeader ? (tbl.headerColor ?? "FFFFFF") : undefined)
        }))
        const padding = paddingOf(cell?.padding, tablePadding)
        const valign = cell?.valign ?? "middle"
        const spanAttrs: { readonly [name: string]: string } = {
          ...(anchor.colSpan > 1 ? { gridSpan: String(anchor.colSpan) } : {}),
          ...(anchor.rowSpan > 1 ? { rowSpan: String(anchor.rowSpan) } : {})
        }
        return el("a:tc", spanAttrs, [
          el("a:txBody", {}, [
            el("a:bodyPr"),
            el("a:lstStyle"),
            Paragraphs.paragraphElement(runs, undefined, { align: cell?.align })
          ]),
          el("a:tcPr", {
            marL: Theme.emu(padding.left),
            marR: Theme.emu(padding.right),
            marT: Theme.emu(padding.top),
            marB: Theme.emu(padding.bottom),
            anchor: valign === "top" ? "t" : valign === "bottom" ? "b" : "ctr"
          }, [
            ...linesAt(anchor, rowIndex, column),
            ...(slot.fill === undefined ? [] : [el("a:solidFill", {}, [el("a:srgbClr", { val: slot.fill })])])
          ])
        ])
      })
    ))
  return (id) =>
    el("p:graphicFrame", {}, [
      el("p:nvGraphicFramePr", {}, [
        el("p:cNvPr", { id: String(id), name: exactName ?? `Table ${id - 1}` }),
        el("p:cNvGraphicFramePr", {}, [el("a:graphicFrameLocks", { noGrp: "1" })]),
        el("p:nvPr", {}, placeholder)
      ]),
      el("p:xfrm", {}, [
        el("a:off", { x: Theme.emu(tbl.x), y: Theme.emu(tbl.y) }),
        el("a:ext", { cx: Theme.emu(tbl.width), cy: Theme.emu(frameHeight) })
      ]),
      el("a:graphic", {}, [
        el("a:graphicData", { uri: "http://schemas.openxmlformats.org/drawingml/2006/table" }, [
          el("a:tbl", {}, [
            el("a:tblPr", { ...(tbl.header === true ? { firstRow: "1" } : {}), bandRow: "1" }),
            el("a:tblGrid", {}, Arr.map(colWidths, (w) => el("a:gridCol", { w: Theme.emu(w) }))),
            ...rowElements
          ])
        ])
      ])
    ])
}

const embeddedWorkbook = (chart: ChartModel.Chart): Xlsx.Workbook =>
  Xlsx.addSheet(
    Xlsx.empty,
    "Sheet1",
    Arr.map(
      ChartXml.tableOf(chart),
      (row) =>
        Arr.map(row, (cell): Xlsx.Input =>
          cell.format === undefined || cell.value === null
            ? cell.value
            : Xlsx.styled(cell.value, { format: cell.format }))
    )
  )

/** Adds a chart's part, and the workbook its data is kept in, returning the slide's relationship to it. */
const addChartPart = (
  pkg: Opc.Package,
  slidePath: string,
  chart: ChartModel.Chart
): readonly [Opc.Package, string] => {
  // Checks the chart before anything is added
  ChartXml.validate(chart)
  const chartPath = Opc.freePath(pkg, "ppt/charts/chart")
  const withChart = Opc.addPart(pkg, slidePath, {
    path: chartPath,
    type: "chart",
    contentType: ChartXml.chartContentType,
    xml: el("c:chartSpace")
  })
  const [withWorkbook, dataId] = Opc.addPackage(withChart, chartPath, {
    prefix: "ppt/embeddings/Microsoft_Excel_Worksheet",
    extension: "xlsx",
    type: "package",
    contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    package: embeddedWorkbook(chart).package
  })
  const xml = ChartXml.chartSpace(chart, {
    source: { sheet: "Sheet1", column: 1, row: 1 },
    externalData: dataId
  })
  return [Opc.setXml(withWorkbook, chartPath, xml), idOf(withWorkbook, slidePath, chartPath)]
}

const chartFrame =
  (
    relId: string,
    box: Theme.Box,
    placeholder: ReadonlyArray<Xml.Element>,
    exactName: string | undefined
  ) =>
  (id: number): Xml.Element =>
    el("p:graphicFrame", {}, [
      el("p:nvGraphicFramePr", {}, [
        el("p:cNvPr", { id: String(id), name: exactName ?? `Chart ${id - 1}` }),
        el("p:cNvGraphicFramePr", {}, [el("a:graphicFrameLocks", { noGrp: "1" })]),
        el("p:nvPr", {}, placeholder)
      ]),
      el("p:xfrm", {}, [
        el("a:off", { x: Theme.emu(box.x), y: Theme.emu(box.y) }),
        el("a:ext", { cx: Theme.emu(box.width), cy: Theme.emu(box.height) })
      ]),
      el("a:graphic", {}, [
        el("a:graphicData", { uri: ChartXml.chartNs }, [
          el("c:chart", { "xmlns:c": ChartXml.chartNs, "xmlns:r": Theme.relationships, "r:id": relId })
        ])
      ])
    ])

type ResolvedFill =
  | {
    readonly _tag: "TextFill"
    readonly fallbackName: string
    readonly paragraphs: ReadonlyArray<Paragraphs.ParagraphItem>
  }
  | { readonly _tag: "ImageFill"; readonly value: PlaceholderImage }
  | { readonly _tag: "TableFill"; readonly value: PlaceholderTable }
  | { readonly _tag: "ChartFill"; readonly value: PlaceholderChart }

/**
 * Finds the slot a key names. `where` says what the slots are on, such as
 * `layout "Title Only"`, and `isShown` which of several a slide shows, as those come
 * before the ones that only its layout has.
 */
const resolveSlotIndex = (
  where: string,
  slots: ReadonlyArray<InternalSlot>,
  key: string,
  allowShorthands = false,
  isShown?: (index: number) => boolean
): number => {
  const matching = (matches: (slot: InternalSlot) => boolean): ReadonlyArray<number> => {
    const found = Arr.filter(Arr.makeBy(slots.length, (i) => i), (i) => matches(slots[i]!))
    const shown = isShown === undefined ? [] : Arr.filter(found, isShown)
    return shown.length === 0 ? found : shown
  }
  if (key.length > 0) {
    const byName = matching((slot) => slot.name === key)
    if (byName.length === 1) return byName[0]!
    if (byName.length > 1) {
      throw unsupported(
        `Placeholder name "${key}" matches multiple slots in ${where}; address it by numeric idx instead`
      )
    }
  }
  const targetIdx = parsePlaceholderIdx(key)
  if (targetIdx !== undefined) {
    const exact = matching((slot) => slot.idx === targetIdx)
    const byIdx = exact.length === 0 && targetIdx === 0 ? matching((slot) => slot.rawIdx === undefined) : exact
    if (byIdx.length === 1) return byIdx[0]!
    if (byIdx.length > 1) {
      throw unsupported(
        `Placeholder idx ${key} matches multiple slots in ${where}; address it by shape name instead`
      )
    }
  }
  const byType = matching((slot) => slot.type === key)
  if (byType.length === 1) return byType[0]!
  if (byType.length > 1) {
    const matched = Arr.join(", ")(Arr.map(byType, (i) => formatSlot(slots[i]!)))
    throw unsupported(
      `Placeholder type "${key}" matches multiple slots in ${where} (${matched}); address by shape name or numeric idx instead`
    )
  }
  if (allowShorthands) {
    const shorthandTypes = key === "title" ? titleSlotTypes : key === "body" ? bodySlotTypes : undefined
    if (shorthandTypes !== undefined) {
      const found = Arr.findFirstIndex(slots, (s) => Arr.contains(shorthandTypes, s.type))
      if (Option.isSome(found)) return found.value
    }
  }
  const available = slots.length === 0 ? "(none)" : Arr.join(", ")(Arr.map(slots, formatSlot))
  throw notFound(`${Str.capitalize(where)} has no placeholder "${key}", available: ${available}`)
}

interface ResolvedLayoutFills {
  readonly fills: ReadonlyMap<number, ResolvedFill>
  readonly titleSlotIndex: number | undefined
  readonly bodySlotIndex: number | undefined
}

const resolveLayoutFills = (
  where: string,
  slots: ReadonlyArray<InternalSlot>,
  slide: Pick<Slide, "title" | "body" | "placeholders">,
  isShown?: (index: number) => boolean
): ResolvedLayoutFills => {
  const fills = new Map<number, ResolvedFill>()

  const fillStandard = (
    kind: string,
    accepts: ReadonlyArray<string>,
    paragraphs: ReadonlyArray<Paragraphs.ParagraphItem> | undefined
  ): number | undefined => {
    if (paragraphs === undefined) return undefined
    const found = Arr.findFirstIndex(slots, (s) => Arr.contains(accepts, s.type))
    if (Option.isNone(found)) throw notFound(`The ${where} has no place for a ${kind}`)
    fills.set(found.value, { _tag: "TextFill", fallbackName: kind, paragraphs })
    return found.value
  }

  const titleSlotIndex = fillStandard("title", titleSlotTypes, slide.title === undefined ? undefined : [slide.title])
  const bodySlotIndex = fillStandard("body", bodySlotTypes, slide.body)

  if (slide.placeholders !== undefined) {
    for (const [key, value] of Record.toEntries(slide.placeholders)) {
      if (value === undefined) continue
      const slotIndex = resolveSlotIndex(where, slots, key, false, isShown)
      const slot = slots[slotIndex]!
      if (fills.has(slotIndex)) {
        throw unsupported(
          `Placeholder ${formatSlot(slot)} is filled more than once in ${where}`
        )
      }
      if (Predicate.isTagged(value, "PlaceholderImage")) {
        if (!Arr.contains(imageSlotTypes, slot.type)) {
          throw unsupported(`Placeholder ${formatSlot(slot)} cannot hold an image`)
        }
        fills.set(slotIndex, { _tag: "ImageFill", value })
      } else if (Predicate.isTagged(value, "PlaceholderTable")) {
        if (!Arr.contains(tableSlotTypes, slot.type)) {
          throw unsupported(`Placeholder ${formatSlot(slot)} cannot hold a table`)
        }
        fills.set(slotIndex, { _tag: "TableFill", value })
      } else if (Predicate.isTagged(value, "PlaceholderChart")) {
        if (!Arr.contains(chartSlotTypes, slot.type)) {
          throw unsupported(`Placeholder ${formatSlot(slot)} cannot hold a chart`)
        }
        fills.set(slotIndex, { _tag: "ChartFill", value })
      } else {
        if (Arr.contains(nonTextSlotTypes, slot.type)) {
          throw unsupported(`Placeholder ${formatSlot(slot)} cannot hold text`)
        }
        const paragraphs: ReadonlyArray<Paragraphs.ParagraphItem> = typeof value === "string" || "_tag" in value
          ? [value]
          : value
        fills.set(slotIndex, { _tag: "TextFill", fallbackName: slot.type, paragraphs })
      }
    }
  }

  return { fills, titleSlotIndex, bodySlotIndex }
}

interface EmittedPlaceholder {
  readonly slotIndex: number
  readonly slot: InternalSlot
  readonly spid: number
  readonly paragraphs: ReadonlyArray<Paragraphs.ParagraphItem> | undefined
}

interface ImageSize {
  readonly width: number
  readonly height: number
}

const cropSides = (crop: Crop | undefined): Sides => {
  const sides = { top: crop?.top ?? 0, right: crop?.right ?? 0, bottom: crop?.bottom ?? 0, left: crop?.left ?? 0 }
  for (const value of [sides.top, sides.right, sides.bottom, sides.left]) {
    if (!(value >= 0 && value < 1)) throw unsupported(`An image's crop is a fraction from 0 up to 1, got ${value}`)
  }
  // In the 100000ths a crop is written in
  const written = (a: number, b: number) => Math.round(a * 100_000) + Math.round(b * 100_000)
  if (written(sides.left, sides.right) >= 100_000 || written(sides.top, sides.bottom) >= 100_000) {
    throw unsupported("An image's crop must leave some of the image in each direction")
  }
  return sides
}

/** The size of what is left of an image after cropping, in its own pixels. */
const croppedSize = (image: ImageSize, crop: Crop | undefined): ImageSize => {
  const sides = cropSides(crop)
  return {
    width: image.width * (1 - sides.left - sides.right),
    height: image.height * (1 - sides.top - sides.bottom)
  }
}

const srcRectOf = (sides: Sides): ReadonlyArray<Xml.Element> => {
  const attributes: Record<string, string> = {}
  // Each pair leaves at least one 100000th of the image, however a cover crop rounds
  const pair = (start: number, end: number): readonly [number, number] => {
    const first = Math.round(start * 100_000)
    return [first, Math.min(Math.round(end * 100_000), 99_999 - first)]
  }
  const [l, r] = pair(sides.left, sides.right)
  const [t, b] = pair(sides.top, sides.bottom)
  for (const [name, value] of [["l", l], ["t", t], ["r", r], ["b", b]] as const) {
    if (value > 0) attributes[name] = String(value)
  }
  return Record.isEmptyRecord(attributes) ? [] : [el("a:srcRect", attributes)]
}

/**
 * Where an image goes in a box and which part of it shows: the cropped image fills the
 * box (`"stretch"`), shrinks into it (`"contain"`), or fills it and is cropped further,
 * evenly on both sides (`"cover"`).
 */
const fitImage = (
  image: ImageSize,
  box: PlaceholderBox | undefined,
  fit: ImageFit,
  crop: Crop | undefined
): { readonly box: PlaceholderBox | undefined; readonly srcRect: ReadonlyArray<Xml.Element> } => {
  const sides = cropSides(crop)
  if (fit !== "contain" && fit !== "cover" && fit !== "stretch") throw unsupported(`Unknown image fit "${String(fit)}"`)
  if (box === undefined || fit === "stretch") return { box, srcRect: srcRectOf(sides) }
  const cropped = croppedSize(image, crop)
  const imageAspect = cropped.width / cropped.height
  const boxAspect = box.width / box.height
  if (fit === "contain") {
    const scale = Math.min(box.width / cropped.width, box.height / cropped.height)
    const width = Math.max(1 / emusPerInch, cropped.width * scale)
    const height = Math.max(1 / emusPerInch, cropped.height * scale)
    return {
      box: { x: box.x + (box.width - width) / 2, y: box.y + (box.height - height) / 2, width, height },
      srcRect: srcRectOf(sides)
    }
  }
  // Cover: cut the longer direction of what is left, evenly, down to the box's aspect
  if (imageAspect > boxAspect) {
    const extra = (1 - sides.left - sides.right) * (1 - boxAspect / imageAspect) / 2
    return { box, srcRect: srcRectOf({ ...sides, left: sides.left + extra, right: sides.right + extra }) }
  }
  const extra = (1 - sides.top - sides.bottom) * (1 - imageAspect / boxAspect) / 2
  return { box, srcRect: srcRectOf({ ...sides, top: sides.top + extra, bottom: sides.bottom + extra }) }
}

/** A picture that fills a placeholder. One in its layout's place inherits its box unless its size differs. */
const placeholderPicture = (
  pkg: Opc.Package,
  path: string,
  value: PlaceholderImage,
  box: PlaceholderBox | undefined,
  reference: Xml.Element,
  name: string | undefined,
  ownBox: boolean
): readonly [Opc.Package, (id: number) => Xml.Element] => {
  const info = inspectImage(value.bytes)
  const [updated, relId] = Opc.addBinary(pkg, path, {
    prefix: "ppt/media/image",
    extension: info.extension,
    type: "image",
    contentType: info.contentType,
    bytes: value.bytes
  })
  const fit = value.fit ?? "contain"
  const placed = fitImage(info, box, fit, value.crop)
  const properties = placed.box !== undefined && (ownBox || fit === "contain")
    ? [Theme.transform(placed.box), el("a:prstGeom", { prst: "rect" }, [el("a:avLst")])]
    : []
  return [updated, (id) =>
    el("p:pic", {}, [
      el("p:nvPicPr", {}, [
        el("p:cNvPr", {
          id: String(id),
          name: name ?? `Picture ${id - 1}`,
          ...(value.alt === undefined ? {} : { descr: value.alt })
        }),
        el("p:cNvPicPr", {}, [el("a:picLocks", { noGrp: "1", noChangeAspect: "1" })]),
        el("p:nvPr", {}, [reference])
      ]),
      el("p:blipFill", {}, [
        el("a:blip", { "r:embed": relId }),
        ...placed.srcRect,
        el("a:stretch", {}, [el("a:fillRect")])
      ]),
      el("p:spPr", {}, properties)
    ])]
}

const buildPlaceholderShapes = (
  pkg: Opc.Package,
  presentation: Presentation,
  path: string,
  layout: Layout,
  slots: ReadonlyArray<InternalSlot>,
  fills: ReadonlyMap<number, ResolvedFill>
): {
  readonly nextPkg: Opc.Package
  readonly shapeMakers: Array<(id: number) => Xml.Element>
  readonly emitted: ReadonlyArray<EmittedPlaceholder>
} => {
  let nextPkg = pkg
  const shapeMakers: Array<(id: number) => Xml.Element> = []
  const emitted: Array<EmittedPlaceholder> = []
  const layoutShapes = placeholderShapesOf(layout.xml)
  const masterPath = masterOf(presentation, layout)

  // Emit filled placeholders in layout slot order (preserves reading/z-order regardless of object key order)
  for (let slotIndex = 0; slotIndex < slots.length; slotIndex++) {
    const fill = fills.get(slotIndex)
    if (fill === undefined) continue
    const slot = slots[slotIndex]!
    const spid = shapeMakers.length + 2
    const reference = placeholderRef(slot)
    const slotName = slot.name.length > 0 ? slot.name : undefined

    if (fill._tag === "ImageFill") {
      const [updated, picture] = placeholderPicture(nextPkg, path, fill.value, slot.box, reference, slotName, false)
      nextPkg = updated
      emitted.push({ slotIndex, slot, spid, paragraphs: undefined })
      shapeMakers.push(picture)
    } else if (fill._tag === "TableFill") {
      const box = slot.box ?? fallbackSlideBox(presentation)
      emitted.push({ slotIndex, slot, spid, paragraphs: undefined })
      shapeMakers.push(
        buildTableShape({ ...fill.value, ...box, _tag: "Table" }, [reference], slotName, true)
      )
    } else if (fill._tag === "ChartFill") {
      const box = slot.box ?? fallbackSlideBox(presentation)
      const [updated, relId] = addChartPart(nextPkg, path, fill.value.chart)
      nextPkg = updated
      emitted.push({ slotIndex, slot, spid, paragraphs: undefined })
      shapeMakers.push(chartFrame(relId, box, [reference], slotName))
    } else {
      emitted.push({ slotIndex, slot, spid, paragraphs: fill.paragraphs })
      const layoutShape = layoutShapes[slotIndex]
      const context = layoutShape === undefined
        ? undefined
        : TextStyles.placeholderContext(presentation.package, presentation.main, masterPath, layoutShape)
      const written = Arr.map(fill.paragraphs, (item) => Paragraphs.writeParagraph(item, context))
      const paragraphs = Arr.map(written, (paragraph) => paragraph.element)
      const fitted = placeholderFit(context, slot.box, written, fontsOf(presentation))
      shapeMakers.push((id) =>
        shape(
          id,
          fill.fallbackName,
          el("p:cNvSpPr", {}, [el("a:spLocks", { noGrp: "1" })]),
          [reference],
          fitted.properties,
          paragraphs,
          {},
          [],
          slotName,
          fitted.bodyChildren
        )
      )
    }
  }
  return { nextPkg, shapeMakers, emitted }
}

interface ExpandedAnimationStep {
  readonly spid: number
  readonly hasText: boolean
  readonly hasVisibleBg: boolean
  readonly paragraphIndex?: number | undefined
  readonly grpId?: number | undefined
  readonly effect: AnimationEffect
  readonly trigger: AnimationTrigger
  readonly durationMs: number
  readonly delayMs: number
}

const maxAnimationMs = 600_000
const maxTlTime = 4_294_967_295
const validReveals: ReadonlyArray<SlideReveal> = ["by-paragraph", "fade-by-paragraph", "fly-in-by-paragraph"]
const validEffects: ReadonlyArray<AnimationEffect> = ["appear", "fade", "flyIn", "wipe"]
const validTriggers: ReadonlyArray<AnimationTrigger> = ["click", "withPrevious", "afterPrevious"]

const hasVisibleText = (item: Paragraphs.ParagraphItem): boolean => Str.trim(Paragraphs.paragraphText(item)).length > 0

const validateByParagraphTarget = (
  targetLabel: string,
  paragraphs: ReadonlyArray<Paragraphs.ParagraphItem> | undefined,
  fromParagraphOpt: number | undefined
): ReadonlyArray<number> => {
  if (paragraphs === undefined) {
    throw unsupported("byParagraph animation requires a text placeholder or text box")
  }
  const fromParagraph = fromParagraphOpt ?? 0
  if (fromParagraphOpt !== undefined && fromParagraph >= paragraphs.length) {
    throw unsupported(
      `Animation fromParagraph (${fromParagraph}) is out of range for target ${targetLabel} with ${paragraphs.length} paragraph(s)`
    )
  }
  const indices: Array<number> = []
  for (let p = fromParagraph; p < paragraphs.length; p++) {
    if (hasVisibleText(paragraphs[p]!)) indices.push(p)
  }
  if (indices.length === 0) {
    throw unsupported(`byParagraph animation target ${targetLabel} has no visible text paragraphs to animate`)
  }
  return indices
}

const validateSlideAnimationOptions = (slide: Slide): void => {
  if (slide.reveal !== undefined && slide.animations !== undefined && slide.animations.length > 0) {
    throw unsupported("Slide cannot specify both reveal and animations")
  }
  if (slide.reveal !== undefined && !Arr.contains(validReveals, slide.reveal)) {
    throw unsupported(`Unsupported slide reveal preset "${String(slide.reveal)}"`)
  }
  const shapes = slide.shapes ?? []
  const seenShapes = new Set<number>()
  for (const anim of slide.animations ?? []) {
    if (anim.effect !== undefined && !Arr.contains(validEffects, anim.effect)) {
      throw unsupported(`Unsupported animation effect "${String(anim.effect)}"`)
    }
    if (anim.trigger !== undefined && !Arr.contains(validTriggers, anim.trigger)) {
      throw unsupported(`Unsupported animation trigger "${String(anim.trigger)}"`)
    }
    const durationMs = anim.durationMs ?? 500
    if (!Number.isFinite(durationMs) || durationMs < 1 || durationMs > maxAnimationMs) {
      throw unsupported(`Animation durationMs must be between 1 and ${maxAnimationMs}, got ${durationMs}`)
    }
    const delayMs = anim.delayMs ?? 0
    if (!Number.isFinite(delayMs) || delayMs < 0 || delayMs > maxAnimationMs) {
      throw unsupported(`Animation delayMs must be between 0 and ${maxAnimationMs}, got ${delayMs}`)
    }
    if (anim.byParagraph === true) {
      const fromParagraph = anim.fromParagraph ?? 0
      if (!Number.isSafeInteger(fromParagraph) || fromParagraph < 0) {
        throw unsupported(`Animation fromParagraph must be a non-negative integer, got ${fromParagraph}`)
      }
    } else if (anim.fromParagraph !== undefined) {
      throw unsupported("Animation fromParagraph requires byParagraph: true")
    }
    if (typeof anim.target !== "string") {
      if (anim.target === null || typeof anim.target !== "object" || !("shape" in anim.target)) {
        throw unsupported("Animation target must be a placeholder key or { shape: number }")
      }
      const idx = anim.target.shape
      if (!Number.isSafeInteger(idx) || idx < 0) {
        throw unsupported(`Animation shape index must be a non-negative integer, got ${idx}`)
      }
      const item = shapes[idx]
      if (item === undefined) {
        throw notFound(`Animated shape index ${idx} does not exist (slide has ${shapes.length} shapes)`)
      }
      if (seenShapes.has(idx)) {
        throw unsupported(`Animation target shape ${idx} refers to a shape that is already animated on this slide`)
      }
      seenShapes.add(idx)
      if (anim.byParagraph === true) {
        validateByParagraphTarget(
          `shape ${idx}`,
          item._tag === "TextBox" ? item.paragraphs : undefined,
          anim.fromParagraph
        )
      }
    }
  }
}

const buildSlideTiming = (
  layoutName: string,
  slots: ReadonlyArray<InternalSlot>,
  emittedPlaceholders: ReadonlyArray<EmittedPlaceholder>,
  standardSlots: { readonly titleSlotIndex: number | undefined; readonly bodySlotIndex: number | undefined },
  slide: Slide
): Xml.Element | undefined => {
  if (slide.reveal === undefined && (slide.animations === undefined || slide.animations.length === 0)) {
    return undefined
  }
  const placeholderCount = emittedPlaceholders.length
  const shapes = slide.shapes ?? []
  const bySlotIndex = new Map(Arr.map(emittedPlaceholders, (ep) => [ep.slotIndex, ep] as const))
  const expanded: Array<ExpandedAnimationStep> = []

  if (slide.reveal !== undefined) {
    const effect: AnimationEffect = slide.reveal === "fade-by-paragraph"
      ? "fade"
      : slide.reveal === "fly-in-by-paragraph"
      ? "flyIn"
      : "appear"
    for (const ep of emittedPlaceholders) {
      if (Arr.contains(titleSlotTypes, ep.slot.type) || Arr.contains(chromePlaceholderTypes, ep.slot.type)) continue
      if (ep.paragraphs === undefined) continue
      for (let p = 0; p < ep.paragraphs.length; p++) {
        if (!hasVisibleText(ep.paragraphs[p]!)) continue
        expanded.push({
          spid: ep.spid,
          hasText: true,
          hasVisibleBg: false,
          paragraphIndex: p,
          grpId: 0,
          effect,
          trigger: "click",
          durationMs: 500,
          delayMs: 0
        })
      }
    }
    for (let i = 0; i < shapes.length; i++) {
      const item = shapes[i]!
      if (item._tag !== "TextBox") continue
      const spid = placeholderCount + i + 2
      for (let p = 0; p < item.paragraphs.length; p++) {
        if (!hasVisibleText(item.paragraphs[p]!)) continue
        expanded.push({
          spid,
          hasText: true,
          hasVisibleBg: false,
          paragraphIndex: p,
          grpId: 0,
          effect,
          trigger: "click",
          durationMs: 500,
          delayMs: 0
        })
      }
    }
  } else if (slide.animations !== undefined) {
    const targetedSpids = new Set<number>()
    for (const anim of slide.animations) {
      const effect: AnimationEffect = anim.effect ?? "appear"
      const trigger: AnimationTrigger = anim.trigger ?? "click"
      const durationMs = anim.durationMs ?? 500
      const delayMs = anim.delayMs ?? 0
      let spid: number
      let paragraphs: ReadonlyArray<Paragraphs.ParagraphItem> | undefined
      let hasVisibleBg = false
      let targetLabel: string
      if (typeof anim.target === "string") {
        targetLabel = `"${anim.target}"`
        const slotIndex = anim.target === "title" && standardSlots.titleSlotIndex !== undefined
          ? standardSlots.titleSlotIndex
          : anim.target === "body" && standardSlots.bodySlotIndex !== undefined
          ? standardSlots.bodySlotIndex
          : resolveSlotIndex(`layout "${layoutName}"`, slots, anim.target, true)
        const ep = bySlotIndex.get(slotIndex)
        if (ep === undefined) {
          throw notFound(`Animated placeholder "${anim.target}" is not filled on this slide`)
        }
        spid = ep.spid
        paragraphs = ep.paragraphs
      } else {
        const idx = anim.target.shape
        targetLabel = `shape ${idx}`
        const item = shapes[idx]!
        spid = placeholderCount + idx + 2
        if (item._tag === "TextBox") {
          paragraphs = item.paragraphs
          hasVisibleBg = item.fill !== undefined || item.border !== undefined
        }
      }
      if (targetedSpids.has(spid)) {
        throw unsupported(`Animation target ${targetLabel} refers to a shape that is already animated on this slide`)
      }
      targetedSpids.add(spid)
      if (anim.byParagraph === true) {
        const indices = validateByParagraphTarget(targetLabel, paragraphs, anim.fromParagraph)
        for (const p of indices) {
          expanded.push({
            spid,
            hasText: true,
            hasVisibleBg: false,
            paragraphIndex: p,
            grpId: 0,
            effect,
            trigger,
            durationMs,
            delayMs
          })
        }
      } else {
        const hasText = paragraphs !== undefined && Arr.some(paragraphs, hasVisibleText)
        expanded.push({
          spid,
          hasText,
          hasVisibleBg,
          ...(hasText ? { grpId: 0 } : {}),
          effect,
          trigger,
          durationMs,
          delayMs
        })
      }
    }
  }

  if (expanded.length === 0) return undefined

  interface ClickGroup {
    readonly waitClick: boolean
    readonly chains: Array<Array<ExpandedAnimationStep>>
  }
  const clickGroups: Array<ClickGroup> = []
  for (const step of expanded) {
    if (clickGroups.length === 0) {
      clickGroups.push({ waitClick: step.trigger === "click", chains: [[step]] })
    } else if (step.trigger === "click") {
      clickGroups.push({ waitClick: true, chains: [[step]] })
    } else if (step.trigger === "afterPrevious") {
      clickGroups[clickGroups.length - 1]!.chains.push([step])
    } else {
      const chains = clickGroups[clickGroups.length - 1]!.chains
      chains[chains.length - 1]!.push(step)
    }
  }

  let nextCtnId = 1
  const tmRootId = nextCtnId++
  const mainSeqId = nextCtnId++

  const clickNodes = Arr.map(clickGroups, (group) => {
    const clickCtnId = nextCtnId++
    let cumulativeMs = 0
    const chainNodes = Arr.map(group.chains, (chain) => {
      if (cumulativeMs > maxTlTime) {
        throw unsupported(
          `Accumulated animation delay (${cumulativeMs} ms) exceeds OOXML ST_TLTime limit (${maxTlTime} ms)`
        )
      }
      const chainCtnId = nextCtnId++
      const chainDelayMs = cumulativeMs
      let chainMaxDur = 0
      const effectNodes = Arr.map(chain, (step) => {
        const effectCtnId = nextCtnId++
        const nodeType = step.trigger === "click"
          ? "clickEffect"
          : step.trigger === "withPrevious"
          ? "withEffect"
          : "afterEffect"
        const presetID = step.effect === "appear"
          ? "1"
          : step.effect === "flyIn"
          ? "2"
          : step.effect === "fade"
          ? "10"
          : "22"
        const presetSubtype = step.effect === "flyIn" ? "4" : step.effect === "wipe" ? "1" : "0"
        const spTgtChildren = step.paragraphIndex === undefined
          ? []
          : [el("p:txEl", {}, [el("p:pRg", { st: String(step.paragraphIndex), end: String(step.paragraphIndex) })])]
        const makeTarget = () => el("p:tgtEl", {}, [el("p:spTgt", { spid: String(step.spid) }, spTgtChildren)])
        const setCtnId = nextCtnId++
        const setBehavior = el("p:set", {}, [
          el("p:cBhvr", {}, [
            el("p:cTn", { id: String(setCtnId), dur: "1", fill: "hold" }, [
              el("p:stCondLst", {}, [el("p:cond", { delay: "0" })])
            ]),
            makeTarget(),
            el("p:attrNameLst", {}, [el("p:attrName", {}, ["style.visibility"])])
          ]),
          el("p:to", {}, [el("p:strVal", { val: "visible" })])
        ])
        const durStr = String(Math.round(step.durationMs))
        const extraBehaviors: ReadonlyArray<Xml.Element> = step.effect === "appear"
          ? []
          : step.effect === "flyIn"
          ? [
            el("p:anim", { calcmode: "lin", valueType: "num" }, [
              el("p:cBhvr", { additive: "base" }, [
                el("p:cTn", { id: String(nextCtnId++), dur: durStr, fill: "hold" }),
                makeTarget(),
                el("p:attrNameLst", {}, [el("p:attrName", {}, ["ppt_x"])])
              ]),
              el("p:tavLst", {}, [
                el("p:tav", { tm: "0" }, [el("p:val", {}, [el("p:strVal", { val: "#ppt_x" })])]),
                el("p:tav", { tm: "100000" }, [el("p:val", {}, [el("p:strVal", { val: "#ppt_x" })])])
              ])
            ]),
            el("p:anim", { calcmode: "lin", valueType: "num" }, [
              el("p:cBhvr", { additive: "base" }, [
                el("p:cTn", { id: String(nextCtnId++), dur: durStr, fill: "hold" }),
                makeTarget(),
                el("p:attrNameLst", {}, [el("p:attrName", {}, ["ppt_y"])])
              ]),
              el("p:tavLst", {}, [
                el("p:tav", { tm: "0" }, [el("p:val", {}, [el("p:strVal", { val: "1+#ppt_h/2" })])]),
                el("p:tav", { tm: "100000" }, [el("p:val", {}, [el("p:strVal", { val: "#ppt_y" })])])
              ])
            ])
          ]
          : [
            el("p:animEffect", {
              transition: "in",
              filter: step.effect === "fade" ? "fade" : "wipe(up)"
            }, [
              el("p:cBhvr", {}, [
                el("p:cTn", { id: String(nextCtnId++), dur: durStr }),
                makeTarget()
              ])
            ])
          ]
        const stepDur = Math.round(step.delayMs) + (step.effect === "appear" ? 1 : Math.round(step.durationMs))
        if (stepDur > chainMaxDur) chainMaxDur = stepDur
        return el("p:par", {}, [
          el("p:cTn", {
            id: String(effectCtnId),
            presetID,
            presetClass: "entr",
            presetSubtype,
            fill: "hold",
            ...(step.grpId === undefined ? {} : { grpId: String(step.grpId) }),
            nodeType
          }, [
            el("p:stCondLst", {}, [el("p:cond", { delay: String(Math.round(step.delayMs)) })]),
            el("p:childTnLst", {}, [setBehavior, ...extraBehaviors])
          ])
        ])
      })
      cumulativeMs += chainMaxDur
      return el("p:par", {}, [
        el("p:cTn", { id: String(chainCtnId), fill: "hold" }, [
          el("p:stCondLst", {}, [el("p:cond", { delay: String(chainDelayMs) })]),
          el("p:childTnLst", {}, effectNodes)
        ])
      ])
    })
    const clickConds: ReadonlyArray<Xml.Element> = group.waitClick
      ? [el("p:cond", { delay: "indefinite" })]
      : [
        el("p:cond", { delay: "indefinite" }),
        el("p:cond", { evt: "onBegin", delay: "0" }, [el("p:tn", { val: String(mainSeqId) })])
      ]
    return el("p:par", {}, [
      el("p:cTn", { id: String(clickCtnId), fill: "hold" }, [
        el("p:stCondLst", {}, clickConds),
        el("p:childTnLst", {}, chainNodes)
      ])
    ])
  })

  interface BuildRecord {
    readonly spid: number
    readonly byParagraph: boolean
    readonly animBg: boolean
  }
  const buildOrder: Array<BuildRecord> = []
  const seenSpids = new Set<number>()
  for (const step of expanded) {
    if (!step.hasText || seenSpids.has(step.spid)) continue
    seenSpids.add(step.spid)
    buildOrder.push({
      spid: step.spid,
      byParagraph: step.paragraphIndex !== undefined,
      animBg: step.paragraphIndex === undefined && step.hasVisibleBg
    })
  }
  const bldLst = buildOrder.length === 0
    ? []
    : [
      el(
        "p:bldLst",
        {},
        Arr.map(buildOrder, (rec) =>
          el("p:bldP", {
            spid: String(rec.spid),
            grpId: "0",
            ...(rec.byParagraph ? { build: "p" } : {}),
            ...(rec.animBg ? { animBg: "1" } : {})
          }))
      )
    ]

  return el("p:timing", {}, [
    el("p:tnLst", {}, [
      el("p:par", {}, [
        el("p:cTn", { id: String(tmRootId), dur: "indefinite", restart: "never", nodeType: "tmRoot" }, [
          el("p:childTnLst", {}, [
            el("p:seq", { concurrent: "1", nextAc: "seek" }, [
              el("p:cTn", { id: String(mainSeqId), dur: "indefinite", nodeType: "mainSeq" }, [
                el("p:childTnLst", {}, clickNodes)
              ]),
              el("p:prevCondLst", {}, [
                el("p:cond", { evt: "onPrev", delay: "0" }, [el("p:tgtEl", {}, [el("p:sldTgt")])])
              ]),
              el("p:nextCondLst", {}, [
                el("p:cond", { evt: "onNext", delay: "0" }, [el("p:tgtEl", {}, [el("p:sldTgt")])])
              ])
            ])
          ])
        ])
      ])
    ]),
    ...bldLst
  ])
}

const addSlide = (pkg: Opc.Package, presentation: Presentation, slide: Slide, path: string): Opc.Package => {
  validateSlideAnimationOptions(slide)
  const matchingLayouts = presentation.pipe(layoutsOf, Arr.filter((l) => l.name === slide.layout))
  if (matchingLayouts.length === 0) {
    const names = presentation.pipe(layouts, Arr.join(", "))
    throw notFound(`There is no layout "${slide.layout}", only: ${names}`)
  }
  let layout = matchingLayouts[0]!
  let nextPkg = pkg
  let shapeMakers: Array<(id: number) => Xml.Element>
  let timingXml: Xml.Element | undefined
  if (matchingLayouts.length === 1) {
    const slots = slotsOfLayout(presentation, layout)
    const resolvedFills = resolveLayoutFills(`layout "${slide.layout}"`, slots, slide)
    const built = buildPlaceholderShapes(pkg, presentation, path, layout, slots, resolvedFills.fills)
    timingXml = buildSlideTiming(slide.layout, slots, built.emitted, resolvedFills, slide)
    nextPkg = built.nextPkg
    shapeMakers = built.shapeMakers
  } else {
    let firstError: unknown
    let resolved: {
      readonly layout: Layout
      readonly nextPkg: Opc.Package
      readonly shapeMakers: Array<(id: number) => Xml.Element>
      readonly timingXml: Xml.Element | undefined
    } | undefined
    for (const candidate of matchingLayouts) {
      const candidateSlots = slotsOfLayout(presentation, candidate)
      try {
        const candidateFills = resolveLayoutFills(`layout "${slide.layout}"`, candidateSlots, slide)
        const built = buildPlaceholderShapes(pkg, presentation, path, candidate, candidateSlots, candidateFills.fills)
        const candidateTiming = buildSlideTiming(slide.layout, candidateSlots, built.emitted, candidateFills, slide)
        resolved = {
          layout: candidate,
          nextPkg: built.nextPkg,
          shapeMakers: built.shapeMakers,
          timingXml: candidateTiming
        }
        break
      } catch (err) {
        if (firstError === undefined) firstError = err
      }
    }
    if (resolved === undefined) throw firstError
    layout = resolved.layout
    nextPkg = resolved.nextPkg
    shapeMakers = resolved.shapeMakers
    timingXml = resolved.timingXml
  }

  for (const item of slide.shapes ?? []) {
    if (item._tag === "Image") {
      const info = inspectImage(item.bytes)
      const cropped = croppedSize(info, item.crop)
      const height = item.height ?? item.width * (cropped.height / cropped.width)
      if (!Number.isFinite(item.width) || item.width <= 0 || !Number.isFinite(height) || height <= 0) {
        throw unsupported("Image width and height must be positive")
      }
      const placed = fitImage(
        info,
        { x: item.x, y: item.y, width: item.width, height },
        item.fit ?? "stretch",
        item.crop
      )
      const [updated, relId] = Opc.addBinary(nextPkg, path, {
        prefix: "ppt/media/image",
        extension: info.extension,
        type: "image",
        contentType: info.contentType,
        bytes: item.bytes
      })
      nextPkg = updated
      const descr = item.alt === undefined ? {} : { descr: item.alt }
      shapeMakers.push((id) =>
        el("p:pic", {}, [
          el("p:nvPicPr", {}, [
            el("p:cNvPr", { id: String(id), name: `Picture ${id - 1}`, ...descr }),
            el("p:cNvPicPr", {}, [el("a:picLocks", { noChangeAspect: "1" })]),
            el("p:nvPr")
          ]),
          el("p:blipFill", {}, [
            el("a:blip", { "r:embed": relId }),
            ...placed.srcRect,
            el("a:stretch", {}, [el("a:fillRect")])
          ]),
          el("p:spPr", {}, [
            Theme.transform(placed.box!),
            el("a:prstGeom", { prst: "rect" }, [el("a:avLst")])
          ])
        ])
      )
    } else if (item._tag === "Table") {
      shapeMakers.push(buildTableShape(item, []))
    } else if (item._tag === "Chart") {
      if (
        !Arr.every([item.x, item.y], Number.isFinite) || !Number.isFinite(item.width) ||
        !Number.isFinite(item.height) || item.width <= 0 || item.height <= 0
      ) {
        throw unsupported("A chart's position must be finite, and its width and height positive")
      }
      const [updated, relId] = addChartPart(nextPkg, path, item.chart)
      nextPkg = updated
      shapeMakers.push(chartFrame(relId, item, [], item.name))
    } else {
      const box = item
      const prst = box.geometry ?? (box.rounded === true ? "roundRect" : "rect")
      const geometry = prst === "roundRect" && box.geometry === undefined
        ? el("a:prstGeom", { prst: "roundRect" }, [
          el("a:avLst", {}, [el("a:gd", { name: "adj", fmla: "val 5000" })])
        ])
        : el("a:prstGeom", { prst }, [el("a:avLst")])
      const alphaChildren = box.opacity === undefined
        ? []
        : [el("a:alpha", { val: String(Math.round(Num.clamp(box.opacity, { minimum: 0, maximum: 1 }) * 100_000)) })]
      const boxFill = box.fill === undefined
        ? el("a:noFill")
        : el("a:solidFill", {}, [el("a:srgbClr", { val: box.fill }, alphaChildren)])
      if (box.border !== undefined) checkLine(box.border)
      const line = box.border === undefined
        ? []
        : [
          el("a:ln", { w: String(Math.round((box.border.width ?? 1) * 12_700)) }, [
            el("a:solidFill", {}, [el("a:srgbClr", { val: box.border.color }, alphaChildren)]),
            ...(box.border.dash === undefined || box.border.dash === "solid"
              ? []
              : [el("a:prstDash", { val: dashes[box.border.dash] })])
          ])
        ]
      const textContext = TextStyles.textBoxContext(
        presentation.package,
        presentation.main,
        masterOf(presentation, layout)
      )
      const defaults = { align: box.align, lineSpacing: box.lineSpacing, spaceAfter: box.spaceAfter }
      const written = Arr.map(box.paragraphs, (item) => Paragraphs.writeParagraph(item, textContext, defaults))
      const paragraphs = Arr.map(written, (paragraph) => paragraph.element)
      // A box with no text still holds the empty paragraph it is written with
      const measured = written.length === 0 ? [Paragraphs.writeParagraph("", textContext, defaults)] : written
      if (box.autofit !== undefined && box.autofit !== "shrink" && box.autofit !== "resize") {
        throw unsupported(`Unknown text autofit "${String(box.autofit)}"`)
      }
      const fitted = autofitText(
        box.autofit,
        box.autofit === undefined ? [] : fitParagraphs(measured, textContext, fontsOf(presentation)),
        box,
        paddingOf(box.padding, defaultTextPadding),
        box.wrap !== false
      )
      const xfrmBase = Theme.transform(fitted.box)
      const xfrm = box.rotation === undefined || box.rotation === 0
        ? xfrmBase
        : el("a:xfrm", { ...xfrmBase.attributes, rot: String(Math.round(box.rotation * 60_000)) }, xfrmBase.children)
      let linkRelId: string | undefined
      if (box.link !== undefined) {
        const [updated, relId] = Opc.relateExternal(nextPkg, path, "hyperlink", box.link)
        nextPkg = updated
        linkRelId = relId
      }
      const bodyAttributes: { readonly [name: string]: string } = {
        ...insetAttributes(box.padding),
        ...(box.wrap === false ? { wrap: "none" } : {}),
        ...(box.valign === undefined
          ? {}
          : { anchor: box.valign === "top" ? "t" : box.valign === "middle" ? "ctr" : "b" })
      }
      const cNvPrChildren = linkRelId === undefined ? [] : [el("a:hlinkClick", { "r:id": linkRelId })]
      shapeMakers.push((id) =>
        shape(
          id,
          "text box",
          el("p:cNvSpPr", { txBox: "1" }),
          [],
          [xfrm, geometry, boxFill, ...line],
          paragraphs,
          bodyAttributes,
          cNvPrChildren,
          undefined,
          fitted.bodyChildren
        )
      )
    }
  }
  const background = slide.background === undefined
    ? []
    : [
      el("p:bg", {}, [
        el("p:bgPr", {}, [el("a:solidFill", {}, [el("a:srgbClr", { val: slide.background })]), el("a:effectLst")])
      ])
    ]
  const transition = slide.transition === undefined
    ? []
    : [
      el(
        "p:transition",
        slide.transition.speed === undefined ? {} : { spd: slide.transition.speed },
        [el(`p:${slide.transition.kind}`)]
      )
    ]
  const xml = el("p:sld", Theme.xmlns, [
    el("p:cSld", {}, [...background, Theme.shapeTree(Arr.map(shapeMakers, (make, index) => make(index + 2)))]),
    el("p:clrMapOvr", {}, [el("a:masterClrMapping")]),
    ...transition,
    ...(timingXml === undefined ? [] : [timingXml])
  ])
  const withSlide = Opc.relate(addSlidePart(nextPkg, presentation.main, path, xml), path, "slideLayout", layout.path)
  return slide.notes === undefined ? withSlide : attachNotesPart(withSlide, path, slide.notes)
}

const defaultTextPadding: Sides = { top: 0.05, right: 0.1, bottom: 0.05, left: 0.1 }

const emuPerInch = 914_400

interface Box {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}

type WrittenParagraph = ReturnType<typeof Paragraphs.writeParagraph>

/** Paragraphs to measure, or an error naming the first font that cannot be measured. */
const fitParagraphs = (
  written: ReadonlyArray<WrittenParagraph>,
  context: TextStyles.TextContext,
  fonts: Fit.Fonts
): ReadonlyArray<Fit.FitParagraph> =>
  Arr.map(written, (paragraph) => {
    const fitted = Fit.fitParagraph(paragraph, context, fonts)
    if (Predicate.isTagged(fitted, "MissingFont")) throw unsupported(missingFontMessage(fitted as Fit.MissingFont))
    return fitted
  })

/** The room inside a box's insets, in points. */
const textArea = (box: Box, insets: Sides, wrap: boolean): Fit.FitBox => ({
  width: Math.max(0, box.width - insets.left - insets.right) * 72,
  height: Math.max(0, box.height - insets.top - insets.bottom) * 72,
  wrap
})

/** `a:normAutofit` with the scale and line spacing reduction PowerPoint would apply. */
const normAutofit = (
  fit: { readonly fontScale: number; readonly lineSpacingReduction: number } | undefined
): Xml.Element =>
  el("a:normAutofit", {
    ...(fit === undefined || fit.fontScale === 1 ? {} : { fontScale: String(Math.round(fit.fontScale * 100_000)) }),
    ...(fit === undefined || fit.lineSpacingReduction === 0
      ? {}
      : { lnSpcReduction: String(Math.round(fit.lineSpacingReduction * 100_000)) })
  })

/** What PowerPoint leaves over in a box it sizes to its text, in inches. */
const resizedRoom = 893 / emuPerInch

/**
 * Fits text to its box as PowerPoint would on its next edit: `shrink` scales the
 * text down, `resize` sets the box to the text's size. Sizes are in inches.
 */
const autofitText = (
  mode: "shrink" | "resize" | undefined,
  paragraphs: ReadonlyArray<Fit.FitParagraph>,
  box: Box,
  insets: Sides,
  wrap: boolean
): { readonly box: Box; readonly bodyChildren: ReadonlyArray<Xml.Element> } => {
  if (mode === undefined) return { box, bodyChildren: [] }
  const area = textArea(box, insets, wrap)
  if (mode === "shrink") return { box, bodyChildren: [normAutofit(Fit.shrinkToFit(paragraphs, area))] }
  const measured = Fit.measure(paragraphs, area, 1, 0)
  return {
    box: {
      ...box,
      height: measured.height / 72 + insets.top + insets.bottom + resizedRoom,
      width: wrap ? box.width : measured.width / 72 + insets.left + insets.right
    },
    bodyChildren: [el("a:spAutoFit")]
  }
}

/**
 * Fits a placeholder's text the way its layout asks: a layout that shrinks text
 * gets the scale written on the slide, and one that resizes its shape gets the
 * slide's own transform. Placeholders without known bounds are left alone.
 */
const placeholderFit = (
  context: TextStyles.TextContext | undefined,
  box: PlaceholderBox | undefined,
  written: ReadonlyArray<WrittenParagraph>,
  fonts: Fit.Fonts
): { readonly properties: ReadonlyArray<Xml.Element>; readonly bodyChildren: ReadonlyArray<Xml.Element> } => {
  const mode = context?.body.autofit
  if (context === undefined || box === undefined || (mode !== "shrink" && mode !== "resize")) {
    return { properties: [], bodyChildren: [] }
  }
  // Text in a font that cannot be measured is left to PowerPoint to fit when it is edited
  const fitted = Arr.map(written, (paragraph) => Fit.fitParagraph(paragraph, context, fonts))
  if (Arr.some(fitted, (paragraph) => Predicate.isTagged(paragraph, "MissingFont"))) {
    return { properties: [], bodyChildren: [] }
  }
  const paragraphs = fitted as ReadonlyArray<Fit.FitParagraph>
  const body = context.body
  const insets: Sides = {
    left: (body.insetLeft ?? 91_440) / emuPerInch,
    right: (body.insetRight ?? 91_440) / emuPerInch,
    top: (body.insetTop ?? 45_720) / emuPerInch,
    bottom: (body.insetBottom ?? 45_720) / emuPerInch
  }
  const wrap = body.wrap !== false
  if (mode === "resize") {
    return { properties: [Theme.transform(autofitText(mode, paragraphs, box, insets, wrap).box)], bodyChildren: [] }
  }
  // Text that fits keeps the layout's own autofit
  const fit = Fit.shrinkToFit(paragraphs, textArea(box, insets, wrap))
  return { properties: [], bodyChildren: fit === undefined ? [] : [normAutofit(fit)] }
}

const insetAttributes = (padding: number | Padding | undefined): { readonly [name: string]: string } => {
  if (padding === undefined) return {}
  const sides = typeof padding === "number"
    ? { top: padding, right: padding, bottom: padding, left: padding }
    : padding
  const out: Record<string, string> = {}
  for (const [side, name] of [["left", "lIns"], ["top", "tIns"], ["right", "rIns"], ["bottom", "bIns"]] as const) {
    const value = sides[side]
    if (value === undefined) continue
    if (!(value >= 0 && isSafeInches(value))) {
      throw unsupported(`Padding must be a finite number of inches, at least 0, got ${value}`)
    }
    out[name] = Theme.emu(value)
  }
  return out
}

const shape = (
  id: number,
  name: string,
  locks: Xml.Element,
  placeholder: ReadonlyArray<Xml.Element>,
  properties: ReadonlyArray<Xml.Element>,
  paragraphs: ReadonlyArray<Xml.Element>,
  bodyAttributes: { readonly [name: string]: string } = {},
  cNvPrChildren: ReadonlyArray<Xml.Element> = [],
  exactName?: string,
  bodyChildren: ReadonlyArray<Xml.Element> = []
): Xml.Element =>
  el("p:sp", {}, [
    el("p:nvSpPr", {}, [
      el("p:cNvPr", { id: String(id), name: exactName ?? `${Str.capitalize(name)} ${id - 1}` }, cNvPrChildren),
      locks,
      el("p:nvPr", {}, placeholder)
    ]),
    el("p:spPr", {}, properties),
    el("p:txBody", {}, [
      el("a:bodyPr", bodyAttributes, bodyChildren),
      el("a:lstStyle"),
      ...(paragraphs.length === 0 ? [el("a:p")] : paragraphs)
    ])
  ])

// -- bytes ------------------------------------------------------------------

/**
 * Marks a presentation (such as one opened from a `.potx` template) as a standard
 * `.pptx` presentation by updating its main content type.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const asPresentation = (self: Presentation): Presentation =>
  withPackage(self, Opc.setContentType(self.package, self.main, slideType("presentation.main")))

/**
 * Reads a PowerPoint presentation.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode: (bytes: Uint8Array) => Effect.Effect<Presentation, OfficeError> = Effect.fn(
  "Pptx.decode"
)(
  function*(bytes: Uint8Array) {
    const presentation = yield* openFile("Presentation", bytes, {
      root: "p:presentation",
      xmlns: "xmlns:p",
      namespace: Theme.presentation
    })
    const masters = Opc.related(presentation.package, presentation.main, "slideMaster")
    const layoutPaths = Arr.flatMap(masters, (path) => Opc.related(presentation.package, path, "slideLayout"))
    const core = corePropsPath(presentation.package)
    let pkg = yield* Opc.parseParts(presentation.package, [
      ...textParts(presentation),
      ...layoutPaths,
      ...(core === undefined ? [] : [core])
    ])
    const allMasters = new Set<string>([
      ...masters,
      ...Arr.flatMap(layoutPaths, (layoutPath) => Opc.related(pkg, layoutPath, "slideMaster"))
    ])
    for (const masterPath of allMasters) {
      // The theme names the fonts that text is measured in
      for (const path of [masterPath, ...Opc.related(pkg, masterPath, "theme")]) {
        if (!pkg.parts.has(path)) continue
        pkg = yield* Opc.parseParts(pkg, [path]).pipe(Effect.orElseSucceed(() => pkg))
      }
    }
    // A chart that cannot be read is left as it is, and not listed by `charts`
    const chartPaths = Arr.flatMap(
      Opc.related(pkg, presentation.main, "slide"),
      (slide) => Opc.related(pkg, slide, "chart")
    )
    for (const chartPath of chartPaths) {
      if (!pkg.parts.has(chartPath)) continue
      const before = pkg
      pkg = yield* Opc.parseParts(pkg, [chartPath]).pipe(Effect.orElseSucceed(() => before))
    }
    return make(pkg, presentation.main)
  }
)

/** Shows the current time in the date fields of slides that show nothing yet. */
const stampDates = (self: Presentation, now: DateTime.Zoned): Opc.Package => {
  const { day, hour, minute, month, second, year } = DateTime.toParts(now)
  // Days since the end of 1899, as spreadsheets count them
  const serial = DateTime.toEpochMillis(DateTime.makeUnsafe({ year, month, day, hour, minute, second })) / 86_400_000 +
    25_569
  const visit = (node: Xml.Element): Xml.Element => {
    if (node.name !== "a:fld") return mapChildren(node, visit)
    const format = dateFormatOf.get(node.attributes.type ?? "")
    return format === undefined || ownText(child(node, "a:t")) !== ""
      ? node
      : setFieldText(node, formatNumber(serial, format))
  }
  return Arr.reduce(Opc.related(self.package, self.main, "slide"), self.package, (pkg, path) => {
    const xml = Opc.getXml(pkg, path)
    return xml === undefined ? pkg : Opc.setXml(pkg, path, visit(xml))
  })
}

const dateFormatOf: ReadonlyMap<string, string> = new Map(
  Arr.map(Record.toEntries(Paragraphs.dateFormats), ([format, type]) => [type, format])
)

/**
 * Writes a PowerPoint presentation.
 *
 * **Details**
 *
 * Dates made by `date` show the current time, in the time zone of
 * `DateTime.CurrentTimeZone` when it is provided and otherwise the system's.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode: (self: Presentation) => Effect.Effect<Uint8Array, OfficeError> = Effect.fnUntraced(
  function*(self: Presentation) {
    const now = yield* DateTime.now
    const zone = yield* Effect.serviceOption(DateTime.CurrentTimeZone)
    return yield* Opc.encode(stampDates(self, DateTime.setZone(now, Option.getOrElse(zone, DateTime.zoneMakeLocal))))
  }
)
