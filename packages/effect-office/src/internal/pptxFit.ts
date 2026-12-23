/**
 * Measures slide text the way PowerPoint lays it out, to shrink text that overflows its
 * shape (`a:normAutofit`) or to size a shape to its text (`a:spAutoFit`) when writing,
 * since PowerPoint only refits text when it is edited.
 *
 * Text is measured only in the font it is shown in: Arial, Times New Roman, Courier New,
 * Calibri and Cambria (and the free fonts that share their metrics) from built-in widths,
 * and any other font from a font file registered for it. A font that is neither is
 * reported as missing rather than measured as another. Kerning is left out, a single
 * line is at least 1.2 times the text's size, and shrunk text is measured at the next
 * whole point up, so the measure errs on the side of more room.
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { segmentsOf } from "./lineBreak.ts"
import { digits, officeFonts } from "./pptxFontData.ts"
import type { ParagraphLayout, RunInput } from "./pptxParagraph.ts"
import { type LevelStyle, resolveTypeface, type Spacing, type TextContext } from "./pptxStyle.ts"
import type { ParsedFont } from "./ttf.ts"

/** Widths in ems, by character, and a single line's height in ems. */
export interface Metrics {
  readonly width: (char: string) => number
  readonly lineHeight: number
}

/** A font face: its family, lower-cased, and whether it is bold and italic. */
export const faceKey = (family: string, bold: boolean, italic: boolean): string =>
  `${Str.toLowerCase(family)}/${bold ? "b" : ""}${italic ? "i" : ""}`

/** The fonts registered for measuring, by `faceKey`. */
export type Fonts = ReadonlyMap<string, Metrics>

// Free fonts with the metrics of the Office fonts measure as them
const builtIn: { readonly [family: string]: string } = {
  arial: "Arial",
  "liberation sans": "Arial",
  arimo: "Arial",
  "times new roman": "Times New Roman",
  "liberation serif": "Times New Roman",
  tinos: "Times New Roman",
  "courier new": "Courier New",
  "liberation mono": "Courier New",
  cousine: "Courier New",
  calibri: "Calibri",
  carlito: "Calibri",
  cambria: "Cambria",
  caladea: "Cambria"
}

const codeOf = (char: string): number => Option.getOrElse(Str.codePointAt(0)(char), () => 0)

const isWide = (code: number): boolean =>
  Num.between(code, { minimum: 0x1100, maximum: 0x115f }) ||
  Num.between(code, { minimum: 0x2e80, maximum: 0xa4cf }) ||
  Num.between(code, { minimum: 0xac00, maximum: 0xd7a3 }) ||
  Num.between(code, { minimum: 0xf900, maximum: 0xfaff }) ||
  Num.between(code, { minimum: 0xfe30, maximum: 0xfe4f }) ||
  Num.between(code, { minimum: 0xff00, maximum: 0xff60 }) ||
  Num.between(code, { minimum: 0xffe0, maximum: 0xffe6 }) ||
  code >= 0x20000

const invisible = new Set(["\u200b", "\u00ad", "\u2060", "\ufeff"])

/**
 * A measure from widths in ems by code point. A character the font lacks is shown in
 * another font, so it measures as a typical one: a full em when East Asian, else 0.6.
 */
const metricsOf = (widths: ReadonlyMap<number, number>, lineHeight: number): Metrics => {
  const space = widths.get(0x20) ?? 0.25
  return {
    lineHeight,
    width: (char) => {
      if (invisible.has(char)) return 0
      const code = codeOf(char)
      const known = widths.get(code)
      if (known !== undefined) return known
      if (code === 0xa0 || code === 0x202f) return space
      return isWide(code) ? 1 : 0.6
    }
  }
}

const builtInCache = new Map<string, Metrics>()

const builtInMetrics = (family: string, bold: boolean, italic: boolean): Metrics => {
  const key = faceKey(family, bold, italic)
  const cached = builtInCache.get(key)
  if (cached !== undefined) return cached
  const data = officeFonts[family]!
  const style = data.styles[(bold ? 1 : 0) + (italic ? 2 : 0)]!
  const digitValue = new Map(Arr.map(Array.from(digits), (digit, value) => [digit, value] as const))
  const decode = (at: number) => digitValue.get(style.widths[at]!)! * 64 + digitValue.get(style.widths[at + 1]!)!
  const widths = new Map<number, number>()
  let at = 0
  for (const [first, last] of data.ranges) {
    for (let code = first; code <= last; code++, at += 2) {
      widths.set(code, decode(at) / 1000)
    }
  }
  const metrics = metricsOf(widths, style.lineHeight)
  builtInCache.set(key, metrics)
  return metrics
}

/** Arial, which bullets are measured in. */
export const arial: Metrics = builtInMetrics("Arial", false, false)

/**
 * The measure of a font file. A line is as tall as Windows draws it (the OS/2 table's
 * Windows ascent and descent), or as the horizontal header says without that table.
 */
export const fontMetrics = (font: ParsedFont): Metrics => {
  const widths = new Map<number, number>()
  for (const [code, glyph] of font.cmap) {
    const advance = font.advanceWidths[glyph]
    if (advance !== undefined) widths.set(code, advance / font.unitsPerEm)
  }
  const os2 = font.tables.get("OS/2")
  const view = new DataView(font.bytes.buffer, font.bytes.byteOffset, font.bytes.byteLength)
  const lineHeight = os2 !== undefined && os2.length >= 78
    ? (view.getUint16(os2.offset + 74) + view.getUint16(os2.offset + 76)) / font.unitsPerEm
    : (font.ascent - font.descent + font.lineGap) / font.unitsPerEm
  return metricsOf(widths, lineHeight)
}

/**
 * The measure of a typeface in a style: a registered font file first, then the built-in
 * widths. Without a typeface, text measures as Arial.
 */
export const metricsFor = (
  fonts: Fonts,
  typeface: string | undefined,
  bold: boolean,
  italic: boolean
): Metrics | undefined => {
  if (typeface === undefined) return builtInMetrics("Arial", bold, italic)
  const registered = fonts.get(faceKey(typeface, bold, italic))
  if (registered !== undefined) return registered
  const family = builtIn[Str.toLowerCase(typeface)]
  return family === undefined ? undefined : builtInMetrics(family, bold, italic)
}

/** A run of text with what it is measured in. Sizes and spacing are in points. */
export interface FitRun {
  readonly text: string
  readonly size: number
  readonly metrics: Metrics
  readonly characterSpacing: number
}

/** A paragraph to measure. Lengths are in points. */
export interface FitParagraph {
  readonly runs: ReadonlyArray<FitRun>
  /** The size of an empty paragraph's line. */
  readonly endSize: number
  readonly endMetrics: Metrics
  readonly marginLeft: number
  readonly indent: number
  /** The bullet's width at the paragraph's size, in points. */
  readonly bulletWidth: number
  readonly lineSpacing: Spacing | undefined
  readonly spaceBefore: Spacing | undefined
  readonly spaceAfter: Spacing | undefined
}

/** The room text has, in points: inside the insets. */
export interface FitBox {
  readonly width: number
  readonly height: number
  readonly wrap: boolean
}

interface Glyph {
  readonly char: string
  readonly width: number
  readonly height: number
}

interface Line {
  readonly width: number
  readonly height: number
}

/** A size shrunk by `scale`, rounded up to a whole point as shrunk text can be shown at. */
const scaled = (size: number, scale: number): number => scale === 1 ? size : Math.ceil(size * scale - 1e-9)

const singleLine = (size: number, metrics: Metrics): number => size * Math.max(1.2, metrics.lineHeight)

const glyphsOf = (paragraph: FitParagraph, scale: number): ReadonlyArray<Glyph> =>
  Arr.flatMap(paragraph.runs, (run) => {
    const size = scaled(run.size, scale)
    const height = singleLine(size, run.metrics)
    return Arr.map(Array.from(run.text), (char) => ({
      char,
      width: run.metrics.width(char) * size + run.characterSpacing,
      height
    }))
  })

const widthOf = (glyphs: ReadonlyArray<Glyph>): number => Num.sumAll(Arr.map(glyphs, (glyph) => glyph.width))

const trimmedWidth = (glyphs: ReadonlyArray<Glyph>): number => {
  let end = glyphs.length
  while (end > 0 && glyphs[end - 1]!.char === " ") end--
  return widthOf(Arr.take(glyphs, end))
}

/** Breaks a paragraph into lines, given the width of its first line and of the rest. */
const linesOf = (
  paragraph: FitParagraph,
  scale: number,
  firstWidth: number,
  restWidth: number,
  wrap: boolean
): ReadonlyArray<Line> => {
  const emptyHeight = singleLine(scaled(paragraph.endSize, scale), paragraph.endMetrics)
  const glyphs = glyphsOf(paragraph, scale)
  const lines: Array<Line> = []
  let current: Array<Glyph> = []
  const push = () => {
    lines.push({
      width: trimmedWidth(current),
      height: Arr.reduce(
        current,
        current.length === 0 ? emptyHeight : 0,
        (tallest, glyph) => Math.max(tallest, glyph.height)
      )
    })
    current = []
  }
  // Newlines (line breaks inside the paragraph) always end a line
  const pieces: Array<Array<Glyph>> = [[]]
  for (const glyph of glyphs) {
    if (glyph.char === "\n") pieces.push([])
    else pieces[pieces.length - 1]!.push(glyph)
  }
  Arr.forEach(pieces, (piece, pieceIndex) => {
    if (pieceIndex > 0) push()
    let offset = 0
    const segments = segmentsOf(Arr.join(Arr.map(piece, (glyph) => glyph.char), ""))
    const pending: Array<ReadonlyArray<Glyph>> = Arr.map(segments, (segment) => {
      const length = Array.from(segment).length
      const slice = piece.slice(offset, offset + length)
      offset += length
      return slice
    })
    while (pending.length > 0) {
      const segment = pending.shift()!
      const room = lines.length === 0 ? firstWidth : restWidth
      if (!wrap || widthOf(current) + trimmedWidth(segment) <= room + 0.01) {
        current.push(...segment)
        continue
      }
      if (current.length > 0) {
        push()
        pending.unshift(segment)
        continue
      }
      // A word wider than the line breaks inside it, keeping at least one character
      let fits = 1
      while (fits < segment.length && widthOf(segment.slice(0, fits + 1)) <= room + 0.01) fits++
      current.push(...segment.slice(0, fits))
      push()
      if (fits < segment.length) pending.unshift(segment.slice(fits))
    }
  })
  if (current.length > 0 || lines.length === 0 || glyphs[glyphs.length - 1]?.char === "\n") push()
  return lines
}

/** A line's height under the paragraph's line spacing, less `reduction` of it. */
const spacedLine = (line: Line, spacing: Spacing | undefined, reduction: number): number =>
  spacing?._tag === "Points"
    ? spacing.value
    : line.height * Math.max(0, (spacing?.value ?? 1) - reduction)

const spaceOf = (spacing: Spacing | undefined, line: Line | undefined): number =>
  spacing === undefined ? 0 : spacing._tag === "Points" ? spacing.value : spacing.value * (line?.height ?? 0)

/** Lays out paragraphs: the height they take and the width of their widest line, in points. */
export const measure = (
  paragraphs: ReadonlyArray<FitParagraph>,
  box: FitBox,
  scale = 1,
  reduction = 0
): { readonly height: number; readonly width: number } => {
  let height = 0
  let width = 0
  Arr.forEach(paragraphs, (paragraph, index) => {
    const textStart = paragraph.bulletWidth > 0
      ? Math.max(paragraph.marginLeft, paragraph.marginLeft + paragraph.indent + paragraph.bulletWidth * scale)
      : paragraph.marginLeft + paragraph.indent
    const lines = linesOf(
      paragraph,
      scale,
      box.width - textStart,
      box.width - paragraph.marginLeft,
      box.wrap
    )
    height += spaceOf(paragraph.spaceBefore, lines[0])
    Arr.forEach(lines, (line, i) => {
      height += spacedLine(line, paragraph.lineSpacing, reduction)
      width = Math.max(width, line.width + (i === 0 ? textStart : paragraph.marginLeft))
    })
    if (index < paragraphs.length - 1) height += spaceOf(paragraph.spaceAfter, lines[lines.length - 1])
  })
  return { height, width }
}

// The font scale and line spacing reduction PowerPoint steps through, largest text first
const steps: ReadonlyArray<readonly [number, number]> = [
  [1, 0.1],
  [1, 0.2],
  ...Arr.map([0.925, 0.85, 0.775, 0.7, 0.625, 0.55, 0.475, 0.4, 0.325, 0.25], (scale) => [scale, 0.2] as const)
]

/**
 * The font scale and line spacing reduction that fit the text in its box, or nothing
 * when it fits as it is. Text that does not fit even at a quarter of its size gets the
 * smallest step.
 */
export const shrinkToFit = (
  paragraphs: ReadonlyArray<FitParagraph>,
  box: FitBox
): { readonly fontScale: number; readonly lineSpacingReduction: number } | undefined => {
  const fits = (scale: number, reduction: number) =>
    measure(paragraphs, box, scale, reduction).height <= box.height + 0.5
  if (fits(1, 0)) return undefined
  const [fontScale, lineSpacingReduction] = Option.getOrElse(
    Arr.findFirst(steps, ([scale, reduction]) => fits(scale, reduction)),
    () => steps[steps.length - 1]!
  )
  return { fontScale, lineSpacingReduction }
}

const emuPerPoint = 12_700

/** A face the text is in that has neither built-in widths nor a registered font file. */
export interface MissingFont {
  readonly _tag: "MissingFont"
  readonly typeface: string
  readonly bold: boolean
  readonly italic: boolean
}

/**
 * A written paragraph as the measure needs it, with what it inherits filled in, or the
 * first face in it that cannot be measured.
 */
export const fitParagraph = (
  written: {
    readonly layout: ParagraphLayout
    readonly runs: ReadonlyArray<RunInput>
    readonly inherited: LevelStyle
  },
  context: TextContext | undefined,
  fonts: Fonts
): FitParagraph | MissingFont => {
  const { inherited, layout } = written
  const resolve = (typeface: string | undefined) =>
    context === undefined ? typeface : resolveTypeface(context, typeface)
  let missing: MissingFont | undefined
  const measureIn = (typeface: string | undefined, bold: boolean, italic: boolean): Metrics => {
    const metrics = metricsFor(fonts, typeface, bold, italic)
    if (metrics !== undefined) return metrics
    missing ??= { _tag: "MissingFont", typeface: typeface!, bold, italic }
    return arial
  }
  const runs = Arr.map(written.runs, (run): FitRun => ({
    text: run.text,
    size: run.size ?? inherited.size ?? 18,
    metrics: measureIn(
      resolve(run.font ?? inherited.typeface),
      run.bold ?? inherited.bold ?? false,
      run.italic ?? inherited.italic ?? false
    ),
    characterSpacing: run.characterSpacing ?? inherited.characterSpacing ?? 0
  }))
  const first = runs[0]
  const last = runs[runs.length - 1]
  const endSize = last?.size ?? inherited.size ?? 18
  const endMetrics = last?.metrics ??
    measureIn(resolve(inherited.typeface), inherited.bold ?? false, inherited.italic ?? false)
  if (missing !== undefined) return missing
  const bulletSize = (first?.size ?? endSize) * layout.bulletScale
  return {
    runs,
    endSize,
    endMetrics,
    marginLeft: layout.marginLeft / emuPerPoint,
    indent: layout.indent / emuPerPoint,
    bulletWidth: layout.bullet === undefined
      ? 0
      : Num.sumAll(Arr.map(Array.from(layout.bullet), (char) => arial.width(char) * bulletSize)),
    lineSpacing: layout.lineSpacing,
    spaceBefore: layout.spaceBefore,
    spaceAfter: layout.spaceAfter
  }
}
