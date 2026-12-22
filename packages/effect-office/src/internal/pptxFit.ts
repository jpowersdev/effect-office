/**
 * Measures slide text the way PowerPoint lays it out, to shrink text that overflows its
 * shape (`a:normAutofit`) or to size a shape to its text (`a:spAutoFit`) when writing,
 * since PowerPoint only refits text when it is edited.
 *
 * Text is measured with the widths of the font it names: Arial, Times New Roman and
 * Courier New (and their metric-compatible twins) with the standard PDF fonts' widths,
 * Calibri and Cambria with those of Carlito and Caladea. Other typefaces are measured as
 * Arial. Kerning is left out, and a single line is at least 1.2 times the text's size,
 * so the measure errs on the side of more room.
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { segmentsOf } from "./lineBreak.ts"
import { standardFontData } from "./pdfFontData.ts"
import { officeFonts } from "./pptxFontData.ts"
import type { ParagraphLayout, RunInput } from "./pptxParagraph.ts"
import { type LevelStyle, resolveTypeface, type Spacing, type TextContext } from "./pptxStyle.ts"

/** Widths in ems, by character, and a single line's height in ems. */
export interface Metrics {
  readonly width: (char: string) => number
  readonly lineHeight: number
}

type Style = 0 | 1 | 2 | 3

const standardFamilies = {
  arial: { names: ["Helvetica", "Helvetica-Bold", "Helvetica-Oblique", "Helvetica-BoldOblique"], lineHeight: 1.1172 },
  times: { names: ["Times-Roman", "Times-Bold", "Times-Italic", "Times-BoldItalic"], lineHeight: 1.1074 },
  courier: { names: ["Courier", "Courier-Bold", "Courier-Oblique", "Courier-BoldOblique"], lineHeight: 1.1328 }
} as const

const aliases: { readonly [typeface: string]: "arial" | "times" | "courier" | "Calibri" | "Cambria" } = {
  arial: "arial",
  helvetica: "arial",
  "liberation sans": "arial",
  arimo: "arial",
  "times new roman": "times",
  times: "times",
  "liberation serif": "times",
  tinos: "times",
  "courier new": "courier",
  courier: "courier",
  "liberation mono": "courier",
  cousine: "courier",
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

/** Builds a measure from characters and their widths in thousandths of an em. */
const metricsOf = (chars: string, widths: ReadonlyArray<number>, lineHeight: number): Metrics => {
  const table = new Map<string, number>()
  Arr.forEach(Array.from(chars), (char, i) => {
    const width = widths[i]
    if (width !== undefined && !table.has(char)) table.set(char, width / 1000)
  })
  const space = table.get(" ") ?? 0.25
  return {
    lineHeight,
    width: (char) => {
      if (invisible.has(char)) return 0
      const known = table.get(char)
      if (known !== undefined) return known
      if (char === "\u00a0" || char === "\u202f") return space
      return isWide(codeOf(char)) ? 1 : 0.6
    }
  }
}

const cache = new Map<string, Metrics>()

/** The metrics of a typeface in a style, or Arial's for a typeface it does not know. */
export const metricsFor = (typeface: string | undefined, bold: boolean, italic: boolean): Metrics => {
  const family = aliases[Str.toLowerCase(typeface ?? "")] ?? "arial"
  const style = ((bold ? 1 : 0) + (italic ? 2 : 0)) as Style
  const key = `${family}/${style}`
  const cached = cache.get(key)
  if (cached !== undefined) return cached
  let metrics: Metrics
  if (family === "Calibri" || family === "Cambria") {
    const data = officeFonts[family]!
    const styleData = data.styles[style]
    metrics = metricsOf(data.chars, styleData.widths, styleData.lineHeight)
  } else {
    const { lineHeight, names } = standardFamilies[family]
    const data = standardFontData[names[style]]
    metrics = metricsOf(data.chars, data.widths, lineHeight)
  }
  cache.set(key, metrics)
  return metrics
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

const singleLine = (size: number, metrics: Metrics): number => size * Math.max(1.2, metrics.lineHeight)

const glyphsOf = (paragraph: FitParagraph, scale: number): ReadonlyArray<Glyph> =>
  Arr.flatMap(paragraph.runs, (run) => {
    const size = run.size * scale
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
  const emptyHeight = singleLine(paragraph.endSize * scale, paragraph.endMetrics)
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

/** A written paragraph as the measure needs it, with what it inherits filled in. */
export const fitParagraph = (
  written: {
    readonly layout: ParagraphLayout
    readonly runs: ReadonlyArray<RunInput>
    readonly inherited: LevelStyle
  },
  context: TextContext | undefined
): FitParagraph => {
  const { inherited, layout } = written
  const resolve = (typeface: string | undefined) =>
    context === undefined ? typeface : resolveTypeface(context, typeface)
  const runs = Arr.map(written.runs, (run): FitRun => ({
    text: run.text,
    size: run.size ?? inherited.size ?? 18,
    metrics: metricsFor(
      resolve(run.font ?? inherited.typeface),
      run.bold ?? inherited.bold ?? false,
      run.italic ?? inherited.italic ?? false
    ),
    characterSpacing: run.characterSpacing ?? inherited.characterSpacing ?? 0
  }))
  const first = runs[0]
  const last = runs[runs.length - 1]
  const endSize = last?.size ?? inherited.size ?? 18
  const bulletSize = (first?.size ?? endSize) * layout.bulletScale
  const bulletMetrics = metricsFor(undefined, false, false)
  return {
    runs,
    endSize,
    endMetrics: last?.metrics ?? metricsFor(resolve(inherited.typeface), false, false),
    marginLeft: layout.marginLeft / emuPerPoint,
    indent: layout.indent / emuPerPoint,
    bulletWidth: layout.bullet === undefined
      ? 0
      : Num.sumAll(Arr.map(Array.from(layout.bullet), (char) => bulletMetrics.width(char) * bulletSize)),
    lineSpacing: layout.lineSpacing,
    spaceBefore: layout.spaceBefore,
    spaceAfter: layout.spaceAfter
  }
}
