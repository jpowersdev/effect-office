/**
 * Rich text for the PDF writer: runs of text, each in its own font, size, color and
 * decoration, broken into lines and written as content-stream operations. Paragraphs, list
 * items, table cells and drawn text all lay out through here, so what is measured is what
 * the page shows.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import { breakPoints, breakRanges, type LineRange } from "./lineBreak.ts"
import { type Face, type Features, measureLine, showLine } from "./pdfFonts.ts"

/** How one run of text looks, with its font already chosen. `F` names the font for the writer. */
export interface RunStyle<F> {
  readonly font: F
  readonly face: Face
  /** The size glyphs are drawn at, in points (smaller for superscript and subscript). */
  readonly size: number
  /** The size the line height is worked out from. */
  readonly lineSize: number
  /** How far the baseline is raised, in points (negative lowers it). */
  readonly rise: number
  readonly color: string
  readonly underline: boolean
  readonly strike: boolean
  readonly highlight: string | undefined
  readonly characterSpacing: number
  readonly features: Features | undefined
  readonly link: string | undefined
}

export interface Run<F> {
  readonly text: string
  readonly style: RunStyle<F>
}

/** Part of a line in one style, placed along the line. */
export interface Piece<F> {
  readonly text: string
  readonly style: RunStyle<F>
  /** From the start of the line, in points. */
  readonly x: number
  readonly width: number
}

export interface Line<F> {
  readonly pieces: ReadonlyArray<Piece<F>>
  readonly width: number
  /** The height of the line box. */
  readonly height: number
  /** From the top of the line box down to the baseline. */
  readonly baseline: number
  /** Where the line starts, from the left edge of the text (an indent). */
  readonly indent: number
  /** Extra space after each space, in points, when the line is justified. */
  readonly wordSpacing: number
  /** Whether the line ends a paragraph, at a newline or the end of the text. */
  readonly last: boolean
  /** The characters of the runs the line shows, from `start` to `end` (code points). */
  readonly start: number
  readonly end: number
}

export interface Laid<F> {
  readonly lines: ReadonlyArray<Line<F>>
  readonly width: number
  readonly height: number
}

export interface LayoutOptions<F> {
  /** Wrap to this width; unbounded when left out. */
  readonly width?: number | undefined
  /** Indent of the first line, in points. */
  readonly indent?: number | undefined
  /** The line height as a multiple of the largest size on the line. */
  readonly lineHeight: number
  readonly align?: "left" | "center" | "right" | "justify" | undefined
  /** The style of an empty text's single line. */
  readonly empty: RunStyle<F>
  /** False when the text carries on elsewhere, so its last line is justified like the others. */
  readonly endsParagraph?: boolean | undefined
}

const invisible = new Set(["\u200b", "\u00ad"])

const isWordChar = (char: string): boolean => /[\p{L}\p{N}]/u.test(char)

/** Applies a text transform as CSS does; `previous` is the character before the text. */
export const transformText = (
  text: string,
  transform: "uppercase" | "lowercase" | "capitalize" | "none" | undefined,
  previous: string | undefined
): string => {
  switch (transform) {
    case "uppercase":
      return Str.toUpperCase(text)
    case "lowercase":
      return Str.toLowerCase(text)
    case "capitalize": {
      let before = previous
      let out = ""
      for (const char of text) {
        out += isWordChar(char) && (before === undefined || !isWordChar(before)) ? Str.toUpperCase(char) : char
        // A place to break in a word does not start another word
        if (!invisible.has(char)) before = char
      }
      return out
    }
    default:
      return text
  }
}

/** The width of `text` in a run's style. */
export const measureRun = <F>(style: RunStyle<F>, text: string, wordSpacing = 0): number =>
  text.length === 0 ? 0 : measureLine(style.face, text, style.size, {
    characterSpacing: style.characterSpacing,
    features: style.features,
    ...(wordSpacing === 0 ? {} : { wordSpacing: wordSpacing * 1000 / style.size })
  })

const ellipsisFor = <F>(style: RunStyle<F>): string => {
  const [glyph] = style.face.glyphs("\u2026")
  return glyph !== undefined && glyph.char === "\u2026" && glyph.id !== 0 ? "\u2026" : "..."
}

interface Source<F> {
  readonly chars: ReadonlyArray<string>
  readonly styles: ReadonlyArray<RunStyle<F>>
  readonly styleOf: ReadonlyArray<number>
}

const sourceOf = <F>(runs: ReadonlyArray<Run<F>>): Source<F> => {
  const chars: Array<string> = []
  const styleOf: Array<number> = []
  Arr.forEach(runs, (run, index) => {
    for (const char of Str.replace(/\r\n?/g, "\n")(run.text)) {
      chars.push(char)
      styleOf.push(index)
    }
  })
  return { chars, styles: Arr.map(runs, (run) => run.style), styleOf }
}

interface Suffix<F> {
  readonly text: string
  readonly style: RunStyle<F>
}

const appendTo = <F>(pieces: Array<{ text: string; style: RunStyle<F> }>, suffix: Suffix<F>) => {
  const last = pieces[pieces.length - 1]
  if (last !== undefined && last.style === suffix.style) last.text += suffix.text
  else pieces.push({ text: suffix.text, style: suffix.style })
}

/**
 * The visible pieces of the characters from `start` to `end`, one per run they cross; a
 * hyphen in the style of the last character when `hyphen`, then `suffix`.
 */
const piecesOf = <F>(
  source: Source<F>,
  start: number,
  end: number,
  hyphen: boolean,
  suffix?: Suffix<F>
): ReadonlyArray<{ readonly text: string; readonly style: RunStyle<F> }> => {
  const pieces: Array<{ text: string; style: RunStyle<F> }> = []
  let current: { text: string; style: RunStyle<F> } | undefined
  let currentIndex = -1
  for (let i = start; i < end; i++) {
    const char = source.chars[i]!
    const index = source.styleOf[i]!
    if (index !== currentIndex) {
      if (current !== undefined && current.text.length > 0) pieces.push(current)
      current = { text: "", style: source.styles[index]! }
      currentIndex = index
    }
    if (!invisible.has(char)) current!.text += char
  }
  if (current !== undefined && current.text.length > 0) pieces.push(current)
  if (hyphen && end > start) appendTo(pieces, { text: "-", style: source.styles[source.styleOf[end - 1]!]! })
  if (suffix !== undefined) appendTo(pieces, suffix)
  return pieces
}

const measureRange = <F>(source: Source<F>, start: number, end: number, hyphen: boolean): number =>
  Num.sumAll(Arr.map(piecesOf(source, start, end, hyphen), (piece) => measureRun(piece.style, piece.text)))

/** The spaces word spacing stretches: the glyphs the face shows as a space, as measuring and showing count them. */
const spacesIn = <F>(style: RunStyle<F>, text: string): number =>
  Arr.filter(style.face.glyphs(text, style.features), (glyph) => glyph.char === " ").length

const lineOf = <F>(
  source: Source<F>,
  range: LineRange,
  options: LayoutOptions<F>,
  indent: number,
  available: number,
  suffix?: Suffix<F>
): Line<F> => {
  const raw = piecesOf(source, range.start, range.end, range.hyphen, suffix)
  const natural = Num.sumAll(Arr.map(raw, (piece) => measureRun(piece.style, piece.text)))
  const spaceCount = Num.sumAll(Arr.map(raw, (piece) => spacesIn(piece.style, piece.text)))
  const wordSpacing = options.align === "justify" && !range.last && suffix === undefined && spaceCount > 0 &&
      Number.isFinite(available) && available > natural
    ? (available - natural) / spaceCount
    : 0
  let x = 0
  const pieces = Arr.map(raw, (piece) => {
    const width = measureRun(piece.style, piece.text, wordSpacing)
    const placed: Piece<F> = { text: piece.text, style: piece.style, x, width }
    x += width
    return placed
  })
  const sizeStyle = raw.length > 0
    ? undefined
    : range.start < source.chars.length
    ? source.styles[source.styleOf[range.start]!]
    : source.styles[source.styles.length - 1] ?? options.empty
  const lineSize = sizeStyle !== undefined
    ? sizeStyle.lineSize
    : Arr.reduce(raw, 0, (largest, piece) => Math.max(largest, piece.style.lineSize))
  return {
    pieces,
    width: x,
    height: lineSize * options.lineHeight,
    baseline: lineSize * 0.85,
    indent,
    wordSpacing,
    last: range.last,
    start: range.start,
    end: range.end
  }
}

const rangesOf = <F>(source: Source<F>, options: LayoutOptions<F>): ReadonlyArray<LineRange> => {
  const width = options.width ?? Number.POSITIVE_INFINITY
  const indent = options.indent ?? 0
  const ranges = source.chars.length === 0
    ? [{ start: 0, end: 0, hyphen: false, last: true }]
    : breakRanges(
      source.chars,
      (start, end, hyphen) => measureRange(source, start, end, hyphen),
      (line) => line === 0 ? width - indent : width
    )
  if (options.endsParagraph !== false || ranges.length === 0) return ranges
  return [...ranges.slice(0, -1), { ...ranges[ranges.length - 1]!, last: false }]
}

/** Breaks runs into lines and places each piece along its line. */
export const layoutRuns = <F>(runs: ReadonlyArray<Run<F>>, options: LayoutOptions<F>): Laid<F> => {
  const source = sourceOf(runs.length === 0 ? [{ text: "", style: options.empty }] : runs)
  const width = options.width ?? Number.POSITIVE_INFINITY
  const indent = options.indent ?? 0
  const widthOf = (line: number) => line === 0 ? width - indent : width
  const ranges = rangesOf(source, options)
  const lines = Arr.map(ranges, (range, i) => lineOf(source, range, options, i === 0 ? indent : 0, widthOf(i)))
  return {
    lines,
    width: Arr.reduce(lines, 0, (widest, line) => Math.max(widest, line.indent + line.width)),
    height: Num.sumAll(Arr.map(lines, (line) => line.height))
  }
}

/**
 * The narrowest the runs can be laid out without breaking inside a word: the widest stretch
 * between two break opportunities (trailing spaces left out), the first one after `indent`.
 */
export const minContentWidth = <F>(runs: ReadonlyArray<Run<F>>, indent = 0): number => {
  const source = sourceOf(runs)
  const { chars } = source
  let widest = 0
  let first = true
  let start = 0
  while (start <= chars.length) {
    let end = start
    while (end < chars.length && chars[end] !== "\n") end++
    const points = [start, ...breakPoints(chars, start, end), end]
    for (let i = 0; i + 1 < points.length; i++) {
      const from = points[i]!
      let to = points[i + 1]!
      const hyphen = to > from && chars[to - 1] === "\u00ad" && to < end
      while (to > from && (chars[to - 1] === " " || invisible.has(chars[to - 1]!))) to--
      const width = measureRange(source, from, to, hyphen) + (first ? indent : 0)
      first = false
      widest = Math.max(widest, width)
    }
    start = end + 1
  }
  return widest
}

/**
 * Keeps the lines that fit in `height`; with `ellipsis`, the last kept line ends in an
 * ellipsis when lines were dropped. At least one line is kept.
 */
export const fitLines = <F>(
  runs: ReadonlyArray<Run<F>>,
  laid: Laid<F>,
  options: LayoutOptions<F>,
  height: number,
  ellipsis: boolean
): Laid<F> => {
  let used = 0
  let count = 0
  for (const line of laid.lines) {
    if (count > 0 && used + line.height > height + 1e-6) break
    used += line.height
    count++
  }
  if (count >= laid.lines.length) return laid
  let lines = Arr.take(laid.lines, count)
  if (ellipsis) {
    // Lay the last line out again from its characters, shortened until the ellipsis fits
    const source = sourceOf(runs.length === 0 ? [{ text: "", style: options.empty }] : runs)
    const width = options.width ?? Number.POSITIVE_INFINITY
    const widthOf = (line: number) => line === 0 ? width - (options.indent ?? 0) : width
    const range = rangesOf(source, options)[count - 1]!
    const lastStyle = source.styles[source.styleOf[Math.max(range.start, range.end - 1)] ?? 0] ?? options.empty
    const mark = ellipsisFor(lastStyle)
    const available = widthOf(count - 1)
    let end = range.end
    const fitsWith = (e: number) =>
      measureRange(source, range.start, e, false) + measureRun(lastStyle, mark) <= available
    while (end > range.start && !fitsWith(end)) end--
    while (end > range.start && (source.chars[end - 1] === " " || invisible.has(source.chars[end - 1]!))) end--
    const shortened = lineOf(
      source,
      { start: range.start, end, hyphen: false, last: true },
      options,
      count === 1 ? options.indent ?? 0 : 0,
      available,
      { text: mark, style: lastStyle }
    )
    lines = [...Arr.take(lines, count - 1), shortened]
  }
  return {
    lines,
    width: Arr.reduce(lines, 0, (widest, line) => Math.max(widest, line.indent + line.width)),
    height: Num.sumAll(Arr.map(lines, (line) => line.height))
  }
}

/** A 2D affine matrix `[a b c d e f]`, as PDF's `cm` takes it. */
export type Matrix = readonly [number, number, number, number, number, number]

export const multiply = (m: Matrix, n: Matrix): Matrix => [
  m[0] * n[0] + m[1] * n[2],
  m[0] * n[1] + m[1] * n[3],
  m[2] * n[0] + m[3] * n[2],
  m[2] * n[1] + m[3] * n[3],
  m[4] * n[0] + m[5] * n[2] + n[4],
  m[4] * n[1] + m[5] * n[3] + n[5]
]

export const apply = (m: Matrix, x: number, y: number): readonly [number, number] => [
  m[0] * x + m[2] * y + m[4],
  m[1] * x + m[3] * y + m[5]
]

const num = (n: number) => Number.isInteger(n) ? String(n) : n.toFixed(2)
const coefficient = (n: number) => Number.isInteger(n) ? String(n) : n.toFixed(4)

/** A hex RGB color (`"C00000"`, `"#C00000"` or `"#C00"`) as PDF color operands; black if it can't be read. */
export const rgb = (hex: string): string => {
  const clean = Str.replace(/^#/, "")(hex)
  const value = clean.length === 3 ? Arr.join(Arr.map(Array.from(clean), (c) => c + c), "") : clean
  const parsed = /^[0-9a-fA-F]{6}/.test(value) ? value : "000000"
  const channel = (i: number) => (Number.parseInt(Str.slice(i, i + 2)(parsed), 16) / 255).toFixed(3)
  return `${channel(0)} ${channel(2)} ${channel(4)}`
}

const matrixText = (m: Matrix) => Arr.join(Arr.map(m, (v, i) => i < 4 ? coefficient(v) : num(v)), " ")

/** What the writer needs to show a run: its font's resource name, told of the text it shows. */
export interface Writer<F> {
  readonly fontName: (font: F) => string
}

/** A link over a piece of text, as a rectangle in the frame the line was drawn in. */
export interface TextLink {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly url: string
}

/**
 * Writes one line with its baseline starting at the origin of `frame`, a matrix from line
 * space (x along the baseline, y up) to the space the operations run in. Highlights go
 * behind the text, then the text, then underlines and strikethroughs.
 */
export const writeLine = <F>(
  line: Line<F>,
  frame: Matrix,
  writer: Writer<F>
): { readonly ops: ReadonlyArray<string>; readonly links: ReadonlyArray<TextLink> } => {
  const ops: Array<string> = []
  const links: Array<TextLink> = []
  const box = (piece: Piece<F>) => {
    const { face, size } = piece.style
    const top = (face.ascent / face.unitsPerEm) * size
    const bottom = (face.descent / face.unitsPerEm) * size
    return { x: piece.x, y: piece.style.rise + bottom, width: piece.width, height: top - bottom }
  }
  const framed = (body: string) =>
    frame[0] === 1 && frame[1] === 0 && frame[2] === 0 && frame[3] === 1 && frame[4] === 0 && frame[5] === 0
      ? `q ${body} Q`
      : `q ${matrixText(frame)} cm ${body} Q`
  for (const piece of line.pieces) {
    if (piece.style.highlight === undefined) continue
    const b = box(piece)
    ops.push(framed(`${rgb(piece.style.highlight)} rg ${num(b.x)} ${num(b.y)} ${num(b.width)} ${num(b.height)} re f`))
  }
  for (const piece of line.pieces) {
    const { style } = piece
    const name = writer.fontName(style.font)
    const at = multiply([1, 0, 0, 1, piece.x, style.rise], frame)
    const spacing = style.characterSpacing === 0 ? "" : `${num(style.characterSpacing)} Tc `
    const reset = style.characterSpacing === 0 ? "" : " 0 Tc"
    const shown = showLine(
      style.face,
      piece.text,
      style.size,
      {
        characterSpacing: style.characterSpacing,
        features: style.features,
        ...(line.wordSpacing === 0 ? {} : { wordSpacing: line.wordSpacing * 1000 / style.size })
      }
    )
    ops.push(
      `BT /${name} ${num(style.size)} Tf ${rgb(style.color)} rg ${spacing}${matrixText(at)} Tm ${shown}${reset} ET`
    )
    if (style.link !== undefined) links.push({ ...box(piece), url: style.link })
  }
  for (const piece of line.pieces) {
    const { style } = piece
    if (!style.underline && !style.strike) continue
    const thickness = Math.max(0.5, style.size / 18)
    const xHeight = style.face.xHeight > 0 ? style.face.xHeight / style.face.unitsPerEm : 0.5
    const marks: Array<number> = []
    if (style.underline) marks.push(style.rise - style.size * 0.12)
    if (style.strike) marks.push(style.rise + style.size * xHeight * 0.5)
    for (const y of marks) {
      ops.push(
        framed(
          `${rgb(style.color)} rg ${num(piece.x)} ${num(y - thickness / 2)} ${num(piece.width)} ${num(thickness)} re f`
        )
      )
    }
  }
  return { ops, links }
}

/** Where a line starts across the width, for an alignment. */
export const alignOffset = <F>(
  line: Line<F>,
  width: number,
  align: "left" | "center" | "right" | "justify" | undefined
): number =>
  align === "center"
    ? line.indent + (width - line.indent - line.width) / 2
    : align === "right"
    ? width - line.width
    : line.indent
