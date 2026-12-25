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
import { type Bidi, bidiClass, bidiClassNamed, lineLevels, resolveBidi, visualOrder } from "./bidi.ts"
import { contextLength, middleOf, type TextOrientation, type TextRun } from "./fontShape.ts"
import { breakRanges, type LineRange } from "./lineBreak.ts"
import { lineStarts } from "./lineStarts.ts"
import { type Face, type Features, measureLine, type Pen, showLine, showVertical } from "./pdfFonts.ts"
import { hasRightToLeft } from "./pdfReadingOrder.ts"
import { invert } from "./render/geometry.ts"

/** How one run of text looks, with its font already chosen. `F` names the font for the writer. */
export interface RunStyle<F> {
  readonly font: F
  readonly face: Face
  /**
   * The first font of the list this one was chosen from. The box of the text and the lines on it go by it, so
   * that they do not jump where the font changes.
   */
  readonly mainFace: Face
  /** The same style in the font of the list that has a text; left out when there is only one font. */
  readonly inFontFor?: ((text: string) => RunStyle<F>) | undefined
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
  /** How letters stand, when lines run down the page. */
  readonly vertical: TextOrientation | undefined
  /** Whether the text is written across a vertical line, in the space of one letter. */
  readonly combined: boolean
}

export interface Run<F> {
  readonly text: string
  readonly style: RunStyle<F>
}

/** Part of a line in one style and direction, placed along the line. */
export interface Piece<F> {
  /** The text as it is read, also when it runs from right to left. */
  readonly text: string
  readonly style: RunStyle<F>
  /** How the text runs, in a line that may have text in both directions. */
  readonly run: TextRun | undefined
  /** From the start of the line, in points. */
  readonly x: number
  readonly width: number
}

export interface Line<F> {
  /** The pieces from left to right. */
  readonly pieces: ReadonlyArray<Piece<F>>
  /** The text of the line in the order it is read. */
  readonly text: string
  /** Whether the line starts on the right. */
  readonly rightToLeft: boolean
  readonly width: number
  /** The height of the line box. */
  readonly height: number
  /** From the top of the line box down to the baseline. */
  readonly baseline: number
  /** How far the line starts from the edge it starts at. */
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
  /** Which way the text runs. Left out, the first letter of each paragraph decides. */
  readonly direction?: "ltr" | "rtl" | undefined
  /** Which way a paragraph runs that began before this text, when `direction` is left out. */
  readonly starts?: "ltr" | "rtl" | undefined
  /** The style of an empty text's single line. */
  readonly empty: RunStyle<F>
  /** False when the text carries on elsewhere, so its last line is justified like the others. */
  readonly endsParagraph?: boolean | undefined
  /** Where tabs lead. Left out, a tab is a character like any other. */
  readonly tabs?: Tabs | undefined
}

/** The tab stops of a text. Places are measured from wherever the stops are. */
export interface Tabs {
  /** Where the first line starts, or the others. */
  readonly start: (isFirst: boolean) => number
  /** The stop after a place, and how the text after the tab stands at it. */
  readonly next: (x: number) => { readonly at: number; readonly align: "left" | "center" | "right" | "decimal" }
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

/** How far `text` goes along the line in a run's style. */
const measureRun = <F>(style: RunStyle<F>, text: string, run?: TextRun, wordSpacing = 0): number =>
  text.length === 0 ?
    0 :
    style.combined ?
    style.size + style.characterSpacing :
    measureLine(style.face, text, style.size, {
      characterSpacing: style.characterSpacing,
      features: style.features,
      run,
      vertical: style.vertical,
      ...(wordSpacing === 0 ? {} : { wordSpacing: wordSpacing * 1000 / style.size })
    })

const styleFor = <F>(style: RunStyle<F>, text: string): RunStyle<F> => style.inFontFor?.(text) ?? style

const ellipsisFor = <F>(last: RunStyle<F>): Suffix<F> => {
  const style = styleFor(last, "\u2026")
  return style.face.has("\u2026") ? { text: "\u2026", style } : { text: "...", style: styleFor(last, ".") }
}

interface Source<F> {
  readonly chars: ReadonlyArray<string>
  readonly styles: ReadonlyArray<RunStyle<F>>
  readonly styleOf: ReadonlyArray<number>
  /** Which way each character runs, or `undefined` when all of them run from left to right. */
  readonly bidi: Bidi | undefined
  readonly tabs: Tabs | undefined
}

const sourceOf = <F>(
  runs: ReadonlyArray<Run<F>>,
  options: Pick<LayoutOptions<F>, "direction" | "starts" | "tabs">
): Source<F> => {
  const chars: Array<string> = []
  const styleOf: Array<number> = []
  Arr.forEach(runs, (run, index) => {
    for (const char of Str.replace(/\r\n?/g, "\n")(run.text)) {
      chars.push(char)
      styleOf.push(index)
    }
  })
  return {
    chars,
    styles: Arr.map(runs, (run) => run.style),
    styleOf,
    bidi: bidiOf(chars, styleOf, runs, options),
    tabs: options.tabs
  }
}

const leftToRight = bidiClassNamed("L")

const bidiOf = <F>(
  chars: ReadonlyArray<string>,
  styleOf: ReadonlyArray<number>,
  runs: ReadonlyArray<Run<F>>,
  { direction, starts }: Pick<LayoutOptions<F>, "direction" | "starts">
): Bidi | undefined => {
  const first = direction ?? starts
  if (first !== "rtl" && !Arr.some(runs, (run) => hasRightToLeft(run.text))) return undefined
  // Letters on top of each other are read from the top, whatever their script
  const kinds = Arr.map(
    chars,
    (char, i) => char !== "\n" && runs[styleOf[i]!]!.style.vertical === "upright" ? leftToRight : bidiClass(char)
  )
  const base = (asked: "ltr" | "rtl" | undefined) => asked === undefined ? undefined : asked === "rtl" ? 1 : 0
  if (direction !== undefined || starts === undefined) return resolveBidi(kinds, chars, base(direction))
  // The first paragraph has its direction, and those after it find their own
  const newline = chars.indexOf("\n")
  const end = newline < 0 ? chars.length : newline + 1
  const [head, tail] = [
    resolveBidi(kinds.slice(0, end), chars.slice(0, end), base(starts)),
    resolveBidi(kinds.slice(end), chars.slice(end), undefined)
  ]
  return {
    kinds,
    levels: Uint8Array.from([...head.levels, ...tail.levels]),
    bases: Uint8Array.from([...head.bases, ...tail.bases])
  }
}

interface Suffix<F> {
  readonly text: string
  readonly style: RunStyle<F>
}

interface Part<F> {
  text: string
  readonly style: RunStyle<F>
  readonly level: number
  readonly run: TextRun | undefined
}

/** The characters beside a piece, within its paragraph: the letters at its ends may join them. */
const contextOf = (chars: ReadonlyArray<string>, start: number, end: number) => {
  let from = start
  while (from > 0 && start - from < contextLength && chars[from - 1] !== "\n") from--
  let to = end
  while (to < chars.length && to - end < contextLength && chars[to] !== "\n") to++
  return { before: Arr.join(chars.slice(from, start), ""), after: Arr.join(chars.slice(end, to), "") }
}

/**
 * The visible pieces of the characters from `start` to `end` in the order they are read, one
 * for each style and direction; a hyphen in the style of the last character when `hyphen`,
 * then `suffix`.
 */
const piecesOf = <F>(
  source: Source<F>,
  start: number,
  end: number,
  hyphen: boolean,
  suffix?: Suffix<F>
): ReadonlyArray<Part<F>> => {
  const { bidi, chars, styleOf, styles, tabs } = source
  const levels = bidi === undefined ? undefined : lineLevels(bidi, start, end)
  const pieces: Array<Part<F>> = []
  let from = start
  for (let i = start; i < end; i++) {
    const level = levels?.[i - start] ?? 0
    const isApart = tabs !== undefined && (chars[i] === "\t" || chars[i + 1] === "\t")
    if (!isApart && i + 1 < end && styleOf[i + 1] === styleOf[i] && (levels?.[i + 1 - start] ?? 0) === level) continue
    const text = Arr.join(Arr.filter(chars.slice(from, i + 1), (char) => !invisible.has(char)), "")
    if (text.length > 0) {
      const run = bidi === undefined ? undefined : { backward: level % 2 === 1, ...contextOf(chars, from, i + 1) }
      pieces.push({ text, style: styles[styleOf[i]!]!, level, run })
    }
    from = i + 1
  }
  const append = (text: string, style: RunStyle<F>, level: number) => {
    const last = pieces[pieces.length - 1]
    if (last !== undefined && last.style === style && last.level === level) last.text += text
    else {
      const run = bidi === undefined ? undefined : { backward: level % 2 === 1, before: "", after: "" }
      pieces.push({ text, style, level, run })
    }
  }
  if (hyphen && end > start) append("-", styleFor(styles[styleOf[end - 1]!]!, "-"), levels?.[end - 1 - start] ?? 0)
  if (suffix !== undefined) append(suffix.text, suffix.style, baseAt(source, start))
  return pieces
}

/** The level of the paragraph that a character is in: 1 when it runs from right to left. */
const baseAt = <F>({ bidi, chars }: Source<F>, index: number): number =>
  bidi === undefined || chars.length === 0 ? 0 : bidi.bases[Math.min(index, chars.length - 1)]!

const isTab = <F>(part: Part<F>): boolean => part.text === "\t"

/** The width of each part of a line that starts at a character, tabs reaching to their stops. */
const widthsOf = <F>({ tabs }: Source<F>, start: number, parts: ReadonlyArray<Part<F>>): ReadonlyArray<number> => {
  const measure = ({ run, style, text }: Part<F>): number => measureRun(style, text, run)
  if (tabs === undefined || !Arr.some(parts, isTab)) return Arr.map(parts, measure)
  let x = tabs.start(start === 0)
  return Arr.map(parts, (part, i) => {
    let width = measure(part)
    if (isTab(part)) {
      const { align, at } = tabs.next(x)
      width = at - x
      if (align !== "left") {
        for (let j = i + 1; j < parts.length; j++) {
          const other = parts[j]!
          if (isTab(other)) break
          if (align === "decimal") {
            const [whole] = Str.split(".")(other.text)
            width -= measure({ ...other, text: whole })
            if (whole !== other.text) break
          } else {
            width -= measure(other) * (align === "center" ? 0.5 : 1)
          }
        }
      }
      width = Math.max(0, width)
    }
    x += width
    return width
  })
}

const measureRange = <F>(source: Source<F>, start: number, end: number, hyphen: boolean): number =>
  Num.sumAll(widthsOf(source, start, piecesOf(source, start, end, hyphen)))

/** The spaces word spacing stretches: the glyphs the face shows as a space, as measuring and showing count them. */
const spacesIn = <F>({ run, style, text }: Part<F>): number =>
  style.combined
    ? 0
    : Arr.filter(style.face.glyphs(text, style.features, run, style.vertical), (glyph) => glyph.char === " ").length

const lineOf = <F>(
  source: Source<F>,
  range: LineRange,
  options: LayoutOptions<F>,
  indent: number,
  available: number,
  suffix?: Suffix<F>
): Line<F> => {
  const raw = piecesOf(source, range.start, range.end, range.hyphen, suffix)
  const widths = widthsOf(source, range.start, raw)
  const natural = Num.sumAll(widths)
  const spaceCount = Num.sumAll(Arr.map(raw, spacesIn))
  const hasTabs = source.tabs !== undefined && Arr.some(raw, isTab)
  const wordSpacing =
    options.align === "justify" && !hasTabs && !range.last && suffix === undefined && spaceCount > 0 &&
      Number.isFinite(available) && available > natural
      ? (available - natural) / spaceCount
      : 0
  let x = 0
  const seen = source.bidi === undefined
    ? Arr.map(raw, (_, i) => i)
    : visualOrder(Arr.map(raw, (piece) => piece.level))
  const pieces = Arr.map(seen, (i) => {
    const { run, style, text } = raw[i]!
    const width = wordSpacing === 0 ? widths[i]! : measureRun(style, text, run, wordSpacing)
    const placed: Piece<F> = { text, style, run, x, width }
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
  const height = lineSize * options.lineHeight
  return {
    pieces,
    text: Arr.join(Arr.map(raw, (piece) => piece.text), ""),
    rightToLeft: baseAt(source, range.start) === 1,
    width: x,
    height,
    // Vertical lines run down the middle of their letters
    baseline: options.empty.vertical === undefined ? lineSize * 0.85 : height / 2,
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
  const source = sourceOf(runs.length === 0 ? [{ text: "", style: options.empty }] : runs, options)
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
  const source = sourceOf(runs, {})
  const { chars } = source
  let widest = 0
  let first = true
  let start = 0
  while (start <= chars.length) {
    let end = start
    while (end < chars.length && chars[end] !== "\n") end++
    const points = [start, ...lineStarts(chars, start, end), end]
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
    const source = sourceOf(runs.length === 0 ? [{ text: "", style: options.empty }] : runs, options)
    const width = options.width ?? Number.POSITIVE_INFINITY
    const widthOf = (line: number) => line === 0 ? width - (options.indent ?? 0) : width
    const range = rangesOf(source, options)[count - 1]!
    const lastStyle = source.styles[source.styleOf[Math.max(range.start, range.end - 1)] ?? 0] ?? options.empty
    const mark = ellipsisFor(lastStyle)
    const available = widthOf(count - 1)
    let end = range.end
    const fitsWith = (e: number) =>
      measureRange(source, range.start, e, false) + measureRun(mark.style, mark.text) <= available
    while (end > range.start && !fitsWith(end)) end--
    while (end > range.start && (source.chars[end - 1] === " " || invisible.has(source.chars[end - 1]!))) end--
    const shortened = lineOf(
      source,
      { start: range.start, end, hyphen: false, last: true },
      options,
      count === 1 ? options.indent ?? 0 : 0,
      available,
      mark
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

const isIdentity = ([a, b, c, d, e, f]: Matrix) => a === 1 && b === 0 && c === 0 && d === 1 && e === 0 && f === 0

const matrixText = (m: Matrix) => Arr.join(Arr.map(m, (v, i) => i < 4 ? coefficient(v) : num(v)), " ")

/** What the writer needs to show a run: its font's resource name, told of the text it shows. */
export interface Writer<F> {
  /**
   * The name of the font, in its form for vertical text with `goesDown`, or of one of those made
   * for its glyphs in color with `colored`.
   */
  readonly fontName: (font: F, goesDown: boolean, colored?: number) => string
  /** How opaque the text is, from 0 to 1. */
  readonly opacity: number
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
 * behind the text, then the text, then underlines and strikethroughs. A vertical line is
 * written the same way turned a quarter to the right, and its frame does the turning. `ctm`
 * leads from the space of the operations to the page.
 */
export const writeLine = <F>(
  line: Line<F>,
  frame: Matrix,
  writer: Writer<F>,
  ctm: Matrix
): { readonly ops: ReadonlyArray<string>; readonly links: ReadonlyArray<TextLink> } => {
  const ops: Array<string> = []
  const links: Array<TextLink> = []
  const box = (piece: Piece<F>) => {
    const { mainFace: face, size, vertical } = piece.style
    const middle = vertical === undefined ? 0 : middleOf(face)
    const top = ((face.ascent - middle) / face.unitsPerEm) * size
    const bottom = ((face.descent - middle) / face.unitsPerEm) * size
    return { x: piece.x, y: piece.style.rise + bottom, width: piece.width, height: top - bottom }
  }
  const framed = (body: string) =>
    isIdentity(frame)
      ? `q ${body} Q`
      : `q ${matrixText(frame)} cm ${body} Q`
  for (const piece of line.pieces) {
    if (piece.style.highlight === undefined) continue
    const b = box(piece)
    ops.push(framed(`${rgb(piece.style.highlight)} rg ${num(b.x)} ${num(b.y)} ${num(b.width)} ${num(b.height)} re f`))
  }
  for (const piece of line.pieces) {
    const { style } = piece
    if (style.link !== undefined) links.push({ ...box(piece), url: style.link })
    if (style.vertical !== undefined) {
      ops.push(writeVertical(piece, line.wordSpacing, frame, writer, ctm))
      continue
    }
    const at = multiply([1, 0, 0, 1, piece.x, style.rise], frame)
    const { hasColored, pen } = penOf(style, writer)
    const shown = showLine(
      style.face,
      piece.text,
      style.size,
      pen,
      {
        characterSpacing: style.characterSpacing,
        features: style.features,
        run: piece.run,
        ...(line.wordSpacing === 0 ? {} : { wordSpacing: line.wordSpacing * 1000 / style.size })
      }
    )
    ops.push(textOf(style.color, [[at, shown]], hasColored(), ctm))
  }
  for (const piece of line.pieces) {
    const { style } = piece
    if (!style.underline && !style.strike) continue
    const thickness = Math.max(0.5, style.size / 18)
    const { mainFace } = style
    const xHeight = mainFace.xHeight > 0 ? mainFace.xHeight / mainFace.unitsPerEm : 0.5
    const marks: Array<number> = []
    if (style.vertical === undefined) {
      if (style.underline) marks.push(style.rise - style.size * 0.12)
      if (style.strike) marks.push(style.rise + style.size * xHeight * 0.5)
    } else {
      // On the right of the letters, or under them where the whole line lies on its side
      const under = 0 - middleOf(mainFace) / mainFace.unitsPerEm - 0.12
      if (style.underline) marks.push(style.rise + style.size * (style.vertical === "sideways" ? under : 0.56))
      if (style.strike) marks.push(style.rise)
    }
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

/** Picks the fonts of a run, and knows whether one was for glyphs in color. */
const penOf = <F>({ color, font, size }: RunStyle<F>, writer: Writer<F>) => {
  let some = false
  const pen: Pen = {
    color,
    opacity: writer.opacity,
    pick: (colored) => {
      some ||= colored !== undefined
      return `/${writer.fontName(font, false, colored)} ${num(size)} Tf`
    }
  }
  return { pen, hasColored: () => some }
}

/**
 * Writes text, each part at its place. Preview and Safari move the masks of a glyph in color a second time when the
 * space around the text is not that of the page, so such text goes in the space of the page.
 */
const textOf = (
  color: string,
  parts: ReadonlyArray<readonly [at: Matrix, shown: string]>,
  hasColored: boolean,
  ctm: Matrix
): string => {
  const back = hasColored && !isIdentity(ctm) ? invert(ctm) : undefined
  const shown = Arr.map(
    parts,
    ([at, text]) => `${matrixText(back === undefined ? at : multiply(at, ctm))} Tm ${text}`
  )
  const text = `BT ${rgb(color)} rg ${Arr.join(shown, " ")} ET`
  return back === undefined ? text : `q ${matrixText(back)} cm ${text} Q`
}

/** Writes a piece of a vertical line, in parts that stand upright and parts that lie on their side. */
const writeVertical = <F>(
  piece: Piece<F>,
  wordSpacing: number,
  frame: Matrix,
  writer: Writer<F>,
  ctm: Matrix
): string => {
  const { run, style, text, x } = piece
  const { face, features, rise, size } = style
  const parts: Array<readonly [Matrix, string]> = []
  const { hasColored, pen } = penOf(style, writer)
  const show = (at: Matrix, shown: string) => parts.push([multiply(at, frame), shown])
  if (style.combined) {
    const width = measureLine(face, text, size, { features })
    const scale = width > size ? size / width : 1
    const down = x + size / 2 + middleOf(face) / face.unitsPerEm * size
    show([0, scale, -1, 0, down, rise - width * scale / 2], showLine(face, text, size, pen, { features }))
  } else {
    const spacing = {
      characterSpacing: style.characterSpacing,
      features,
      run,
      vertical: style.vertical,
      ...(wordSpacing === 0 ? {} : { wordSpacing: wordSpacing * 1000 / size })
    }
    for (const part of showVertical(face, text, size, pen, spacing)) {
      show(
        part.upright ? [0, 1, -1, 0, x + part.x, rise + part.y] : [1, 0, 0, 1, x + part.x, rise + part.y],
        part.goesDown ? `/${writer.fontName(style.font, true)} ${num(size)} Tf ${part.shown}` : part.shown
      )
    }
  }
  return textOf(style.color, parts, hasColored(), ctm)
}

/**
 * How far the left end of a line is from the left edge of the text, for an alignment. Left
 * out or justified, a line goes to the side it is read from.
 */
export const alignOffset = <F>(
  line: Line<F>,
  width: number,
  align: "left" | "center" | "right" | "justify" | undefined
): number => {
  const left = line.rightToLeft ? 0 : line.indent
  const free = width - line.indent - line.width
  if (align === "center") return left + free / 2
  if (align === "left") return left
  if (align === "right" || line.rightToLeft) return left + free
  return left
}
