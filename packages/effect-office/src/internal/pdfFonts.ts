/**
 * Fonts as the PDF writer sees them: the standard 14 fonts (Adobe's metrics, WinAnsi or the
 * font's own encoding) and embedded TrueType/OpenType fonts (glyph ids through Identity-H).
 * Both measure text, kern it, and write it as a `TJ` operation the same way, so what the
 * layout measured is what the page shows.
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { type StandardFontData, standardFontData, winAnsiEncoding } from "./pdfFontData.ts"
import type { ParsedFont } from "./ttf.ts"

/** The PostScript names of the standard 14 fonts. */
export type StandardFontName = keyof typeof standardFontData

/** One glyph of a line of text. */
export interface Glyph {
  readonly char: string
  readonly id: number
  readonly width: number
}

/** A font the writer can measure and show text in. Metrics are in font units. */
export interface Face {
  readonly unitsPerEm: number
  readonly ascent: number
  readonly descent: number
  readonly lineGap: number
  readonly capHeight: number
  readonly xHeight: number
  readonly glyphs: (text: string) => ReadonlyArray<Glyph>
  readonly kern: (left: Glyph, right: Glyph) => number
  /** The glyph as a `TJ` string operand: a literal string body or hex digits. */
  readonly encode: (glyph: Glyph) => string
  readonly hex: boolean
}

// Characters that only guide line breaking and joining; they never show.
const invisible = /[\u200b\u00ad\u2060\ufeff]/g

/** Removes break hints (zero-width space, soft hyphen, word joiner) from text that will be shown. */
export const visibleText = (text: string): string => Str.replace(invisible, "")(text)

const codeOf = (char: string): number => Option.getOrElse(Str.codePointAt(0)(char), () => 0)

const escapeByte = (byte: number): string =>
  byte === 0x5c || byte === 0x28 || byte === 0x29
    ? `\\${String.fromCharCode(byte)}`
    : !Num.between(byte, { minimum: 32, maximum: 126 })
    ? `\\${Str.padStart(3, "0")(byte.toString(8))}`
    : String.fromCharCode(byte)

let winAnsiCodes: ReadonlyMap<string, number> | undefined

const winAnsiCode = (char: string): number | undefined => {
  if (winAnsiCodes === undefined) {
    const codes = new Map<string, number>()
    Arr.forEach(Array.from(winAnsiEncoding), (c, code) => {
      if (c !== "\u0000" && !codes.has(c)) codes.set(c, code)
    })
    // The table also has a bullet at every unused code, the first of them before its own
    codes.set("\u2022", 0x95)
    winAnsiCodes = codes
  }
  return winAnsiCodes.get(char)
}

const decodeKerning = (data: StandardFontData): ReadonlyMap<number, number> => {
  const pairs = new Map<number, number>()
  for (let i = 0; i + 1 < data.kerning.length; i += 2) {
    const amount = data.kerning[i] as number
    let pair = 0
    for (const delta of data.kerning[i + 1] as ReadonlyArray<number>) {
      pair += delta
      pairs.set(pair, amount)
    }
  }
  return pairs
}

const makeStandardFace = (name: StandardFontName): Face => {
  const data: StandardFontData = standardFontData[name]
  const chars = Array.from(data.chars)
  const indexOf = new Map(Arr.map(chars, (c, i) => [c, i] as const))
  const ownEncoding = data.codes !== undefined
  // Shown in place of a character the font cannot show
  const fallback = indexOf.get(ownEncoding ? " " : "?") ?? 0
  const pairs = decodeKerning(data)
  const glyphOf = (char: string): Glyph => {
    const mapped = char === "\u00a0" || char === "\u202f" ? " " : char
    const index = indexOf.get(mapped)
    const encodable = index !== undefined && (ownEncoding || winAnsiCode(mapped) !== undefined)
    const id = encodable ? index : fallback
    return { char: encodable ? mapped : chars[fallback]!, id, width: data.widths[id] ?? 0 }
  }
  return {
    unitsPerEm: 1000,
    ascent: data.ascender === 0 ? data.bbox[3] : data.ascender,
    descent: data.descender === 0 ? data.bbox[1] : data.descender,
    lineGap: Math.max(0, data.bbox[3] - data.bbox[1] - (data.ascender - data.descender)),
    capHeight: data.capHeight === 0 ? data.bbox[3] : data.capHeight,
    xHeight: data.xHeight,
    glyphs: (text) => Arr.map(Array.from(visibleText(text)), glyphOf),
    kern: (left, right) => pairs.get(left.id * chars.length + right.id) ?? 0,
    encode: (glyph) => escapeByte(ownEncoding ? data.codes![glyph.id]! : winAnsiCode(glyph.char) ?? 0x3f),
    hex: false
  }
}

const standardFaces = new Map<StandardFontName, Face>()

/** The face of a standard font. */
const builtinEncodings = new Map<StandardFontName, ReadonlyMap<number, string>>()

/** The character each code stands for in a font with its own encoding (Symbol, ZapfDingbats). */
export const builtinEncoding = (name: StandardFontName): ReadonlyMap<number, string> => {
  const cached = builtinEncodings.get(name)
  if (cached !== undefined) return cached
  const data: StandardFontData = standardFontData[name]
  const chars = Array.from(data.chars)
  const table = new Map<number, string>()
  Arr.forEach(data.codes ?? [], (code, i) => {
    const char = chars[i]
    if (code >= 0 && code < 256 && char !== undefined && !table.has(code)) table.set(code, char)
  })
  builtinEncodings.set(name, table)
  return table
}

export const standardFace = (name: StandardFontName): Face => {
  const cached = standardFaces.get(name)
  if (cached !== undefined) return cached
  const face = makeStandardFace(name)
  standardFaces.set(name, face)
  return face
}

const hex4 = (n: number): string => Str.toUpperCase(Str.padStart(4, "0")(n.toString(16)))

const parsedFaces = new WeakMap<ParsedFont, Face>()

/** The face of an embedded font; `onGlyph` hears of each glyph shown, for subsetting. */
export const parsedFace = (font: ParsedFont): Face => {
  const cached = parsedFaces.get(font)
  if (cached !== undefined) return cached
  const space = font.cmap.get(0x20) ?? 0
  const glyphOf = (char: string): Glyph => {
    const code = codeOf(char)
    const id = font.cmap.get(code) ?? (code === 0xa0 || code === 0x202f ? space : 0)
    return {
      char,
      id,
      width: font.advanceWidths[id] ?? font.advanceWidths[0] ?? Math.round(font.unitsPerEm * 0.5)
    }
  }
  const face: Face = {
    unitsPerEm: font.unitsPerEm,
    ascent: font.ascent,
    descent: font.descent,
    lineGap: font.lineGap,
    capHeight: font.capHeight,
    xHeight: font.xHeight,
    glyphs: (text) => Arr.map(Array.from(visibleText(text)), glyphOf),
    kern: (left, right) => font.kerning(left.id, right.id),
    encode: (glyph) => hex4(glyph.id),
    hex: true
  }
  parsedFaces.set(font, face)
  return face
}

/** Options shared by measuring and showing text. */
export interface TextSpacing {
  readonly kerning?: boolean | undefined
  /** Extra space after each character, in points (`Tc`). */
  readonly characterSpacing?: number | undefined
  /**
   * Extra space after each space character, in thousandths of the font size. `Tw` only
   * works for one-byte fonts, so showing text writes it as a `TJ` adjustment instead.
   */
  readonly wordSpacing?: number | undefined
}

const spaces = (glyphs: ReadonlyArray<Glyph>): number => Arr.filter(glyphs, (glyph) => glyph.char === " ").length

/** The advance of each glyph in font units, kerning included. */
const advances = (face: Face, glyphs: ReadonlyArray<Glyph>, kerning: boolean): ReadonlyArray<number> =>
  Arr.map(glyphs, (glyph, i) => {
    const next = glyphs[i + 1]
    return glyph.width + (kerning && next !== undefined ? face.kern(glyph, next) : 0)
  })

/** The width of one line of text, in points. */
export const measureLine = (face: Face, text: string, size: number, spacing?: TextSpacing): number => {
  const glyphs = face.glyphs(text)
  const units = Num.sumAll(advances(face, glyphs, spacing?.kerning !== false))
  return (units / face.unitsPerEm) * size + glyphs.length * (spacing?.characterSpacing ?? 0) +
    (spacing?.wordSpacing === undefined ? 0 : spaces(glyphs) * spacing.wordSpacing * size / 1000)
}

/** The glyphs of a line, for subsetting an embedded font. */
export const glyphsOf = (face: Face, text: string): ReadonlyArray<Glyph> => face.glyphs(text)

/** The operand of a `TJ` operation that shows the line, kerned. */
export const showOperand = (face: Face, text: string, spacing?: TextSpacing): string => {
  const glyphs = face.glyphs(text)
  const kerning = spacing?.kerning !== false
  const parts: Array<string> = []
  let run = ""
  Arr.forEach(glyphs, (glyph, i) => {
    run += face.encode(glyph)
    const next = glyphs[i + 1]
    const kern = kerning && next !== undefined ? face.kern(glyph, next) : 0
    // TJ moves left by the amount, in thousandths of a text space unit
    const adjustment = (-kern * 1000) / face.unitsPerEm -
      (glyph.char === " " ? spacing?.wordSpacing ?? 0 : 0)
    if (adjustment !== 0) {
      parts.push(face.hex ? `<${run}>` : `(${run})`)
      parts.push(String(Num.round(adjustment, 3)))
      run = ""
    }
  })
  if (run.length > 0 || parts.length === 0) parts.push(face.hex ? `<${run}>` : `(${run})`)
  return `[${Arr.join(parts, " ")}]`
}
