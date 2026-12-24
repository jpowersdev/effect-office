/**
 * Fonts as the PDF writer sees them: the standard 14 fonts (Adobe's metrics, WinAnsi or the
 * font's own encoding) and embedded TrueType/OpenType fonts (glyph ids through Identity-H).
 * Both measure text, kern it, and write it as a `TJ` operation the same way, so what the
 * layout measured is what the page shows.
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Record from "effect/Record"
import * as Str from "effect/String"
import { mirrored } from "./bidi.ts"
import { shapeText, type TextRun } from "./fontShape.ts"
import { type StandardFontData, standardFontData, winAnsiEncoding } from "./pdfFontData.ts"
import type { ParsedFont } from "./ttf.ts"

/** The PostScript names of the standard 14 fonts. */
export type StandardFontName = keyof typeof standardFontData

/** One glyph of a line of text. Lengths are in font units. */
export interface Glyph {
  /** The characters the glyph stands for: several for a ligature. */
  readonly char: string
  readonly id: number
  readonly width: number
  /** How far the next glyph is: the width, and kerning. */
  readonly advance: number
  /** Where the glyph is drawn from its place on the line, for marks above and below letters. */
  readonly dx: number
  readonly dy: number
  /** Whether space between letters goes after the glyph. */
  readonly endsLetter: boolean
}

/** OpenType features to turn on or off, by tag. */
export type Features = Readonly<Record<string, boolean | number>>

/** A font the writer can measure and show text in. Metrics are in font units. */
export interface Face {
  readonly unitsPerEm: number
  readonly ascent: number
  readonly descent: number
  readonly lineGap: number
  readonly capHeight: number
  readonly xHeight: number
  /** The glyphs of a line from left to right, or of the part of one that `run` describes. */
  readonly glyphs: (text: string, features?: Features, run?: TextRun) => ReadonlyArray<Glyph>
  /** The glyph as a `TJ` string operand: a literal string body or hex digits. */
  readonly encode: (glyph: Glyph) => string
  readonly hex: boolean
}

// Characters that only guide line breaking, joining and direction; they never show.
const invisible = /[\u00ad\u061c\u200b-\u200f\u202a-\u202e\u2060\u2066-\u2069\ufeff]/g

/** Removes what only guides layout (break hints, joiners, direction marks) from text that will be shown. */
export const visibleText = (text: string): string => Str.replace(invisible, "")(text)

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
  const glyphOf = (char: string) => {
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
    glyphs: (text, features, run) => {
      const shown = Array.from(visibleText(text))
      const glyphs = Arr.map(run?.backward === true ? Arr.map(Arr.reverse(shown), mirrored) : shown, glyphOf)
      const kerned = features?.["kern"] !== false && features?.["kern"] !== 0
      return Arr.map(glyphs, (glyph, i): Glyph => {
        const next = kerned ? glyphs[i + 1] : undefined
        const kern = next === undefined ? 0 : pairs.get(glyph.id * chars.length + next.id) ?? 0
        return { ...glyph, advance: glyph.width + kern, dx: 0, dy: 0, endsLetter: true }
      })
    },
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

/** A code that text in an embedded font uses, with the glyph and the characters it stands for. */
export interface UsedCode {
  readonly glyph: number
  readonly text: string
}

/** The face of an embedded font, which keeps track of what is written in it. */
export interface EmbeddedFace extends Face {
  readonly font: ParsedFont
  /** What was written, by code. A code is the glyph's number, or past the last glyph. */
  readonly used: ReadonlyMap<number, UsedCode>
}

const maxKept = 5000

/**
 * The face of an embedded font, for measuring or for writing one file.
 *
 * Readers get the text of a glyph from its code. A glyph can stand for different text in
 * different places (a space and a no-break space, say), so it gets another code for each.
 */
export const embeddedFace = (font: ParsedFont): EmbeddedFace => {
  const kept = new Map<string, ReadonlyArray<Glyph>>()
  const used = new Map<number, UsedCode>()
  const others = new Map<string, number>()
  let next = font.numGlyphs
  return {
    font,
    used,
    unitsPerEm: font.unitsPerEm,
    ascent: font.ascent,
    descent: font.descent,
    lineGap: font.lineGap,
    capHeight: font.capHeight,
    xHeight: font.xHeight,
    glyphs: (text, features, run) => {
      // Finding where lines break measures the same words over and over
      const key = features === undefined && run === undefined
        ? text
        : Arr.join([
          text,
          Arr.join(Arr.map(Record.toEntries(features ?? {}), String), ";"),
          ...(run === undefined ? [] : [String(run.backward), run.before, run.after])
        ], "\n")
      const known = kept.get(key)
      if (known !== undefined) return known
      const glyphs = Arr.map(shapeText(font, text, { features }, run), (glyph): Glyph => ({
        char: glyph.text,
        id: glyph.id,
        width: font.advanceWidths[glyph.id] ?? 0,
        advance: glyph.xAdvance,
        dx: glyph.xOffset,
        dy: glyph.yOffset,
        endsLetter: glyph.endsLetter
      }))
      if (kept.size >= maxKept) kept.clear()
      kept.set(key, glyphs)
      return glyphs
    },
    encode: ({ char, id }) => {
      const own = used.get(id)
      if (own === undefined) used.set(id, { glyph: id, text: char })
      if (own === undefined || own.text === char) return hex4(id)
      const key = `${id} ${char}`
      const known = others.get(key)
      if (known !== undefined) return hex4(known)
      if (next > 0xffff) return hex4(id)
      const code = next++
      others.set(key, code)
      used.set(code, { glyph: id, text: char })
      return hex4(code)
    },
    hex: true
  }
}

/** Options shared by measuring and showing text. */
export interface TextSpacing {
  readonly features?: Features | undefined
  /** The part of a line the text is, when the line has text in both directions. */
  readonly run?: TextRun | undefined
  /** Extra space after each letter, in points. Joined writing gets none, which would tear it apart. */
  readonly characterSpacing?: number | undefined
  /**
   * Extra space after each space character, in thousandths of the font size. `Tw` only
   * works for one-byte fonts, so showing text writes it as a `TJ` adjustment instead.
   */
  readonly wordSpacing?: number | undefined
}

const spacedFeatures: Features = { liga: false, clig: false }

/** The glyphs of a line. Letters set apart are not joined, as in browsers. */
const glyphsOf = (face: Face, text: string, spacing: TextSpacing | undefined): ReadonlyArray<Glyph> =>
  face.glyphs(
    text,
    (spacing?.characterSpacing ?? 0) === 0
      ? spacing?.features
      : spacing?.features === undefined
      ? spacedFeatures
      : { ...spacedFeatures, ...spacing.features },
    spacing?.run
  )

const letters = (glyphs: ReadonlyArray<Glyph>): number => Arr.filter(glyphs, (glyph) => glyph.endsLetter).length

const spaces = (glyphs: ReadonlyArray<Glyph>): number => Arr.filter(glyphs, (glyph) => glyph.char === " ").length

/** The width of one line of text, in points. */
export const measureLine = (face: Face, text: string, size: number, spacing?: TextSpacing): number => {
  const glyphs = glyphsOf(face, text, spacing)
  const units = Num.sumAll(Arr.map(glyphs, (glyph) => glyph.advance))
  return (units / face.unitsPerEm) * size + letters(glyphs) * (spacing?.characterSpacing ?? 0) +
    (spacing?.wordSpacing === undefined ? 0 : spaces(glyphs) * spacing.wordSpacing * size / 1000)
}

/** The operations that show a line at a size, kerned and spaced. */
export const showLine = (face: Face, text: string, size: number, spacing?: TextSpacing): string => {
  const glyphs = glyphsOf(face, text, spacing)
  const ops: Array<string> = []
  let parts: Array<string> = []
  let run = ""
  let rise = 0
  // The file sets the space after every glyph at once, so it is taken back where none belongs
  const spaced = letters(glyphs) > 0 ? spacing?.characterSpacing ?? 0 : 0
  const endRun = () => {
    if (run.length > 0) parts.push(face.hex ? `<${run}>` : `(${run})`)
    run = ""
  }
  // TJ moves left by the amount, in thousandths of a text space unit
  let move = 0
  const endMove = () => {
    const amount = Num.round(move, 3)
    if (amount !== 0) {
      endRun()
      parts.push(String(amount))
    }
    move = 0
  }
  const endShow = () => {
    endRun()
    if (parts.length > 0) ops.push(`[${Arr.join(parts, " ")}] TJ`)
    parts = []
  }
  for (const glyph of glyphs) {
    move -= (glyph.dx * 1000) / face.unitsPerEm
    if (glyph.dy !== rise) {
      endMove()
      endShow()
      ops.push(`${Num.round((glyph.dy * size) / face.unitsPerEm, 3)} Ts`)
      rise = glyph.dy
    }
    endMove()
    run += face.encode(glyph)
    move = ((glyph.width + glyph.dx - glyph.advance) * 1000) / face.unitsPerEm -
      (glyph.char === " " ? spacing?.wordSpacing ?? 0 : 0) + (glyph.endsLetter ? 0 : (spaced * 1000) / size)
  }
  endMove()
  endShow()
  if (rise !== 0) ops.push("0 Ts")
  const shown = ops.length === 0 ? "[] TJ" : Arr.join(ops, " ")
  if (spaced === 0) return shown
  const amount = Number.isInteger(spaced) ? String(spaced) : spaced.toFixed(2)
  return `${amount} Tc ${shown} 0 Tc`
}
