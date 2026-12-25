/**
 * Fonts as the PDF writer sees them: the standard 14 fonts (Adobe's metrics, WinAnsi or the
 * font's own encoding) and embedded TrueType/OpenType fonts (glyph ids through Identity-H).
 * Both measure text, kern it, and write it as a `TJ` operation the same way, so what the
 * layout measured is what the page shows.
 *
 * Vertical text is measured and shown along its line as well, which runs down the middle of the
 * letters: x is along the line and y to the right of it, or up as seen by letters on their side.
 */
import * as Arr from "effect/Array"
import { pipe } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Record from "effect/Record"
import * as Str from "effect/String"
import { mirrored } from "./bidi.ts"
import type { ColorFont } from "./colorGlyphs/colorFont.ts"
import type { Coverage } from "./fontList.ts"
import { hasText, middleOf, shapeText, type TextOrientation, type TextRun } from "./fontShape.ts"
import { type StandardFontData, standardFontData, winAnsiEncoding } from "./pdfFontData.ts"
import { orientationOf } from "./shaping/orientation.ts"
import type { ParsedFont } from "./ttf.ts"

/** The PostScript names of the standard 14 fonts. */
export type StandardFontName = keyof typeof standardFontData

/** One glyph of a line of text. Lengths are in font units. */
export interface Glyph {
  /** The characters the glyph stands for: several for a ligature. */
  readonly char: string
  readonly id: number
  /** How far the font says it goes along the line. */
  readonly width: number
  /** How far the next glyph is: the width, and kerning. */
  readonly advance: number
  /**
   * Where the glyph is drawn from its place on the line, to the right and up as the glyph sees
   * it, for marks above and below letters.
   */
  readonly dx: number
  readonly dy: number
  /** Whether the glyph stands upright in vertical text. */
  readonly upright: boolean
  /** Whether space between letters goes after the glyph. */
  readonly endsLetter: boolean
  /** Whether the glyph has colors of its own, and so is written in a font apart. */
  readonly colored: boolean
}

/** OpenType features to turn on or off, by tag. */
export type Features = Readonly<Record<string, boolean | number>>

/** The color of text, and how opaque it is from 0 to 1. */
export interface Ink {
  readonly color: string
  readonly opacity: number
}

/** A font the writer can measure and show text in. Metrics are in font units. */
export interface Face extends Coverage {
  readonly unitsPerEm: number
  readonly ascent: number
  readonly descent: number
  readonly lineGap: number
  readonly capHeight: number
  readonly xHeight: number
  /**
   * The glyphs of a line from left to right, or of the part of one that `run` describes. With
   * `vertical`, those of a line from the top down.
   */
  readonly glyphs: (
    text: string,
    features?: Features,
    run?: TextRun,
    vertical?: TextOrientation
  ) => ReadonlyArray<Glyph>
  /** The glyph as a `TJ` string operand: a literal string body or hex digits. */
  readonly encode: (glyph: Glyph) => string
  readonly hex: boolean
  /**
   * A glyph with colors of its own in text of a color: which of the fonts made for such glyphs it
   * is in, and its code there.
   */
  readonly encodeColored: (glyph: Glyph, ink: Ink) => readonly [font: number, code: string]
}

// Characters that only guide line breaking, joining, direction and the form of a sign; they never show.
const invisible = /[\u00ad\u061c\u200b-\u200f\u202a-\u202e\u2060\u2066-\u2069\ufeff]|\p{Variation_Selector}/gu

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
  const mappedOf = (char: string): string => char === "\u00a0" || char === "\u202f" ? " " : char
  const indexFor = (char: string): number | undefined =>
    ownEncoding || winAnsiCode(char) !== undefined ? indexOf.get(char) : undefined
  const glyphOf = (char: string) => {
    const mapped = mappedOf(char)
    const index = indexFor(mapped)
    const id = index ?? fallback
    return { char: index === undefined ? chars[fallback]! : mapped, id, width: data.widths[id] ?? 0 }
  }
  const ascent = data.ascender === 0 ? data.bbox[3] : data.ascender
  const descent = data.descender === 0 ? data.bbox[1] : data.descender
  return {
    unitsPerEm: 1000,
    ascent,
    descent,
    lineGap: Math.max(0, data.bbox[3] - data.bbox[1] - (data.ascender - data.descender)),
    capHeight: data.capHeight === 0 ? data.bbox[3] : data.capHeight,
    xHeight: data.xHeight,
    has: (text) => Arr.every(Array.from(visibleText(text)), (char) => indexFor(mappedOf(char)) !== undefined),
    isColored: () => false,
    glyphs: (text, features, run, vertical) => {
      const shown = Array.from(visibleText(text))
      const isUpright = (char: string): boolean =>
        vertical === "upright" ||
        (vertical === "mixed" && orientationOf(pipe(char, Str.codePointAt(0), Option.getOrThrow)) === "upright")
      const seen = run?.backward === true && vertical !== "upright"
        ? Arr.map(Arr.reverse(shown), mirrored)
        : shown
      const glyphs = Arr.map(seen, (char) => {
        const glyph = glyphOf(char)
        return isUpright(char) ? { ...glyph, width: ascent - descent, upright: true } : { ...glyph, upright: false }
      })
      const kerned = features?.["kern"] !== false && features?.["kern"] !== 0
      return Arr.map(glyphs, (glyph, i): Glyph => {
        const next = kerned && !glyph.upright ? glyphs[i + 1] : undefined
        const kern = next === undefined || next.upright ? 0 : pairs.get(glyph.id * chars.length + next.id) ?? 0
        return { ...glyph, advance: glyph.width + kern, dx: 0, dy: 0, endsLetter: true, colored: false }
      })
    },
    encode: (glyph) => escapeByte(ownEncoding ? data.codes![glyph.id]! : winAnsiCode(glyph.char) ?? 0x3f),
    hex: false,
    encodeColored: (glyph) => [0, escapeByte(glyph.id)]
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

const hex = (n: number, digits: number): string => Str.toUpperCase(Str.padStart(digits, "0")(n.toString(16)))

/** A code that text in an embedded font uses, with the glyph and the characters it stands for. */
export interface UsedCode {
  readonly glyph: number
  readonly text: string
}

/** A glyph with colors of its own that text uses, with the color of that text. */
export interface UsedColor extends UsedCode, Ink {}

/** How many glyphs a font made for glyphs in color holds. */
export const coloredFontSize = 256

/** The face of an embedded font, which keeps track of what is written in it. */
export interface EmbeddedFace extends Face {
  readonly font: ParsedFont
  /** What was written, by code. A code is the glyph's number, or past the last glyph. */
  readonly used: ReadonlyMap<number, UsedCode>
  /** The codes among them of glyphs that stand upright in vertical text. */
  readonly usedUpright: ReadonlySet<number>
  /** The glyphs in color that were written, in fonts of `coloredFontSize` one after the other. */
  readonly usedColors: ReadonlyArray<UsedColor>
}

const maxKept = 5000

/**
 * The face of an embedded font, for measuring or for writing one file.
 *
 * Readers get the text of a glyph from its code. A glyph can stand for different text in
 * different places (a space and a no-break space, say), so it gets another code for each.
 */
export const embeddedFace = (font: ParsedFont, colors: ColorFont | undefined): EmbeddedFace => {
  const kept = new Map<string, ReadonlyArray<Glyph>>()
  const used = new Map<number, UsedCode>()
  const usedUpright = new Set<number>()
  const others = new Map<string, number>()
  const usedColors: Array<UsedColor> = []
  const colorCodes = new Map<string, number>()
  // Glyphs of a font without outlines have nowhere else to go
  const isColored = (glyph: number): boolean => font.format === "none" || colors?.has(glyph) === true
  const { shaping } = font
  const middle = middleOf(font)
  let next = font.numGlyphs
  const had = new Map<string, boolean>()
  return {
    font,
    has: (text) => {
      const known = had.get(text)
      if (known !== undefined) return known
      const has = hasText(font, text)
      if (had.size >= maxKept) had.clear()
      had.set(text, has)
      return has
    },
    isColored: (text) => Arr.some(shapeText(font, text), (glyph) => isColored(glyph.id)),
    used,
    usedUpright,
    usedColors,
    unitsPerEm: font.unitsPerEm,
    ascent: font.ascent,
    descent: font.descent,
    lineGap: font.lineGap,
    capHeight: font.capHeight,
    xHeight: font.xHeight,
    glyphs: (text, features, run, vertical) => {
      // Finding where lines break measures the same words over and over
      const key = features === undefined && run === undefined && vertical === undefined
        ? text
        : Arr.join([
          text,
          Arr.join(Arr.map(Record.toEntries(features ?? {}), String), ";"),
          vertical ?? "",
          ...(run === undefined ? [] : [String(run.backward), run.before, run.after])
        ], "\n")
      const known = kept.get(key)
      if (known !== undefined) return known
      const options = vertical === undefined
        ? { features }
        : { features, writingMode: "vertical-rl" as const, textOrientation: vertical }
      const glyphs = Arr.map(shapeText(font, text, options, run), (glyph): Glyph => {
        const { endsLetter, id, sideways, text: char, xAdvance, xOffset, yAdvance, yOffset } = glyph
        const width = font.advanceWidths[id] ?? 0
        const colored = isColored(id)
        if (vertical === undefined) {
          return { char, id, width, advance: xAdvance, dx: xOffset, dy: yOffset, upright: false, endsLetter, colored }
        }
        const advance = 0 - yAdvance
        if (sideways) {
          return {
            char,
            id,
            width,
            advance,
            dx: 0 - yOffset,
            dy: xOffset + middle,
            upright: false,
            endsLetter,
            colored
          }
        }
        const [x, y] = shaping.vOrigin(id)
        return {
          char,
          id,
          width: 0 - shaping.vAdvance(id),
          advance,
          // Fonts for glyphs in color have no form for vertical text
          dx: colored ? xOffset : xOffset + x,
          dy: colored ? yOffset : yOffset + y,
          upright: true,
          endsLetter,
          colored
        }
      })
      if (kept.size >= maxKept) kept.clear()
      kept.set(key, glyphs)
      return glyphs
    },
    encode: ({ char, id, upright }) => {
      const codeOf = (): number => {
        const own = used.get(id)
        if (own === undefined) used.set(id, { glyph: id, text: char })
        if (own === undefined || own.text === char) return id
        const key = `${id} ${char}`
        const known = others.get(key)
        if (known !== undefined) return known
        if (next > 0xffff) return id
        const code = next++
        others.set(key, code)
        used.set(code, { glyph: id, text: char })
        return code
      }
      const code = codeOf()
      if (upright) usedUpright.add(code)
      return hex(code, 4)
    },
    hex: true,
    encodeColored: ({ char, id }, { color, opacity }) => {
      const key = `${id} ${color} ${opacity} ${char}`
      let at = colorCodes.get(key)
      if (at === undefined) {
        at = usedColors.push({ glyph: id, text: char, color, opacity }) - 1
        colorCodes.set(key, at)
      }
      return [Math.floor(at / coloredFontSize), hex(at % coloredFontSize, 2)]
    }
  }
}

/** Options shared by measuring and showing text. */
export interface TextSpacing {
  readonly features?: Features | undefined
  /** The part of a line the text is, when the line has text in both directions. */
  readonly run?: TextRun | undefined
  /** How letters stand, when the line runs down the page. */
  readonly vertical?: TextOrientation | undefined
  /** Extra space after each letter, in points. Joined writing gets none, which would tear it apart. */
  readonly characterSpacing?: number | undefined
  /**
   * Extra space after each space character, in thousandths of the font size. `Tw` only
   * works for one-byte fonts, so showing text writes it as a `TJ` adjustment instead.
   */
  readonly wordSpacing?: number | undefined
}

/** What text is written with. */
export interface Pen extends Ink {
  /** The operation that picks the font, or one of those made for its glyphs in color. */
  readonly pick: (colored: number | undefined) => string
}

export const spacedFeatures: Features = { liga: false, clig: false }

/** The glyphs of a line. Letters set apart are not joined, as in browsers. */
const glyphsOf = (face: Face, text: string, spacing: TextSpacing | undefined): ReadonlyArray<Glyph> =>
  face.glyphs(
    text,
    (spacing?.characterSpacing ?? 0) === 0
      ? spacing?.features
      : spacing?.features === undefined
      ? spacedFeatures
      : { ...spacedFeatures, ...spacing.features },
    spacing?.run,
    spacing?.vertical
  )

const letters = (glyphs: ReadonlyArray<Glyph>): number => Arr.filter(glyphs, (glyph) => glyph.endsLetter).length

const spaces = (glyphs: ReadonlyArray<Glyph>): number => Arr.filter(glyphs, (glyph) => glyph.char === " ").length

/** The width of one line of text, or the height of a vertical one, in points. */
export const measureLine = (face: Face, text: string, size: number, spacing?: TextSpacing): number =>
  measureGlyphs(face, glyphsOf(face, text, spacing), size, spacing)

const measureGlyphs = (
  face: Face,
  glyphs: ReadonlyArray<Glyph>,
  size: number,
  spacing: TextSpacing | undefined
): number => {
  const units = Num.sumAll(Arr.map(glyphs, (glyph) => glyph.advance))
  return (units / face.unitsPerEm) * size + letters(glyphs) * (spacing?.characterSpacing ?? 0) +
    (spacing?.wordSpacing === undefined ? 0 : spaces(glyphs) * spacing.wordSpacing * size / 1000)
}

/** The operations that show a line at a size, kerned and spaced. */
export const showLine = (face: Face, text: string, size: number, pen: Pen, spacing?: TextSpacing): string =>
  showGlyphs(face, glyphsOf(face, text, spacing), size, pen, spacing)

/** Part of a vertical line whose glyphs stand the same way. */
export interface VerticalPart {
  readonly upright: boolean
  /** Where the part starts, along the line and to the right of it, in points. */
  readonly x: number
  readonly y: number
  /** Whether the part is written in the font's form for vertical text, which goes down by itself. */
  readonly goesDown: boolean
  /** The operations that show it. */
  readonly shown: string
}

/** The parts that show a vertical line at a size, kerned and spaced. */
export const showVertical = (
  face: Face,
  text: string,
  size: number,
  pen: Pen,
  spacing: TextSpacing
): ReadonlyArray<VerticalPart> => {
  const parts: Array<VerticalPart> = []
  const scale = size / face.unitsPerEm
  let x = 0
  const glyphs = glyphsOf(face, text, spacing)
  const isSame = (a: Glyph, b: Glyph): boolean =>
    a.upright === b.upright && (!a.upright || (face.hex && !a.colored && !b.colored && a.dx === b.dx))
  const groups = Arr.isReadonlyArrayNonEmpty(glyphs) ? Arr.groupWith(glyphs, isSame) : []
  for (const part of groups) {
    const first = part[0]
    if (!first.upright) {
      const y = 0 - middleOf(face) * scale
      parts.push({ upright: false, x, y, goesDown: false, shown: showGlyphs(face, part, size, pen, spacing) })
    } else if (first.colored) {
      const [font, code] = face.encodeColored(first, pen)
      const shown = `${pen.pick(font)} <${code}> Tj`
      parts.push({ upright: true, x: x - first.dy * scale, y: first.dx * scale, goesDown: false, shown })
    } else if (face.hex) {
      parts.push({ upright: true, x, y: first.dx * scale, goesDown: true, shown: showDown(face, part, size, spacing) })
    } else {
      // The standard fonts have no form for vertical text
      const width = face.glyphs(first.char)[0]?.width ?? 0
      const shown = `${pen.pick(undefined)} [(${face.encode(first)})] TJ`
      parts.push({ upright: true, x: x + face.ascent * scale, y: 0 - width * scale / 2, goesDown: false, shown })
    }
    x += measureGlyphs(face, part, size, spacing)
  }
  return parts
}

/** Shows upright glyphs in a font whose text goes down. */
const showDown = (face: Face, glyphs: ReadonlyArray<Glyph>, size: number, spacing: TextSpacing): string => {
  const units = 1000 / face.unitsPerEm
  const parts: Array<string> = []
  let run = ""
  // TJ moves down by the amount, in thousandths of a text space unit
  let move = 0
  for (const glyph of glyphs) {
    move -= glyph.dy * units
    const amount = Num.round(move, 3)
    if (amount !== 0) {
      if (run.length > 0) parts.push(`<${run}>`)
      parts.push(String(amount))
      run = ""
    }
    run += face.encode(glyph)
    move = (glyph.advance - glyph.width + glyph.dy) * units +
      (glyph.endsLetter ? (spacing.characterSpacing ?? 0) * 1000 / size : 0) +
      (glyph.char === " " ? spacing.wordSpacing ?? 0 : 0)
  }
  return `[${Arr.join(parts, " ")}${parts.length > 0 ? " " : ""}<${run}>] TJ`
}

const showGlyphs = (
  face: Face,
  glyphs: ReadonlyArray<Glyph>,
  size: number,
  pen: Pen,
  spacing: TextSpacing | undefined
): string => {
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
  let picked: number | undefined | null = null
  for (const glyph of glyphs) {
    const [font, code] = glyph.colored ? face.encodeColored(glyph, pen) : [undefined, face.encode(glyph)]
    if (font !== picked) {
      endShow()
      ops.push(pen.pick(font))
      picked = font
    }
    move -= (glyph.dx * 1000) / face.unitsPerEm
    if (glyph.dy !== rise) {
      endMove()
      endShow()
      ops.push(`${Num.round((glyph.dy * size) / face.unitsPerEm, 3)} Ts`)
      rise = glyph.dy
    }
    endMove()
    run += code
    move = ((glyph.width + glyph.dx - glyph.advance) * 1000) / face.unitsPerEm -
      (glyph.char === " " ? spacing?.wordSpacing ?? 0 : 0) + (glyph.endsLetter ? 0 : (spaced * 1000) / size)
  }
  endMove()
  endShow()
  if (rise !== 0) ops.push("0 Ts")
  const shown = Arr.join(ops, " ")
  if (spaced === 0) return shown
  const amount = Number.isInteger(spaced) ? String(spaced) : spaced.toFixed(2)
  return `${amount} Tc ${shown} 0 Tc`
}
