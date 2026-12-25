/**
 * The fonts that text on slides is drawn in: font files, and glyphs that stand in for fonts there
 * is no file of.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import type { OfficeError } from "../../OfficeError.ts"
import { mirrored } from "../bidi.ts"
import type { ColorFont } from "../colorGlyphs/colorFont.ts"
import type { Coverage } from "../fontList.ts"
import { colorsOf, loadFont, outlinesOf, sourceBytes } from "../fontSource.ts"
import { embeddedFace, type Face, type Glyph, visibleText } from "../pdfFonts.ts"
import { metricsFor } from "../pptxFit.ts"
import type { Matrix, Path } from "../render/geometry.ts"
import type { FindFont } from "../render/glyphs.ts"
import type { Outlines } from "../render/outlines.ts"
import {
  composeLetter,
  glyphByChar,
  glyphByOwnCode,
  isBlank,
  looksMonospace,
  looksSerif,
  type MissingFont,
  plainForms,
  standIn,
  substituteOf
} from "../render/standIns.ts"
import { orientationOf } from "../shaping/orientation.ts"
import type { ParsedFont } from "../ttf.ts"
import { symbolForms } from "./symbolForms.ts"

export interface GlyphOutline {
  readonly path: Path
  /** Maps the outline to a space where the size of the text is 1, with y up. */
  readonly matrix: Matrix
}

/** A font to draw text in. Lengths are shares of the size of the text. */
export interface TextFont extends Coverage {
  readonly face: Face
  /** How much of a line's height is over the baseline. */
  readonly rise: number
  readonly outline: (glyph: Glyph) => GlyphOutline | undefined
  /** Where a glyph that stands upright in a vertical line is drawn from its place on it. */
  readonly upright: (glyph: Glyph) => readonly [along: number, across: number]
  readonly colors: ColorFont | undefined
  /** Whether the letters are made bold or slanted here, as the font is neither. */
  readonly embolden: boolean
  readonly slant: boolean
}

/** What of a line's height is over the baseline, by what Windows takes for the font's ascent and descent. */
const riseOf = (font: ParsedFont): number => {
  const os2 = font.tables.get("OS/2")
  const view = new DataView(font.bytes.buffer, font.bytes.byteOffset, font.bytes.byteLength)
  const [ascent, descent] = os2 !== undefined && os2.length >= 78
    ? [view.getUint16(os2.offset + 74), view.getUint16(os2.offset + 76)]
    : [font.ascent, 0 - font.descent]
  return ascent > 0 && ascent + descent > 0 ? ascent / (ascent + descent) : 0.8
}

interface Shared {
  readonly face: Face
  readonly rise: number
  readonly outlines: Outlines | undefined
  readonly colors: ColorFont
}

const known = new WeakMap<ParsedFont, Shared>()

/** A font of a file, for text that asks for a bold or italic it may not be. */
export const fileFont = (font: ParsedFont, embolden: boolean, slant: boolean): TextFont => {
  let shared = known.get(font)
  if (shared === undefined) {
    const colors = colorsOf(font)
    shared = { face: embeddedFace(font, colors), rise: riseOf(font), outlines: outlinesOf(font), colors }
    known.set(font, shared)
  }
  const { colors, face, outlines, rise } = shared
  const unit = 1 / face.unitsPerEm
  return {
    face,
    rise,
    colors,
    embolden,
    slant,
    has: face.has,
    isColored: face.isColored,
    outline: ({ id }) => outlines === undefined ? undefined : { path: outlines.outline(id), matrix: outlines.matrix },
    upright: ({ colored, dx, dy, id }) => {
      const [x, y] = colored ? [0, 0] : font.shaping.vOrigin(id)
      return [(y - dy) * unit, (dx - x) * unit]
    }
  }
}

/** How tall the letters of a font are next to those that stand in for them. */
const standInScale: Readonly<Record<string, number>> = { calibri: 0.9, carlito: 0.9 }

/** The shares of the ascent, for fonts that are often named and seldom at hand. */
const knownRise: Readonly<Record<string, number>> = {
  calibri: 0.952 / 1.221,
  carlito: 0.952 / 1.221,
  cambria: 0.95 / 1.172,
  caladea: 0.95 / 1.172,
  "times new roman": 0.891 / 1.107,
  "courier new": 0.833 / 1.133
}

interface Letter extends GlyphOutline {
  readonly char: string
  readonly width: number
}

/** Letters like those of a font that there is no file of, as wide as its own where that is known. */
const makeStandIn = (font: MissingFont): TextFont => {
  const family = Str.toLowerCase(font.name)
  const symbols = symbolForms(font.name)
  const isHeavy = font.bold || /bold|black|heavy/i.test(font.name)
  const outlines = substituteOf(standIn({ ...font, bold: isHeavy }))
  const metrics = metricsFor(new Map(), font.name, font.bold, font.italic)
  const scale = standInScale[family] ?? 1
  const letters: Array<Letter> = []
  const ids = new Map<string, number | undefined>()
  const find = (char: string): Letter | undefined => {
    if (symbols !== undefined) {
      const form = symbols(char)
      const from = form === undefined ? undefined : substituteOf(form.font)
      const glyph = form === undefined
        ? undefined
        : form.code === undefined
        ? glyphByChar(form.font, form.text)
        : glyphByOwnCode(form.font, form.code)
      if (form !== undefined && from !== undefined && glyph !== undefined) {
        const [a, b, c, d, e, f] = from.matrix
        const size = form.scale ?? 1
        const width = (from.width(glyph) ?? 0.6) * (form.width ?? 1)
        const shift = ((form.width ?? 1) - size) / 2 * (from.width(glyph) ?? 0.6)
        return {
          char,
          path: from.outline(glyph),
          matrix: [a * size, b * size, c * size, d * size, e * size + shift, f * size + (1 - size) * 0.36],
          width
        }
      }
    }
    if (outlines === undefined) return undefined
    const lettered = (from: Outlines, glyph: number, path: Path): Letter => {
      const own = (from.width(glyph) ?? 0.5) * scale
      const width = metrics?.has(char) === true ? metrics.width(char) : own
      const wide = own > 0 ? Num.clamp(width / own, { minimum: 0.65, maximum: 1.35 }) : 1
      const [a, b, c, d, e, f] = from.matrix
      const shift = (width - own * wide) / 2
      return {
        char,
        path,
        width,
        matrix: [a * scale * wide, b * scale, c * scale * wide, d * scale, e * scale * wide + shift, f * scale]
      }
    }
    const direct = outlines.byText(char) ?? outlines.byText(plainForms[char] ?? "")
    if (direct !== undefined) return lettered(outlines, direct, outlines.outline(direct))
    const composed = composeLetter(outlines, char)
    if (composed !== undefined) return lettered(outlines, composed.base, composed.path)
    // Greek letters, signs and shapes, which the other standard fonts lack
    for (const name of ["Symbol", "ZapfDingbats"] as const) {
      const other = substituteOf(name)
      const glyph = glyphByChar(name, char)
      if (other !== undefined && glyph !== undefined) return lettered(other, glyph, other.outline(glyph))
    }
    return undefined
  }
  const idOf = (char: string): number | undefined => {
    if (!ids.has(char)) {
      const letter = find(char)
      ids.set(char, letter === undefined ? undefined : letters.push(letter) - 1)
    }
    return ids.get(char)
  }
  const [ascent, descent] = [760, -240]
  const face: Face = {
    unitsPerEm: 1000,
    ascent,
    descent,
    lineGap: 0,
    capHeight: 700,
    xHeight: 500 * scale,
    has: (text) => Arr.every(Array.from(visibleText(text)), (char) => idOf(char) !== undefined),
    isColored: () => false,
    glyphs: (text, _features, run, vertical) => {
      const shown = Array.from(visibleText(text))
      const seen = run?.backward === true && vertical !== "upright" ? Arr.map(Arr.reverse(shown), mirrored) : shown
      return Arr.map(seen, (char): Glyph => {
        const id = idOf(char) ?? -1
        const upright = vertical === "upright" ||
          (vertical === "mixed" &&
            orientationOf(Str.codePointAt(0)(char).pipe(Option.getOrElse(() => 0))) === "upright")
        const width = upright ? ascent - descent : (letters[id]?.width ?? (isBlank(char) ? 0 : 0.6)) * 1000
        return { char, id, width, advance: width, dx: 0, dy: 0, upright, endsLetter: true, colored: false }
      })
    },
    encode: () => "",
    hex: false,
    encodeColored: () => [0, ""]
  }
  return {
    face,
    rise: knownRise[family] ?? 0.905 / 1.117,
    colors: undefined,
    embolden: false,
    slant: false,
    has: face.has,
    isColored: face.isColored,
    outline: ({ id }) => letters[id],
    upright: ({ id }) => [ascent / 1000, 0 - (letters[id]?.width ?? 0) / 2]
  }
}

const standIns = new Map<string, TextFont>()

const standInFor = (font: MissingFont): TextFont => {
  const key = `${Str.toLowerCase(font.name)}/${font.bold}/${font.italic}`
  let found = standIns.get(key)
  if (found === undefined) {
    // Decks can name any number of fonts
    if (standIns.size > 200) standIns.clear()
    found = makeStandIn(font)
    standIns.set(key, found)
  }
  return found
}

/** Fonts whose stand-ins look the same, so that nobody misses them. */
const looksTheSame = new Set([
  "arial",
  "helvetica",
  "helvetica neue",
  "liberation sans",
  "arimo",
  "times",
  "times new roman",
  "liberation serif",
  "tinos",
  "courier",
  "courier new",
  "liberation mono",
  "cousine",
  "symbol",
  "wingdings",
  "zapf dingbats"
])

/** A font file for a typeface in a style. */
export interface RegisteredFace {
  readonly typeface: string
  readonly bold: boolean
  readonly italic: boolean
  readonly bytes: Uint8Array
}

export interface TextFonts {
  /** The font to draw a typeface in. */
  readonly find: (typeface: string, bold: boolean, italic: boolean) => Effect.Effect<TextFont, OfficeError>
  /** The font file of a typeface, if there is one. */
  readonly findFile: (
    typeface: string,
    bold: boolean,
    italic: boolean
  ) => Effect.Effect<TextFont | undefined, OfficeError>
  /** Fonts for letters that the font of a text lacks. */
  readonly fallbacks: (bold: boolean, italic: boolean) => ReadonlyArray<TextFont>
  /** The font for what no other has: plain letters and many signs. */
  readonly builtIn: (bold: boolean, italic: boolean) => TextFont
}

const parsed = new WeakMap<Uint8Array, ParsedFont>()

const parse = (bytes: Uint8Array): Effect.Effect<ParsedFont, OfficeError> => {
  const font = parsed.get(bytes)
  return font !== undefined
    ? Effect.succeed(font)
    : Effect.tap(loadFont(bytes), (font) => Effect.sync(() => parsed.set(bytes, font)))
}

const styleOf = (font: ParsedFont): { readonly bold: boolean; readonly italic: boolean } => ({
  bold: font.weight >= 600,
  italic: font.italic
})

/** Finds fonts for text: the registered ones first, then those a search finds, then stand-ins. */
export const makeTextFonts = Effect.fnUntraced(function*(options: {
  readonly registered: ReadonlyArray<RegisteredFace>
  readonly findFont: FindFont | undefined
  readonly fallbacks: ReadonlyArray<Uint8Array | object>
  readonly problem: (message: string) => void
}) {
  const files = new Map<string, TextFont | undefined>()
  const describe = (name: string, bold: boolean, italic: boolean): MissingFont => ({
    name,
    bold,
    italic,
    serif: looksSerif(name),
    monospace: looksMonospace(name)
  })
  const findFile = Effect.fnUntraced(function*(typeface: string, bold: boolean, italic: boolean) {
    const key = `${Str.toLowerCase(typeface)}/${bold}/${italic}`
    if (files.has(key)) return files.get(key)
    const own = Arr.filter(
      options.registered,
      (face) => Str.toLowerCase(face.typeface) === Str.toLowerCase(typeface)
    )
    const differs = (face: RegisteredFace) => (face.bold === bold ? 0 : 1) + (face.italic === italic ? 0 : 2)
    const nearest = Arr.reduce(
      own,
      own[0],
      (best, face) => best === undefined || differs(face) < differs(best) ? face : best
    )
    let found: TextFont | undefined
    if (nearest !== undefined) {
      const font = yield* parse(nearest.bytes)
      found = fileFont(font, bold && !nearest.bold, italic && !nearest.italic)
    } else if (options.findFont !== undefined) {
      const source = yield* options.findFont(describe(typeface, bold, italic))
      if (source !== undefined) {
        const font = yield* parse(sourceBytes(source))
        const style = styleOf(font)
        found = fileFont(font, bold && !style.bold, italic && !style.italic)
      }
    }
    files.set(key, found)
    return found
  })
  const others = yield* Effect.forEach(options.fallbacks, (source) => parse(sourceBytes(source)), { concurrency: 1 })
  const fallbacksIn = (bold: boolean, italic: boolean) =>
    Arr.map(others, (font) => {
      const style = styleOf(font)
      return fileFont(font, bold && !style.bold, italic && !style.italic)
    })
  const fallbacks = Arr.map([false, true], (bold) => Arr.map([false, true], (italic) => fallbacksIn(bold, italic)))
  const fonts: TextFonts = {
    fallbacks: (bold, italic) => fallbacks[bold ? 1 : 0]?.[italic ? 1 : 0] ?? [],
    findFile,
    builtIn: (bold, italic) => standInFor(describe("Arial", bold, italic)),
    find: (typeface, bold, italic) =>
      Effect.map(findFile(typeface, bold, italic), (file) => {
        if (file !== undefined) return file
        if (!looksTheSame.has(Str.toLowerCase(typeface))) {
          options.problem(`the font ${typeface}, which there is no file of, so another stands in for it`)
        }
        return standInFor(describe(typeface, bold, italic))
      })
  }
  return fonts
})
