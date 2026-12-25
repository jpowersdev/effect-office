/**
 * The glyphs that stand in for a font there is no file of: free fonts like Helvetica, Times,
 * Courier, Symbol and Zapf Dingbats.
 *
 * @internal
 */
import * as Base64 from "effect/encoding/Base64"
import * as Result from "effect/Result"
import * as Str from "effect/String"
import { zapfDingbatsNames } from "../pdfFontData.ts"
import { builtinEncoding } from "../pdfFonts.ts"
import { identity, Path } from "./geometry.ts"
import { type Outlines, readOutlines } from "./outlines.ts"
import { substituteFontData } from "./substituteFontData.ts"

/** What is known of a font that the file names but does not bring. */
export interface MissingFont {
  readonly name: string
  readonly bold: boolean
  readonly italic: boolean
  readonly serif: boolean
  readonly monospace: boolean
}

/** Whether the letters of a font have serifs, as its name tells. */
export const looksSerif = (name: string): boolean =>
  /times|serif|roman|georgia|garamond|cambria|palatino|bookman|century|minion|song|ming|mincho|book antiqua|baskerville|bodoni|didot|rockwell|constantia|merriweather|playfair|\blora\b|caslon/i
    .test(name) && !/sans|gothic/i.test(name)

/** Whether the letters of a font are all as wide, as its name tells. */
export const looksMonospace = (name: string): boolean => /courier|mono|consol|menlo|typewriter/i.test(name)

export type SubstituteName = keyof typeof substituteFontData

const substitutes = new Map<SubstituteName, Outlines | undefined>()

export const substituteOf = (name: SubstituteName): Outlines | undefined => {
  if (!substitutes.has(name)) {
    const bytes = Base64.decode(substituteFontData[name])
    substitutes.set(name, Result.isSuccess(bytes) ? readOutlines(bytes.success) : undefined)
  }
  return substitutes.get(name)
}

export type PictureFontName = "Symbol" | "ZapfDingbats"

const dingbatNames = Str.split(" ")(zapfDingbatsNames)

// Symbol has these twice, with serifs and without, and its stand-in once
const unserifed: Readonly<Record<string, string>> = { "\uf6da": "®", "\uf6d9": "©", "\uf6db": "™" }

/** The glyph of Symbol or Zapf Dingbats for a code in the encoding of the font itself. */
export const glyphByOwnCode = (name: PictureFontName, code: number): number | undefined => {
  const outlines = substituteOf(name)
  if (name === "ZapfDingbats") return outlines?.byName(dingbatNames[code - 32] ?? "")
  const char = builtinEncoding(name).get(code) ?? ""
  return outlines?.byText(unserifed[char] ?? char)
}

const ownCodes = new Map<PictureFontName, ReadonlyMap<string, number>>()

/** The glyph of Symbol or Zapf Dingbats that shows a character. */
export const glyphByChar = (name: PictureFontName, char: string): number | undefined => {
  let codes = ownCodes.get(name)
  if (codes === undefined) {
    codes = new Map(Array.from(builtinEncoding(name), ([code, own]) => [own, code] as const))
    ownCodes.set(name, codes)
  }
  const code = codes.get(char)
  return code === undefined ? substituteOf(name)?.byText(char) : glyphByOwnCode(name, code)
}

export const standIn = (font: MissingFont): SubstituteName => {
  if (/^symbol/i.test(font.name)) return "Symbol"
  if (/dingbats/i.test(font.name)) return "ZapfDingbats"
  const { bold, italic } = font
  // Arial and Helvetica are sans, whatever the file's flags say
  const sans = /arial|helvetica|sans/i.test(font.name)
  if (font.monospace && !sans) {
    return bold && italic ? "Courier-BoldOblique" : bold ? "Courier-Bold" : italic ? "Courier-Oblique" : "Courier"
  }
  if (font.serif && !sans) {
    return bold && italic ? "Times-BoldItalic" : bold ? "Times-Bold" : italic ? "Times-Italic" : "Times-Roman"
  }
  return bold && italic
    ? "Helvetica-BoldOblique"
    : bold
    ? "Helvetica-Bold"
    : italic
    ? "Helvetica-Oblique"
    : "Helvetica"
}

/** Characters that mark a place but show nothing, for which a missing glyph is not drawn. */
export const isBlank = (text: string): boolean => /^[\s\u00a0\u00ad\u200b-\u200f\u2060\ufeff]*$/.test(text)

/** The accents that Unicode combines with a letter, by the standard glyph that looks the same. */
const accents: Readonly<Record<string, string>> = {
  "\u0300": "grave",
  "\u0301": "acute",
  "\u0302": "circumflex",
  "\u0303": "tilde",
  "\u0304": "macron",
  "\u0306": "breve",
  "\u0307": "dotaccent",
  "\u0308": "dieresis",
  "\u030a": "ring",
  "\u030b": "hungarumlaut",
  "\u030c": "caron",
  "\u0326": "comma",
  "\u0327": "cedilla",
  "\u0328": "ogonek"
}

const horizontalBounds = (path: Path): readonly [number, number, number] => {
  let low = Infinity
  let high = -Infinity
  let top = -Infinity
  for (let i = 0; i < path.points.length; i += 2) {
    low = Math.min(low, path.points[i]!)
    high = Math.max(high, path.points[i]!)
    top = Math.max(top, path.points[i + 1]!)
  }
  return [low, high, top]
}

/** Puts an accented letter that a font lacks together from the letter and the accent. */
export const composeLetter = (
  outlines: Outlines,
  text: string
): { readonly path: Path; readonly base: number } | undefined => {
  const [letter = "", mark, ...rest] = Array.from(Str.normalize("NFD")(text))
  const accentName = mark === undefined || rest.length > 0 ? undefined : accents[mark]
  // The dot of an i makes room for its accent
  const base = outlines.byText(letter === "i" && accentName !== "ogonek" ? "\u0131" : letter) ?? outlines.byText(letter)
  if (accentName === undefined || base === undefined) return undefined
  const beside = accentName === "caron" && /[dltL]/.test(letter)
  const accent = outlines.byName(beside ? "quoteright" : accentName)
  if (accent === undefined) return undefined
  const path = new Path()
  const letterPath = outlines.outline(base)
  const accentPath = outlines.outline(accent)
  path.add(letterPath, identity)
  const [low, high, top] = horizontalBounds(letterPath)
  const [accentLow, accentHigh, accentTop] = horizontalBounds(accentPath)
  if (beside) path.add(accentPath, [1, 0, 0, 1, high - accentLow + 20, top - accentTop])
  else {
    const below = accentName === "ogonek" || accentName === "cedilla" || accentName === "comma"
    const dx = accentName === "ogonek" ? high - accentHigh : (low + high - accentLow - accentHigh) / 2
    // Accents are drawn to sit on small letters
    const small = horizontalBounds(outlines.outline(outlines.byText("x") ?? base))[2]
    path.add(accentPath, [1, 0, 0, 1, dx, accentName === "comma" ? -250 : below ? 0 : Math.max(0, top - small)])
  }
  return { path, base }
}

/** Characters that standard fonts lack, by one they have that looks the same. */
export const plainForms: Readonly<Record<string, string>> = {
  "\u00a0": " ",
  "\u00ad": "-",
  "\u2010": "-",
  "\u2011": "-",
  "\u2212": "\u2013",
  "\u2215": "/",
  "\u2219": "\u00b7",
  "\u02c9": "\u00af",
  "\u03bc": "\u00b5",
  "\u2126": "\u03a9"
}
