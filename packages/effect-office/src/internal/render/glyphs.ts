/**
 * Finds the outline each code of a PDF font shows, in the font the file brings or in one
 * that stands in for it.
 *
 * @internal
 */
import * as Effect from "effect/Effect"
import * as Base64 from "effect/encoding/Base64"
import * as Result from "effect/Result"
import * as Str from "effect/String"
import type { OfficeError } from "../../OfficeError.ts"
import { plainFonts, sourceBytes } from "../fontSource.ts"
import { glyphNameToText } from "../glyphNames.ts"
import { macRomanEncoding, standardEncoding, zapfDingbatsNames } from "../pdfFontData.ts"
import { isArray, isDict, isName, isStream, type PdfDict, type PdfStream, type PdfValue } from "../pdfObjects.ts"
import { fallbackFont, type Font, type Loader, loadFont, type Vertical } from "../pdfText.ts"
import { numbersIn } from "./functions.ts"
import { identity, type Matrix, Path } from "./geometry.ts"
import { type Outlines, readOutlines, type TrueTypeOutlines } from "./outlines.ts"
import { substituteFontData } from "./substituteFontData.ts"

/** What is known of a font that the file names but does not bring. */
interface MissingFont {
  readonly name: string
  readonly bold: boolean
  readonly italic: boolean
  readonly serif: boolean
  readonly monospace: boolean
}

/** Looks for the file of a font. */
export type FindFont = (font: MissingFont) => Effect.Effect<Uint8Array | object | undefined, OfficeError>

export interface ShownGlyph {
  readonly path: Path
  /** Maps the outline to text space, where the font size is 1. */
  readonly matrix: Matrix
}

/** The drawings of a Type 3 font, which are content streams. */
export interface Type3 {
  readonly matrix: Matrix
  readonly resources: PdfValue | undefined
  readonly procedure: (code: number) => PdfStream | undefined
}

export interface DrawableFont {
  readonly font: Font
  readonly glyph: (code: number) => ShownGlyph | undefined
  readonly type3: Type3 | undefined
  readonly vertical: ((code: number) => Vertical) | undefined
  /** Why a code cannot be drawn as the file means it. */
  readonly problem: (code: number) => string | undefined
}

type SubstituteName = keyof typeof substituteFontData

const substitutes = new Map<SubstituteName, Outlines | undefined>()

const substituteOf = (name: SubstituteName): Outlines | undefined => {
  if (!substitutes.has(name)) {
    const bytes = Base64.decode(substituteFontData[name])
    substitutes.set(name, Result.isSuccess(bytes) ? readOutlines(bytes.success) : undefined)
  }
  return substitutes.get(name)
}

const describe = (name: string, flags: number, descriptor: PdfDict | undefined, loader: Loader): MissingFont => {
  const weight = descriptor === undefined ? undefined : loader.resolve(descriptor.entries.get("FontWeight"))
  const angle = descriptor === undefined ? undefined : loader.resolve(descriptor.entries.get("ItalicAngle"))
  return {
    name,
    bold: /bold|black|heavy|semibold|demi/i.test(name) || (flags & 0x40000) !== 0 ||
      (typeof weight === "number" && weight >= 600),
    italic: /italic|oblique/i.test(name) || (flags & 0x40) !== 0 || (typeof angle === "number" && angle !== 0),
    serif: /times|serif|roman|georgia|garamond|cambria|palatino|bookman|century|minion|song|ming|mincho/i.test(name) &&
        !/sans/i.test(name) || (flags & 2) !== 0,
    monospace: /courier|mono|consol|menlo|typewriter/i.test(name) || (flags & 1) !== 0
  }
}

const standIn = (font: MissingFont): SubstituteName => {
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

let macRomanCodes: ReadonlyMap<string, number> | undefined

const macRomanCode = (char: string): number | undefined => {
  macRomanCodes ??= new Map(Array.from(macRomanEncoding, (c, code) => [c, code] as const))
  return macRomanCodes.get(char)
}

const isTrueType = (outlines: Outlines): outlines is TrueTypeOutlines => "maps" in outlines

const nonzero = (glyph: number | undefined): number | undefined => glyph === 0 ? undefined : glyph

/** Characters that mark a place but show nothing, for which a missing glyph is not drawn. */
const isBlank = (text: string): boolean => /^[\s\u00a0\u00ad\u200b-\u200f\u2060\ufeff]*$/.test(text)

/** The glyph for a code of a font with one byte to a code. */
const simpleGlyph = (outlines: Outlines, font: Font, symbolic: boolean) => (code: number): number | undefined => {
  if (font.glyphs._tag !== "Simple") return undefined
  const name = font.glyphs.nameOf(code)
  const char = name === undefined ? font.glyphs.charOf?.(code) : glyphNameToText(name)
  const byChar = (): number | undefined => {
    if (char === undefined) return undefined
    const direct = outlines.byText(char)
    if (direct !== undefined || !isTrueType(outlines)) return direct
    const mac = macRomanCode(char)
    return mac === undefined ? undefined : nonzero(outlines.maps.mac?.(mac))
  }
  if (name !== undefined) {
    if (name === ".notdef") return undefined
    // Names such as g12 and glyph12 are often numbers of glyphs
    const number = /^(?:g|glyph|gid|index|cid)(\d+)$/i.exec(name)?.[1]
    return outlines.byName(name) ?? byChar() ?? outlines.byCode(code) ??
      (number !== undefined && Number(number) < outlines.glyphCount ? Number(number) : undefined)
  }
  if (isTrueType(outlines) && symbolic && (outlines.maps.symbol !== undefined || font.glyphs.charOf === undefined)) {
    return outlines.byCode(code) ?? byChar()
  }
  return byChar() ?? outlines.byCode(code) ?? outlines.byCid?.(code)
}

const compositeGlyph = (outlines: Outlines, font: Font, map: Uint8Array | undefined) => (code: number) => {
  if (font.glyphs._tag !== "Composite") return undefined
  const cid = font.glyphs.cidOf(code)
  if (map !== undefined) return ((map[cid * 2] ?? 0) << 8) | (map[cid * 2 + 1] ?? 0)
  if (font.glyphs.unicode) {
    const text = String.fromCharCode(code)
    return outlines.byText(text)
  }
  return outlines.byCid === undefined ? cid : outlines.byCid(cid)
}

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
const composeLetter = (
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

let dingbatNames: ReadonlyArray<string> | undefined

/** Reads a font of a page's resources with its outlines. */
export const loadDrawableFont = (
  loader: Loader,
  value: PdfValue | undefined,
  findFont: FindFont | undefined
): Effect.Effect<DrawableFont, OfficeError> =>
  Effect.gen(function*() {
    const dict = loader.resolve(value)
    const font = isDict(dict) ? yield* loadFont(loader, dict) : fallbackFont
    const entry = (from: PdfValue | undefined, key: string) =>
      isDict(from) ? loader.resolve(from.entries.get(key)) : undefined
    const subtype = entry(dict, "Subtype")

    if (isName(subtype) && subtype.value === "Type3" && isDict(dict)) {
      const procedures = entry(dict, "CharProcs")
      const matrix = numbersIn(loader, dict.entries.get("FontMatrix"))
      return {
        font,
        glyph: () => undefined,
        vertical: undefined,
        problem: () => undefined,
        type3: {
          matrix: matrix.length === 6
            ? [matrix[0]!, matrix[1]!, matrix[2]!, matrix[3]!, matrix[4]!, matrix[5]!]
            : [0.001, 0, 0, 0.001, 0, 0],
          resources: dict.entries.get("Resources"),
          procedure: (code) => {
            const name = font.glyphs._tag === "Simple" ? font.glyphs.nameOf(code) : undefined
            const found = name === undefined ? undefined : entry(procedures, name)
            return isStream(found) ? found : undefined
          }
        }
      }
    }

    const descendants = entry(dict, "DescendantFonts")
    const holder = isArray(descendants) ? loader.resolve(descendants.items[0]) : dict
    const descriptorValue = entry(holder, "FontDescriptor")
    const descriptor = isDict(descriptorValue) ? descriptorValue : undefined
    const flagsValue = entry(descriptor, "Flags")
    const flags = typeof flagsValue === "number" ? flagsValue : 0
    const vertical = font.glyphs._tag === "Composite" ? font.glyphs.vertical : undefined

    const file = entry(descriptor, "FontFile2") ?? entry(descriptor, "FontFile3") ?? entry(descriptor, "FontFile")
    const fontBytes = isStream(file)
      ? yield* loader.decode(file).pipe(Effect.orElseSucceed(() => new Uint8Array()))
      : undefined
    const embedded = fontBytes === undefined ? undefined : readOutlines(fontBytes)
    if (embedded !== undefined) {
      const mapValue = entry(holder, "CIDToGIDMap")
      const map = isStream(mapValue) ? yield* loader.decode(mapValue) : undefined
      const glyphOf = font.glyphs._tag === "Simple"
        ? simpleGlyph(embedded, font, (flags & 4) !== 0)
        : compositeGlyph(embedded, font, map)
      const unknown = font.glyphs._tag === "Composite" && !font.glyphs.unicode ? font.glyphs.unknownCMap : undefined
      return {
        font: font.widthsKnown ? font : {
          ...font,
          width: (code) => {
            const glyph = glyphOf(code)
            const width = glyph === undefined ? undefined : embedded.width(glyph)
            return width === undefined ? font.width(code) : width
          }
        },
        type3: undefined,
        vertical,
        problem: () => unknown === undefined ? undefined : `text in the font ${font.name}, in the encoding ${unknown}`,
        glyph: (code) => {
          const glyph = glyphOf(code)
          if (glyph === undefined && isBlank(font.text(code))) return undefined
          return { path: embedded.outline(glyph ?? 0), matrix: embedded.matrix }
        }
      }
    }

    const missing = describe(font.name, flags, descriptor, loader)
    const own = findFont === undefined ? undefined : yield* findFont(missing)
    const [plain] = own === undefined ? [] : yield* Effect.orElseSucceed(plainFonts(sourceBytes(own)), () => [])
    const given = plain === undefined ? undefined : readOutlines(plain)
    const name = standIn(missing)
    const outlines = given ?? substituteOf(name)
    const standard = given === undefined ? name : undefined

    /** The characters a code may stand for, the likeliest first. */
    const textsOf = (code: number): ReadonlyArray<string> => {
      if (font.glyphs._tag === "Composite") return [font.text(code)]
      const known = font.glyphs.nameOf(code)
      const encoded = known !== undefined
        ? glyphNameToText(known)
        : font.glyphs.charOf === undefined
        ? standardEncoding[code]
        : font.glyphs.charOf(code)
      // What a file says its text means is not always what it shows, so the encoding comes first
      return encoded === undefined || encoded === "\u0000" ? [font.text(code)] : [encoded, font.text(code)]
    }
    const findGlyph = (code: number): Found | undefined => {
      if (outlines === undefined) return undefined
      const plain = (from: Outlines | undefined, glyph: number | undefined): Found | undefined =>
        from === undefined || glyph === undefined ? undefined : { from, glyph, path: from.outline(glyph) }
      if (font.glyphs._tag === "Simple") {
        const known = font.glyphs.nameOf(code)
        if (standard === "ZapfDingbats") {
          dingbatNames ??= Str.split(" ")(zapfDingbatsNames)
          const found = outlines.byName(known ?? dingbatNames[code - 32] ?? "")
          if (found !== undefined) return plain(outlines, found)
        }
        const exact = known === undefined ? undefined : outlines.byName(known)
        if (exact !== undefined) return plain(outlines, exact)
        if (standard === "Symbol" && known === undefined) return plain(outlines, outlines.byCode(code))
      }
      for (const text of textsOf(code)) {
        if (Str.isEmpty(text)) continue
        const direct = outlines.byText(text) ?? outlines.byText(plainForms[text] ?? "")
        if (direct !== undefined) return plain(outlines, direct)
        const composed = composeLetter(outlines, text)
        if (composed !== undefined) return { from: outlines, glyph: composed.base, path: composed.path }
        // Greek letters and signs, which the other standard fonts lack
        const symbol = substituteOf("Symbol")
        const other = plain(symbol, symbol?.byText(text))
        if (other !== undefined) return other
      }
      return undefined
    }
    const found = new Map<number, Found | undefined>()
    const glyphFor = (code: number): Found | undefined => {
      if (!found.has(code)) found.set(code, findGlyph(code))
      return found.get(code)
    }
    return {
      // Without widths in the file, those of the stand-in fit it best
      font: font.widthsKnown ? font : {
        ...font,
        width: (code) => {
          const glyph = glyphFor(code)
          const width = glyph?.from.width(glyph.glyph)
          return glyph === undefined || width === undefined ? font.width(code) : width
        }
      },
      type3: undefined,
      vertical,
      problem: (code) => {
        if (own !== undefined && given === undefined) {
          return `the font found for ${fontLabel(font.name)}, which cannot be read`
        }
        if (glyphFor(code) !== undefined) return undefined
        const text = font.text(code)
        return (Str.isEmpty(text) ? font.glyphs._tag === "Composite" : !isBlank(text))
          ? `characters of the font ${fontLabel(font.name)}, which the file does not bring`
          : undefined
      },
      glyph: (code) => {
        const glyph = glyphFor(code)
        if (glyph === undefined) return undefined
        // A wider stand-in is narrowed to the room the file leaves
        const pictures = standard === "Symbol" || standard === "ZapfDingbats"
        const room = font.widthsKnown && !pictures ? font.width(code) : 0
        const width = glyph.from.width(glyph.glyph) ?? 0
        const narrow = room > 0 && width > room ? Math.max(0.5, room / width) : 1
        const m = glyph.from.matrix
        return {
          path: glyph.path,
          matrix: narrow === 1 ? m : [m[0] * narrow, m[1], m[2] * narrow, m[3], m[4] * narrow, m[5]]
        }
      }
    }
  })

/** A glyph of a font that stands in for one the file lacks. */
interface Found {
  readonly from: Outlines
  readonly glyph: number
  readonly path: Path
}

/** Characters that standard fonts lack, by one they have that looks the same. */
const plainForms: Readonly<Record<string, string>> = {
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

/** A name for messages, for a font without one. */
const fontLabel = (name: string): string => Str.isEmpty(name) ? "without a name" : name
