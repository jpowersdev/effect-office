import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Effect from "effect/Effect"
import * as Hex from "effect/encoding/Hex"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Result from "effect/Result"
import * as Str from "effect/String"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import { mirrored } from "./bidi.ts"
import { glyphNameToText } from "./glyphNames.ts"
import {
  calibriGlyphs,
  macRomanEncoding,
  standardEncoding,
  type StandardFontData,
  standardFontData,
  systemGlyphs,
  zapfDingbatsNames
} from "./pdfFontData.ts"
import { builtinEncoding, type StandardFontName } from "./pdfFonts.ts"
import {
  decodePdfString,
  decodePdfTextBytes,
  decodeStreamData,
  isArray,
  isDict,
  isName,
  isPdfDelimiter,
  isPdfWhitespace,
  isRef,
  isStream,
  isString,
  type PdfDict,
  type PdfStream,
  type PdfValue,
  ReadLimits,
  readPdfLiteralBytes,
  unescapePdfName
} from "./pdfObjects.ts"
import {
  attachMarks,
  type Drawn,
  hasRightToLeft,
  plainLetters,
  readLine,
  readPage,
  type Seen
} from "./pdfReadingOrder.ts"
import { joinUpright } from "./pdfUpright.ts"
import { bytesToBinaryString, utf16beDecode, winAnsiDecode } from "./text.ts"

// -- Matrices ---------------------------------------------------------------

type Matrix = readonly [number, number, number, number, number, number]

const identity: Matrix = [1, 0, 0, 1, 0, 0]

/** `a × b` in PDF's row-vector convention: apply `a`, then `b`. */
const multiply = (a: Matrix, b: Matrix): Matrix => [
  a[0] * b[0] + a[1] * b[2],
  a[0] * b[1] + a[1] * b[3],
  a[2] * b[0] + a[3] * b[2],
  a[2] * b[1] + a[3] * b[3],
  a[4] * b[0] + a[5] * b[2] + b[4],
  a[4] * b[1] + a[5] * b[3] + b[5]
]

const toMatrix = (values: ReadonlyArray<number>): Matrix | undefined =>
  values.length === 6 && Arr.every(values, Number.isFinite)
    ? [values[0]!, values[1]!, values[2]!, values[3]!, values[4]!, values[5]!]
    : undefined

const numbersOf = (loader: Pick<Loader, "resolve">, value: PdfValue | undefined): ReadonlyArray<number> => {
  const list = loader.resolve(value)
  return isArray(list)
    ? Arr.flatMap(list.items, (item) => {
      const number = loader.resolve(item)
      return typeof number === "number" ? [number] : []
    })
    : []
}

// -- Glyph names and encodings ------------------------------------------------

let dingbatCodes: ReadonlyMap<string, number> | undefined

/** The code of a ZapfDingbats glyph by its name, such as `a20` for a check mark. */
const dingbatCode = (name: string): number | undefined => {
  dingbatCodes ??= new Map(Arr.map(Str.split(" ")(zapfDingbatsNames), (n, i) => [n, i + 32] as const))
  return dingbatCodes.get(name)
}

const glyphRuns = (text: string): ReadonlyMap<number, string> => {
  const table = new Map<number, string>()
  for (const [, id, char, count] of Str.matchAll(/(\d+):([0-9a-f]+)(?:\+(\d+))?/g)(text)) {
    for (let i = 0; i < Number(count ?? 1); i++) {
      table.set(Number(id) + i, String.fromCharCode(Number.parseInt(char!, 16) + i))
    }
  }
  return table
}

let systemTables:
  | { readonly shared: ReadonlyMap<number, string>; readonly calibri: ReadonlyMap<number, string> }
  | undefined

/** The characters of a font's glyph ids, for fonts of Windows, whose ids are always the same. */
const systemGlyphTable = (name: string): ReadonlyMap<number, string> | undefined => {
  const calibri = /^calibri/i.test(name)
  if (!calibri && !/^(?:arial|times|courier ?new|verdana|tahoma|georgia|century ?gothic|helvetica)/i.test(name)) {
    return undefined
  }
  systemTables ??= { shared: glyphRuns(systemGlyphs), calibri: glyphRuns(calibriGlyphs) }
  return calibri ? systemTables.calibri : systemTables.shared
}

// In WinAnsiEncoding every unused code from 0x7f up is a bullet (ISO 32000-1, D.2, note 3)
const winAnsiChars = Str.replaceAll(/[\u007f-\u009f]/g, "\u2022")(
  winAnsiDecode(Uint8Array.from({ length: 256 }, (_, i) => i))
)

const baseEncodingChars = (name: string | undefined): string | undefined =>
  name === "WinAnsiEncoding"
    ? winAnsiChars
    : name === "MacRomanEncoding"
    ? macRomanEncoding
    : name === "StandardEncoding"
    ? standardEncoding
    : undefined

// Unicode presentation forms for Latin ligatures, spelled out as their letters.
const ligatures: Readonly<Record<string, string>> = {
  "\ufb00": "ff",
  "\ufb01": "fi",
  "\ufb02": "fl",
  "\ufb03": "ffi",
  "\ufb04": "ffl",
  "\ufb05": "st",
  "\ufb06": "st"
}

const ligatureForm = /[\ufb00-\ufb06]/

const expandLigatures = (text: string): string =>
  ligatureForm.test(text) ? Arr.join(Arr.map(Array.from(text), (c) => ligatures[c] ?? c), "") : text

/** The text of a glyph as people type it: ligatures and joined letter shapes as plain letters. */
export const typedText = (text: string): string => plainLetters(expandLigatures(text))

// -- CMaps ----------------------------------------------------------------------

interface CodeRange {
  readonly low: number
  readonly high: number
  readonly bytes: number
}

interface CMapRange {
  readonly low: number
  readonly high: number
  readonly start: string | number | ReadonlyArray<string>
}

interface CMap {
  readonly codespace: ReadonlyArray<CodeRange>
  readonly single: ReadonlyMap<number, string | number>
  readonly ranges: ReadonlyArray<CMapRange>
}

const decodeUtf16Hex = (hex: string): string => {
  const compact = Str.replace(/\s+/g, "")(hex)
  const padded = compact.length % 2 === 1 ? `0${compact}` : compact
  const decoded = Hex.decode(padded)
  if (Result.isFailure(decoded)) return ""
  const bytes = decoded.success
  if (bytes.length === 1) return String.fromCharCode(bytes[0]!)
  return utf16beDecode(bytes)
}

const hexValue = (hex: string): number => Number.parseInt(Str.replace(/\s+/g, "")(hex), 16)

const hexBytes = (hex: string): number => Math.max(1, Math.ceil(Str.replace(/\s+/g, "")(hex).length / 2))

const blocks = (text: string, name: string): ReadonlyArray<string> =>
  Arr.map(Array.from(Str.matchAll(new RegExp(`begin${name}([\\s\\S]*?)end${name}`, "g"))(text)), (m) => m[1] ?? "")

/** Parses a CMap stream: ToUnicode maps (bf entries) and CID encodings (cid entries). */
const parseCMap = (text: string): CMap => {
  const codespace: Array<CodeRange> = []
  const single = new Map<number, string | number>()
  const ranges: Array<CMapRange> = []
  for (const body of blocks(text, "codespacerange")) {
    for (const m of Str.matchAll(/<([0-9a-fA-F\s]+)>\s*<([0-9a-fA-F\s]+)>/g)(body)) {
      codespace.push({ low: hexValue(m[1]!), high: hexValue(m[2]!), bytes: hexBytes(m[1]!) })
    }
  }
  for (const body of blocks(text, "bfchar")) {
    for (const m of Str.matchAll(/<([0-9a-fA-F\s]+)>\s*<([0-9a-fA-F\s]*)>/g)(body)) {
      single.set(hexValue(m[1]!), decodeUtf16Hex(m[2]!))
    }
  }
  for (const body of blocks(text, "bfrange")) {
    const pattern = /<([0-9a-fA-F\s]+)>\s*<([0-9a-fA-F\s]+)>\s*(?:<([0-9a-fA-F\s]*)>|\[([^\]]*)\])/g
    for (const m of Str.matchAll(pattern)(body)) {
      const low = hexValue(m[1]!)
      const high = hexValue(m[2]!)
      if (m[3] !== undefined) {
        ranges.push({ low, high, start: decodeUtf16Hex(m[3]) })
      } else {
        const list = Arr.map(Array.from(Str.matchAll(/<([0-9a-fA-F\s]*)>/g)(m[4] ?? "")), (h) => decodeUtf16Hex(h[1]!))
        ranges.push({ low, high, start: list })
      }
    }
  }
  for (const body of blocks(text, "cidchar")) {
    for (const m of Str.matchAll(/<([0-9a-fA-F\s]+)>\s*(\d+)/g)(body)) single.set(hexValue(m[1]!), Number(m[2]))
  }
  for (const body of blocks(text, "cidrange")) {
    for (const m of Str.matchAll(/<([0-9a-fA-F\s]+)>\s*<([0-9a-fA-F\s]+)>\s*(\d+)/g)(body)) {
      ranges.push({ low: hexValue(m[1]!), high: hexValue(m[2]!), start: Number(m[3]) })
    }
  }
  return { codespace, single, ranges }
}

const lookupCMap = (cmap: CMap, code: number): string | number | undefined => {
  const direct = cmap.single.get(code)
  if (direct !== undefined) return direct
  for (let i = cmap.ranges.length - 1; i >= 0; i--) {
    const range = cmap.ranges[i]!
    if (!Num.between(code, { minimum: range.low, maximum: range.high })) continue
    const offset = code - range.low
    if (typeof range.start === "number") return range.start + offset
    if (typeof range.start === "string") {
      const start = range.start
      return Option.match(Str.charCodeAt(start.length - 1)(start), {
        onNone: () => "",
        onSome: (last) => Str.slice(0, -1)(start) + String.fromCharCode(last + offset)
      })
    }
    return range.start[offset]
  }
  return undefined
}

// -- Fonts -----------------------------------------------------------------

export interface Font {
  /** Splits a string's bytes into character codes. */
  readonly codes: (bytes: Uint8Array) => ReadonlyArray<readonly [code: number, length: number]>
  readonly text: (code: number) => string
  /** Advance width in text space for a font size of 1. */
  readonly width: (code: number) => number
  /** Whether `width` comes from the file or from known metrics rather than a guess. */
  readonly widthsKnown: boolean
  /** The base font name, without a subset prefix. */
  readonly name: string
  /** Ascent above the baseline and descent below it (negative), for a font size of 1. */
  readonly ascent: number
  readonly descent: number
  /** How the font's codes lead to its glyphs, for drawing them. */
  readonly glyphs: GlyphLookup
}

export type GlyphLookup =
  | {
    readonly _tag: "Simple"
    /** The glyph name the file gives a code in its list of differences. */
    readonly nameOf: (code: number) => string | undefined
    /** The character of a code in the encoding the file names, when it names one. */
    readonly charOf: ((code: number) => string | undefined) | undefined
  }
  | {
    readonly _tag: "Composite"
    readonly cidOf: (code: number) => number
    /** Whether codes are Unicode values, whose character ids are not known. */
    readonly unicode: boolean
    /** The name of a predefined CMap that is not known, so that `cidOf` is a guess. */
    readonly unknownCMap: string | undefined
    /** For text written downwards, how far a glyph moves the text and where its own origin is. */
    readonly vertical: ((code: number) => Vertical) | undefined
  }

/** For a font size of 1: the advance, and the glyph's origin for downward text from its usual one. */
export interface Vertical {
  readonly advance: number
  readonly x: number
  readonly y: number
}

/** A font's name and vertical extent, from its descriptor, else its standard metrics, else a guess. */
const fontFace = (
  loader: Loader,
  baseFont: string,
  descriptor: PdfValue | undefined,
  family: StandardFontName | undefined
): Pick<Font, "name" | "ascent" | "descent"> => {
  const name = Str.replace(/^[A-Z]{6}\+/, "")(baseFont)
  const metric = (key: string): number | undefined => {
    const value = isDict(descriptor) ? loader.resolve(descriptor.entries.get(key)) : undefined
    return typeof value === "number" && Number.isFinite(value) ? value / 1000 : undefined
  }
  const standard = family === undefined ? undefined : standardFontData[family]
  const ascent = metric("Ascent")
  const descent = metric("Descent")
  return {
    name,
    ascent: ascent !== undefined && ascent > 0 ? ascent : standard === undefined ? 0.8 : standard.ascender / 1000,
    descent: descent !== undefined && descent < 0 ? descent : standard === undefined ? -0.2 : standard.descender / 1000
  }
}

const singleByteCodes = (bytes: Uint8Array): ReadonlyArray<readonly [number, number]> =>
  Arr.map(Array.from(bytes), (b) => [b, 1] as const)

const twoByteCodes = (bytes: Uint8Array): ReadonlyArray<readonly [number, number]> => {
  const out: Array<readonly [number, number]> = []
  for (let i = 0; i + 1 < bytes.length; i += 2) out.push([(bytes[i]! << 8) | bytes[i + 1]!, 2])
  return out
}

const codespaceCodes = (codespace: ReadonlyArray<CodeRange>) => (bytes: Uint8Array) => {
  const out: Array<readonly [number, number]> = []
  let i = 0
  while (i < bytes.length) {
    let matched = false
    let code = 0
    for (let n = 1; n <= 4 && i + n <= bytes.length; n++) {
      code = (code << 8) | bytes[i + n - 1]!
      if (Arr.some(codespace, (r) => r.bytes === n && Num.between(code, { minimum: r.low, maximum: r.high }))) {
        out.push([code, n])
        i += n
        matched = true
        break
      }
    }
    if (!matched) {
      out.push([bytes[i]!, 1])
      i++
    }
  }
  return out
}

const standardWidthTables = new Map<StandardFontName, ReadonlyMap<string, number>>()

/** Widths of a standard font by character, or for Symbol and ZapfDingbats by code. */
const standardWidths = (name: StandardFontName): ReadonlyMap<string, number> => {
  const cached = standardWidthTables.get(name)
  if (cached !== undefined) return cached
  const data: StandardFontData = standardFontData[name]
  const keys = data.codes === undefined ? Array.from(data.chars) : Arr.map(data.codes, (code) => String(code))
  const table = new Map(Arr.map(keys, (key, i) => [key, data.widths[i]!] as const))
  standardWidthTables.set(name, table)
  return table
}

/** The standard 14 font a base font name stands for. */
const standardFamily = (baseFont: string): StandardFontName | undefined => {
  const name = Str.replace(/^[A-Z]{6}\+/, "")(baseFont)
  if (/^symbol$/i.test(name)) return "Symbol"
  if (/^zapfdingbats$/i.test(name)) return "ZapfDingbats"
  const bold = /bold|black|heavy/i.test(name)
  const italic = /italic|oblique/i.test(name)
  if (/courier|mono/i.test(name)) return "Courier"
  if (/times/i.test(name)) {
    return bold && italic ? "Times-BoldItalic" : bold ? "Times-Bold" : italic ? "Times-Italic" : "Times-Roman"
  }
  if (/helvetica|arial/i.test(name)) return bold ? "Helvetica-Bold" : "Helvetica"
  return undefined
}

export interface Loader {
  readonly resolve: (value: PdfValue | undefined) => PdfValue | undefined
  readonly decode: (stream: PdfStream) => Effect.Effect<Uint8Array, OfficeError>
}

const loadToUnicode = (loader: Loader, dict: PdfDict): Effect.Effect<CMap | undefined, OfficeError> =>
  Effect.gen(function*() {
    const stream = loader.resolve(dict.entries.get("ToUnicode"))
    // Codes that are Unicode values already
    if (isName(stream) && Str.startsWith("Identity")(stream.value)) {
      return { codespace: [], single: new Map(), ranges: [{ low: 0, high: 0xffff, start: "\u0000" }] }
    }
    if (!isStream(stream)) return undefined
    const bytes = yield* loader.decode(stream)
    return parseCMap(bytesToBinaryString(bytes))
  })

let symbolCodes: ReadonlyMap<string, number> | undefined

/** The code that shows a character in the standard Symbol font. */
const symbolCode = (char: string): number | undefined => {
  symbolCodes ??= new Map(
    Arr.map([...builtinEncoding("Symbol")], ([code, known]) => [Str.normalize("NFKC")(known), code] as const)
  )
  return symbolCodes.get(Str.normalize("NFKC")(char))
}

const loadSimpleFont = (loader: Loader, dict: PdfDict): Effect.Effect<Font, OfficeError> =>
  Effect.gen(function*() {
    const subtype = loader.resolve(dict.entries.get("Subtype"))
    const baseFontValue = loader.resolve(dict.entries.get("BaseFont"))
    const baseFont = isName(baseFontValue) ? baseFontValue.value : ""
    const toUnicode = yield* loadToUnicode(loader, dict)

    const encoding = loader.resolve(dict.entries.get("Encoding"))
    const baseName = isName(encoding)
      ? encoding.value
      : isDict(encoding)
      ? (() => {
        const base = loader.resolve(encoding.entries.get("BaseEncoding"))
        return isName(base) ? base.value : undefined
      })()
      : undefined
    const family = standardFamily(baseFont)
    const builtin = baseName === undefined && (family === "Symbol" || family === "ZapfDingbats")
      ? builtinEncoding(family)
      : undefined
    const base = builtin === undefined
      ? Array.from(baseEncodingChars(baseName) ?? standardEncoding)
      : Arr.makeBy(256, (code) => builtin.get(code) ?? "\u0000")
    const differences = new Map<number, string>()
    if (isDict(encoding)) {
      const list = loader.resolve(encoding.entries.get("Differences"))
      if (isArray(list)) {
        let code = 0
        for (const item of list.items) {
          if (typeof item === "number") code = item
          else if (isName(item)) differences.set(code++, item.value)
        }
      }
    }

    const fontMatrix = toMatrix(numbersOf(loader, dict.entries.get("FontMatrix")))
    const glyphScale = isName(subtype) && subtype.value === "Type3" ? (fontMatrix?.[0] ?? 0.001) : 0.001
    const firstChar = loader.resolve(dict.entries.get("FirstChar"))
    const widths = numbersOf(loader, dict.entries.get("Widths"))
    const descriptor = loader.resolve(dict.entries.get("FontDescriptor"))
    const missingValue = isDict(descriptor) ? loader.resolve(descriptor.entries.get("MissingWidth")) : undefined
    const missing = typeof missingValue === "number" && missingValue > 0 ? missingValue : undefined

    /** The character the encoding gives a code, whatever the file says it means. */
    const encoded = (code: number): string => {
      const name = differences.get(code)
      if (name !== undefined) {
        const dingbat = family === "ZapfDingbats" ? dingbatCode(name) : undefined
        if (dingbat !== undefined) return builtinEncoding("ZapfDingbats").get(dingbat) ?? ""
        return glyphNameToText(name) ?? ""
      }
      const char = base[code]
      return char === undefined || char === "\u0000" ? "" : char
    }
    const text = (code: number): string => {
      const mapped = toUnicode === undefined ? undefined : lookupCMap(toUnicode, code)
      return typeof mapped === "string" ? mapped : encoded(code)
    }

    const first = typeof firstChar === "number" ? firstChar : 0
    const width = (code: number): number => {
      const fromFile = widths[code - first]
      if (fromFile !== undefined) return fromFile * glyphScale
      if (missing !== undefined) return missing * glyphScale
      // A code outside the widths a file gives has none
      if (widths.length > 0) return 0
      if (family === "Symbol" || family === "ZapfDingbats") {
        const name = differences.get(code)
        const known = name === undefined
          ? code
          : family === "Symbol"
          ? symbolCode(encoded(code)) ?? code
          : dingbatCode(name) ?? code
        return (standardWidths(family).get(String(known)) ?? 500) / 1000
      }
      if (family !== undefined) {
        const table = standardWidths(family)
        return (table.get(encoded(code)) ?? table.get(" ") ?? 500) / 1000
      }
      return 0.5
    }

    return {
      codes: singleByteCodes,
      text,
      width,
      widthsKnown: widths.length > 0 || family !== undefined,
      glyphs: {
        _tag: "Simple",
        nameOf: (code) => differences.get(code),
        charOf: baseEncodingChars(baseName) === undefined ? undefined : (code) => {
          const char = base[code]
          return char === "\u0000" ? undefined : char
        }
      },
      ...fontFace(loader, baseFont, descriptor, family)
    }
  })

/** Visits the glyphs from one number to another, of the 65,536 that a font can have. */
const cidRanges = () => {
  // A damaged or hostile file can repeat wide ranges without end
  let left = 1 << 20
  return (first: number, last: number, visit: (cid: number) => void): void => {
    const end = Math.min(last, 0xffff)
    for (let cid = Math.max(0, Math.ceil(first)); cid <= end && left > 0; cid++, left--) visit(cid)
  }
}

/** Reads the metrics a font has for text written downwards. */
const readVerticals = (loader: Loader, cidFont: PdfDict, widthOf: (cid: number) => number) => {
  const [originY = 880, defaultAdvance = -1000] = numbersOf(loader, cidFont.entries.get("DW2"))
  const own = new Map<number, Vertical>()
  const forEachCid = cidRanges()
  const list = loader.resolve(cidFont.entries.get("W2"))
  const items = isArray(list) ? Arr.map(list.items, (item) => loader.resolve(item)) : []
  const set = (cid: number, [advance = 0, x = 0, y = 0]: ReadonlyArray<number>) =>
    own.set(cid, { advance: advance / 1000, x: x / 1000, y: y / 1000 })
  let i = 0
  while (i < items.length) {
    const start = items[i]
    const next = items[i + 1]
    if (typeof start !== "number") break
    if (isArray(next)) {
      const values = numbersOf(loader, next)
      for (let k = 0; k + 2 < values.length; k += 3) set(start + k / 3, values.slice(k, k + 3))
      i += 2
    } else if (typeof next === "number") {
      const values = Arr.filter(items.slice(i + 2, i + 5), (item): item is number => typeof item === "number")
      forEachCid(start, next, (cid) => set(cid, values))
      i += 5
    } else break
  }
  return (cid: number): Vertical =>
    own.get(cid) ?? { advance: defaultAdvance / 1000, x: widthOf(cid) / 2000, y: originY / 1000 }
}

const loadType0Font = (loader: Loader, dict: PdfDict): Effect.Effect<Font, OfficeError> =>
  Effect.gen(function*() {
    const toUnicode = yield* loadToUnicode(loader, dict)
    const encoding = loader.resolve(dict.entries.get("Encoding"))
    const encodingName = isName(encoding) ? encoding.value : undefined
    const embedded = isStream(encoding)
      ? yield* loader.decode(encoding).pipe(Effect.map((bytes) => parseCMap(bytesToBinaryString(bytes))))
      : undefined
    // UCS-2 and UTF-16 CMaps use the Unicode value itself as the character code.
    const unicodeCodes = encodingName !== undefined && /UCS2|UTF16/.test(encodingName)

    const codes = embedded !== undefined && embedded.codespace.length > 0
      ? codespaceCodes(embedded.codespace)
      : twoByteCodes
    const cidOf = (code: number): number => {
      if (embedded === undefined) return code
      const cid = lookupCMap(embedded, code)
      // Some files write their encoding as if it led to Unicode
      return typeof cid === "number" ? cid : cid === undefined ? 0 : Option.getOrElse(Str.codePointAt(0)(cid), () => 0)
    }

    const descendants = loader.resolve(dict.entries.get("DescendantFonts"))
    const cidFont = isArray(descendants) ? loader.resolve(descendants.items[0]) : undefined
    const dwValue = isDict(cidFont) ? loader.resolve(cidFont.entries.get("DW")) : undefined
    const defaultWidth = typeof dwValue === "number" ? dwValue : 1000
    const widths = new Map<number, number>()
    const w = isDict(cidFont) ? loader.resolve(cidFont.entries.get("W")) : undefined
    if (isArray(w)) {
      const items = Arr.map(w.items, (item) => loader.resolve(item))
      const forEachCid = cidRanges()
      let i = 0
      while (i < items.length) {
        const start = items[i]
        const next = items[i + 1]
        if (typeof start !== "number") break
        if (isArray(next)) {
          for (const [k, value] of numbersOf(loader, next).entries()) widths.set(start + k, value)
          i += 2
        } else if (typeof next === "number" && typeof items[i + 2] === "number") {
          const value = items[i + 2] as number
          forEachCid(start, next, (cid) => widths.set(cid, value))
          i += 3
        } else {
          break
        }
      }
    }

    const baseFontValue = loader.resolve(dict.entries.get("BaseFont"))
    const descriptor = isDict(cidFont) ? loader.resolve(cidFont.entries.get("FontDescriptor")) : undefined
    const face = fontFace(loader, isName(baseFontValue) ? baseFontValue.value : "", descriptor, undefined)
    const isIdentity = encodingName !== undefined && Str.startsWith("Identity")(encodingName)
    const isEmbedded = isDict(descriptor) &&
      Arr.some(["FontFile", "FontFile2", "FontFile3"], (key) => descriptor.entries.has(key))
    const glyphMap = isDict(cidFont) ? loader.resolve(cidFont.entries.get("CIDToGIDMap")) : undefined
    const system = isIdentity && !isEmbedded && !isStream(glyphMap) ? systemGlyphTable(face.name) : undefined

    const writingMode = isStream(encoding) ? loader.resolve(encoding.dict.entries.get("WMode")) : undefined
    const vertical = writingMode === 1 || (encodingName !== undefined && Str.endsWith("V")(encodingName))
    const verticals = vertical && isDict(cidFont)
      ? readVerticals(loader, cidFont, (cid) => widths.get(cid) ?? defaultWidth)
      : undefined
    return {
      ...face,
      codes,
      text: (code) => {
        const mapped = toUnicode === undefined ? undefined : lookupCMap(toUnicode, code)
        if (typeof mapped === "string") return mapped
        if (unicodeCodes) return String.fromCharCode(code)
        return system?.get(code) ?? ""
      },
      width: (code) => (widths.get(cidOf(code)) ?? defaultWidth) / 1000,
      widthsKnown: true,
      glyphs: {
        _tag: "Composite",
        cidOf,
        unicode: unicodeCodes,
        unknownCMap: encodingName === undefined || /^Identity-[HV]$/.test(encodingName) ? undefined : encodingName,
        vertical: verticals === undefined ? undefined : (code) => verticals(cidOf(code))
      }
    }
  })

export const fallbackFont: Font = {
  codes: singleByteCodes,
  text: (code) => winAnsiChars[code] ?? "",
  width: () => 0.5,
  widthsKnown: false,
  name: "",
  ascent: 0.8,
  descent: -0.2,
  glyphs: { _tag: "Simple", nameOf: () => undefined, charOf: (code) => winAnsiChars[code] }
}

export const loadFont = (loader: Loader, value: PdfValue | undefined): Effect.Effect<Font, OfficeError> => {
  const dict = loader.resolve(value)
  if (!isDict(dict)) return Effect.succeed(fallbackFont)
  const subtype = loader.resolve(dict.entries.get("Subtype"))
  return isName(subtype) && subtype.value === "Type0" ? loadType0Font(loader, dict) : loadSimpleFont(loader, dict)
}

// -- Content streams ------------------------------------------------------------

export type StreamToken =
  | { readonly _tag: "Bytes"; readonly bytes: Uint8Array }
  | { readonly _tag: "Name"; readonly value: string }
  | { readonly _tag: "Number"; readonly value: number }
  | { readonly _tag: "Array"; readonly items: ReadonlyArray<StreamToken> }
  | { readonly _tag: "Dict"; readonly entries: ReadonlyMap<string, StreamToken> }
  | { readonly _tag: "Op"; readonly name: string; readonly data?: Uint8Array }

const isTokenEnd = (b: number): boolean => isPdfWhitespace(b) || isPdfDelimiter(b)

export const tokenizeStream = (data: Uint8Array): ReadonlyArray<StreamToken> => {
  const tokens: Array<StreamToken> = []
  let pos = 0

  const skipSpace = () => {
    while (pos < data.length) {
      const b = data[pos]!
      if (isPdfWhitespace(b)) {
        pos++
      } else if (b === 0x25) {
        while (pos < data.length && data[pos] !== 0x0a && data[pos] !== 0x0d) pos++
      } else {
        break
      }
    }
  }

  const readLiteral = (): Uint8Array => {
    const [bytes, nextPos] = readPdfLiteralBytes(data, pos)
    pos = nextPos
    return bytes
  }

  const readHex = (): Uint8Array => {
    pos++
    let hex = ""
    while (pos < data.length && data[pos] !== 0x3e) {
      const b = data[pos++]!
      if (
        Num.between(b, { minimum: 0x30, maximum: 0x39 }) ||
        Num.between(b, { minimum: 0x41, maximum: 0x46 }) ||
        Num.between(b, { minimum: 0x61, maximum: 0x66 })
      ) {
        hex += String.fromCharCode(b)
      }
    }
    if (pos < data.length) pos++
    if (hex.length % 2 === 1) hex += "0"
    const decoded = Hex.decode(hex)
    return Result.isSuccess(decoded) ? decoded.success : new Uint8Array()
  }

  // Inline image data (between ID and EI) is binary; read up to the EI that ends it.
  const readInlineImage = (): Uint8Array => {
    pos++
    const start = pos
    while (pos + 1 < data.length) {
      if (
        data[pos] === 0x45 && data[pos + 1] === 0x49 && isPdfWhitespace(data[pos - 1]!) &&
        (pos + 2 >= data.length || isTokenEnd(data[pos + 2]!))
      ) {
        const image = data.subarray(start, pos - 1)
        pos += 2
        return image
      }
      pos++
    }
    const image = data.subarray(start)
    pos = data.length
    return image
  }

  const readToken = (): StreamToken | undefined => {
    skipSpace()
    if (pos >= data.length) return undefined
    const b = data[pos]!
    if (b === 0x28) return { _tag: "Bytes", bytes: readLiteral() }
    if (b === 0x3c) {
      if (data[pos + 1] === 0x3c) {
        pos += 2
        const items: Array<StreamToken> = []
        while (pos < data.length) {
          skipSpace()
          if (data[pos] === 0x3e) {
            pos += data[pos + 1] === 0x3e ? 2 : 1
            break
          }
          const item = readToken()
          if (item === undefined) break
          items.push(item)
        }
        return { _tag: "Dict", entries: inlineEntries(items) }
      }
      return { _tag: "Bytes", bytes: readHex() }
    }
    if (b === 0x5b) {
      pos++
      const items: Array<StreamToken> = []
      while (pos < data.length) {
        skipSpace()
        if (data[pos] === 0x5d) {
          pos++
          break
        }
        const item = readToken()
        if (item === undefined) break
        items.push(item)
      }
      return { _tag: "Array", items }
    }
    if (b === 0x2f) {
      pos++
      let name = ""
      while (pos < data.length && !isTokenEnd(data[pos]!)) name += String.fromCharCode(data[pos++]!)
      return { _tag: "Name", value: unescapePdfName(name) }
    }
    let word = ""
    while (pos < data.length && !isTokenEnd(data[pos]!)) word += String.fromCharCode(data[pos++]!)
    if (word.length === 0) {
      pos++
      return readToken()
    }
    const parsed = Num.parse(word)
    if (Option.isSome(parsed)) return { _tag: "Number", value: parsed.value }
    if (word === "ID") return { _tag: "Op", name: word, data: readInlineImage() }
    return { _tag: "Op", name: word }
  }

  while (pos < data.length) {
    const tok = readToken()
    if (tok === undefined) break
    tokens.push(tok)
  }
  return tokens
}

/**
 * One drawn character code, in page space: where it starts, where its own width ends
 * (which also gives the baseline direction), the character and word spacing added after
 * it, and the font size it was drawn at.
 */
export interface Glyph {
  readonly text: string
  readonly x: number
  readonly y: number
  readonly endX: number
  readonly endY: number
  /** One text space unit up from the baseline, in page space: the glyph's vertical direction and size. */
  readonly upX: number
  readonly upY: number
  readonly spacing: number
  readonly size: number
  readonly widthsKnown: boolean
  readonly font: Font
}

interface TextState {
  readonly charSpacing: number
  readonly wordSpacing: number
  readonly scale: number
  readonly leading: number
  readonly rise: number
  readonly font: Font
  readonly fontSize: number
}

interface GraphicsState {
  readonly ctm: Matrix
  readonly text: TextState
}

const maxFormDepth = 12

/**
 * An image a page paints: the matrix that maps the unit square onto it in page space, its
 * size in pixels and how it is stored. `data` is the image's bytes as the file stores
 * them, still encoded with `filters`.
 */
export interface PaintedImage {
  readonly name: string | undefined
  readonly inline: boolean
  readonly ctm: Matrix
  readonly pixelWidth: number
  readonly pixelHeight: number
  readonly bitsPerComponent: number | undefined
  readonly colorSpace: string | undefined
  readonly mask: boolean
  readonly filters: ReadonlyArray<string>
  readonly data: Uint8Array
}

export const filterNames: Readonly<Record<string, string>> = {
  AHx: "ASCIIHexDecode",
  A85: "ASCII85Decode",
  LZW: "LZWDecode",
  Fl: "FlateDecode",
  RL: "RunLengthDecode",
  CCF: "CCITTFaxDecode",
  DCT: "DCTDecode"
}

export const colorSpaceNames: Readonly<Record<string, string>> = {
  G: "DeviceGray",
  RGB: "DeviceRGB",
  CMYK: "DeviceCMYK",
  I: "Indexed"
}

/** An inline image dictionary's entries, from the operands between BI and ID. */
export const inlineEntries = (operands: ReadonlyArray<StreamToken>): ReadonlyMap<string, StreamToken> => {
  const entries = new Map<string, StreamToken>()
  for (let i = 0; i + 1 < operands.length; i += 2) {
    const key = operands[i]!
    if (key._tag === "Name") entries.set(key.value, operands[i + 1]!)
  }
  return entries
}

const tokenNames = (token: StreamToken | undefined): ReadonlyArray<string> =>
  token?._tag === "Name"
    ? [token.value]
    : token?._tag === "Array"
    ? Arr.flatMap(token.items, (item) => item._tag === "Name" ? [item.value] : [])
    : []

const inlineImage = (operands: ReadonlyArray<StreamToken>, data: Uint8Array, ctm: Matrix): PaintedImage => {
  const entries = inlineEntries(operands)
  const get = (short: string, long: string) => entries.get(short) ?? entries.get(long)
  const number = (short: string, long: string) => {
    const token = get(short, long)
    return token?._tag === "Number" ? token.value : undefined
  }
  const mask = get("IM", "ImageMask")
  const space = tokenNames(get("CS", "ColorSpace"))[0]
  return {
    name: undefined,
    inline: true,
    ctm,
    pixelWidth: number("W", "Width") ?? 0,
    pixelHeight: number("H", "Height") ?? 0,
    bitsPerComponent: number("BPC", "BitsPerComponent"),
    colorSpace: space === undefined ? undefined : colorSpaceNames[space] ?? space,
    mask: mask?._tag === "Op" && mask.name === "true",
    filters: Arr.map(tokenNames(get("F", "Filter")), (name) => filterNames[name] ?? name),
    data
  }
}

/** The text that marked content says it stands for, in its own dictionary or one of the page's. */
const actualText = (
  operand: StreamToken | undefined,
  properties: PdfValue | undefined,
  resolve: (value: PdfValue | undefined) => PdfValue | undefined
): string | undefined => {
  if (operand?._tag === "Dict") {
    const value = operand.entries.get("ActualText")
    return value?._tag === "Bytes" ? decodePdfTextBytes(value.bytes) : undefined
  }
  if (operand?._tag !== "Name" || !isDict(properties)) return undefined
  const dict = resolve(properties.entries.get(operand.value))
  const value = isDict(dict) ? resolve(dict.entries.get("ActualText")) : undefined
  return isString(value) ? decodePdfString(value) : undefined
}

/** A glyph's place along its own baseline and up from it, in page space. */
const drawnAt = (glyph: Glyph, text: string): Drawn => {
  const length = Math.hypot(glyph.upX, glyph.upY)
  const [ux, uy] = length > 0 ? [glyph.upY / length, -glyph.upX / length] : [1, 0]
  const from = glyph.x * ux + glyph.y * uy
  const to = glyph.endX * ux + glyph.endY * uy
  return {
    text,
    from: Math.min(from, to),
    to: Math.max(from, to),
    up: glyph.y * ux - glyph.x * uy,
    size: glyph.size
  }
}

const withoutSpace = (text: string) => Str.replaceAll(/\s/g, "")(text)

/**
 * Gives glyphs the text that the file says they stand for. They become one glyph, unless
 * each already has its own part of the text.
 */
const standFor = (glyphs: ReadonlyArray<Glyph>, actual: string): ReadonlyArray<Glyph> => {
  const withText = Arr.filter(glyphs, (glyph) => glyph.text.length > 0)
  const text = typedText(actual)
  const first = glyphs[0]
  // Chrome says what a space is only here, not in the font
  const isUnknown = Arr.every(withText, (glyph) => /^[\u0001-\u001f]+$/.test(glyph.text))
  if (first !== undefined && isUnknown && /^\s+$/.test(text)) return [{ ...first, text: " " }]
  // A hyphen at the end of a line stands for a soft one: keep what the page shows
  if (first === undefined || withoutSpace(Str.replaceAll("\u00ad", "")(text)).length === 0) return withText
  const drawn = Arr.map(glyphs, (glyph) => drawnAt(glyph, typedText(glyph.text)))
  const shown = withoutSpace(Arr.join(Arr.map(drawn, (item) => item.text), ""))
  // A bracket in text from right to left stands for the one that looks the other way
  if (shown === withoutSpace(text) || (glyphs.length === 1 && mirrored(shown) === text)) return withText
  const start = drawn[0]!
  const line = Arr.filter(drawn, (item) => Math.abs(item.up - start.up) < start.size * 0.9)
  if (line.length < drawn.length && withText.length > 0) return withText
  const chars = Array.from(text)
  if (chars.length === glyphs.length && line.length === drawn.length && !hasRightToLeft(text)) {
    return Arr.map(glyphs, (glyph, i) => ({ ...glyph, text: chars[i]! }))
  }
  let widest = 0
  for (let i = 1; i < line.length; i++) {
    if (line[i]!.to - line[i]!.from > line[widest]!.to - line[widest]!.from) widest = i
  }
  const glyph = glyphs[drawn.indexOf(line[widest]!)]!
  const base = line[widest]!
  const width = base.to - base.from
  const from = Arr.reduce(line, base.from, (least, item) => Math.min(least, item.from))
  const to = Arr.reduce(line, base.to, (most, item) => Math.max(most, item.to))
  const length = Math.hypot(glyph.upX, glyph.upY)
  // A glyph without width says nothing about the way its line runs
  const [ux, uy] = width > 0
    ? [(glyph.endX - glyph.x) / width, (glyph.endY - glyph.y) / width]
    : [glyph.upY / length, -glyph.upX / length]
  const backward = ux * glyph.upY - uy * glyph.upX < 0
  const lead = backward ? to - base.to : base.from - from
  const x = glyph.x - ux * lead
  const y = glyph.y - uy * lead
  return [{ ...glyph, text, x, y, endX: x + ux * (to - from), endY: y + uy * (to - from) }]
}

/** Interprets a page's content streams and lists every glyph it draws. */
export const extractPageGlyphs = (
  objects: ReadonlyMap<number, PdfValue>,
  pageId: number,
  inheritedResources?: PdfValue
): Effect.Effect<ReadonlyArray<Glyph>, OfficeError> =>
  Effect.map(interpretPage(objects, pageId, inheritedResources), (page) => page.glyphs)

const pageTooLarge = (what: string) =>
  OfficeError.make({
    reason: Unsupported.make({ message: `A PDF page draws ${what}. Raise Pdf.ReadLimits to read it` })
  })

/** Interprets a page's content streams and lists every glyph and image it draws. */
export const interpretPage = (
  objects: ReadonlyMap<number, PdfValue>,
  pageId: number,
  inheritedResources?: PdfValue
): Effect.Effect<
  { readonly glyphs: ReadonlyArray<Glyph>; readonly images: ReadonlyArray<PaintedImage> },
  OfficeError
> =>
  Effect.gen(function*() {
    const images: Array<PaintedImage> = []
    const pageDict = objects.get(pageId)
    if (!isDict(pageDict)) return { glyphs: [], images }

    const resolve = (value: PdfValue | undefined): PdfValue | undefined => {
      let current = value
      for (let i = 0; i < 32 && isRef(current); i++) current = objects.get(current.id)
      return isRef(current) ? undefined : current
    }
    const loader: Loader = { resolve, decode: decodeStreamData }
    const fonts = new Map<PdfValue, Font>()
    const glyphs: Array<Glyph> = []
    const { maxPageItems, maxStreamBytes } = yield* ReadLimits
    let formCount = 0
    let contentSize = 0

    const contentBytes = (value: PdfValue | undefined): Effect.Effect<Uint8Array, OfficeError> =>
      Effect.gen(function*() {
        const resolved = resolve(value)
        const parts = isArray(resolved) ? resolved.items : value === undefined ? [] : [value]
        const chunks: Array<Uint8Array> = []
        for (const part of parts) {
          const stream = resolve(part)
          if (!isStream(stream)) continue
          const bytes = yield* decodeStreamData(stream)
          chunks.push(bytes)
        }
        return Bytes.concat(Arr.intersperse(chunks, new Uint8Array([0x0a])))
      })

    const run = (
      data: Uint8Array,
      resources: PdfValue | undefined,
      initial: GraphicsState,
      forms: ReadonlySet<PdfValue>
    ): Effect.Effect<void, OfficeError> =>
      Effect.gen(function*() {
        contentSize += data.length
        if (contentSize > maxStreamBytes) return yield* pageTooLarge(`more than ${maxStreamBytes} bytes of content`)
        const resourceDict = resolve(resources)
        const fontDict = isDict(resourceDict) ? resolve(resourceDict.entries.get("Font")) : undefined
        const properties = isDict(resourceDict) ? resolve(resourceDict.entries.get("Properties")) : undefined
        const xObjects = isDict(resourceDict) ? resolve(resourceDict.entries.get("XObject")) : undefined
        const stack: Array<GraphicsState> = []
        let state = initial
        let tm: Matrix = identity
        let lm: Matrix = identity
        let operands: Array<StreamToken> = []
        let inInlineImage = false
        // The marked content that is open: the text that stands for it, and its first glyph
        const marked: Array<{ readonly text: string; readonly start: number } | undefined> = []
        let replacements = 0

        const num = (i: number): number => {
          const tok = operands[i]
          return tok?._tag === "Number" ? tok.value : 0
        }
        const setText = (patch: Partial<TextState>) => {
          state = { ...state, text: { ...state.text, ...patch } }
        }
        const moveLine = (tx: number, ty: number) => {
          lm = multiply([1, 0, 0, 1, tx, ty], lm)
          tm = lm
        }
        const show = (bytes: Uint8Array) => {
          const { charSpacing, font, fontSize, rise, scale, wordSpacing } = state.text
          for (const [code, length] of font.codes(bytes)) {
            const m = multiply(tm, state.ctm)
            const trm = multiply([fontSize * scale, 0, 0, fontSize, 0, rise], m)
            const glyphWidth = font.width(code) * fontSize * scale
            const extra = charSpacing + (length === 1 && code === 32 ? wordSpacing : 0)
            const down = font.glyphs._tag === "Composite" ? font.glyphs.vertical?.(code) : undefined
            const spacing = down === undefined ? extra * scale : -extra
            const advance = glyphWidth + spacing
            // Some programs map a glyph that is only part of a letter to U+0000
            const text = Str.replaceAll("\u0000", "")(font.text(code))
            if (glyphs.length + images.length + formCount > maxPageItems) return
            if ((text.length > 0 || replacements > 0) && down !== undefined) {
              // Described as if the line lay on its side, like the letters that do: see `pdfUpright`
              const middle = (font.width(code) / 2 - down.x) * fontSize * scale
              const x = middle - (font.ascent + font.descent) / 2 * fontSize
              const end = down.advance * fontSize
              glyphs.push({
                text,
                x: m[4] + x * m[0] + rise * m[2],
                y: m[5] + x * m[1] + rise * m[3],
                endX: m[4] + x * m[0] + (rise + end) * m[2],
                endY: m[5] + x * m[1] + (rise + end) * m[3],
                upX: fontSize * m[0],
                upY: fontSize * m[1],
                spacing: Math.max(0, spacing) * Math.hypot(m[2], m[3]),
                size: Math.hypot(trm[2], trm[3]),
                widthsKnown: font.widthsKnown,
                font
              })
            } else if (text.length > 0 || replacements > 0) {
              glyphs.push({
                text,
                x: trm[4],
                y: trm[5],
                endX: trm[4] + glyphWidth * m[0],
                endY: trm[5] + glyphWidth * m[1],
                upX: trm[2],
                upY: trm[3],
                spacing: Math.max(0, spacing) * Math.hypot(m[0], m[1]),
                size: Math.hypot(trm[2], trm[3]),
                widthsKnown: font.widthsKnown,
                font
              })
            }
            const step = down === undefined ? [advance, 0] as const : [0, down.advance * fontSize + extra] as const
            tm = multiply([1, 0, 0, 1, ...step], tm)
          }
        }

        for (const tok of tokenizeStream(data)) {
          // true, false and null read as operators; inside an inline image dictionary they are values
          if (tok._tag !== "Op" || (inInlineImage && tok.name !== "ID")) {
            operands.push(tok)
            continue
          }
          switch (tok.name) {
            case "BI":
              inInlineImage = true
              break
            case "ID":
              inInlineImage = false
              images.push(inlineImage(operands, tok.data ?? new Uint8Array(), state.ctm))
              break
            case "q":
              stack.push(state)
              break
            case "Q":
              state = stack.pop() ?? state
              break
            case "cm": {
              const m = toMatrix(Arr.map(Arr.range(0, 5), num))
              if (m !== undefined) state = { ...state, ctm: multiply(m, state.ctm) }
              break
            }
            case "BMC":
              marked.push(undefined)
              break
            case "BDC": {
              // The outermost text stands for all that is in it
              const text = replacements > 0 ? undefined : actualText(operands[1], properties, resolve)
              if (text !== undefined) replacements++
              marked.push(text === undefined ? undefined : { text, start: glyphs.length })
              break
            }
            case "EMC": {
              const content = marked.pop()
              if (content === undefined) break
              replacements--
              const drawn = glyphs.splice(content.start)
              for (const glyph of standFor(drawn, content.text)) glyphs.push(glyph)
              break
            }
            case "BT":
              tm = identity
              lm = identity
              break
            case "Tc":
              setText({ charSpacing: num(0) })
              break
            case "Tw":
              setText({ wordSpacing: num(0) })
              break
            case "Tz":
              setText({ scale: num(0) / 100 })
              break
            case "TL":
              setText({ leading: num(0) })
              break
            case "Ts":
              setText({ rise: num(0) })
              break
            case "Tf": {
              const nameTok = operands[0]
              const ref = nameTok?._tag === "Name" && isDict(fontDict) ? fontDict.entries.get(nameTok.value) : undefined
              const key = ref === undefined ? undefined : (resolve(ref) ?? ref)
              let font = key === undefined ? fallbackFont : fonts.get(key)
              if (font === undefined) {
                font = yield* loadFont(loader, ref)
                fonts.set(key!, font)
              }
              setText({ font, fontSize: num(1) })
              break
            }
            case "Td":
              moveLine(num(0), num(1))
              break
            case "TD":
              setText({ leading: -num(1) })
              moveLine(num(0), num(1))
              break
            case "Tm": {
              const m = toMatrix(Arr.map(Arr.range(0, 5), num))
              if (m !== undefined) {
                tm = m
                lm = m
              }
              break
            }
            case "T*":
              moveLine(0, -state.text.leading)
              break
            case "Tj": {
              const arg = operands[0]
              if (arg?._tag === "Bytes") show(arg.bytes)
              break
            }
            case "'":
            case "\"": {
              if (tok.name === "\"") setText({ wordSpacing: num(0), charSpacing: num(1) })
              moveLine(0, -state.text.leading)
              const arg = operands[operands.length - 1]
              if (arg?._tag === "Bytes") show(arg.bytes)
              break
            }
            case "TJ": {
              const arr = operands[0]
              if (arr?._tag === "Array") {
                for (const item of arr.items) {
                  if (item._tag === "Bytes") {
                    show(item.bytes)
                  } else if (item._tag === "Number") {
                    const { font, fontSize, scale } = state.text
                    const amount = (-item.value / 1000) * fontSize
                    const goesDown = font.glyphs._tag === "Composite" && font.glyphs.vertical !== undefined
                    tm = multiply([1, 0, 0, 1, goesDown ? 0 : amount * scale, goesDown ? amount : 0], tm)
                  }
                }
              }
              break
            }
            case "Do": {
              const nameTok = operands[0]
              if (nameTok?._tag !== "Name" || !isDict(xObjects)) break
              const ref = xObjects.entries.get(nameTok.value)
              const form = resolve(ref)
              if (!isStream(form)) break
              const subtype = resolve(form.dict.entries.get("Subtype"))
              if (isName(subtype) && subtype.value === "Image") {
                const entry = (key: string) => resolve(form.dict.entries.get(key))
                const number = (key: string) => {
                  const value = entry(key)
                  return typeof value === "number" ? value : undefined
                }
                const space = entry("ColorSpace")
                // A colour space array names its family first: [/ICCBased …], [/Indexed …]
                const family = isArray(space) ? resolve(space.items[0]) : space
                const spaceName = isName(family) ? family.value : undefined
                const filter = entry("Filter")
                images.push({
                  name: nameTok.value,
                  inline: false,
                  ctm: state.ctm,
                  pixelWidth: number("Width") ?? 0,
                  pixelHeight: number("Height") ?? 0,
                  bitsPerComponent: number("BitsPerComponent"),
                  colorSpace: spaceName,
                  mask: entry("ImageMask") === true,
                  filters: isName(filter)
                    ? [filter.value]
                    : isArray(filter)
                    ? Arr.flatMap(filter.items, (item) => {
                      const name = resolve(item)
                      return isName(name) ? [name.value] : []
                    })
                    : [],
                  data: form.data
                })
                break
              }
              if (!isName(subtype) || subtype.value !== "Form" || forms.size >= maxFormDepth || forms.has(form)) break
              const matrix = toMatrix(numbersOf(loader, form.dict.entries.get("Matrix"))) ?? identity
              const formResources = form.dict.entries.get("Resources") ?? resources
              formCount++
              const formBytes = yield* decodeStreamData(form)
              yield* run(
                formBytes,
                formResources,
                { ...state, ctm: multiply(matrix, state.ctm) },
                new Set([...forms, form])
              )
              break
            }
          }
          operands = []
          if (glyphs.length + images.length + formCount > maxPageItems) {
            return yield* pageTooLarge(`more than ${maxPageItems} characters, images and forms`)
          }
        }
      })

    const initialText: TextState = {
      charSpacing: 0,
      wordSpacing: 0,
      scale: 1,
      leading: 0,
      rise: 0,
      font: fallbackFont,
      fontSize: 10
    }
    const pageBytes = yield* contentBytes(pageDict.entries.get("Contents"))
    yield* run(
      pageBytes,
      pageDict.entries.get("Resources") ?? inheritedResources,
      { ctm: identity, text: initialText },
      new Set()
    )
    // Marked content that never ends leaves glyphs without text
    return { glyphs: joinUpright(Arr.filter(glyphs, (glyph) => glyph.text.length > 0)), images }
  })

// -- Plain text ------------------------------------------------------------------

/** How a glyph sits after the one drawn before it, in page space. */
const stepBetween = (previous: Glyph, glyph: Glyph) => {
  const dx = previous.endX - previous.x
  const dy = previous.endY - previous.y
  const length = Math.hypot(dx, dy)
  const [ux, uy] = length > 0 ? [dx / length, dy / length] : [1, 0]
  const gx = glyph.x - previous.endX
  const gy = glyph.y - previous.endY
  return {
    along: gx * ux + gy * uy,
    across: Math.abs(gx * uy - gy * ux),
    size: Math.max(previous.size, glyph.size, 1e-6)
  }
}

/**
 * Joins glyphs into lines of text in the order they were drawn. A glyph starts a new
 * line when it leaves the current baseline, and is preceded by a space when the gap
 * after the previous glyph, less the character spacing the file asked for, is wider
 * than a word gap. Letter-spaced text therefore stays one word.
 */
const drawnText = (glyphs: ReadonlyArray<Glyph>): string => {
  const lines: Array<string> = []
  let line = ""
  let previous: Glyph | undefined
  const flush = () => {
    const trimmed = Str.trim(line)
    if (trimmed.length > 0) lines.push(trimmed)
    line = ""
  }
  for (const glyph of glyphs) {
    const text = typedText(glyph.text)
    if (previous !== undefined) {
      const { across, along, size } = stepBetween(previous, glyph)
      const gap = previous.widthsKnown && glyph.widthsKnown ? 0.12 : 0.3
      if (across > size * 0.5 || along < -size * 4) {
        flush()
      } else if (
        along - previous.spacing > size * gap && !Str.endsWith(" ")(line) && !Str.startsWith(" ")(text)
      ) {
        line += " "
      }
    }
    line += text
    previous = glyph
  }
  flush()
  return Arr.join(lines, "\n")
}

/** Gives each Hebrew or Arabic letter the marks that were drawn on it as glyphs of their own. */
export const joinMarks = (glyphs: ReadonlyArray<Glyph>): ReadonlyArray<Glyph> =>
  Arr.map(
    attachMarks(Arr.map(glyphs, (glyph) => drawnAt(glyph, typedText(glyph.text)))),
    ({ index, text }) => ({ ...glyphs[index]!, text })
  )

/** Whether any glyph of a page belongs to a script that runs from right to left. */
export const readsRightToLeft = (glyphs: ReadonlyArray<Glyph>): boolean =>
  Arr.some(glyphs, (glyph) => hasRightToLeft(glyph.text))

/**
 * Joins glyphs into lines of text. Lines come in the order they were drawn, and so does
 * the text of each, except where it runs from right to left: such a line is put in
 * reading order by where its glyphs are.
 */
export const glyphsToText = (all: ReadonlyArray<Glyph>): string => {
  if (!readsRightToLeft(all)) return drawnText(all)
  const lines: Array<{ readonly glyphs: Array<Glyph>; rightToLeft: boolean }> = []
  let previous: Glyph | undefined
  // Whether the last line only went back along the baseline of the one before it
  let goesBack = false
  for (const glyph of joinMarks(all)) {
    const rightToLeft = hasRightToLeft(glyph.text)
    const line = lines[lines.length - 1]
    const step = previous === undefined ? undefined : stepBetween(previous, glyph)
    previous = glyph
    if (line === undefined || step === undefined || step.across > step.size * 0.5) {
      lines.push({ glyphs: [glyph], rightToLeft })
      goesBack = false
      continue
    }
    if (step.along < -step.size * 4 && !line.rightToLeft && !rightToLeft) {
      lines.push({ glyphs: [glyph], rightToLeft })
      goesBack = true
      continue
    }
    line.glyphs.push(glyph)
    if (!rightToLeft) continue
    line.rightToLeft = true
    const before = lines[lines.length - 2]
    if (!goesBack || before === undefined) continue
    // That is how a line from right to left goes on
    lines.pop()
    for (const moved of line.glyphs) before.glyphs.push(moved)
    before.rightToLeft = true
    goesBack = false
  }
  const seen = Arr.map(lines, (line) =>
    Arr.map(line.glyphs, (glyph): Seen => ({
      ...drawnAt(glyph, glyph.text),
      spacing: glyph.spacing,
      widthsKnown: glyph.widthsKnown,
      font: glyph.font
    })))
  const page = readPage(seen)
  return Arr.join(
    Arr.filter(
      Arr.map(lines, (line, i) =>
        line.rightToLeft
          ? Str.trim(Arr.join(Arr.map(readLine(seen[i]!, page), (read) => read.text), ""))
          : drawnText(line.glyphs)),
      (text) => text.length > 0
    ),
    "\n"
  )
}

/** Extracts a page's text, one line of text per line of output. */
export const extractExistingPageText = (
  objects: ReadonlyMap<number, PdfValue>,
  pageId: number,
  inheritedResources?: PdfValue
): Effect.Effect<string, OfficeError> =>
  Effect.map(extractPageGlyphs(objects, pageId, inheritedResources), glyphsToText)
