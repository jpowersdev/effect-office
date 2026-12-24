/**
 * Fonts as the rest of the library uses them: read from any kind of font file, written back,
 * and cut down to the glyphs that are used.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import * as Predicate from "effect/Predicate"
import type { OfficeError } from "../OfficeError.ts"
import { subsetCff } from "./cffSubset.ts"
import { type ColorFont, colorFontOf, colorParts, hasColors } from "./colorGlyphs/colorFont.ts"
import { unpackFont, writeSfnt } from "./fontFile.ts"
import { placeFont } from "./fontInstance.ts"
import { placeLayout } from "./layoutInstance.ts"
import { type Outlines, readSfnt } from "./render/outlines.ts"
import { fontDirectories, type ParsedFont, readFontOrThrow, subsetOutlines, tableOf, type Variants } from "./ttf.ts"

const isWebFont = (bytes: Uint8Array): boolean =>
  bytes[0] === 0x77 && bytes[1] === 0x4f && bytes[2] === 0x46 && (bytes[3] === 0x46 || bytes[3] === 0x32)

/** Reads a plain font file, where an effect cannot be used. */
export const readPlainFont = (bytes: Uint8Array, directory?: number): ParsedFont => {
  const font = readFontOrThrow(bytes, directory)
  if (!hasColors(font) || font.shaping.colorBox !== undefined) return font
  const boxes = new Map<number, ReturnType<NonNullable<ParsedFont["shaping"]["colorBox"]>>>()
  font.shaping.colorBox = (glyph) => {
    if (boxes.has(glyph)) return boxes.get(glyph)
    const box = colorsOf(font).boxOf(glyph)
    const placed = box === undefined ? undefined : { xMin: box.x0, yMin: box.y0, xMax: box.x1, yMax: box.y1 }
    boxes.set(glyph, placed)
    return placed
  }
  return font
}

const read = (bytes: Uint8Array, directory?: number): Effect.Effect<ParsedFont, OfficeError> =>
  Effect.try({ try: () => readPlainFont(bytes, directory), catch: (error) => error as OfficeError })

const unpacked = new WeakMap<Uint8Array, ReadonlyArray<Uint8Array>>()

/** The plain font files in a font file, unpacked once. */
export const plainFonts = (bytes: Uint8Array): Effect.Effect<ReadonlyArray<Uint8Array>, OfficeError> => {
  if (!isWebFont(bytes)) return Effect.succeed([bytes])
  const known = unpacked.get(bytes)
  return known !== undefined
    ? Effect.succeed(known)
    : Effect.tap(unpackFont(bytes), (fonts) => Effect.sync(() => unpacked.set(bytes, fonts)))
}

/** Every font of a file. */
export const loadFonts = (bytes: Uint8Array): Effect.Effect<ReadonlyArray<ParsedFont>, OfficeError> =>
  Effect.gen(function*() {
    const fonts: Array<ParsedFont> = []
    for (const plain of yield* plainFonts(bytes)) {
      for (const directory of fontDirectories(plain)) {
        const font = yield* read(plain, directory)
        fonts.push(font)
      }
    }
    return fonts
  })

/** The font of a file, or the first of several. */
export const loadFont = (bytes: Uint8Array): Effect.Effect<ParsedFont, OfficeError> =>
  Effect.flatMap(plainFonts(bytes), (fonts) => read(fonts[0] ?? bytes))

/** All tables of a font. */
export const tablesOf = (font: ParsedFont): ReadonlyMap<string, Uint8Array> =>
  // A signature covers the file as it was
  new Map(Arr.flatMap([...font.tables.keys()], (tag) => tag === "DSIG" ? [] : [[tag, tableOf(font, tag)!] as const]))

const files = new WeakMap<ParsedFont, Uint8Array>()

/** A font as a TTF or OTF file of its own. */
export const fontBytes = (font: ParsedFont): Uint8Array => {
  if (font.directory === 0) return font.bytes
  const known = files.get(font)
  if (known !== undefined) return known
  const bytes = writeSfnt(tablesOf(font))
  files.set(font, bytes)
  return bytes
}

/** What `registerFont` takes: the bytes of a font file, or a font that was read before. */
export const sourceBytes = (source: Uint8Array | object): Uint8Array =>
  Predicate.isUint8Array(source) ? source : fontBytes(parsedOf(source))

const drawable = new WeakMap<ParsedFont, ParsedFont>()

/**
 * The same font with outlines that every program reads: the newer kind (`CFF2`) comes out in the
 * default style, as the older one.
 */
export const drawableFont = (font: ParsedFont): ParsedFont => {
  if (font.format !== "cff" || font.tables.has("CFF ")) return font
  const known = drawable.get(font)
  if (known !== undefined) return known
  const drawn = readFontOrThrow(writeSfnt(placeFont(font, {})))
  drawable.set(font, drawn)
  return drawn
}

const outlines = new WeakMap<ParsedFont, Outlines>()

/** The outlines of a font, or `undefined` for one that has none. */
export const outlinesOf = (font: ParsedFont): Outlines | undefined => {
  const known = outlines.get(font)
  if (known !== undefined) return known
  try {
    const drawn = drawableFont(font)
    const read = readSfnt(drawn.bytes, drawn.directory)
    if (read !== undefined) outlines.set(font, read)
    return read
  } catch {
    // A font cut short reads past its end
    return undefined
  }
}

/** The glyphs of a font that have colors of their own. */
export const colorsOf = (font: ParsedFont): ColorFont => colorFontOf(font, () => outlinesOf(font))

/** The same font with some of its tables replaced. */
export const withTables = (font: ParsedFont, tables: ReadonlyMap<string, Uint8Array>): ParsedFont =>
  readPlainFont(writeSfnt(new Map([...tablesOf(font), ...tables])))

/** The font at a place in its design space, as a plain one. */
export const instanceOf = (font: ParsedFont, values: Readonly<Record<string, number>>): ParsedFont =>
  readPlainFont(writeSfnt(placeFont(font, values)))

const values = new WeakMap<object, ParsedFont>()

/** Ties a public font to what was read of its file. */
export const link = <A extends object>(value: A, font: ParsedFont): A => {
  values.set(value, font)
  return value
}

export const parsedOf = (value: object): ParsedFont => values.get(value)!

/** The table of glyphs for characters followed by a variation selector. */
const writeVariants = (variants: Variants): Uint8Array => {
  const selectors = Arr.sortWith([...variants], ([selector]) => selector, Num.Order)
  const start = 10 + selectors.length * 11
  const out = new Uint8Array(start + Num.sumAll(Arr.map(selectors, ([, glyphs]) => 4 + glyphs.size * 5)))
  const view = new DataView(out.buffer)
  const u24 = (at: number, value: number) => {
    view.setUint8(at, value >> 16)
    view.setUint16(at + 1, value & 0xffff)
  }
  view.setUint16(0, 14)
  view.setUint32(2, out.length)
  view.setUint32(6, selectors.length)
  let at = start
  for (const [i, [selector, glyphs]] of selectors.entries()) {
    u24(10 + i * 11, selector)
    view.setUint32(17 + i * 11, at)
    view.setUint32(at, glyphs.size)
    at += 4
    for (const [code, glyph] of Arr.sortWith([...glyphs], ([code]) => code, Num.Order)) {
      u24(at, code)
      view.setUint16(at + 3, glyph)
      at += 5
    }
  }
  return out
}

/** A character table for some characters, in the forms that readers look for. */
const writeCharacters = (characters: ReadonlyMap<number, number>, variants: Variants): Uint8Array => {
  const codes = Arr.sort([...characters.keys()], Num.Order)
  // Runs where characters and glyphs both go up by one
  const runs: Array<{ readonly start: number; end: number; readonly glyph: number }> = []
  for (const code of codes) {
    const glyph = characters.get(code)!
    const last = runs[runs.length - 1]
    if (last !== undefined && code === last.end + 1 && glyph === last.glyph + code - last.start && code !== 0x10000) {
      last.end = code
    } else runs.push({ start: code, end: code, glyph })
  }
  const basic = Arr.filter(runs, (run) => run.end < 0xffff)
  const segments = [...basic, { start: 0xffff, end: 0xffff, glyph: 0 }]
  const count = segments.length
  const shortLength = 16 + count * 8
  // A table of every character cannot be empty
  const full = runs.length > 0
  const variantTable = variants.size > 0 ? writeVariants(variants) : undefined
  const first = variantTable === undefined ? 4 : 12
  const start = first + (full ? 16 : 8)
  const variantStart = start + shortLength + (full ? 16 + runs.length * 12 : 0)
  const out = new Uint8Array(variantStart + (variantTable?.length ?? 0))
  const view = new DataView(out.buffer)
  view.setUint16(2, (full ? 2 : 1) + (variantTable === undefined ? 0 : 1))
  if (variantTable !== undefined) {
    view.setUint16(6, 5)
    view.setUint32(8, variantStart)
    out.set(variantTable, variantStart)
  }
  view.setUint16(first, 3)
  view.setUint16(first + 2, 1)
  view.setUint32(first + 4, start)
  const selector = Math.floor(Math.log2(count))
  view.setUint16(start, 4)
  view.setUint16(start + 2, shortLength)
  view.setUint16(start + 6, count * 2)
  view.setUint16(start + 8, 2 << selector)
  view.setUint16(start + 10, selector)
  view.setUint16(start + 12, count * 2 - (2 << selector))
  for (const [i, run] of segments.entries()) {
    view.setUint16(start + 14 + i * 2, run.end)
    view.setUint16(start + 16 + count * 2 + i * 2, run.start)
    view.setUint16(start + 16 + count * 4 + i * 2, (run.glyph - run.start) & 0xffff)
  }
  if (!full) return out
  const at = start + shortLength
  view.setUint16(first + 8, 3)
  view.setUint16(first + 10, 10)
  view.setUint32(first + 12, at)
  view.setUint16(at, 12)
  view.setUint32(at + 4, 16 + runs.length * 12)
  view.setUint32(at + 12, runs.length)
  for (const [i, run] of runs.entries()) {
    view.setUint32(at + 16 + i * 12, run.start)
    view.setUint32(at + 20 + i * 12, run.end)
    view.setUint32(at + 24 + i * 12, run.glyph)
  }
  return out
}

/** Tables that a font works without once it is cut down, beside those written anew. */
const kept: ReadonlyArray<string> = ["OS/2", "cvt ", "fpgm", "gasp", "hhea", "hmtx", "maxp", "name", "prep"]
const layoutTables: ReadonlyArray<string> = [
  "GDEF",
  "GPOS",
  "GSUB",
  "ankr",
  "feat",
  "kern",
  "kerx",
  "ltag",
  "mort",
  "morx",
  "trak",
  // How far letters go, and where they hang from, in vertical text
  "vhea",
  "vmtx",
  "VORG"
]

/**
 * A font with only some of its glyphs, which keep their numbers. The tables that say how the
 * font lays out text, and the colors of its glyphs, stay when `layout` is true.
 */
export const subsetFont = (
  source: ParsedFont,
  wanted: ReadonlySet<number>,
  characters: ReadonlyMap<number, number>,
  layout: boolean,
  variants: Variants = new Map(),
  colors: ReadonlyMap<string, Uint8Array> = new Map()
): Uint8Array => {
  const font = drawableFont(source)
  const glyphs = layout ? colorParts(font, wanted) : wanted
  const settled = layout ? placeLayout(font.shaping) : new Map<string, Uint8Array>()
  const tables = new Map<string, Uint8Array>()
  // Spacing by size only counts in fonts that also have a table of their styles
  const styles = font.tables.has("trak") ? ["STAT"] : []
  for (const tag of layout ? [...kept, ...styles, ...layoutTables] : kept) {
    const data = tableOf(font, tag)
    if (data !== undefined) tables.set(tag, settled.get(tag) ?? data)
  }
  if (font.format === "truetype") { for (const [tag, data] of subsetOutlines(font, glyphs)) tables.set(tag, data) }
  else if (font.format === "none") tables.set("head", tableOf(font, "head")!)
  else {
    const whole = tableOf(font, "CFF ")!
    tables.set("CFF ", subsetCff(whole, font.numGlyphs, glyphs) ?? whole)
    tables.set("head", tableOf(font, "head")!)
  }
  for (const [tag, data] of colors) tables.set(tag, data)
  const post = tableOf(font, "post")
  if (post !== undefined && post.length >= 32) {
    // Without the names of glyphs
    const short = post.slice(0, 32)
    short.set([0, 3, 0, 0])
    tables.set("post", short)
  }
  tables.set("cmap", writeCharacters(characters, variants))
  return writeSfnt(tables)
}
