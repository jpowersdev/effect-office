import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Predicate from "effect/Predicate"
import * as Str from "effect/String"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import { type Layout, readLayout } from "./fontLayout.ts"
import { bytesToBinaryString, utf16beDecode, utf8Encode } from "./text.ts"

interface TableRecord {
  readonly tag: string
  readonly offset: number
  readonly length: number
}

export type Variants = ReadonlyMap<number, ReadonlyMap<number, number>>

export interface ParsedFont {
  readonly bytes: Uint8Array
  readonly format: "truetype" | "cff"
  readonly postScriptName: string
  readonly unitsPerEm: number
  readonly bbox: readonly [number, number, number, number]
  readonly ascent: number
  readonly descent: number
  readonly capHeight: number
  readonly xHeight: number
  readonly lineGap: number
  readonly italicAngle: number
  readonly numGlyphs: number
  readonly indexToLocFormat: number
  readonly advanceWidths: ReadonlyArray<number>
  readonly cmap: ReadonlyMap<number, number>
  /** Glyphs for characters followed by a variation selector, by selector and character. */
  readonly variants: Variants
  readonly tables: ReadonlyMap<string, TableRecord>
  readonly layout: Layout
  /** Where the font starts in a file of several fonts. */
  readonly directory: number
  readonly names: FontNames
  /** From 100 (thin) to 900 (black); 400 is regular. */
  readonly weight: number
  readonly italic: boolean
}

const unsupported = (message: string) => OfficeError.make({ reason: Unsupported.make({ message }) })

const readTag = (bytes: Uint8Array, offset: number): string =>
  String.fromCharCode(bytes[offset]!, bytes[offset + 1]!, bytes[offset + 2]!, bytes[offset + 3]!)

const sanitizePdfName = (raw: string): string => {
  const cleaned = Str.replace(/[^A-Za-z0-9_-]+/g, "")(raw)
  return cleaned.length > 0 ? cleaned : "EmbeddedFont"
}

export interface FontNames {
  readonly family: string
  readonly style: string
  readonly fullName: string
  /** The name as the font gives it. */
  readonly postScriptName: string
}

/** Reads the names a font goes by: English ones first, else the first there are. */
const readNames = (bytes: Uint8Array, table: TableRecord | undefined): ReadonlyMap<number, string> => {
  const names = new Map<number, string>()
  if (table === undefined || table.offset + 6 > bytes.length) return names
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const count = view.getUint16(table.offset + 2)
  const stringOffset = table.offset + view.getUint16(table.offset + 4)
  const ranks = new Map<number, number>()
  for (let i = 0; i < count; i++) {
    const rec = table.offset + 6 + i * 12
    if (rec + 12 > bytes.length) break
    const platformId = view.getUint16(rec)
    const language = view.getUint16(rec + 4)
    const nameId = view.getUint16(rec + 6)
    const length = view.getUint16(rec + 8)
    const offset = stringOffset + view.getUint16(rec + 10)
    if (nameId > 25 || offset + length > bytes.length) continue
    const data = bytes.subarray(offset, offset + length)
    // The Macintosh encodings agree on ASCII, which is all that names in them need
    const decoded = platformId === 1 ? bytesToBinaryString(data) : utf16beDecode(data)
    const rank = platformId === 3 && language === 0x409
      ? 4
      : platformId === 0
      ? 3
      : platformId === 1 && language === 0
      ? 2
      : 1
    if (Str.isEmpty(decoded) || rank <= (ranks.get(nameId) ?? 0)) continue
    ranks.set(nameId, rank)
    names.set(nameId, decoded)
  }
  return names
}

// Codes come in order in a font; codes that step back are skipped, so a damaged font cannot
// make the reader go over them again and again.
const parseCmapFormat4 = (view: DataView, offset: number): Map<number, number> => {
  const map = new Map<number, number>()
  const segCountX2 = view.getUint16(offset + 6)
  const segCount = segCountX2 / 2
  const endCodeOff = offset + 14
  const startCodeOff = endCodeOff + segCountX2 + 2
  const idDeltaOff = startCodeOff + segCountX2
  const idRangeOff = idDeltaOff + segCountX2

  let from = 0
  for (let i = 0; i < segCount; i++) {
    const endCode = view.getUint16(endCodeOff + i * 2)
    const startCode = view.getUint16(startCodeOff + i * 2)
    const idDelta = view.getInt16(idDeltaOff + i * 2)
    const idRangeOffset = view.getUint16(idRangeOff + i * 2)
    if (startCode === 0xffff && endCode === 0xffff) break

    for (let cp = Math.max(from, startCode); cp <= endCode; cp++) {
      let gid: number
      if (idRangeOffset === 0) {
        gid = (cp + idDelta) & 0xffff
      } else {
        const glyphOff = idRangeOff + i * 2 + idRangeOffset + (cp - startCode) * 2
        if (glyphOff + 2 > view.byteLength) continue
        const raw = view.getUint16(glyphOff)
        gid = raw === 0 ? 0 : (raw + idDelta) & 0xffff
      }
      if (gid !== 0) map.set(cp, gid)
    }
    from = Math.max(from, endCode + 1)
  }
  return map
}

const parseCmapFormat12 = (view: DataView, offset: number): Map<number, number> => {
  const map = new Map<number, number>()
  const numGroups = view.getUint32(offset + 12)
  let from = 0
  for (let i = 0; i < numGroups; i++) {
    const rec = offset + 16 + i * 12
    if (rec + 12 > view.byteLength) break
    const startChar = view.getUint32(rec)
    const endChar = Math.min(view.getUint32(rec + 4), 0x10ffff)
    const startGlyph = view.getUint32(rec + 8)
    for (let cp = Math.max(from, startChar); cp <= endChar; cp++) {
      const gid = startGlyph + cp - startChar
      if (gid > 0xffff) break
      if (gid !== 0) map.set(cp, gid)
    }
    from = Math.max(from, endChar + 1)
  }
  return map
}

const parseCmapFormat0 = (view: DataView, offset: number): Map<number, number> => {
  const map = new Map<number, number>()
  for (let code = 0; code < 256 && offset + 6 + code < view.byteLength; code++) {
    const gid = view.getUint8(offset + 6 + code)
    if (gid !== 0) map.set(code, gid)
  }
  return map
}

const parseCmapFormat6 = (view: DataView, offset: number): Map<number, number> => {
  const map = new Map<number, number>()
  const first = view.getUint16(offset + 6)
  const count = view.getUint16(offset + 8)
  for (let i = 0; i < count && offset + 12 + i * 2 <= view.byteLength; i++) {
    const gid = view.getUint16(offset + 10 + i * 2)
    if (gid !== 0) map.set(first + i, gid)
  }
  return map
}

/** One glyph for each whole range of characters, in fonts that show what others lack. */
const parseCmapFormat13 = (view: DataView, offset: number): Map<number, number> => {
  const map = new Map<number, number>()
  const count = view.getUint32(offset + 12)
  let from = 0
  for (let i = 0; i < count; i++) {
    const rec = offset + 16 + i * 12
    if (rec + 12 > view.byteLength) break
    const end = Math.min(view.getUint32(rec + 4), 0x10ffff)
    const gid = view.getUint32(rec + 8)
    if (gid === 0 || gid > 0xffff) continue
    for (let code = Math.max(from, view.getUint32(rec)); code <= end; code++) map.set(code, gid)
    from = Math.max(from, end + 1)
  }
  return map
}

const parseCmapFormat10 = (view: DataView, offset: number): Map<number, number> => {
  const map = new Map<number, number>()
  const first = view.getUint32(offset + 12)
  const count = view.getUint32(offset + 16)
  for (let i = 0; i < count && offset + 22 + i * 2 <= view.byteLength; i++) {
    const gid = view.getUint16(offset + 20 + i * 2)
    if (gid !== 0) map.set(first + i, gid)
  }
  return map
}

const maxVariants = 400_000

const readVariants = (bytes: Uint8Array, table: TableRecord | undefined): Variants => {
  const variants = new Map<number, Map<number, number>>()
  if (table === undefined || table.offset + 4 > bytes.length) return variants
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const inside = (at: number, size: number) => at + size <= bytes.length
  const u24 = (at: number) => view.getUint8(at) * 65_536 + view.getUint16(at + 1)
  let left = maxVariants
  for (let i = 0; i < view.getUint16(table.offset + 2) && inside(table.offset + 4 + i * 8, 8); i++) {
    const rec = table.offset + 4 + i * 8
    const at = table.offset + view.getUint32(rec + 4)
    if (view.getUint16(rec) !== 0 || view.getUint16(rec + 2) !== 5 || !inside(at, 10) || view.getUint16(at) !== 14) {
      continue
    }
    const count = view.getUint32(at + 6)
    for (let k = 0; k < count && inside(at + 10 + k * 11, 11) && left > 0; k++) {
      const selector = at + 10 + k * 11
      const offset = view.getUint32(selector + 7)
      const own = at + offset
      left--
      if (offset === 0 || !inside(own, 4)) continue
      const size = view.getUint32(own)
      const glyphs = new Map<number, number>()
      for (let g = 0; g < size && inside(own + 4 + g * 5, 5) && left-- > 0; g++) {
        glyphs.set(u24(own + 4 + g * 5), view.getUint16(own + 7 + g * 5))
      }
      variants.set(u24(selector), glyphs)
    }
  }
  return variants
}

// The upper half of the Macintosh encoding
const macintoshCharacters = Array.from(
  "ÄÅÇÉÑÖÜáàâäãåçéèêëíìîïñóòôöõúùûü†°¢£§•¶ß®©™´¨≠ÆØ∞±≤≥¥µ∂∑∏π∫ªºΩæø¿¡¬√ƒ≈∆«»…\u00a0" +
    "ÀÃÕŒœ–—“”‘’÷◊ÿŸ⁄€‹›ﬁﬂ‡·‚„‰ÂÊÁËÈÍÎÏÌÓÔ\uf8ffÒÚÛÙıˆ˜¯˘˙˚¸˝˛ˇ"
)

const readCmap = (bytes: Uint8Array, table: TableRecord | undefined): ReadonlyMap<number, number> => {
  if (table === undefined || table.offset + 4 > bytes.length) return new Map()
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const numTables = view.getUint16(table.offset + 2)
  let best = 0
  let read = (): Map<number, number> => new Map()

  for (let i = 0; i < numTables; i++) {
    const rec = table.offset + 4 + i * 8
    if (rec + 8 > bytes.length) break
    const platformId = view.getUint16(rec)
    const encodingId = view.getUint16(rec + 2)
    const subOffset = table.offset + view.getUint32(rec + 4)
    if (subOffset + 2 > bytes.length) continue
    const fmt = view.getUint16(subOffset)
    const symbol = platformId === 3 && encodingId === 0
    const macintosh = platformId === 1 && encodingId === 0
    const unicode = platformId === 0 || (platformId === 3 && (encodingId === 1 || encodingId === 10))
    if (!symbol && !macintosh && !unicode) continue
    const parse = fmt === 12
      ? parseCmapFormat12
      : fmt === 13
      ? parseCmapFormat13
      : fmt === 10
      ? parseCmapFormat10
      : fmt === 4
      ? parseCmapFormat4
      : fmt === 6
      ? parseCmapFormat6
      : fmt === 0
      ? parseCmapFormat0
      : undefined
    // The most complete table there is: every character, then the first 65,536 as Windows sees
    // them, then a symbol font's own codes, then those of an old Macintosh font
    const rank = macintosh
      ? 1
      : symbol
      ? 2
      : fmt === 12
      ? 7
      : fmt === 10 || fmt === 13
      ? 6
      : platformId === 3
      ? 5
      : fmt === 4
      ? 4
      : 3
    if (parse === undefined || rank <= best) continue
    best = rank
    read = () => {
      const map = parse(view, subOffset)
      if (symbol) {
        // Symbol fonts keep their pictures in the private use area, for the codes of plain characters
        for (let code = 0x20; code <= 0xff; code++) {
          const gid = map.get(0xf000 + code)
          if (gid !== undefined && !map.has(code)) map.set(code, gid)
        }
      }
      if (!macintosh) return map
      const characters = new Map<number, number>()
      for (const [code, gid] of map) if (code < 0x80) characters.set(code, gid)
      for (const [i, char] of macintoshCharacters.entries()) {
        const gid = map.get(0x80 + i)
        if (gid !== undefined) characters.set(Option.getOrElse(Str.codePointAt(0)(char), () => 0), gid)
      }
      return characters
    }
  }
  return read()
}

/** Where each font of a file starts: a collection has several. */
export const fontDirectories = (bytes: Uint8Array): ReadonlyArray<number> => {
  if (bytes.length < 16 || readTag(bytes, 0) !== "ttcf") return [0]
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const count = Math.min(view.getUint32(8), 4096, Math.floor((bytes.length - 12) / 4))
  return count === 0 ? [0] : Arr.makeBy(count, (i) => view.getUint32(12 + i * 4))
}

/** Reads a TrueType or OpenType font, throwing an `OfficeError` for a file it cannot read. */
const readFont = (bytes: Uint8Array, start?: number): ParsedFont => {
  const directory = start ?? fontDirectories(bytes)[0] ?? 0
  if (bytes.length < directory + 12) throw unsupported("Font data is too short")
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const sfnt = view.getUint32(directory)
  const isTrueTypeTag = sfnt === 0x00010000 || sfnt === 0x74727565
  const isCffTag = sfnt === 0x4f54544f
  if (!isTrueTypeTag && !isCffTag) {
    const tag = readTag(bytes, directory)
    throw unsupported(
      tag === "wOFF" || tag === "wOF2"
        ? "This is a WOFF font, which has to be unpacked first: read it with Font.decode and pass the font"
        : "Unsupported font format: expected TTF, OTF, TTC, WOFF or WOFF2"
    )
  }
  const numTables = view.getUint16(directory + 4)
  if (directory + 12 + numTables * 16 > bytes.length) {
    throw unsupported("Truncated SFNT table directory")
  }

  const tables = new Map<string, TableRecord>()
  for (let i = 0; i < numTables; i++) {
    const rec = directory + 12 + i * 16
    const tag = readTag(bytes, rec)
    const offset = view.getUint32(rec + 8)
    const length = view.getUint32(rec + 12)
    if (offset + length <= bytes.length) {
      tables.set(tag, { tag, offset, length })
    }
  }

  const head = tables.get("head")
  const hhea = tables.get("hhea")
  const maxp = tables.get("maxp")
  const hmtx = tables.get("hmtx")
  if (head === undefined || hhea === undefined || maxp === undefined || hmtx === undefined) {
    throw unsupported("Font is missing required head/hhea/maxp/hmtx tables")
  }
  const format: "truetype" | "cff" = tables.has("glyf") && tables.has("loca")
    ? "truetype"
    : tables.has("CFF ")
    ? "cff"
    : noOutlines()

  const unitsPerEm = view.getUint16(head.offset + 18) || 1000
  const xMin = view.getInt16(head.offset + 36)
  const yMin = view.getInt16(head.offset + 38)
  const xMax = view.getInt16(head.offset + 40)
  const yMax = view.getInt16(head.offset + 42)
  const indexToLocFormat = view.getInt16(head.offset + 50)

  const ascent = view.getInt16(hhea.offset + 4)
  const descent = view.getInt16(hhea.offset + 6)
  const lineGap = view.getInt16(hhea.offset + 8)
  const numberOfHMetrics = view.getUint16(hhea.offset + 34)
  const numGlyphs = view.getUint16(maxp.offset + 4)

  const advanceWidths: Array<number> = []
  let lastAdvance = Math.round(unitsPerEm * 0.5)
  for (let g = 0; g < numGlyphs; g++) {
    if (g < numberOfHMetrics && hmtx.offset + g * 4 + 2 <= bytes.length) {
      lastAdvance = view.getUint16(hmtx.offset + g * 4)
    }
    advanceWidths.push(lastAdvance)
  }

  const os2 = tables.get("OS/2")
  const capHeight = os2 !== undefined && os2.length >= 90
    ? view.getInt16(os2.offset + 88)
    : Math.round(ascent * 0.72)
  const xHeight = os2 !== undefined && os2.length >= 88 && view.getUint16(os2.offset) >= 2
    ? view.getInt16(os2.offset + 86)
    : Math.round(capHeight * 0.7)

  const post = tables.get("post")
  const italicAngle = post !== undefined && post.length >= 8
    ? view.getInt32(post.offset + 4) / 65536
    : 0

  const nameOf = readNames(bytes, tables.get("name"))
  const family = nameOf.get(16) ?? nameOf.get(1) ?? ""
  const style = nameOf.get(17) ?? nameOf.get(2) ?? "Regular"
  const fullName = nameOf.get(4) ?? Str.trim(`${family} ${style}`)
  const names: FontNames = { family, style, fullName, postScriptName: nameOf.get(6) ?? "" }
  const postScriptName = sanitizePdfName(nameOf.get(6) ?? fullName)
  const macStyle = view.getUint16(head.offset + 44)
  const weightClass = os2 !== undefined && os2.length >= 6 ? view.getUint16(os2.offset + 4) : 0
  const weight = weightClass > 0 ? weightClass : (macStyle & 1) !== 0 ? 700 : 400
  const italic = os2 !== undefined && os2.length >= 64
    ? (view.getUint16(os2.offset + 62) & 0x201) !== 0
    : (macStyle & 2) !== 0
  const cmap = readCmap(bytes, tables.get("cmap"))
  const variants = readVariants(bytes, tables.get("cmap"))

  return {
    bytes,
    format,
    postScriptName,
    unitsPerEm,
    bbox: [xMin, yMin, xMax, yMax],
    ascent,
    descent,
    capHeight,
    xHeight,
    lineGap,
    italicAngle,
    numGlyphs,
    indexToLocFormat,
    advanceWidths,
    cmap,
    variants,
    tables,
    layout: readLayout(bytes, tables),
    directory,
    names,
    weight,
    italic
  }
}

const noOutlines = (): never => {
  throw unsupported("Font has neither glyf/loca nor CFF outlines")
}

const fontError = (error: unknown): OfficeError =>
  Predicate.isTagged(error, "OfficeError") ? error as OfficeError : unsupported(`Malformed font: ${String(error)}`)

const parsed = new WeakMap<Uint8Array, Map<number | undefined, ParsedFont>>()

/** Reads a font where an effect cannot be used, once. A file out of shape throws as unsupported. */
export const readFontOrThrow = (bytes: Uint8Array, directory?: number): ParsedFont => {
  const known = parsed.get(bytes)?.get(directory)
  if (known !== undefined) return known
  try {
    const font = readFont(bytes, directory)
    const fonts = parsed.get(bytes) ?? new Map<number | undefined, ParsedFont>()
    parsed.set(bytes, fonts.set(directory, font))
    return font
  } catch (error) {
    throw fontError(error)
  }
}

const hex4 = (n: number): string => Str.toUpperCase(Str.padStart(4, "0")(n.toString(16)))

const readLocaOffsets = (font: ParsedFont): ReadonlyArray<number> => {
  const loca = font.tables.get("loca")!
  const view = new DataView(font.bytes.buffer, font.bytes.byteOffset, font.bytes.byteLength)
  const offsets: Array<number> = []
  if (font.indexToLocFormat === 0) {
    for (let i = 0; i <= font.numGlyphs; i++) {
      offsets.push(view.getUint16(loca.offset + i * 2) * 2)
    }
  } else {
    for (let i = 0; i <= font.numGlyphs; i++) {
      offsets.push(view.getUint32(loca.offset + i * 4))
    }
  }
  return offsets
}

const collectCompositeGlyphs = (
  font: ParsedFont,
  locaOffsets: ReadonlyArray<number>,
  initial: ReadonlySet<number>
): Set<number> => {
  const glyf = font.tables.get("glyf")!
  const view = new DataView(font.bytes.buffer, font.bytes.byteOffset, font.bytes.byteLength)
  const kept = new Set<number>([0, ...initial])
  const queue = Arr.fromIterable(kept)

  while (queue.length > 0) {
    const gid = queue.pop()!
    if (gid >= font.numGlyphs) continue
    const start = locaOffsets[gid]!
    const end = locaOffsets[gid + 1]!
    if (end - start < 10) continue
    const absStart = glyf.offset + start
    const numberOfContours = view.getInt16(absStart)
    if (numberOfContours >= 0) continue

    // Composite glyph: walk component records
    let pos = absStart + 10
    const absEnd = glyf.offset + end
    let more = true
    while (more && pos + 4 <= absEnd) {
      const flags = view.getUint16(pos)
      const compGid = view.getUint16(pos + 2)
      pos += 4
      if (!kept.has(compGid) && compGid < font.numGlyphs) {
        kept.add(compGid)
        queue.push(compGid)
      }
      pos += (flags & 0x0001) !== 0 ? 4 : 2 // ARG_1_AND_2_ARE_WORDS
      if ((flags & 0x0008) !== 0) pos += 2 // WE_HAVE_A_SCALE
      else if ((flags & 0x0040) !== 0) pos += 4 // WE_HAVE_AN_X_AND_Y_SCALE
      else if ((flags & 0x0080) !== 0) pos += 8 // WE_HAVE_A_TWO_BY_TWO
      more = (flags & 0x0020) !== 0 // MORE_COMPONENTS
    }
  }
  return kept
}

/** The bytes of a table, or `undefined` when the font does not have it. */
export const tableOf = (font: ParsedFont, tag: string): Uint8Array | undefined => {
  const rec = font.tables.get(tag)
  return rec === undefined ? undefined : font.bytes.subarray(rec.offset, rec.offset + rec.length)
}

/**
 * The outline tables of a TrueType font with only the glyphs in `usedGlyphIds`, `.notdef`
 * and the glyphs they are made of. Glyphs keep their numbers.
 */
export const subsetOutlines = (
  font: ParsedFont,
  usedGlyphIds: ReadonlySet<number>
): ReadonlyMap<string, Uint8Array> => {
  const locaOffsets = readLocaOffsets(font)
  const kept = collectCompositeGlyphs(font, locaOffsets, usedGlyphIds)
  const glyfTable = font.tables.get("glyf")!

  // Build compacted glyf + long-format loca
  const glyphSlices: Array<Uint8Array> = []
  const newLoca = new Uint8Array((font.numGlyphs + 1) * 4)
  const locaView = new DataView(newLoca.buffer)
  let glyfPos = 0

  for (let gid = 0; gid < font.numGlyphs; gid++) {
    locaView.setUint32(gid * 4, glyfPos)
    if (!kept.has(gid)) continue
    const start = locaOffsets[gid]!
    const end = locaOffsets[gid + 1]!
    if (end > start) {
      const slice = font.bytes.subarray(glyfTable.offset + start, glyfTable.offset + end)
      const paddedLen = (slice.length + 3) & ~3
      const padded = new Uint8Array(paddedLen)
      padded.set(slice)
      glyphSlices.push(padded)
      glyfPos += paddedLen
    }
  }
  locaView.setUint32(font.numGlyphs * 4, glyfPos)

  const newGlyf = new Uint8Array(Math.max(4, glyfPos))
  let gOff = 0
  for (const s of glyphSlices) {
    newGlyf.set(s, gOff)
    gOff += s.length
  }

  const head = new Uint8Array(tableOf(font, "head")!)
  new DataView(head.buffer).setInt16(50, 1)
  return new Map([["glyf", newGlyf], ["loca", newLoca], ["head", head]])
}

const utf16BeHex = (str: string): string => {
  let out = ""
  for (let i = 0; i < str.length; i++) {
    const unit = Option.getOrElse(Str.charCodeAt(i)(str), () => 0x3f)
    out += hex4(unit)
  }
  return out
}

/** Generates a PDF `/ToUnicode` CMap stream mapping each used glyph ID to its Unicode string. */
export const buildToUnicodeCmap = (usedGlyphs: ReadonlyMap<number, string>, codeBytes: 1 | 2 = 2): Uint8Array => {
  const code = (value: number) =>
    codeBytes === 1 ? Str.padStart(2, "0")(Str.toUpperCase(value.toString(16))) : hex4(value)
  const entries = Arr.sort(
    Arr.fromIterable(usedGlyphs.keys()),
    Num.Order
  )
  const lines: Array<string> = [
    "/CIDInit /ProcSet findresource begin",
    "12 dict begin",
    "begincmap",
    "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def",
    "/CMapName /Adobe-Identity-UCS def",
    "/CMapType 2 def",
    "1 begincodespacerange",
    codeBytes === 1 ? "<00> <FF>" : "<0000> <FFFF>",
    "endcodespacerange"
  ]

  // Emit bfchar sections in chunks of at most 100 entries (PDF spec limit)
  for (let i = 0; i < entries.length; i += 100) {
    const chunk = Arr.take(Arr.drop(entries, i), 100)
    lines.push(`${chunk.length} beginbfchar`)
    for (const gid of chunk) {
      const ch = usedGlyphs.get(gid) ?? ""
      lines.push(`<${code(gid)}> <${utf16BeHex(ch)}>`)
    }
    lines.push("endbfchar")
  }

  lines.push("endcmap", "CMapName currentdict /CMap defineresource pop", "end", "end")
  return utf8Encode(Arr.join(lines, "\n"))
}
