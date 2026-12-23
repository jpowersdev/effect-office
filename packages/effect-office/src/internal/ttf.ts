import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Predicate from "effect/Predicate"
import * as Str from "effect/String"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import { utf8Encode } from "./text.ts"
import { type Kerning, readKerning } from "./ttfKerning.ts"

interface TableRecord {
  readonly tag: string
  readonly offset: number
  readonly length: number
}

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
  readonly tables: ReadonlyMap<string, TableRecord>
  readonly kerning: Kerning
}

const unsupported = (message: string) => OfficeError.make({ reason: Unsupported.make({ message }) })

const readTag = (bytes: Uint8Array, offset: number): string =>
  String.fromCharCode(bytes[offset]!, bytes[offset + 1]!, bytes[offset + 2]!, bytes[offset + 3]!)

const sanitizePdfName = (raw: string): string => {
  const cleaned = Str.replace(/[^A-Za-z0-9_-]+/g, "")(raw)
  return cleaned.length > 0 ? cleaned : "EmbeddedFont"
}

const readPostScriptName = (bytes: Uint8Array, table: TableRecord | undefined): string => {
  if (table === undefined || table.offset + 6 > bytes.length) return "EmbeddedFont"
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const count = view.getUint16(table.offset + 2)
  const stringOffset = table.offset + view.getUint16(table.offset + 4)

  let fallback: string | undefined
  for (let i = 0; i < count; i++) {
    const rec = table.offset + 6 + i * 12
    if (rec + 12 > bytes.length) break
    const platformId = view.getUint16(rec)
    const nameId = view.getUint16(rec + 6)
    const length = view.getUint16(rec + 8)
    const offset = stringOffset + view.getUint16(rec + 10)
    if (nameId !== 6 && nameId !== 4) continue
    if (offset + length > bytes.length) continue

    let decoded = ""
    if (platformId === 3 || platformId === 0) {
      for (let j = 0; j + 1 < length; j += 2) {
        decoded += String.fromCharCode(view.getUint16(offset + j))
      }
    } else if (platformId === 1) {
      for (let j = 0; j < length; j++) {
        decoded += String.fromCharCode(bytes[offset + j]!)
      }
    }
    if (decoded.length === 0) continue
    if (nameId === 6) return sanitizePdfName(decoded)
    fallback ??= sanitizePdfName(decoded)
  }
  return fallback ?? "EmbeddedFont"
}

const parseCmapFormat4 = (view: DataView, offset: number): Map<number, number> => {
  const map = new Map<number, number>()
  const segCountX2 = view.getUint16(offset + 6)
  const segCount = segCountX2 / 2
  const endCodeOff = offset + 14
  const startCodeOff = endCodeOff + segCountX2 + 2
  const idDeltaOff = startCodeOff + segCountX2
  const idRangeOff = idDeltaOff + segCountX2

  for (let i = 0; i < segCount; i++) {
    const endCode = view.getUint16(endCodeOff + i * 2)
    const startCode = view.getUint16(startCodeOff + i * 2)
    const idDelta = view.getInt16(idDeltaOff + i * 2)
    const idRangeOffset = view.getUint16(idRangeOff + i * 2)
    if (startCode === 0xffff && endCode === 0xffff) break

    for (let cp = startCode; cp <= endCode; cp++) {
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
  }
  return map
}

const parseCmapFormat12 = (view: DataView, offset: number): Map<number, number> => {
  const map = new Map<number, number>()
  const numGroups = view.getUint32(offset + 12)
  for (let i = 0; i < numGroups; i++) {
    const rec = offset + 16 + i * 12
    if (rec + 12 > view.byteLength) break
    const startChar = view.getUint32(rec)
    const endChar = view.getUint32(rec + 4)
    const startGlyph = view.getUint32(rec + 8)
    const count = Math.min(endChar - startChar + 1, 65536)
    for (let k = 0; k < count; k++) {
      const gid = startGlyph + k
      if (gid !== 0) map.set(startChar + k, gid)
    }
  }
  return map
}

const readCmap = (bytes: Uint8Array, table: TableRecord | undefined): Map<number, number> => {
  if (table === undefined || table.offset + 4 > bytes.length) return new Map()
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const numTables = view.getUint16(table.offset + 2)
  let format12Offset: number | undefined
  let format4Offset: number | undefined

  for (let i = 0; i < numTables; i++) {
    const rec = table.offset + 4 + i * 8
    if (rec + 8 > bytes.length) break
    const platformId = view.getUint16(rec)
    const encodingId = view.getUint16(rec + 2)
    const subOffset = table.offset + view.getUint32(rec + 4)
    if (subOffset + 2 > bytes.length) continue
    const fmt = view.getUint16(subOffset)
    const isUnicode = platformId === 0 || (platformId === 3 && (encodingId === 1 || encodingId === 10))
    if (!isUnicode) continue
    if (fmt === 12) format12Offset = subOffset
    else if (fmt === 4 && format4Offset === undefined) format4Offset = subOffset
  }

  if (format12Offset !== undefined) return parseCmapFormat12(view, format12Offset)
  if (format4Offset !== undefined) return parseCmapFormat4(view, format4Offset)
  return new Map()
}

/** Reads a TrueType or OpenType font, throwing an `OfficeError` for a file it cannot read. */
const readFont = (bytes: Uint8Array): ParsedFont => {
  if (bytes.length < 12) throw unsupported("Font data is too short")
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const sfnt = view.getUint32(0)
  const isTrueTypeTag = sfnt === 0x00010000 || sfnt === 0x74727565
  const isCffTag = sfnt === 0x4f54544f
  if (!isTrueTypeTag && !isCffTag) {
    throw unsupported("Unsupported font format: expected TTF or OTF")
  }
  const numTables = view.getUint16(4)
  if (12 + numTables * 16 > bytes.length) {
    throw unsupported("Truncated SFNT table directory")
  }

  const tables = new Map<string, TableRecord>()
  for (let i = 0; i < numTables; i++) {
    const rec = 12 + i * 16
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

  const postScriptName = readPostScriptName(bytes, tables.get("name"))
  const cmap = readCmap(bytes, tables.get("cmap"))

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
    tables,
    kerning: readKerning(bytes, tables)
  }
}

const noOutlines = (): never => {
  throw unsupported("Font has neither glyf/loca nor CFF outlines")
}

const fontError = (error: unknown): OfficeError =>
  Predicate.isTagged(error, "OfficeError") ? error as OfficeError : unsupported(`Malformed font: ${String(error)}`)

/** Reads a font where an effect cannot be used. A file out of shape throws as unsupported. */
export const readFontOrThrow = (bytes: Uint8Array): ParsedFont => {
  try {
    return readFont(bytes)
  } catch (error) {
    throw fontError(error)
  }
}

/** Reads a TrueType or OpenType font. A file cut short or out of shape fails as unsupported. */
export const parseFont = (bytes: Uint8Array): Effect.Effect<ParsedFont, OfficeError> =>
  Effect.try({ try: () => readFont(bytes), catch: fontError })

const hex4 = (n: number): string => Str.toUpperCase(Str.padStart(4, "0")(n.toString(16)))

export const measureParsedFontText = (font: ParsedFont, text: string, size: number): number => {
  let total = 0
  for (const ch of text) {
    const cp = Option.getOrElse(Str.codePointAt(0)(ch), () => 0x3f)
    const gid = font.cmap.get(cp) ?? 0
    const adv = font.advanceWidths[gid] ?? font.advanceWidths[0] ?? Math.round(font.unitsPerEm * 0.5)
    total += (adv / font.unitsPerEm) * size
  }
  return total
}

export const encodeFontHex = (
  font: ParsedFont,
  text: string,
  usedGlyphs: Map<number, string>
): string => {
  let hex = ""
  for (const ch of text) {
    const cp = Option.getOrElse(Str.codePointAt(0)(ch), () => 0x3f)
    const gid = font.cmap.get(cp) ?? 0
    if (!usedGlyphs.has(gid)) usedGlyphs.set(gid, ch)
    hex += hex4(gid)
  }
  return hex
}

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

const tableChecksum = (data: Uint8Array): number => {
  let sum = 0
  const len = data.length
  for (let i = 0; i < len; i += 4) {
    const b0 = data[i] ?? 0
    const b1 = data[i + 1] ?? 0
    const b2 = data[i + 2] ?? 0
    const b3 = data[i + 3] ?? 0
    sum = (sum + (((b0 << 24) | (b1 << 16) | (b2 << 8) | b3) >>> 0)) >>> 0
  }
  return sum
}

const pad4 = (n: number): number => (n + 3) & ~3

/**
 * Subsets a TrueType font by retaining only the glyph outlines referenced by
 * `usedGlyphIds` (plus `.notdef` and recursive composite components) while
 * keeping original glyph IDs intact for `/CIDToGIDMap /Identity`.
 */
export const subsetTrueType = (font: ParsedFont, usedGlyphIds: ReadonlySet<number>): Uint8Array => {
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
      const paddedLen = pad4(slice.length)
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

  // Copy head and set indexToLocFormat = 1 (long loca) and clear checkSumAdjustment
  const headRec = font.tables.get("head")!
  const newHead = new Uint8Array(font.bytes.subarray(headRec.offset, headRec.offset + headRec.length))
  const headView = new DataView(newHead.buffer)
  headView.setUint32(8, 0)
  headView.setInt16(50, 1)

  const copyTable = (tag: string): Uint8Array | undefined => {
    const rec = font.tables.get(tag)
    return rec === undefined ? undefined : font.bytes.subarray(rec.offset, rec.offset + rec.length)
  }

  const rawTables: Array<readonly [string, Uint8Array]> = [
    ["head", newHead],
    ["glyf", newGlyf],
    ["loca", newLoca]
  ]
  for (const tag of ["cmap", "cvt ", "fpgm", "hhea", "hmtx", "maxp", "name", "OS/2", "post", "prep"]) {
    const data = copyTable(tag)
    if (data !== undefined) rawTables.push([tag, data])
  }
  const outTables = Arr.sortWith(rawTables, ([tag]) => tag, Str.Order)

  const numTables = outTables.length
  let searchRange = 16
  let entrySelector = 0
  while (searchRange * 2 <= numTables * 16) {
    searchRange *= 2
    entrySelector++
  }
  const rangeShift = numTables * 16 - searchRange
  const headerSize = 12 + numTables * 16

  let totalSize = headerSize
  for (const [, data] of outTables) totalSize += pad4(data.length)

  const out = new Uint8Array(totalSize)
  const outView = new DataView(out.buffer)
  outView.setUint32(0, 0x00010000)
  outView.setUint16(4, numTables)
  outView.setUint16(6, searchRange)
  outView.setUint16(8, entrySelector)
  outView.setUint16(10, rangeShift)

  let dataOffset = headerSize
  let headOffsetInOut = 0
  for (let i = 0; i < numTables; i++) {
    const [tag, data] = outTables[i]!
    const rec = 12 + i * 16
    for (let c = 0; c < 4; c++) {
      out[rec + c] = Option.getOrElse(Str.charCodeAt(c)(tag), () => 0x20)
    }
    outView.setUint32(rec + 4, tableChecksum(data))
    outView.setUint32(rec + 8, dataOffset)
    outView.setUint32(rec + 12, data.length)
    out.set(data, dataOffset)
    if (tag === "head") headOffsetInOut = dataOffset
    dataOffset += pad4(data.length)
  }

  const wholeChecksum = tableChecksum(out)
  outView.setUint32(headOffsetInOut + 8, (0xb1b0afba - wholeChecksum) >>> 0)
  return out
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
