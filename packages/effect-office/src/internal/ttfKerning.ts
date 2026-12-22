/**
 * Pair kerning from a TrueType or OpenType font: the `kern` feature of the `GPOS` table
 * (pair adjustment lookups), or the legacy `kern` table when the font has no `GPOS` kerning.
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"

interface TableRecord {
  readonly offset: number
  readonly length: number
}

/** The horizontal adjustment between two glyphs, in font units (negative brings them closer). */
export type Kerning = (left: number, right: number) => number

const noKerning: Kerning = () => 0

/** Reads big-endian values, answering 0 past the end of the table instead of throwing. */
const reader = (bytes: Uint8Array, table: TableRecord) => {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const end = Math.min(bytes.length, table.offset + table.length)
  const inside = (at: number, size: number) => at >= table.offset && at + size <= end
  return {
    u16: (at: number): number => inside(at, 2) ? view.getUint16(at) : 0,
    i16: (at: number): number => inside(at, 2) ? view.getInt16(at) : 0,
    u32: (at: number): number => inside(at, 4) ? view.getUint32(at) : 0,
    tag: (at: number): string =>
      inside(at, 4) ? String.fromCharCode(bytes[at]!, bytes[at + 1]!, bytes[at + 2]!, bytes[at + 3]!) : ""
  }
}

type Reader = ReturnType<typeof reader>

// Caps keep a malformed or hostile font from making the reader loop for long
const maxRecords = 65_536

const bitCount = (n: number): number => {
  let count = 0
  for (let bits = n; bits !== 0; bits &= bits - 1) count++
  return count
}

/** Offset of XAdvance within a value record, or undefined when the record has none. */
const xAdvanceOffset = (valueFormat: number): number | undefined =>
  (valueFormat & 0x4) === 0 ? undefined : bitCount(valueFormat & 0x3) * 2

/** The coverage index of a glyph, or -1 when the coverage table does not list it. */
const coverageIndex = (r: Reader, at: number, glyph: number): number => {
  const format = r.u16(at)
  if (format === 1) {
    const count = Math.min(r.u16(at + 2), maxRecords)
    let low = 0
    let high = count - 1
    while (low <= high) {
      const mid = (low + high) >> 1
      const value = r.u16(at + 4 + mid * 2)
      if (value === glyph) return mid
      if (value < glyph) low = mid + 1
      else high = mid - 1
    }
    return -1
  }
  if (format === 2) {
    const count = Math.min(r.u16(at + 2), maxRecords)
    let low = 0
    let high = count - 1
    while (low <= high) {
      const mid = (low + high) >> 1
      const record = at + 4 + mid * 6
      const start = r.u16(record)
      const end = r.u16(record + 2)
      if (glyph < start) high = mid - 1
      else if (glyph > end) low = mid + 1
      else return r.u16(record + 4) + glyph - start
    }
  }
  return -1
}

const glyphClass = (r: Reader, at: number, glyph: number): number => {
  const format = r.u16(at)
  if (format === 1) {
    const start = r.u16(at + 2)
    const count = Math.min(r.u16(at + 4), maxRecords)
    return glyph >= start && glyph < start + count ? r.u16(at + 6 + (glyph - start) * 2) : 0
  }
  if (format === 2) {
    const count = Math.min(r.u16(at + 2), maxRecords)
    let low = 0
    let high = count - 1
    while (low <= high) {
      const mid = (low + high) >> 1
      const record = at + 4 + mid * 6
      if (glyph < r.u16(record)) high = mid - 1
      else if (glyph > r.u16(record + 2)) low = mid + 1
      else return r.u16(record + 4)
    }
  }
  return 0
}

/** The adjustment a pair adjustment subtable gives a pair, or undefined when it does not cover the pair. */
const pairAdjustment = (r: Reader, at: number, left: number, right: number): number | undefined => {
  const format = r.u16(at)
  const covered = coverageIndex(r, at + r.u16(at + 2), left)
  if (covered < 0) return undefined
  const valueFormat1 = r.u16(at + 4)
  const valueFormat2 = r.u16(at + 6)
  const advance = xAdvanceOffset(valueFormat1)
  const size1 = bitCount(valueFormat1) * 2
  const size2 = bitCount(valueFormat2) * 2
  if (format === 1) {
    if (covered >= r.u16(at + 8)) return undefined
    const pairSet = at + r.u16(at + 10 + covered * 2)
    const count = Math.min(r.u16(pairSet), maxRecords)
    const recordSize = 2 + size1 + size2
    let low = 0
    let high = count - 1
    while (low <= high) {
      const mid = (low + high) >> 1
      const record = pairSet + 2 + mid * recordSize
      const second = r.u16(record)
      if (second === right) return advance === undefined ? 0 : r.i16(record + 2 + advance)
      if (second < right) low = mid + 1
      else high = mid - 1
    }
    return undefined
  }
  if (format === 2) {
    const class1 = glyphClass(r, at + r.u16(at + 8), left)
    const class2 = glyphClass(r, at + r.u16(at + 10), right)
    const class1Count = r.u16(at + 12)
    const class2Count = r.u16(at + 14)
    if (class1 >= class1Count || class2 >= class2Count) return undefined
    const record = at + 16 + (class1 * class2Count + class2) * (size1 + size2)
    return advance === undefined ? 0 : r.i16(record + advance)
  }
  return undefined
}

/** The pair adjustment subtables of the lookups the `kern` feature uses, in lookup order. */
const gposKernSubtables = (r: Reader, gpos: number): ReadonlyArray<number> => {
  const scriptList = gpos + r.u16(gpos + 4)
  const featureList = gpos + r.u16(gpos + 6)
  const lookupList = gpos + r.u16(gpos + 8)
  const featureCount = Math.min(r.u16(featureList), maxRecords)
  const isKern = (index: number) => index < featureCount && r.tag(featureList + 2 + index * 6) === "kern"

  // The default language of the DFLT script, else of latn, else of the first script
  const scriptCount = Math.min(r.u16(scriptList), maxRecords)
  const scripts = Arr.makeBy(scriptCount, (i) => ({
    tag: r.tag(scriptList + 2 + i * 6),
    offset: scriptList + r.u16(scriptList + 6 + i * 6)
  }))
  const script = Arr.findFirst(scripts, (s) => s.tag === "DFLT").pipe(
    Option.orElse(() => Arr.findFirst(scripts, (s) => s.tag === "latn")),
    Option.getOrUndefined
  ) ?? scripts[0]
  const defaultLangSys = script === undefined ? 0 : r.u16(script.offset)
  const langSys = script === undefined || defaultLangSys === 0 ? undefined : script.offset + defaultLangSys
  const features = langSys === undefined
    ? Arr.filter(Arr.makeBy(featureCount, (i) => i), isKern)
    : Arr.filter(
      Arr.makeBy(Math.min(r.u16(langSys + 4), maxRecords), (i) => r.u16(langSys + 6 + i * 2)),
      isKern
    )

  const lookupCount = r.u16(lookupList)
  const lookups = new Set<number>()
  for (const feature of features) {
    const table = featureList + r.u16(featureList + 2 + feature * 6 + 4)
    const count = Math.min(r.u16(table + 2), maxRecords)
    for (let i = 0; i < count; i++) {
      const index = r.u16(table + 4 + i * 2)
      if (index < lookupCount) lookups.add(index)
    }
  }

  const subtables: Array<number> = []
  for (const index of Arr.sort([...lookups], Num.Order)) {
    const lookup = lookupList + r.u16(lookupList + 2 + index * 2)
    const type = r.u16(lookup)
    const count = Math.min(r.u16(lookup + 4), maxRecords)
    for (let i = 0; i < count; i++) {
      const subtable = lookup + r.u16(lookup + 6 + i * 2)
      if (type === 2) subtables.push(subtable)
      // An extension subtable points to a subtable of another type with a 32-bit offset
      else if (type === 9 && r.u16(subtable + 2) === 2) subtables.push(subtable + r.u32(subtable + 4))
    }
  }
  return subtables
}

const legacyKerning = (r: Reader, kern: number): Kerning | undefined => {
  // Version 0 (Microsoft) header; Apple's version 1 tables are not read
  if (r.u16(kern) !== 0) return undefined
  const tableCount = Math.min(r.u16(kern + 2), 64)
  const pairs = new Map<number, number>()
  let at = kern + 4
  for (let t = 0; t < tableCount; t++) {
    const length = r.u16(at + 2)
    const coverage = r.u16(at + 4)
    // Horizontal, format 0, not cross-stream or minimum values
    if ((coverage & 0xff07) === 0x0001) {
      const count = Math.min(r.u16(at + 6), maxRecords)
      for (let i = 0; i < count; i++) {
        const record = at + 14 + i * 6
        const key = r.u16(record) * 65_536 + r.u16(record + 2)
        if (!pairs.has(key)) pairs.set(key, r.i16(record + 4))
      }
    }
    if (length < 6) break
    at += length
  }
  return pairs.size === 0 ? undefined : (left, right) => pairs.get(left * 65_536 + right) ?? 0
}

/** Reads a font's pair kerning; a font without any reads as no kerning. */
export const readKerning = (bytes: Uint8Array, tables: ReadonlyMap<string, TableRecord>): Kerning => {
  const gpos = tables.get("GPOS")
  if (gpos !== undefined) {
    const r = reader(bytes, gpos)
    const subtables = gposKernSubtables(r, gpos.offset)
    if (subtables.length > 0) {
      const cache = new Map<number, number>()
      return (left, right) => {
        const key = left * 65_536 + right
        const cached = cache.get(key)
        if (cached !== undefined) return cached
        let value = 0
        for (const subtable of subtables) {
          const adjustment = pairAdjustment(r, subtable, left, right)
          if (adjustment !== undefined) {
            value = adjustment
            break
          }
        }
        if (cache.size < 100_000) cache.set(key, value)
        return value
      }
    }
  }
  const kern = tables.get("kern")
  return kern === undefined ? noKerning : legacyKerning(reader(bytes, kern), kern.offset) ?? noKerning
}
