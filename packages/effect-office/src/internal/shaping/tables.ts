/**
 * Reads the parts that the layout tables of a font share: numbers, offsets, coverage tables and
 * class definitions, in their usual and their 24-bit formats.
 *
 * A table is its bytes and a position. Reads past the end answer 0.
 *
 * @internal
 */
import { Digest } from "./buffer.ts"
import { isWithin } from "./numbers.ts"

export type Bytes = Uint8Array

export const u8 = (bytes: Bytes, at: number): number => bytes[at] ?? 0
export const u16 = (bytes: Bytes, at: number): number => at + 1 < bytes.length ? (bytes[at]! << 8) | bytes[at + 1]! : 0
export const i16 = (bytes: Bytes, at: number): number => (u16(bytes, at) << 16) >> 16
export const u24 = (bytes: Bytes, at: number): number =>
  at + 2 < bytes.length ? (bytes[at]! << 16) | (bytes[at + 1]! << 8) | bytes[at + 2]! : 0
export const u32 = (bytes: Bytes, at: number): number =>
  at + 3 < bytes.length
    ? ((bytes[at]! << 24) | (bytes[at + 1]! << 16) | (bytes[at + 2]! << 8) | bytes[at + 3]!) >>> 0
    : 0
export const i32 = (bytes: Bytes, at: number): number => u32(bytes, at) | 0
/** Reads a number of 2 or 3 bytes. */
export const uint = (bytes: Bytes, at: number, width: number): number => width === 2 ? u16(bytes, at) : u24(bytes, at)

export const tagAt = (bytes: Bytes, at: number): string =>
  String.fromCharCode(u8(bytes, at), u8(bytes, at + 1), u8(bytes, at + 2), u8(bytes, at + 3))

/** Whether `count` items of `size` bytes fit from `at`. */
export const fits = (bytes: Bytes, at: number, count: number, size: number): boolean =>
  at + count * size <= bytes.length

/** Finds the place of each glyph that a table covers. */
export interface Coverage {
  /** The place of the glyph in the table, or -1. */
  readonly get: (glyph: number) => number
  readonly digest: Digest
  readonly each: (visit: (glyph: number, index: number) => void) => void
}

/** Finds the record of a range that has a glyph, of records that start with first and last glyph. */
const findRange = (
  bytes: Bytes,
  records: number,
  count: number,
  width: number,
  size: number,
  glyph: number
): number => {
  let low = 0
  let high = count
  while (low < high) {
    const middle = (low + high) >> 1
    const at = records + middle * size
    if (uint(bytes, at + width, width) < glyph) low = middle + 1
    else if (uint(bytes, at, width) > glyph) high = middle
    else return at
  }
  return -1
}

const coverageAt = (bytes: Bytes, at: number): Coverage | undefined => {
  if (at + 4 > bytes.length) return undefined
  const format = u16(bytes, at)
  if (!isWithin(format, 1, 4)) return undefined
  const width = format > 2 ? 3 : 2
  const records = at + 2 + width
  const count = uint(bytes, at + 2, width)
  const digest = new Digest()
  if (format === 1 || format === 3) {
    const glyphs = fits(bytes, records, count, width) ? count : 0
    for (let i = 0; i < glyphs; i++) digest.add(uint(bytes, records + i * width, width))
    return {
      digest,
      get: (glyph) => {
        let low = 0
        let high = glyphs
        while (low < high) {
          const middle = (low + high) >> 1
          const found = uint(bytes, records + middle * width, width)
          if (found < glyph) low = middle + 1
          else if (found > glyph) high = middle
          else return middle
        }
        return -1
      },
      each: (visit) => {
        for (let i = 0; i < glyphs; i++) visit(uint(bytes, records + i * width, width), i)
      }
    }
  }
  const size = width * 3
  const limit = width === 2 ? 0xffff : 0xffffff
  const ranges = fits(bytes, records, count, size) ? count : 0
  for (let i = 0; i < ranges; i++) {
    const range = records + i * size
    digest.addRange(uint(bytes, range, width), uint(bytes, range + width, width))
  }
  return {
    digest,
    get: (glyph) => {
      const range = findRange(bytes, records, ranges, width, size, glyph)
      if (range < 0) return -1
      const index = uint(bytes, range + 2 * width, width) + glyph - uint(bytes, range, width)
      return index > limit ? -1 : index
    },
    each: (visit) => {
      for (let i = 0; i < ranges; i++) {
        const range = records + i * size
        const first = uint(bytes, range, width)
        const last = Math.min(uint(bytes, range + width, width), first + 0xffff)
        const start = uint(bytes, range + 2 * width, width)
        for (let glyph = first; glyph <= last; glyph++) visit(glyph, start + glyph - first)
      }
    }
  }
}

/** The class of each glyph, 0 for those that have none. */
export type ClassOf = (glyph: number) => number

/** Remembers what was worked out for a glyph, as most text uses few of them. */
export const rememberByGlyph = (find: (glyph: number) => number): (glyph: number) => number => {
  const found = new Map<number, number>()
  return (glyph) => {
    const known = found.get(glyph)
    if (known !== undefined) return known
    const value = find(glyph)
    found.set(glyph, value)
    return value
  }
}

const classesAt = (bytes: Bytes, at: number): ClassOf | undefined => {
  if (at + 4 > bytes.length) return undefined
  const format = u16(bytes, at)
  if (!isWithin(format, 1, 4)) return undefined
  const width = format > 2 ? 3 : 2
  if (format === 1 || format === 3) {
    const first = uint(bytes, at + 2, width)
    const count = uint(bytes, at + 2 + width, width)
    const values = at + 2 + 2 * width
    if (!fits(bytes, values, count, width)) return () => 0
    return (glyph) => glyph >= first && glyph - first < count ? uint(bytes, values + (glyph - first) * width, width) : 0
  }
  const count = uint(bytes, at + 2, width)
  const records = at + 2 + width
  const size = 2 * width + 2
  if (!fits(bytes, records, count, size)) return () => 0
  return rememberByGlyph((glyph) => {
    const range = findRange(bytes, records, count, width, size, glyph)
    return range < 0 ? 0 : u16(bytes, range + 2 * width)
  })
}

export const noClasses: ClassOf = () => 0

/** The coverage table at an offset from `from`, where 0 stands for none. */
export const coverageFrom = (bytes: Bytes, from: number, offset: number): Coverage | undefined =>
  offset === 0 ? undefined : coverageAt(bytes, from + offset)

export const classesFrom = (bytes: Bytes, from: number, offset: number): ClassOf =>
  (offset === 0 ? undefined : classesAt(bytes, from + offset)) ?? noClasses
