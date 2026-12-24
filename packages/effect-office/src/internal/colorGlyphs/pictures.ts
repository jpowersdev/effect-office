/**
 * Glyphs that are pictures: PNG and JPEG files in a font, at one or more sizes (`sbix`, and `CBDT`
 * with its index `CBLC`).
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import { type ImageInfo, tryInspectImage } from "../images.ts"
import { i16, tagAt, u16, u32, u8 } from "../shaping/tables.ts"
import type { Picture } from "./paint.ts"

/** Where a font keeps the glyphs of one size. */
interface Strike {
  readonly at: number
  /** Pixels to the size of the text. */
  readonly size: number
}

const largestFirst = <A extends Strike>(strikes: ReadonlyArray<A>): ReadonlyArray<A> =>
  Arr.sortWith(strikes, (strike) => 0 - strike.size, Num.Order)

export interface Pictures {
  readonly has: (glyph: number) => boolean
  readonly read: (glyph: number) => Picture | undefined
  /** Glyphs whose pictures a glyph shows, itself too. */
  readonly behind: (glyph: number) => ReadonlyArray<number>
}

// Apple's fonts

interface SbixGlyph {
  readonly glyph: number
  readonly kind: string
  readonly x: number
  readonly y: number
  readonly data: Uint8Array
}

const sbixStrikes = (sbix: Uint8Array): ReadonlyArray<Strike> => {
  const count = Math.min(u32(sbix, 4), Math.floor(Math.max(0, sbix.length - 8) / 4))
  return count === 0 ? [] : Arr.filter(
    Arr.makeBy(count, (i) => {
      const at = u32(sbix, 8 + i * 4)
      return { at, size: u16(sbix, at) }
    }),
    ({ size }) => size > 0
  )
}

const sbixGlyph = (sbix: Uint8Array, count: number, { at }: Strike, glyph: number): SbixGlyph | undefined => {
  if (glyph >= count) return undefined
  const [start, end] = [at + u32(sbix, at + 4 + glyph * 4), at + u32(sbix, at + 8 + glyph * 4)]
  if (!Num.between(end, { minimum: start + 8, maximum: sbix.length })) return undefined
  return {
    glyph,
    kind: tagAt(sbix, start + 4),
    x: i16(sbix, start),
    y: i16(sbix, start + 2),
    data: sbix.subarray(start + 8, end)
  }
}

/**
 * Reads `sbix`. `corner` gives the lower left corner of the outline of a glyph, from where its
 * picture is placed.
 */
export const readSbix = (
  sbix: Uint8Array,
  count: number,
  unitsPerEm: number,
  corner: (glyph: number) => readonly [x: number, y: number]
): Pictures => {
  const strikes = largestFirst(sbixStrikes(sbix))
  /** The glyph whose picture is shown, and whether it is turned around. */
  const follow = (strike: Strike, glyph: number): readonly [found: SbixGlyph, flipped: boolean] | undefined => {
    let found = sbixGlyph(sbix, count, strike, glyph)
    let flipped = false
    // One glyph can stand for another, though not without end
    for (let i = 0; i < 8 && found !== undefined && (found.kind === "dupe" || found.kind === "flip"); i++) {
      if (found.kind === "flip") flipped = !flipped
      found = sbixGlyph(sbix, count, strike, u16(found.data, 0))
    }
    return found === undefined ? undefined : [found, flipped]
  }
  return {
    // Some fonts have PDF or TIFF files, which are left to the outline
    has: (glyph) =>
      Arr.some(strikes, (strike) => {
        const found = follow(strike, glyph)?.[0]
        return found !== undefined && tryInspectImage(found.data) !== undefined
      }),
    behind: (glyph) =>
      Arr.dedupe([
        glyph,
        ...Arr.flatMap(strikes, (strike) => {
          const found: Array<number> = []
          let next = sbixGlyph(sbix, count, strike, glyph)
          for (let i = 0; i < 8 && next !== undefined && (next.kind === "dupe" || next.kind === "flip"); i++) {
            found.push(u16(next.data, 0))
            next = sbixGlyph(sbix, count, strike, u16(next.data, 0))
          }
          return found
        })
      ]),
    read: (glyph) => {
      for (const strike of strikes) {
        const [found, flipped] = follow(strike, glyph) ?? []
        const image = found === undefined ? undefined : tryInspectImage(found.data)
        if (found === undefined || image === undefined) continue
        const scale = unitsPerEm / strike.size
        const [left, bottom] = corner(glyph)
        const [x, y] = [left + found.x * scale, bottom + found.y * scale]
        const [width, height] = [image.width * scale, image.height * scale]
        return {
          _tag: "Picture",
          bytes: found.data,
          matrix: flipped === true ? [0 - width, 0, 0, height, x + width, y] : [width, 0, 0, height, x, y]
        }
      }
      return undefined
    }
  }
}

/** `sbix` with only some of the glyphs. */
export const subsetSbix = (sbix: Uint8Array, count: number, kept: ReadonlySet<number>): Uint8Array => {
  const strikes = sbixStrikes(sbix)
  const tableOf = ({ at }: Strike): Uint8Array => {
    const glyphs = Arr.makeBy(count, (glyph) => {
      const [start, end] = [at + u32(sbix, at + 4 + glyph * 4), at + u32(sbix, at + 8 + glyph * 4)]
      return kept.has(glyph) && start < end && end <= sbix.length ? sbix.subarray(start, end) : sbix.subarray(0, 0)
    })
    const head = 8 + count * 4
    const out = new Uint8Array(head + Num.sumAll(Arr.map(glyphs, (data) => data.length)))
    const view = new DataView(out.buffer)
    out.set(sbix.subarray(at, at + 4))
    let next = head
    for (const [i, data] of glyphs.entries()) {
      view.setUint32(4 + i * 4, next)
      out.set(data, next)
      next += data.length
    }
    view.setUint32(4 + count * 4, next)
    return out
  }
  const tables = Arr.map(strikes, tableOf)
  const out = new Uint8Array(8 + tables.length * 4 + Num.sumAll(Arr.map(tables, (table) => table.length)))
  const view = new DataView(out.buffer)
  out.set(sbix.subarray(0, 4))
  view.setUint32(4, tables.length)
  let at = 8 + tables.length * 4
  for (const [i, table] of tables.entries()) {
    view.setUint32(8 + i * 4, at)
    out.set(table, at)
    at += table.length
  }
  return out
}

// Google's older fonts

interface Metrics {
  readonly height: number
  readonly width: number
  readonly x: number
  readonly y: number
  readonly advance: number
}

const i8 = (bytes: Uint8Array, at: number): number => (u8(bytes, at) << 24) >> 24

const readMetrics = (bytes: Uint8Array, at: number): Metrics => ({
  height: u8(bytes, at),
  width: u8(bytes, at + 1),
  x: i8(bytes, at + 2),
  y: i8(bytes, at + 3),
  advance: u8(bytes, at + 4)
})

interface BitmapSize extends Strike {
  /** Pixels to the size of the text, across. */
  readonly across: number
  readonly list: number
  readonly ranges: number
  readonly first: number
  readonly last: number
}

const bitmapSizes = (cblc: Uint8Array): ReadonlyArray<BitmapSize> => {
  const count = Math.min(u32(cblc, 4), Math.floor(Math.max(0, cblc.length - 8) / 48))
  return count === 0 ? [] : Arr.filter(
    Arr.makeBy(count, (i): BitmapSize => {
      const at = 8 + i * 48
      return {
        at,
        size: u8(cblc, at + 45),
        across: u8(cblc, at + 44),
        list: u32(cblc, at),
        ranges: Math.min(u32(cblc, at + 8), Math.floor(cblc.length / 8)),
        first: u16(cblc, at + 40),
        last: u16(cblc, at + 42)
      }
    }),
    ({ across, size }) => size > 0 && across > 0
  )
}

interface Located {
  readonly format: number
  readonly start: number
  readonly end: number
  /** The measures that all glyphs of a range share. */
  readonly metrics: Metrics | undefined
}

/** Where the data of a glyph is, by one of the five kinds of index. */
const locate = (cblc: Uint8Array, { first, last, list, ranges }: BitmapSize, glyph: number): Located | undefined => {
  if (!Num.between(glyph, { minimum: first, maximum: last })) return undefined
  for (let i = 0; i < ranges; i++) {
    const range = list + i * 8
    const [from, to] = [u16(cblc, range), u16(cblc, range + 2)]
    if (!Num.between(glyph, { minimum: from, maximum: to })) continue
    const at = list + u32(cblc, range + 4)
    const [kind, format, data] = [u16(cblc, at), u16(cblc, at + 2), u32(cblc, at + 4)]
    const index = glyph - from
    const found = (start: number, end: number, metrics?: Metrics): Located | undefined =>
      end > start ? { format, start: data + start, end: data + end, metrics } : undefined
    if (kind === 1) return found(u32(cblc, at + 8 + index * 4), u32(cblc, at + 12 + index * 4))
    if (kind === 3) return found(u16(cblc, at + 8 + index * 2), u16(cblc, at + 10 + index * 2))
    if (kind === 2) {
      const size = u32(cblc, at + 8)
      return found(index * size, (index + 1) * size, readMetrics(cblc, at + 12))
    }
    if (kind === 4) {
      const count = Math.min(u32(cblc, at + 8), Math.floor(cblc.length / 4))
      for (let k = 0; k < count; k++) {
        const pair = at + 12 + k * 4
        if (u16(cblc, pair) === glyph) return found(u16(cblc, pair + 2), u16(cblc, pair + 6))
      }
      return undefined
    }
    if (kind === 5) {
      const size = u32(cblc, at + 8)
      const count = Math.min(u32(cblc, at + 20), Math.floor(cblc.length / 2))
      for (let k = 0; k < count; k++) {
        if (u16(cblc, at + 24 + k * 2) === glyph) {
          return found(k * size, (k + 1) * size, readMetrics(cblc, at + 12))
        }
      }
    }
    return undefined
  }
  return undefined
}

interface Bitmap {
  readonly metrics: Metrics
  readonly data: Uint8Array
}

const bitmapAt = (cbdt: Uint8Array, { end, format, metrics, start }: Located): Bitmap | undefined => {
  if (end > cbdt.length) return undefined
  const head = format === 17 ? 5 : format === 18 ? 8 : format === 19 ? 0 : undefined
  if (head === undefined) return undefined
  const own = head === 0 ? metrics : readMetrics(cbdt, start)
  const length = u32(cbdt, start + head)
  const from = start + head + 4
  return own === undefined || from + length > cbdt.length ? undefined : {
    metrics: own,
    data: cbdt.subarray(from, from + length)
  }
}

/** Reads `CBDT` by its index. */
export const readCbdt = (cblc: Uint8Array, cbdt: Uint8Array, unitsPerEm: number): Pictures => {
  const sizes = largestFirst(bitmapSizes(cblc))
  const find = (glyph: number): readonly [size: BitmapSize, bitmap: Bitmap, image: ImageInfo] | undefined => {
    for (const size of sizes) {
      const located = locate(cblc, size, glyph)
      const bitmap = located === undefined ? undefined : bitmapAt(cbdt, located)
      const image = bitmap === undefined ? undefined : tryInspectImage(bitmap.data)
      if (bitmap !== undefined && image !== undefined) return [size, bitmap, image]
    }
    return undefined
  }
  return {
    has: (glyph) => find(glyph) !== undefined,
    behind: (glyph) => [glyph],
    read: (glyph) => {
      const found = find(glyph)
      if (found === undefined) return undefined
      const [{ across, size }, { data, metrics }, image] = found
      const [scaleX, scaleY] = [unitsPerEm / across, unitsPerEm / size]
      const [width, height] = [metrics.width || image.width, metrics.height || image.height]
      return {
        _tag: "Picture",
        bytes: data,
        matrix: [
          width * scaleX,
          0,
          0,
          height * scaleY,
          metrics.x * scaleX,
          (metrics.y - height) * scaleY
        ]
      }
    }
  }
}

/** `CBLC` and `CBDT` with only some of the glyphs. */
export const subsetCbdt = (
  cblc: Uint8Array,
  cbdt: Uint8Array,
  kept: ReadonlySet<number>
): readonly [cblc: Uint8Array, cbdt: Uint8Array] => {
  const glyphs = Arr.sort([...kept], Num.Order)
  const pictures: Array<Uint8Array> = []
  let length = 4
  // Each glyph gets a range of its own, with its measures beside its picture
  const sizes = Arr.filter(
    Arr.map(bitmapSizes(cblc), (size) => ({
      size,
      own: Arr.flatMap(glyphs, (glyph) => {
        const located = locate(cblc, size, glyph)
        const bitmap = located === undefined ? undefined : bitmapAt(cbdt, located)
        return bitmap === undefined ? [] : [{ glyph, bitmap }]
      })
    })),
    ({ own }) => own.length > 0
  )
  const rangeSize = 8 + 16
  const total = 8 + sizes.length * 48 + Num.sumAll(Arr.map(sizes, ({ own }) => own.length * rangeSize))
  const index = new Uint8Array(total)
  const view = new DataView(index.buffer)
  index.set([0, 3, 0, 0])
  view.setUint32(4, sizes.length)
  let list = 8 + sizes.length * 48
  for (const [i, { own, size }] of sizes.entries()) {
    const at = 8 + i * 48
    index.set(cblc.subarray(size.at, size.at + 48), at)
    view.setUint32(at, list)
    view.setUint32(at + 4, own.length * rangeSize)
    view.setUint32(at + 8, own.length)
    view.setUint16(at + 40, own[0]!.glyph)
    view.setUint16(at + 42, own[own.length - 1]!.glyph)
    for (const [k, { bitmap: { data, metrics }, glyph }] of own.entries()) {
      const range = list + k * 8
      const table = own.length * 8 + k * 16
      view.setUint16(range, glyph)
      view.setUint16(range + 2, glyph)
      view.setUint32(range + 4, table)
      view.setUint16(list + table, 1)
      view.setUint16(list + table + 2, 17)
      view.setUint32(list + table + 4, length)
      const picture = new Uint8Array(9 + data.length)
      picture.set([metrics.height, metrics.width, metrics.x & 0xff, metrics.y & 0xff, metrics.advance])
      new DataView(picture.buffer).setUint32(5, data.length)
      picture.set(data, 9)
      pictures.push(picture)
      view.setUint32(list + table + 12, picture.length)
      length += picture.length
    }
    list += own.length * rangeSize
  }
  const out = new Uint8Array(length)
  out.set([0, 3, 0, 0])
  let at = 4
  for (const picture of pictures) {
    out.set(picture, at)
    at += picture.length
  }
  return [index, out]
}
