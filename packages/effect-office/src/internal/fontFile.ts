/**
 * The files fonts come in: plain (TTF, OTF), collections (TTC) and packed for the web (WOFF,
 * WOFF2).
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import { compress, decompressUpTo } from "./compression.ts"

export type Tables = ReadonlyMap<string, Uint8Array>

const unsupported = (message: string) => OfficeError.make({ reason: Unsupported.make({ message }) })

/** More than any font needs unpacked, so a small file cannot fill the memory. */
const maxUnpacked = 256 * 1024 * 1024

const trueTypeFlavor = 0x00010000
const cffFlavor = 0x4f54544f
const collectionFlavor = 0x74746366

const pad4 = (n: number): number => (n + 3) & ~3

const checksum = (data: Uint8Array): number => {
  let sum = 0
  const whole = data.length & ~3
  for (let i = 0; i < whole; i += 4) {
    sum = (sum + ((data[i]! << 24) | (data[i + 1]! << 16) | (data[i + 2]! << 8) | data[i + 3]!)) | 0
  }
  for (let i = whole; i < data.length; i++) sum = (sum + (data[i]! << (24 - (i & 3) * 8))) | 0
  return sum >>> 0
}

const writeTag = (out: Uint8Array, at: number, tag: string): void => {
  for (let i = 0; i < 4; i++) out[at + i] = Option.getOrElse(Str.charCodeAt(i)(tag), () => 0x20)
}

const flavorOf = (tables: Tables): number => tables.has("glyf") ? trueTypeFlavor : cffFlavor

/** Writes tables as one TTF or OTF file, with fresh checksums. */
export const writeSfnt = (tables: Tables): Uint8Array => {
  const list = Arr.sortWith([...tables], ([tag]) => tag, Str.Order)
  const count = list.length
  let size = 12 + count * 16
  for (const [, data] of list) size += pad4(data.length)
  const out = new Uint8Array(size)
  const view = new DataView(out.buffer)
  const selector = Math.floor(Math.log2(Math.max(1, count)))
  view.setUint32(0, flavorOf(tables))
  view.setUint16(4, count)
  view.setUint16(6, 16 << selector)
  view.setUint16(8, selector)
  view.setUint16(10, count * 16 - (16 << selector))
  let at = 12 + count * 16
  let head = -1
  for (const [i, [tag, data]] of list.entries()) {
    out.set(data, at)
    if (tag === "head" && data.length >= 12) {
      head = at
      // The checksum of the file is worked out with none in it
      view.setUint32(at + 8, 0)
    }
    const record = 12 + i * 16
    writeTag(out, record, tag)
    view.setUint32(record + 4, checksum(out.subarray(at, at + data.length)))
    view.setUint32(record + 8, at)
    view.setUint32(record + 12, data.length)
    at += pad4(data.length)
  }
  if (head >= 0) view.setUint32(head + 8, (0xb1b0afba - checksum(out)) >>> 0)
  return out
}

// -- WOFF ---------------------------------------------------------------------------

const readWoff = (bytes: Uint8Array): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.gen(function*() {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
    const count = bytes.length < 44 ? 0 : view.getUint16(12)
    if (count === 0 || 44 + count * 20 > bytes.length) return yield* unsupported("The WOFF font is cut short")
    const tables = new Map<string, Uint8Array>()
    let left = maxUnpacked
    for (let i = 0; i < count; i++) {
      const record = 44 + i * 20
      const tag = String.fromCharCode(...bytes.subarray(record, record + 4))
      const offset = view.getUint32(record + 4)
      const packed = view.getUint32(record + 8)
      const size = view.getUint32(record + 12)
      if (offset + packed > bytes.length) return yield* unsupported(`The ${tag} table of the WOFF font is cut short`)
      const data = bytes.subarray(offset, offset + packed)
      if (packed >= size) {
        tables.set(tag, data.subarray(0, size))
        continue
      }
      const unpacked = yield* decompressUpTo(data, "deflate", Math.min(size, left))
      if (unpacked === undefined || unpacked.data.length !== size) {
        return yield* unsupported(`The ${tag} table of the WOFF font is damaged`)
      }
      left -= size
      tables.set(tag, unpacked.data)
    }
    return writeSfnt(tables)
  })

export const writeWoff = (tables: Tables): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.gen(function*() {
    // The file keeps the checksums of the plain font
    const plain = writeSfnt(tables)
    const from = new DataView(plain.buffer)
    const count = from.getUint16(4)
    const parts: Array<Uint8Array> = []
    const header = new Uint8Array(44 + count * 20)
    const view = new DataView(header.buffer)
    let at = header.length
    for (let i = 0; i < count; i++) {
      const record = 12 + i * 16
      const offset = from.getUint32(record + 8)
      const data = plain.subarray(offset, offset + from.getUint32(record + 12))
      const packed = yield* compress(data, "deflate")
      const stored = packed.length < data.length ? packed : data
      const out = 44 + i * 20
      header.set(plain.subarray(record, record + 4), out)
      view.setUint32(out + 4, at)
      view.setUint32(out + 8, stored.length)
      view.setUint32(out + 12, data.length)
      view.setUint32(out + 16, from.getUint32(record + 4))
      const padded = new Uint8Array(pad4(stored.length))
      padded.set(stored)
      parts.push(padded)
      at += padded.length
    }
    writeTag(header, 0, "wOFF")
    view.setUint32(4, flavorOf(tables))
    view.setUint32(8, at)
    view.setUint16(12, count)
    view.setUint32(16, plain.length)
    view.setUint16(20, 1)
    return Bytes.concat([header, ...parts])
  })

// -- WOFF2 --------------------------------------------------------------------------

/** The tables WOFF2 names by number. */
const knownTags: ReadonlyArray<string> = Arr.map(
  Str.split(",")(
    "cmap,head,hhea,hmtx,maxp,name,OS/2,post,cvt,fpgm,glyf,loca,prep,CFF,VORG,EBDT,EBLC,gasp,hdmx,kern,LTSH,PCLT," +
      "VDMX,vhea,vmtx,BASE,GDEF,GPOS,GSUB,EBSC,JSTF,MATH,CBDT,CBLC,COLR,CPAL,SVG,sbix,acnt,avar,bdat,bloc,bsln," +
      "cvar,fdsc,feat,fmtx,fvar,gvar,hsty,just,lcar,mort,morx,opbd,prop,trak,Zapf,Silf,Glat,Gloc,Feat,Sill"
  ),
  Str.padEnd(4, " ")
)

/** Reads values one after another; reading past the end throws a `RangeError`. */
class Cursor {
  readonly view: DataView
  readonly bytes: Uint8Array
  at = 0
  constructor(bytes: Uint8Array) {
    this.bytes = bytes
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  }
  u8(): number {
    return this.view.getUint8(this.at++)
  }
  u16(): number {
    this.at += 2
    return this.view.getUint16(this.at - 2)
  }
  i16(): number {
    this.at += 2
    return this.view.getInt16(this.at - 2)
  }
  u32(): number {
    this.at += 4
    return this.view.getUint32(this.at - 4)
  }
  take(length: number): Uint8Array {
    if (this.at + length > this.bytes.length) throw new RangeError("The font is cut short")
    this.at += length
    return this.bytes.subarray(this.at - length, this.at)
  }
  /** A number in as few bytes as it needs, seven bits each. */
  base128(): number {
    let value = 0
    for (let i = 0; i < 5; i++) {
      const byte = this.u8()
      value = value * 128 + (byte & 127)
      if ((byte & 128) === 0) return value
    }
    throw new RangeError("A length in the font is too long")
  }
  /** A number that is mostly below 253. */
  short(): number {
    const code = this.u8()
    return code === 253 ? this.u16() : code === 255 ? this.u8() + 253 : code === 254 ? this.u8() + 506 : code
  }
}

/** Collects bytes without knowing how many there will be. */
class Sink {
  bytes = new Uint8Array(1024)
  length = 0
  private room(more: number): void {
    if (this.length + more <= this.bytes.length) return
    if (this.length + more > maxUnpacked) throw new RangeError("The font is too large")
    const next = new Uint8Array(Math.max(this.length + more, this.bytes.length * 2))
    next.set(this.bytes.subarray(0, this.length))
    this.bytes = next
  }
  u8(value: number): void {
    this.room(1)
    this.bytes[this.length++] = value
  }
  u16(value: number): void {
    this.room(2)
    this.bytes[this.length++] = value >> 8
    this.bytes[this.length++] = value
  }
  add(data: Uint8Array): void {
    this.room(data.length)
    this.bytes.set(data, this.length)
    this.length += data.length
  }
  pad(): void {
    while ((this.length & 3) !== 0) this.u8(0)
  }
  done(): Uint8Array {
    return this.bytes.slice(0, this.length)
  }
}

interface Rebuilt {
  readonly glyf: Uint8Array
  readonly loca: Uint8Array
  readonly long: boolean
  /** The left edge of each glyph, which some fonts leave out of their metrics. */
  readonly lefts: Int16Array
}

/** Puts the outlines of a font back together; WOFF2 takes them apart to pack them better. */
const rebuildOutlines = (data: Uint8Array): Rebuilt => {
  const header = new Cursor(data)
  header.u16()
  const options = header.u16()
  const count = header.u16()
  const format = header.u16()
  const sizes = Arr.makeBy(7, () => header.u32())
  const [contours, points, flags, coordinates, composites, boxes, instructions] = Arr.map(
    sizes,
    (size) => new Cursor(header.take(size))
  ) as [Cursor, Cursor, Cursor, Cursor, Cursor, Cursor, Cursor]
  const overlaps = (options & 1) === 0 ? undefined : header.take((count + 7) >> 3)
  const hasBox = boxes.take(((count + 31) >> 5) * 4)
  const out = new Sink()
  const offsets: Array<number> = []
  const lefts = new Int16Array(count)

  for (let glyph = 0; glyph < count; glyph++) {
    offsets.push(out.length)
    const contourCount = contours.i16()
    const boxed = (hasBox[glyph >> 3]! & (0x80 >> (glyph & 7))) !== 0
    if (contourCount === 0) {
      if (boxed) throw new RangeError("An empty glyph of the font has a size")
      continue
    }
    if (contourCount < 0) {
      if (!boxed) throw new RangeError("A glyph of the font has no size")
      const from = composites.at
      let instructed = false
      for (let more = true; more;) {
        const part = composites.u16()
        composites.at += 2 + ((part & 1) !== 0 ? 4 : 2) +
          ((part & 8) !== 0 ? 2 : (part & 0x40) !== 0 ? 4 : (part & 0x80) !== 0 ? 8 : 0)
        instructed ||= (part & 0x100) !== 0
        more = (part & 0x20) !== 0
      }
      const length = composites.at - from
      composites.at = from
      out.u16(0xffff)
      const box = boxes.take(8)
      lefts[glyph] = (box[0]! << 8) | box[1]!
      out.add(box)
      out.add(composites.take(length))
      if (instructed) {
        const size = coordinates.short()
        out.u16(size)
        out.add(instructions.take(size))
      }
      out.pad()
      continue
    }

    const ends: Array<number> = []
    let total = 0
    for (let i = 0; i < contourCount; i++) {
      total += points.short()
      ends.push(total - 1)
    }
    const pointFlags = flags.take(total)
    const xs = new Int32Array(total)
    const ys = new Int32Array(total)
    let x = 0
    let y = 0
    let [left, bottom, right, top] = [Infinity, Infinity, -Infinity, -Infinity]
    const signed = (flag: number, value: number): number => (flag & 1) !== 0 ? value : -value
    for (let i = 0; i < total; i++) {
      const flag = pointFlags[i]! & 127
      if (flag < 10) y += signed(flag, ((flag & 14) << 7) + coordinates.u8())
      else if (flag < 20) x += signed(flag, (((flag - 10) & 14) << 7) + coordinates.u8())
      else if (flag < 84) {
        const high = flag - 20
        const low = coordinates.u8()
        x += signed(flag, 1 + (high & 0x30) + (low >> 4))
        y += signed(flag >> 1, 1 + ((high & 0x0c) << 2) + (low & 15))
      } else if (flag < 120) {
        const high = flag - 84
        x += signed(flag, 1 + (Math.floor(high / 12) << 8) + coordinates.u8())
        y += signed(flag >> 1, 1 + (((high % 12) >> 2) << 8) + coordinates.u8())
      } else if (flag < 124) {
        const first = coordinates.u8()
        const middle = coordinates.u8()
        x += signed(flag, (first << 4) + (middle >> 4))
        y += signed(flag >> 1, ((middle & 15) << 8) + coordinates.u8())
      } else {
        x += signed(flag, coordinates.u16())
        y += signed(flag >> 1, coordinates.u16())
      }
      xs[i] = x
      ys[i] = y
      left = Math.min(left, x)
      right = Math.max(right, x)
      bottom = Math.min(bottom, y)
      top = Math.max(top, y)
    }
    out.u16(contourCount)
    if (boxed) {
      const box = boxes.take(8)
      lefts[glyph] = (box[0]! << 8) | box[1]!
      out.add(box)
    } else {
      const box = total === 0 ? [0, 0, 0, 0] : [left, bottom, right, top]
      lefts[glyph] = box[0]!
      for (const edge of box) out.u16(edge & 0xffff)
    }
    for (const end of ends) out.u16(end)
    const size = coordinates.short()
    out.u16(size)
    out.add(instructions.take(size))

    const overlapping = overlaps !== undefined && (overlaps[glyph >> 3]! & (0x80 >> (glyph & 7))) !== 0
    // Each flag says how its point's coordinates are kept, and how often it repeats
    let previous = -1
    let repeats = 0
    const flush = () => {
      if (repeats === 0) return
      out.u8(previous | 8)
      out.u8(repeats)
    }
    const xBytes = new Sink()
    const yBytes = new Sink()
    const coordinate = (sink: Sink, delta: number, short: number, same: number): number => {
      if (delta === 0) return same
      if (Math.abs(delta) < 256) {
        sink.u8(Math.abs(delta))
        return delta > 0 ? short | same : short
      }
      sink.u16(delta & 0xffff)
      return 0
    }
    for (let i = 0; i < total; i++) {
      const flag = ((pointFlags[i]! & 128) === 0 ? 1 : 0) | (overlapping && i === 0 ? 0x40 : 0) |
        coordinate(xBytes, xs[i]! - (i === 0 ? 0 : xs[i - 1]!), 2, 16) |
        coordinate(yBytes, ys[i]! - (i === 0 ? 0 : ys[i - 1]!), 4, 32)
      if (flag === previous && repeats < 255) {
        repeats++
        continue
      }
      if (previous >= 0) {
        if (repeats > 0) flush()
        else out.u8(previous)
      }
      previous = flag
      repeats = 0
    }
    if (previous >= 0) {
      if (repeats > 0) flush()
      else out.u8(previous)
    }
    out.add(xBytes.done())
    out.add(yBytes.done())
    out.pad()
  }
  offsets.push(out.length)
  const long = format !== 0 || out.length > 0x1fffe
  const loca = new Uint8Array(offsets.length * (long ? 4 : 2))
  const view = new DataView(loca.buffer)
  for (const [i, offset] of offsets.entries()) {
    if (long) view.setUint32(i * 4, offset)
    else view.setUint16(i * 2, offset / 2)
  }
  return { glyf: out.done(), loca, long, lefts }
}

/** Puts back the left edges that a packed `hmtx` table leaves out. */
const rebuildMetrics = (data: Uint8Array, metrics: number, lefts: Int16Array): Uint8Array => {
  const from = new Cursor(data)
  const flags = from.u8()
  const out = new Uint8Array(metrics * 4 + Math.max(0, lefts.length - metrics) * 2)
  const view = new DataView(out.buffer)
  for (let i = 0; i < metrics; i++) view.setUint16(i * 4, from.u16())
  for (let i = 0; i < metrics; i++) view.setInt16(i * 4 + 2, (flags & 1) === 0 ? from.i16() : lefts[i] ?? 0)
  for (let i = metrics; i < lefts.length; i++) {
    view.setInt16(metrics * 2 + i * 2, (flags & 2) === 0 ? from.i16() : lefts[i]!)
  }
  return out
}

interface Entry {
  readonly tag: string
  /** Whether the table is kept in a form that packs better. */
  readonly transformed: boolean
  readonly size: number
}

const readWoff2 = (bytes: Uint8Array): Effect.Effect<ReadonlyArray<Uint8Array>, OfficeError> =>
  Effect.gen(function*() {
    const damaged = (cause: unknown) => unsupported(`The WOFF2 font is damaged: ${String(cause)}`)
    const directory = yield* Effect.try({
      try: () => {
        const cursor = new Cursor(bytes)
        cursor.at = 4
        const flavor = cursor.u32()
        cursor.at = 12
        const count = cursor.u16()
        cursor.at = 20
        const packed = cursor.u32()
        cursor.at = 48
        const entries: Array<Entry> = []
        for (let i = 0; i < count; i++) {
          const flags = cursor.u8()
          const tag = (flags & 63) === 63
            ? String.fromCharCode(...cursor.take(4))
            : knownTags[flags & 63]!
          const version = flags >> 6
          const outlines = tag === "glyf" || tag === "loca"
          const transformed = outlines ? version === 0 : version !== 0
          const size = cursor.base128()
          entries.push({ tag, transformed, size: transformed ? cursor.base128() : size })
        }
        // A collection says which tables each of its fonts has
        const fonts: Array<ReadonlyArray<number>> = []
        if (flavor === collectionFlavor) {
          cursor.u32()
          const fontCount = cursor.short()
          for (let i = 0; i < fontCount; i++) {
            const tableCount = cursor.short()
            cursor.u32()
            fonts.push(Arr.map(Array.from({ length: tableCount }), () => cursor.short()))
          }
        } else fonts.push(Arr.map(entries, (_, i) => i))
        return { entries, fonts, data: cursor.take(packed) }
      },
      catch: damaged
    })
    let size = 0
    for (const entry of directory.entries) size += entry.size
    if (size > maxUnpacked) return yield* unsupported("The WOFF2 font is too large")
    const unpacked = yield* decompressUpTo(directory.data, "brotli", size)
    if (unpacked === undefined || unpacked.data.length < size) return yield* damaged("its data does not unpack")
    return yield* Effect.try({
      try: () => {
        const cursor = new Cursor(unpacked.data)
        const data = Arr.map(directory.entries, (entry) => cursor.take(entry.size))
        const rebuilt = new Map<number, Rebuilt>()
        return Arr.map(directory.fonts, (indexes) => {
          const tables = new Map<string, Uint8Array>()
          let outlines: Rebuilt | undefined
          for (const index of indexes) {
            const entry = directory.entries[index]
            if (entry === undefined) throw new RangeError("a font has a table that is not there")
            if (entry.tag === "glyf" && entry.transformed) {
              outlines = rebuilt.get(index) ?? rebuildOutlines(data[index]!)
              rebuilt.set(index, outlines)
              tables.set("glyf", outlines.glyf)
            } else if (!entry.transformed) tables.set(entry.tag, data[index]!)
          }
          if (outlines !== undefined) {
            tables.set("loca", outlines.loca)
            const head = tables.get("head")
            if (head !== undefined && head.length >= 52) {
              const copy = new Uint8Array(head)
              copy[50] = 0
              copy[51] = outlines.long ? 1 : 0
              tables.set("head", copy)
            }
          }
          for (const index of indexes) {
            const entry = directory.entries[index]!
            if (!entry.transformed || entry.tag === "glyf" || entry.tag === "loca") continue
            const hhea = tables.get("hhea")
            if (entry.tag !== "hmtx" || outlines === undefined || hhea === undefined) {
              throw new RangeError(`its ${entry.tag} table is packed in an unknown way`)
            }
            const metrics = new DataView(hhea.buffer, hhea.byteOffset, hhea.byteLength).getUint16(34)
            tables.set("hmtx", rebuildMetrics(data[index]!, metrics, outlines.lefts))
          }
          return writeSfnt(tables)
        })
      },
      catch: damaged
    })
  })

export const writeWoff2 = (tables: Tables): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.gen(function*() {
    const plain = writeSfnt(tables)
    const from = new DataView(plain.buffer)
    const count = from.getUint16(4)
    const parts: Array<readonly [tag: string, data: Uint8Array]> = Arr.makeBy(count, (i) => {
      const record = 12 + i * 16
      const offset = from.getUint32(record + 8)
      return [
        String.fromCharCode(...plain.subarray(record, record + 4)),
        plain.subarray(offset, offset + from.getUint32(record + 12))
      ] as const
    })
    // `loca` goes right after `glyf`
    const ordered = Arr.flatMap(parts, (part) =>
      part[0] === "loca"
        ? []
        : part[0] === "glyf"
        ? [part, ...Arr.filter(parts, ([tag]) => tag === "loca")]
        : [part])
    const directory = new Sink()
    for (const [tag, data] of ordered) {
      const known = knownTags.indexOf(tag)
      // 3 says that the outlines are kept as they are
      const version = tag === "glyf" || tag === "loca" ? 3 : 0
      directory.u8((version << 6) | (known < 0 ? 63 : known))
      if (known < 0) { for (let i = 0; i < 4; i++) directory.u8(Option.getOrElse(Str.charCodeAt(i)(tag), () => 0x20)) }
      let shift = 28
      while (shift > 0 && data.length < 2 ** shift) shift -= 7
      for (; shift >= 0; shift -= 7) directory.u8((shift > 0 ? 128 : 0) | (Math.floor(data.length / 2 ** shift) & 127))
    }
    const packed = yield* compress(Bytes.concat(Arr.map(ordered, ([, data]) => data)), "brotli")
    const start = 48 + directory.length
    const out = new Uint8Array(pad4(start + packed.length))
    const view = new DataView(out.buffer)
    writeTag(out, 0, "wOF2")
    view.setUint32(4, flavorOf(tables))
    view.setUint32(8, out.length)
    view.setUint16(12, count)
    view.setUint32(16, plain.length)
    view.setUint32(20, packed.length)
    view.setUint16(24, 1)
    out.set(directory.bytes.subarray(0, directory.length), 48)
    out.set(packed, start)
    return out
  })

/** Unpacks a web font into the plain fonts it holds; other files come back as they are. */
export const unpackFont = (bytes: Uint8Array): Effect.Effect<ReadonlyArray<Uint8Array>, OfficeError> => {
  const tag = String.fromCharCode(...bytes.subarray(0, 4))
  return tag === "wOFF"
    ? Effect.map(readWoff(bytes), (font) => [font])
    : tag === "wOF2"
    ? readWoff2(bytes)
    : Effect.succeed([bytes])
}
