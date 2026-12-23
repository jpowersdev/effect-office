/**
 * Decodes JBIG2 images: ITU-T T.88, as PDF embeds them.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import { ArithmeticDecoder } from "./arithmetic.ts"
import { damaged, isDamaged } from "./damaged.ts"
import { decodeFax } from "./fax.ts"
import { clamp } from "./geometry.ts"

/** A picture with a byte for each pixel, where 1 is black. */
interface Bitmap {
  readonly width: number
  readonly height: number
  readonly data: Uint8Array
}

/** How much a file may still make the decoder do, in pixels. */
interface Budget {
  pixels: number
  work: number
}

const spend = (budget: Budget, amount: number) => {
  budget.work -= amount
  if (budget.work < 0) damaged("too much work")
}

const newBitmap = (budget: Budget, width: number, height: number): Bitmap => {
  if (!(width >= 0 && height >= 0)) damaged("a picture of a negative size")
  budget.pixels -= width * height
  if (budget.pixels < 0) damaged("too many pixels")
  return { width, height, data: new Uint8Array(width * height) }
}

/** How a picture is put on another: 0 or, 1 and, 2 xor, 3 xnor, 4 replace. */
const combine = (budget: Budget, onto: Bitmap, picture: Bitmap, left: number, top: number, operator: number) => {
  const x0 = Math.max(0, left)
  const x1 = Math.min(onto.width, left + picture.width)
  const y0 = Math.max(0, top)
  const y1 = Math.min(onto.height, top + picture.height)
  if (x1 <= x0 || y1 <= y0) return
  spend(budget, (x1 - x0) * (y1 - y0))
  const to = onto.data
  const from = picture.data
  for (let y = y0; y < y1; y++) {
    let p = y * onto.width + x0
    let q = (y - top) * picture.width + x0 - left
    const end = p + x1 - x0
    if (operator === 0) { for (; p < end; p++, q++) to[p] = to[p]! | from[q]! }
    else if (operator === 1) { for (; p < end; p++, q++) to[p] = to[p]! & from[q]! }
    else if (operator === 2) { for (; p < end; p++, q++) to[p] = to[p]! ^ from[q]! }
    else if (operator === 3) { for (; p < end; p++, q++) to[p] = to[p]! ^ from[q]! ^ 1 }
    else to.set(from.subarray(q, q + end - p), p)
  }
}

// -- Reading bits and numbers ---------------------------------------------------------

class Reader {
  readonly data: Uint8Array
  at: number
  readonly end: number
  private bitsLeft = 0

  constructor(data: Uint8Array, at = 0, end = data.length) {
    this.data = data
    this.at = at
    this.end = Math.min(end, data.length)
  }

  u8(): number {
    if (this.at >= this.end) damaged("a segment that ends early")
    return this.data[this.at++]!
  }
  i8(): number {
    return (this.u8() << 24) >> 24
  }
  u16(): number {
    return (this.u8() << 8) | this.u8()
  }
  u32(): number {
    return this.u16() * 65536 + this.u16()
  }
  i32(): number {
    return this.u32() | 0
  }
  bit(): number {
    if (this.bitsLeft === 0) {
      this.u8()
      this.bitsLeft = 8
    }
    this.bitsLeft--
    return (this.data[this.at - 1]! >> this.bitsLeft) & 1
  }
  bits(count: number): number {
    let value = 0
    for (let i = 0; i < count; i++) value = value * 2 + this.bit()
    return value
  }
  /** Goes to the start of the next byte. */
  align(): void {
    this.bitsLeft = 0
  }
  rest(): Uint8Array {
    return this.data.subarray(this.at, this.end)
  }
}

/** A number, or `undefined` for the mark that ends a list. */
type Read = () => number | undefined

/** A number where the mark that ends a list has no place. */
const need = (read: Read): number => read() ?? damaged("a list that ends early")

// Pairs of the bits after the prefix and the first value
const integerSteps = [[2, 0], [4, 4], [6, 20], [8, 84], [12, 340], [32, 4436]] as const

/** Numbers coded with the arithmetic decoder, each kind with its own contexts. */
class Integers {
  private readonly decoder: ArithmeticDecoder
  private readonly contexts = new Map<string, Uint8Array>()

  constructor(decoder: ArithmeticDecoder) {
    this.decoder = decoder
  }

  private contextsOf(kind: string, size: number): Uint8Array {
    let contexts = this.contexts.get(kind)
    if (contexts === undefined) {
      contexts = new Uint8Array(size)
      this.contexts.set(kind, contexts)
    }
    return contexts
  }

  reader(kind: string): Read {
    const contexts = this.contextsOf(kind, 512)
    const { decoder } = this
    let previous = 1
    const bit = (): number => {
      const value = decoder.bit(contexts, previous)
      previous = previous < 256 ? (previous << 1) | value : ((((previous << 1) | value) & 511) | 256)
      return value
    }
    return () => {
      previous = 1
      const negative = bit() === 1
      let step = 0
      while (step < 5 && bit() === 1) step++
      const [count, first] = integerSteps[step]!
      let value = 0
      for (let i = 0; i < count; i++) value = value * 2 + bit()
      value += first
      if (!negative) return value
      return value === 0 ? undefined : -value
    }
  }

  /** The number of a symbol. */
  id(length: number): number {
    const contexts = this.contextsOf("ID", 2 ** length)
    let previous = 1
    for (let i = 0; i < length; i++) previous = (previous << 1) | this.decoder.bit(contexts, previous)
    return previous - 2 ** length
  }
}

// -- Huffman tables -------------------------------------------------------------------

/** One line of a table: the prefix's length, the bits after it, and what they add to. */
interface HuffmanLine {
  readonly length: number
  readonly bits: number
  readonly low: number
  readonly kind: "range" | "lower" | "end"
}

type HuffmanTable = Map<number, HuffmanLine>

/** Gives each line its prefix. The key is the prefix with a 1 before it. */
const buildTable = (lines: ReadonlyArray<HuffmanLine>): HuffmanTable => {
  const table: HuffmanTable = new Map()
  let code = 0
  for (let length = 1; length <= 32; length++) {
    code *= 2
    for (const line of lines) {
      if (line.length !== length) continue
      table.set(2 ** length + code, line)
      code++
    }
  }
  return table
}

const readLine = (reader: Reader, table: HuffmanTable): HuffmanLine => {
  let key = 1
  for (let length = 1; length <= 32; length++) {
    key = key * 2 + reader.bit()
    const line = table.get(key)
    if (line !== undefined) return line
  }
  return damaged("a code that is not in its table")
}

const huffmanReader = (reader: Reader, table: HuffmanTable): Read => () => {
  const line = readLine(reader, table)
  if (line.kind === "end") return undefined
  const extra = reader.bits(line.bits)
  return line.kind === "lower" ? line.low - extra : line.low + extra
}

// The tables of annex B. Each line is the first value, the prefix's length and the bits
// after it; "<" starts the line for all lower values and "end" the one that ends a list.
const standardLines = [
  "0,1,4 16,2,8 272,3,16 65808,3,32",
  "0,1,0 1,2,0 2,3,0 3,4,3 11,5,6 75,6,32 end,6",
  "-256,8,8 0,1,0 1,2,0 2,3,0 3,4,3 11,5,6 <-257,8,32 75,7,32 end,6",
  "1,1,0 2,2,0 3,3,0 4,4,3 12,5,6 76,5,32",
  "-255,7,8 1,1,0 2,2,0 3,3,0 4,4,3 12,5,6 <-256,7,32 76,6,32",
  "-2048,5,10 -1024,4,9 -512,4,8 -256,4,7 -128,5,6 -64,5,5 -32,4,5 0,2,7 128,3,7 256,3,8 512,4,9 1024,4,10 " +
  "<-2049,6,32 2048,6,32",
  "-1024,4,9 -512,3,8 -256,4,7 -128,5,6 -64,5,5 -32,4,5 0,4,5 32,5,5 64,5,6 128,4,7 256,3,8 512,3,9 1024,3,10 " +
  "<-1025,5,32 2048,5,32",
  "-15,8,3 -7,9,1 -5,8,1 -3,9,0 -2,7,0 -1,4,0 0,2,1 2,5,0 3,6,0 4,3,4 20,6,1 22,4,4 38,4,5 70,5,6 134,5,7 " +
  "262,6,7 390,7,8 646,6,10 <-16,9,32 1670,9,32 end,2",
  "-31,8,4 -15,9,2 -11,8,2 -7,9,1 -5,7,1 -3,4,1 -1,3,1 1,3,1 3,5,1 5,6,1 7,3,5 39,6,2 43,4,5 75,4,6 139,5,7 " +
  "267,5,8 523,6,8 779,7,9 1291,6,11 <-32,9,32 3339,9,32 end,2",
  "-21,7,4 -5,8,0 -4,7,0 -3,5,0 -2,2,2 2,5,0 3,6,0 4,7,0 5,8,0 6,2,6 70,5,5 102,6,5 134,6,6 198,6,7 326,6,8 " +
  "582,6,9 1094,6,10 2118,7,11 <-22,8,32 4166,8,32 end,2",
  "1,1,0 2,2,1 4,4,0 5,4,1 7,5,1 9,5,2 13,6,2 17,7,2 21,7,3 29,7,4 45,7,5 77,7,6 141,7,32",
  "1,1,0 2,2,0 3,3,1 5,5,0 6,5,1 8,6,1 10,7,0 11,7,1 13,7,2 17,7,3 25,7,4 41,8,5 73,8,32",
  "1,1,0 2,3,0 3,4,0 4,5,0 5,4,1 7,3,3 15,6,1 17,6,2 21,6,3 29,6,4 45,6,5 77,7,6 141,7,32",
  "-2,3,0 -1,3,0 0,1,0 1,3,0 2,3,0",
  "-24,7,4 -8,6,2 -4,5,1 -2,4,0 -1,3,0 0,1,0 1,3,0 2,4,0 3,5,1 5,6,2 9,7,4 <-25,7,32 25,7,32"
]

const standardTables = new Map<number, HuffmanTable>()

/** One of the tables of annex B, by its number from 1. */
const standardTable = (number: number): HuffmanTable => {
  let table = standardTables.get(number)
  if (table === undefined) {
    table = buildTable(Arr.map(Str.split(standardLines[number - 1]!, " "), (text): HuffmanLine => {
      const [low, length, bits] = Str.split(text, ",")
      if (low === "end") return { low: 0, length: Number(length), bits: 0, kind: "end" }
      const lower = Str.startsWith("<")(low)
      return {
        low: Number(lower ? Str.slice(1)(low) : low),
        length: Number(length),
        bits: Number(bits),
        kind: lower ? "lower" : "range"
      }
    }))
    standardTables.set(number, table)
  }
  return table
}

/** A table that the file brings. */
const readTable = (reader: Reader): HuffmanTable => {
  const flags = reader.u8()
  const lengthBits = ((flags >> 1) & 7) + 1
  const rangeBits = ((flags >> 4) & 7) + 1
  const lowest = reader.i32()
  const highest = reader.i32()
  const lines: Array<HuffmanLine> = []
  let low = lowest
  while (low < highest) {
    const length = reader.bits(lengthBits)
    const bits = reader.bits(rangeBits)
    lines.push({ low, length, bits, kind: "range" })
    low += 2 ** bits
  }
  lines.push({ low: lowest - 1, length: reader.bits(lengthBits), bits: 32, kind: "lower" })
  lines.push({ low, length: reader.bits(lengthBits), bits: 32, kind: "range" })
  if ((flags & 1) === 1) lines.push({ low: 0, length: reader.bits(lengthBits), bits: 0, kind: "end" })
  return buildTable(lines)
}

// -- Generic regions ------------------------------------------------------------------

type Offsets = ReadonlyArray<readonly [x: number, y: number]>

interface Template {
  /** The pixels to the right of this one that the two rows above bring in. */
  readonly ahead: readonly [above: number, twoAbove: number]
  /** The bits at which the rows start, from this row up. */
  readonly starts: readonly [above: number, twoAbove: number]
  /** The bits that stay when the context moves on by a pixel. */
  readonly keep: number
  readonly size: number
  /** Where the movable pixels usually are, and their bits. */
  readonly movable: ReadonlyArray<readonly [x: number, y: number, bit: number]>
  /** The context that says whether a row is the same as the one above. */
  readonly same: number
}

const templates: ReadonlyArray<Template> = [
  {
    ahead: [3, 2],
    starts: [4, 11],
    keep: 0b01111_0111111_0111,
    size: 16,
    movable: [[3, -1, 4], [-3, -1, 10], [2, -2, 11], [-2, -2, 15]],
    same: 0x9b25
  },
  { ahead: [3, 2], starts: [3, 9], keep: 0b0111_011111_011, size: 13, movable: [[3, -1, 3]], same: 0x0795 },
  { ahead: [2, 1], starts: [2, 7], keep: 0b011_01111_01, size: 10, movable: [[2, -1, 2]], same: 0x00e5 },
  { ahead: [2, 0], starts: [4, 10], keep: 0b011111_0111, size: 10, movable: [[2, -1, 4]], same: 0x0195 }
]

const readOffsets = (reader: Reader, count: number): Offsets =>
  Arr.makeBy(count, () => [reader.i8(), reader.i8()] as const)

const newGenericContexts = (template: number) => new Uint8Array(2 ** templates[template]!.size)

/** Decodes pixels by what the pixels around them look like. */
const decodeGeneric = (
  budget: Budget,
  decoder: ArithmeticDecoder,
  contexts: Uint8Array,
  options: {
    readonly width: number
    readonly height: number
    readonly template: number
    readonly offsets: Offsets
    readonly repeats?: boolean
    /** Pixels that are not stored, and white. */
    readonly skip?: Bitmap | undefined
  }
): Bitmap => {
  const { height, offsets, repeats = false, skip, width } = options
  const template = templates[options.template]!
  const { ahead: [ahead1, ahead2], keep, starts: [start1, start2] } = template
  const usesTwoAbove = options.template < 3
  const bitmap = newBitmap(budget, width, height)
  const { data } = bitmap
  // Pixels that are not at their usual place are looked up one by one
  const moved = Arr.flatMap(template.movable, ([usualX, usualY, bit], i) => {
    const [x, y] = offsets[i] ?? [usualX, usualY]
    if (y > 0 || (y === 0 && x >= 0)) damaged("a context that looks ahead")
    return x === usualX && y === usualY ? [] : [{ x, y, bit }]
  })
  let fixed = -1
  for (const { bit } of moved) fixed &= ~(1 << bit)
  // Rows with room to the right, where all is white
  let line = new Uint8Array(width + 4)
  let above = new Uint8Array(width + 4)
  let twoAbove = new Uint8Array(width + 4)
  let same = 0
  for (let y = 0; y < height; y++) {
    if (repeats) {
      same ^= decoder.bit(contexts, template.same)
      if (same === 1) {
        line.set(above)
        data.set(line.subarray(0, width), y * width)
        const free = twoAbove
        twoAbove = above
        above = line
        line = free
        continue
      }
    }
    let context = 0
    for (let x = 0; x < ahead1; x++) context |= (above[x] ?? 0) << (start1 + ahead1 - x)
    if (usesTwoAbove) {
      for (let x = 0; x < ahead2; x++) context |= (twoAbove[x] ?? 0) << (start2 + ahead2 - x)
    }
    const row = y * width
    for (let x = 0; x < width; x++) {
      if (x + ahead1 < width) context |= above[x + ahead1]! << start1
      if (usesTwoAbove && x + ahead2 < width) context |= twoAbove[x + ahead2]! << start2
      let pixel = 0
      if (skip === undefined || skip.data[row + x] === 0) {
        let index = context
        if (moved.length > 0) {
          index &= fixed
          for (let i = 0; i < moved.length; i++) {
            const place = moved[i]!
            const px = x + place.x
            const py = y + place.y
            if (px >= 0 && px < width && py >= 0) index |= data[py * width + px]! << place.bit
          }
        }
        pixel = decoder.bit(contexts, index)
      }
      line[x] = pixel
      data[row + x] = pixel
      context = ((context & keep) << 1) | pixel
    }
    const free = twoAbove
    twoAbove = above
    above = line
    line = free
  }
  return bitmap
}

/** Decodes a picture stored as a fax. Returns it with the bytes it took. */
const decodeMmr = (budget: Budget, data: Uint8Array, width: number, height: number) => {
  const bitmap = newBitmap(budget, width, height)
  if (width === 0 || height === 0) return { bitmap, length: 0 }
  const fax = decodeFax(data, { k: -1, columns: width, rows: height, aligned: false, endOfBlock: true })
  unpack(fax.data, bitmap)
  return { bitmap, length: fax.length }
}

const unpack = (bits: Uint8Array, bitmap: Bitmap) => {
  const { data, height, width } = bitmap
  const rowBytes = (width + 7) >> 3
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      data[y * width + x] = ((bits[y * rowBytes + (x >> 3)] ?? 0) >> (7 - (x & 7))) & 1
    }
  }
}

// -- Refinement -----------------------------------------------------------------------

const newRefinementContexts = (template: number) => new Uint8Array(template === 0 ? 1 << 13 : 1 << 10)

/** Decodes a picture by how it differs from another. */
const decodeRefinement = (
  budget: Budget,
  decoder: ArithmeticDecoder,
  contexts: Uint8Array,
  options: {
    readonly width: number
    readonly height: number
    readonly template: number
    readonly offsets: Offsets
    readonly reference: Bitmap
    readonly dx: number
    readonly dy: number
    readonly repeats?: boolean
  }
): Bitmap => {
  const { dx, dy, height, offsets, reference, repeats = false, template, width } = options
  const bitmap = newBitmap(budget, width, height)
  const { data } = bitmap
  const at = (x: number, y: number): number => x < 0 || y < 0 || x >= width ? 0 : data[y * width + x]!
  const old = (x: number, y: number): number =>
    x < 0 || y < 0 || x >= reference.width || y >= reference.height ? 0 : reference.data[y * reference.width + x]!
  const [[ax, ay], [bx, by]] = [offsets[0] ?? [-1, -1], offsets[1] ?? [-1, -1]]
  if (ay > 0 || (ay === 0 && ax >= 0)) damaged("a context that looks ahead")
  let same = 0
  for (let y = 0; y < height; y++) {
    if (repeats) same ^= decoder.bit(contexts, template === 0 ? 0x10 : 0x08)
    const v = y - dy
    // The nine pixels around this one in the other picture, a row of three to a number
    let up = (old(-dx - 1, v - 1) << 1) | old(-dx, v - 1)
    let middle = (old(-dx - 1, v) << 1) | old(-dx, v)
    let down = (old(-dx - 1, v + 1) << 1) | old(-dx, v + 1)
    for (let x = 0; x < width; x++) {
      const u = x - dx
      up = ((up << 1) & 7) | old(u + 1, v - 1)
      middle = ((middle << 1) & 7) | old(u + 1, v)
      down = ((down << 1) & 7) | old(u + 1, v + 1)
      if (same === 1 && up === middle && middle === down && (up === 0 || up === 7)) {
        data[y * width + x] = up & 1
        continue
      }
      const near = (at(x, y - 1) << 2) | (at(x + 1, y - 1) << 1) | at(x - 1, y)
      // The bits of the other picture come last, with its middle pixel at bit 4 or 3
      const context = template === 0
        ? (at(x + ax, y + ay) << 12) | (near << 9) | (old(u + bx, v + by) << 8) | ((up & 3) << 6) | (middle << 3) | down
        : (at(x - 1, y - 1) << 9) | (near << 6) | (((up >> 1) & 1) << 5) | (middle << 2) | (down & 3)
      data[y * width + x] = decoder.bit(contexts, context)
    }
  }
  return bitmap
}

// -- Text -----------------------------------------------------------------------------

/** How the numbers of a text region are read. */
interface TextReaders {
  readonly strip: Read
  readonly first: Read
  readonly next: Read
  readonly within: Read
  readonly symbol: () => number
  readonly refines: () => number
  readonly refineWidth: Read
  readonly refineHeight: Read
  readonly refineX: Read
  readonly refineY: Read
  /** Reads a refined picture. */
  readonly refine: (read: (decoder: ArithmeticDecoder) => Bitmap) => Bitmap
}

interface TextOptions {
  readonly width: number
  readonly height: number
  readonly instances: number
  readonly strips: number
  readonly corner: number
  readonly transposed: boolean
  readonly operator: number
  readonly background: number
  readonly spacing: number
  readonly refined: boolean
  readonly template: number
  readonly offsets: Offsets
  readonly symbols: ReadonlyArray<Bitmap>
}

const [bottomLeft, topLeft, bottomRight, topRight] = [0, 1, 2, 3]

/** Places symbols in strips. */
const decodeText = (
  budget: Budget,
  readers: TextReaders,
  refinementContexts: Uint8Array,
  options: TextOptions
): Bitmap => {
  const { corner, instances, strips, symbols, transposed } = options
  const bitmap = newBitmap(budget, options.width, options.height)
  if (options.background === 1) bitmap.data.fill(1)
  let stripAt = -need(readers.strip) * strips
  let first = 0
  let placed = 0
  while (placed < instances) {
    stripAt += need(readers.strip) * strips
    first += need(readers.first)
    let at = first
    while (true) {
      spend(budget, 256)
      const across = stripAt + (strips === 1 ? 0 : need(readers.within))
      const id = readers.symbol()
      let symbol = symbols[id] ?? damaged("a symbol that is not there")
      if (options.refined && readers.refines() === 1) {
        const wider = need(readers.refineWidth)
        const higher = need(readers.refineHeight)
        const x = need(readers.refineX)
        const y = need(readers.refineY)
        const reference = symbol
        symbol = readers.refine((decoder) =>
          decodeRefinement(budget, decoder, refinementContexts, {
            width: reference.width + wider,
            height: reference.height + higher,
            template: options.template,
            offsets: options.offsets,
            reference,
            dx: (wider >> 1) + x,
            dy: (higher >> 1) + y
          })
        )
      }
      const { height, width } = symbol
      const advance = (transposed ? height : width) - 1
      const before = transposed
        ? corner === bottomLeft || corner === bottomRight
        : corner === topRight || corner === bottomRight
      if (before) at += advance
      const x = transposed ? across : at
      const y = transposed ? at : across
      combine(
        budget,
        bitmap,
        symbol,
        corner === topRight || corner === bottomRight ? x - width + 1 : x,
        corner === bottomLeft || corner === bottomRight ? y - height + 1 : y,
        options.operator
      )
      if (!before) at += advance
      placed++
      // The mark that ends a strip follows its last symbol
      const gap = readers.next()
      if (gap === undefined || placed >= instances) break
      at += gap + options.spacing
    }
  }
  return bitmap
}

const arithmeticText = (
  decoder: ArithmeticDecoder,
  integers: Integers,
  idLength: number
): TextReaders => {
  const refines = integers.reader("RI")
  return {
    strip: integers.reader("DT"),
    first: integers.reader("FS"),
    next: integers.reader("DS"),
    within: integers.reader("IT"),
    symbol: () => integers.id(idLength),
    refines: () => need(refines),
    refineWidth: integers.reader("RDW"),
    refineHeight: integers.reader("RDH"),
    refineX: integers.reader("RDX"),
    refineY: integers.reader("RDY"),
    refine: (read) => read(decoder)
  }
}

/** Reads what a decoder made of the next `size` bytes. */
const refineFrom = (reader: Reader, size: Read) => (read: (decoder: ArithmeticDecoder) => Bitmap): Bitmap => {
  const length = need(size)
  reader.align()
  const end = clamp(reader.at + length, reader.at, reader.end)
  const bitmap = read(new ArithmeticDecoder(reader.data, reader.at, end))
  reader.at = end
  return bitmap
}

/** The bits that can tell `count` things apart. */
const bitsFor = (count: number): number => count <= 1 ? 0 : 32 - Math.clz32(count - 1)

// -- Segments -------------------------------------------------------------------------

interface SymbolDictionary {
  readonly symbols: ReadonlyArray<Bitmap>
  readonly generic: Uint8Array | undefined
  readonly refinement: Uint8Array | undefined
}

interface Segment {
  readonly number: number
  readonly type: number
  readonly refers: ReadonlyArray<number>
  readonly length: number
  /** Whether the length was not said, so that the number of rows comes at the end. */
  readonly open?: boolean
}

const maxSymbols = 1 << 20

const readSymbols = (
  budget: Budget,
  reader: Reader,
  inputs: ReadonlyArray<SymbolDictionary>,
  tables: ReadonlyArray<HuffmanTable>
): SymbolDictionary => {
  const flags = reader.u16()
  const huffman = (flags & 1) === 1
  const refined = (flags & 2) !== 0
  let used = 0
  const tableOf = (choice: number, ...standard: ReadonlyArray<number>): HuffmanTable =>
    choice < standard.length ? standardTable(standard[choice]!) : tables[used++] ?? damaged("a table that is not there")
  const heights = huffman ? tableOf((flags >> 2) & 3, 4, 5) : undefined
  const widths = huffman ? tableOf((flags >> 4) & 3, 2, 3) : undefined
  const sizes = huffman ? tableOf((flags >> 6) & 1, 1) : undefined
  const aggregates = huffman ? tableOf((flags >> 7) & 1, 1) : undefined
  const template = (flags >> 10) & 3
  const refinementTemplate = (flags >> 12) & 1
  const offsets = huffman ? [] : readOffsets(reader, template === 0 ? 4 : 1)
  const refinementOffsets = refined && refinementTemplate === 0 ? readOffsets(reader, 2) : []
  const exported = reader.u32()
  const added = reader.u32()
  const symbols: Array<Bitmap> = Arr.flatMap(inputs, (input) => input.symbols)
  const known = symbols.length
  const total = known + added
  if (total > maxSymbols) damaged("too many symbols")

  const last = inputs[inputs.length - 1]
  const reuses = (flags & 0x100) !== 0
  const generic = reuses && last?.generic?.length === newGenericContexts(template).length
    ? last.generic.slice()
    : newGenericContexts(template)
  const refinement = reuses && last?.refinement?.length === newRefinementContexts(refinementTemplate).length
    ? last.refinement.slice()
    : newRefinementContexts(refinementTemplate)

  const decoder = new ArithmeticDecoder(reader.data, reader.at, huffman ? reader.at : reader.end)
  const integers = new Integers(decoder)
  const number = (kind: string, table: HuffmanTable | undefined): Read =>
    table === undefined ? integers.reader(kind) : huffmanReader(reader, table)
  const readHeight = number("DH", heights)
  const readWidth = number("DW", widths)
  const readSize = number("", sizes ?? standardTable(1))
  const readAggregates = number("AI", aggregates)
  const readRun = number("EX", huffman ? standardTable(1) : undefined)

  const idLength = huffman ? Math.max(1, bitsFor(total)) : bitsFor(total)
  const text: TextReaders = huffman
    ? {
      strip: huffmanReader(reader, standardTable(11)),
      first: huffmanReader(reader, standardTable(6)),
      next: huffmanReader(reader, standardTable(8)),
      within: () => 0,
      symbol: () => reader.bits(idLength),
      refines: () => reader.bit(),
      refineWidth: huffmanReader(reader, standardTable(15)),
      refineHeight: huffmanReader(reader, standardTable(15)),
      refineX: huffmanReader(reader, standardTable(15)),
      refineY: huffmanReader(reader, standardTable(15)),
      refine: refineFrom(reader, huffmanReader(reader, standardTable(1)))
    }
    : arithmeticText(decoder, integers, idLength)

  /** A symbol made of others. */
  const readAggregate = (width: number, height: number): Bitmap => {
    const instances = need(readAggregates)
    if (instances !== 1) {
      return decodeText(budget, text, refinement, {
        width,
        height,
        instances,
        strips: 1,
        corner: topLeft,
        transposed: false,
        operator: 0,
        background: 0,
        spacing: 0,
        refined: true,
        template: refinementTemplate,
        offsets: refinementOffsets,
        symbols
      })
    }
    const reference = symbols[text.symbol()] ?? damaged("a symbol that is not there")
    const dx = need(text.refineX)
    const dy = need(text.refineY)
    return text.refine((from) =>
      decodeRefinement(budget, from, refinement, {
        width,
        height,
        template: refinementTemplate,
        offsets: refinementOffsets,
        reference,
        dx,
        dy
      })
    )
  }

  let height = 0
  while (symbols.length < total) {
    height += need(readHeight)
    let width = 0
    let rowWidth = 0
    const rowWidths: Array<number> = []
    while (true) {
      const wider = readWidth()
      if (wider === undefined) break
      if (symbols.length + rowWidths.length >= total) damaged("more symbols than there should be")
      spend(budget, 16)
      width += wider
      if (width < 0 || height < 0) damaged("a symbol of a negative size")
      if (refined) symbols.push(readAggregate(width, height))
      else if (huffman) {
        rowWidth += width
        rowWidths.push(width)
      } else symbols.push(decodeGeneric(budget, decoder, generic, { width, height, template, offsets }))
    }
    spend(budget, 16)
    if (!huffman || refined) continue
    // The symbols of one height are stored side by side
    const size = need(readSize)
    reader.align()
    let row: Bitmap
    if (size === 0) {
      row = newBitmap(budget, rowWidth, height)
      unpack(reader.rest(), row)
      reader.at += ((rowWidth + 7) >> 3) * height
    } else {
      row = decodeMmr(budget, reader.rest().subarray(0, size), rowWidth, height).bitmap
      reader.at += size
    }
    let left = 0
    for (const symbolWidth of rowWidths) {
      symbols.push(cut(budget, row, left, symbolWidth))
      left += symbolWidth
    }
  }

  const out: Array<Bitmap> = []
  let isExported = false
  let index = 0
  let empty = 0
  while (index < total) {
    const run = need(readRun)
    if (run < 0 || index + run > total) damaged("a list of symbols that is too long")
    empty = run === 0 ? empty + 1 : 0
    if (empty > 4) damaged("a list of symbols that does not end")
    if (isExported) { for (let i = index; i < index + run; i++) out.push(symbols[i]!) }
    index += run
    isExported = !isExported
  }
  if (out.length !== exported) damaged("a wrong number of symbols")
  const retains = (flags & 0x200) !== 0
  return { symbols: out, generic: retains ? generic : undefined, refinement: retains ? refinement : undefined }
}

/** Some columns of a bitmap. */
const cut = (budget: Budget, from: Bitmap, left: number, width: number): Bitmap => {
  const bitmap = newBitmap(budget, width, from.height)
  for (let y = 0; y < from.height; y++) {
    const start = y * from.width + left
    bitmap.data.set(from.data.subarray(start, start + width), y * width)
  }
  return bitmap
}

interface Region {
  readonly width: number
  readonly height: number
  readonly x: number
  readonly y: number
  readonly operator: number
}

const readRegion = (reader: Reader): Region => ({
  width: reader.u32(),
  height: reader.u32(),
  x: reader.i32(),
  y: reader.i32(),
  operator: reader.u8() & 7
})

const readText = (
  budget: Budget,
  reader: Reader,
  region: Region,
  symbols: ReadonlyArray<Bitmap>,
  tables: ReadonlyArray<HuffmanTable>
): Bitmap => {
  const flags = reader.u16()
  const huffman = (flags & 1) === 1
  const refined = (flags & 2) !== 0
  const logStrips = (flags >> 2) & 3
  const template = (flags >> 15) & 1
  const huffmanFlags = huffman ? reader.u16() : 0
  const options: TextOptions = {
    width: region.width,
    height: region.height,
    strips: 1 << logStrips,
    corner: (flags >> 4) & 3,
    transposed: (flags & 0x40) !== 0,
    operator: (flags >> 7) & 3,
    background: (flags >> 9) & 1,
    spacing: ((flags >> 10) << 27) >> 27,
    refined,
    template,
    offsets: refined && template === 0 ? readOffsets(reader, 2) : [],
    instances: reader.u32(),
    symbols
  }
  const contexts = newRefinementContexts(template)
  if (!huffman) {
    const decoder = new ArithmeticDecoder(reader.data, reader.at, reader.end)
    return decodeText(
      budget,
      arithmeticText(decoder, new Integers(decoder), bitsFor(symbols.length)),
      contexts,
      options
    )
  }

  let used = 0
  const read = (shift: number, ...standard: ReadonlyArray<number>): Read => {
    const choice = (huffmanFlags >> shift) & (standard.length === 1 ? 1 : 3)
    const table = choice < standard.length
      ? standardTable(standard[choice]!)
      : tables[used++] ?? damaged("a table that is not there")
    return huffmanReader(reader, table)
  }
  const first = read(0, 6, 7)
  const next = read(2, 8, 9, 10)
  const strip = read(4, 11, 12, 13)
  const refineWidth = read(6, 14, 15)
  const refineHeight = read(8, 14, 15)
  const refineX = read(10, 14, 15)
  const refineY = read(12, 14, 15)
  const refineSize = read(14, 1)

  // The codes of the symbols are themselves coded, as runs of lengths
  const line = (low: number, length: number): HuffmanLine => ({ low, length, bits: 0, kind: "range" })
  const runs = buildTable(Arr.makeBy(35, (i) => line(i, reader.bits(4))))
  const lengths: Array<number> = []
  while (lengths.length < symbols.length) {
    const code = readLine(reader, runs).low
    if (code < 32) {
      lengths.push(code)
      continue
    }
    const previous = lengths[lengths.length - 1]
    const length = code === 32 ? previous ?? damaged("a run of nothing") : 0
    const count = code === 32 ? reader.bits(2) + 3 : code === 33 ? reader.bits(3) + 3 : reader.bits(7) + 11
    for (let i = 0; i < count && lengths.length < symbols.length; i++) lengths.push(length)
  }
  reader.align()
  const ids = buildTable(Arr.map(lengths, (length, i) => line(i, length)))
  const readers: TextReaders = {
    strip,
    first,
    next,
    within: () => reader.bits(logStrips),
    symbol: () => readLine(reader, ids).low,
    refines: () => reader.bit(),
    refineWidth,
    refineHeight,
    refineX,
    refineY,
    refine: refineFrom(reader, refineSize)
  }
  return decodeText(budget, readers, contexts, options)
}

const readPatterns = (budget: Budget, reader: Reader): ReadonlyArray<Bitmap> => {
  const flags = reader.u8()
  const width = reader.u8()
  const height = reader.u8()
  const count = reader.u32() + 1
  if (count > maxSymbols) damaged("too many patterns")
  const template = (flags >> 1) & 3
  const all = (flags & 1) === 1
    ? decodeMmr(budget, reader.rest(), width * count, height).bitmap
    : decodeGeneric(
      budget,
      new ArithmeticDecoder(reader.data, reader.at, reader.end),
      newGenericContexts(template),
      { width: width * count, height, template, offsets: [[-width, 0], [-3, -1], [2, -2], [-2, -2]] }
    )
  return Arr.makeBy(count, (i) => cut(budget, all, i * width, width))
}

const readHalftone = (
  budget: Budget,
  reader: Reader,
  region: Region,
  patterns: ReadonlyArray<Bitmap>
): Bitmap => {
  const flags = reader.u8()
  const mmr = (flags & 1) === 1
  const template = (flags >> 1) & 3
  const skips = (flags & 8) !== 0
  const operator = (flags >> 4) & 7
  const width = reader.u32()
  const height = reader.u32()
  const left = reader.i32()
  const top = reader.i32()
  const stepX = reader.u16()
  const stepY = reader.u16()
  const bitmap = newBitmap(budget, region.width, region.height)
  if ((flags & 0x80) !== 0) bitmap.data.fill(1)
  const pattern = patterns[0] ?? damaged("a halftone without patterns")
  spend(budget, width * height)
  const xOf = (row: number, column: number) => Math.floor((left + row * stepY + column * stepX) / 256)
  const yOf = (row: number, column: number) => Math.floor((top + row * stepX - column * stepY) / 256)

  let skip: Bitmap | undefined
  if (skips) {
    skip = newBitmap(budget, width, height)
    for (let row = 0; row < height; row++) {
      for (let column = 0; column < width; column++) {
        const x = xOf(row, column)
        const y = yOf(row, column)
        const outside = x + pattern.width <= 0 || x >= region.width || y + pattern.height <= 0 || y >= region.height
        skip.data[row * width + column] = outside ? 1 : 0
      }
    }
  }

  // Which pattern goes where is stored a bit at a time, highest first, in Gray code
  const decoder = new ArithmeticDecoder(reader.data, reader.at, reader.end)
  const contexts = newGenericContexts(template)
  const shades = new Uint32Array(width * height)
  let previous: Bitmap | undefined
  for (let plane = bitsFor(patterns.length) - 1; plane >= 0; plane--) {
    let bits: Bitmap
    if (mmr) {
      const fax = decodeMmr(budget, reader.rest(), width, height)
      bits = fax.bitmap
      reader.at += fax.length
    } else {
      bits = decodeGeneric(budget, decoder, contexts, {
        width,
        height,
        template,
        offsets: [[template <= 1 ? 3 : 2, -1], [-3, -1], [2, -2], [-2, -2]],
        skip
      })
    }
    for (let i = 0; i < shades.length; i++) {
      if (previous !== undefined) bits.data[i] = bits.data[i]! ^ previous.data[i]!
      shades[i] = shades[i]! | (bits.data[i]! << plane)
    }
    previous = bits
  }
  for (let row = 0; row < height; row++) {
    for (let column = 0; column < width; column++) {
      const shade = patterns[Math.min(shades[row * width + column]!, patterns.length - 1)]!
      combine(budget, bitmap, shade, xOf(row, column), yOf(row, column), operator)
    }
  }
  return bitmap
}

const readGeneric = (budget: Budget, reader: Reader, region: Region): Bitmap => {
  const flags = reader.u8()
  const { height, width } = region
  if ((flags & 1) === 1) return decodeMmr(budget, reader.rest(), width, height).bitmap
  if ((flags & 16) !== 0) damaged("an extended template")
  const template = (flags >> 1) & 3
  const offsets = readOffsets(reader, template === 0 ? 4 : 1)
  const decoder = new ArithmeticDecoder(reader.data, reader.at, reader.end)
  return decodeGeneric(budget, decoder, newGenericContexts(template), {
    width,
    height,
    template,
    offsets,
    repeats: (flags & 8) !== 0
  })
}

const readRefinement = (
  budget: Budget,
  reader: Reader,
  region: Region,
  reference: Bitmap,
  dx: number,
  dy: number
): Bitmap => {
  const flags = reader.u8()
  const template = flags & 1
  const offsets = template === 0 ? readOffsets(reader, 2) : []
  const decoder = new ArithmeticDecoder(reader.data, reader.at, reader.end)
  return decodeRefinement(budget, decoder, newRefinementContexts(template), {
    width: region.width,
    height: region.height,
    template,
    offsets,
    reference,
    dx,
    dy,
    repeats: (flags & 2) !== 0
  })
}

const unknown = 0xffffffff

const readHeader = (reader: Reader): Segment => {
  const number = reader.u32()
  const flags = reader.u8()
  let count = reader.u8() >> 5
  if (count === 7) {
    reader.at--
    count = reader.u32() % 0x20000000
    if (count > reader.end) damaged("a segment that refers to too many others")
    reader.at += (count + 8) >> 3
  }
  const refers: Array<number> = []
  for (let i = 0; i < count; i++) {
    refers.push(number <= 256 ? reader.u8() : number <= 65536 ? reader.u16() : reader.u32())
  }
  reader.at += (flags & 0x40) !== 0 ? 4 : 1
  return { number, type: flags & 63, refers, length: reader.u32() }
}

/** The length of a generic region that does not say it, up to and with its row count. */
const findLength = (data: Uint8Array, start: number): number => {
  const mmr = (data[start + 17]! & 1) === 1
  const [first, second] = mmr ? [0, 0] : [0xff, 0xac]
  for (let i = start + 18; i + 5 < data.length; i++) {
    if (data[i] === first && data[i + 1] === second) return i + 6 - start
  }
  return data.length - start
}

/** The segments of a file or a stream, with where their data is. */
const listSegments = (data: Uint8Array): ReadonlyArray<{ readonly segment: Segment; readonly start: number }> => {
  const reader = new Reader(data)
  const found: Array<{ readonly segment: Segment; readonly start: number }> = []
  let inOrder = true
  // PDF leaves out the header of a file, but some files keep it
  if (data[0] === 0x97 && data[1] === 0x4a && data[2] === 0x42 && data[3] === 0x32) {
    const flags = data[8] ?? 1
    inOrder = (flags & 1) === 1
    reader.at = (flags & 2) === 0 ? 13 : 9
  }
  try {
    const headers: Array<Segment> = []
    while (reader.at < reader.end) {
      const segment = readHeader(reader)
      if (!inOrder) headers.push(segment)
      else {
        const open = segment.length === unknown
        const length = open ? findLength(data, reader.at) : segment.length
        found.push({ segment: { ...segment, length, open }, start: reader.at })
        reader.at += length
      }
      if (segment.type === 51) break
    }
    for (const segment of headers) {
      const open = segment.length === unknown
      const length = open ? findLength(data, reader.at) : segment.length
      found.push({ segment: { ...segment, length, open }, start: reader.at })
      reader.at += length
    }
  } catch (error) {
    // What came before the damage can still be shown
    if (!isDamaged(error)) throw error
  }
  return found
}

export interface DecodedJbig2 {
  readonly width: number
  readonly height: number
  /** Rows of bits, each from a new byte, where 1 is black. */
  readonly data: Uint8Array
  readonly damaged: number
}

const pack = ({ data, height, width }: Bitmap): Uint8Array => {
  const rowBytes = (width + 7) >> 3
  const out = new Uint8Array(rowBytes * height)
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const to = y * rowBytes + (x >> 3)
      out[to] = out[to]! | (data[y * width + x]! << (7 - (x & 7)))
    }
  }
  return out
}

/**
 * Decodes the page of a JBIG2 stream. `height` is for pages that do not say their own.
 * Parts that are damaged are left out, and counted.
 */
export const decodeJbig2 = (
  data: Uint8Array,
  globals: Uint8Array | undefined,
  height: number,
  maxPixels: number
): DecodedJbig2 | undefined => {
  const budget: Budget = { pixels: maxPixels, work: maxPixels * 4 }
  const symbols = new Map<number, SymbolDictionary>()
  const patterns = new Map<number, ReadonlyArray<Bitmap>>()
  const tables = new Map<number, HuffmanTable>()
  const kept = new Map<number, Bitmap>()
  let page: Bitmap | undefined
  let lost = 0

  const all = <A>(segment: Segment, from: Map<number, A>): ReadonlyArray<A> =>
    Arr.flatMap(segment.refers, (number) => {
      const value = from.get(number)
      return value === undefined ? [] : [value]
    })

  const readPicture = (segment: Segment, reader: Reader, region: Region): Bitmap | undefined => {
    switch (segment.type & ~3) {
      case 4:
        return readText(
          budget,
          reader,
          region,
          Arr.flatMap(all(segment, symbols), (dictionary) => dictionary.symbols),
          all(segment, tables)
        )
      case 20:
        return readHalftone(budget, reader, region, Arr.flatten(all(segment, patterns)))
      case 36:
        return readGeneric(budget, reader, region)
      case 40: {
        const [other] = all(segment, kept)
        const reference = other ?? page ?? damaged("a refinement of nothing")
        // A part of the page is refined where it is
        return other === undefined
          ? readRefinement(budget, reader, region, reference, -region.x, -region.y)
          : readRefinement(budget, reader, region, reference, 0, 0)
      }
      default:
        return undefined
    }
  }

  const read = (source: Uint8Array, segment: Segment, start: number) => {
    const reader = new Reader(source, start, start + segment.length)
    switch (segment.type) {
      case 0:
        symbols.set(segment.number, readSymbols(budget, reader, all(segment, symbols), all(segment, tables)))
        return
      case 16:
        patterns.set(segment.number, readPatterns(budget, reader))
        return
      case 53:
        tables.set(segment.number, readTable(reader))
        return
      case 48: {
        if (page !== undefined) return
        const width = reader.u32()
        const stated = reader.u32()
        reader.at += 8
        const flags = reader.u8()
        page = newBitmap(budget, width, stated === unknown ? height : stated)
        if ((flags & 4) !== 0) page.data.fill(1)
        return
      }
    }
    if (!Num.between(segment.type, { minimum: 4, maximum: 43 })) return
    let region = readRegion(reader)
    if (segment.open === true) {
      const rows = new Reader(source, start + segment.length - 4).u32()
      region = { ...region, height: Math.min(region.height, rows) }
    }
    const picture = readPicture(segment, reader, region)
    if (picture === undefined) return
    if ((segment.type & 3) === 0) kept.set(segment.number, picture)
    else if (page !== undefined) combine(budget, page, picture, region.x, region.y, region.operator)
  }

  for (const source of globals === undefined ? [data] : [globals, data]) {
    for (const { segment, start } of listSegments(source)) {
      try {
        read(source, segment, start)
      } catch (error) {
        if (!isDamaged(error)) throw error
        lost++
      }
    }
  }
  return page === undefined
    ? undefined
    : { width: page.width, height: page.height, data: pack(page), damaged: lost }
}
