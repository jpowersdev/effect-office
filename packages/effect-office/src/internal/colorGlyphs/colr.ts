/**
 * Glyphs in color that are drawn from the outlines of other glyphs (`COLR`): as layers of one
 * color each, or in the newer form with gradients, transforms and blending.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import { type Box, identity, type Matrix, multiply, Path } from "../render/geometry.ts"
import { roundUp } from "../shaping/scale.ts"
import { fits, i16, i32, u16, u24, u32, u8 } from "../shaping/tables.ts"
import { mappedDelta, type Place, readStore } from "../shaping/variations.ts"
import {
  type Blend,
  boundsOf,
  boxPath,
  type Brush,
  type Color,
  type Extend,
  group,
  moved,
  type Paint,
  premultiplied,
  solid,
  type Stop,
  where,
  whereNot,
  white
} from "./paint.ts"

/** How each kind of paint is written, after the number of its kind. */
interface Shape {
  /** Bytes that say something other than a number that can vary, before those numbers. */
  readonly head: number
  /** Where offsets to other paint are. */
  readonly paints: ReadonlyArray<number>
  /** Where the offset to the colors of a gradient is. */
  readonly line?: number
  /** Where the offset to a matrix is. */
  readonly matrix?: number
  /** How many numbers of 2 bytes follow, which a variable font can change. */
  readonly values: number
}

const shape = (head: number, paints: ReadonlyArray<number>, values: number): Shape => ({ head, paints, values })

// By the kind for fonts that do not vary; the kind after it says how to vary the same thing
const shapes: ReadonlyMap<number, Shape> = new Map([
  [1, shape(6, [], 0)],
  [2, shape(3, [], 1)],
  [4, { ...shape(4, [], 6), line: 1 }],
  [6, { ...shape(4, [], 6), line: 1 }],
  [8, { ...shape(4, [], 4), line: 1 }],
  [10, shape(6, [1], 0)],
  [11, shape(3, [], 0)],
  [12, { ...shape(7, [1], 0), matrix: 4 }],
  [14, shape(4, [1], 2)],
  [16, shape(4, [1], 2)],
  [18, shape(4, [1], 4)],
  [20, shape(4, [1], 1)],
  [22, shape(4, [1], 3)],
  [24, shape(4, [1], 1)],
  [26, shape(4, [1], 3)],
  [28, shape(4, [1], 2)],
  [30, shape(4, [1], 4)],
  [32, shape(8, [1, 5], 0)]
])

const lastKind = 32

/** The kind without variation that a kind is a form of, and whether it varies. */
const kindOf = (format: number): readonly [kind: number, varies: boolean] =>
  format === 11 || format === 10 || format === 1 || format >= lastKind
    ? [format, false]
    : format < 10
    ? format % 2 === 1 ? [format - 1, true] : [format, false]
    : format % 2 === 1
    ? [format - 1, true]
    : [format, false]

interface BaseGlyph {
  readonly glyph: number
  readonly at: number
}

/** The glyphs of a table in the order of their numbers, found by halves. */
const find = (count: number, glyphAt: (i: number) => number, glyph: number): number | undefined => {
  let low = 0
  let high = count
  while (low < high) {
    const middle = (low + high) >> 1
    const own = glyphAt(middle)
    if (own === glyph) return middle
    if (own < glyph) low = middle + 1
    else high = middle
  }
  return undefined
}

/** The parts of a table, with counts that fit in it. */
const partsOf = (colr: Uint8Array) => {
  const isNew = u16(colr, 0) >= 1 && colr.length >= 34
  const within = (at: number, count: number, size: number): number =>
    at !== 0 && fits(colr, at, count, size) ? count : 0
  const [records, layers] = [u32(colr, 4), u32(colr, 8)]
  const base = isNew ? u32(colr, 14) : 0
  const list = isNew ? u32(colr, 18) : 0
  return {
    records,
    recordCount: within(records, u16(colr, 2), 6),
    layers,
    layerCount: within(layers, u16(colr, 12), 4),
    base,
    baseCount: base === 0 ? 0 : within(base + 4, u32(colr, base), 6),
    list,
    listCount: list === 0 ? 0 : within(list + 4, u32(colr, list), 4),
    clips: isNew ? u32(colr, 22) : 0,
    map: isNew ? u32(colr, 26) : 0,
    store: isNew ? u32(colr, 30) : 0
  }
}

type Parts = ReturnType<typeof partsOf>

/** Where the paint of a glyph is, in the newer form. */
const paintAt = (colr: Uint8Array, { base, baseCount }: Parts, glyph: number): number | undefined => {
  const found = find(baseCount, (i) => u16(colr, base + 4 + i * 6), glyph)
  return found === undefined ? undefined : base + u32(colr, base + 6 + found * 6)
}

const layersAt = (
  colr: Uint8Array,
  { layerCount, recordCount, records }: Parts,
  glyph: number
): readonly [first: number, count: number] | undefined => {
  const found = find(recordCount, (i) => u16(colr, records + i * 6), glyph)
  if (found === undefined) return undefined
  const [first, count] = [u16(colr, records + found * 6 + 2), u16(colr, records + found * 6 + 4)]
  return first + count <= layerCount ? [first, count] : undefined
}

const fixed2 = (bytes: Uint8Array, at: number): number => i16(bytes, at) / 16384
const fixed16 = (bytes: Uint8Array, at: number): number => i32(bytes, at) / 65536

const extends_: ReadonlyArray<Extend> = ["pad", "repeat", "reflect"]

const about = (matrix: Matrix, x: number, y: number): Matrix =>
  multiply(multiply([1, 0, 0, 1, 0 - x, 0 - y], matrix), [1, 0, 0, 1, x, y])

/** The transform of a kind of paint that moves another, from its numbers. */
const matrixOf = (colr: Uint8Array, at: number, kind: number): Matrix | undefined => {
  const fraction = (i: number): number => fixed2(colr, at + 4 + i * 2)
  const length = (i: number): number => i16(colr, at + 4 + i * 2)
  const turned = (): Matrix => {
    const angle = fraction(0) * Math.PI
    return [Math.cos(angle), Math.sin(angle), 0 - Math.sin(angle), Math.cos(angle), 0, 0]
  }
  const skewed = (): Matrix => [1, Math.tan(fraction(1) * Math.PI), 0 - Math.tan(fraction(0) * Math.PI), 1, 0, 0]
  switch (kind) {
    case 12: {
      const m = at + u24(colr, at + 4)
      return [
        fixed16(colr, m),
        fixed16(colr, m + 4),
        fixed16(colr, m + 8),
        fixed16(colr, m + 12),
        fixed16(colr, m + 16),
        fixed16(colr, m + 20)
      ]
    }
    case 14:
      return [1, 0, 0, 1, length(0), length(1)]
    case 16:
      return [fraction(0), 0, 0, fraction(1), 0, 0]
    case 18:
      return about([fraction(0), 0, 0, fraction(1), 0, 0], length(2), length(3))
    case 20:
      return [fraction(0), 0, 0, fraction(0), 0, 0]
    case 22:
      return about([fraction(0), 0, 0, fraction(0), 0, 0], length(1), length(2))
    case 24:
      return turned()
    case 26:
      return about(turned(), length(1), length(2))
    case 28:
      return skewed()
    case 30:
      return about(skewed(), length(2), length(3))
    default:
      return undefined
  }
}

const blends: ReadonlyArray<Blend> = [
  "screen",
  "overlay",
  "darken",
  "lighten",
  "color-dodge",
  "color-burn",
  "hard-light",
  "soft-light",
  "difference",
  "exclusion",
  "multiply",
  "hue",
  "saturation",
  "color",
  "luminosity"
]

/** Mixes what is over with what is under it, by the number of the way to do so. */
const composite = (mode: number, over: Paint, under: Paint): ReadonlyArray<Paint> => {
  const box = boundsOf([over, under])
  if (box === undefined) return []
  const inside = (paint: Paint, other: Paint) => group([paint], { mask: where(other) })
  const outside = (paint: Paint, other: Paint) => group([paint], { mask: whereNot(other, box) })
  switch (mode) {
    case 0:
      return []
    case 1:
      return [over]
    case 2:
      return [under]
    case 3:
      return [under, over]
    case 4:
      return [over, under]
    case 5:
      return [inside(over, under)]
    case 6:
      return [inside(under, over)]
    case 7:
      return [outside(over, under)]
    case 8:
      return [outside(under, over)]
    case 9:
      return [under, inside(over, under)]
    case 10:
      return [over, inside(under, over)]
    case 11:
      return [outside(over, under), outside(under, over)]
    case 12: {
      // Neither PDF nor CSS adds colors up. Where both are, a + b is 1 - (max(1 - a, b) - b)
      const all: Paint = { _tag: "Fill", path: boxPath(box), evenOdd: false, brush: solid(white) }
      const inverted = group([all], { blend: "difference" })
      const sum = group([
        under,
        inverted,
        group([over], { blend: "lighten" }),
        group([over], { blend: "difference" }),
        inverted
      ])
      return [under, over, inside(group([sum], { mask: where(under) }), over)]
    }
    default: {
      const blend = blends[mode - 13]
      return blend === undefined ? [under, over] : [group([under, group([over], { blend })])]
    }
  }
}

// A paint graph can refer to itself in a damaged font, or to the same parts again and again
const maxDepth = 64
const maxPaints = 20_000

export interface ColorSource {
  readonly outline: (glyph: number) => Path
  /** The color of an entry of the palette; the last number stands for the color of the text. */
  readonly color: (entry: number, alpha: number) => Color
  /** How far a glyph without bounds of its own may reach. */
  readonly page: Box
}

/** What a glyph is made of, or `undefined` for one without colors. */
export const readColr = (colr: Uint8Array): {
  readonly has: (glyph: number) => boolean
  readonly read: (glyph: number, source: ColorSource) => ReadonlyArray<Paint> | undefined
  /** The glyphs that the layers of a glyph in the older form are the outlines of. */
  readonly layersOf: (glyph: number) => ReadonlyArray<number>
  /** The box the font gives for a glyph. */
  readonly clipOf: (glyph: number) => Box | undefined
} => {
  const parts = partsOf(colr)

  const readStops = (line: number, source: ColorSource, varies: boolean): ReadonlyArray<Stop> => {
    const size = varies ? 10 : 6
    const count = u16(colr, line + 1)
    return !fits(colr, line + 3, count, size) || count === 0 ? [] : premultiplied(Arr.makeBy(count, (i) => {
      const at = line + 3 + i * size
      return { offset: fixed2(colr, at), color: source.color(u16(colr, at + 2), fixed2(colr, at + 4)) }
    }))
  }

  const readBrush = (
    at: number,
    kind: number,
    varies: boolean,
    matrix: Matrix,
    source: ColorSource
  ): Brush | undefined => {
    if (kind === 2) return solid(source.color(u16(colr, at + 1), fixed2(colr, at + 3)))
    const line = at + u24(colr, at + 1)
    const stops = readStops(line, source, varies)
    if (stops.length === 0) return undefined
    const extend = extends_[u8(colr, line)] ?? "pad"
    const n = (i: number): number => i16(colr, at + 4 + i * 2)
    if (kind === 4) {
      const [x0, y0, x1, y1, x2, y2] = [n(0), n(1), n(2), n(3), n(4), n(5)]
      // The third point says how the lines of one color lean
      const [px, py] = [y2 - y0, x0 - x2]
      const length = px * px + py * py
      if (length === 0) return undefined
      const along = ((x1 - x0) * px + (y1 - y0) * py) / length
      if (along === 0) return undefined
      return { _tag: "Linear", from: [x0, y0], to: [x0 + px * along, y0 + py * along], stops, extend, matrix }
    }
    if (kind === 6) {
      const [r0, r1] = [u16(colr, at + 8), u16(colr, at + 14)]
      return { _tag: "Radial", from: [n(0), n(1), r0], to: [n(3), n(4), r1], stops, extend, matrix }
    }
    const turns = (i: number): number => (fixed2(colr, at + 4 + i * 2) + 1) / 2
    return { _tag: "Sweep", center: [n(0), n(1)], from: turns(2), to: turns(3), stops, extend, matrix }
  }

  const clipOf = (glyph: number): Box | undefined => {
    const { clips } = parts
    if (clips === 0 || !fits(colr, clips + 5, u32(colr, clips + 1), 7)) return undefined
    let low = 0
    let high = u32(colr, clips + 1)
    while (low < high) {
      const middle = (low + high) >> 1
      const at = clips + 5 + middle * 7
      if (glyph < u16(colr, at)) high = middle
      else if (glyph > u16(colr, at + 2)) low = middle + 1
      else {
        const box = clips + u24(colr, at + 4)
        return { x0: i16(colr, box + 1), y0: i16(colr, box + 3), x1: i16(colr, box + 5), y1: i16(colr, box + 7) }
      }
    }
    return undefined
  }

  /** The newer form. `box` is as far as paint without a shape of its own goes. */
  const readPaints = (start: number, glyph: number, source: ColorSource): ReadonlyArray<Paint> => {
    let work = 0
    const cover = (brush: Brush | undefined, box: Box): ReadonlyArray<Paint> =>
      brush === undefined ? [] : [{ _tag: "Fill", path: boxPath(box), evenOdd: false, brush }]

    const visitGlyph = (glyph: number, box: Box, matrix: Matrix, open: ReadonlyArray<number>): ReadonlyArray<Paint> => {
      const at = paintAt(colr, parts, glyph)
      if (at === undefined || open.includes(at)) return []
      const clip = clipOf(glyph)
      const painted = visit(at, clip === undefined ? box : boxed(clip, matrix), matrix, [...open, at])
      return clip === undefined || painted.length === 0
        ? painted
        : [group(painted, { clip: { path: moved(boxPath(clip), matrix), evenOdd: false } })]
    }

    const visit = (at: number, box: Box, matrix: Matrix, open: ReadonlyArray<number>): ReadonlyArray<Paint> => {
      if (++work > maxPaints || open.length > maxDepth || at >= colr.length) return []
      const [kind, varies] = kindOf(u8(colr, at))
      const inner = (target: number, own = matrix, reach = box): ReadonlyArray<Paint> =>
        open.includes(target) ? [] : visit(target, reach, own, [...open, target])
      if (kind === 1) {
        const [count, first] = [u8(colr, at + 1), u32(colr, at + 2)]
        const { list, listCount } = parts
        return first + count > listCount || count === 0 ? [] : Arr.flatMap(
          Arr.makeBy(count, (i) => list + u32(colr, list + 4 + (first + i) * 4)),
          (target) => inner(target)
        )
      }
      if (kind === 2 || kind === 4 || kind === 6 || kind === 8) {
        return cover(readBrush(at, kind, varies, matrix, source), box)
      }
      if (kind === 10) {
        const path = moved(source.outline(u16(colr, at + 4)), matrix)
        if (path.isEmpty) return []
        const target = at + u24(colr, at + 1)
        const brush = brushAt(target, matrix)
        if (brush !== undefined) return [{ _tag: "Fill", path, evenOdd: false, brush }]
        const painted = inner(target, matrix, path.bounds)
        return painted.length === 0 ? [] : [group(painted, { clip: { path, evenOdd: false } })]
      }
      if (kind === 11) return visitGlyph(u16(colr, at + 1), box, matrix, open)
      if (kind === lastKind) {
        const grouped = (target: number): Paint => {
          const painted = inner(target)
          return painted.length === 1 ? painted[0]! : group(painted)
        }
        return composite(u8(colr, at + 4), grouped(at + u24(colr, at + 1)), grouped(at + u24(colr, at + 5)))
      }
      const own = matrixOf(colr, at, kind)
      return own === undefined ? [] : inner(at + u24(colr, at + 1), multiply(own, matrix))
    }

    /** The brush of paint that is nothing but one, however it is moved. */
    const brushAt = (start: number, matrix: Matrix): Brush | undefined => {
      let at = start
      let place = matrix
      for (let i = 0; i < maxDepth; i++) {
        const [kind, varies] = kindOf(u8(colr, at))
        if (kind === 2 || kind === 4 || kind === 6 || kind === 8) return readBrush(at, kind, varies, place, source)
        const own = matrixOf(colr, at, kind)
        if (own === undefined) return undefined
        place = multiply(own, place)
        at += u24(colr, at + 1)
      }
      return undefined
    }

    return visitGlyph(glyph, source.page, identity, [])
  }

  const readLayers = (glyph: number, source: ColorSource): ReadonlyArray<Paint> | undefined => {
    const known = layersAt(colr, parts, glyph)
    if (known === undefined) return undefined
    const [first, count] = known
    return count === 0 ? [] : Arr.flatMap(Arr.makeBy(count, (i) => parts.layers + (first + i) * 4), (at) => {
      const path = source.outline(u16(colr, at))
      const brush = solid(source.color(u16(colr, at + 2), 1))
      return path.isEmpty ? [] : [{ _tag: "Fill" as const, path, evenOdd: false, brush }]
    })
  }

  return {
    clipOf,
    layersOf: (glyph) => {
      const [first, count] = layersAt(colr, parts, glyph) ?? [0, 0]
      return paintAt(colr, parts, glyph) !== undefined || count === 0
        ? []
        : Arr.makeBy(count, (i) => u16(colr, parts.layers + (first + i) * 4))
    },
    has: (glyph) => paintAt(colr, parts, glyph) !== undefined || layersAt(colr, parts, glyph) !== undefined,
    read: (glyph, source) => {
      const start = paintAt(colr, parts, glyph)
      return start === undefined ? readLayers(glyph, source) : readPaints(start, glyph, source)
    }
  }
}

const boxed = (box: Box, matrix: Matrix): Box => moved(boxPath(box), matrix).bounds

/** Every glyph that some glyphs are drawn with, themselves too. */
export const colrGlyphs = (colr: Uint8Array, glyphs: ReadonlySet<number>): ReadonlySet<number> => {
  const parts = partsOf(colr)
  const found = new Set(glyphs)
  const seen = new Set<number>()
  const queue = [...glyphs]
  const add = (glyph: number) => {
    if (found.has(glyph)) return
    found.add(glyph)
    queue.push(glyph)
  }
  for (let glyph = queue.pop(); glyph !== undefined; glyph = queue.pop()) {
    const [first, count] = layersAt(colr, parts, glyph) ?? [0, 0]
    for (let i = 0; i < count; i++) add(u16(colr, parts.layers + (first + i) * 4))
    const start = paintAt(colr, parts, glyph)
    if (start !== undefined) walk(colr, parts, start, seen, () => {}, add)
  }
  return found
}

/** Goes through paint and all paint that it is made of, once. */
const walk = (
  colr: Uint8Array,
  { list, listCount }: Parts,
  start: number,
  seen: Set<number>,
  onLayers: (first: number, count: number) => void,
  onGlyph: (glyph: number) => void
): void => {
  const queue = [start]
  for (let at = queue.pop(); at !== undefined; at = queue.pop()) {
    if (seen.has(at) || at >= colr.length) continue
    seen.add(at)
    const [kind] = kindOf(u8(colr, at))
    if (kind === 10) onGlyph(u16(colr, at + 4))
    if (kind === 11) onGlyph(u16(colr, at + 1))
    if (kind === 1) {
      const [count, first] = [u8(colr, at + 1), u32(colr, at + 2)]
      if (first + count > listCount) continue
      onLayers(first, count)
      for (let i = 0; i < count; i++) queue.push(list + u32(colr, list + 4 + (first + i) * 4))
    }
    for (const offset of shapes.get(kind)?.paints ?? []) queue.push(at + u24(colr, at + offset))
  }
}

/** Bytes that are written in order, with numbers filled in later. */
class Output {
  private bytes = new Uint8Array(1024)
  length = 0
  skip(count: number): number {
    const at = this.length
    this.length += count
    // Paint that shares its parts is written out each time
    if (this.length > maxLength) throw new RangeError("The color table is too large")
    if (this.length > this.bytes.length) {
      const larger = new Uint8Array(Math.max(this.length, this.bytes.length * 2))
      larger.set(this.bytes)
      this.bytes = larger
    }
    return at
  }
  put(at: number, value: number, size: 1 | 2 | 3 | 4): void {
    for (let i = 0; i < size; i++) this.bytes[at + i] = (value >>> ((size - 1 - i) * 8)) & 0xff
  }
  copy(from: Uint8Array, start: number, count: number): number {
    const at = this.skip(count)
    this.bytes.set(from.subarray(start, start + count), at)
    return at
  }
  get data(): Uint8Array {
    return this.bytes.slice(0, this.length)
  }
}

const maxLength = 1 << 26

/**
 * Writes the table anew, with only the glyphs in `kept` and as it is at a place in the design
 * space of the font.
 */
export const writeColr = (
  colr: Uint8Array,
  kept: ReadonlySet<number> | undefined,
  place: Place | undefined
): Uint8Array => {
  const parts = partsOf(colr)
  const isKept = (glyph: number): boolean => kept === undefined || kept.has(glyph)
  const { map, store } = parts
  const delta = place === undefined || store === 0 ? undefined : readStore(colr, store, place)
  /** The amount to add to the number at `i` of those that vary together. */
  const change = (first: number, i: number): number => {
    if (delta === undefined || first === 0xffffffff) return 0
    const index = first + i
    return map === 0 ? delta(index >>> 16, index & 0xffff) : mappedDelta(colr, map, delta, index)
  }
  const out = new Output()

  const records = Arr.filter(
    Arr.makeBy(Math.max(parts.recordCount, 1), (i) => parts.records + i * 6),
    (at) => parts.recordCount > 0 && isKept(u16(colr, at)) && u16(colr, at + 2) + u16(colr, at + 4) <= parts.layerCount
  )
  const isNew = parts.baseCount > 0
  out.skip(isNew ? 34 : 14)
  out.put(0, isNew ? 1 : 0, 2)
  if (records.length > 0) {
    out.put(2, records.length, 2)
    const recordsAt = out.skip(records.length * 6)
    out.put(4, recordsAt, 4)
    out.put(8, out.length, 4)
    let layer = 0
    for (const [i, at] of records.entries()) {
      const count = u16(colr, at + 4)
      out.put(recordsAt + i * 6, u16(colr, at), 2)
      out.put(recordsAt + i * 6 + 2, layer, 2)
      out.put(recordsAt + i * 6 + 4, count, 2)
      out.copy(colr, parts.layers + u16(colr, at + 2) * 4, count * 4)
      layer += count
    }
    if (layer > 0xffff) throw new RangeError("The color table has too many layers")
    out.put(12, layer, 2)
  }
  if (!isNew) return out.data

  const base = Arr.filter(
    Arr.makeBy(parts.baseCount, (i): BaseGlyph => {
      const at = parts.base + 4 + i * 6
      return { glyph: u16(colr, at), at: parts.base + u32(colr, at + 2) }
    }),
    ({ glyph }) => isKept(glyph)
  )
  const used = new Set<number>()
  const seen = new Set<number>()
  for (const { at } of base) {
    walk(colr, parts, at, seen, (first, count) => {
      for (let i = 0; i < count; i++) used.add(first + i)
    }, () => {})
  }
  // Layers that belong together stay beside each other
  const layers = Arr.sort([...used], Num.Order)
  const layerIndex = new Map(Arr.map(layers, (layer, i) => [layer, i] as const))

  const writeMatrix = (from: number, varies: boolean): number => {
    const at = out.skip(24)
    const first = varies ? u32(colr, from + 24) : 0xffffffff
    for (let i = 0; i < 6; i++) out.put(at + i * 4, roundUp(i32(colr, from + i * 4) + change(first, i)), 4)
    return at
  }
  const writeLine = (from: number, varies: boolean): number => {
    const size = varies ? 10 : 6
    const count = fits(colr, from + 3, u16(colr, from + 1), size) ? u16(colr, from + 1) : 0
    const at = out.skip(3 + count * 6)
    out.put(at, u8(colr, from), 1)
    out.put(at + 1, count, 2)
    for (let i = 0; i < count; i++) {
      const [stop, target] = [from + 3 + i * size, at + 3 + i * 6]
      const first = varies ? u32(colr, stop + 6) : 0xffffffff
      out.put(target, short(i16(colr, stop) + change(first, 0)), 2)
      out.put(target + 2, u16(colr, stop + 2), 2)
      out.put(target + 4, short(i16(colr, stop + 4) + change(first, 1)), 2)
    }
    return at
  }
  const writePaint = (from: number, depth: number): number => {
    const [kind, varies] = kindOf(u8(colr, from))
    const shape = shapes.get(kind)
    if (shape === undefined || depth > maxDepth) throw new RangeError("The color table is damaged")
    const { head, line, matrix, paints, values } = shape
    const at = out.copy(colr, from, head + values * 2)
    out.put(at, kind, 1)
    const first = varies && values > 0 ? u32(colr, from + head + values * 2) : 0xffffffff
    for (let i = 0; i < values; i++) {
      const own = from + head + i * 2
      // Only the sizes of circles count from 0
      const isSize = kind === 6 && (i === 2 || i === 5)
      const value = (isSize ? u16(colr, own) : i16(colr, own)) + change(first, i)
      out.put(at + head + i * 2, isSize ? Num.clamp(roundUp(value), { minimum: 0, maximum: 0xffff }) : short(value), 2)
    }
    if (kind === 1) out.put(at + 2, layerIndex.get(u32(colr, from + 2)) ?? 0, 4)
    if (line !== undefined) out.put(at + line, writeLine(from + u24(colr, from + line), varies) - at, 3)
    if (matrix !== undefined) out.put(at + matrix, writeMatrix(from + u24(colr, from + matrix), varies) - at, 3)
    for (const offset of paints) {
      out.put(at + offset, writePaint(from + u24(colr, from + offset), depth + 1) - at, 3)
    }
    return at
  }
  const written = new Map<number, number>()
  const paint = (from: number): number => {
    const known = written.get(from)
    if (known !== undefined) return known
    const at = writePaint(from, 0)
    written.set(from, at)
    return at
  }

  const baseAt = out.skip(4 + base.length * 6)
  out.put(14, baseAt, 4)
  out.put(baseAt, base.length, 4)
  const listAt = layers.length === 0 ? 0 : out.skip(4 + layers.length * 4)
  if (layers.length > 0) {
    out.put(18, listAt, 4)
    out.put(listAt, layers.length, 4)
  }
  for (const [i, { at, glyph }] of base.entries()) {
    out.put(baseAt + 4 + i * 6, glyph, 2)
    out.put(baseAt + 6 + i * 6, paint(at) - baseAt, 4)
  }
  for (const [i, layer] of layers.entries()) {
    out.put(listAt + 4 + i * 4, paint(parts.list + u32(colr, parts.list + 4 + layer * 4)) - listAt, 4)
  }

  const { clips } = parts
  const clipCount = clips !== 0 && fits(colr, clips + 5, u32(colr, clips + 1), 7) ? u32(colr, clips + 1) : 0
  const boxes: Array<{ readonly start: number; end: number; readonly box: number }> = []
  let from = 0
  for (let i = 0; i < clipCount; i++) {
    const at = clips + 5 + i * 7
    const box = clips + u24(colr, at + 4)
    for (let glyph = Math.max(from, u16(colr, at)); glyph <= u16(colr, at + 2); glyph++) {
      from = glyph + 1
      if (!isKept(glyph)) continue
      const last = boxes[boxes.length - 1]
      if (last !== undefined && last.box === box && last.end === glyph - 1) last.end = glyph
      else boxes.push({ start: glyph, end: glyph, box })
    }
  }
  if (boxes.length > 0) {
    const at = out.skip(5 + boxes.length * 7)
    out.put(22, at, 4)
    out.put(at, 1, 1)
    out.put(at + 1, boxes.length, 4)
    const places = new Map<number, number>()
    for (const [i, { box, end, start }] of boxes.entries()) {
      let place = places.get(box)
      if (place === undefined) {
        place = out.skip(9)
        places.set(box, place)
        out.put(place, 1, 1)
        const first = u8(colr, box) === 2 ? u32(colr, box + 9) : 0xffffffff
        for (let k = 0; k < 4; k++) {
          const value = i16(colr, box + 1 + k * 2) + change(first, k)
          // A box never cuts into what is in it
          out.put(place + 1 + k * 2, k < 2 ? Math.floor(value) : Math.ceil(value), 2)
        }
      }
      out.put(at + 5 + i * 7, start, 2)
      out.put(at + 7 + i * 7, end, 2)
      out.put(at + 9 + i * 7, place - at, 3)
    }
  }
  return out.data
}

const short = (value: number): number => Num.clamp(roundUp(value), { minimum: -32768, maximum: 32767 })
