/**
 * Reads how a variable font changes at a place in its design space: the place itself, from
 * `fvar` and `avar`, and the amounts to add there, from the stores and from `gvar`.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import { roundUp } from "./scale.ts"
import { type Bytes, fits, i16, i32, tagAt, u16, u24, u32, u8 } from "./tables.ts"

/** A place in the design space: a number from -16384 to 16384 for each axis. */
export type Place = ReadonlyArray<number>

export interface AxisValue {
  readonly tag: string
  readonly value: number
}

const clamp = (value: number, minimum: number, maximum: number): number => Num.clamp(value, { minimum, maximum })

const mapSegment = (avar: Bytes, at: number, count: number, value: number): number => {
  let from = i16(avar, at) * 4
  let to = i16(avar, at + 2) * 4
  if (value <= from) return to
  for (let i = 1; i < count; i++) {
    const nextFrom = i16(avar, at + i * 4) * 4
    const nextTo = i16(avar, at + i * 4 + 2) * 4
    if (value <= nextFrom) {
      return nextFrom === from ? nextTo : roundUp(to + ((value - from) * (nextTo - to)) / (nextFrom - from))
    }
    from = nextFrom
    to = nextTo
  }
  return to
}

/** The place that axis values stand for, or `undefined` when it is the default of the font. */
export const placeOf = (
  fvar: Bytes | undefined,
  avar: Bytes | undefined,
  values: ReadonlyArray<AxisValue>
): Place | undefined => {
  if (fvar === undefined || values.length === 0) return undefined
  const axes = u16(fvar, 4)
  const count = u16(fvar, 8)
  const size = u16(fvar, 10)
  if (size < 20 || !fits(fvar, axes, count, size)) return undefined
  const place: Array<number> = []
  for (let i = 0; i < count; i++) {
    const at = axes + i * size
    const tag = tagAt(fvar, at)
    const least = i32(fvar, at + 4) / 65536
    const middle = i32(fvar, at + 8) / 65536
    const most = i32(fvar, at + 12) / 65536
    let value = middle
    for (const own of values) if (own.tag === tag) value = own.value
    value = clamp(value, least, most)
    const part = value < middle && least < middle
      ? (value - middle) / (middle - least)
      : value > middle && most > middle
      ? (value - middle) / (most - middle)
      : 0
    place.push(clamp(roundUp(part * 65536), -65536, 65536))
  }
  if (avar !== undefined) moveAlong(avar, place)
  let moved = false
  for (let i = 0; i < count; i++) {
    place[i] = toPlace(place[i]!)
    if (place[i] !== 0) moved = true
  }
  return moved ? place : undefined
}

/** From the finer steps that a place is worked out in. */
const toPlace = (value: number): number => clamp(roundUp(value / 4), -16384, 16384)

/** Bends the axes of a place as a font says. */
const moveAlong = (avar: Bytes, place: Array<number>): void => {
  let at = 8
  for (let i = 0; i < Math.min(u16(avar, 6), place.length); i++) {
    const pairs = u16(avar, at)
    at += 2
    if (pairs >= 2 && fits(avar, at, pairs, 4)) place[i] = mapSegment(avar, at, pairs, place[i]!)
    at += pairs * 4
  }
  if (u16(avar, 0) < 2) return
  // Here an axis can also move the others
  for (let i = place.length; i < u16(avar, 6); i++) at += 2 + u16(avar, at) * 4
  const store = u32(avar, at + 4)
  if (store === 0) return
  const delta = readStore(avar, store, Arr.map(place, toPlace))
  for (const [i, value] of place.entries()) {
    place[i] = clamp(value + roundUp(mappedDelta(avar, u32(avar, at), delta, i) * 4), -65536, 65536)
  }
}

const between = (value: number, start: number, peak: number, end: number): number =>
  value === peak
    ? 1
    : value <= start || value >= end
    ? 0
    : value < peak
    ? (value - start) / (peak - start)
    : (end - value) / (end - peak)

export type Delta = (outer: number, inner: number) => number

interface Store {
  /** The amount of an item of a set. */
  readonly delta: Delta
  /** How much each region of a set counts. */
  readonly partsOf: (outer: number) => ReadonlyArray<number>
}

const emptyStore: Store = { delta: () => 0, partsOf: () => [] }

/** The regions and amounts of a variation store at a place. */
export const readRegions = (bytes: Bytes, store: number, place: Place): Store => {
  if (u16(bytes, store) !== 1) return emptyStore
  const regions = store + u32(bytes, store + 2)
  const axes = u16(bytes, regions)
  const regionCount = u16(bytes, regions + 2)
  const sets = u16(bytes, store + 6)
  const parts: Array<number | undefined> = []
  const partOf = (region: number): number => {
    const known = parts[region]
    if (known !== undefined) return known
    let part = region < regionCount && fits(bytes, regions + 4, (region + 1) * axes, 6) ? 1 : 0
    for (let axis = 0; axis < axes && part !== 0; axis++) {
      const at = regions + 4 + (region * axes + axis) * 6
      const start = i16(bytes, at)
      const peak = i16(bytes, at + 2)
      const end = i16(bytes, at + 4)
      if (peak === 0 || start > peak || peak > end || (start < 0 && end > 0)) continue
      part *= between(place[axis] ?? 0, start, peak, end)
    }
    return parts[region] = part
  }
  const setAt = (outer: number): number => {
    const offset = outer < sets ? u32(bytes, store + 8 + outer * 4) : 0
    return offset === 0 ? 0 : store + offset
  }
  const partsOf = (outer: number): ReadonlyArray<number> => {
    const data = setAt(outer)
    const found: Array<number> = []
    if (data !== 0 && fits(bytes, data + 6, u16(bytes, data + 4), 2)) {
      for (let i = 0; i < u16(bytes, data + 4); i++) found.push(partOf(u16(bytes, data + 6 + i * 2)))
    }
    return found
  }
  const delta: Delta = (outer, inner) => {
    const data = setAt(outer)
    if (data === 0) return 0
    if (inner >= u16(bytes, data)) return 0
    const words = u16(bytes, data + 2)
    const long = (words & 0x8000) !== 0
    const wide = words & 0x7fff
    const count = u16(bytes, data + 4)
    const unit = long ? 2 : 1
    let at = data + 6 + count * 2 + inner * (count + Math.min(wide, count)) * unit
    let total = 0
    for (let i = 0; i < count; i++) {
      const size = i < wide ? unit * 2 : unit
      const value = size === 4 ? i32(bytes, at) : size === 2 ? i16(bytes, at) : (u8(bytes, at) << 24) >> 24
      at += size
      if (value !== 0) total += value * partOf(u16(bytes, data + 6 + i * 2))
    }
    return total
  }
  return { delta, partsOf }
}

/** The amounts of a variation store at a place. */
export const readStore = (bytes: Bytes, store: number, place: Place): Delta => readRegions(bytes, store, place).delta

/** The amount for a glyph, by way of a map from glyphs to amounts if there is one. */
export const mappedDelta = (bytes: Bytes, map: number, delta: Delta, glyph: number): number => {
  if (map === 0) return delta(0, glyph)
  const long = u8(bytes, map) === 1
  const format = u8(bytes, map + 1)
  const count = long ? u32(bytes, map + 2) : u16(bytes, map + 2)
  if (count === 0) return delta(0, glyph)
  const size = ((format >> 4) & 3) + 1
  const bits = (format & 0x0f) + 1
  const at = map + (long ? 6 : 4) + Math.min(glyph, count - 1) * size
  if (at + size > bytes.length) return delta(0, glyph)
  let entry = 0
  for (let i = 0; i < size; i++) entry = entry * 256 + bytes[at + i]!
  const high = Math.pow(2, bits)
  return delta(Math.floor(entry / high) & 0xffff, entry % high)
}

const maxConditions = 64

/** Whether a condition of a layout table holds at a place. */
export const conditionHolds = (
  bytes: Bytes,
  at: number,
  place: Place,
  delta: Delta | undefined,
  depth = maxConditions
): boolean => {
  if (depth === 0) return false
  const inner = (offset: number): boolean => conditionHolds(bytes, at + offset, place, delta, depth - 1)
  switch (u16(bytes, at)) {
    case 1: {
      const value = place[u16(bytes, at + 2)] ?? 0
      return Num.between(value, { minimum: i16(bytes, at + 4), maximum: i16(bytes, at + 6) })
    }
    case 2:
      return i16(bytes, at + 2) + (delta?.(u16(bytes, at + 4), u16(bytes, at + 6)) ?? 0) > 0
    case 3: {
      for (let i = 0; i < u8(bytes, at + 2); i++) {
        const offset = u24(bytes, at + 3 + i * 3)
        if (offset !== 0 && !inner(offset)) return false
      }
      return true
    }
    case 4: {
      for (let i = 0; i < u8(bytes, at + 2); i++) {
        const offset = u24(bytes, at + 3 + i * 3)
        if (offset === 0 || inner(offset)) return true
      }
      return false
    }
    case 5: {
      const offset = u24(bytes, at + 2)
      return offset !== 0 && !inner(offset)
    }
    default:
      return false
  }
}

// Outlines

/** The numbers of the points a change is for, or `undefined` for all of them. */
const readPoints = (
  bytes: Bytes,
  at: number,
  end: number
): readonly [points: Array<number> | undefined, at: number] => {
  let count = u8(bytes, at++)
  if (count === 0) return [undefined, at]
  if ((count & 0x80) !== 0) count = ((count & 0x7f) << 8) | u8(bytes, at++)
  const points: Array<number> = []
  let point = 0
  while (points.length < count && at < end) {
    const control = u8(bytes, at++)
    for (let run = (control & 0x7f) + 1; run > 0 && points.length < count && at < end; run--) {
      if ((control & 0x80) === 0) point += u8(bytes, at++)
      else {
        point += u16(bytes, at)
        at += 2
      }
      points.push(point)
    }
  }
  return [points, at]
}

const readAmounts = (
  bytes: Bytes,
  at: number,
  end: number,
  count: number
): readonly [amounts: Array<number>, at: number] => {
  const amounts: Array<number> = []
  while (amounts.length < count && at < end) {
    const control = u8(bytes, at++)
    for (let run = (control & 0x3f) + 1; run > 0 && amounts.length < count; run--) {
      if ((control & 0x80) !== 0) amounts.push(0)
      else if ((control & 0x40) !== 0) {
        amounts.push(i16(bytes, at))
        at += 2
      } else amounts.push((u8(bytes, at++) << 24) >> 24)
    }
  }
  return [amounts, at]
}

export interface PointChange {
  readonly part: number
  readonly points: ReadonlyArray<number> | undefined
  readonly x: ReadonlyArray<number>
  readonly y: ReadonlyArray<number>
}

/** Where a set of changes is in its table, and the places that several sets share. */
interface Changes {
  readonly bytes: Bytes
  readonly axes: number
  /** Where the counts and offsets of the set are, and where the offsets count from. */
  readonly header: number
  readonly start: number
  readonly end: number
  readonly shared: number
  readonly sharedCount: number
}

/** The changes of a set at a place, for `count` points or values; only points have a `y`. */
const readChanges = (
  { axes, bytes, end, header, shared, sharedCount, start }: Changes,
  count: number,
  place: Place,
  hasY: boolean
): ReadonlyArray<PointChange> => {
  const total = u16(bytes, header)
  let data = start + u16(bytes, header + 2)
  let common: ReadonlyArray<number> | undefined
  if ((total & 0x8000) !== 0) [common, data] = readPoints(bytes, data, end)
  let at = header + 4
  const changes: Array<PointChange> = []
  for (let i = 0; i < (total & 0x0fff) && at + 4 <= end; i++) {
    const size = u16(bytes, at)
    const flags = u16(bytes, at + 2)
    at += 4
    let peaks = shared + (flags & 0x0fff) * axes * 2
    if ((flags & 0x8000) !== 0) {
      peaks = at
      at += axes * 2
    } else if ((flags & 0x0fff) >= sharedCount) {
      data += size
      continue
    }
    const starts = at
    const between_ = (flags & 0x4000) !== 0
    if (between_) at += axes * 4
    let own = data
    data += size
    if (data > end) break
    let part = 1
    for (let axis = 0; axis < axes && part !== 0; axis++) {
      const peak = i16(bytes, peaks + axis * 2)
      if (peak === 0) continue
      const value = place[axis] ?? 0
      if (between_) {
        const from = i16(bytes, starts + axis * 2)
        const to = i16(bytes, starts + (axes + axis) * 2)
        if (Num.between(peak, { minimum: from, maximum: to }) && (from >= 0 || to <= 0)) {
          part *= between(value, from, peak, to)
        }
      } else if (value !== peak) {
        part *= value !== 0 && Num.between(value / peak, { minimum: 0, maximum: 1 }) ? value / peak : 0
      }
    }
    if (part === 0) continue
    let points = common
    if ((flags & 0x2000) !== 0) [points, own] = readPoints(bytes, own, data)
    const amounts = points === undefined ? count : points.length
    const [x, afterX] = readAmounts(bytes, own, data, amounts)
    const [y] = hasY ? readAmounts(bytes, afterX, data, amounts) : [[]]
    changes.push({ part, points, x, y })
  }
  return changes
}

/** The changes to the points of a glyph at a place, from `gvar`. */
export const pointChanges = (gvar: Bytes, glyph: number, count: number, place: Place): ReadonlyArray<PointChange> => {
  if (glyph >= u16(gvar, 12)) return []
  const long = (u16(gvar, 14) & 1) !== 0
  const offsetOf = (index: number): number =>
    u32(gvar, 16) + (long ? u32(gvar, 20 + index * 4) : u16(gvar, 20 + index * 2) * 2)
  const start = offsetOf(glyph)
  const end = offsetOf(glyph + 1)
  if (start >= end || end > gvar.length) return []
  const [axes, sharedCount, shared] = [u16(gvar, 4), u16(gvar, 6), u32(gvar, 8)]
  return readChanges({ bytes: gvar, axes, header: start, start, end, shared, sharedCount }, count, place, true)
}

/** The changes to the values that hints use, from `cvar`. */
export const valueChanges = (cvar: Bytes, axes: number, count: number, place: Place): ReadonlyArray<PointChange> =>
  readChanges(
    { bytes: cvar, axes, header: 4, start: 0, end: cvar.length, shared: 0, sharedCount: 0 },
    count,
    place,
    false
  )

/** Fills in the change of the points between those that a change names, along each contour. */
export const spreadChange = (
  original: ReadonlyArray<number>,
  ends: ReadonlyArray<number>,
  points: ReadonlyArray<number>,
  amounts: ReadonlyArray<number>
): Array<number> => {
  const spread = Arr.map(original, () => 0)
  const named = new Uint8Array(original.length)
  for (let i = 0; i < points.length; i++) {
    const point = points[i]!
    if (point >= original.length) continue
    spread[point] = amounts[i] ?? 0
    named[point] = 1
  }
  let start = 0
  for (const end of ends) {
    if (end >= original.length) break
    const own: Array<number> = []
    for (let i = start; i <= end; i++) if (named[i] === 1) own.push(i)
    for (let k = 0; k < own.length; k++) {
      const from = own[k]!
      const to = own[(k + 1) % own.length]!
      const swap = original[from]! > original[to]!
      const low = original[swap ? to : from]!
      const high = original[swap ? from : to]!
      const lowChange = spread[swap ? to : from]!
      const highChange = spread[swap ? from : to]!
      for (let i = from === end ? start : from + 1; i !== to; i = i === end ? start : i + 1) {
        const value = original[i]!
        spread[i] = from === to
          ? spread[from]!
          : low === high && lowChange !== highChange
          ? 0
          : value <= low
          ? lowChange
          : value >= high
          ? highChange
          : lowChange + ((highChange - lowChange) * (value - low)) / (high - low)
      }
    }
    start = end + 1
  }
  return spread
}
