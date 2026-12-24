/**
 * The TrueType outlines of a variable font at one place in its design space.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import { compositeFlags, readOutline, type ShapingFont } from "./shaping/font.ts"
import { roundUp } from "./shaping/scale.ts"
import { type Bytes, i16, u16, u8 } from "./shaping/tables.ts"
import { type Place, pointChanges, spreadChange, valueChanges } from "./shaping/variations.ts"

export type Box = readonly [xMin: number, yMin: number, xMax: number, yMax: number]

/** A glyph as it is written: its bytes, the box around its points, and where its own space starts. */
export interface PlacedGlyph {
  readonly bytes: Bytes
  readonly box: Box | undefined
  /** The left end of its advance, which is at 0 in nearly all fonts. */
  readonly left: number
  /** The top end of its advance in vertical text. */
  readonly top: number
}

type Points = ReadonlyArray<readonly [x: number, y: number]>

const maxDepth = 16
const maxPoints = 1 << 16
// Glyphs of a damaged font can be made of each other over and over
const maxWork = 1 << 26

export const boxOf = (points: Points): Box | undefined => {
  if (points.length === 0) return undefined
  let [xMin, yMin, xMax, yMax] = [Infinity, Infinity, -Infinity, -Infinity]
  for (const [x, y] of points) {
    xMin = Math.min(xMin, x)
    yMin = Math.min(yMin, y)
    xMax = Math.max(xMax, x)
    yMax = Math.max(yMax, y)
  }
  return [xMin, yMin, xMax, yMax]
}

const pushWord = (out: Array<number>, value: number): void => {
  out.push((value >> 8) & 0xff, value & 0xff)
}

/** The start of a glyph: how many contours it has, and its box. */
const headerOf = (contours: number, box: Box | undefined): Array<number> => {
  const out: Array<number> = []
  pushWord(out, contours)
  for (const value of box ?? [0, 0, 0, 0]) pushWord(out, value)
  return out
}

const onCurve = 1
const overlaps = 0x40

/** Writes the flags and coordinates of points, each as the way from the last. */
const writePoints = (out: Array<number>, points: Points, flags: ReadonlyArray<number>): void => {
  const xs: Array<number> = []
  const ys: Array<number> = []
  const written: Array<number> = []
  const step = (list: Array<number>, by: number, short: number, same: number): number => {
    if (by === 0) return same
    if (Math.abs(by) < 256) {
      list.push(Math.abs(by))
      return by > 0 ? short | same : short
    }
    pushWord(list, by)
    return 0
  }
  let [x, y] = [0, 0]
  for (const [i, [nextX, nextY]] of points.entries()) {
    // Contours that did not touch may do so now, and must not cancel each other out
    const kept = (flags[i]! & onCurve) | (i === 0 ? overlaps : 0)
    written.push(kept | step(xs, nextX - x, 2, 0x10) | step(ys, nextY - y, 4, 0x20))
    ;[x, y] = [nextX, nextY]
  }
  for (let i = 0; i < written.length;) {
    let run = 1
    while (run < 256 && written[i + run] === written[i]) run++
    if (run > 1) out.push(written[i]! | 8, run - 1)
    else out.push(written[i]!)
    i += run
  }
  for (const byte of xs) out.push(byte)
  for (const byte of ys) out.push(byte)
}

interface Part {
  readonly flags: number
  readonly glyph: number
  /** How far the part is moved, or the points that are put together. */
  readonly first: number
  readonly second: number
  /** How it is scaled, as in the font. */
  readonly matrix: Bytes
}

const arePlaces = 2

const readParts = (
  glyf: Bytes,
  start: number,
  end: number
): { readonly parts: ReadonlyArray<Part>; readonly at: number } => {
  const parts: Array<Part> = []
  let at = start + 10
  while (at + 4 <= end) {
    const flags = u16(glyf, at)
    const glyph = u16(glyf, at + 2)
    at += 4
    const words = (flags & compositeFlags.words) !== 0
    const signed = (flags & arePlaces) !== 0
    const read = (index: number): number =>
      words
        ? signed ? i16(glyf, at + index * 2) : u16(glyf, at + index * 2)
        : signed
        ? (u8(glyf, at + index) << 24) >> 24
        : u8(glyf, at + index)
    const [first, second] = [read(0), read(1)]
    at += words ? 4 : 2
    const size = (flags & compositeFlags.scale) !== 0
      ? 2
      : (flags & compositeFlags.scales) !== 0
      ? 4
      : (flags & compositeFlags.matrix) !== 0
      ? 8
      : 0
    parts.push({ flags, glyph, first, second, matrix: glyf.subarray(at, at + size) })
    at += size
    if ((flags & compositeFlags.more) === 0) break
  }
  return { parts, at }
}

const matrixOf = ({ matrix }: Part): readonly [number, number, number, number] => {
  const value = (index: number): number => i16(matrix, index * 2) / 16384
  return matrix.length === 2
    ? [value(0), 0, 0, value(0)]
    : matrix.length === 4
    ? [value(0), 0, 0, value(1)]
    : matrix.length === 8
    ? [value(0), value(1), value(2), value(3)]
    : [1, 0, 0, 1]
}

const scaledOffset = 0x800

/** Reads the glyphs of a font as they are at its place. */
export const placeGlyphs = (font: ShapingFont, place: Place): (glyph: number) => PlacedGlyph => {
  const { face } = font
  const glyf = face.tables.get("glyf")!
  const gvar = face.tables.get("gvar")
  const metric = (headTag: string, tag: string): (glyph: number) => readonly [advance: number, bearing: number] => {
    const table = face.tables.get(tag)
    const head = face.tables.get(headTag)
    const count = head === undefined ? 0 : u16(head, 34)
    if (table === undefined || count === 0) return () => [0, 0]
    return (glyph) => [
      u16(table, Math.min(glyph, count - 1) * 4),
      i16(table, glyph < count ? glyph * 4 + 2 : count * 4 + (glyph - count) * 2)
    ]
  }
  const across = metric("hhea", "hmtx")
  const down = metric("vhea", "vmtx")
  const known = new Map<number, Points>()
  const isWorking = new Set<number>()
  let work = 0
  const count = (points: number): void => {
    work += points
    if (work > maxWork) {
      throw OfficeError.make({
        reason: Unsupported.make({ message: "The outlines of the variable font are too large" })
      })
    }
  }

  /** The points as they are at the place, with the four that say where the space of the glyph is. */
  const change = (
    glyph: number,
    start: number,
    x: ReadonlyArray<number>,
    y: ReadonlyArray<number>,
    ends: ReadonlyArray<number>
  ): readonly [x: ReadonlyArray<number>, y: ReadonlyArray<number>] => {
    const [advance, bearing] = across(glyph)
    const [height, above] = down(glyph)
    const left = i16(glyf, start + 2) - bearing
    const top = i16(glyf, start + 8) + above
    const allX = [...x, left, left + advance, 0, 0]
    const allY = [...y, 0, 0, top, top - height]
    if (gvar === undefined) return [allX, allY]
    const [movedX, movedY] = [[...allX], [...allY]]
    const changes = pointChanges(gvar, glyph, allX.length, place)
    count(allX.length * (changes.length + 1))
    for (const { part, points, ...amounts } of changes) {
      const byX = points === undefined ? amounts.x : spreadChange(allX, ends, points, amounts.x)
      const byY = points === undefined ? amounts.y : spreadChange(allY, ends, points, amounts.y)
      for (let i = 0; i < allX.length; i++) {
        movedX[i]! += (byX[i] ?? 0) * part
        movedY[i]! += (byY[i] ?? 0) * part
      }
    }
    return [Arr.map(movedX, roundUp), Arr.map(movedY, roundUp)]
  }

  const changedParts = (glyph: number, start: number, end: number) => {
    const { at, parts } = readParts(glyf, start, end)
    const moved = (value: keyof Part & ("first" | "second")) =>
      Arr.map(parts, (part) => (part.flags & arePlaces) === 0 ? 0 : part[value])
    const [x, y] = change(glyph, start, moved("first"), moved("second"), [])
    const placed = Arr.map(
      parts,
      (part, i): Part => (part.flags & arePlaces) === 0 ? part : { ...part, first: x[i]!, second: y[i]! }
    )
    return { at, parts: placed, left: x[parts.length]!, top: y[parts.length + 2]! }
  }

  /** All points of a glyph, with those of the glyphs it is made of. */
  const pointsOf = (glyph: number, depth: number): Points => {
    const found = known.get(glyph)
    if (found !== undefined) return found
    const range = face.outlineOf(glyph)
    if (range === undefined || range[0] === range[1] || depth > maxDepth || isWorking.has(glyph)) return []
    const [start, end] = range
    let points: Points = []
    if (i16(glyf, start) >= 0) {
      const outline = readOutline(glyf, start, end)
      if (outline !== undefined) {
        const [x, y] = change(glyph, start, outline.x, outline.y, outline.ends)
        points = Arr.map(outline.x, (_, i) => [x[i]!, y[i]!] as const)
      }
    } else {
      isWorking.add(glyph)
      const all: Array<readonly [number, number]> = []
      for (const part of changedParts(glyph, start, end).parts) {
        const [a, b, c, d] = matrixOf(part)
        const own = pointsOf(part.glyph, depth + 1)
        let [dx, dy] = [part.first, part.second]
        if ((part.flags & arePlaces) === 0) {
          const [to, from] = [all[part.first], own[part.second]]
          ;[dx, dy] = to === undefined || from === undefined
            ? [0, 0]
            : [to[0] - (from[0] * a + from[1] * c), to[1] - (from[0] * b + from[1] * d)]
        } else if ((part.flags & scaledOffset) !== 0) {
          dx *= Math.hypot(a, b)
          dy *= Math.hypot(c, d)
        }
        if (all.length + own.length > maxPoints) break
        count(own.length)
        for (const [x, y] of own) all.push([x * a + y * c + dx, x * b + y * d + dy])
      }
      isWorking.delete(glyph)
      points = all
    }
    known.set(glyph, points)
    return points
  }

  return (glyph) => {
    const range = face.outlineOf(glyph)
    if (range === undefined || range[0] === range[1]) {
      return { bytes: new Uint8Array(0), box: undefined, left: 0, top: 0 }
    }
    const [start, end] = range
    const contours = i16(glyf, start)
    if (contours >= 0) {
      const outline = readOutline(glyf, start, end)
      if (outline === undefined) return { bytes: glyf.slice(start, end), box: undefined, left: 0, top: 0 }
      const [x, y] = change(glyph, start, outline.x, outline.y, outline.ends)
      const points = Arr.map(outline.x, (_, i) => [x[i]!, y[i]!] as const)
      const box = boxOf(points)
      const out = headerOf(contours, box)
      const hints = start + 10 + contours * 2
      for (let i = start + 10; i < hints + 2 + u16(glyf, hints); i++) out.push(u8(glyf, i))
      writePoints(out, points, outline.flags)
      return { bytes: new Uint8Array(out), box, left: x[points.length]!, top: y[points.length + 2]! }
    }
    const exact = boxOf(pointsOf(glyph, 0))
    const box: Box | undefined = exact === undefined
      ? undefined
      : [Math.floor(exact[0]), Math.floor(exact[1]), Math.ceil(exact[2]), Math.ceil(exact[3])]
    const out = headerOf(contours, box)
    const { at, left, parts, top } = changedParts(glyph, start, end)
    for (const part of parts) {
      const isShort = (part.flags & arePlaces) === 0
        ? (part.flags & compositeFlags.words) === 0
        : Arr.every([part.first, part.second], Num.between({ minimum: -128, maximum: 127 }))
      pushWord(out, isShort ? part.flags & ~compositeFlags.words : part.flags | compositeFlags.words)
      pushWord(out, part.glyph)
      if (isShort) out.push(part.first & 0xff, part.second & 0xff)
      else for (const value of [part.first, part.second]) pushWord(out, value)
      for (const byte of part.matrix) out.push(byte)
    }
    // Hints come after the parts
    for (let i = at; i < end; i++) out.push(u8(glyf, i))
    return { bytes: new Uint8Array(out), box, left, top }
  }
}

/** The values that hints use, at a place. */
export const placeValues = (cvt: Bytes, cvar: Bytes, axes: number, place: Place): Bytes => {
  const count = cvt.length >> 1
  const values = Arr.makeBy(count, (i) => i16(cvt, i * 2))
  for (const { part, points, x } of valueChanges(cvar, axes, count, place)) {
    for (const [i, amount] of x.entries()) {
      const at = points === undefined ? i : points[i]!
      if (at < count) values[at]! += amount * part
    }
  }
  const out = new Uint8Array(cvt)
  const view = new DataView(out.buffer)
  for (const [i, value] of values.entries()) view.setInt16(i * 2, roundUp(value))
  return out
}
