/**
 * Works out how much of each pixel a shape covers.
 *
 * @internal
 */
import { type Box, intersectBoxes, isEmptyBox, type Polyline } from "./geometry.ts"

/** How much of each pixel in a box is covered, from 0 to 255, row by row. */
export interface Mask extends Box {
  readonly data: Uint8Array
}

/** Lines of a pixel that are sampled from top to bottom. Along a line, coverage is exact. */
const samples = 16

const polylineBounds = (lines: ReadonlyArray<Polyline>): Box | undefined => {
  let x0 = Infinity
  let y0 = Infinity
  let x1 = -Infinity
  let y1 = -Infinity
  for (const { points } of lines) {
    for (let i = 0; i < points.length; i += 2) {
      const x = points[i]!
      const y = points[i + 1]!
      if (!Number.isFinite(x) || !Number.isFinite(y)) return undefined
      if (x < x0) x0 = x
      if (x > x1) x1 = x
      if (y < y0) y0 = y
      if (y > y1) y1 = y
    }
  }
  if (x0 > x1) return undefined
  return { x0: Math.floor(x0), y0: Math.floor(y0), x1: Math.ceil(x1), y1: Math.ceil(y1) }
}

/** Fills polygons, all taken as closed, inside `clip`. `undefined` means nothing is covered. */
export const fillPolylines = (
  lines: ReadonlyArray<Polyline>,
  evenOdd: boolean,
  clip: Box
): Mask | undefined => {
  const bounds = polylineBounds(lines)
  if (bounds === undefined) return undefined
  const box = intersectBoxes(bounds, clip)
  if (isEmptyBox(box)) return undefined
  const width = box.x1 - box.x0
  const height = box.y1 - box.y0

  // Edges between sample lines: the first and last line they cross, x at the first, x per line
  const firsts: Array<number> = []
  const lasts: Array<number> = []
  const starts: Array<number> = []
  const slopes: Array<number> = []
  const windings: Array<number> = []
  const lineCount = height * samples
  for (const { points } of lines) {
    const count = points.length
    if (count < 4) continue
    let px = points[count - 2]!
    let py = points[count - 1]!
    for (let i = 0; i < count; i += 2) {
      const x = points[i]!
      const y = points[i + 1]!
      const down = y > py
      const topX = down ? px : x
      const topY = ((down ? py : y) - box.y0) * samples
      const bottomX = down ? x : px
      const bottomY = ((down ? y : py) - box.y0) * samples
      px = x
      py = y
      // What lies to the right of the box covers nothing in it
      if (topX >= box.x1 && bottomX >= box.x1) continue
      // Sample lines lie in the middle of their strip
      const first = Math.max(0, Math.ceil(topY - 0.5))
      const last = Math.min(lineCount - 1, Math.ceil(bottomY - 0.5) - 1)
      if (first > last) continue
      const slope = (bottomX - topX) / (bottomY - topY)
      firsts.push(first)
      lasts.push(last)
      starts.push(topX - box.x0 + (first + 0.5 - topY) * slope)
      slopes.push(slope)
      windings.push(down ? 1 : -1)
    }
  }
  if (firsts.length === 0) return undefined

  // Edges by the row of pixels they start in
  const heads = new Int32Array(height).fill(-1)
  const nexts = new Int32Array(firsts.length)
  for (let i = firsts.length - 1; i >= 0; i--) {
    const row = Math.floor(firsts[i]! / samples)
    nexts[i] = heads[row]!
    heads[row] = i
  }

  const data = new Uint8Array(width * height)
  const cover = new Float32Array(width + 2)
  const weight = 255 / samples
  let active: Array<number> = []
  let crossings = new Float64Array(64)
  let order = new Int32Array(64)
  const add = (x: number, sign: number) => {
    const clamped = x <= 0 ? 0 : x >= width ? width : x
    const pixel = Math.floor(clamped)
    const part = clamped - pixel
    cover[pixel] = cover[pixel]! + sign * (1 - part)
    cover[pixel + 1] = cover[pixel + 1]! + sign * part
  }

  for (let row = 0; row < height; row++) {
    const before = active.length
    for (let i = heads[row]!; i !== -1; i = nexts[i]!) active.push(i)
    if (active.length === 0) continue
    if (active.length > crossings.length) {
      crossings = new Float64Array(active.length * 2)
      order = new Int32Array(active.length * 2)
    }
    cover.fill(0)
    const rowStart = row * samples
    // The edges stay nearly sorted from line to line, unless many come at once
    if (active.length - before > 32) {
      const xAt = (edge: number) => starts[edge]! + Math.max(0, rowStart - firsts[edge]!) * slopes[edge]!
      active.sort((a, b) => xAt(a) - xAt(b))
    }
    for (let line = rowStart; line < rowStart + samples; line++) {
      let count = 0
      let absent = 0
      for (const edge of active) {
        const first = firsts[edge]!
        const isPresent = line < first ? false : line <= lasts[edge]!
        if (!isPresent) {
          absent++
          continue
        }
        const x = starts[edge]! + (line - first) * slopes[edge]!
        let at = count++
        while (at > 0 && crossings[at - 1]! > x) {
          crossings[at] = crossings[at - 1]!
          order[at] = order[at - 1]!
          at--
        }
        crossings[at] = x
        order[at] = edge
      }
      if (absent === 0) { for (let i = 0; i < count; i++) active[i] = order[i]! }
      let winding = 0
      for (let i = 0; i < count; i++) {
        const before = evenOdd ? (winding & 1) !== 0 : winding !== 0
        winding += windings[order[i]!]!
        const after = evenOdd ? (winding & 1) !== 0 : winding !== 0
        if (before !== after) add(crossings[i]!, after ? 1 : -1)
      }
    }
    let sum = 0
    const at = row * width
    for (let x = 0; x < width; x++) {
      sum += cover[x]!
      data[at + x] = Math.min(255, Math.round(sum * weight))
    }
    const end = rowStart + samples
    let kept = 0
    for (const edge of active) if (lasts[edge]! >= end) active[kept++] = edge
    active.length = kept
  }
  return { ...box, data }
}

/** The part of a mask that is also inside another. */
export const intersectMasks = (a: Mask, b: Mask): Mask => {
  const box = intersectBoxes(a, b)
  const width = box.x1 - box.x0
  const data = new Uint8Array(width * (box.y1 - box.y0))
  for (let y = box.y0; y < box.y1; y++) {
    let ai = (y - a.y0) * (a.x1 - a.x0) + box.x0 - a.x0
    let bi = (y - b.y0) * (b.x1 - b.x0) + box.x0 - b.x0
    let out = (y - box.y0) * width
    for (let x = 0; x < width; x++) {
      const product = a.data[ai++]! * b.data[bi++]!
      data[out++] = (product * 257 + 32_896) >>> 16
    }
  }
  return { ...box, data }
}
