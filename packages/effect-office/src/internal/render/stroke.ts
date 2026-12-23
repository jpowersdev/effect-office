/**
 * Turns the outline of a stroked line into polygons to fill.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { applyX, applyY, clamp, flatten, type Matrix, maxStretch, type Path, type Polyline } from "./geometry.ts"

export interface StrokeStyle {
  readonly width: number
  /** 0 butt, 1 round, 2 projecting square. */
  readonly cap: number
  /** 0 miter, 1 round, 2 bevel. */
  readonly join: number
  readonly miterLimit: number
  readonly dash: ReadonlyArray<number>
  readonly dashPhase: number
}

/** More dashes than this in one path would only be a tint, so the line is drawn whole. */
const maxDashes = 100_000

const lengthOf = (line: Polyline): number => {
  let total = 0
  for (let i = 2; i < line.points.length; i += 2) {
    total += Math.hypot(line.points[i]! - line.points[i - 2]!, line.points[i + 1]! - line.points[i - 1]!)
  }
  return total
}

const closeUp = (line: Polyline): Polyline =>
  line.closed ? { points: [...line.points, line.points[0]!, line.points[1]!], closed: true } : line

const dashed = (
  lines: ReadonlyArray<Polyline>,
  dash: ReadonlyArray<number>,
  phase: number
): ReadonlyArray<Polyline> => {
  let period = 0
  for (const length of dash) period += length
  if (!(period > 0) || Arr.some(dash, (length) => length < 0)) return lines
  if (dash.length % 2 === 1) return dashed(lines, [...dash, ...dash], phase)
  const out: Array<Polyline> = []
  for (const open of lines) {
    const line = closeUp(open)
    if ((lengthOf(line) / period) * dash.length > maxDashes) {
      out.push(open)
      continue
    }
    let index = 0
    let left = ((phase % period) + period) % period
    while (left >= dash[index]!) {
      left -= dash[index]!
      index = (index + 1) % dash.length
    }
    left = dash[index]! - left
    let points: Array<number> = index % 2 === 0 ? [line.points[0]!, line.points[1]!] : []
    for (let i = 2; i < line.points.length; i += 2) {
      const x0 = line.points[i - 2]!
      const y0 = line.points[i - 1]!
      const x1 = line.points[i]!
      const y1 = line.points[i + 1]!
      const length = Math.hypot(x1 - x0, y1 - y0)
      let at = 0
      while (length - at > left) {
        at += left
        const x = x0 + (x1 - x0) * at / length
        const y = y0 + (y1 - y0) * at / length
        if (index % 2 === 0) {
          points.push(x, y)
          // A dash without length still points along the line, for its caps
          if (points.length === 4 && points[0] === x && points[1] === y) {
            const nudge = 1e-6 / length
            points[2] = x + (x1 - x0) * nudge
            points[3] = y + (y1 - y0) * nudge
          }
          out.push({ points, closed: false })
          points = []
        } else points = [x, y]
        index = (index + 1) % dash.length
        left = dash[index]!
      }
      left -= length - at
      if (index % 2 === 0) points.push(x1, y1)
    }
    if (points.length >= 4) out.push({ points, closed: false })
  }
  return out
}

/** The same points without repeats, which have no direction. */
const distinct = (line: Polyline): Polyline => {
  const points: Array<number> = []
  for (let i = 0; i < line.points.length; i += 2) {
    const x = line.points[i]!
    const y = line.points[i + 1]!
    const n = points.length
    if (n === 0 || points[n - 2] !== x || points[n - 1] !== y) points.push(x, y)
  }
  const n = points.length
  if (line.closed && n > 2 && points[0] === points[n - 2] && points[1] === points[n - 1]) points.length = n - 2
  return { points, closed: line.closed }
}

/**
 * The polygons that cover a stroked path, in pixels. They overlap, and all turn the same
 * way, so they are to be filled with the nonzero rule.
 */
export const strokePath = (path: Path, m: Matrix, style: StrokeStyle): ReadonlyArray<Polyline> => {
  const stretch = maxStretch(m)
  if (!(stretch > 0) || !Number.isFinite(stretch)) return []
  // A width of 0 asks for the thinnest line there is. Others keep to at least half a pixel, or
  // fine rules would fade away in a small picture
  const half = (style.width === 0 ? 1 / stretch : Math.max(style.width, 0.5 / stretch)) / 2
  const flat = flatten(path, [1, 0, 0, 1, 0, 0], stretch)
  const lines = style.dash.length === 0 ? flat : dashed(flat, style.dash, style.dashPhase)
  const out: Array<Polyline> = []
  const flips = m[0] * m[3] - m[1] * m[2] < 0

  const emit = (points: ReadonlyArray<number>) => {
    let area = 0
    const n = points.length
    for (let i = 0; i < n; i += 2) {
      const j = (i + 2) % n
      area += points[i]! * points[j + 1]! - points[j]! * points[i + 1]!
    }
    const backwards = (area < 0) !== flips
    const moved: Array<number> = []
    for (let k = 0; k < n; k += 2) {
      const i = backwards ? n - 2 - k : k
      moved.push(applyX(m, points[i]!, points[i + 1]!), applyY(m, points[i]!, points[i + 1]!))
    }
    out.push({ points: moved, closed: true })
  }
  const arcSteps = clamp(Math.ceil(Math.PI / Math.acos(Math.max(0, 1 - 0.1 / (half * stretch)))), 8, 128)
  const circle = (x: number, y: number) => {
    const points: Array<number> = []
    for (let i = 0; i < arcSteps; i++) {
      const angle = (i / arcSteps) * 2 * Math.PI
      points.push(x + Math.cos(angle) * half, y + Math.sin(angle) * half)
    }
    emit(points)
  }

  for (const raw of lines) {
    const { closed, points } = distinct(raw)
    const count = points.length / 2
    if (count === 1) {
      // A line without length shows its caps, except butt caps, which have none
      const x = points[0]!
      const y = points[1]!
      if (style.cap === 1) circle(x, y)
      else if (style.cap === 2) emit([x - half, y - half, x + half, y - half, x + half, y + half, x - half, y + half])
      continue
    }
    const segments = closed ? count : count - 1
    const dx: Array<number> = []
    const dy: Array<number> = []
    for (let i = 0; i < segments; i++) {
      const j = (i + 1) % count
      const x = points[j * 2]! - points[i * 2]!
      const y = points[j * 2 + 1]! - points[i * 2 + 1]!
      const length = Math.hypot(x, y)
      dx.push(x / length)
      dy.push(y / length)
    }
    for (let i = 0; i < segments; i++) {
      const j = (i + 1) % count
      const ux = dx[i]! * half
      const uy = dy[i]! * half
      let x0 = points[i * 2]!
      let y0 = points[i * 2 + 1]!
      let x1 = points[j * 2]!
      let y1 = points[j * 2 + 1]!
      if (!closed && style.cap === 2) {
        if (i === 0) {
          x0 -= ux
          y0 -= uy
        }
        if (i === segments - 1) {
          x1 += ux
          y1 += uy
        }
      }
      emit([x0 - uy, y0 + ux, x1 - uy, y1 + ux, x1 + uy, y1 - ux, x0 + uy, y0 - ux])
    }
    if (!closed && style.cap === 1) {
      circle(points[0]!, points[1]!)
      circle(points[count * 2 - 2]!, points[count * 2 - 1]!)
    }
    for (let i = closed ? 0 : 1; i < (closed ? count : count - 1); i++) {
      const before = (i + segments - 1) % segments
      const ax = dx[before]!
      const ay = dy[before]!
      const bx = dx[i]!
      const by = dy[i]!
      const cross = ax * by - ay * bx
      const dot = ax * bx + ay * by
      if (Math.abs(cross) < 1e-9 && dot > 0) continue
      const x = points[i * 2]!
      const y = points[i * 2 + 1]!
      if (style.join === 1) {
        // Curves are cut into short lines whose joins are too flat to need a circle
        if (dot < 0.999 || half * stretch > 20) circle(x, y)
        else emit([x, y, x - ay * half, y + ax * half, x - by * half, y + bx * half])
        if (dot >= 0.999) emit([x, y, x + ay * half, y - ax * half, x + by * half, y - bx * half])
        continue
      }
      // The outer side of the corner
      const side = cross > 0 ? -1 : 1
      const x0 = x - ay * half * side
      const y0 = y + ax * half * side
      const x1 = x - by * half * side
      const y1 = y + bx * half * side
      // miter length / width = 1 / sin(angle / 2), with cos(angle) = -dot
      const ratio = Math.sqrt(2 / Math.max(1e-12, 1 + dot))
      if (style.join === 0 && ratio <= style.miterLimit) {
        const reach = half * Math.tan(Math.acos(clamp(dot, -1, 1)) / 2)
        emit([x, y, x0, y0, x0 + ax * reach, y0 + ay * reach, x1, y1])
      } else emit([x, y, x0, y0, x1, y1])
    }
  }
  return out
}
