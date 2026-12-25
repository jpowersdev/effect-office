/**
 * Lines around and along shapes: their width, dashes, corners, and the arrowheads at their ends.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { cubicTo, lineTo, moveTo, Path } from "../render/geometry.ts"
import { type Fill, paintWith } from "./fill.ts"
import { type Canvas, pathData, type Rect, rectAttributes, shown } from "./svgCanvas.ts"

export type EndKind = "triangle" | "stealth" | "diamond" | "oval" | "arrow"

/** An arrowhead. Its width and length are multiples of the line's width. */
export interface LineEnd {
  readonly kind: EndKind
  readonly width: number
  readonly length: number
}

export interface Line {
  readonly fill: Fill
  /** In points, as are all lengths here. */
  readonly width: number
  /** Dashes and gaps in turn, as multiples of the line's width. */
  readonly dashes: ReadonlyArray<number>
  readonly cap: "butt" | "round" | "square"
  readonly join: "round" | "bevel" | "miter"
  /** Whether the line is two thinner ones side by side. */
  readonly double: boolean
  readonly start?: LineEnd | undefined
  readonly end?: LineEnd | undefined
}

type Point = readonly [number, number]

/** The points of a line or curve after the one it starts at: one, or three. */
type Segment = ReadonlyArray<Point>

interface Subpath {
  readonly from: Point
  readonly segments: ReadonlyArray<Segment>
  readonly closed: boolean
}

const subpathsOf = ({ commands, points }: Path): ReadonlyArray<Subpath> => {
  const out: Array<{ from: Point; segments: Array<Segment>; closed: boolean }> = []
  let at = 0
  const next = (): Point => [points[at++]!, points[at++]!]
  for (const command of commands) {
    const last = out[out.length - 1]
    if (command === moveTo) out.push({ from: next(), segments: [], closed: false })
    else if (command === lineTo) last?.segments.push([next()])
    else if (command === cubicTo) last?.segments.push([next(), next(), next()])
    else if (last !== undefined) last.closed = true
  }
  return out
}

const pathOf = (subpaths: ReadonlyArray<Subpath>): Path => {
  const path = new Path()
  for (const { closed, from, segments } of subpaths) {
    path.move(...from)
    for (const [a, b, c] of segments) {
      if (b === undefined || c === undefined) path.line(...a!)
      else path.cubic(...a!, ...b, ...c)
    }
    if (closed) path.close()
  }
  return path
}

const between = (a: Point, b: Point, t: number): Point => [a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t]
const distance = (a: Point, b: Point): number => Math.hypot(b[0] - a[0], b[1] - a[1])

/** The first part of a curve, up to `t`. */
const firstPart = (from: Point, [a, b, c]: Segment, t: number): Segment => {
  const [p, q, r] = [between(from, a!, t), between(a!, b!, t), between(b!, c!, t)]
  const [s, u] = [between(p, q, t), between(q, r, t)]
  return [p, s, between(s, u, t)]
}

const reversed = ({ closed, from, segments }: Subpath): Subpath => {
  const starts = [from, ...Arr.map(segments, (segment) => segment[segment.length - 1]!)]
  return {
    from: starts[starts.length - 1]!,
    closed,
    segments: Arr.reverse(Arr.map(segments, (segment, i) => [...Arr.reverse(Arr.dropRight(segment, 1)), starts[i]!]))
  }
}

interface Trimmed {
  readonly subpath: Subpath
  /** Where the line ended, and the way it was going there. */
  readonly tip: Point
  readonly way: Point
}

/** Takes `length` off the end of a line, and says where an arrowhead there goes. */
const trimEnd = (subpath: Subpath, by: number, reach: number): Trimmed | undefined => {
  const segments = [...subpath.segments]
  const startOf = (i: number): Point => i === 0 ? subpath.from : segments[i - 1]![segments[i - 1]!.length - 1]!
  while (segments.length > 0 && distance(startOf(segments.length - 1), lastOf(segments)) < 1e-6) segments.pop()
  if (segments.length === 0) return undefined
  const tip = lastOf(segments)
  const cutAt = (length: number): { readonly segments: ReadonlyArray<Segment>; readonly at: Point } => {
    const kept = [...segments]
    // Segments that lie within the arrowhead go
    while (kept.length > 1 && distance(startOf(kept.length - 1), tip) <= length) kept.pop()
    const from = startOf(kept.length - 1)
    const last = kept.pop()!
    if (last.length === 1) {
      const whole = distance(from, last[0]!)
      const at = between(last[0]!, from, Math.min(1, length / Math.max(whole, 1e-9)))
      return { segments: [...kept, [at]], at }
    }
    let [low, high] = [0, 1]
    for (let i = 0; i < 30; i++) {
      const middle = (low + high) / 2
      if (distance(firstPart(from, last, middle)[2]!, tip) > length) low = middle
      else high = middle
    }
    const part = firstPart(from, last, low)
    return { segments: [...kept, part], at: part[2]! }
  }
  const back = cutAt(reach).at
  const whole = distance(back, tip)
  const way: Point = whole < 1e-9 ? [1, 0] : [(tip[0] - back[0]) / whole, (tip[1] - back[1]) / whole]
  return { subpath: { ...subpath, segments: by <= 0 ? segments : cutAt(by).segments }, tip, way }
}

const lastOf = (segments: ReadonlyArray<Segment>): Point => {
  const segment = segments[segments.length - 1]!
  return segment[segment.length - 1]!
}

/** How much of an arrowhead's length the line stops short of its tip. */
const shortBy: Readonly<Record<EndKind, number>> = { triangle: 0.9, stealth: 0.55, diamond: 0, oval: 0, arrow: 0 }

/** An arrowhead with its tip at `tip`, as the outline of a shape, or as a line for an open one. */
const headPath = (kind: EndKind, [x, y]: Point, [dx, dy]: Point, length: number, width: number): Path => {
  const path = new Path()
  // Along the line from the tip back, and to its side
  const at = (back: number, side: number): Point => [
    x - dx * back * length - dy * side * width / 2,
    y - dy * back * length + dx * side * width / 2
  ]
  switch (kind) {
    case "triangle":
      path.move(...at(0, 0))
      path.line(...at(1, 1))
      path.line(...at(1, -1))
      path.close()
      return path
    case "stealth":
      path.move(...at(0, 0))
      path.line(...at(1, 1))
      path.line(...at(0.6, 0))
      path.line(...at(1, -1))
      path.close()
      return path
    case "arrow":
      path.move(...at(1, 1))
      path.line(...at(0, 0))
      path.line(...at(1, -1))
      return path
    case "diamond":
      path.move(...at(-0.5, 0))
      path.line(...at(0, 1))
      path.line(...at(0.5, 0))
      path.line(...at(0, -1))
      path.close()
      return path
    case "oval": {
      const round = 0.5523
      path.move(...at(-0.5, 0))
      path.cubic(...at(-0.5, round), ...at(-0.5 * round, 1), ...at(0, 1))
      path.cubic(...at(0.5 * round, 1), ...at(0.5, round), ...at(0.5, 0))
      path.cubic(...at(0.5, -round), ...at(0.5 * round, -1), ...at(0, -1))
      path.cubic(...at(-0.5 * round, -1), ...at(-0.5, -round), ...at(-0.5, 0))
      path.close()
      return path
    }
  }
}

const strokeStyle = (line: Line, width: number): string =>
  `${width === 1 ? "" : ` stroke-width="${shown(width)}"`}${
    line.dashes.length === 0
      ? ""
      : ` stroke-dasharray="${
        Arr.join(
          Arr.map(line.dashes, (dash, i) => {
            // Round and square ends reach into the gaps, and PowerPoint's dashes have them inside
            const cap = line.cap === "butt" ? 0 : i % 2 === 0 ? -1 : 1
            return shown(Math.max(0.01, dash + cap) * width)
          }),
          " "
        )
      }"`
  }${line.cap === "butt" ? "" : ` stroke-linecap="${line.cap}"`}${
    line.join === "miter" ? ` stroke-miterlimit="8"` : ` stroke-linejoin="${line.join}"`
  }`

/** Draws a line along a path, `box` being what a gradient along it spreads over. */
export const strokeMarkup = (canvas: Canvas, path: Path, line: Line, box: Rect, turned: number): string => {
  if (path.isEmpty || line.fill._tag === "None" || line.width <= 0) return ""
  const paint = paintWith(canvas, "stroke", line.fill, box, turned)
  const heads: Array<string> = []
  let subpaths = subpathsOf(path)
  const size = Math.max(line.width, 2)
  const putHead = (end: LineEnd | undefined, atStart: boolean) => {
    const index = atStart ? 0 : subpaths.length - 1
    const subpath = subpaths[index]
    if (end === undefined || subpath === undefined || subpath.closed) return
    const [length, width] = [end.length * size, end.width * size]
    const trimmed = trimEnd(atStart ? reversed(subpath) : subpath, length * shortBy[end.kind], length)
    if (trimmed === undefined) return
    const own = atStart ? reversed(trimmed.subpath) : trimmed.subpath
    subpaths = Arr.map(subpaths, (other, i) => i === index ? own : other)
    const data = pathData(headPath(end.kind, trimmed.tip, trimmed.way, length, width))
    heads.push(
      end.kind === "arrow"
        ? `<path fill="none"${paint} stroke-width="${shown(line.width)}" stroke-linecap="round" d="${data}"/>`
        : `<path${paintWith(canvas, "fill", line.fill, box, turned)} d="${data}"/>`
    )
  }
  putHead(line.start, true)
  putHead(line.end, false)
  const data = pathData(pathOf(subpaths))
  const reach = line.width * 2
  const { x0, x1, y0, y1 } = path.bounds
  const mask = line.double
    ? ` mask="url(#${
      canvas.define(
        "mask",
        ` maskUnits="userSpaceOnUse"${
          rectAttributes({ x: x0 - reach, y: y0 - reach, width: x1 - x0 + reach * 2, height: y1 - y0 + reach * 2 })
        }`,
        `<path fill="none" stroke="#fff" stroke-width="${shown(line.width * 2)}" d="${data}"/>` +
          `<path fill="none" stroke="#000" stroke-width="${shown(line.width / 3)}" d="${data}"/>`
      )
    })"`
    : ""
  return `<path fill="none"${paint}${strokeStyle(line, line.width)}${mask} d="${data}"/>${Arr.join(heads, "")}`
}
