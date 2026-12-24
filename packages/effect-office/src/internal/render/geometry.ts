/**
 * Matrices and paths for drawing pages.
 *
 * @internal
 */

/** `[a, b, c, d, e, f]` as PDF writes them: x' = a x + c y + e, y' = b x + d y + f. */
export type Matrix = readonly [a: number, b: number, c: number, d: number, e: number, f: number]

export const identity: Matrix = [1, 0, 0, 1, 0, 0]

/** The matrix that applies `first`, then `then`. */
export const multiply = (first: Matrix, then: Matrix): Matrix => [
  first[0] * then[0] + first[1] * then[2],
  first[0] * then[1] + first[1] * then[3],
  first[2] * then[0] + first[3] * then[2],
  first[2] * then[1] + first[3] * then[3],
  first[4] * then[0] + first[5] * then[2] + then[4],
  first[4] * then[1] + first[5] * then[3] + then[5]
]

/** The matrix that undoes `m`, or `undefined` when it squashes everything onto a line. */
export const invert = (m: Matrix): Matrix | undefined => {
  const det = m[0] * m[3] - m[1] * m[2]
  if (!Number.isFinite(det) || Math.abs(det) < 1e-14) return undefined
  return [
    m[3] / det,
    -m[1] / det,
    -m[2] / det,
    m[0] / det,
    (m[2] * m[5] - m[3] * m[4]) / det,
    (m[1] * m[4] - m[0] * m[5]) / det
  ]
}

export const applyX = (m: Matrix, x: number, y: number): number => m[0] * x + m[2] * y + m[4]
export const applyY = (m: Matrix, x: number, y: number): number => m[1] * x + m[3] * y + m[5]

/** The most a matrix stretches a length in any direction. */
export const maxStretch = (m: Matrix): number => {
  const sum = m[0] * m[0] + m[1] * m[1] + m[2] * m[2] + m[3] * m[3]
  const det = m[0] * m[3] - m[1] * m[2]
  return Math.sqrt((sum + Math.sqrt(Math.max(0, sum * sum - 4 * det * det))) / 2)
}

/** A box in device pixels. The right and bottom edges are outside it. */
export interface Box {
  readonly x0: number
  readonly y0: number
  readonly x1: number
  readonly y1: number
}

export const intersectBoxes = (a: Box, b: Box): Box => {
  const x0 = Math.max(a.x0, b.x0)
  const y0 = Math.max(a.y0, b.y0)
  return { x0, y0, x1: clamp(Math.min(a.x1, b.x1), x0, Infinity), y1: clamp(Math.min(a.y1, b.y1), y0, Infinity) }
}

export const isEmptyBox = (box: Box): boolean => box.x1 <= box.x0 || box.y1 <= box.y0

/** The box around a rectangle once `m` has moved it. */
export const movedBox = (m: Matrix, x0: number, y0: number, x1: number, y1: number): Box => {
  // Each corner is the origin plus a part that depends on its x and one that depends on its y
  const [ax, bx, cx, dx] = [m[0] * x0, m[0] * x1, m[2] * y0, m[2] * y1]
  const [ay, by, cy, dy] = [m[1] * x0, m[1] * x1, m[3] * y0, m[3] * y1]
  return {
    x0: Math.min(ax, bx) + Math.min(cx, dx) + m[4],
    y0: Math.min(ay, by) + Math.min(cy, dy) + m[5],
    x1: Math.max(ax, bx) + Math.max(cx, dx) + m[4],
    y1: Math.max(ay, by) + Math.max(cy, dy) + m[5]
  }
}

/** The whole pixels that a rectangle touches once `m` has moved it. */
export const pixelBounds = (m: Matrix, x0: number, y0: number, x1: number, y1: number): Box => {
  const box = movedBox(m, x0, y0, x1, y1)
  return { x0: Math.floor(box.x0), y0: Math.floor(box.y0), x1: Math.ceil(box.x1), y1: Math.ceil(box.y1) }
}

export const moveTo = 0
export const lineTo = 1
export const cubicTo = 2
const close = 3

/** A path of lines and cubic curves, kept in flat lists since a page can have millions of points. */
export class Path {
  readonly commands: Array<number> = []
  readonly points: Array<number> = []
  private startX = 0
  private startY = 0
  x = 0
  y = 0

  get isEmpty(): boolean {
    return this.commands.length === 0
  }

  move(x: number, y: number): void {
    // Only the last of several moves in a row counts
    if (this.commands[this.commands.length - 1] === moveTo) {
      this.points.length -= 2
      this.commands.length -= 1
    }
    this.commands.push(moveTo)
    this.points.push(x, y)
    this.x = this.startX = x
    this.y = this.startY = y
  }

  private begin(): void {
    const last = this.commands[this.commands.length - 1]
    if (last === undefined || last === close) this.move(this.x, this.y)
  }

  line(x: number, y: number): void {
    this.begin()
    this.commands.push(lineTo)
    this.points.push(x, y)
    this.x = x
    this.y = y
  }

  cubic(x1: number, y1: number, x2: number, y2: number, x: number, y: number): void {
    this.begin()
    this.commands.push(cubicTo)
    this.points.push(x1, y1, x2, y2, x, y)
    this.x = x
    this.y = y
  }

  quadratic(qx: number, qy: number, x: number, y: number): void {
    const { x: x0, y: y0 } = this
    this.cubic(
      x0 + (qx - x0) * 2 / 3,
      y0 + (qy - y0) * 2 / 3,
      x + (qx - x) * 2 / 3,
      y + (qy - y) * 2 / 3,
      x,
      y
    )
  }

  close(): void {
    const last = this.commands[this.commands.length - 1]
    if (last === undefined || last === close) return
    this.commands.push(close)
    this.x = this.startX
    this.y = this.startY
  }

  rect(x: number, y: number, width: number, height: number): void {
    this.move(x, y)
    this.line(x + width, y)
    this.line(x + width, y + height)
    this.line(x, y + height)
    this.close()
  }

  private known: { readonly length: number; readonly box: Box } | undefined

  /** A box around all points, those that only bend curves too. */
  get bounds(): Box {
    if (this.known?.length === this.points.length) return this.known.box
    const box = { x0: Infinity, y0: Infinity, x1: -Infinity, y1: -Infinity }
    for (let i = 0; i < this.points.length; i += 2) {
      box.x0 = Math.min(box.x0, this.points[i]!)
      box.x1 = Math.max(box.x1, this.points[i]!)
      box.y0 = Math.min(box.y0, this.points[i + 1]!)
      box.y1 = Math.max(box.y1, this.points[i + 1]!)
    }
    this.known = { length: this.points.length, box }
    return box
  }

  /** Adds another path, moved by a matrix. */
  add(other: Path, m: Matrix): void {
    for (const command of other.commands) this.commands.push(command)
    for (let i = 0; i < other.points.length; i += 2) {
      const x = other.points[i]!
      const y = other.points[i + 1]!
      this.points.push(applyX(m, x, y), applyY(m, x, y))
    }
  }
}

/** A run of points joined by lines, as x and y in turn. */
export interface Polyline {
  readonly points: ReadonlyArray<number>
  readonly closed: boolean
}

/**
 * Turns a path into lines. `scale` is how many pixels one unit of the result covers, so
 * that curves are cut finely enough and no finer.
 */
export const flatten = (path: Path, m: Matrix, scale: number): ReadonlyArray<Polyline> => {
  const out: Array<Polyline> = []
  let points: Array<number> = []
  const finish = (closed: boolean) => {
    if (points.length > 0) out.push({ points, closed })
    points = []
  }
  let at = 0
  let x = 0
  let y = 0
  let startX = 0
  let startY = 0
  const next = (i: number): number => {
    const px = path.points[at + (i & ~1)]!
    const py = path.points[at + (i & ~1) + 1]!
    return (i & 1) === 0 ? applyX(m, px, py) : applyY(m, px, py)
  }
  for (const command of path.commands) {
    if (command === moveTo) {
      finish(false)
      x = startX = next(0)
      y = startY = next(1)
      points.push(x, y)
      at += 2
    } else if (command === lineTo) {
      if (points.length === 0) points.push(x, y)
      x = next(0)
      y = next(1)
      points.push(x, y)
      at += 2
    } else if (command === cubicTo) {
      if (points.length === 0) points.push(x, y)
      const x1 = next(0)
      const y1 = next(1)
      const x2 = next(2)
      const y2 = next(3)
      const x3 = next(4)
      const y3 = next(5)
      // The distance from the curve to its chords falls with the square of the steps
      const bend = Math.max(
        Math.hypot(x - 2 * x1 + x2, y - 2 * y1 + y2),
        Math.hypot(x1 - 2 * x2 + x3, y1 - 2 * y2 + y3)
      ) * scale
      const steps = Number.isFinite(bend) ? clamp(Math.ceil(Math.sqrt(bend * 0.75 / 0.1)), 1, 256) : 1
      for (let i = 1; i < steps; i++) {
        const t = i / steps
        const s = 1 - t
        const a = s * s * s
        const b = 3 * s * s * t
        const c = 3 * s * t * t
        const d = t * t * t
        points.push(a * x + b * x1 + c * x2 + d * x3, a * y + b * y1 + c * y2 + d * y3)
      }
      points.push(x3, y3)
      x = x3
      y = y3
      at += 6
    } else {
      finish(true)
      x = startX
      y = startY
    }
  }
  finish(false)
  return out
}

/** Keeps a value within bounds. The lower one wins where they cross, and for what is not a number. */
export const clamp = (value: number, low: number, high: number): number =>
  value > low ? value < high ? value : Math.max(low, high) : low
