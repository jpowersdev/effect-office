/**
 * Vector paths for the PDF writer: SVG path data parsed into absolute moves, lines, cubic
 * curves and closes, which PDF draws directly. Quadratic curves and arcs become cubics.
 *
 * @internal
 */
import * as Num from "effect/Number"
import * as Str from "effect/String"
import { OfficeError, Unsupported } from "../OfficeError.ts"

export type Segment =
  | { readonly cmd: "M" | "L"; readonly x: number; readonly y: number }
  | {
    readonly cmd: "C"
    readonly x1: number
    readonly y1: number
    readonly x2: number
    readonly y2: number
    readonly x: number
    readonly y: number
  }
  | { readonly cmd: "Z" }

const pathError = (message: string) => OfficeError.make({ reason: Unsupported.make({ message }) })

const commands = "MmLlHhVvCcSsQqTtAaZz"

/** Reads SVG path data a character at a time, since arc flags may run into what follows. */
const scanner = (d: string) => {
  let at = 0
  const skip = () => {
    while (at < d.length && /[\s,]/.test(d[at]!)) at++
  }
  const number = /^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/
  return {
    done: () => {
      skip()
      return at >= d.length
    },
    command: (): string | undefined => {
      skip()
      const char = d[at]
      if (char !== undefined && Str.includes(char)(commands)) {
        at++
        return char
      }
      return undefined
    },
    hasNumber: (): boolean => {
      skip()
      return number.test(Str.slice(at, at + 32)(d))
    },
    number: (command: string): number => {
      skip()
      const match = number.exec(Str.slice(at)(d))
      if (match === null) {
        throw pathError(
          at >= d.length
            ? `SVG path command "${command}" is missing a number`
            : `Unexpected "${d[at]}" in SVG path data`
        )
      }
      at += match[0].length
      return Number(match[0])
    },
    flag: (command: string): boolean => {
      skip()
      const char = d[at]
      if (char === "0" || char === "1") {
        at++
        return char === "1"
      }
      throw pathError(`SVG path command "${command}" needs an arc flag of 0 or 1`)
    }
  }
}

/** Converts an SVG elliptical arc to cubic curves (SVG 1.1, appendix F.6). */
const arcToCubics = (
  x0: number,
  y0: number,
  rxIn: number,
  ryIn: number,
  angle: number,
  large: boolean,
  sweep: boolean,
  x: number,
  y: number
): ReadonlyArray<Segment> => {
  if (x0 === x && y0 === y) return []
  let rx = Math.abs(rxIn)
  let ry = Math.abs(ryIn)
  if (rx === 0 || ry === 0) return [{ cmd: "L", x, y }]
  const phi = (angle * Math.PI) / 180
  const cos = Math.cos(phi)
  const sin = Math.sin(phi)
  const dx = (x0 - x) / 2
  const dy = (y0 - y) / 2
  const x1p = cos * dx + sin * dy
  const y1p = -sin * dx + cos * dy
  const lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry)
  if (lambda > 1) {
    rx *= Math.sqrt(lambda)
    ry *= Math.sqrt(lambda)
  }
  const numerator = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p
  const denominator = rx * rx * y1p * y1p + ry * ry * x1p * x1p
  const coefficient = (large === sweep ? -1 : 1) * Math.sqrt(Math.max(0, numerator / denominator))
  const cxp = (coefficient * rx * y1p) / ry
  const cyp = (-coefficient * ry * x1p) / rx
  const cx = cos * cxp - sin * cyp + (x0 + x) / 2
  const cy = sin * cxp + cos * cyp + (y0 + y) / 2
  const vectorAngle = (ux: number, uy: number, vx: number, vy: number) => {
    const sign = ux * vy - uy * vx < 0 ? -1 : 1
    const dot = (ux * vx + uy * vy) / (Math.hypot(ux, uy) * Math.hypot(vx, vy))
    return sign * Math.acos(Num.clamp(dot, { minimum: -1, maximum: 1 }))
  }
  const theta1 = vectorAngle(1, 0, (x1p - cxp) / rx, (y1p - cyp) / ry)
  let delta = vectorAngle((x1p - cxp) / rx, (y1p - cyp) / ry, (-x1p - cxp) / rx, (-y1p - cyp) / ry)
  if (!sweep && delta > 0) delta -= 2 * Math.PI
  if (sweep && delta < 0) delta += 2 * Math.PI
  const parts = Math.ceil(Math.abs(delta) / (Math.PI / 2) - 1e-9)
  const step = delta / parts
  const k = (4 / 3) * Math.tan(step / 4)
  const point = (t: number): readonly [number, number] => {
    const px = rx * Math.cos(t)
    const py = ry * Math.sin(t)
    return [cos * px - sin * py + cx, sin * px + cos * py + cy]
  }
  const derivative = (t: number): readonly [number, number] => {
    const px = -rx * Math.sin(t)
    const py = ry * Math.cos(t)
    return [cos * px - sin * py, sin * px + cos * py]
  }
  const out: Array<Segment> = []
  for (let i = 0; i < parts; i++) {
    const t1 = theta1 + i * step
    const t2 = t1 + step
    const [ax, ay] = point(t1)
    const [bx, by] = i === parts - 1 ? [x, y] : point(t2)
    const [d1x, d1y] = derivative(t1)
    const [d2x, d2y] = derivative(t2)
    out.push({ cmd: "C", x1: ax + k * d1x, y1: ay + k * d1y, x2: bx - k * d2x, y2: by - k * d2y, x: bx, y: by })
  }
  return out
}

/** Parses SVG path data into absolute segments. */
export const parseSvgPath = (d: string): ReadonlyArray<Segment> => {
  const scan = scanner(d)
  const out: Array<Segment> = []
  let x = 0
  let y = 0
  let startX = 0
  let startY = 0
  // The last control point, for S and T
  let lastCubic: readonly [number, number] | undefined
  let lastQuad: readonly [number, number] | undefined
  let command: string | undefined
  while (!scan.done()) {
    const explicit = scan.command()
    if (explicit !== undefined) {
      command = explicit
    } else if (command === undefined || !scan.hasNumber()) {
      throw pathError(
        command === undefined ? "SVG path data must start with a command" : "Unexpected text in SVG path data"
      )
    } else if (command === "Z" || command === "z") {
      throw pathError("SVG path data has numbers after Z")
    } else if (command === "M") {
      command = "L"
    } else if (command === "m") {
      command = "l"
    }
    const current = command
    const upper = Str.toUpperCase(current)
    const relative = current !== upper
    const ox = relative ? x : 0
    const oy = relative ? y : 0
    const next = () => scan.number(current)
    let cubic: readonly [number, number] | undefined
    let quad: readonly [number, number] | undefined
    switch (upper) {
      case "M": {
        x = ox + next()
        y = oy + next()
        startX = x
        startY = y
        out.push({ cmd: "M", x, y })
        break
      }
      case "L": {
        x = ox + next()
        y = oy + next()
        out.push({ cmd: "L", x, y })
        break
      }
      case "H": {
        x = ox + next()
        out.push({ cmd: "L", x, y })
        break
      }
      case "V": {
        y = oy + next()
        out.push({ cmd: "L", x, y })
        break
      }
      case "C": {
        const x1 = ox + next()
        const y1 = oy + next()
        const x2 = ox + next()
        const y2 = oy + next()
        x = ox + next()
        y = oy + next()
        out.push({ cmd: "C", x1, y1, x2, y2, x, y })
        cubic = [x2, y2]
        break
      }
      case "S": {
        const x1 = lastCubic === undefined ? x : 2 * x - lastCubic[0]
        const y1 = lastCubic === undefined ? y : 2 * y - lastCubic[1]
        const x2 = ox + next()
        const y2 = oy + next()
        x = ox + next()
        y = oy + next()
        out.push({ cmd: "C", x1, y1, x2, y2, x, y })
        cubic = [x2, y2]
        break
      }
      case "Q":
      case "T": {
        const qx = upper === "Q" ? ox + next() : lastQuad === undefined ? x : 2 * x - lastQuad[0]
        const qy = upper === "Q" ? oy + next() : lastQuad === undefined ? y : 2 * y - lastQuad[1]
        const ex = ox + next()
        const ey = oy + next()
        out.push(quadratic(x, y, qx, qy, ex, ey))
        x = ex
        y = ey
        quad = [qx, qy]
        break
      }
      case "A": {
        const rx = next()
        const ry = next()
        const angle = next()
        const large = scan.flag(current)
        const sweep = scan.flag(current)
        const ex = ox + next()
        const ey = oy + next()
        out.push(...arcToCubics(x, y, rx, ry, angle, large, sweep, ex, ey))
        x = ex
        y = ey
        break
      }
      default: {
        out.push({ cmd: "Z" })
        x = startX
        y = startY
      }
    }
    lastCubic = cubic
    lastQuad = quad
  }
  return out
}

/** A quadratic curve from (x0, y0) as the cubic that draws the same curve. */
export const quadratic = (x0: number, y0: number, qx: number, qy: number, x: number, y: number): Segment => ({
  cmd: "C",
  x1: x0 + (2 / 3) * (qx - x0),
  y1: y0 + (2 / 3) * (qy - y0),
  x2: x + (2 / 3) * (qx - x),
  y2: y + (2 / 3) * (qy - y),
  x,
  y
})
