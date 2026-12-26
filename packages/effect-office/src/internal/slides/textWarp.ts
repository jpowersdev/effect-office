/**
 * OOXML preset WordArt text warps (`a:prstTxWarp`), transforming glyph outline paths into curved,
 * arched, waved, inflated, slanted or circular envelopes.
 *
 * @internal
 */
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import { cubicTo, lineTo, moveTo, Path } from "../render/geometry.ts"
import { child, childrenNamed } from "../xml.ts"
import type { Rect } from "./svgCanvas.ts"

export interface TextWarp {
  readonly preset: string
  readonly adjustments: Readonly<Record<string, number>>
}

const knownPresets = new Set([
  "textNoShape",
  "textPlain",
  "textStop",
  "textTriangle",
  "textTriangleInverted",
  "textChevron",
  "textChevronInverted",
  "textRingInside",
  "textRingOutside",
  "textArchUp",
  "textArchDown",
  "textCircle",
  "textButton",
  "textArchUpPour",
  "textArchDownPour",
  "textCirclePour",
  "textButtonPour",
  "textCurveUp",
  "textCurveDown",
  "textCanUp",
  "textCanDown",
  "textWave1",
  "textWave2",
  "textDoubleWave1",
  "textWave4",
  "textInflate",
  "textDeflate",
  "textInflateBottom",
  "textDeflateBottom",
  "textInflateTop",
  "textDeflateTop",
  "textDeflateInflate",
  "textDeflateInflateDeflate",
  "textFadeRight",
  "textFadeLeft",
  "textFadeUp",
  "textFadeDown",
  "textSlantUp",
  "textSlantDown",
  "textCascadeUp",
  "textCascadeDown"
])

export const isKnownWarp = (preset: string): boolean => knownPresets.has(preset)

/** Reads a `TextWarp` from an `<a:prstTxWarp>` element, if it actually bends the text. */
export const readTextWarp = (element: Xml.Element | undefined): TextWarp | undefined => {
  if (element === undefined) return undefined
  const preset = element.attributes.prst ?? "textNoShape"
  if (preset === "textNoShape" || preset === "textPlain") return undefined
  const adjustments: Record<string, number> = {}
  const list = child(element, "a:avLst")
  if (list !== undefined) {
    for (const gd of childrenNamed(list, "a:gd")) {
      const name = gd.attributes.name
      const fmla = gd.attributes.fmla
      if (name === undefined || fmla === undefined) continue
      const match = /^val\s+(-?\d+(?:\.\d+)?)$/.exec(fmla)
      if (match !== null) {
        const val = Number(match[1])
        if (Number.isFinite(val)) adjustments[name] = val
      }
    }
  }
  return { preset, adjustments }
}

type Point = readonly [number, number]
export type WarpMap = (x: number, y: number) => Point

const adjShare = (warp: TextWarp, name: string, fallback: number, min = 0, max = 1): number => {
  const raw = warp.adjustments[name]
  if (raw === undefined) return fallback
  return Num.clamp(raw / 100_000, { minimum: min, maximum: max })
}

const adjDeg = (warp: TextWarp, name: string, fallbackDeg: number): number => {
  const raw = warp.adjustments[name]
  return raw === undefined ? fallbackDeg : raw / 60_000
}

/**
 * Evaluates a preset text warp mapping normalized `(u, v) in [0, 1] x [0, 1]` to normalized
 * `(x, y) in [0, 1] x [0, 1]` inside the shape's text room.
 */
const evaluateUnit = (warp: TextWarp, u: number, v: number, textRatio: number): Point => {
  const { preset } = warp
  const lerp = (a: number, b: number, t: number) => a + (b - a) * t
  const envelope = (yTop: number, yBot: number, xOut = u): Point => [xOut, lerp(yTop, yBot, v)]

  switch (preset) {
    case "textStop": {
      const a = adjShare(warp, "adj", 0.25, 0, 0.5)
      const edge = u < a ? (a - u) / Math.max(a, 1e-6) * a : u > 1 - a ? (u - (1 - a)) / Math.max(a, 1e-6) * a : 0
      return envelope(edge, 1 - edge)
    }
    case "textTriangle": {
      const a = adjShare(warp, "adj", 0.5, 0.05, 0.95)
      const top = u <= a ? 1 - u / a : (u - a) / (1 - a)
      return envelope(top * 0.85, 1)
    }
    case "textTriangleInverted": {
      const a = adjShare(warp, "adj", 0.5, 0.05, 0.95)
      const bot = u <= a ? u / a : 1 - (u - a) / (1 - a)
      return envelope(0, 0.15 + bot * 0.85)
    }
    case "textChevron": {
      const a = adjShare(warp, "adj", 0.25, 0, 0.5)
      const shift = a * Math.abs(2 * u - 1)
      return envelope(shift, 1 - a + shift)
    }
    case "textChevronInverted": {
      const a = adjShare(warp, "adj", 0.25, 0, 0.5)
      const shift = a * (1 - Math.abs(2 * u - 1))
      return envelope(shift, 1 - a + shift)
    }
    case "textRingInside": {
      const a = adjShare(warp, "adj", 0.5, 0.1, 0.9)
      const s = Math.sin(Math.PI * u)
      return envelope(a * 0.4 * s, 1 - a * 0.4 * (1 - s))
    }
    case "textRingOutside": {
      const a = adjShare(warp, "adj", 0.5, 0.1, 0.9)
      const s = Math.sin(Math.PI * u)
      return envelope(a * 0.4 * (1 - s), 1 - a * 0.4 * s)
    }
    case "textFadeRight": {
      const a = adjShare(warp, "adj", 0.33, 0, 0.5)
      return envelope(a * u, 1 - a * u)
    }
    case "textFadeLeft": {
      const a = adjShare(warp, "adj", 0.33, 0, 0.5)
      return envelope(a * (1 - u), 1 - a * (1 - u))
    }
    case "textFadeUp": {
      const a = adjShare(warp, "adj", 0.33, 0, 0.5)
      const x = lerp(a * (1 - v), 1 - a * (1 - v), u)
      return [x, v]
    }
    case "textFadeDown": {
      const a = adjShare(warp, "adj", 0.33, 0, 0.5)
      const x = lerp(a * v, 1 - a * v, u)
      return [x, v]
    }
    case "textSlantUp": {
      const a = adjShare(warp, "adj", 0.55, 0, 1)
      const dy = (1 - a) * (1 - u)
      return envelope(dy, dy + a)
    }
    case "textSlantDown": {
      const a = adjShare(warp, "adj", 0.55, 0, 1)
      const dy = (1 - a) * u
      return envelope(dy, dy + a)
    }
    case "textCascadeUp": {
      const a = adjShare(warp, "adj", 0.44, 0, 0.9)
      return envelope((1 - a) * (1 - u), 1 - (1 - a) * u * 0.4)
    }
    case "textCascadeDown": {
      const a = adjShare(warp, "adj", 0.44, 0, 0.9)
      return envelope((1 - a) * u, 1 - (1 - a) * (1 - u) * 0.4)
    }
    case "textCurveUp": {
      const a = adjShare(warp, "adj", 0.46, 0, 0.9)
      const curve = (1 - u) * (1 - u)
      return envelope(a * curve, 1 - (1 - a) * 0.35 * (1 - curve))
    }
    case "textCurveDown": {
      const a = adjShare(warp, "adj", 0.46, 0, 0.9)
      const curve = u * u
      return envelope(a * curve, 1 - (1 - a) * 0.35 * (1 - curve))
    }
    case "textCanUp": {
      const a = adjShare(warp, "adj", 0.25, 0, 0.5)
      const dip = a * Math.sin(Math.PI * u)
      return envelope(a - dip, 1 - dip)
    }
    case "textCanDown": {
      const a = adjShare(warp, "adj", 0.25, 0, 0.5)
      const dip = a * Math.sin(Math.PI * u)
      return envelope(dip, 1 - a + dip)
    }
    case "textInflate": {
      const a = adjShare(warp, "adj", 0.1875, 0, 0.45)
      const pinch = a * (1 - Math.sin(Math.PI * u))
      return envelope(pinch, 1 - pinch)
    }
    case "textDeflate": {
      const a = adjShare(warp, "adj", 0.1875, 0, 0.45)
      const pinch = a * Math.sin(Math.PI * u)
      return envelope(pinch, 1 - pinch)
    }
    case "textInflateBottom": {
      const a = adjShare(warp, "adj", 0.375, 0, 0.8)
      return envelope(0, 1 - a * (1 - Math.sin(Math.PI * u)))
    }
    case "textDeflateBottom": {
      const a = adjShare(warp, "adj", 0.375, 0, 0.8)
      return envelope(0, 1 - a * Math.sin(Math.PI * u))
    }
    case "textInflateTop": {
      const a = adjShare(warp, "adj", 0.375, 0, 0.8)
      return envelope(a * (1 - Math.sin(Math.PI * u)), 1)
    }
    case "textDeflateTop": {
      const a = adjShare(warp, "adj", 0.375, 0, 0.8)
      return envelope(a * Math.sin(Math.PI * u), 1)
    }
    case "textDeflateInflate": {
      const a = adjShare(warp, "adj", 0.3, 0, 0.45)
      const s = Math.sin(Math.PI * u)
      return envelope(a * s, 1 - a * (1 - s))
    }
    case "textDeflateInflateDeflate": {
      const a = adjShare(warp, "adj", 0.25, 0, 0.4)
      const s = Math.sin(Math.PI * u)
      return envelope(a * s, 1 - a * s)
    }
    case "textWave1": {
      const a = adjShare(warp, "adj1", 0.125, 0, 0.35)
      const shift = adjShare(warp, "adj2", 0, -0.4, 0.4)
      const wave = a * Math.sin(2 * Math.PI * u)
      return envelope(a + wave, 1 - a + wave, Num.clamp(u + shift * (v - 0.5), { minimum: 0, maximum: 1 }))
    }
    case "textWave2": {
      const a = adjShare(warp, "adj1", 0.125, 0, 0.35)
      const shift = adjShare(warp, "adj2", 0, -0.4, 0.4)
      const wave = -a * Math.sin(2 * Math.PI * u)
      return envelope(a + wave, 1 - a + wave, Num.clamp(u + shift * (v - 0.5), { minimum: 0, maximum: 1 }))
    }
    case "textDoubleWave1": {
      const a = adjShare(warp, "adj1", 0.125, 0, 0.35)
      const shift = adjShare(warp, "adj2", 0, -0.4, 0.4)
      const wave = a * Math.sin(4 * Math.PI * u)
      return envelope(a + wave, 1 - a + wave, Num.clamp(u + shift * (v - 0.5), { minimum: 0, maximum: 1 }))
    }
    case "textWave4": {
      const a = adjShare(warp, "adj1", 0.125, 0, 0.35)
      const shift = adjShare(warp, "adj2", 0, -0.4, 0.4)
      const wave = -a * Math.sin(4 * Math.PI * u)
      return envelope(a + wave, 1 - a + wave, Num.clamp(u + shift * (v - 0.5), { minimum: 0, maximum: 1 }))
    }
    case "textArchUp":
    case "textArchUpPour": {
      const startDeg = warp.adjustments.adj !== undefined
        ? adjDeg(warp, "adj", 180)
        : adjDeg(warp, "adj1", 180)
      const normStart = ((startDeg % 360) + 360) % 360
      // Symmetric around top (270 deg): sweep clockwise from startDeg to (540 - startDeg)
      const endDeg = normStart <= 270 ? 540 - normStart : 540 - normStart + 360
      const sweep = ((endDeg - normStart) % 360) || 360
      const deg = normStart + sweep * u
      const rad = deg * Math.PI / 180
      const thick = preset === "textArchUpPour"
        ? adjShare(warp, "adj2", 0.5, 0.15, 0.9)
        : Num.clamp(textRatio * 1.4, { minimum: 0.35, maximum: 0.85 })
      const r = lerp(0.5, 0.5 * (1 - thick), v)
      return [0.5 + r * Math.cos(rad), 0.5 + r * Math.sin(rad)]
    }
    case "textArchDown":
    case "textArchDownPour": {
      const endDeg = warp.adjustments.adj !== undefined
        ? adjDeg(warp, "adj", 0)
        : adjDeg(warp, "adj1", 0)
      const normEnd = ((endDeg % 360) + 360) % 360
      // Symmetric around bottom (90 deg): sweep counter-clockwise from (180 - endDeg) through 90 to endDeg
      const startDeg = ((180 - normEnd) % 360 + 360) % 360
      let sweep = startDeg - normEnd
      if (sweep <= 0) sweep += 360
      const deg = startDeg - sweep * u
      const rad = deg * Math.PI / 180
      const thick = preset === "textArchDownPour"
        ? adjShare(warp, "adj2", 0.5, 0.15, 0.9)
        : Num.clamp(textRatio * 1.4, { minimum: 0.35, maximum: 0.85 })
      const r = lerp(0.5 * (1 - thick), 0.5, v)
      return [0.5 + r * Math.cos(rad), 0.5 + r * Math.sin(rad)]
    }
    case "textCircle":
    case "textCirclePour": {
      const startDeg = warp.adjustments.adj !== undefined
        ? adjDeg(warp, "adj", -180)
        : adjDeg(warp, "adj1", -180)
      const deg = startDeg + 360 * u
      const rad = deg * Math.PI / 180
      const thick = preset === "textCirclePour"
        ? adjShare(warp, "adj2", 0.5, 0.15, 0.9)
        : Num.clamp(textRatio * 1.2, { minimum: 0.35, maximum: 0.8 })
      const r = lerp(0.5, 0.5 * (1 - thick), v)
      return [0.5 + r * Math.cos(rad), 0.5 + r * Math.sin(rad)]
    }
    case "textButton":
    case "textButtonPour": {
      const deg = 180 + 180 * u
      const rad = deg * Math.PI / 180
      const thick = preset === "textButtonPour"
        ? adjShare(warp, "adj2", 0.45, 0.15, 0.9)
        : Num.clamp(textRatio * 1.2, { minimum: 0.35, maximum: 0.8 })
      const r = lerp(0.5, 0.5 * (1 - thick), v)
      return [0.5 + r * Math.cos(rad), 0.5 + r * Math.sin(rad)]
    }
    default:
      return [u, v]
  }
}

/** Builds a point-warping function from laid-out text bounds into `room`. */
export const makeWarpMap = (warp: TextWarp, source: Rect, room: Rect): WarpMap => {
  const sw = Math.max(1, source.width)
  const sh = Math.max(1, source.height)
  const rw = Math.max(1, room.width)
  const rh = Math.max(1, room.height)
  const textRatio = sh / rh
  return (x, y) => {
    const u = (x - source.x) / sw
    const v = (y - source.y) / sh
    const [nu, nv] = evaluateUnit(warp, u, v, textRatio)
    return [nu * rw, nv * rh]
  }
}

/** Warps every command of a `Path` through `map`, subdividing long lines so curves bend smoothly. */
export const warpPath = (path: Path, map: WarpMap): Path => {
  const out = new Path()
  const { commands, points } = path
  let at = 0
  let curX = 0
  let curY = 0
  let startX = 0
  let startY = 0

  const emitAdaptive = (
    evalPt: (t: number) => readonly [number, number],
    t0: number,
    p0x: number,
    p0y: number,
    t1: number,
    p1x: number,
    p1y: number,
    depth: number,
    emitEnd: boolean
  ) => {
    if (depth >= 12) {
      if (emitEnd) out.line(p1x, p1y)
      return
    }
    const tm = (t0 + t1) * 0.5
    const [pmx, pmy] = evalPt(tm)
    let flat = Math.hypot(pmx - (p0x + p1x) * 0.5, pmy - (p0y + p1y) * 0.5) <= 0.15
    if (flat && depth < 3) {
      const probes = depth === 0 ? [0.125, 0.25, 0.375, 0.625, 0.75, 0.875] : [0.25, 0.75]
      for (const f of probes) {
        const [qx, qy] = evalPt(t0 + (t1 - t0) * f)
        if (Math.hypot(qx - (p0x + (p1x - p0x) * f), qy - (p0y + (p1y - p0y) * f)) > 0.15) {
          flat = false
          break
        }
      }
    }
    if (flat) {
      if (emitEnd) out.line(p1x, p1y)
    } else {
      emitAdaptive(evalPt, t0, p0x, p0y, tm, pmx, pmy, depth + 1, true)
      emitAdaptive(evalPt, tm, pmx, pmy, t1, p1x, p1y, depth + 1, emitEnd)
    }
  }

  for (const cmd of commands) {
    if (cmd === moveTo) {
      curX = points[at++]!
      curY = points[at++]!
      startX = curX
      startY = curY
      const [nx, ny] = map(curX, curY)
      out.move(nx, ny)
    } else if (cmd === lineTo) {
      const tx = points[at++]!
      const ty = points[at++]!
      const [p0x, p0y] = map(curX, curY)
      const [p1x, p1y] = map(tx, ty)
      const sx = curX
      const sy = curY
      emitAdaptive((t) => map(sx + (tx - sx) * t, sy + (ty - sy) * t), 0, p0x, p0y, 1, p1x, p1y, 0, true)
      curX = tx
      curY = ty
    } else if (cmd === cubicTo) {
      const x1 = points[at++]!
      const y1 = points[at++]!
      const x2 = points[at++]!
      const y2 = points[at++]!
      const x3 = points[at++]!
      const y3 = points[at++]!
      const sx = curX
      const sy = curY
      const [nx0, ny0] = map(sx, sy)
      const [nx1, ny1] = map(x1, y1)
      const [nx2, ny2] = map(x2, y2)
      const [nx3, ny3] = map(x3, y3)
      const evalCubic = (p0: number, p1: number, p2: number, p3: number, t: number): number => {
        const u = 1 - t
        return u * u * u * p0 + 3 * u * u * t * p1 + 3 * u * t * t * p2 + t * t * t * p3
      }
      let needsSubdiv = false
      for (const t of [0.125, 0.25, 0.375, 0.5, 0.625, 0.75, 0.875]) {
        const [wx, wy] = map(evalCubic(sx, x1, x2, x3, t), evalCubic(sy, y1, y2, y3, t))
        const cx = evalCubic(nx0, nx1, nx2, nx3, t)
        const cy = evalCubic(ny0, ny1, ny2, ny3, t)
        if (Math.hypot(wx - cx, wy - cy) > 0.15) {
          needsSubdiv = true
          break
        }
      }
      if (needsSubdiv) {
        emitAdaptive(
          (t) => map(evalCubic(sx, x1, x2, x3, t), evalCubic(sy, y1, y2, y3, t)),
          0,
          nx0,
          ny0,
          1,
          nx3,
          ny3,
          0,
          true
        )
      } else {
        out.cubic(nx1, ny1, nx2, ny2, nx3, ny3)
      }
      curX = x3
      curY = y3
    } else {
      if (curX !== startX || curY !== startY) {
        const [p0x, p0y] = map(curX, curY)
        const [p1x, p1y] = map(startX, startY)
        const sx = curX
        const sy = curY
        const ex = startX
        const ey = startY
        emitAdaptive((t) => map(sx + (ex - sx) * t, sy + (ey - sy) * t), 0, p0x, p0y, 1, p1x, p1y, 0, false)
      }
      out.close()
      curX = startX
      curY = startY
    }
  }
  return out
}
