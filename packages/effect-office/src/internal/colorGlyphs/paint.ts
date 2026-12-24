/**
 * What a glyph in color is made of, whichever table of the font it comes from: areas filled with
 * colors and gradients, pictures, and groups of these. Lengths are in font units, to the right
 * and up.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import { type Box, identity, type Matrix, movedBox, multiply, Path } from "../render/geometry.ts"

/** A color from 0 to 255 for each part, and how opaque it is from 0 to 1. */
export interface Color {
  readonly red: number
  readonly green: number
  readonly blue: number
  readonly alpha: number
}

export interface Stop {
  readonly offset: number
  readonly color: Color
}

/** What a gradient does past its ends. */
export type Extend = "pad" | "repeat" | "reflect"

interface GradientFields {
  readonly stops: ReadonlyArray<Stop>
  readonly extend: Extend
  /** From the units of the gradient to those of the glyph. */
  readonly matrix: Matrix
}

export interface LinearGradient extends GradientFields {
  readonly _tag: "Linear"
  readonly from: readonly [x: number, y: number]
  readonly to: readonly [x: number, y: number]
}

export interface RadialGradient extends GradientFields {
  readonly _tag: "Radial"
  readonly from: readonly [x: number, y: number, radius: number]
  readonly to: readonly [x: number, y: number, radius: number]
}

/** Goes around a point, against the clock from the right, between two angles in turns. */
export interface SweepGradient extends GradientFields {
  readonly _tag: "Sweep"
  readonly center: readonly [x: number, y: number]
  readonly from: number
  readonly to: number
}

export type Gradient = LinearGradient | RadialGradient | SweepGradient

export type Brush = { readonly _tag: "Solid"; readonly color: Color } | Gradient

/** How a group is mixed with what is under it, by the names that CSS has for it. */
export type Blend =
  | "normal"
  | "screen"
  | "overlay"
  | "darken"
  | "lighten"
  | "color-dodge"
  | "color-burn"
  | "hard-light"
  | "soft-light"
  | "difference"
  | "exclusion"
  | "multiply"
  | "hue"
  | "saturation"
  | "color"
  | "luminosity"

export interface Fill {
  readonly _tag: "Fill"
  readonly path: Path
  readonly evenOdd: boolean
  readonly brush: Brush
}

export interface Picture {
  readonly _tag: "Picture"
  /** A PNG or JPEG file. */
  readonly bytes: Uint8Array
  /** Where the picture goes, from a square of 1 by 1 whose top is up. */
  readonly matrix: Matrix
}

export interface Group {
  readonly _tag: "Group"
  readonly children: ReadonlyArray<Paint>
  readonly opacity: number
  readonly blend: Blend
  readonly clip: { readonly path: Path; readonly evenOdd: boolean } | undefined
  /** A picture that is white where the group shows, and black where it does not. */
  readonly mask: ReadonlyArray<Paint> | undefined
}

export type Paint = Fill | Picture | Group

export const solid = (color: Color): Brush => ({ _tag: "Solid", color })

export const group = (
  children: ReadonlyArray<Paint>,
  options: Partial<Omit<Group, "_tag" | "children">> = {}
): Group => ({
  _tag: "Group",
  children,
  opacity: 1,
  blend: "normal",
  clip: undefined,
  mask: undefined,
  ...options
})

/** Whether parts of a group are mixed with each other, but not with what is under the group. */
export const mixesWithin = ({ children }: Group): boolean =>
  Arr.some(children, (child) => child._tag === "Group" && (child.blend !== "normal" || mixesWithin(child)))

export const moved = (path: Path, matrix: Matrix): Path => {
  if (matrix === identity) return path
  const out = new Path()
  out.add(path, matrix)
  return out
}

/** Paint `by` times as large. */
export const scaled = (paints: ReadonlyArray<Paint>, by: number): ReadonlyArray<Paint> => {
  if (by === 1) return paints
  const matrix: Matrix = [by, 0, 0, by, 0, 0]
  const all = (paint: ReadonlyArray<Paint>): ReadonlyArray<Paint> => Arr.map(paint, one)
  const one = (paint: Paint): Paint => {
    if (paint._tag === "Picture") return { ...paint, matrix: multiply(paint.matrix, matrix) }
    if (paint._tag === "Fill") {
      const { brush, path } = paint
      return {
        ...paint,
        path: moved(path, matrix),
        brush: brush._tag === "Solid" ? brush : { ...brush, matrix: multiply(brush.matrix, matrix) }
      }
    }
    const { children, clip, mask } = paint
    return {
      ...paint,
      children: all(children),
      clip: clip === undefined ? undefined : { ...clip, path: moved(clip.path, matrix) },
      mask: mask === undefined ? undefined : all(mask)
    }
  }
  return all(paints)
}

export const boxPath = ({ x0, x1, y0, y1 }: Box): Path => {
  const path = new Path()
  path.rect(x0, y0, x1 - x0, y1 - y0)
  return path
}

/** The box around some boxes. */
export const around = (boxes: ReadonlyArray<Box>): Box | undefined =>
  !Arr.isReadonlyArrayNonEmpty(boxes) ? undefined : Arr.reduce(boxes, boxes[0], (a, b) => ({
    x0: Math.min(a.x0, b.x0),
    y0: Math.min(a.y0, b.y0),
    x1: Math.max(a.x1, b.x1),
    y1: Math.max(a.y1, b.y1)
  }))

const overlap = (a: Box, b: Box): Box | undefined => {
  const box = {
    x0: Math.max(a.x0, b.x0),
    y0: Math.max(a.y0, b.y0),
    x1: Math.min(a.x1, b.x1),
    y1: Math.min(a.y1, b.y1)
  }
  return box.x0 < box.x1 && box.y0 < box.y1 ? box : undefined
}

/** The box around what is painted, or `undefined` when nothing is. */
export const boundsOf = (paints: ReadonlyArray<Paint>): Box | undefined =>
  around(Arr.flatMap(paints, (paint): ReadonlyArray<Box> => {
    if (paint._tag === "Fill") return paint.path.isEmpty ? [] : [paint.path.bounds]
    if (paint._tag === "Picture") return [movedBox(paint.matrix, 0, 0, 1, 1)]
    const inner = boundsOf(paint.children)
    if (inner === undefined) return []
    if (paint.clip === undefined) return [inner]
    const cut = paint.clip.path.isEmpty ? undefined : overlap(inner, paint.clip.path.bounds)
    return cut === undefined ? [] : [cut]
  }))

const recolored = (brush: Brush, value: number): Brush => {
  const change = ({ alpha }: Color): Color => ({ red: value, green: value, blue: value, alpha })
  return brush._tag === "Solid"
    ? solid(change(brush.color))
    : { ...brush, stops: Arr.map(brush.stops, ({ color, offset }) => ({ offset, color: change(color) })) }
}

/** The same shapes in one shade of gray, as see-through as they are, to make a mask of. */
export const inGray = (paint: Paint, value: number): Paint =>
  paint._tag === "Fill"
    ? { ...paint, brush: recolored(paint.brush, value) }
    : paint._tag === "Group"
    ? { ...paint, blend: "normal", children: Arr.map(paint.children, (child) => inGray(child, value)) }
    : paint

export const white: Color = { red: 255, green: 255, blue: 255, alpha: 1 }

/** The mask that shows a group where other paint is. */
export const where = (paint: Paint): ReadonlyArray<Paint> => [inGray(paint, 255)]

/** The mask that shows a group where other paint is not. */
export const whereNot = (paint: Paint, box: Box): ReadonlyArray<Paint> => [
  { _tag: "Fill", path: boxPath(box), evenOdd: false, brush: solid(white) },
  inGray(paint, 0)
]

const mix = (a: Color, b: Color, part: number): Color => ({
  red: a.red + (b.red - a.red) * part,
  green: a.green + (b.green - a.green) * part,
  blue: a.blue + (b.blue - a.blue) * part,
  alpha: a.alpha + (b.alpha - a.alpha) * part
})

/**
 * Stops in order that start at 0 and end at 1, with how the ends of the gradient have to move to
 * keep the colors where they are. Gives `undefined` when there is nothing to paint.
 */
export const normalized = (
  stops: ReadonlyArray<Stop>,
  extend: Extend
): { readonly stops: ReadonlyArray<Stop>; readonly from: number; readonly to: number } | undefined => {
  let sorted: ReadonlyArray<Stop> = Arr.sortWith(stops, (stop) => stop.offset, Num.Order)
  const [first, last] = [sorted[0], sorted[sorted.length - 1]]
  if (first === undefined || last === undefined) return undefined
  if (first.offset === last.offset && extend !== "pad") return undefined
  if (extend === "pad") {
    // Where the colors change at once at an end, the first of them goes on before it
    if (first.offset === sorted[1]?.offset) sorted = [{ ...first, offset: first.offset - 1 }, ...sorted]
    if (last.offset === sorted[sorted.length - 2]?.offset) sorted = [...sorted, { ...last, offset: last.offset + 1 }]
    if (sorted.length === 1) sorted = [first, { ...first, offset: first.offset + 1 }]
  }
  const from = sorted[0]!.offset
  const to = sorted[sorted.length - 1]!.offset
  return {
    from,
    to,
    stops: Arr.map(sorted, ({ color, offset }) => ({ color, offset: (offset - from) / (to - from) }))
  }
}

const between = (a: number, b: number, part: number): number => a + (b - a) * part

/** The same gradient with stops from 0 to 1, or `undefined` when it paints nothing. */
export const settled = (gradient: Gradient): Gradient | undefined => {
  const known = normalized(gradient.stops, gradient.extend)
  if (known === undefined) return undefined
  const { from, stops, to } = known
  if (gradient._tag === "Sweep") {
    return {
      ...gradient,
      stops,
      from: between(gradient.from, gradient.to, from),
      to: between(gradient.from, gradient.to, to)
    }
  }
  if (gradient._tag === "Linear") {
    const [[x0, y0], [x1, y1]] = [gradient.from, gradient.to]
    if (x0 === x1 && y0 === y1) return undefined
    return {
      ...gradient,
      stops,
      from: [between(x0, x1, from), between(y0, y1, from)],
      to: [between(x0, x1, to), between(y0, y1, to)]
    }
  }
  const at = (part: number): readonly [number, number, number] => [
    between(gradient.from[0], gradient.to[0], part),
    between(gradient.from[1], gradient.to[1], part),
    between(gradient.from[2], gradient.to[2], part)
  ]
  const [start, end] = [at(from), at(to)]
  if (start[2] >= 0 && end[2] >= 0) {
    return start[2] === end[2] && start[0] === end[0] && start[1] === end[1]
      ? undefined
      : { ...gradient, stops, from: start, to: end }
  }
  // Circles smaller than a point show nothing, so the gradient starts where they have none
  const zero = start[2] / (start[2] - end[2])
  const circle = (part: number): readonly [number, number, number] => [
    between(start[0], end[0], part),
    between(start[1], end[1], part),
    0
  ]
  const color = colorAt(stops, zero)
  const cut = start[2] < 0
    ? [
      { offset: 0, color },
      ...Arr.map(Arr.filter(stops, (s) => s.offset > zero), (s) => ({
        ...s,
        offset: (s.offset - zero) / (1 - zero)
      }))
    ]
    : [...Arr.map(Arr.filter(stops, (s) => s.offset < zero), (s) => ({ ...s, offset: s.offset / zero })), {
      offset: 1,
      color
    }]
  return start[2] < 0
    ? { ...gradient, stops: cut, from: circle(zero), to: end }
    : { ...gradient, stops: cut, from: start, to: circle(zero) }
}

/** The color of settled stops at a place from 0 to 1. */
export const colorAt = (stops: ReadonlyArray<Stop>, at: number): Color => {
  for (let i = 1; i < stops.length; i++) {
    const [before, after] = [stops[i - 1]!, stops[i]!]
    if (at < after.offset) {
      return at <= before.offset
        ? before.color
        : mix(before.color, after.color, (at - before.offset) / (after.offset - before.offset))
    }
  }
  return stops[stops.length - 1]!.color
}

// Between colors that are not equally opaque, a gradient bends; this many straight pieces come close
const bendSteps = 12

/**
 * Stops whose colors count for as much as they are opaque in between, as fonts mean them, for
 * gradients that mix color and opacity each by itself.
 */
export const premultiplied = (stops: ReadonlyArray<Stop>): ReadonlyArray<Stop> => {
  const sorted = Arr.sortWith(stops, (stop) => stop.offset, Num.Order)
  if (Arr.every(sorted, ({ color }) => color.alpha === sorted[0]!.color.alpha)) return sorted
  return Arr.flatMap(sorted, (stop, i): ReadonlyArray<Stop> => {
    const next = sorted[i + 1]
    const [from, to] = [stop.color, next?.color]
    if (next === undefined || to === undefined || from.alpha === to.alpha || next.offset === stop.offset) return [stop]
    // What cannot be seen has no color of its own
    if (to.alpha === 0) return [stop, { offset: next.offset, color: { ...from, alpha: 0 } }]
    if (from.alpha === 0) return [stop, { offset: stop.offset, color: { ...to, alpha: 0 } }]
    return Arr.makeBy(bendSteps, (k): Stop => {
      const part = k / bendSteps
      const alpha = from.alpha + (to.alpha - from.alpha) * part
      const { blue, green, red } = mix(from, to, to.alpha * part / alpha)
      return { offset: stop.offset + (next.offset - stop.offset) * part, color: { red, green, blue, alpha } }
    })
  })
}

/** As many times as a gradient is repeated across a glyph, at most. */
const maxRepeats = 256

/** The parts of a gradient that a box touches, where 0 to 1 is the gradient itself. */
const reachOf = (gradient: LinearGradient | RadialGradient, box: Box): readonly [from: number, to: number] => {
  const corners = [[box.x0, box.y0], [box.x1, box.y0], [box.x0, box.y1], [box.x1, box.y1]] as const
  const [x0, y0] = gradient.from
  const [x1, y1] = gradient.to
  if (gradient._tag === "Linear") {
    const length = (x1 - x0) ** 2 + (y1 - y0) ** 2
    const parts = Arr.map(corners, ([x, y]) => ((x - x0) * (x1 - x0) + (y - y0) * (y1 - y0)) / length)
    return [Arr.min(parts, Num.Order), Arr.max(parts, Num.Order)]
  }
  const [r0, r1] = [gradient.from[2], gradient.to[2]]
  const step = r1 - r0
  const apart = Math.hypot(x1 - x0, y1 - y0)
  const far = Arr.max(Arr.map(corners, ([x, y]) => Math.hypot(x - x0, y - y0)), Num.Order)
  if (step === 0) return [0 - (far + r0) / apart, (far + r0) / apart]
  const zero = 0 - r0 / step
  // Each step moves the circle by `apart` and grows it by `step`
  const end = Math.abs(step) > apart ? (far + r0) / (Math.abs(step) - apart) : maxRepeats
  return step > 0 ? [Math.max(zero, 0 - end), end] : [0 - end, Math.min(zero, end)]
}

/**
 * A settled gradient that repeats, drawn out over the parts that a box touches as one that does
 * not. The box is in the units of the gradient.
 */
export const unrolled = <A extends LinearGradient | RadialGradient>(gradient: A, box: Box): A => {
  if (gradient.extend === "pad") return gradient
  const [from, to] = reachOf(gradient, box)
  const first = Num.clamp(Math.floor(from), { minimum: 0 - maxRepeats / 2, maximum: 0 })
  const last = Num.clamp(Math.ceil(to), { minimum: 1, maximum: maxRepeats / 2 })
  const count = last - first
  const backwards = Arr.map(Arr.reverse(gradient.stops), ({ color, offset }) => ({ color, offset: 1 - offset }))
  const stops = Arr.flatMap(Arr.makeBy(count, (i) => first + i), (turn) =>
    Arr.map(
      gradient.extend === "reflect" && turn % 2 !== 0 ? backwards : gradient.stops,
      ({ color, offset }) => ({ color, offset: (turn + offset - first) / count })
    ))
  const at = (part: number): ReadonlyArray<number> =>
    Arr.map(gradient.from, (value, i) => between(value, gradient.to[i]!, part))
  const [start, end] = [at(first), at(last)]
  // Where circles would be smaller than a point, `settled` cuts the gradient
  const long = { ...gradient, stops, from: start, to: end, extend: "pad" as const }
  return gradient._tag === "Linear" ? long as A : (settled(long as RadialGradient) ?? gradient) as A
}

/** A triangle of a gradient that goes around a point, with its colors at the start and the end. */
export interface Wedge {
  readonly from: number
  readonly to: number
  readonly start: Color
  readonly end: Color
}

/** Finest step of a gradient that goes around a point, in turns. */
const wedgeSize = 1 / 128

/** A gradient around a point as narrow wedges, from the right all the way around against the clock. */
export const wedgesOf = (gradient: SweepGradient): ReadonlyArray<Wedge> => {
  const { extend, stops } = gradient
  // Going the other way around is the same colors in the other order
  const flipped = gradient.to < gradient.from
  const from = flipped ? gradient.to : gradient.from
  const span = Math.abs(gradient.to - gradient.from)
  const own = flipped ? Arr.map(Arr.reverse(stops), ({ color, offset }) => ({ color, offset: 1 - offset })) : stops
  const cuts = new Set<number>([0, 1])
  for (let i = 1; i < 1 / wedgeSize; i++) cuts.add(i * wedgeSize)
  if (span > 0) {
    const [first, last] = extend === "pad" ? [0, 0] : [Math.floor(0 - from / span), Math.ceil((1 - from) / span)]
    for (let turn = first; turn <= Math.min(last, first + maxRepeats); turn++) {
      const isBack = extend === "reflect" && turn % 2 !== 0
      for (const { offset } of own) {
        const angle = from + (turn + (isBack ? 1 - offset : offset)) * span
        if (angle > 0 && angle < 1) cuts.add(angle)
      }
    }
  }
  const angles = Arr.sort([...cuts], Num.Order)
  const colorOf = (angle: number): Color => {
    if (span === 0) return angle < from ? own[0]!.color : own[own.length - 1]!.color
    const part = (angle - from) / span
    if (extend === "pad") return colorAt(own, Num.clamp(part, { minimum: 0, maximum: 1 }))
    const turn = Math.floor(part)
    const within = part - turn
    return colorAt(own, extend === "reflect" && turn % 2 !== 0 ? 1 - within : within)
  }
  const wedges: Array<Wedge> = []
  for (let i = 1; i < angles.length; i++) {
    const [start, end] = [angles[i - 1]!, angles[i]!]
    if (end - start < 1e-9) continue
    // Colors may jump at a stop, so they are taken just inside
    const inside = (end - start) * 1e-4
    wedges.push({ from: start, to: end, start: colorOf(start + inside), end: colorOf(end - inside) })
  }
  return wedges
}

/** How far from a point a box goes. */
export const reachFrom = ([x, y]: readonly [number, number], box: Box): number =>
  Math.hypot(Math.max(Math.abs(box.x0 - x), Math.abs(box.x1 - x)), Math.max(Math.abs(box.y0 - y), Math.abs(box.y1 - y)))
