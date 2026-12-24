/**
 * Writes glyphs in color as the drawing operations of a PDF.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import type { OfficeError } from "../../OfficeError.ts"
import { pdfArray, pdfDict, pdfName, pdfRef, type PdfValue } from "../pdfObjects.ts"
import {
  type Box,
  cubicTo,
  identity,
  invert,
  lineTo,
  type Matrix,
  movedBox,
  moveTo,
  type Path
} from "../render/geometry.ts"
import { utf8Encode } from "../text.ts"
import {
  type Blend,
  boundsOf,
  type Color,
  type Gradient,
  type Group,
  mixesWithin,
  type Paint,
  type Picture,
  reachFrom,
  settled,
  type Stop,
  unrolled,
  wedgesOf
} from "./paint.ts"

/** The file that is being written. */
export interface PaintHost {
  readonly add: (value: PdfValue) => number
  /** Adds a compressed stream. */
  readonly stream: (
    entries: ReadonlyArray<readonly [string, PdfValue]>,
    data: Uint8Array
  ) => Effect.Effect<number, OfficeError>
  readonly picture: (bytes: Uint8Array) => Effect.Effect<number, OfficeError>
  /** What everything here refers to by name, in an object that is written last. */
  readonly resources: number
}

type Kind = "ExtGState" | "Shading" | "XObject"

export interface PaintWriter {
  /** The drawing of one glyph, in text of some opacity. */
  readonly write: (paints: ReadonlyArray<Paint>, opacity: number) => Effect.Effect<string, OfficeError>
  /** All that was named while writing. */
  readonly resources: () => PdfValue
}

/**
 * How many times larger than a unit of the font the units of a mask are. Preview and Safari cut a mask off when its
 * units are smaller than a point, or when it does not start at 0.
 */
const maskUnit = 4000

/** A PDF has no exponents in its numbers. */
const shown = (value: number, digits = 2): string => {
  const text = String(Num.round(value, digits) + 0)
  return Str.includes("e")(text) ? value.toFixed(digits) : text
}

const shownMatrix = (matrix: Matrix): string => Arr.join(Arr.map(matrix, (value) => shown(value, 7)), " ")

export const pathOperations = ({ commands, points }: Path): string => {
  const out: Array<string> = []
  let at = 0
  const next = (count: number): string => {
    const own = Arr.join(Arr.map(points.slice(at, at + count), (value) => shown(value)), " ")
    at += count
    return own
  }
  for (const command of commands) {
    out.push(
      command === moveTo
        ? `${next(2)} m`
        : command === lineTo
        ? `${next(2)} l`
        : command === cubicTo
        ? `${next(6)} c`
        : "h"
    )
  }
  return Arr.join(out, " ")
}

const outward = ({ x0, x1, y0, y1 }: Box): Box => ({
  x0: Math.floor(x0),
  y0: Math.floor(y0),
  x1: Math.ceil(x1),
  y1: Math.ceil(y1)
})

const blendNames: Readonly<Record<Blend, string>> = {
  "normal": "Normal",
  "screen": "Screen",
  "overlay": "Overlay",
  "darken": "Darken",
  "lighten": "Lighten",
  "color-dodge": "ColorDodge",
  "color-burn": "ColorBurn",
  "hard-light": "HardLight",
  "soft-light": "SoftLight",
  "difference": "Difference",
  "exclusion": "Exclusion",
  "multiply": "Multiply",
  "hue": "Hue",
  "saturation": "Saturation",
  "color": "Color",
  "luminosity": "Luminosity"
}

const parts = ({ blue, green, red }: Color): ReadonlyArray<number> => [red / 255, green / 255, blue / 255]

const opacityOf = ({ alpha }: Color): ReadonlyArray<number> => [alpha]

/** The colors along a gradient, as a function from 0 to 1. */
const colorFunction = (stops: ReadonlyArray<Stop>, of: (color: Color) => ReadonlyArray<number>): PdfValue => {
  const numbers = (color: Color): PdfValue => pdfArray(Arr.map(of(color), (value) => Num.round(value, 5)))
  const pieces: Array<PdfValue> = []
  const bounds: Array<number> = []
  for (let i = 1; i < stops.length; i++) {
    const [from, to] = [stops[i - 1]!, stops[i]!]
    // Two stops at one place are a sharp edge
    if (to.offset - from.offset < 2e-4) continue
    if (pieces.length > 0) bounds.push(from.offset)
    pieces.push(pdfDict([
      ["FunctionType", 2],
      ["Domain", pdfArray([0, 1])],
      ["C0", numbers(from.color)],
      ["C1", numbers(to.color)],
      ["N", 1]
    ]))
  }
  return pieces.length === 1 ? pieces[0]! : pdfDict([
    ["FunctionType", 3],
    ["Domain", pdfArray([0, 1])],
    ["Functions", pdfArray(pieces)],
    ["Bounds", pdfArray(bounds)],
    ["Encode", pdfArray(Arr.flatMap(pieces, () => [0, 1]))]
  ])
}

/** A gradient around a point as triangles, each a flag, places in 32 bits, and colors in 8. */
const triangles = (
  gradient: Extract<Gradient, { readonly _tag: "Sweep" }>,
  of: (color: Color) => ReadonlyArray<number>
): Uint8Array => {
  const wedges = wedgesOf(gradient)
  const channels = of(wedges[0]!.start).length
  const size = 9 + channels
  const out = new Uint8Array(wedges.length * 3 * size)
  const view = new DataView(out.buffer)
  let at = 0
  const corner = (x: number, y: number, color: ReadonlyArray<number>) => {
    // Places count from the lower left of a square around the point
    view.setUint32(at + 1, Math.round((x + 1) / 2 * 0xffffffff))
    view.setUint32(at + 5, Math.round((y + 1) / 2 * 0xffffffff))
    for (const [i, value] of color.entries()) out[at + 9 + i] = Math.round(value * 255)
    at += size
  }
  for (const [i, { end, from, start, to }] of wedges.entries()) {
    const [a, b] = [of(start), of(end)]
    const edge = (turns: number): readonly [number, number] => [
      Math.cos(turns * 2 * Math.PI),
      Math.sin(turns * 2 * Math.PI)
    ]
    corner(0, 0, Arr.map(a, (value, i) => (value + b[i]!) / 2))
    corner(...edge(from), a)
    // The last goes a little over the first, or some show a line where they meet
    corner(...edge(i === wedges.length - 1 ? to + 1 / 4096 : to), b)
  }
  return out
}

export const paintWriter = (host: PaintHost): PaintWriter => {
  const named: Readonly<Record<Kind, Array<number>>> = { ExtGState: [], Shading: [], XObject: [] }
  const letters: Readonly<Record<Kind, string>> = { ExtGState: "G", Shading: "S", XObject: "X" }
  const known = new Map<string, string>()
  const nameOf = (kind: Kind, id: number): string => {
    const at = named[kind].indexOf(id)
    return `/${letters[kind]}${at === -1 ? named[kind].push(id) - 1 : at}`
  }

  /** A graphics state, shared by all that ask for the same opacity. */
  const state = (opacity: number, blend: Blend, mask: number | undefined): string => {
    const key = `${Num.round(opacity, 4)} ${blend} ${mask ?? ""}`
    const found = known.get(key)
    if (found !== undefined) return found
    const name = nameOf(
      "ExtGState",
      host.add(pdfDict([
        ["Type", pdfName("ExtGState")],
        ...(opacity < 1 ? [["ca", Num.round(opacity, 4)] as const] : []),
        ...(blend === "normal" ? [] : [["BM", pdfName(blendNames[blend])] as const]),
        ...(mask === undefined ? [] : [
          [
            "SMask",
            pdfDict([["Type", pdfName("Mask")], ["S", pdfName("Luminosity")], ["G", pdfRef(mask)]])
          ] as const
        ])
      ]))
    )
    known.set(key, name)
    return name
  }

  /** Paint as an object of its own, which is mixed with the page as a whole when it has a space for its colors. */
  const form = (content: string, { x0, x1, y0, y1 }: Box, space?: "DeviceRGB" | "DeviceGray") =>
    host.stream([
      ["Type", pdfName("XObject")],
      ["Subtype", pdfName("Form")],
      ["BBox", pdfArray([x0, y0, x1, y1])],
      ["Resources", pdfRef(host.resources)],
      ...(space === undefined
        ? []
        : [["Group", pdfDict([["S", pdfName("Transparency")], ["CS", pdfName(space)], ["I", true]])] as const])
    ], utf8Encode(content))

  let masks = 0

  /** Mixes what follows through a mask, whose place is that of the units at the time it is set. */
  const masked = Effect.fnUntraced(function*(
    veil: string,
    { x0, x1, y0, y1 }: Box,
    space: "DeviceRGB" | "DeviceGray",
    opacity: number,
    blend: Blend
  ) {
    masks++
    const [left, bottom, unit] = [Math.floor(x0), Math.floor(y0), shown(1 / maskUnit, 7)]
    const down = `${unit} 0 0 ${unit} ${shown(0 - left / maskUnit, 7)} ${shown(0 - bottom / maskUnit, 7)} cm`
    const sizeOf = (from: number, to: number) => Num.round((Math.ceil(to) - from) / maskUnit + 1e-4, 4)
    const mask = yield* form(
      `${down} ${veil}`,
      { x0: 0, y0: 0, x1: sizeOf(left, x1), y1: sizeOf(bottom, y1) },
      space
    )
    return `${maskUnit} 0 0 ${maskUnit} ${left} ${bottom} cm ${state(opacity, blend, mask)} gs ${down} `
  })

  const shading = Effect.fnUntraced(function*(
    gradient: Gradient,
    box: Box,
    of: (color: Color) => ReadonlyArray<number>,
    space: "DeviceRGB" | "DeviceGray"
  ) {
    if (gradient._tag === "Sweep") {
      const [x, y] = gradient.center
      const reach = reachFrom(gradient.center, box) * 1.01 + 1
      const mesh = yield* host.stream([
        ["ShadingType", 4],
        ["ColorSpace", pdfName(space)],
        ["BitsPerCoordinate", 32],
        ["BitsPerComponent", 8],
        ["BitsPerFlag", 8],
        [
          "Decode",
          pdfArray([
            ...Arr.map([x - reach, x + reach, y - reach, y + reach], (value) => Num.round(value, 3)),
            ...Arr.flatMap(of(gradient.stops[0]!.color), () => [0, 1])
          ])
        ]
      ], triangles(gradient, of))
      return nameOf("Shading", mesh)
    }
    const { from, stops, to } = unrolled(gradient, box)
    return nameOf(
      "Shading",
      host.add(pdfDict([
        ["ShadingType", gradient._tag === "Linear" ? 2 : 3],
        ["ColorSpace", pdfName(space)],
        ["Coords", pdfArray(Arr.map([...from, ...to], (value) => Num.round(value, 5)))],
        ["Function", colorFunction(stops, of)],
        ["Extend", pdfArray([true, true])]
      ]))
    )
  })

  const gradientFill = Effect.fnUntraced(function*(gradient: Gradient, path: Path, evenOdd: boolean) {
    const own = settled(gradient)
    const back = invert(gradient.matrix)
    if (own === undefined || back === undefined) return ""
    const { x0, x1, y0, y1 } = path.bounds
    const box = movedBox(back, x0, y0, x1, y1)
    const place = own.matrix === identity ? "" : `${shownMatrix(own.matrix)} cm `
    const cut = `${pathOperations(path)} W${evenOdd ? "*" : ""} n`
    const paint = `${place}${yield* shading(own, box, parts, "DeviceRGB")} sh`
    const alphas = Arr.dedupe(Arr.map(own.stops, ({ color }) => color.alpha))
    if (alphas.length === 1) {
      return `q ${cut} ${alphas[0]! < 1 ? `${state(alphas[0]!, "normal", undefined)} gs ` : ""}${paint} Q`
    }
    const veil = `${place}${yield* shading(own, box, opacityOf, "DeviceGray")} sh`
    return `q ${cut} ${yield* masked(veil, path.bounds, "DeviceGray", 1, "normal")}${paint} Q`
  })

  const picture = Effect.fnUntraced(function*({ bytes, matrix }: Picture) {
    const id = yield* host.picture(bytes)
    return `q ${shownMatrix(matrix)} cm ${nameOf("XObject", id)} Do Q`
  })

  const groupOf = Effect.fnUntraced(function*(paint: Group) {
    const { blend, children, clip, mask, opacity } = paint
    const box = boundsOf([paint])
    if (box === undefined) return ""
    const content: string = yield* write(children)
    const cut = clip === undefined ? "" : `${pathOperations(clip.path)} W${clip.evenOdd ? "*" : ""} n `
    const isPlain = opacity === 1 && blend === "normal" && mask === undefined
    if (isPlain && !mixesWithin(paint)) return clip === undefined ? content : `q ${cut}${content} Q`
    const inner = yield* form(content, outward(box), "DeviceRGB")
    const body = nameOf("XObject", inner)
    if (isPlain) return `q ${cut}${body} Do Q`
    const veil: string | undefined = mask === undefined ? undefined : yield* write(mask)
    const mixed = veil === undefined
      ? `${state(opacity, blend, undefined)} gs `
      : yield* masked(veil, box, "DeviceRGB", opacity, blend)
    return `q ${cut}${mixed}${body} Do Q`
  })

  const write = (paints: ReadonlyArray<Paint>): Effect.Effect<string, OfficeError> =>
    Effect.map(
      Effect.forEach(paints, (paint): Effect.Effect<string, OfficeError> => {
        if (paint._tag === "Picture") return picture(paint)
        if (paint._tag === "Group") return groupOf(paint)
        const { brush, evenOdd, path } = paint
        if (path.isEmpty) return Effect.succeed("")
        if (brush._tag !== "Solid") return gradientFill(brush, path, evenOdd)
        const { color } = brush
        if (color.alpha <= 0) return Effect.succeed("")
        const fill = `${Arr.join(Arr.map(parts(color), (value) => shown(value, 4)), " ")} rg ${pathOperations(path)} f${
          evenOdd ? "*" : ""
        }`
        return Effect.succeed(
          color.alpha < 1 ? `q ${state(color.alpha, "normal", undefined)} gs ${fill} Q` : fill
        )
      }, { concurrency: 1 }),
      (written) => Arr.join(Arr.filter(written, (part) => part !== ""), "\n")
    )

  return {
    write: Effect.fnUntraced(function*(paints, opacity) {
      const before = masks
      const painted = yield* write(paints)
      const box = boundsOf(paints)
      if (box === undefined) return painted
      // The opacity of the text itself is not for what is inside a glyph, and Chrome leaves it out
      const whole = opacity < 1 ? yield* form(painted, outward(box), "DeviceRGB") : undefined
      const content = whole === undefined
        ? painted
        : `${state(opacity, "normal", undefined)} gs ${nameOf("XObject", whole)} Do`
      if (masks === before) return content
      // Preview and Safari put a mask in the place of the page unless there is a form around it
      const around = yield* form(content, outward(box))
      return `${nameOf("XObject", around)} Do`
    }),
    resources: () =>
      pdfDict(Arr.flatMap(["ExtGState", "Shading", "XObject"] as const, (kind) => {
        const ids = named[kind]
        return ids.length === 0
          ? []
          : [[kind, pdfDict(Arr.map(ids, (id, i) => [`${letters[kind]}${i}`, pdfRef(id)] as const))] as const]
      }))
  }
}
