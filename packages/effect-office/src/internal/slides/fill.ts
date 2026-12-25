/**
 * What shapes, lines and text are filled with: a color, a gradient, a picture or a pattern. Each
 * becomes the value of an SVG `fill` or `stroke`.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Order from "effect/Order"
import * as Record from "effect/Record"
import * as Str from "effect/String"
import type { Color } from "../colorGlyphs/paint.ts"
import { gamma, linear as lightOf } from "./drawingColor.ts"
import { type Canvas, hexColor, opacityOf, type Rect, rectAttributes, shown } from "./svgCanvas.ts"

export interface GradientStop {
  readonly offset: number
  readonly color: Color
}

/** Shares of the box: how far each edge is moved in. */
export interface Edges {
  readonly left: number
  readonly top: number
  readonly right: number
  readonly bottom: number
}

export const noEdges: Edges = { left: 0, top: 0, right: 0, bottom: 0 }

export interface PictureFill {
  readonly _tag: "Picture"
  /** The address of the picture, as a `data:` URL. */
  readonly href: string
  readonly crop: Edges
  /** Where the picture goes in the box when it is stretched. */
  readonly inside: Edges
  /** Set when the picture repeats, with lengths in points. */
  readonly tile?: {
    readonly width: number
    readonly height: number
    readonly x: number
    readonly y: number
    readonly flip: string
    /** Which part of the box the first tile is at, from 0 to 1 across and down. */
    readonly anchor: readonly [number, number]
  } | undefined
  readonly opacity: number
  /** A filter that changes the colors of the picture. */
  readonly recolor?: string | undefined
  readonly turnsWithShape: boolean
}

export type Fill =
  | { readonly _tag: "None" }
  | { readonly _tag: "Solid"; readonly color: Color }
  | {
    readonly _tag: "Linear"
    readonly stops: ReadonlyArray<GradientStop>
    /** In degrees, clockwise from left to right. */
    readonly angle: number
    /** Whether the angle stretches with the box. */
    readonly scaled: boolean
    readonly turnsWithShape: boolean
  }
  | {
    readonly _tag: "Path"
    readonly stops: ReadonlyArray<GradientStop>
    readonly circle: boolean
    /** Where the first color is; the last is at the edges of the box. */
    readonly focus: Edges
  }
  | PictureFill
  | { readonly _tag: "Pattern"; readonly rows: ReadonlyArray<number>; readonly front: Color; readonly back: Color }

export const none: Fill = { _tag: "None" }
export const solid = (color: Color): Fill => ({ _tag: "Solid", color })

const byOffset = Order.mapInput(Num.Order, (stop: GradientStop) => stop.offset)

/** Where colors are worked out between two stops, closest together where they change the fastest. */
const between = [1 / 40, 1 / 12, 1 / 5, 1 / 3, 1 / 2, 2 / 3, 4 / 5, 11 / 12, 39 / 40]

/**
 * PowerPoint blends the light of two colors, and SVG the numbers they are written as, so there are
 * more stops on the way from one to the other.
 */
const blended = (stops: ReadonlyArray<GradientStop>): ReadonlyArray<GradientStop> => {
  const sorted = Arr.sort(stops, byOffset)
  return Arr.flatMap(sorted, (stop, i) => {
    const next = sorted[i + 1]
    if (next === undefined || next.offset - stop.offset < 0.001) return [stop]
    const [a, b] = [stop.color, next.color]
    if (Math.max(Math.abs(a.red - b.red), Math.abs(a.green - b.green), Math.abs(a.blue - b.blue)) < 12) return [stop]
    return [
      stop,
      ...Arr.map(between, (t) => {
        const mix = (from: number, to: number) => gamma(lightOf(from) * (1 - t) + lightOf(to) * t)
        return {
          offset: stop.offset + (next.offset - stop.offset) * t,
          color: {
            red: mix(a.red, b.red),
            green: mix(a.green, b.green),
            blue: mix(a.blue, b.blue),
            alpha: a.alpha * (1 - t) + b.alpha * t
          }
        }
      })
    ]
  })
}

const stopsMarkup = (stops: ReadonlyArray<GradientStop>): string =>
  Arr.join(
    Arr.map(
      blended(stops),
      ({ color, offset }) =>
        `<stop offset="${shown(offset, 4)}" stop-color="${hexColor(color)}"${opacityOf("stop-opacity", color)}/>`
    ),
    ""
  )

/** The color at the end of a gradient that is farthest from its start, or nearest. */
const endOf = (stops: ReadonlyArray<GradientStop>, last: boolean): Color | undefined => {
  const sorted = Arr.sort(stops, byOffset)
  return sorted[last ? sorted.length - 1 : 0]?.color
}

const linear = (
  canvas: Canvas,
  fill: Extract<Fill, { readonly _tag: "Linear" }>,
  { height, width, x, y }: Rect,
  turned: number
): string => {
  const angle = (fill.angle - (fill.turnsWithShape ? 0 : turned)) * Math.PI / 180
  const [cos, sin] = [Math.cos(angle), Math.sin(angle)]
  // Scaled ones are worked out in a square, and stretched with it
  const [w, h] = fill.scaled ? [1, 1] : [width, height]
  const reach = (Math.abs(w * cos) + Math.abs(h * sin)) / 2
  const [cx, cy] = fill.scaled ? [0.5, 0.5] : [x + w / 2, y + h / 2]
  const place = fill.scaled
    ? ` gradientTransform="matrix(${shown(width, 3)} 0 0 ${shown(height, 3)} ${shown(x, 3)} ${shown(y, 3)})"`
    : ""
  const digits = fill.scaled ? 5 : 2
  const [x1, y1, x2, y2] = Arr.map(
    [cx - cos * reach, cy - sin * reach, cx + cos * reach, cy + sin * reach],
    (value) => shown(value, digits)
  )
  return canvas.define(
    "linearGradient",
    ` gradientUnits="userSpaceOnUse"${place} x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}"`,
    stopsMarkup(fill.stops)
  )
}

const path = (canvas: Canvas, fill: Extract<Fill, { readonly _tag: "Path" }>, box: Rect): string => {
  const { height, width, x, y } = box
  const { bottom, left, right, top } = fill.focus
  const inner = {
    x0: x + left * width,
    y0: y + top * height,
    x1: x + (1 - right) * width,
    y1: y + (1 - bottom) * height
  }
  const [cx, cy] = [(inner.x0 + inner.x1) / 2, (inner.y0 + inner.y1) / 2]
  if (fill.circle) {
    const radius = Math.hypot(Math.max(cx - x, x + width - cx), Math.max(cy - y, y + height - cy))
    return canvas.define(
      "radialGradient",
      ` gradientUnits="userSpaceOnUse" cx="${shown(cx)}" cy="${shown(cy)}" r="${shown(radius)}"`,
      stopsMarkup(fill.stops)
    )
  }
  // Four sides, each with a gradient from the focus out to its edge
  const stops = stopsMarkup(fill.stops)
  const [x0, y0, x1, y1] = [x, y, x + width, y + height]
  const corners = {
    outer: [[x0, y0], [x1, y0], [x1, y1], [x0, y1]],
    inner: [[inner.x0, inner.y0], [inner.x1, inner.y0], [inner.x1, inner.y1], [inner.x0, inner.y1]]
  } as const
  const lines = [
    [cx, inner.y0, cx, y0],
    [inner.x1, cy, x1, cy],
    [cx, inner.y1, cx, y1],
    [inner.x0, cy, x0, cy]
  ] as const
  const point = ([px, py]: readonly [number, number]): string => `${shown(px)} ${shown(py)}`
  const sides = Arr.map(lines, ([ax, ay, bx, by], i) => {
    if (Math.hypot(bx - ax, by - ay) < 1e-6) return ""
    const next = (i + 1) % 4
    const id = canvas.define(
      "linearGradient",
      ` gradientUnits="userSpaceOnUse" x1="${shown(ax)}" y1="${shown(ay)}" x2="${shown(bx)}" y2="${shown(by)}"`,
      stops
    )
    const outline = `M${point(corners.outer[i]!)}L${point(corners.outer[next]!)}L${point(corners.inner[next]!)}L${
      point(corners.inner[i]!)
    }Z`
    // The stroke closes the seams between the sides
    return `<path fill="url(#${id})" stroke="url(#${id})" stroke-width="0.3" d="${outline}"/>`
  })
  const middle = endOf(fill.stops, false)
  const center = middle === undefined || inner.x1 <= inner.x0 || inner.y1 <= inner.y0
    ? ""
    : `<path fill="${hexColor(middle)}"${opacityOf("fill-opacity", middle)} d="M${point(corners.inner[0])}L${
      point(corners.inner[1])
    }L${point(corners.inner[2])}L${point(corners.inner[3])}Z"/>`
  return canvas.define(
    "pattern",
    ` patternUnits="userSpaceOnUse"${rectAttributes(box)}`,
    `<g transform="translate(${shown(-x)} ${shown(-y)})">${Arr.join(sides, "")}${center}</g>`
  )
}

/** A picture in a box, with the edges that are cropped left out. */
export const pictureMarkup = (canvas: Canvas, picture: PictureFill, box: Rect): string => {
  const { crop, inside } = picture
  const place = {
    x: box.x + inside.left * box.width,
    y: box.y + inside.top * box.height,
    width: box.width * (1 - inside.left - inside.right),
    height: box.height * (1 - inside.top - inside.bottom)
  }
  const [across, down] = [1 - crop.left - crop.right, 1 - crop.top - crop.bottom]
  if (!(place.width > 0 && place.height > 0 && across > 0 && down > 0)) return ""
  const whole = { width: place.width / across, height: place.height / down }
  const at = { x: place.x - crop.left * whole.width, y: place.y - crop.top * whole.height, ...whole }
  const isCropped = Arr.some([crop.left, crop.top, crop.right, crop.bottom], (edge) => edge > 0)
  const clip = isCropped
    ? ` clip-path="url(#${canvas.define("clipPath", "", `<rect${rectAttributes(place)}/>`)})"`
    : ""
  const image = `<image${rectAttributes(at)} preserveAspectRatio="none"${
    picture.opacity < 1 ? ` opacity="${shown(picture.opacity, 4)}"` : ""
  } href="${picture.href}"/>`
  const colored = picture.recolor === undefined ? image : `<g filter="url(#${picture.recolor})">${image}</g>`
  return clip === "" ? colored : `<g${clip}>${colored}</g>`
}

const pictureServer = (canvas: Canvas, picture: PictureFill, box: Rect, turned: number): string => {
  const { tile } = picture
  const back = picture.turnsWithShape || turned === 0
    ? ""
    : ` patternTransform="rotate(${shown(-turned)} ${shown(box.x + box.width / 2)} ${shown(box.y + box.height / 2)})"`
  if (tile === undefined) {
    const drawn = pictureMarkup(canvas, picture, { x: 0, y: 0, width: box.width, height: box.height })
    return canvas.define("pattern", ` patternUnits="userSpaceOnUse"${rectAttributes(box)}${back}`, drawn)
  }
  const one = { x: 0, y: 0, width: tile.width, height: tile.height }
  const drawn = pictureMarkup(canvas, picture, one)
  const flips: ReadonlyArray<readonly [number, number]> = [
    ...(tile.flip === "x" || tile.flip === "xy" ? [[-1, 1] as const] : []),
    ...(tile.flip === "y" || tile.flip === "xy" ? [[1, -1] as const] : []),
    ...(tile.flip === "xy" ? [[-1, -1] as const] : [])
  ]
  const copies = Arr.map(
    flips,
    ([sx, sy]) =>
      `<g transform="matrix(${sx} 0 0 ${sy} ${shown(sx < 0 ? tile.width * 2 : 0)} ${
        shown(sy < 0 ? tile.height * 2 : 0)
      })">${drawn}</g>`
  )
  const [ax, ay] = tile.anchor
  return canvas.define(
    "pattern",
    ` patternUnits="userSpaceOnUse"${
      rectAttributes({
        x: box.x + (box.width - tile.width) * ax + tile.x,
        y: box.y + (box.height - tile.height) * ay + tile.y,
        width: tile.width * (tile.flip === "x" || tile.flip === "xy" ? 2 : 1),
        height: tile.height * (tile.flip === "y" || tile.flip === "xy" ? 2 : 1)
      })
    }${back}`,
    `${drawn}${Arr.join(copies, "")}`
  )
}

/** The size of a dot of a pattern: a pixel of a screen. */
const dot = 0.75

const patternServer = (canvas: Canvas, { back, front, rows }: Extract<Fill, { readonly _tag: "Pattern" }>): string => {
  const runs: Array<string> = []
  Arr.forEach(rows, (row, y) => {
    let x = 0
    while (x < 8) {
      let end = x
      while (end < 8 && (row >> (7 - end) & 1) === 1) end++
      if (end > x) runs.push(`M${x} ${y}h${end - x}v1h${x - end}z`)
      x = end + 1
    }
  })
  return canvas.define(
    "pattern",
    ` patternUnits="userSpaceOnUse" width="8" height="8" patternTransform="scale(${dot})"`,
    `<rect width="8" height="8" fill="${hexColor(back)}"${opacityOf("fill-opacity", back)}/><path fill="${
      hexColor(front)
    }"${opacityOf("fill-opacity", front)} d="${Arr.join(runs, "")}"/>`
  )
}

/**
 * The attribute that paints with a fill, for a shape in `box`. `turned` is how far the shape is
 * turned on the slide, in degrees, for fills that stay as they are when it turns.
 */
export const paintWith = (
  canvas: Canvas,
  name: "fill" | "stroke",
  fill: Fill,
  box: Rect,
  turned = 0
): string => {
  if (fill._tag === "None") return ` ${name}="none"`
  if (fill._tag === "Solid") {
    return ` ${name}="${hexColor(fill.color)}"${opacityOf(`${name}-opacity`, fill.color)}`
  }
  // A line that is flat has no box to spread a gradient over
  const room = { ...box, width: Math.max(box.width, 0.01), height: Math.max(box.height, 0.01) }
  if (fill._tag === "Linear" || fill._tag === "Path") {
    const [first] = fill.stops
    if (first === undefined) return ` ${name}="none"`
    if (fill.stops.length === 1) return paintWith(canvas, name, solid(first.color), box)
    return ` ${name}="url(#${fill._tag === "Linear" ? linear(canvas, fill, room, turned) : path(canvas, fill, room)})"`
  }
  return ` ${name}="url(#${
    fill._tag === "Picture" ? pictureServer(canvas, fill, room, turned) : patternServer(canvas, fill)
  })"`
}

/** One color that stands for a fill where only a color will do, such as an emoji's line of text. */
export const mainColor = (fill: Fill): Color | undefined =>
  fill._tag === "Solid"
    ? fill.color
    : fill._tag === "Linear" || fill._tag === "Path"
    ? endOf(fill.stops, false)
    : fill._tag === "Pattern"
    ? fill.front
    : undefined

const patterns: Readonly<Record<string, string>> = {
  pct5: "8000000008000000",
  pct10: "8000080080000800",
  pct20: "8800220088002200",
  pct25: "8822882288228822",
  pct30: "aa44aa11aa44aa11",
  pct40: "aa55aa51aa55aa15",
  pct50: "aa55aa55aa55aa55",
  pct60: "ee55bb55ee55bb55",
  pct70: "77dd77dd77dd77dd",
  pct75: "77ffddff77ffddff",
  pct80: "fff7ff7ffff7ff7f",
  pct90: "fffffff7ffffff7f",
  horz: "ff00000000000000",
  vert: "8080808080808080",
  ltHorz: "ff000000ff000000",
  ltVert: "8888888888888888",
  dkHorz: "ffff0000ffff0000",
  dkVert: "cccccccccccccccc",
  narHorz: "ff00ff00ff00ff00",
  narVert: "aaaaaaaaaaaaaaaa",
  dashHorz: "f00000000f000000",
  dashVert: "8080808008080808",
  cross: "ff80808080808080",
  dnDiag: "8040201008040201",
  upDiag: "0102040810204080",
  ltDnDiag: "8844221188442211",
  ltUpDiag: "1122448811224488",
  dkDnDiag: "cc663399cc663399",
  dkUpDiag: "3366cc993366cc99",
  wdDnDiag: "c1e070381c0e0783",
  wdUpDiag: "c183070e1c3870e0",
  dashDnDiag: "0000884422110000",
  dashUpDiag: "0000112244880000",
  diagCross: "8142241818244281",
  smCheck: "9966669999666699",
  lgCheck: "f0f0f0f00f0f0f0f",
  smGrid: "ff888888ff888888",
  lgGrid: "ff80808080808080",
  dotGrid: "aa00800080008000",
  smConfetti: "8010024008200104",
  lgConfetti: "b130031bd8c00c8d",
  horzBrick: "ff808080ff080808",
  diagBrick: "0102040818244281",
  solidDmnd: "10387cfe7c381000",
  openDmnd: "8244281028448201",
  dotDmnd: "8000220008002200",
  plaid: "aa55aa55f0f0f0f0",
  sphere: "77898f8f7798f8f8",
  weave: "8854224588142251",
  divot: "0010081000800180",
  shingle: "038448300c020101",
  wave: "001825c0001825c0",
  trellis: "ff66ff99ff66ff99",
  zigZag: "8142241881422418"
}

/** The dots of a preset pattern, a byte for each of its eight rows. */
export const patternRows = (name: string): ReadonlyArray<number> | undefined => {
  const packed = Record.has(patterns, name) ? patterns[name] : undefined
  return packed === undefined
    ? undefined
    : Arr.makeBy(8, (i) => Number.parseInt(Str.slice(i * 2, i * 2 + 2)(packed), 16))
}
