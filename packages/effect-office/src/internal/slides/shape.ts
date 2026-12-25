/**
 * Draws one shape: its outline, fill, line, effects and text, wherever its groups put it.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import { Path } from "../render/geometry.ts"
import { child, descend } from "../xml.ts"
import { mixed } from "./drawingColor.ts"
import { degrees, isOn, points } from "./drawingStyle.ts"
import { type Effects, hasEffects, withEffects } from "./effect.ts"
import { type Fill, paintWith, pictureMarkup } from "./fill.ts"
import { type Line, strokeMarkup } from "./line.ts"
import { type PathFill, presetGeometry, type ShapeGeometry, shapeGeometry } from "./shapeGeometry.ts"
import { type Canvas, pathData, type Rect, shown } from "./svgCanvas.ts"
import { drawText, type TextBody } from "./textBody.ts"

/** Where something is on the slide, in points: a box that is flipped and then turned about its middle. */
export interface Placement {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  /** In degrees, clockwise. */
  readonly turned: number
  readonly flipX: boolean
  readonly flipY: boolean
}

/** Puts something that is placed within a group on the slide. */
export type Outward = (own: Placement) => Placement

export const placementOf = (transform: Xml.Element | undefined): Placement | undefined => {
  const [offset, extent] = [child(transform, "a:off")?.attributes, child(transform, "a:ext")?.attributes]
  if (transform === undefined || offset === undefined || extent === undefined) return undefined
  return {
    x: points(offset.x) ?? 0,
    y: points(offset.y) ?? 0,
    width: Math.abs(points(extent.cx) ?? 0),
    height: Math.abs(points(extent.cy) ?? 0),
    turned: degrees(transform.attributes.rot),
    flipX: isOn(transform.attributes.flipH) ?? false,
    flipY: isOn(transform.attributes.flipV) ?? false
  }
}

const isSideways = (angle: number): boolean => {
  const turned = ((angle % 180) + 180) % 180
  return turned >= 45 && turned < 135
}

/** How a group places what is in it. `inner` is the box that its children are placed in. */
export const withinGroup = (group: Placement, inner: Rect): Outward => (own) => {
  const across = inner.width > 0 ? group.width / inner.width : 1
  const down = inner.height > 0 ? group.height / inner.height : 1
  // A shape on its side is stretched along its own sides
  const [sx, sy] = isSideways(own.turned) ? [down, across] : [across, down]
  const [width, height] = [own.width * sx, own.height * sy]
  let x = (own.x + own.width / 2 - inner.x) * across - group.width / 2
  let y = (own.y + own.height / 2 - inner.y) * down - group.height / 2
  if (group.flipX) x = 0 - x
  if (group.flipY) y = 0 - y
  const angle = group.turned * Math.PI / 180
  const [cos, sin] = [Math.cos(angle), Math.sin(angle)]
  const [cx, cy] = [
    group.x + group.width / 2 + x * cos - y * sin,
    group.y + group.height / 2 + x * sin + y * cos
  ]
  return {
    x: cx - width / 2,
    y: cy - height / 2,
    width,
    height,
    turned: group.turned + (group.flipX !== group.flipY ? 0 - own.turned : own.turned),
    flipX: own.flipX !== group.flipX,
    flipY: own.flipY !== group.flipY
  }
}

/** Puts markup drawn from 0, 0 where a placement says. */
export const placed = (markup: string, at: Placement, flips = true): string => {
  if (markup === "") return ""
  const parts = [`translate(${shown(at.x)} ${shown(at.y)})`]
  const [cx, cy] = [shown(at.width / 2, 3), shown(at.height / 2, 3)]
  if (at.turned % 360 !== 0) parts.push(`rotate(${shown(at.turned, 4)} ${cx} ${cy})`)
  if (flips && (at.flipX || at.flipY)) {
    parts.push(
      `matrix(${at.flipX ? -1 : 1} 0 0 ${at.flipY ? -1 : 1} ${at.flipX ? shown(at.width) : 0} ${
        at.flipY ? shown(at.height) : 0
      })`
    )
  }
  return `<g transform="${Arr.join(parts, " ")}">${markup}</g>`
}

const emus = 12_700

const inPoints = (path: Path): Path => {
  const out = new Path()
  out.add(path, [1 / emus, 0, 0, 1 / emus, 0, 0])
  return out
}

/** The outline of a shape in points; a box when it has none that is known. */
export const outlineOf = (
  properties: Xml.Element | undefined,
  { height, width }: Placement
): ShapeGeometry => {
  const [w, h] = [width * emus, height * emus]
  const found = shapeGeometry(properties, w, h) ?? presetGeometry("rect", w, h)!
  const { text } = found
  return {
    paths: Arr.map(found.paths, (one) => ({ ...one, path: inPoints(one.path) })),
    text: { x: text.x / emus, y: text.y / emus, width: text.width / emus, height: text.height / emus }
  }
}

const [light, dark] = [{ red: 255, green: 255, blue: 255, alpha: 1 }, { red: 0, green: 0, blue: 0, alpha: 1 }]

const shades = {
  lighten: [light, 0.4],
  lightenLess: [light, 0.2],
  darken: [dark, 0.4],
  darkenLess: [dark, 0.2]
} as const

/** The fill of a part of a shape that is a shade lighter or darker than the rest. */
const shaded = (fill: Fill, how: PathFill): Fill => {
  if (how === "norm" || how === "none") return fill
  const [towards, by] = shades[how]
  if (fill._tag === "Solid") return { ...fill, color: mixed(fill.color, towards, by) }
  if (fill._tag === "Linear" || fill._tag === "Path") {
    return {
      ...fill,
      stops: Arr.map(fill.stops, (stop) => ({ ...stop, color: mixed(stop.color, towards, by) }))
    }
  }
  return fill
}

export interface ShapeLook {
  readonly fill: Fill | undefined
  readonly line: Line | undefined
  readonly effects: Effects | undefined
  /** The box to spread the fill over, from the corner of the shape, when it is not that of the shape. */
  readonly within?: Rect | undefined
}

/** Draws a shape without its text. */
export const drawOutline = (
  canvas: Canvas,
  geometry: ShapeGeometry,
  look: ShapeLook,
  at: Placement
): string => {
  const { effects, fill, line, within } = look
  const box = { x: 0, y: 0, width: at.width, height: at.height }
  const out: Array<string> = []
  for (const part of geometry.paths) {
    if (part.path.isEmpty) continue
    if (fill !== undefined && fill._tag !== "None" && part.fill !== "none") {
      const own = shaded(fill, part.fill)
      const [only] = geometry.paths
      const isPlain = within === undefined && own._tag === "Picture" && own.tile === undefined &&
        geometry.paths.length === 1 &&
        only !== undefined && isBox(only.path, box) && (own.turnsWithShape || at.turned === 0)
      const filled = (one: Fill, extra: string) =>
        `<path${paintWith(canvas, "fill", one, within ?? box, at.turned)}${extra} fill-rule="evenodd" d="${
          pathData(part.path)
        }"/>`
      const drawn = isPlain ? pictureMarkup(canvas, own, box) : filled(own, "")
      const overlay = effects?.overlay
      out.push(
        overlay === undefined
          ? drawn
          : `<g style="isolation:isolate">${drawn}${
            filled(overlay.fill, ` style="mix-blend-mode:${overlay.blend}"`)
          }</g>`
      )
    }
    if (line !== undefined && part.stroked) out.push(strokeMarkup(canvas, part.path, line, box, at.turned))
  }
  const reach = (line?.width ?? 0) * 3 + 1
  const drawn = Arr.join(out, "")
  return withEffects(
    canvas,
    drawn,
    effects,
    line === undefined
      ? box
      : { x: -reach, y: -reach, width: box.width + reach * 2, height: box.height + reach * 2 },
    at.turned
  )
}

/** Whether a path is just the four sides of a box. */
const isBox = ({ commands, points: [ax, ay, bx, by, cx, cy, dx, dy, ...rest] }: Path, box: Rect): boolean => {
  const near = (a: number | undefined, b: number): boolean => a !== undefined && Math.abs(a - b) < 0.01
  return commands.length === 5 && rest.length === 0 && near(ax, 0) && near(ay, 0) && near(bx, box.width) &&
    near(by, 0) && near(cx, box.width) && near(cy, box.height) && near(dx, 0) && near(dy, box.height)
}

/** Draws the text of a shape, which turns with it but is never mirrored. */
export const drawShapeText = Effect.fnUntraced(function*(
  canvas: Canvas,
  body: TextBody,
  bodyProperties: Xml.Element | undefined,
  geometry: ShapeGeometry,
  at: Placement,
  effects: Effects | undefined,
  /** How much further the text is turned than the shape, in degrees. */
  further = 0
) {
  const { text } = geometry
  const isUpright = isOn(bodyProperties?.attributes.upright) ?? false
  // A shape turned upside down has its text upside down, too
  const turned = (isUpright ? 0 : at.turned + (at.flipY ? 180 : 0)) + degrees(bodyProperties?.attributes.rot) +
    further
  const x = at.flipX !== at.flipY ? at.width - text.x - text.width : text.x
  const own = { ...text, x }
  const sideways = isUpright && isSideways(at.turned)
  const box = sideways
    ? {
      x: at.width / 2 - at.height / 2,
      y: at.height / 2 - at.width / 2,
      width: at.height,
      height: at.width
    }
    : own
  const markup = yield* drawText(canvas, body, box, turned)
  const shownText = hasEffects(effects)
    ? withEffects(canvas, markup, effects, { x: 0, y: 0, width: at.width, height: at.height }, turned)
    : markup
  return placed(shownText, { ...at, turned }, false)
})

export const bodyPropertiesOf = (body: Xml.Element | undefined): Xml.Element | undefined => descend(body, "a:bodyPr")
