/**
 * Shadows, glows, soft edges and reflections, as SVG filters over what a shape draws.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import type { Color } from "../colorGlyphs/paint.ts"
import type { Fill } from "./fill.ts"
import { type Canvas, hexColor, opacityOf, type Rect, rectAttributes, shown } from "./svgCanvas.ts"

export interface Shadow {
  readonly color: Color
  /** In points, as are all lengths here. */
  readonly blur: number
  readonly distance: number
  /** In degrees, clockwise from the right. */
  readonly direction: number
  /** How large the shadow is, as shares of the shape across and down. */
  readonly scale: readonly [number, number]
  /** The point that stays when the shadow is another size, from 0 to 1 across and down. */
  readonly anchor: readonly [number, number]
  readonly turnsWithShape: boolean
}

export interface Reflection {
  readonly blur: number
  readonly distance: number
  readonly from: number
  readonly to: number
  /** How far down the shape the reflection reaches, from 0 to 1. */
  readonly end: number
}

export interface Effects {
  readonly outer?: Shadow | undefined
  readonly inner?: Shadow | undefined
  readonly glow?: { readonly color: Color; readonly radius: number } | undefined
  readonly softEdge?: number | undefined
  readonly reflection?: Reflection | undefined
  /** Another fill over that of the shape. */
  readonly overlay?: { readonly fill: Fill; readonly blend: Blend } | undefined
}

export type Blend = "normal" | "multiply" | "screen" | "darken" | "lighten"

export const hasEffects = (effects: Effects | undefined): effects is Effects =>
  effects !== undefined && (effects.outer !== undefined || effects.inner !== undefined || effects.glow !== undefined ||
    effects.softEdge !== undefined || effects.reflection !== undefined)

const grown = ({ height, width, x, y }: Rect, by: number): Rect => ({
  x: x - by,
  y: y - by,
  width: width + by * 2,
  height: height + by * 2
})

const filter = (canvas: Canvas, region: Rect, steps: string): string =>
  canvas.define(
    "filter",
    ` filterUnits="userSpaceOnUse"${rectAttributes(region)} color-interpolation-filters="sRGB"`,
    steps
  )

const flood = (color: Color): string =>
  `<feFlood flood-color="${hexColor(color)}"${opacityOf("flood-opacity", color)}/>`

/** What a blur reaches in DrawingML is about twice what SVG calls its deviation. */
const deviation = (blur: number): string => shown(blur / 2, 3)

const merged = (...layers: ReadonlyArray<string>): string =>
  `<feMerge>${Arr.join(Arr.map(layers, (layer) => `<feMergeNode in="${layer}"/>`), "")}</feMerge>`

/**
 * Draws `markup`, which covers `box`, with its effects. `turned` is how far the shape is turned on
 * the slide, for shadows that fall the same way however it is turned.
 */
export const withEffects = (
  canvas: Canvas,
  markup: string,
  effects: Effects | undefined,
  box: Rect,
  turned: number
): string => {
  if (markup === "" || !hasEffects(effects)) return markup
  const { glow, inner, outer, reflection, softEdge } = effects
  let shownMarkup = markup
  if (softEdge !== undefined && softEdge > 0) {
    const steps = `<feMorphology in="SourceAlpha" operator="erode" radius="${shown(softEdge / 2)}"/>` +
      `<feGaussianBlur stdDeviation="${deviation(softEdge / 1.5)}" result="edge"/>` +
      `<feComposite in="SourceGraphic" in2="edge" operator="in"/>`
    shownMarkup = `<g filter="url(#${filter(canvas, grown(box, 1), steps)})">${shownMarkup}</g>`
  }
  const offsetOf = (shadow: Shadow): readonly [number, number] => {
    const angle = (shadow.direction - (shadow.turnsWithShape ? 0 : turned)) * Math.PI / 180
    return [Math.cos(angle) * shadow.distance, Math.sin(angle) * shadow.distance]
  }
  if (inner !== undefined) {
    const [dx, dy] = offsetOf(inner)
    // The shadow falls from what is around the shape
    const steps = `${flood(inner.color)}<feComposite in2="SourceAlpha" operator="out"/>` +
      `<feOffset dx="${shown(dx)}" dy="${shown(dy)}"/><feGaussianBlur stdDeviation="${deviation(inner.blur)}"/>` +
      `<feComposite in2="SourceAlpha" operator="in" result="shadow"/>${merged("SourceGraphic", "shadow")}`
    const region = grown(box, inner.blur + inner.distance + 10)
    shownMarkup = `<g filter="url(#${filter(canvas, region, steps)})">${shownMarkup}</g>`
  }
  const behind: Array<string> = []
  if (outer !== undefined) {
    const [dx, dy] = offsetOf(outer)
    const [sx, sy] = outer.scale
    const steps = `<feGaussianBlur in="SourceAlpha" stdDeviation="${deviation(outer.blur)}" result="shape"/>` +
      `${flood(outer.color)}<feComposite in2="shape" operator="in"/>`
    const id = filter(canvas, grown(box, outer.blur * 2 + 10), steps)
    const [x, y] = [box.x + box.width * outer.anchor[0], box.y + box.height * outer.anchor[1]]
    behind.push(
      `<g transform="matrix(${shown(sx, 4)} 0 0 ${shown(sy, 4)} ${shown(x - x * sx + dx)} ${
        shown(y - y * sy + dy)
      })"><g filter="url(#${id})">${markup}</g></g>`
    )
  }
  if (glow !== undefined && glow.radius > 0) {
    const steps = `<feMorphology in="SourceAlpha" operator="dilate" radius="${shown(glow.radius / 2)}"/>` +
      `<feGaussianBlur stdDeviation="${deviation(glow.radius / 1.5)}" result="shape"/>` +
      `${flood(glow.color)}<feComposite in2="shape" operator="in"/>`
    behind.push(`<g filter="url(#${filter(canvas, grown(box, glow.radius * 2 + 10), steps)})">${markup}</g>`)
  }
  if (reflection !== undefined) {
    const bottom = box.y + box.height
    const fade = canvas.define(
      "linearGradient",
      ` gradientUnits="userSpaceOnUse" x1="0" y1="${shown(bottom)}" x2="0" y2="${
        shown(bottom - box.height * reflection.end)
      }"`,
      `<stop offset="0" stop-color="#fff" stop-opacity="${shown(reflection.from, 4)}"/>` +
        `<stop offset="1" stop-color="#fff" stop-opacity="${shown(reflection.to, 4)}"/>`
    )
    const region = { ...box, y: bottom - box.height * reflection.end, height: box.height * reflection.end + 1 }
    const mask = canvas.define(
      "mask",
      ` maskUnits="userSpaceOnUse"${rectAttributes(region)}`,
      `<rect${rectAttributes(region)} fill="url(#${fade})"/>`
    )
    const blur = reflection.blur <= 0 ? "" : ` filter="url(#${
      filter(
        canvas,
        grown(box, reflection.blur * 2 + 1),
        `<feGaussianBlur stdDeviation="${deviation(reflection.blur)}"/>`
      )
    })"`
    behind.push(
      `<g transform="matrix(1 0 0 -1 0 ${
        shown(bottom * 2 + reflection.distance)
      })"><g mask="url(#${mask})"><g${blur}>${markup}</g></g></g>`
    )
  }
  return `${Arr.join(behind, "")}${shownMarkup}`
}
