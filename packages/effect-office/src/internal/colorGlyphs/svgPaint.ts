/**
 * Writes glyphs in color as SVG elements.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Base64 from "effect/encoding/Base64"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { tryInspectImage } from "../images.ts"
import {
  type Box,
  cubicTo,
  identity,
  invert,
  lineTo,
  type Matrix,
  movedBox,
  moveTo,
  multiply,
  type Path
} from "../render/geometry.ts"
import {
  boundsOf,
  type Color,
  type Gradient,
  type Group,
  mixesWithin,
  type Paint,
  type Picture,
  reachFrom,
  settled,
  wedgesOf
} from "./paint.ts"

export const shown = (value: number, digits = 2): string => String(Num.round(value, digits) + 0)

/** A matrix as an attribute, or nothing when it changes nothing. */
const transform = (matrix: Matrix): string =>
  matrix === identity ? "" : ` transform="matrix(${Arr.join(Arr.map(matrix, (value) => shown(value, 7)), " ")})"`

export const pathData = ({ commands, points }: Path): string => {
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
        ? `M${next(2)}`
        : command === lineTo
        ? `L${next(2)}`
        : command === cubicTo
        ? `C${next(6)}`
        : "Z"
    )
  }
  return Arr.join(out, "")
}

const hex = (value: number): string => Str.padStart(2, "0")(Math.round(value).toString(16))

export const hexColor = ({ blue, green, red }: Color): string => `#${hex(red)}${hex(green)}${hex(blue)}`

/** A color as the hex digits that the library takes. */
export const hexOf = (color: Color): string =>
  Str.toUpperCase(`${Str.slice(1)(hexColor(color))}${color.alpha < 1 ? hex(color.alpha * 255) : ""}`)

export const fillOf = (color: Color): string =>
  `fill="${hexColor(color)}"${color.alpha < 1 ? ` fill-opacity="${shown(color.alpha, 4)}"` : ""}`

/** A name made from what it names, so that equal parts of a page can share it. */
export const nameFor = (content: string): string => {
  let a = 0x811c9dc5
  let b = 0x9e3779b9
  for (let i = 0; i < content.length; i++) {
    const code = Option.getOrElse(Str.charCodeAt(i)(content), () => 0)
    a = Math.imul(a ^ code, 0x01000193)
    b = Math.imul(b ^ code, 0x5bd1e995)
    b ^= b >>> 13
  }
  return `p${(a >>> 0).toString(36)}${(b >>> 0).toString(36)}`
}

export interface MarkupWriter {
  readonly write: (paints: ReadonlyArray<Paint>) => string
  readonly path: (data: string, color: Color) => string
  readonly moved: (markup: string, matrix: Matrix) => string
  /** The gradients, clips and masks that were used, once each. */
  readonly definitions: () => string
}

export const markupWriter = (): MarkupWriter => {
  const definitions = new Map<string, string>()
  const define = (element: string, attributes: string, content: string): string => {
    const id = nameFor(`${element}${attributes}${content}`)
    definitions.set(id, `<${element} id="${id}"${attributes}>${content}</${element}>`)
    return id
  }
  const clipTo = (path: Path, evenOdd: boolean): string =>
    ` clip-path="url(#${
      define("clipPath", "", `<path${evenOdd ? ` clip-rule="evenodd"` : ""} d="${pathData(path)}"/>`)
    })"`

  const gradientFill = (gradient: Gradient, path: Path, evenOdd: boolean): string => {
    const own = settled(gradient)
    const back = invert(gradient.matrix)
    if (own === undefined || back === undefined) return ""
    const rule = evenOdd ? ` fill-rule="evenodd"` : ""
    if (own._tag === "Sweep") {
      const { x0, x1, y0, y1 } = path.bounds
      const reach = reachFrom(own.center, movedBox(back, x0, y0, x1, y1)) * 1.01 + 1
      const [x, y] = own.center
      const wedges = wedgesOf(own)
      const isSolid = Arr.every(wedges, ({ end, start }) => start.alpha === 1 && end.alpha === 1)
      const edge = (turns: number): string =>
        `L${shown(x + Math.cos(turns * 2 * Math.PI) * reach)} ${shown(y + Math.sin(turns * 2 * Math.PI) * reach)}`
      const drawn = Arr.map(wedges, ({ end, from, start, to }, i) => {
        // Each reaches under the next, so that no gap shows between them
        const next = isSolid ? wedges[i + 1]?.to ?? to : to
        return `<path ${
          fillOf({
            red: (start.red + end.red) / 2,
            green: (start.green + end.green) / 2,
            blue: (start.blue + end.blue) / 2,
            alpha: (start.alpha + end.alpha) / 2
          })
        } d="M${shown(x)} ${shown(y)}${edge(from)}${edge(to)}${next === to ? "" : edge(next)}Z"/>`
      })
      return `<g${clipTo(path, evenOdd)}><g${transform(own.matrix)}${isSolid ? "" : ` shape-rendering="crispEdges"`}>${
        Arr.join(drawn, "")
      }</g></g>`
    }
    const isSwapped = own._tag === "Radial" && own.from[2] > own.to[2]
    // The second circle has to be the larger one
    const { from, stops, to } = isSwapped
      ? {
        from: own.to,
        to: own.from,
        stops: Arr.map(Arr.reverse(own.stops), ({ color, offset }) => ({ color, offset: 1 - offset }))
      }
      : own
    const content = Arr.join(
      Arr.map(
        stops,
        ({ color, offset }) =>
          `<stop offset="${shown(offset, 5)}" stop-color="${hexColor(color)}"${
            color.alpha < 1 ? ` stop-opacity="${shown(color.alpha, 4)}"` : ""
          }/>`
      ),
      ""
    )
    const spread = own.extend === "pad" ? "" : ` spreadMethod="${own.extend}"`
    const place = own.matrix === identity
      ? ""
      : ` gradientTransform="matrix(${Arr.join(Arr.map(own.matrix, (value) => shown(value, 7)), " ")})"`
    const units = ` gradientUnits="userSpaceOnUse"${spread}${place}`
    const id = own._tag === "Linear"
      ? define(
        "linearGradient",
        `${units} x1="${shown(from[0], 4)}" y1="${shown(from[1], 4)}" x2="${shown(to[0], 4)}" y2="${shown(to[1], 4)}"`,
        content
      )
      : define(
        "radialGradient",
        `${units} fx="${shown(from[0], 4)}" fy="${shown(from[1], 4)}" fr="${shown(from[2] ?? 0, 4)}" cx="${
          shown(to[0], 4)
        }" cy="${shown(to[1], 4)}" r="${shown(to[2] ?? 0, 4)}"`,
        content
      )
    return `<path fill="url(#${id})"${rule} d="${pathData(path)}"/>`
  }

  const picture = ({ bytes, matrix }: Picture): string => {
    const type = tryInspectImage(bytes)?.contentType ?? "image/png"
    // Pictures go down from their top in SVG
    return `<image width="1" height="1" preserveAspectRatio="none"${
      transform(multiply([1, 0, 0, -1, 0, 1], matrix))
    } href="data:${type};base64,${Base64.encode(bytes)}"/>`
  }

  const maskOf = (mask: ReadonlyArray<Paint>, { x0, x1, y0, y1 }: Box): string =>
    ` mask="url(#${
      define(
        "mask",
        ` maskUnits="userSpaceOnUse" x="${shown(x0)}" y="${shown(y0)}" width="${shown(x1 - x0)}" height="${
          shown(y1 - y0)
        }"`,
        write(mask)
      )
    })"`

  const groupOf = (paint: Group): string => {
    const { blend, children, clip, mask, opacity } = paint
    const box = boundsOf([paint])
    if (box === undefined) return ""
    const styles = [
      ...(blend === "normal" ? [] : [`mix-blend-mode:${blend}`]),
      ...(mixesWithin(paint) ? ["isolation:isolate"] : [])
    ]
    const attributes = `${clip === undefined ? "" : clipTo(clip.path, clip.evenOdd)}${
      mask === undefined ? "" : maskOf(mask, box)
    }${opacity === 1 ? "" : ` opacity="${shown(opacity, 4)}"`}${
      styles.length === 0 ? "" : ` style="${Arr.join(styles, ";")}"`
    }`
    return attributes === "" ? write(children) : `<g${attributes}>${write(children)}</g>`
  }

  const write = (paints: ReadonlyArray<Paint>): string =>
    Arr.join(
      Arr.map(paints, (paint) => {
        if (paint._tag === "Picture") return picture(paint)
        if (paint._tag === "Group") return groupOf(paint)
        const { brush, evenOdd, path } = paint
        if (path.isEmpty) return ""
        if (brush._tag !== "Solid") return gradientFill(brush, path, evenOdd)
        return brush.color.alpha <= 0
          ? ""
          : `<path ${fillOf(brush.color)}${evenOdd ? ` fill-rule="evenodd"` : ""} d="${pathData(path)}"/>`
      }),
      ""
    )

  return {
    write,
    path: (data, color) => `<path ${fillOf(color)} d="${data}"/>`,
    moved: (markup, matrix) => `<g${transform(matrix)}>${markup}</g>`,
    definitions: () => definitions.size === 0 ? "" : `<defs>${Arr.join([...definitions.values()], "")}</defs>`
  }
}
