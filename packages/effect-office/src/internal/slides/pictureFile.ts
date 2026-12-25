/**
 * Pictures of a file as addresses that browsers take, and the filters that change their colors.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Base64 from "effect/encoding/Base64"
import * as Str from "effect/String"
import type { Color } from "../colorGlyphs/paint.ts"
import { tryInspectImage } from "../images.ts"
import { decodeMetafile } from "./metafile.ts"
import { type Canvas, shown } from "./svgCanvas.ts"

export interface PictureFile {
  readonly href: string
  /** In points, as the picture is without being stretched. */
  readonly width: number
  readonly height: number
}

const startsWith = (bytes: Uint8Array, text: string): boolean =>
  String.fromCharCode(...bytes.subarray(0, text.length)) === text

const files = new WeakMap<Uint8Array, PictureFile>()

/** The kind of a picture, and its size in pixels. */
const inspect = (
  bytes: Uint8Array,
  path: string
): readonly [type: string, width: number, height: number] | undefined => {
  const image = tryInspectImage(bytes)
  if (image !== undefined) return [image.contentType, image.width, image.height]
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (startsWith(bytes, "GIF8") && bytes.length > 10) {
    return ["image/gif", view.getUint16(6, true), view.getUint16(8, true)]
  }
  if (startsWith(bytes, "BM") && bytes.length > 26) {
    return ["image/bmp", Math.abs(view.getInt32(18, true)), Math.abs(view.getInt32(22, true))]
  }
  if (startsWith(bytes, "RIFF")) return ["image/webp", 96, 96]
  if (/\.svg$/i.test(path)) return ["image/svg+xml", 96, 96]
  return undefined
}

/** A picture ready to draw, or `undefined` when browsers do not know its kind. */
export const pictureFile = (bytes: Uint8Array, path: string): PictureFile | undefined => {
  const known = files.get(bytes)
  if (known !== undefined) return known
  const found = inspect(bytes, path)
  if (found !== undefined) {
    const [type, width, height] = found
    const file = { href: `data:${type};base64,${Base64.encode(bytes)}`, width: width * 0.75, height: height * 0.75 }
    files.set(bytes, file)
    return file
  }
  const metafile = decodeMetafile(bytes, path)
  if (metafile !== undefined) {
    const file = {
      href: `data:image/svg+xml;base64,${Base64.encode(new TextEncoder().encode(metafile.svg))}`,
      width: metafile.width,
      height: metafile.height
    }
    files.set(bytes, file)
    return file
  }
  return undefined
}

/** The kind of a picture that cannot be drawn, for messages. */
export const pictureKind = (path: string): string => Str.toUpperCase(/\.(\w+)$/.exec(path)?.[1] ?? "unknown")

const filter = (canvas: Canvas, steps: string): string =>
  canvas.define("filter", ` x="0" y="0" width="1" height="1" color-interpolation-filters="sRGB"`, steps)

const lightRow = "0.2126 0.7152 0.0722 0 0"

export const grayFilter = (canvas: Canvas): string =>
  filter(canvas, `<feColorMatrix values="${lightRow} ${lightRow} ${lightRow} 0 0 0 1 0"/>`)

/** Makes a picture of two colors, one for its dark parts and one for its light ones. */
export const duotoneFilter = (canvas: Canvas, dark: Color, light: Color): string => {
  const row = (from: number, to: number): string => {
    const by = (to - from) / 255
    return `${shown(0.2126 * by, 5)} ${shown(0.7152 * by, 5)} ${shown(0.0722 * by, 5)} 0 ${shown(from / 255, 5)}`
  }
  return filter(
    canvas,
    `<feColorMatrix values="${row(dark.red, light.red)} ${row(dark.green, light.green)} ${
      row(dark.blue, light.blue)
    } 0 0 0 1 0"/>`
  )
}

const everyChannel = (part: string): string =>
  `<feComponentTransfer><feFuncR ${part}/><feFuncG ${part}/><feFuncB ${part}/></feComponentTransfer>`

/** Changes how light a picture is, and its contrast, each from -1 to 1. */
export const lightFilter = (canvas: Canvas, light: number, contrast: number): string => {
  const slope = contrast >= 0 ? 1 / Math.max(0.01, 1 - contrast) : 1 + contrast
  const start = (light + 0.5 - slope * 0.5) + (contrast < 0 ? 0 : light * (slope - 1) * 0.5)
  return filter(canvas, everyChannel(`type="linear" slope="${shown(slope, 4)}" intercept="${shown(start, 4)}"`))
}

export const blackAndWhiteFilter = (canvas: Canvas, threshold: number): string => {
  const steps = 20
  const table = Arr.join(Arr.makeBy(steps, (i) => (i + 0.5) / steps >= threshold ? "1" : "0"), " ")
  return filter(
    canvas,
    `<feColorMatrix values="${lightRow} ${lightRow} ${lightRow} 0 0 0 1 0"/>${
      everyChannel(`type="discrete" tableValues="${table}"`)
    }`
  )
}
