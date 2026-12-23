/**
 * Puts shapes and pictures onto a layer of pixels, with clipping, opacity and blending.
 *
 * @internal
 */
import type { Rgb } from "./color.ts"
import { type Box, intersectBoxes, isEmptyBox } from "./geometry.ts"
import type { Mask } from "./raster.ts"

/** Pixels as red, green, blue and alpha, with the colours already multiplied by alpha. */
export interface Layer extends Box {
  readonly data: Uint8ClampedArray
  /** Set for a transparency group that needs more than its own pixels. */
  readonly group?: Group | undefined
}

/** What a transparency group keeps apart from its pixels. */
export interface Group {
  /** Each object replaces the ones before it, instead of lying over them. */
  readonly knockout: boolean
  /** What was under the group when it began, for one that is not isolated. The pixels include it. */
  readonly backdrop: Uint8ClampedArray | undefined
  /** How opaque the group's own objects are. */
  readonly alpha: Float32Array
  /** How much of each pixel the group's objects cover, however transparent they are. */
  readonly shape: Float32Array
}

export const makeLayer = (box: Box): Layer => ({
  x0: box.x0,
  y0: box.y0,
  x1: box.x1,
  y1: box.y1,
  data: new Uint8ClampedArray((box.x1 - box.x0) * (box.y1 - box.y0) * 4)
})

/** A layer for a transparency group in `box`. One that is not isolated starts as what is under it. */
export const makeGroup = (box: Box, parent: Layer, isolated: boolean, knockout: boolean): Layer => {
  const layer = makeLayer(box)
  const pixels = layer.data.length / 4
  if (!isolated) {
    // Under an object of a knockout group lies what was under that group
    const under = parent.group?.knockout === true ? parent.group.backdrop : parent.data
    const width = (box.x1 - box.x0) * 4
    for (let y = box.y0; under !== undefined && y < box.y1; y++) {
      const from = ((y - parent.y0) * (parent.x1 - parent.x0) + box.x0 - parent.x0) * 4
      layer.data.set(under.subarray(from, from + width), (y - box.y0) * width)
    }
  }
  return {
    ...layer,
    group: {
      knockout,
      backdrop: isolated ? undefined : layer.data.slice(),
      alpha: new Float32Array(pixels),
      shape: new Float32Array(pixels)
    }
  }
}

/** Colours for the pixels of a box, not multiplied by their alpha. */
export interface Picture extends Box {
  readonly data: Uint8ClampedArray
  /** The part of the alpha that is shape rather than opacity, where they are known apart. */
  readonly shape?: Float32Array | undefined
}

/** The pixels that may be painted: those in the box, by how much the mask lets through. */
export interface Clip {
  readonly box: Box
  readonly mask: Mask | undefined
}

export interface PaintOptions {
  readonly clip: Clip
  /** A soft mask over the whole clip box. */
  readonly softMask: Mask | undefined
  readonly alpha: number
  readonly blend: string
  /** Whether `alpha` and the soft mask make the object smaller rather than more transparent. */
  readonly alphaIsShape: boolean
}

const luminosity = (r: number, g: number, b: number): number => 0.3 * r + 0.59 * g + 0.11 * b

/** Blend modes that treat each colour by itself; values from 0 to 1. */
const separable: Readonly<Record<string, (backdrop: number, source: number) => number>> = {
  Multiply: (b, s) => b * s,
  Screen: (b, s) => b + s - b * s,
  Overlay: (b, s) => b <= 0.5 ? 2 * b * s : 1 - 2 * (1 - b) * (1 - s),
  Darken: (b, s) => Math.min(b, s),
  Lighten: (b, s) => Math.max(b, s),
  ColorDodge: (b, s) => b === 0 ? 0 : s >= 1 ? 1 : Math.min(1, b / (1 - s)),
  ColorBurn: (b, s) => b >= 1 ? 1 : s <= 0 ? 0 : 1 - Math.min(1, (1 - b) / s),
  HardLight: (b, s) => s <= 0.5 ? 2 * b * s : 1 - 2 * (1 - b) * (1 - s),
  SoftLight: (b, s) => {
    if (s <= 0.5) return b - (1 - 2 * s) * b * (1 - b)
    const d = b <= 0.25 ? ((16 * b - 12) * b + 4) * b : Math.sqrt(b)
    return b + (2 * s - 1) * (d - b)
  },
  Difference: (b, s) => Math.abs(b - s),
  Exclusion: (b, s) => b + s - 2 * b * s
}

const withLuminosity = (r: number, g: number, b: number, target: number): Rgb => {
  const d = target - luminosity(r, g, b)
  let [x, y, z] = [r + d, g + d, b + d]
  const l = luminosity(x, y, z)
  const low = Math.min(x, y, z)
  const high = Math.max(x, y, z)
  if (low < 0) {
    const k = l / (l - low)
    x = l + (x - l) * k
    y = l + (y - l) * k
    z = l + (z - l) * k
  }
  if (high > 1) {
    const k = (1 - l) / (high - l)
    x = l + (x - l) * k
    y = l + (y - l) * k
    z = l + (z - l) * k
  }
  return [x, y, z]
}

const withSaturation = (r: number, g: number, b: number, saturation: number): Rgb => {
  const low = Math.min(r, g, b)
  const spread = Math.max(r, g, b) - low
  if (spread === 0) return [0, 0, 0]
  const k = saturation / spread
  return [(r - low) * k, (g - low) * k, (b - low) * k]
}

const spreadOf = (r: number, g: number, b: number): number => Math.max(r, g, b) - Math.min(r, g, b)

const inseparable = (
  mode: string,
  [br, bg, bb]: Rgb,
  [sr, sg, sb]: Rgb
): Rgb => {
  const backdrop = luminosity(br, bg, bb)
  switch (mode) {
    case "Hue": {
      const [r, g, b] = withSaturation(sr, sg, sb, spreadOf(br, bg, bb))
      return withLuminosity(r, g, b, backdrop)
    }
    case "Saturation": {
      const [r, g, b] = withSaturation(br, bg, bb, spreadOf(sr, sg, sb))
      return withLuminosity(r, g, b, backdrop)
    }
    case "Color":
      return withLuminosity(sr, sg, sb, backdrop)
    default:
      return withLuminosity(br, bg, bb, luminosity(sr, sg, sb))
  }
}

export const isBlendMode = (name: string): boolean =>
  separable[name] !== undefined || name === "Hue" || name === "Saturation" || name === "Color" || name === "Luminosity"

/** A colour from 0 to 1 blended with the pixel at `at`. */
const blended = (mode: string, under: Uint8ClampedArray, at: number, color: Rgb): Rgb => {
  const alpha = under[at + 3]!
  const scale = alpha > 0 ? 1 / alpha : 0
  const r = Math.min(1, under[at]! * scale)
  const g = Math.min(1, under[at + 1]! * scale)
  const b = Math.min(1, under[at + 2]! * scale)
  const single = separable[mode]
  return single === undefined
    ? inseparable(mode, [r, g, b], color)
    : [single(r, color[0]), single(g, color[1]), single(b, color[2])]
}

/** Paints onto the layer of a transparency group, keeping shape and opacity apart. */
const paintInGroup = (
  layer: Layer,
  group: Group,
  shape: Mask | undefined,
  source: Rgb | Picture,
  options: PaintOptions,
  box: Box
): void => {
  const picture = "data" in source ? source : undefined
  const { alphaIsShape, blend, clip: { mask }, softMask } = options
  const blends = isBlendMode(blend)
  const out = layer.data
  const at = (inside: Box, x: number, y: number) => (y - inside.y0) * (inside.x1 - inside.x0) + x - inside.x0
  const nothing = new Uint8ClampedArray(4)
  for (let y = box.y0; y < box.y1; y++) {
    for (let x = box.x0; x < box.x1; x++) {
      let cover = shape === undefined ? 1 : shape.data[at(shape, x, y)]! / 255
      if (mask !== undefined) cover *= mask.data[at(mask, x, y)]! / 255
      const given = options.alpha * (softMask === undefined ? 1 : softMask.data[at(softMask, x, y)]! / 255)
      let opacity = 1
      if (alphaIsShape) cover *= given
      else opacity = given
      let color = source as Rgb
      if (picture !== undefined) {
        const from = at(picture, x, y)
        const alpha = picture.data[from * 4 + 3]! / 255
        const part = picture.shape === undefined ? alpha : picture.shape[from]!
        cover *= part
        opacity *= part > 0 ? Math.min(1, alpha / part) : 0
        color = [picture.data[from * 4]!, picture.data[from * 4 + 1]!, picture.data[from * 4 + 2]!]
      }
      if (cover <= 0) continue
      const pixel = at(layer, x, y)
      const to = pixel * 4
      // Objects of a knockout group lie on what was under the group, not on each other
      const under = !group.knockout ? out : group.backdrop ?? nothing
      const from = group.knockout && group.backdrop === undefined ? 0 : to
      const alpha = group.knockout ? opacity : cover * opacity
      const keep = group.knockout ? 1 - cover : 0
      const both = blends ? alpha * under[from + 3]! / 255 : 0
      const own = alpha - both
      const rest = 1 - alpha
      const mixed = blends ? blended(blend, under, from, [color[0] / 255, color[1] / 255, color[2] / 255]) : undefined
      for (let c = 0; c < 3; c++) {
        const value = under[from + c]! * rest + own * color[c]! + (mixed === undefined ? 0 : both * mixed[c]! * 255)
        out[to + c] = out[to + c]! * keep + value * (1 - keep)
      }
      out[to + 3] = out[to + 3]! * keep + (under[from + 3]! * rest + 255 * alpha) * (1 - keep)
      group.alpha[pixel] = group.knockout
        ? group.alpha[pixel]! * keep + opacity * cover
        : group.alpha[pixel]! * rest + alpha
      group.shape[pixel] = group.shape[pixel]! * (1 - cover) + cover
    }
  }
}

/**
 * Paints a colour or a picture onto a layer, through a shape. Without a shape, a picture
 * covers its box.
 */
export const paint = (
  layer: Layer,
  shape: Mask | undefined,
  source: Rgb | Picture,
  options: PaintOptions
): void => {
  const picture = "data" in source ? source : undefined
  let box = intersectBoxes(layer, options.clip.box)
  if (shape !== undefined) box = intersectBoxes(box, shape)
  if (picture !== undefined) box = intersectBoxes(box, picture)
  const { mask } = options.clip
  if (mask !== undefined) box = intersectBoxes(box, mask)
  const { softMask } = options
  if (softMask !== undefined) box = intersectBoxes(box, softMask)
  if (isEmptyBox(box)) return
  if (layer.group !== undefined) {
    paintInGroup(layer, layer.group, shape, source, options, box)
    return
  }
  let [r, g, b] = picture === undefined ? source as Rgb : [0, 0, 0]
  const out = layer.data
  const layerWidth = layer.x1 - layer.x0
  const blends = isBlendMode(options.blend)
  for (let y = box.y0; y < box.y1; y++) {
    let to = ((y - layer.y0) * layerWidth + box.x0 - layer.x0) * 4
    let shapeAt = shape === undefined ? 0 : (y - shape.y0) * (shape.x1 - shape.x0) + box.x0 - shape.x0
    let maskAt = mask === undefined ? 0 : (y - mask.y0) * (mask.x1 - mask.x0) + box.x0 - mask.x0
    let softAt = softMask === undefined
      ? 0
      : (y - softMask.y0) * (softMask.x1 - softMask.x0) + box.x0 - softMask.x0
    let from = picture === undefined ? 0 : ((y - picture.y0) * (picture.x1 - picture.x0) + box.x0 - picture.x0) * 4
    for (let x = box.x0; x < box.x1; x++, to += 4) {
      let alpha = options.alpha
      if (shape !== undefined) {
        const cover = shape.data[shapeAt++]!
        if (cover === 0) {
          maskAt++
          softAt++
          from += 4
          continue
        }
        alpha *= cover / 255
      }
      if (mask !== undefined) alpha *= mask.data[maskAt++]! / 255
      if (softMask !== undefined) alpha *= softMask.data[softAt++]! / 255
      if (picture !== undefined) {
        r = picture.data[from]!
        g = picture.data[from + 1]!
        b = picture.data[from + 2]!
        alpha *= picture.data[from + 3]! / 255
        from += 4
      }
      if (alpha <= 0) continue
      const under = out[to + 3]!
      if (!blends) {
        if (alpha >= 1) {
          out[to] = r
          out[to + 1] = g
          out[to + 2] = b
          out[to + 3] = 255
          continue
        }
        const rest = 1 - alpha
        out[to] = r * alpha + out[to]! * rest
        out[to + 1] = g * alpha + out[to + 1]! * rest
        out[to + 2] = b * alpha + out[to + 2]! * rest
        out[to + 3] = 255 * alpha + under * rest
        continue
      }
      const underAlpha = under / 255
      const color: Rgb = [r / 255, g / 255, b / 255]
      const mixed = blended(options.blend, out, to, color)
      const own = alpha * (1 - underAlpha)
      const both = alpha * underAlpha
      const rest = 1 - alpha
      out[to] = out[to]! * rest + 255 * (own * color[0] + both * mixed[0])
      out[to + 1] = out[to + 1]! * rest + 255 * (own * color[1] + both * mixed[1])
      out[to + 2] = out[to + 2]! * rest + 255 * (own * color[2] + both * mixed[2])
      out[to + 3] = 255 * alpha + under * rest
    }
  }
}

/** A layer's pixels with colours no longer multiplied by alpha, in place, without what was under it. */
export const toPicture = (layer: Layer): Picture => {
  const { data, group } = layer
  if (group?.backdrop !== undefined) {
    const { backdrop } = group
    for (let i = 0; i < data.length; i += 4) {
      const own = group.alpha[i / 4]!
      const under = backdrop[i + 3]! / 255
      const extra = own > 0 ? under * (1 / own - 1) : 0
      for (let c = 0; c < 3; c++) {
        const color = data[i + 3] === 0 ? 0 : data[i + c]! * 255 / data[i + 3]!
        const before = under > 0 ? backdrop[i + c]! / under : 0
        data[i + c] = color + (color - before) * extra
      }
      data[i + 3] = own * 255
    }
    return { ...layer, shape: group.shape }
  }
  for (let i = 0; i < data.length; i += 4) {
    const alpha = data[i + 3]!
    if (alpha === 0 || alpha === 255) continue
    const scale = 255 / alpha
    data[i] = data[i]! * scale
    data[i + 1] = data[i + 1]! * scale
    data[i + 2] = data[i + 2]! * scale
  }
  return group === undefined ? layer : { ...layer, shape: group.shape }
}
