/**
 * Decodes the images of a PDF page and fits them to pixels.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import type { OfficeError } from "../../OfficeError.ts"
import {
  isArray,
  isDict,
  isName,
  isStream,
  type PdfDict,
  type PdfStream,
  type PdfValue,
  ReadLimits
} from "../pdfObjects.ts"
import type { Loader } from "../pdfText.ts"
import { type ColorSpace, deviceCmyk, deviceGray, deviceRgb, readColorSpace, type Rgb } from "./color.ts"
import { decodeFax } from "./fax.ts"
import { numbersIn } from "./functions.ts"
import {
  type Box,
  clamp,
  flatten,
  intersectBoxes,
  invert,
  isEmptyBox,
  type Matrix,
  maxStretch,
  Path
} from "./geometry.ts"
import { decodeJbig2 } from "./jbig2.ts"
import { decodeJpeg } from "./jpeg.ts"
import { decodeJpx } from "./jpx.ts"
import type { Picture } from "./layer.ts"
import { fillPolylines, type Mask } from "./raster.ts"

/** Samples of 8 bits, one, three or more to a pixel. */
export interface Plane {
  readonly width: number
  readonly height: number
  readonly channels: number
  readonly data: Uint8Array | Uint8ClampedArray
}

export interface DecodedImage {
  /** Grey or RGB; for a stencil, 255 where it paints. */
  readonly color: Plane
  readonly stencil: boolean
  readonly alpha: Plane | undefined
  /** The colour the image was blended with before it was stored. */
  readonly matte: Rgb | undefined
  /** Whether the file asks for smooth enlargement. */
  readonly smooth: boolean
}

/** Reads what a codec made of an image, or why it could not be shown. */
export type ImageResult =
  | { readonly image: DecodedImage; readonly partProblem?: string }
  | { readonly problem: string }

const problem = (text: string): ImageResult => ({ problem: text })

const codecs = new Set(["DCTDecode", "DCT", "JPXDecode", "JBIG2Decode", "CCITTFaxDecode", "CCF"])

/** Splits a stream's filters into those before the image codec and the codec. */
const splitFilters = (loader: Loader, stream: PdfStream) => {
  const filter = loader.resolve(stream.dict.entries.get("Filter") ?? stream.dict.entries.get("F"))
  const names = isName(filter)
    ? [filter.value]
    : isArray(filter)
    ? Arr.flatMap(filter.items, (item) => {
      const name = loader.resolve(item)
      return isName(name) ? [name.value] : []
    })
    : []
  const parms = loader.resolve(stream.dict.entries.get("DecodeParms") ?? stream.dict.entries.get("DP"))
  const parmsList = isArray(parms) ? Arr.map(parms.items, (item) => loader.resolve(item)) : [parms]
  const at = Option.getOrElse(Arr.findFirstIndex(names, (name) => codecs.has(name)), () => -1)
  const count = at < 0 ? names.length : at
  const before: PdfStream = {
    ...stream,
    dict: {
      _tag: "Dict",
      entries: new Map<string, PdfValue>([
        ["Filter", { _tag: "Array", items: Arr.map(names.slice(0, count), (value) => ({ _tag: "Name", value })) }],
        ["DecodeParms", { _tag: "Array", items: Arr.map(parmsList.slice(0, count), (item) => item ?? null) }]
      ])
    }
  }
  const codecParms = parmsList[at]
  return { before, codec: at < 0 ? undefined : names[at], parms: isDict(codecParms) ? codecParms : undefined }
}

const entryOf = (loader: Loader, dict: PdfDict) => (long: string, short: string) =>
  loader.resolve(dict.entries.get(long) ?? dict.entries.get(short))

interface Samples {
  readonly width: number
  readonly height: number
  readonly components: number
  readonly bits: number
  readonly data: Uint8Array | Uint8ClampedArray
  /** The colour space the data itself brings. */
  readonly space: ColorSpace | undefined
  readonly alpha?: Plane | undefined
}

/** The pixels kept of an image with one component. */
const maxPixels = 40_000_000

/** Samples as grey or RGB planes. */
const toPlane = (samples: Samples, space: ColorSpace, decode: ReadonlyArray<number>): Plane => {
  const { bits, components, data, height, width } = samples
  const rowBytes = Math.ceil((width * components * bits) / 8)
  const max = 2 ** bits - 1
  const range = space.range(bits)
  const limits = decode.length >= components * 2 ? decode : range
  const plain = Arr.every(limits, (value, i) => value === (i & 1))
  const valueOf = (raw: number, component: number): number => {
    const low = limits[component * 2]!
    return low + raw * (limits[component * 2 + 1]! - low) / max
  }

  if (components === 1) {
    // Scans can have far more pixels than any page shows, so they are shrunk while they are read
    const shrink = Math.ceil(Math.sqrt(width * height / maxPixels))
    const table: Array<Rgb> = []
    const direct = bits <= 8
    if (direct) { for (let i = 0; i <= max; i++) table.push(space.toRgb([valueOf(i, 0)])) }
    else for (let i = 0; i < 256; i++) table.push(space.toRgb([valueOf(i * 257, 0)]))
    const gray = Arr.every(table, ([r, g, b]) => r === g && g === b)
    const channels = gray ? 1 : 3
    if (shrink > 1) {
      const smallWidth = Math.ceil(width / shrink)
      const smallHeight = Math.ceil(height / shrink)
      const small = new Uint8ClampedArray(smallWidth * smallHeight * channels)
      const sums = new Float64Array(smallWidth * channels)
      const counts = new Uint32Array(smallWidth)
      for (let row = 0; row < smallHeight; row++) {
        sums.fill(0)
        counts.fill(0)
        for (let y = row * shrink; y < Math.min(height, (row + 1) * shrink); y++) {
          for (let x = 0; x < width; x++) {
            const bit = x * bits
            const byte = data[y * rowBytes + (bit >> 3)] ?? 0
            const color = table[direct ? (byte >> (8 - bits - (bit & 7))) & max : byte]!
            const cell = Math.floor(x / shrink)
            counts[cell] = counts[cell]! + 1
            for (let c = 0; c < channels; c++) sums[cell * channels + c] = sums[cell * channels + c]! + color[c]!
          }
        }
        for (let i = 0; i < sums.length; i++) {
          small[row * smallWidth * channels + i] = sums[i]! / counts[Math.floor(i / channels)]!
        }
      }
      return { width: smallWidth, height: smallHeight, channels, data: small }
    }
    const out = new Uint8ClampedArray(width * height * channels)
    let to = 0
    for (let y = 0; y < height; y++) {
      const row = y * rowBytes
      for (let x = 0; x < width; x++) {
        const bit = x * bits
        const byte = data[row + (bit >> 3)] ?? 0
        const raw = direct ? (byte >> (8 - bits - (bit & 7))) & max : byte
        const color = table[raw]!
        out[to++] = color[0]
        if (gray) continue
        out[to++] = color[1]
        out[to++] = color[2]
      }
    }
    return { width, height, channels, data: out }
  }
  if (space.name === "DeviceRGB" && bits === 8 && plain && data.length >= width * height * 3) {
    return { width, height, channels: 3, data }
  }
  const out = new Uint8ClampedArray(width * height * 3)
  const values: Array<number> = Arr.makeBy(components, () => 0)
  const raws: Array<number> = Arr.makeBy(components, () => -1)
  let color: Rgb = [0, 0, 0]
  // Neighbours are often the same colour, and photos in other spaces repeat many
  const known = new Map<number, Rgb>()
  let to = 0
  for (let y = 0; y < height; y++) {
    const row = y * rowBytes
    for (let x = 0; x < width; x++) {
      let changed = false
      for (let k = 0; k < components; k++) {
        const index = x * components + k
        let raw: number
        if (bits === 8) raw = data[row + index] ?? 0
        else if (bits === 16) raw = ((data[row + index * 2] ?? 0) << 8) | (data[row + index * 2 + 1] ?? 0)
        else {
          const bit = index * bits
          raw = ((data[row + (bit >> 3)] ?? 0) >> (8 - bits - (bit & 7))) & max
        }
        if (raw === raws[k]) continue
        raws[k] = raw
        changed = true
      }
      if (changed) {
        let key = 0
        for (let k = 0; k < components; k++) key = key * 256 + (bits === 16 ? raws[k]! >> 8 : raws[k]!)
        const cached = components <= 4 && bits <= 8 ? known.get(key) : undefined
        if (cached !== undefined) color = cached
        else {
          for (let k = 0; k < components; k++) values[k] = valueOf(raws[k]!, k)
          color = space.toRgb(values)
          if (known.size < 100_000) known.set(key, color)
        }
      }
      out[to++] = color[0]
      out[to++] = color[1]
      out[to++] = color[2]
    }
  }
  return { width, height, channels: 3, data: out }
}

/** Where every component of a pixel is in the range the file says is see-through. */
const colorKeyAlpha = (samples: Samples, key: ReadonlyArray<number>): Plane => {
  const { bits, components, data, height, width } = samples
  const rowBytes = Math.ceil((width * components * bits) / 8)
  const max = 2 ** bits - 1
  const out = new Uint8Array(width * height)
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      let clear = true
      for (let k = 0; k < components && clear; k++) {
        const index = x * components + k
        const bit = index * bits
        const raw = bits === 16
          ? ((data[y * rowBytes + index * 2] ?? 0) << 8) | (data[y * rowBytes + index * 2 + 1] ?? 0)
          : ((data[y * rowBytes + (bit >> 3)] ?? 0) >> (8 - bits - (bit & 7))) & max
        clear = !(raw < (key[k * 2] ?? 0)) && !(raw > (key[k * 2 + 1] ?? 0))
      }
      out[y * width + x] = clear ? 0 : 255
    }
  }
  return { width, height, channels: 1, data: out }
}

const sizeOf = (width: PdfValue | undefined, height: PdfValue | undefined) =>
  typeof width === "number" && typeof height === "number" && width >= 1 && height >= 1
    ? { width: Math.floor(width), height: Math.floor(height) }
    : undefined

/** Some of the values of each pixel. */
const channel = (data: Uint8Array, components: number, first: number, count: number): Uint8Array => {
  const pixels = data.length / components
  const out = new Uint8Array(pixels * count)
  for (let i = 0; i < pixels; i++) {
    for (let k = 0; k < count; k++) out[i * count + k] = data[i * components + first + k]!
  }
  return out
}

/** Turns every bit round. */
const turnOver = (data: Uint8Array) => {
  for (let i = 0; i < data.length; i++) data[i] = ~data[i]!
}

/** Decodes an image XObject or an inline image. */
export const decodeImage = (
  loader: Loader,
  stream: PdfStream,
  namedSpaces: PdfValue | undefined,
  depth = 0
): Effect.Effect<ImageResult, OfficeError> =>
  Effect.gen(function*() {
    const entry = entryOf(loader, stream.dict)
    const { maxStreamBytes } = yield* ReadLimits
    const width = entry("Width", "W")
    const height = entry("Height", "H")
    const { before, codec, parms } = splitFilters(loader, stream)
    const bytes = yield* loader.decode(before)
    const stencil = entry("ImageMask", "IM") === true
    const bitsValue = entry("BitsPerComponent", "BPC")
    const smooth = entry("Interpolate", "I") === true
    const spaceValue = stream.dict.entries.get("ColorSpace") ?? stream.dict.entries.get("CS")
    const given = stencil ? undefined : yield* readColorSpace(loader, spaceValue, namedSpaces)
    const decode = numbersIn(loader, stream.dict.entries.get("Decode") ?? stream.dict.entries.get("D"))

    const parm = (name: string) => parms === undefined ? undefined : loader.resolve(parms.entries.get(name))

    let samples: Samples
    let jpxMatte: Rgb | undefined
    // What is wrong with an image that can still be shown
    let partProblem: string | undefined
    if (codec === "DCTDecode" || codec === "DCT") {
      const transform = parms === undefined ? undefined : loader.resolve(parms.entries.get("ColorTransform"))
      const jpeg = decodeJpeg(
        bytes,
        Math.floor(maxStreamBytes / 4),
        typeof transform === "number" ? transform !== 0 : undefined
      )
      if (jpeg === undefined) return problem("a JPEG image that cannot be decoded")
      samples = {
        width: jpeg.width,
        height: jpeg.height,
        components: jpeg.components,
        bits: 8,
        data: jpeg.data,
        space: jpeg.components === 1 ? deviceGray : jpeg.components === 3 ? deviceRgb : deviceCmyk
      }
    } else if (codec === "CCITTFaxDecode" || codec === "CCF") {
      const size = sizeOf(width, height)
      if (size === undefined) return problem("an image without a size")
      const k = parm("K")
      const columns = parm("Columns")
      const options = {
        k: typeof k === "number" ? k : 0,
        columns: typeof columns === "number" && columns >= 1 ? Math.floor(columns) : 1728,
        rows: size.height,
        aligned: parm("EncodedByteAlign") === true,
        endOfBlock: parm("EndOfBlock") !== false
      }
      if (options.columns * options.rows / 8 > maxStreamBytes) {
        return problem("an image larger than Pdf.ReadLimits allows")
      }
      const { data } = decodeFax(bytes, options)
      if (parm("BlackIs1") !== true) turnOver(data)
      samples = { ...size, components: 1, bits: 1, data, space: deviceGray }
    } else if (codec === "JBIG2Decode") {
      const globals = parm("JBIG2Globals")
      const decoded = decodeJbig2(
        bytes,
        isStream(globals) ? yield* loader.decode(globals) : undefined,
        typeof height === "number" ? Math.floor(height) : 0,
        maxStreamBytes
      )
      if (decoded === undefined) return problem("a JBIG2 image that cannot be decoded")
      if (decoded.width < 1 || decoded.height < 1) return problem("an image without a size")
      if (decoded.damaged > 0) partProblem = "a JBIG2 image with damaged parts"
      turnOver(decoded.data)
      samples = { ...decoded, components: 1, bits: 1, space: deviceGray }
    } else if (codec === "JPXDecode") {
      const decoded = decodeJpx(bytes, Math.floor(maxStreamBytes / 4), given?.name === "Indexed", given?.components)
      if (typeof decoded === "string") return problem(decoded)
      const { height, width } = decoded
      const size = { width, height }
      const opacity = entry("SMaskInData", "SMaskInData")
      const usesOpacity = opacity === 1 || opacity === 2
      if (opacity === 2) {
        const values = numbersIn(loader, stream.dict.entries.get("Matte"))
        jpxMatte = given !== undefined && values.length === given.components ? given.toRgb(values) : [0, 0, 0]
      }
      // Channels that are neither colours of the space nor said to be anything else
      const colors = given !== undefined && given.components <= decoded.components
        ? given.components
        : decoded.components === 2
        ? 1
        : decoded.components
      const extra = colors < decoded.components ? channel(decoded.data, decoded.components, colors, 1) : undefined
      const alpha = decoded.alpha ?? extra
      samples = {
        ...size,
        components: colors,
        bits: 8,
        data: extra === undefined ? decoded.data : channel(decoded.data, decoded.components, 0, colors),
        space: colors === 1 ? deviceGray : colors === 3 ? deviceRgb : colors === 4 ? deviceCmyk : undefined,
        alpha: usesOpacity && alpha !== undefined ? { ...size, channels: 1, data: alpha } : undefined
      }
    } else if (codec !== undefined) return problem(`an image stored as ${codec}`)
    else {
      const size = sizeOf(width, height)
      if (size === undefined) return problem("an image without a size")
      const bits = stencil ? 1 : typeof bitsValue === "number" ? bitsValue : 8
      const components = stencil ? 1 : given?.components ?? 0
      if (components === 0) return problem("an image in an unknown colour space")
      if (components > 1 && size.width * size.height * 3 > maxStreamBytes) {
        return problem("an image larger than Pdf.ReadLimits allows")
      }
      if (bits !== 1 && bits !== 2 && bits !== 4 && bits !== 8 && bits !== 16) {
        return problem(`an image with ${bits} bits per component`)
      }
      samples = {
        ...size,
        components,
        bits,
        data: bytes,
        space: undefined
      }
    }

    if (stencil) {
      // A stencil paints where its samples are 0, unless its Decode turns that round
      const plane = toPlane(samples, deviceGray, decode[0] === 1 ? [0, 1] : [1, 0])
      const image = { color: plane, stencil, alpha: undefined, matte: undefined, smooth }
      return partProblem === undefined ? { image } : { image, partProblem }
    }
    const space = given !== undefined && given.components === samples.components ? given : samples.space
    if (space === undefined) return problem("an image in an unknown colour space")
    // JPEG 2000 says itself what its values mean
    const color = toPlane(samples, space, codec === "JPXDecode" ? [] : decode)

    let alpha = samples.alpha
    let matte = samples.alpha === undefined ? undefined : jpxMatte
    const softMask = entry("SMask", "SMask")
    const mask = entry("Mask", "Mask")
    if (isStream(softMask) && depth === 0) {
      const decoded = yield* decodeImage(loader, softMask, undefined, 1)
      if ("image" in decoded) {
        alpha = decoded.image.color
        matte = undefined
        const matteValues = numbersIn(loader, softMask.dict.entries.get("Matte"))
        if (matteValues.length === space.components) matte = space.toRgb(matteValues)
      } else partProblem = `the mask of an image: ${decoded.problem}`
    } else if (isStream(mask) && depth === 0) {
      const decoded = yield* decodeImage(loader, mask, undefined, 1)
      if ("image" in decoded) alpha = decoded.image.color
      else partProblem = `the mask of an image: ${decoded.problem}`
    } else if (isArray(mask)) alpha = colorKeyAlpha(samples, numbersIn(loader, mask))
    const image = { color, stencil, alpha, matte, smooth }
    return partProblem === undefined ? { image } : { image, partProblem }
  })

// -- Fitting to pixels ----------------------------------------------------------------

/** For each pixel of a stretch, the samples it shows and their weights. */
interface Weights {
  readonly first: Int32Array
  readonly count: Int32Array
  readonly values: Float32Array
  readonly most: number
}

/**
 * How `size` samples spread over the pixels from `from` to `to` show in the pixels from
 * `start` to `end`. Each pixel takes the average of the samples it covers.
 */
const weigh = (
  size: number,
  from: number,
  to: number,
  flipped: boolean,
  start: number,
  end: number,
  smooth: boolean
): Weights => {
  const pixels = end - start
  const scale = size / (to - from)
  const blend = smooth && scale < 1
  const most = blend ? 2 : Math.ceil(scale) + 2
  const first = new Int32Array(pixels)
  const count = new Int32Array(pixels)
  const values = new Float32Array(pixels * most)
  for (let i = 0; i < pixels; i++) {
    let low = (start + i - from) * scale
    let high = low + scale
    if (flipped) [low, high] = [size - high, size - low]
    if (blend) {
      const middle = clamp((low + high) / 2 - 0.5, 0, size - 1)
      const at = clamp(Math.floor(middle), 0, Math.max(0, size - 2))
      first[i] = at
      count[i] = size === 1 ? 1 : 2
      values[i * most] = 1 - (middle - at)
      values[i * most + 1] = middle - at
      continue
    }
    low = clamp(low, 0, size - 1e-6)
    high = clamp(high, low + 1e-9, size)
    const at = Math.floor(low)
    const last = Math.min(size - 1, Math.ceil(high) - 1)
    first[i] = at
    count[i] = Math.min(most, last - at + 1)
    for (let k = 0; k < count[i]!; k++) {
      values[i * most + k] = (Math.min(high, at + k + 1) - Math.max(low, at + k)) / (high - low)
    }
  }
  return { first, count, values, most }
}

/** Resizes a plane to `box`, a part of the pixels it covers. */
const resize = (
  plane: Plane,
  target: Box,
  box: Box,
  flipX: boolean,
  flipY: boolean,
  smooth: boolean
): Plane => {
  const { channels, data } = plane
  const width = box.x1 - box.x0
  const height = box.y1 - box.y0
  // A tall image that gets wider is first made less tall, so that few rows are made wider
  if (plane.width < width && plane.height > height * 4) {
    const columns = { x0: 0, x1: plane.width }
    const low = resize(plane, { ...target, ...columns }, { ...box, ...columns }, false, flipY, smooth)
    const rows = { y0: 0, y1: height }
    return resize(low, { ...target, ...rows }, { ...box, ...rows }, flipX, false, smooth)
  }
  const across = weigh(plane.width, target.x0, target.x1, flipX, box.x0, box.x1, smooth)
  const down = weigh(plane.height, target.y0, target.y1, flipY, box.y0, box.y1, smooth)
  const out = new Uint8ClampedArray(width * height * channels)
  const rows = new Map<number, Float32Array>()
  const scratch = new Float32Array(width * channels)
  const rowOf = (row: number, isShared: boolean): Float32Array => {
    const known = rows.get(row)
    if (known !== undefined) return known
    // Pixels next to each other share only the rows at their edges
    let line: Float32Array | undefined = isShared ? undefined : scratch
    if (isShared && rows.size > 2) {
      const [oldest, reused] = rows.entries().next().value!
      rows.delete(oldest)
      line = reused
    }
    line ??= new Float32Array(width * channels)
    const base = row * plane.width * channels
    for (let x = 0; x < width; x++) {
      const from = base + across.first[x]! * channels
      const n = across.count[x]!
      const w = x * across.most
      for (let c = 0; c < channels; c++) {
        let sum = 0
        for (let k = 0; k < n; k++) sum += data[from + k * channels + c]! * across.values[w + k]!
        line[x * channels + c] = sum
      }
    }
    if (isShared) rows.set(row, line)
    return line
  }
  const total = new Float32Array(width * channels)
  for (let y = 0; y < height; y++) {
    total.fill(0)
    for (let k = 0; k < down.count[y]!; k++) {
      const weight = down.values[y * down.most + k]!
      const line = rowOf(down.first[y]! + k, k === 0 || k >= down.count[y]! - 1)
      for (let i = 0; i < total.length; i++) total[i] = total[i]! + line[i]! * weight
    }
    out.set(total, y * width * channels)
  }
  return { width, height, channels, data: out }
}

/** A plane turned a quarter, so that its rows become columns. */
const transpose = (plane: Plane): Plane => {
  const { channels, data, height, width } = plane
  const out = new Uint8ClampedArray(data.length)
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      for (let c = 0; c < channels; c++) out[(x * height + y) * channels + c] = data[(y * width + x) * channels + c]!
    }
  }
  return { width: height, height: width, channels, data: out }
}

/** Samples a plane at each pixel of a box through a matrix from pixels to the unit square. */
const sampleThrough = (plane: Plane, box: Box, toUnit: Matrix, smooth: boolean): Plane => {
  const width = box.x1 - box.x0
  const height = box.y1 - box.y0
  // Shrink first, so that each pixel needs only the few samples next to it
  const perPixelX = Math.hypot(toUnit[0], toUnit[2]) * plane.width
  const perPixelY = Math.hypot(toUnit[1], toUnit[3]) * plane.height
  const smallWidth = Math.max(1, Math.round(plane.width / Math.max(1, perPixelX)))
  const smallHeight = Math.max(1, Math.round(plane.height / Math.max(1, perPixelY)))
  const whole = { x0: 0, y0: 0, x1: smallWidth, y1: smallHeight }
  const shrunk = smallWidth === plane.width && smallHeight === plane.height
    ? plane
    : resize(plane, whole, whole, false, false, false)
  const { channels, data } = shrunk
  const blend = smooth || perPixelX > 0.99 || perPixelY > 0.99
  const out = new Uint8ClampedArray(width * height * channels)
  let to = 0
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const px = box.x0 + x + 0.5
      const py = box.y0 + y + 0.5
      const u = (toUnit[0] * px + toUnit[2] * py + toUnit[4]) * shrunk.width
      const v = (1 - (toUnit[1] * px + toUnit[3] * py + toUnit[5])) * shrunk.height
      if (!blend) {
        const at = (clamp(Math.floor(v), 0, shrunk.height - 1) * shrunk.width +
          clamp(Math.floor(u), 0, shrunk.width - 1)) * channels
        for (let c = 0; c < channels; c++) out[to++] = data[at + c]!
        continue
      }
      const cu = clamp(u - 0.5, 0, shrunk.width - 1)
      const cv = clamp(v - 0.5, 0, shrunk.height - 1)
      const u0 = Math.floor(cu)
      const v0 = Math.floor(cv)
      const u1 = Math.min(shrunk.width - 1, u0 + 1)
      const v1 = Math.min(shrunk.height - 1, v0 + 1)
      const fu = cu - u0
      const fv = cv - v0
      for (let c = 0; c < channels; c++) {
        const top = data[(v0 * shrunk.width + u0) * channels + c]! * (1 - fu) +
          data[(v0 * shrunk.width + u1) * channels + c]! * fu
        const bottom = data[(v1 * shrunk.width + u0) * channels + c]! * (1 - fu) +
          data[(v1 * shrunk.width + u1) * channels + c]! * fu
        out[to++] = top * (1 - fv) + bottom * fv
      }
    }
  }
  return { width, height, channels, data: out }
}

/** An image as it shows on the page: its colours, or for a stencil its shape. */
export type PlacedImage =
  | { readonly _tag: "Picture"; readonly picture: Picture; readonly shape: Mask | undefined }
  | { readonly _tag: "Stencil"; readonly shape: Mask }

const unitSquare = (): Path => {
  const path = new Path()
  path.rect(0, 0, 1, 1)
  return path
}

/** Fits an image, which fills the unit square of `ctm`, to the pixels inside `clip`. */
export const placeImage = (image: DecodedImage, ctm: Matrix, clip: Box): PlacedImage | undefined => {
  const straight = Math.abs(ctm[1]) + Math.abs(ctm[2]) < 1e-3 * maxStretch(ctm)
  const turned = Math.abs(ctm[0]) + Math.abs(ctm[3]) < 1e-3 * maxStretch(ctm)
  let fit: (plane: Plane) => Plane
  let box: Box
  let shape: Mask | undefined
  if (straight || turned) {
    // Edges go to whole pixels, so that an image cut in strips shows no seams
    const width = straight ? ctm[0] : ctm[2]
    const height = straight ? ctm[3] : ctm[1]
    const x0 = Math.round(Math.min(ctm[4], ctm[4] + width))
    const y0 = Math.round(Math.min(ctm[5], ctm[5] + height))
    const target: Box = {
      x0,
      y0,
      x1: Math.max(x0 + 1, Math.round(Math.max(ctm[4], ctm[4] + width))),
      y1: Math.max(y0 + 1, Math.round(Math.max(ctm[5], ctm[5] + height)))
    }
    box = intersectBoxes(target, clip)
    if (isEmptyBox(box)) return undefined
    // The first row of an image is at the top of the unit square
    fit = straight
      ? (plane) => resize(plane, target, box, width < 0, height > 0, image.smooth)
      : (plane) => resize(transpose(plane), target, box, width > 0, height < 0, image.smooth)
  } else {
    const inverse = invert(ctm)
    if (inverse === undefined) return undefined
    shape = fillPolylines(flatten(unitSquare(), ctm, 1), false, clip)
    if (shape === undefined) return undefined
    box = shape
    fit = (plane) => sampleThrough(plane, box, inverse, image.smooth)
  }

  const color = fit(image.color)
  const width = box.x1 - box.x0
  const pixels = width * (box.y1 - box.y0)
  if (image.stencil) {
    const data = new Uint8Array(pixels)
    for (let i = 0; i < pixels; i++) {
      data[i] = shape === undefined ? color.data[i]! : color.data[i]! * shape.data[i]! / 255
    }
    return { _tag: "Stencil", shape: { ...box, data } }
  }
  const alpha = image.alpha === undefined ? undefined : fit(image.alpha)
  const data = new Uint8ClampedArray(pixels * 4)
  const step = color.channels
  const { matte } = image
  for (let i = 0; i < pixels; i++) {
    const from = i * step
    const to = i * 4
    data[to] = color.data[from]!
    data[to + 1] = color.data[step === 1 ? from : from + 1]!
    data[to + 2] = color.data[step === 1 ? from : from + 2]!
    const a = alpha === undefined ? 255 : alpha.data[i * alpha.channels]!
    data[to + 3] = a
    if (matte !== undefined && a > 0) {
      for (let c = 0; c < 3; c++) data[to + c] = matte[c]! + (data[to + c]! - matte[c]!) * 255 / a
    }
  }
  return { _tag: "Picture", picture: { ...box, data }, shape }
}
