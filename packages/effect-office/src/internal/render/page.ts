/**
 * Draws a page of a PDF file into pixels.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import { OfficeError, Unsupported } from "../../OfficeError.ts"
import {
  decodeStreamData,
  isArray,
  isDict,
  isName,
  isRef,
  isStream,
  type PdfDict,
  type PdfStream,
  type PdfValue,
  ReadLimits
} from "../pdfObjects.ts"
import {
  colorSpaceNames,
  filterNames,
  inlineEntries,
  type Loader,
  type StreamToken,
  tokenizeStream
} from "../pdfText.ts"
import { drawAnnotation } from "./appearances.ts"
import { type ColorSpace, deviceCmyk, deviceGray, deviceRgb, readColorSpace, type Rgb } from "./color.ts"
import { numbersIn, readFunction } from "./functions.ts"
import {
  applyX,
  applyY,
  type Box,
  clamp,
  flatten,
  identity,
  intersectBoxes,
  invert,
  isEmptyBox,
  type Matrix,
  movedBox,
  multiply,
  Path,
  pixelBounds,
  type Polyline
} from "./geometry.ts"
import { type DrawableFont, type FindFont, loadDrawableFont } from "./glyphs.ts"
import { decodeImage, type ImageResult, placeImage } from "./images.ts"
import { type Clip, isBlendMode, type Layer, makeGroup, makeLayer, paint, type Picture, toPicture } from "./layer.ts"
import { fillPolylines, intersectMasks, type Mask } from "./raster.ts"
import { readShading, type Shading } from "./shading.ts"
import { strokePath, type StrokeStyle } from "./stroke.ts"

export interface RenderRequest {
  readonly objects: ReadonlyMap<number, PdfValue>
  readonly pageId: number
  readonly rootId: number | undefined
  readonly resources: PdfValue | undefined
  /** Maps the page's user space to pixels, y growing down. */
  readonly matrix: Matrix
  readonly width: number
  readonly height: number
  /** The colour of the paper, or `undefined` for none. */
  readonly background: Rgb | undefined
  readonly annotations: boolean
  readonly findFont: FindFont | undefined
  /** Fonts read for other pages of the same file. */
  readonly fonts: Map<PdfValue, DrawableFont>
}

export interface RenderedPixels {
  readonly data: Uint8ClampedArray
  readonly problems: ReadonlyArray<string>
}

interface TilingPattern {
  readonly _tag: "Tiling"
  readonly stream: PdfStream
  readonly matrix: Matrix
  readonly colored: boolean
}

interface ShadingPattern {
  readonly _tag: "Shading"
  readonly shading: Shading
  readonly matrix: Matrix
}

type Pattern = TilingPattern | ShadingPattern

interface Paint {
  readonly space: ColorSpace
  readonly rgb: Rgb
  readonly pattern: Pattern | undefined
}

interface State {
  readonly ctm: Matrix
  readonly clip: Clip
  readonly fill: Paint
  readonly stroke: Paint
  readonly line: StrokeStyle
  readonly fillAlpha: number
  readonly strokeAlpha: number
  readonly blend: string
  readonly softMask: Mask | undefined
  readonly alphaIsShape: boolean
  readonly font: DrawableFont | undefined
  readonly fontSize: number
  readonly charSpacing: number
  readonly wordSpacing: number
  readonly scale: number
  readonly leading: number
  readonly rise: number
  readonly textMode: number
}

const black: Paint = { space: deviceGray, rgb: [0, 0, 0], pattern: undefined }
const maxDepth = 24

const matrixIn = (values: ReadonlyArray<number>): Matrix | undefined =>
  values.length === 6 && Arr.every(values, Number.isFinite)
    ? [values[0]!, values[1]!, values[2]!, values[3]!, values[4]!, values[5]!]
    : undefined

/** An operand as a value of the file, for the dictionary of an inline image. */
const toValue = (token: StreamToken): PdfValue => {
  switch (token._tag) {
    case "Number":
      return token.value
    case "Name":
      return { _tag: "Name", value: token.value }
    case "Bytes":
      return { _tag: "String", value: Arr.join(Array.from(token.bytes, (b) => String.fromCharCode(b)), "") }
    case "Array":
      return { _tag: "Array", items: Arr.map(token.items, toValue) }
    case "Dict":
      return { _tag: "Dict", entries: new Map(Arr.map([...token.entries], ([k, v]) => [k, toValue(v)] as const)) }
    case "Op":
      return token.name === "true" ? true : token.name === "false" ? false : null
  }
}

const inlineKeys: Readonly<Record<string, string>> = {
  BPC: "BitsPerComponent",
  CS: "ColorSpace",
  D: "Decode",
  DP: "DecodeParms",
  F: "Filter",
  H: "Height",
  I: "Interpolate",
  IM: "ImageMask",
  W: "Width"
}

const longNames = (value: PdfValue, names: Readonly<Record<string, string>>): PdfValue =>
  isName(value)
    ? { _tag: "Name", value: names[value.value] ?? value.value }
    : isArray(value)
    ? { _tag: "Array", items: Arr.map(value.items, (item) => longNames(item, names)) }
    : value

const inlineStream = (operands: ReadonlyArray<StreamToken>, data: Uint8Array): PdfStream => {
  const entries = new Map<string, PdfValue>()
  const given = [...inlineEntries(operands)]
  const short = new Set(Arr.flatMap(given, ([key]) => inlineKeys[key] === undefined ? [] : [inlineKeys[key]]))
  for (const [key, token] of given) {
    const name = inlineKeys[key] ?? key
    // Where a file gives a key both ways, the short name counts
    if (name === key && short.has(key)) continue
    const value = toValue(token)
    entries.set(
      name,
      name === "Filter"
        ? longNames(value, filterNames)
        : name === "ColorSpace"
        ? longNames(value, colorSpaceNames)
        : value
    )
  }
  return { _tag: "Stream", dict: { _tag: "Dict", entries }, data }
}

export const renderPage = (request: RenderRequest): Effect.Effect<RenderedPixels, OfficeError> =>
  Effect.gen(function*() {
    const { objects } = request
    const { maxPageItems, maxStreamBytes } = yield* ReadLimits
    const problems = new Set<string>()
    const resolve = (value: PdfValue | undefined): PdfValue | undefined => {
      let current = value
      for (let i = 0; i < 32 && isRef(current); i++) current = objects.get(current.id)
      return isRef(current) ? undefined : current
    }
    /** What a stream holds. One that is damaged should not lose the rest of the page. */
    const contentIn = (stream: PdfStream): Effect.Effect<Uint8Array> =>
      decodeStreamData(stream).pipe(
        Effect.catch((error) => {
          problems.add(`a part of the page that cannot be read (${error.message})`)
          return Effect.succeed(new Uint8Array())
        })
      )
    const loader: Loader = { resolve, decode: contentIn }
    const entry = (value: PdfValue | undefined, key: string): PdfValue | undefined =>
      isDict(value)
        ? resolve(value.entries.get(key))
        : isStream(value)
        ? resolve(value.dict.entries.get(key))
        : undefined
    const raw = (value: PdfValue | undefined, key: string): PdfValue | undefined =>
      isDict(value) ? value.entries.get(key) : isStream(value) ? value.dict.entries.get(key) : undefined

    /** A font that a page takes from the pages above it, though it has resources of its own. */
    const fontAbove = (name: string): PdfValue | undefined => {
      let node = entry(resolve(objects.get(request.pageId)), "Parent")
      for (let depth = 0; depth < 32 && node !== undefined; depth++) {
        const font = raw(entry(entry(node, "Resources"), "Font"), name)
        if (font !== undefined) return font
        node = entry(node, "Parent")
      }
      return undefined
    }

    const { fonts } = request
    const images = new Map<PdfValue, ImageResult>()
    let imageBytes = 0
    let items = 0
    let contentSize = 0
    const pageBox: Box = { x0: 0, y0: 0, x1: request.width, y1: request.height }

    const tooLarge = (what: string) =>
      OfficeError.make({
        reason: Unsupported.make({ message: `A PDF page draws ${what}. Raise Pdf.ReadLimits to draw it` })
      })
    const countItem = Effect.suspend(() => {
      if (++items > maxPageItems) {
        return Effect.fail(tooLarge(`more than ${maxPageItems} shapes, characters and images`))
      }
      // A page can take long, so others get their turn and it can be stopped
      return items % 512 === 0 ? Effect.yieldNow : Effect.void
    })

    // -- Layers of the document that are switched off ------------------------------------

    const hiddenGroups = new Set<PdfValue>()
    const catalog = request.rootId === undefined ? undefined : resolve(objects.get(request.rootId))
    const layers = entry(catalog, "OCProperties")
    const settings = entry(layers, "D")
    const groupsIn = (value: PdfValue | undefined): ReadonlyArray<PdfValue> =>
      isArray(value) ? Arr.flatMap(value.items, (item) => [resolve(item) ?? null]) : []
    const baseState = entry(settings, "BaseState")
    if (isName(baseState) && baseState.value === "OFF") {
      for (const group of groupsIn(entry(layers, "OCGs"))) hiddenGroups.add(group)
      for (const group of groupsIn(entry(settings, "ON"))) hiddenGroups.delete(group)
    }
    for (const group of groupsIn(entry(settings, "OFF"))) hiddenGroups.add(group)
    const isHidden = (value: PdfValue | undefined): boolean => {
      const group = resolve(value)
      if (!isDict(group) || hiddenGroups.size === 0) return false
      const type = entry(group, "Type")
      if (!isName(type) || type.value !== "OCMD") return hiddenGroups.has(group)
      const membersValue = entry(group, "OCGs")
      const members = isDict(membersValue) ? [membersValue] : Arr.filter(groupsIn(membersValue), isDict)
      if (members.length === 0) return false
      const policy = entry(group, "P")
      switch (isName(policy) ? policy.value : "AnyOn") {
        case "AllOn":
          return Arr.some(members, (member) => hiddenGroups.has(member))
        case "AnyOff":
          return !Arr.some(members, (member) => hiddenGroups.has(member))
        case "AllOff":
          return !Arr.every(members, (member) => hiddenGroups.has(member))
        default:
          return Arr.every(members, (member) => hiddenGroups.has(member))
      }
    }

    // -- Painting ------------------------------------------------------------------------

    /** Paints a shape in a colour or a pattern. */
    const paintShape = (
      layer: Layer,
      state: State,
      shape: Mask | undefined,
      color: Paint,
      alpha: number,
      base: Matrix
    ): Effect.Effect<void, OfficeError> => {
      if (shape === undefined || isEmptyBox(intersectBoxes(shape, state.clip.box))) return Effect.void
      const options = {
        clip: state.clip,
        softMask: state.softMask,
        alpha,
        blend: state.blend,
        alphaIsShape: state.alphaIsShape
      }
      const { pattern } = color
      if (pattern === undefined) {
        paint(layer, shape, color.rgb, options)
        return Effect.void
      }
      const box = intersectBoxes(shape, state.clip.box)
      if (pattern._tag === "Shading") {
        paint(layer, shape, pattern.shading(box, multiply(pattern.matrix, base), true), options)
        return Effect.void
      }
      // A pattern can lead back to itself
      if (openTiles.has(pattern.stream) || openTiles.size >= maxDepth) return Effect.void
      openTiles.add(pattern.stream)
      return Effect.map(tile(pattern, color.rgb, box, base), (picture) => {
        openTiles.delete(pattern.stream)
        if (picture !== undefined) paint(layer, shape, picture, options)
      })
    }

    const cells = new Map<string, Layer>()
    const openTiles = new Set<PdfStream>()
    const patternIds = new Map<PdfStream, number>()

    /** The pixels a tiling pattern shows in a box. */
    const tile = (
      pattern: TilingPattern,
      rgb: Rgb,
      box: Box,
      base: Matrix
    ): Effect.Effect<Picture | undefined, OfficeError> =>
      Effect.gen(function*() {
        const { stream } = pattern
        const m = multiply(pattern.matrix, base)
        const inverse = invert(m)
        const [bx0 = 0, by0 = 0, bx1 = 0, by1 = 0] = numbersIn(loader, raw(stream, "BBox"))
        const stepXValue = entry(stream, "XStep")
        const stepYValue = entry(stream, "YStep")
        const stepX = Math.abs(typeof stepXValue === "number" && stepXValue !== 0 ? stepXValue : bx1 - bx0)
        const stepY = Math.abs(typeof stepYValue === "number" && stepYValue !== 0 ? stepYValue : by1 - by0)
        if (inverse === undefined || !(stepX > 0) || !(stepY > 0) || !(bx1 > bx0) || !(by1 > by0)) return undefined
        const color: Paint | undefined = pattern.colored ? undefined : { space: deviceRgb, rgb, pattern: undefined }
        const data = yield* contentIn(stream)
        const resources = raw(stream, "Resources")
        const draw = (layer: Layer, matrix: Matrix) => {
          const path = new Path()
          path.rect(bx0, by0, bx1 - bx0, by1 - by0)
          const state = initialState(matrix, layer)
          return run(
            data,
            resources,
            {
              ...state,
              clip: clipTo(state.clip, flatten(path, matrix, 1), false),
              fill: color ?? state.fill,
              stroke: color ?? state.stroke
            },
            layer,
            { base: matrix, depth: 1, forms: new Set([stream]), plain: color !== undefined }
          )
        }

        // The tiles that reach into the box
        const corners = movedBox(inverse, box.x0, box.y0, box.x1, box.y1)
        const i0 = Math.floor((corners.x0 - bx1) / stepX)
        const i1 = Math.ceil((corners.x1 - bx0) / stepX)
        const j0 = Math.floor((corners.y0 - by1) / stepY)
        const j1 = Math.ceil((corners.y1 - by0) / stepY)
        if ((i1 - i0 + 1) * (j1 - j0 + 1) <= 9) {
          const layer = makeLayer(box)
          for (let j = j0; j <= j1; j++) {
            for (let i = i0; i <= i1; i++) yield* draw(layer, multiply([1, 0, 0, 1, i * stepX, j * stepY], m))
          }
          return toPicture(layer)
        }

        // Many tiles: draw one, then repeat its pixels
        const width = clamp(Math.round(Math.hypot(m[0], m[1]) * stepX), 1, 4096)
        const height = clamp(Math.round(Math.hypot(m[2], m[3]) * stepY), 1, 4096)
        if (!patternIds.has(stream)) patternIds.set(stream, patternIds.size)
        const key = `${patternIds.get(stream)} ${width} ${height} ${
          pattern.colored ? "" : Arr.join(Arr.map(rgb, String), ",")
        }`
        let cell = cells.get(key)
        if (cell === undefined) {
          const layer = makeLayer({ x0: 0, y0: 0, x1: width, y1: height })
          const toCell: Matrix = [width / stepX, 0, 0, height / stepY, -bx0 * width / stepX, -by0 * height / stepY]
          // A tile larger than its step lies over its neighbours
          const overX = Math.min(3, Math.ceil((bx1 - bx0) / stepX - 1e-6) - 1)
          const overY = Math.min(3, Math.ceil((by1 - by0) / stepY - 1e-6) - 1)
          for (let j = -overY; j <= 0; j++) {
            for (let i = -overX; i <= 0; i++) yield* draw(layer, multiply([1, 0, 0, 1, i * stepX, j * stepY], toCell))
          }
          cell = layer
          toPicture(cell)
          cells.set(key, cell)
        }
        const out = new Uint8ClampedArray((box.x1 - box.x0) * (box.y1 - box.y0) * 4)
        let to = 0
        for (let y = box.y0; y < box.y1; y++) {
          for (let x = box.x0; x < box.x1; x++, to += 4) {
            const u = (applyX(inverse, x + 0.5, y + 0.5) - bx0) / stepX
            const v = (applyY(inverse, x + 0.5, y + 0.5) - by0) / stepY
            const column = Math.min(width - 1, Math.floor((u - Math.floor(u)) * width))
            const row = Math.min(height - 1, Math.floor((v - Math.floor(v)) * height))
            const from = (row * width + column) * 4
            out[to] = cell.data[from]!
            out[to + 1] = cell.data[from + 1]!
            out[to + 2] = cell.data[from + 2]!
            out[to + 3] = cell.data[from + 3]!
          }
        }
        return { ...box, data: out }
      })

    const clipTo = (clip: Clip, lines: ReadonlyArray<Polyline>, evenOdd: boolean): Clip => {
      const nothing: Clip = { box: { x0: 0, y0: 0, x1: 0, y1: 0 }, mask: undefined }
      const mask = fillPolylines(lines, evenOdd, clip.box)
      if (mask === undefined) return nothing
      // A clip along whole pixels needs no mask
      if (clip.mask === undefined && mask.data.every((cover) => cover === 255)) {
        return { box: boxOf(mask), mask: undefined }
      }
      const both = clip.mask === undefined ? mask : intersectMasks(mask, clip.mask)
      return { box: boxOf(both), mask: both }
    }

    const initialState = (ctm: Matrix, box: Box): State => ({
      ctm,
      clip: { box: boxOf(box), mask: undefined },
      fill: black,
      stroke: black,
      line: { width: 1, cap: 0, join: 0, miterLimit: 10, dash: [], dashPhase: 0 },
      fillAlpha: 1,
      strokeAlpha: 1,
      blend: "Normal",
      softMask: undefined,
      alphaIsShape: false,
      font: undefined,
      fontSize: 1,
      charSpacing: 0,
      wordSpacing: 0,
      scale: 1,
      leading: 0,
      rise: 0,
      textMode: 0
    })

    // -- Content streams -----------------------------------------------------------------

    interface Context {
      /** The matrix patterns are placed by: that of the page or form around them. */
      readonly base: Matrix
      readonly depth: number
      readonly forms: ReadonlySet<PdfValue>
      /** Whether colours are set from outside, as for uncoloured patterns and some Type 3 glyphs. */
      readonly plain: boolean
    }

    const blending = new Map<PdfValue, boolean>()

    /** Whether anything a form's resources hold blends with what is under it. */
    const usesBlending = (value: PdfValue | undefined): boolean => {
      const resources = resolve(value)
      if (!isDict(resources)) return false
      const known = blending.get(resources)
      if (known !== undefined) return known
      // Forms can hold each other
      blending.set(resources, false)
      const states = entry(resources, "ExtGState")
      const objectsIn = entry(resources, "XObject")
      const found = (isDict(states) &&
        Arr.some([...states.entries.values()], (state) => blendOf(entry(resolve(state), "BM")) !== "Normal")) ||
        (isDict(objectsIn) &&
          Arr.some([...objectsIn.entries.values()], (item) => usesBlending(raw(resolve(item), "Resources"))))
      blending.set(resources, found)
      return found
    }

    const blendOf = (value: PdfValue | undefined): string => {
      const names = isArray(value) ? Arr.map(value.items, resolve) : [value]
      for (const name of names) if (isName(name) && isBlendMode(name.value)) return name.value
      return "Normal"
    }

    const drawForm = (
      form: PdfStream,
      parent: State,
      layer: Layer,
      context: Context,
      inherited: PdfValue | undefined
    ): Effect.Effect<void, OfficeError> =>
      Effect.gen(function*() {
        if (context.depth >= maxDepth || context.forms.has(form)) return
        const matrix = matrixIn(numbersIn(loader, raw(form, "Matrix"))) ?? identity
        const ctm = multiply(matrix, parent.ctm)
        const bbox = numbersIn(loader, raw(form, "BBox"))
        let { clip } = parent
        if (bbox.length === 4) {
          const path = new Path()
          path.rect(bbox[0]!, bbox[1]!, bbox[2]! - bbox[0]!, bbox[3]! - bbox[1]!)
          clip = clipTo(clip, flatten(path, ctm, 1), false)
        }
        if (isEmptyBox(clip.box)) return
        const data = yield* contentIn(form)
        const resources = raw(form, "Resources") ?? inherited
        const inner: Context = {
          ...context,
          base: ctm,
          depth: context.depth + 1,
          forms: new Set([...context.forms, form])
        }
        const group = entry(form, "Group")
        const kind = entry(group, "S")
        if (!isName(kind) || kind.value !== "Transparency") {
          return yield* run(data, resources, { ...parent, ctm, clip }, layer, inner)
        }
        const fresh: State = {
          ...parent,
          ctm,
          clip,
          fillAlpha: 1,
          strokeAlpha: 1,
          blend: "Normal",
          softMask: undefined,
          alphaIsShape: false
        }
        const isolated = entry(group, "I") === true
        const knockout = entry(group, "K") === true
        const inKnockout = layer.group?.knockout === true
        const blending = usesBlending(resources)
        const apart = parent.fillAlpha < 1 || parent.blend !== "Normal" || parent.softMask !== undefined ||
          (isolated && blending) || knockout || inKnockout
        if (!apart) return yield* run(data, resources, fresh, layer, inner)
        // A group without blending looks the same whatever is under it
        const own = knockout || layer.group !== undefined || (blending && !isolated)
          ? makeGroup(clip.box, layer, isolated || !blending, knockout)
          : makeLayer(clip.box)
        yield* run(data, resources, { ...fresh, clip: { box: clip.box, mask: undefined } }, own, inner)
        paint(layer, undefined, toPicture(own), {
          clip,
          softMask: parent.softMask,
          alpha: parent.fillAlpha,
          blend: parent.blend,
          alphaIsShape: parent.alphaIsShape
        })
      })

    const readSoftMask = (
      value: PdfDict,
      state: State,
      context: Context,
      resources: PdfValue | undefined
    ): Effect.Effect<Mask | undefined, OfficeError> =>
      Effect.gen(function*() {
        const form = entry(value, "G")
        const { box } = state.clip
        if (!isStream(form) || isEmptyBox(box)) return undefined
        const kind = entry(value, "S")
        const byLight = isName(kind) && kind.value === "Luminosity"
        const layer = makeLayer(box)
        let backdrop: Rgb = [0, 0, 0]
        if (byLight) {
          const group = entry(form, "Group")
          const space = yield* readColorSpace(loader, raw(group, "CS"), undefined)
          const values = numbersIn(loader, raw(value, "BC"))
          // Black ink prints as a dark grey, but in a mask it hides all
          if (space?.name === "DeviceCMYK" && values.length === 4) {
            const [c, m, y, k] = values as [number, number, number, number]
            const light = 255 * (1 - Math.min(1, 0.3 * c + 0.59 * m + 0.11 * y + k))
            backdrop = [light, light, light]
          } else if (space !== undefined && values.length === space.components) backdrop = space.toRgb(values)
        }
        const start = initialState(state.ctm, layer)
        yield* drawForm(form, start, layer, { ...context, depth: context.depth + 1 }, resources)
        const transferValue = raw(value, "TR")
        const transfer = transferValue === undefined ? undefined : yield* readFunction(loader, transferValue)
        const table = new Uint8Array(256)
        for (let i = 0; i < 256; i++) {
          table[i] = transfer === undefined ? i : Math.round(clamp(transfer([i / 255])[0] ?? 0, 0, 1) * 255)
        }
        const data = new Uint8Array((box.x1 - box.x0) * (box.y1 - box.y0))
        for (let i = 0; i < data.length; i++) {
          const at = i * 4
          const alpha = layer.data[at + 3]!
          if (!byLight) {
            data[i] = table[alpha]!
            continue
          }
          const rest = 1 - alpha / 255
          const light = 0.3 * (layer.data[at]! + backdrop[0] * rest) +
            0.59 * (layer.data[at + 1]! + backdrop[1] * rest) +
            0.11 * (layer.data[at + 2]! + backdrop[2] * rest)
          data[i] = table[Math.min(255, Math.round(light))]!
        }
        return { ...boxOf(box), data }
      })

    const drawImage = (
      stream: PdfStream,
      state: State,
      layer: Layer,
      context: Context,
      spaces: PdfValue | undefined
    ): Effect.Effect<void, OfficeError> =>
      Effect.gen(function*() {
        const bounds = pixelBounds(state.ctm, 0, 0, 1, 1)
        if (isEmptyBox(intersectBoxes({ ...bounds, x1: bounds.x1 + 1, y1: bounds.y1 + 1 }, state.clip.box))) return
        let result = images.get(stream)
        if (result === undefined) {
          result = yield* decodeImage({ resolve, decode: decodeStreamData }, stream, spaces).pipe(
            // One damaged image should not lose the page
            Effect.catch((error) => Effect.succeed({ problem: `an image that cannot be read (${error.message})` }))
          )
          const size = "image" in result ? result.image.color.data.length : 0
          if (imageBytes + size < 128 * 1024 * 1024) {
            imageBytes += size
            images.set(stream, result)
          }
        }
        if ("problem" in result) {
          problems.add(result.problem)
          return
        }
        if (result.maskProblem !== undefined) problems.add(`the mask of an image: ${result.maskProblem}`)
        const placed = placeImage(result.image, state.ctm, state.clip.box)
        if (placed === undefined) return
        if (placed._tag === "Stencil") {
          return yield* paintShape(layer, state, placed.shape, state.fill, state.fillAlpha, context.base)
        }
        paint(layer, placed.shape, placed.picture, {
          clip: state.clip,
          softMask: state.softMask,
          alpha: state.fillAlpha,
          blend: state.blend,
          alphaIsShape: state.alphaIsShape
        })
      })

    const run = (
      data: Uint8Array,
      resourcesValue: PdfValue | undefined,
      initial: State,
      layer: Layer,
      context: Context
    ): Effect.Effect<void, OfficeError> =>
      Effect.gen(function*() {
        contentSize += data.length
        if (contentSize > maxStreamBytes) return yield* tooLarge(`more than ${maxStreamBytes} bytes of content`)
        const resources = resolve(resourcesValue)
        const spaces = entry(resources, "ColorSpace")
        const stack: Array<State> = []
        const marks: Array<boolean> = []
        let hidden = 0
        let state = initial
        let path = new Path()
        let pendingClip: "nonzero" | "evenodd" | undefined
        let textClip: Array<Polyline> | undefined
        let tm: Matrix = identity
        let lineMatrix: Matrix = identity
        let operands: Array<StreamToken> = []
        let inInlineImage = false
        let { plain } = context

        const num = (i: number): number => {
          const token = operands[i]
          return token?._tag === "Number" ? token.value : 0
        }
        const nameAt = (i: number): string | undefined => {
          const token = operands[i]
          return token?._tag === "Name" ? token.value : undefined
        }
        const numbers = (): ReadonlyArray<number> =>
          Arr.flatMap(operands, (token) => token._tag === "Number" ? [token.value] : [])
        const update = (patch: Partial<State>) => {
          state = { ...state, ...patch }
        }
        const setColor = (which: "fill" | "stroke", space: ColorSpace, values: ReadonlyArray<number>) => {
          if (plain) return
          const padded = values.length >= space.components
            ? values
            : [...values, ...space.initial.slice(values.length)]
          update({ [which]: { space, rgb: space.toRgb(padded), pattern: undefined } })
        }

        const fillPath = (evenOdd: boolean) =>
          Effect.gen(function*() {
            const lines = flatten(path, state.ctm, 1)
            // Filled lines are painted by themselves, as they would cut into other shapes
            for (const shapes of [lines, Arr.flatMap(lines, thinShape)]) {
              const shape = fillPolylines(shapes, evenOdd && shapes === lines, state.clip.box)
              yield* paintShape(layer, state, shape, state.fill, state.fillAlpha, context.base)
            }
          })
        const strokeShape = (outline: Path, m: Matrix, line: StrokeStyle) =>
          fillPolylines(strokePath(outline, m, line), false, state.clip.box)
        const finishPath = () => {
          if (pendingClip !== undefined) {
            update({ clip: clipTo(state.clip, flatten(path, state.ctm, 1), pendingClip === "evenodd") })
            pendingClip = undefined
          }
          path = new Path()
        }
        const paintPath = (fill: "nonzero" | "evenodd" | undefined, stroke: boolean) =>
          Effect.gen(function*() {
            if (hidden === 0 && !path.isEmpty) {
              yield* countItem
              if (fill !== undefined) yield* fillPath(fill === "evenodd")
              if (stroke) {
                yield* paintShape(
                  layer,
                  state,
                  strokeShape(path, state.ctm, state.line),
                  state.stroke,
                  state.strokeAlpha,
                  context.base
                )
              }
            }
            finishPath()
          })

        const moveLine = (tx: number, ty: number) => {
          lineMatrix = multiply([1, 0, 0, 1, tx, ty], lineMatrix)
          tm = lineMatrix
        }
        const advance = (amount: number) => {
          const vertical = state.font?.vertical !== undefined
          tm = multiply([1, 0, 0, 1, vertical ? 0 : amount * state.scale, vertical ? amount : 0], tm)
        }

        const show = (bytes: Uint8Array) =>
          Effect.gen(function*() {
            const drawable = state.font
            if (drawable === undefined) return
            const { font, type3, vertical } = drawable
            for (const [code, length] of font.codes(bytes)) {
              yield* countItem
              const down = vertical?.(code)
              const size = state.fontSize
              const place = multiply(
                [size * state.scale, 0, 0, size, 0, state.rise],
                multiply(tm, state.ctm)
              )
              const mode = state.textMode
              if (type3 !== undefined) {
                const procedure = type3.procedure(code)
                if (
                  procedure !== undefined && hidden === 0 && mode !== 3 && context.depth < maxDepth &&
                  !context.forms.has(procedure)
                ) {
                  const glyphData = yield* contentIn(procedure)
                  yield* run(
                    glyphData,
                    type3.resources ?? resourcesValue,
                    { ...state, ctm: multiply(type3.matrix, place), stroke: state.fill },
                    layer,
                    {
                      base: context.base,
                      depth: context.depth + 1,
                      forms: new Set([...context.forms, procedure]),
                      plain
                    }
                  )
                }
              } else {
                const glyph = drawable.glyph(code)
                const problem = drawable.problem(code)
                if (problem !== undefined) problems.add(problem)
                if (glyph !== undefined && !glyph.path.isEmpty) {
                  const shifted = down === undefined ? place : multiply([1, 0, 0, 1, -down.x, -down.y], place)
                  const m = multiply(glyph.matrix, shifted)
                  if (hidden === 0 && mode !== 3 && mode !== 7) {
                    const strokes = mode === 1 || mode === 2 || mode === 5 || mode === 6
                    const { x0, x1, y0, y1 } = glyph.path.bounds
                    const isShown = !isEmptyBox(intersectBoxes(pixelBounds(m, x0, y0, x1, y1), state.clip.box))
                    if (mode !== 1 && mode !== 5 && isShown) {
                      yield* paintShape(
                        layer,
                        state,
                        fillPolylines(flatten(glyph.path, m, 1), false, state.clip.box),
                        state.fill,
                        state.fillAlpha,
                        context.base
                      )
                    }
                    if (strokes) {
                      // The line width is in user space, whatever the size of the text
                      const inverse = invert(state.ctm)
                      if (inverse !== undefined) {
                        const outline = new Path()
                        outline.add(glyph.path, multiply(m, inverse))
                        yield* paintShape(
                          layer,
                          state,
                          strokeShape(outline, state.ctm, state.line),
                          state.stroke,
                          state.strokeAlpha,
                          context.base
                        )
                      }
                    }
                  }
                  if (mode >= 4) {
                    textClip ??= []
                    for (const line of flatten(glyph.path, m, 1)) textClip.push(line)
                  }
                }
              }
              const spacing = state.charSpacing + (length === 1 && code === 32 ? state.wordSpacing : 0)
              advance(down === undefined ? font.width(code) * size + spacing : down.advance * size + spacing)
            }
          })

        const setPattern = (which: "fill" | "stroke") =>
          Effect.gen(function*() {
            const name = nameAt(operands.length - 1)
            const { space } = state[which]
            if (name === undefined || plain) return
            const value = entry(entry(resources, "Pattern"), name)
            const type = entry(value, "PatternType")
            const matrix = matrixIn(numbersIn(loader, raw(value, "Matrix"))) ?? identity
            let pattern: Pattern | undefined
            let rgb: Rgb = state[which].rgb
            if (type === 1 && isStream(value)) {
              const colored = entry(value, "PaintType") !== 2
              if (!colored && space.under !== undefined) rgb = space.under.toRgb(numbers())
              pattern = { _tag: "Tiling", stream: value, matrix, colored }
            } else if (type === 2) {
              const shading = yield* readShading(loader, raw(value, "Shading"), spaces)
              if (shading !== undefined) pattern = { _tag: "Shading", shading, matrix }
            }
            if (pattern === undefined) problems.add("a pattern that cannot be read")
            else update({ [which]: { space, rgb, pattern } })
          })

        const applyGraphicsState = (dict: PdfDict) =>
          Effect.gen(function*() {
            for (const [key, unresolved] of dict.entries) {
              const value = resolve(unresolved)
              if (typeof value === "number") {
                if (key === "LW") update({ line: { ...state.line, width: value } })
                else if (key === "LC") update({ line: { ...state.line, cap: value } })
                else if (key === "LJ") update({ line: { ...state.line, join: value } })
                else if (key === "ML") update({ line: { ...state.line, miterLimit: value } })
                else if (key === "CA") update({ strokeAlpha: clamp(value, 0, 1) })
                else if (key === "ca") update({ fillAlpha: clamp(value, 0, 1) })
              } else if (key === "D" && isArray(value)) {
                update({
                  line: {
                    ...state.line,
                    dash: numbersIn(loader, value.items[0]),
                    dashPhase: typeof value.items[1] === "number" ? value.items[1] : 0
                  }
                })
              } else if (key === "AIS") update({ alphaIsShape: value === true })
              else if (key === "BM") update({ blend: blendOf(value) })
              else if (key === "Font" && isArray(value)) {
                const font = yield* fontOf(value.items[0])
                update({ font, fontSize: typeof value.items[1] === "number" ? value.items[1] : 1 })
              } else if (key === "SMask") {
                const softMask = isDict(value) ? yield* readSoftMask(value, state, context, resourcesValue) : undefined
                update({ softMask })
              }
            }
          })

        const fontOf = (ref: PdfValue | undefined) =>
          Effect.gen(function*() {
            const key = resolve(ref) ?? null
            const known = fonts.get(key)
            if (known !== undefined) return known
            const font = yield* loadDrawableFont(loader, ref, request.findFont)
            // Keeps the memory of long documents with fonts for every page in bounds
            if (fonts.size >= 128) fonts.clear()
            fonts.set(key, font)
            return font
          })

        for (const token of tokenizeStream(data)) {
          // true, false and null read as operators; inside an inline image dictionary they are values
          if (
            token._tag !== "Op" || (inInlineImage && token.name !== "ID") || token.name === "true" ||
            token.name === "false"
          ) {
            operands.push(token)
            continue
          }
          switch (token.name) {
            // Graphics state
            case "q":
              stack.push(state)
              break
            case "Q":
              state = stack.pop() ?? state
              break
            case "cm": {
              const m = matrixIn(numbers())
              if (m !== undefined) update({ ctm: multiply(m, state.ctm) })
              break
            }
            case "w":
              update({ line: { ...state.line, width: Math.abs(num(0)) } })
              break
            case "J":
              update({ line: { ...state.line, cap: num(0) } })
              break
            case "j":
              update({ line: { ...state.line, join: num(0) } })
              break
            case "M":
              update({ line: { ...state.line, miterLimit: num(0) } })
              break
            case "d": {
              const list = operands[0]
              if (list?._tag === "Array") {
                update({
                  line: {
                    ...state.line,
                    dash: Arr.flatMap(list.items, (item) => item._tag === "Number" ? [item.value] : []),
                    dashPhase: num(1)
                  }
                })
              }
              break
            }
            case "gs": {
              const value = entry(entry(resources, "ExtGState"), nameAt(0) ?? "")
              if (isDict(value)) yield* applyGraphicsState(value)
              break
            }

            // Paths
            case "m":
              path.move(num(0), num(1))
              break
            case "l":
              path.line(num(0), num(1))
              break
            case "c":
              path.cubic(num(0), num(1), num(2), num(3), num(4), num(5))
              break
            case "v":
              path.cubic(path.x, path.y, num(0), num(1), num(2), num(3))
              break
            case "y":
              path.cubic(num(0), num(1), num(2), num(3), num(2), num(3))
              break
            case "h":
              path.close()
              break
            case "re":
              path.rect(num(0), num(1), num(2), num(3))
              break
            case "S":
              yield* paintPath(undefined, true)
              break
            case "s":
              path.close()
              yield* paintPath(undefined, true)
              break
            case "f":
            case "F":
              yield* paintPath("nonzero", false)
              break
            case "f*":
              yield* paintPath("evenodd", false)
              break
            case "B":
              yield* paintPath("nonzero", true)
              break
            case "B*":
              yield* paintPath("evenodd", true)
              break
            case "b":
              path.close()
              yield* paintPath("nonzero", true)
              break
            case "b*":
              path.close()
              yield* paintPath("evenodd", true)
              break
            case "n":
              finishPath()
              break
            case "W":
              pendingClip = "nonzero"
              break
            case "W*":
              pendingClip = "evenodd"
              break

            // Colours
            case "g":
              setColor("fill", deviceGray, numbers())
              break
            case "G":
              setColor("stroke", deviceGray, numbers())
              break
            case "rg":
              setColor("fill", deviceRgb, numbers())
              break
            case "RG":
              setColor("stroke", deviceRgb, numbers())
              break
            case "k":
              setColor("fill", deviceCmyk, numbers())
              break
            case "K":
              setColor("stroke", deviceCmyk, numbers())
              break
            case "cs":
            case "CS": {
              const space = yield* readColorSpace(loader, { _tag: "Name", value: nameAt(0) ?? "" }, spaces)
              if (space !== undefined) setColor(token.name === "cs" ? "fill" : "stroke", space, space.initial)
              break
            }
            case "sc":
            case "scn":
            case "SC":
            case "SCN": {
              const which = token.name === "sc" || token.name === "scn" ? "fill" : "stroke"
              if (operands[operands.length - 1]?._tag === "Name") yield* setPattern(which)
              else setColor(which, state[which].space, numbers())
              break
            }
            case "sh": {
              if (hidden > 0) break
              yield* countItem
              const value = raw(entry(resources, "Shading"), nameAt(0) ?? "")
              const shading = yield* readShading(loader, value, spaces)
              if (shading === undefined) problems.add("a shading that cannot be read")
              else if (!isEmptyBox(state.clip.box)) {
                paint(layer, undefined, shading(state.clip.box, state.ctm, false), {
                  clip: state.clip,
                  softMask: state.softMask,
                  alpha: state.fillAlpha,
                  blend: state.blend,
                  alphaIsShape: state.alphaIsShape
                })
              }
              break
            }

            // Text
            case "BT":
              tm = identity
              lineMatrix = identity
              break
            case "ET":
              if (textClip !== undefined) {
                update({ clip: clipTo(state.clip, textClip, false) })
                textClip = undefined
              }
              break
            case "Tc":
              update({ charSpacing: num(0) })
              break
            case "Tw":
              update({ wordSpacing: num(0) })
              break
            case "Tz":
              update({ scale: num(0) / 100 })
              break
            case "TL":
              update({ leading: num(0) })
              break
            case "Ts":
              update({ rise: num(0) })
              break
            case "Tr":
              update({ textMode: num(0) })
              break
            case "Tf": {
              const fontDict = entry(resources, "Font")
              const name = nameAt(0) ?? ""
              const font = yield* fontOf(raw(fontDict, name) ?? fontAbove(name))
              update({ font, fontSize: num(1) })
              break
            }
            case "Td":
              moveLine(num(0), num(1))
              break
            case "TD":
              update({ leading: -num(1) })
              moveLine(num(0), num(1))
              break
            case "Tm": {
              const m = matrixIn(numbers())
              if (m !== undefined) {
                tm = m
                lineMatrix = m
              }
              break
            }
            case "T*":
              moveLine(0, -state.leading)
              break
            case "Tj": {
              const text = operands[0]
              if (text?._tag === "Bytes") yield* show(text.bytes)
              break
            }
            case "'":
            case "\"": {
              if (token.name === "\"") update({ wordSpacing: num(0), charSpacing: num(1) })
              moveLine(0, -state.leading)
              const text = operands[operands.length - 1]
              if (text?._tag === "Bytes") yield* show(text.bytes)
              break
            }
            case "TJ": {
              const list = operands[0]
              if (list?._tag !== "Array") break
              for (const item of list.items) {
                if (item._tag === "Bytes") yield* show(item.bytes)
                else if (item._tag === "Number") advance(-item.value / 1000 * state.fontSize)
              }
              break
            }
            // A Type 3 glyph that gives only its shape takes the colour of the text
            case "d1":
              plain = true
              break

            // Images and forms
            case "BI":
              inInlineImage = true
              break
            case "ID": {
              inInlineImage = false
              if (hidden > 0) break
              yield* countItem
              yield* drawImage(inlineStream(operands, token.data ?? new Uint8Array()), state, layer, context, spaces)
              break
            }
            case "Do": {
              const value = entry(entry(resources, "XObject"), nameAt(0) ?? "")
              if (!isStream(value) || hidden > 0 || isHidden(raw(value, "OC"))) break
              yield* countItem
              const subtype = entry(value, "Subtype")
              if (!isName(subtype)) break
              if (subtype.value === "Image") yield* drawImage(value, state, layer, context, spaces)
              else if (subtype.value === "Form") {
                yield* drawForm(value, state, layer, { ...context, plain }, resourcesValue)
              }
              break
            }

            // Marked content, which can belong to a layer that is switched off
            case "BMC":
            case "BDC": {
              const name = nameAt(1)
              const off = nameAt(0) === "OC" && name !== undefined &&
                isHidden(raw(entry(resources, "Properties"), name))
              marks.push(off)
              if (off) hidden++
              break
            }
            case "EMC":
              if (marks.pop() === true) hidden--
              break
          }
          operands = []
        }
      })

    // -- The page ------------------------------------------------------------------------

    const page = resolve(objects.get(request.pageId))
    const resources = raw(page, "Resources") ?? request.resources
    const paper = makeLayer(pageBox)
    if (request.background !== undefined) {
      const [r, g, b] = request.background
      for (let i = 0; i < paper.data.length; i += 4) {
        paper.data[i] = r
        paper.data[i + 1] = g
        paper.data[i + 2] = b
        paper.data[i + 3] = 255
      }
    }
    // A page is a transparency group of its own, whose objects do not blend with the paper
    const layer = usesBlending(resources) ? makeLayer(pageBox) : paper
    const contents = entry(page, "Contents")
    const chunks: Array<Uint8Array> = []
    for (const part of isArray(contents) ? contents.items : [contents]) {
      const stream = resolve(part)
      if (!isStream(stream)) continue
      const bytes = yield* contentIn(stream)
      chunks.push(bytes, new Uint8Array([0x0a]))
    }
    const start = initialState(request.matrix, pageBox)
    const context: Context = { base: request.matrix, depth: 0, forms: new Set(), plain: false }
    yield* run(Bytes.concat(chunks), resources, start, layer, context)
    if (layer !== paper) {
      paint(paper, undefined, toPicture(layer), {
        clip: start.clip,
        softMask: undefined,
        alpha: 1,
        blend: "Normal",
        alphaIsShape: false
      })
    }

    const form = entry(catalog, "AcroForm")
    const needAppearances = entry(form, "NeedAppearances") === true
    const fieldEntry = (field: PdfValue | undefined, key: string): PdfValue | undefined => {
      let holder = field
      for (let depth = 0; depth < 32 && holder !== undefined; depth++) {
        const value = entry(holder, key)
        if (value !== undefined) return value
        holder = entry(holder, "Parent")
      }
      return undefined
    }
    const annotations = request.annotations ? entry(page, "Annots") : undefined
    for (const item of isArray(annotations) ? annotations.items : []) {
      const annotation = resolve(item)
      const flags = entry(annotation, "F")
      const subtype = entry(annotation, "Subtype")
      // Hidden and "no view" annotations are not shown, and a popup is the viewer's own window
      if (typeof flags === "number" && (flags & 0x22) !== 0) continue
      if ((isName(subtype) && subtype.value === "Popup") || isHidden(raw(annotation, "OC"))) continue
      const normal = entry(entry(annotation, "AP"), "N")
      const chosen = entry(annotation, "AS")
      const appearance = isStream(normal) ? normal : isName(chosen) ? entry(normal, chosen.value) : undefined
      const blend = isName(subtype) && subtype.value === "Highlight" ? "Multiply" : "Normal"
      const fieldType = isName(subtype) && subtype.value === "Widget" ? fieldEntry(annotation, "FT") : undefined
      const stale = needAppearances && isName(fieldType) && (fieldType.value === "Tx" || fieldType.value === "Ch")
      if (isDict(annotation) && (stale || !(isStream(normal) || isDict(normal)))) {
        const drawn = yield* drawAnnotation(loader, annotation, { form: isDict(form) ? form : undefined })
        const opacity = entry(annotation, "CA")
        const fillAlpha = typeof opacity === "number" ? clamp(opacity, 0, 1) : 1
        if (drawn !== undefined) yield* drawForm(drawn, { ...start, blend, fillAlpha }, paper, context, undefined)
        continue
      }
      const rect = numbersIn(loader, raw(annotation, "Rect"))
      const bbox = numbersIn(loader, raw(appearance, "BBox"))
      if (!isStream(appearance) || rect.length !== 4 || bbox.length !== 4) continue
      // The appearance's box, moved by its matrix, is stretched to fill the annotation's
      const matrix = matrixIn(numbersIn(loader, raw(appearance, "Matrix"))) ?? identity
      const { x0, x1, y0, y1 } = movedBox(matrix, bbox[0]!, bbox[1]!, bbox[2]!, bbox[3]!)
      if (!(x1 > x0) || !(y1 > y0)) continue
      const left = Math.min(rect[0]!, rect[2]!)
      const bottom = Math.min(rect[1]!, rect[3]!)
      const sx = Math.abs(rect[2]! - rect[0]!) / (x1 - x0)
      const sy = Math.abs(rect[3]! - rect[1]!) / (y1 - y0)
      const placed: Matrix = [sx, 0, 0, sy, left - x0 * sx, bottom - y0 * sy]
      // One that does not turn with the page keeps its top left corner where it is
      const upright = typeof flags === "number" && (flags & 0x10) !== 0
      const fitted = upright
        ? multiply(placed, uprightAbout(left, bottom + Math.abs(rect[3]! - rect[1]!), request.matrix))
        : placed
      yield* drawForm(appearance, { ...start, blend, ctm: multiply(fitted, request.matrix) }, paper, context, undefined)
    }
    return { data: paper.data, problems: [...problems] }
  })

/** Undoes the turn of the page about a point. */
const uprightAbout = (x: number, y: number, m: Matrix): Matrix => {
  const length = Math.hypot(m[0], m[1])
  if (length === 0) return identity
  const cos = m[0] / length
  const sin = m[1] / length
  return [cos, sin, -sin, cos, x - x * cos + y * sin, y - x * sin - y * cos]
}

const boxOf = (box: Box): Box => ({ x0: box.x0, y0: box.y0, x1: box.x1, y1: box.y1 })

/** A filled line, without any width or height, still marks the pixels it touches. */
const thinShape = ({ points }: Polyline): ReadonlyArray<Polyline> => {
  if (!Num.between(points.length, { minimum: 4, maximum: 16 })) return []
  let x0 = Infinity
  let y0 = Infinity
  let x1 = -Infinity
  let y1 = -Infinity
  for (let i = 0; i < points.length; i += 2) {
    x0 = Math.min(x0, points[i]!)
    x1 = Math.max(x1, points[i]!)
    y0 = Math.min(y0, points[i + 1]!)
    y1 = Math.max(y1, points[i + 1]!)
  }
  const narrow = x1 - x0 < 1e-3
  const low = y1 - y0 < 1e-3
  if (!narrow && !low) return []
  if (narrow) {
    x0 = Math.floor(x0)
    x1 = x0 + 1
  }
  if (low) {
    y0 = Math.floor(y0)
    y1 = y0 + 1
  }
  return [{ points: [x0, y0, x1, y0, x1, y1, x0, y1], closed: true }]
}
