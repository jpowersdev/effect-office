/**
 * Colours pixels by the seven kinds of PDF shading.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import type { OfficeError } from "../../OfficeError.ts"
import { isArray, isDict, isStream, type PdfDict, type PdfValue } from "../pdfObjects.ts"
import type { Loader } from "../pdfText.ts"
import { type ColorSpace, readColorSpace, type Rgb } from "./color.ts"
import { numbersIn, type PdfFunction, readFunctions } from "./functions.ts"
import { applyX, applyY, type Box, clamp, flatten, invert, type Matrix, Path } from "./geometry.ts"
import type { Picture } from "./layer.ts"
import { fillPolylines } from "./raster.ts"

/** Draws a shading into the pixels of a box, given the matrix from its space to pixels. */
export type Shading = (box: Box, m: Matrix, background: boolean) => Picture

/** A corner of a triangle: where it is, and its colour or place in a function. */
interface Vertex {
  readonly x: number
  readonly y: number
  readonly color: ReadonlyArray<number>
}

type Triangle = readonly [Vertex, Vertex, Vertex]

/** Colours along a gradient. Each is worked out only when a pixel shows it. */
const steps = 4096

class BitReader {
  private bit = 0
  private readonly data: Uint8Array
  constructor(data: Uint8Array) {
    this.data = data
  }
  get done(): boolean {
    return this.bit >> 3 >= this.data.length
  }
  read(count: number): number {
    let value = 0
    for (let left = count; left > 0;) {
      const take = Math.min(left, 8 - (this.bit & 7))
      const byte = this.data[this.bit >> 3] ?? 0
      value = value * 2 ** take + ((byte >> (8 - (this.bit & 7) - take)) & ((1 << take) - 1))
      this.bit += take
      left -= take
    }
    return value
  }
  align(): void {
    this.bit = (this.bit + 7) & ~7
  }
}

const fillTriangle = (
  picture: Picture,
  corners: Triangle,
  m: Matrix,
  colorOf: (values: ReadonlyArray<number>) => Rgb
): void => {
  const [a, b, c] = corners
  const ax = applyX(m, a.x, a.y)
  const ay = applyY(m, a.x, a.y)
  const bx = applyX(m, b.x, b.y)
  const by = applyY(m, b.x, b.y)
  const cx = applyX(m, c.x, c.y)
  const cy = applyY(m, c.x, c.y)
  const area = (bx - ax) * (cy - ay) - (cx - ax) * (by - ay)
  if (!Number.isFinite(area) || area === 0) return
  const width = picture.x1 - picture.x0
  const y0 = Math.max(picture.y0, Math.floor(Math.min(ay, by, cy) - 0.5))
  const y1 = Math.min(picture.y1, Math.ceil(Math.max(ay, by, cy) + 0.5))
  const x0 = Math.max(picture.x0, Math.floor(Math.min(ax, bx, cx) - 0.5))
  const x1 = Math.min(picture.x1, Math.ceil(Math.max(ax, bx, cx) + 0.5))
  // Triangles reach a little over their edges, so that no gaps show between them
  const slack = -0.5 *
    Math.max(Math.hypot(bx - ax, by - ay), Math.hypot(cx - bx, cy - by), Math.hypot(ax - cx, ay - cy)) /
    Math.abs(area)
  const values: Array<number> = Arr.map(a.color, () => 0)
  for (let y = y0; y < y1; y++) {
    for (let x = x0; x < x1; x++) {
      const px = x + 0.5
      const py = y + 0.5
      let wb = ((px - ax) * (cy - ay) - (cx - ax) * (py - ay)) / area
      let wc = ((bx - ax) * (py - ay) - (px - ax) * (by - ay)) / area
      let wa = 1 - wb - wc
      if (wa < slack || wb < slack || wc < slack) continue
      wa = Math.max(0, wa)
      wb = Math.max(0, wb)
      wc = Math.max(0, wc)
      const total = wa + wb + wc
      for (let k = 0; k < values.length; k++) {
        values[k] = (a.color[k]! * wa + b.color[k]! * wb + c.color[k]! * wc) / total
      }
      const color = colorOf(values)
      const to = ((y - picture.y0) * width + x - picture.x0) * 4
      picture.data[to] = color[0]
      picture.data[to + 1] = color[1]
      picture.data[to + 2] = color[2]
      picture.data[to + 3] = 255
    }
  }
}

/** Cuts a patch of cubic curves into triangles. `p` holds its 4 by 4 points, x and y in turn. */
const patchTriangles = (
  p: ReadonlyArray<number>,
  colors: ReadonlyArray<ReadonlyArray<number>>,
  out: Array<Triangle>
): void => {
  const cuts = 12
  const basis = (t: number) => {
    const s = 1 - t
    return [s * s * s, 3 * s * s * t, 3 * s * t * t, t * t * t]
  }
  const grid: Array<Vertex> = []
  for (let i = 0; i <= cuts; i++) {
    const u = i / cuts
    const bu = basis(u)
    for (let j = 0; j <= cuts; j++) {
      const v = j / cuts
      const bv = basis(v)
      let x = 0
      let y = 0
      for (let r = 0; r < 4; r++) {
        for (let c = 0; c < 4; c++) {
          const weight = bu[r]! * bv[c]!
          x += p[(r * 4 + c) * 2]! * weight
          y += p[(r * 4 + c) * 2 + 1]! * weight
        }
      }
      grid.push({
        x,
        y,
        color: Arr.map(colors[0]!, (_, k) =>
          (1 - u) * ((1 - v) * colors[0]![k]! + v * colors[1]![k]!) +
          u * ((1 - v) * colors[3]![k]! + v * colors[2]![k]!))
      })
    }
  }
  const row = cuts + 1
  for (let i = 0; i < cuts; i++) {
    for (let j = 0; j < cuts; j++) {
      const at = i * row + j
      out.push([grid[at]!, grid[at + 1]!, grid[at + row]!], [grid[at + 1]!, grid[at + row]!, grid[at + row + 1]!])
    }
  }
}

/** Where the 12 points around a patch go in its 4 by 4 grid, in the order files write them. */
const patchOrder = [0, 1, 2, 3, 7, 11, 15, 14, 13, 12, 8, 4]
const innerOrder = [5, 6, 10, 9]
const maxTriangles = 2_000_000

const readMesh = (
  loader: Loader,
  dict: PdfDict,
  data: Uint8Array,
  type: number,
  components: number
): ReadonlyArray<Triangle> => {
  const number = (key: string): number => {
    const value = loader.resolve(dict.entries.get(key))
    return typeof value === "number" ? value : 0
  }
  const coordinateBits = number("BitsPerCoordinate")
  const componentBits = number("BitsPerComponent")
  const flagBits = number("BitsPerFlag")
  const decode = numbersIn(loader, dict.entries.get("Decode"))
  if (coordinateBits < 1 || componentBits < 1 || decode.length < 4 + components * 2) return []
  const reader = new BitReader(data)
  const scaled = (bits: number, at: number): number =>
    decode[at]! + reader.read(bits) * (decode[at + 1]! - decode[at]!) / (2 ** bits - 1)
  const point = (): readonly [number, number] => {
    const x = scaled(coordinateBits, 0)
    return [x, scaled(coordinateBits, 2)]
  }
  const color = (): ReadonlyArray<number> => Arr.makeBy(components, (k) => scaled(componentBits, 4 + k * 2))
  const vertex = (): Vertex => {
    const [x, y] = point()
    return { x, y, color: color() }
  }
  const out: Array<Triangle> = []
  if (type === 4) {
    let [a, b, c]: Array<Vertex | undefined> = []
    while (!reader.done && out.length < maxTriangles) {
      const flag = reader.read(flagBits)
      const next = vertex()
      reader.align()
      if (flag === 0 || a === undefined || b === undefined || c === undefined) {
        a = next
        reader.read(flagBits)
        b = vertex()
        reader.align()
        reader.read(flagBits)
        c = vertex()
        reader.align()
      } else {
        if (flag === 1) a = b
        b = c
        c = next
      }
      out.push([a, b, c])
    }
    return out
  }
  if (type === 5) {
    const across = number("VerticesPerRow")
    if (across < 2) return []
    let above: Array<Vertex> | undefined
    while (!reader.done && out.length < maxTriangles) {
      const row: Array<Vertex> = []
      for (let i = 0; i < across && !reader.done; i++) {
        row.push(vertex())
        reader.align()
      }
      if (row.length < across) break
      if (above !== undefined) {
        for (let i = 0; i + 1 < across; i++) {
          out.push([above[i]!, above[i + 1]!, row[i]!], [above[i + 1]!, row[i]!, row[i + 1]!])
        }
      }
      above = row
    }
    return out
  }

  let points: Array<number> = []
  let colors: Array<ReadonlyArray<number>> = []
  while (!reader.done && out.length < maxTriangles) {
    const stored = reader.read(flagBits) & 3
    const flag = points.length === 0 ? 0 : stored
    const next: Array<number> = Arr.makeBy(32, () => 0)
    const set = (slot: number, x: number, y: number) => {
      next[slot * 2] = x
      next[slot * 2 + 1] = y
    }
    let known = 0
    const nextColors: Array<ReadonlyArray<number>> = []
    if (flag > 0) {
      // The patch starts at an edge of the one before
      for (let i = 0; i < 4; i++) {
        const from = patchOrder[(flag * 3 + i) % 12]!
        set(patchOrder[i]!, points[from * 2]!, points[from * 2 + 1]!)
      }
      nextColors.push(colors[flag]!, colors[(flag + 1) % 4]!)
      known = 4
    }
    for (let i = known; i < 12; i++) {
      const [x, y] = point()
      set(patchOrder[i]!, x, y)
    }
    if (type === 7) {
      for (const slot of innerOrder) {
        const [x, y] = point()
        set(slot, x, y)
      }
    } else {
      for (let axis = 0; axis < 2; axis++) {
        const p = (slot: number) => next[slot * 2 + axis]!
        next[10 + axis] = (-4 * p(0) + 6 * (p(1) + p(4)) - 2 * (p(3) + p(12)) + 3 * (p(13) + p(7)) - p(15)) / 9
        next[12 + axis] = (-4 * p(3) + 6 * (p(2) + p(7)) - 2 * (p(0) + p(15)) + 3 * (p(14) + p(4)) - p(12)) / 9
        next[18 + axis] = (-4 * p(12) + 6 * (p(8) + p(13)) - 2 * (p(0) + p(15)) + 3 * (p(11) + p(1)) - p(3)) / 9
        next[20 + axis] = (-4 * p(15) + 6 * (p(14) + p(11)) - 2 * (p(12) + p(3)) + 3 * (p(2) + p(8)) - p(0)) / 9
      }
    }
    while (nextColors.length < 4) nextColors.push(color())
    reader.align()
    points = next
    colors = nextColors
    patchTriangles(points, colors, out)
  }
  return out
}

/** Reads a shading, or `undefined` when it is not one that can be drawn. */
export const readShading = (
  loader: Loader,
  value: PdfValue | undefined,
  namedSpaces: PdfValue | undefined
): Effect.Effect<Shading | undefined, OfficeError> =>
  Effect.gen(function*() {
    const resolved = loader.resolve(value)
    const dict = isStream(resolved) ? resolved.dict : isDict(resolved) ? resolved : undefined
    if (dict === undefined) return undefined
    const type = loader.resolve(dict.entries.get("ShadingType"))
    const space = yield* readColorSpace(loader, dict.entries.get("ColorSpace"), namedSpaces)
    if (space === undefined || typeof type !== "number") return undefined
    const colors: ColorSpace = space
    const functionValue = dict.entries.get("Function")
    const f = functionValue === undefined ? undefined : yield* readFunctions(loader, functionValue)
    if (functionValue !== undefined && f === undefined) return undefined
    const bbox = numbersIn(loader, dict.entries.get("BBox"))
    const backgroundValues = numbersIn(loader, dict.entries.get("Background"))
    const backgroundColor = backgroundValues.length === colors.components ? colors.toRgb(backgroundValues) : undefined

    const start = (box: Box, background: boolean): Picture => {
      const picture = { ...box, data: new Uint8ClampedArray((box.x1 - box.x0) * (box.y1 - box.y0) * 4) }
      if (background && backgroundColor !== undefined) {
        for (let i = 0; i < picture.data.length; i += 4) {
          picture.data[i] = backgroundColor[0]
          picture.data[i + 1] = backgroundColor[1]
          picture.data[i + 2] = backgroundColor[2]
          picture.data[i + 3] = 255
        }
      }
      return picture
    }
    /** Clears what is outside the shading's own box. */
    const cut = (picture: Picture, m: Matrix): Picture => {
      if (bbox.length !== 4) return picture
      const path = new Path()
      path.rect(bbox[0]!, bbox[1]!, bbox[2]! - bbox[0]!, bbox[3]! - bbox[1]!)
      const mask = fillPolylines(flatten(path, m, 1), false, picture)
      const width = picture.x1 - picture.x0
      for (let y = picture.y0; y < picture.y1; y++) {
        for (let x = picture.x0; x < picture.x1; x++) {
          const inside = mask !== undefined && x >= mask.x0 && x < mask.x1 && y >= mask.y0 && y < mask.y1
          const cover = inside ? mask.data[(y - mask.y0) * (mask.x1 - mask.x0) + x - mask.x0]! : 0
          const at = ((y - picture.y0) * width + x - picture.x0) * 4 + 3
          picture.data[at] = picture.data[at]! * cover / 255
        }
      }
      return picture
    }
    /** Colours each pixel by a place in the shading's space, or leaves it. */
    const perPixel = (colorAt: (x: number, y: number) => Rgb | undefined): Shading => (box, m, background) => {
      const picture = start(box, background)
      const inverse = invert(m)
      if (inverse === undefined) return picture
      let to = 0
      for (let y = box.y0; y < box.y1; y++) {
        for (let x = box.x0; x < box.x1; x++, to += 4) {
          const color = colorAt(applyX(inverse, x + 0.5, y + 0.5), applyY(inverse, x + 0.5, y + 0.5))
          if (color === undefined) continue
          picture.data[to] = color[0]
          picture.data[to + 1] = color[1]
          picture.data[to + 2] = color[2]
          picture.data[to + 3] = 255
        }
      }
      return cut(picture, m)
    }

    if (type === 1 && f !== undefined) {
      const domainGiven = numbersIn(loader, dict.entries.get("Domain"))
      const [x0 = 0, x1 = 1, y0 = 0, y1 = 1] = domainGiven
      const matrix = numbersIn(loader, dict.entries.get("Matrix"))
      const inner = matrix.length === 6 ? invert(matrix as unknown as Matrix) : [1, 0, 0, 1, 0, 0] as const
      if (inner === undefined) return undefined
      return perPixel((px, py) => {
        const x = applyX(inner, px, py)
        const y = applyY(inner, px, py)
        return isInside(x, x0, x1) && isInside(y, y0, y1) ? colors.toRgb(f([x, y])) : undefined
      })
    }

    if ((type === 2 || type === 3) && f !== undefined) {
      const coords = numbersIn(loader, dict.entries.get("Coords"))
      const [t0 = 0, t1 = 1] = numbersIn(loader, dict.entries.get("Domain"))
      const extendValue = loader.resolve(dict.entries.get("Extend"))
      const [before, after] = isArray(extendValue)
        ? Arr.map(extendValue.items, (item) => loader.resolve(item) === true)
        : [false, false]
      const table = colorTable(f, colors, t0, t1)
      const colorAt = (s: number): Rgb | undefined => {
        if (s < 0) return before === true ? table(0) : undefined
        if (s > 1) return after === true ? table(steps) : undefined
        return table(Math.round(s * steps))
      }
      if (type === 2) {
        const [x0 = 0, y0 = 0, x1 = 0, y1 = 0] = coords
        const dx = x1 - x0
        const dy = y1 - y0
        const length = dx * dx + dy * dy
        if (length === 0) return undefined
        return perPixel((x, y) => colorAt(((x - x0) * dx + (y - y0) * dy) / length))
      }
      const [x0 = 0, y0 = 0, r0 = 0, x1 = 0, y1 = 0, r1 = 0] = coords
      const dx = x1 - x0
      const dy = y1 - y0
      const dr = r1 - r0
      const a = dx * dx + dy * dy - dr * dr
      const allowed = (s: number): boolean =>
        r0 + s * dr >= 0 && (s >= 0 || before === true) && (s <= 1 || after === true)
      return perPixel((x, y) => {
        // The largest s whose circle, moving from the first to the second, passes the point
        const px = x - x0
        const py = y - y0
        const b = px * dx + py * dy + r0 * dr
        const c = px * px + py * py - r0 * r0
        if (Math.abs(a) < 1e-9) {
          if (b === 0) return undefined
          const s = c / (2 * b)
          return allowed(s) ? colorAt(s) : undefined
        }
        const root = b * b - a * c
        if (root < 0) return undefined
        const square = Math.sqrt(root)
        const high = Math.max((b + square) / a, (b - square) / a)
        if (allowed(high)) return colorAt(high)
        const low = Math.min((b + square) / a, (b - square) / a)
        return allowed(low) ? colorAt(low) : undefined
      })
    }

    if (Num.between(type, { minimum: 4, maximum: 7 }) && isStream(resolved)) {
      const data = yield* loader.decode(resolved)
      const triangles = readMesh(loader, dict, data, type, f === undefined ? colors.components : 1)
      const decode = numbersIn(loader, dict.entries.get("Decode"))
      const t0 = decode[4] ?? 0
      const t1 = decode[5] ?? 1
      const table = f === undefined ? undefined : colorTable(f, colors, t0, t1)
      const colorOf = (values: ReadonlyArray<number>): Rgb =>
        table === undefined
          ? colors.toRgb(values)
          : table(clamp(Math.round((values[0]! - t0) / (t1 - t0 || 1) * steps), 0, steps))
      return (box, m, background) => {
        const picture = start(box, background)
        for (const triangle of triangles) fillTriangle(picture, triangle, m, colorOf)
        return cut(picture, m)
      }
    }
    return undefined
  })

const colorTable = (f: PdfFunction, space: ColorSpace, t0: number, t1: number): (step: number) => Rgb => {
  const known: Array<Rgb | undefined> = []
  return (step) => known[step] ??= space.toRgb(f([t0 + (t1 - t0) * step / steps]))
}

const isInside = (value: number, low: number, high: number): boolean => !(value < low) && !(value > high)
