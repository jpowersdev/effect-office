/**
 * Positioned text: the glyphs a page draws, turned into runs and lines in the page as a
 * viewer shows it (crop box, rotation applied, origin at the top left, y growing down).
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Order from "effect/Order"
import * as Str from "effect/String"
import { isArray, isDict, isRef, type PdfValue } from "./pdfObjects.ts"
import { expandLigatures, type Glyph } from "./pdfText.ts"

export type Rect = readonly [x0: number, y0: number, x1: number, y1: number]

export interface Bounds {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}

export interface PositionedGlyph extends Bounds {
  readonly text: string
}

export interface PositionedRun extends Bounds {
  readonly text: string
  readonly baseline: readonly [x: number, y: number]
  readonly size: number
  readonly font: string
  readonly angle: number
  readonly glyphs: ReadonlyArray<PositionedGlyph>
}

export interface PositionedLine extends Bounds {
  readonly text: string
  readonly angle: number
  readonly runs: ReadonlyArray<PositionedRun>
}

export interface PositionedPage {
  readonly width: number
  readonly height: number
  readonly runs: ReadonlyArray<PositionedRun>
  readonly lines: ReadonlyArray<PositionedLine>
}

// -- Page geometry ---------------------------------------------------------------

const rectOf = (value: PdfValue | undefined, resolve: (v: PdfValue | undefined) => PdfValue | undefined) => {
  const array = resolve(value)
  if (!isArray(array) || array.items.length < 4) return undefined
  const [a, b, c, d] = Arr.map(Arr.take(array.items, 4), (item) => resolve(item))
  if (typeof a !== "number" || typeof b !== "number" || typeof c !== "number" || typeof d !== "number") {
    return undefined
  }
  const rect: Rect = [Math.min(a, c), Math.min(b, d), Math.max(a, c), Math.max(b, d)]
  return rect[2] > rect[0] && rect[3] > rect[1] ? rect : undefined
}

/**
 * The rectangle a viewer shows of a page, in user space: its crop box (or the crop the
 * document set, as x, y, width, height), clipped to its media box.
 */
export const visibleBox = (
  objects: ReadonlyMap<number, PdfValue>,
  pageId: number,
  crop: readonly [number, number, number, number] | undefined
): Rect => {
  const { cropBox, mediaBox } = pageBoxes(objects, pageId)
  return shownBox(mediaBox, crop === undefined ? cropBox : [crop[0], crop[1], crop[0] + crop[2], crop[1] + crop[3]])
}

/** A page's media and crop boxes, its own or inherited from the page tree. */
export const pageBoxes = (
  objects: ReadonlyMap<number, PdfValue>,
  pageId: number
): { readonly mediaBox: Rect; readonly cropBox: Rect | undefined } => {
  const resolve = (value: PdfValue | undefined): PdfValue | undefined => {
    let current = value
    for (let i = 0; i < 32 && isRef(current); i++) current = objects.get(current.id)
    return isRef(current) ? undefined : current
  }
  // MediaBox and CropBox are inheritable from the page tree
  let media: Rect | undefined
  let cropBox: Rect | undefined
  let node = objects.get(pageId)
  for (let depth = 0; depth < 64 && isDict(node) && (media === undefined || cropBox === undefined); depth++) {
    media ??= rectOf(node.entries.get("MediaBox"), resolve)
    cropBox ??= rectOf(node.entries.get("CropBox"), resolve)
    node = resolve(node.entries.get("Parent"))
  }
  return { mediaBox: media ?? [0, 0, 612, 792], cropBox }
}

/** How many points one unit of a page's space is, for pages too large to measure in points. */
export const userUnit = (objects: ReadonlyMap<number, PdfValue>, pageId: number): number => {
  const page = objects.get(pageId)
  const value = isDict(page) ? page.entries.get("UserUnit") : undefined
  const unit = isRef(value) ? objects.get(value.id) : value
  return typeof unit === "number" && unit > 0 && Number.isFinite(unit) ? unit : 1
}

/** The part of a page's media box that its crop box shows. */
export const shownBox = (box: Rect, shown: Rect | undefined): Rect => {
  if (shown === undefined) return box
  const clipped: Rect = [
    Math.max(box[0], shown[0]),
    Math.max(box[1], shown[1]),
    Math.min(box[2], shown[2]),
    Math.min(box[3], shown[3])
  ]
  return clipped[2] > clipped[0] && clipped[3] > clipped[1] ? clipped : box
}

/**
 * Maps the page as shown, with its origin at the bottom left and y growing up, back to
 * user space, as a PDF matrix.
 */
export const shownToUser = (
  box: Rect,
  rotation: number
): readonly [number, number, number, number, number, number] => {
  const quarter = ((Math.round(rotation / 90) % 4) + 4) % 4
  return quarter === 1
    ? [0, 1, -1, 0, box[2], box[1]]
    : quarter === 2
    ? [-1, 0, 0, -1, box[2], box[3]]
    : quarter === 3
    ? [0, -1, 1, 0, box[0], box[3]]
    : [1, 0, 0, 1, box[0], box[1]]
}

/** Maps user space to the page as shown: rotated clockwise by `rotation`, origin top left. */
export const viewTransform = (box: Rect, rotation: number) => {
  const width = box[2] - box[0]
  const height = box[3] - box[1]
  const quarter = ((Math.round(rotation / 90) % 4) + 4) % 4
  const point = (x: number, y: number): readonly [number, number] => {
    const u = x - box[0]
    const v = box[3] - y
    return quarter === 1
      ? [height - v, u]
      : quarter === 2
      ? [width - u, height - v]
      : quarter === 3
      ? [v, width - u]
      : [u, v]
  }
  return {
    point,
    width: quarter % 2 === 1 ? height : width,
    height: quarter % 2 === 1 ? width : height
  }
}

// -- Runs and lines ----------------------------------------------------------------

interface Placed {
  readonly glyph: Glyph
  readonly text: string
  readonly origin: readonly [number, number]
  readonly end: readonly [number, number]
  /** Unit vectors along the baseline and up from it, in view space. */
  readonly along: readonly [number, number]
  readonly up: readonly [number, number]
  readonly size: number
  readonly angle: number
  readonly bounds: Bounds
}

export const boundsOf = (points: ReadonlyArray<readonly [number, number]>): Bounds => {
  let [x0, y0, x1, y1] = [
    Number.POSITIVE_INFINITY,
    Number.POSITIVE_INFINITY,
    Number.NEGATIVE_INFINITY,
    Number.NEGATIVE_INFINITY
  ]
  for (const [x, y] of points) {
    x0 = Math.min(x0, x)
    y0 = Math.min(y0, y)
    x1 = Math.max(x1, x)
    y1 = Math.max(y1, y)
  }
  return { x: x0, y: y0, width: x1 - x0, height: y1 - y0 }
}

const unionOf = (items: ReadonlyArray<Bounds>): Bounds =>
  boundsOf(Arr.flatMap(items, (b) => [[b.x, b.y], [b.x + b.width, b.y + b.height]] as const))

export const round = (n: number) => Num.round(n, 3)

/** The box, in the page as shown, around points given in user space; each value rounded. */
export const viewBounds = (
  view: ReturnType<typeof viewTransform>,
  points: ReadonlyArray<readonly [number, number]>
): Bounds => {
  const b = boundsOf(Arr.map(points, ([x, y]) => view.point(x, y)))
  return { x: round(b.x), y: round(b.y), width: round(b.width), height: round(b.height) }
}

const place = (glyph: Glyph, view: ReturnType<typeof viewTransform>): Placed | undefined => {
  const origin = view.point(glyph.x, glyph.y)
  const end = view.point(glyph.endX, glyph.endY)
  const top = view.point(glyph.x + glyph.upX, glyph.y + glyph.upY)
  const upX = top[0] - origin[0]
  const upY = top[1] - origin[1]
  const size = Math.hypot(upX, upY)
  if (!Number.isFinite(size) || size === 0) return undefined
  const up: readonly [number, number] = [upX / size, upY / size]
  // The baseline runs a quarter turn clockwise from up (y grows down), whatever the glyph width
  const along: readonly [number, number] = [-up[1], up[0]]
  const at = (p: readonly [number, number], height: number): readonly [number, number] => [
    p[0] + up[0] * height * size,
    p[1] + up[1] * height * size
  ]
  const { ascent, descent } = glyph.font
  return {
    glyph,
    text: expandLigatures(glyph.text),
    origin,
    end,
    along,
    up,
    size,
    angle: Math.round(Math.atan2(-along[1], along[0]) * 180 / Math.PI) || 0,
    bounds: boundsOf([at(origin, descent), at(origin, ascent), at(end, descent), at(end, ascent)])
  }
}

const isBlank = (text: string) => Str.trim(text).length === 0

/** Joins glyphs into runs: same font, size and baseline, drawn one after another without a column-sized gap. */
const runsOf = (placed: ReadonlyArray<Placed>): ReadonlyArray<PositionedRun> => {
  const runs: Array<PositionedRun> = []
  let current: Array<Placed> = []
  let text = ""
  const flush = () => {
    const kept = Arr.filter(current, (p) => !isBlank(p.text))
    const trimmed = Str.trim(text)
    if (kept.length > 0 && trimmed.length > 0) {
      const first = kept[0]!
      const bounds = unionOf(Arr.map(kept, (p) => p.bounds))
      runs.push({
        text: trimmed,
        x: round(bounds.x),
        y: round(bounds.y),
        width: round(bounds.width),
        height: round(bounds.height),
        baseline: [round(first.origin[0]), round(first.origin[1])],
        size: round(first.size),
        font: first.glyph.font.name,
        angle: first.angle,
        glyphs: Arr.map(kept, (p) => ({
          text: p.text,
          x: round(p.bounds.x),
          y: round(p.bounds.y),
          width: round(p.bounds.width),
          height: round(p.bounds.height)
        }))
      })
    }
    current = []
    text = ""
  }
  for (const p of placed) {
    const previous = current[current.length - 1]
    if (previous !== undefined) {
      const gx = p.origin[0] - previous.end[0]
      const gy = p.origin[1] - previous.end[1]
      const gap = gx * previous.along[0] + gy * previous.along[1]
      const across = Math.abs(gx * previous.up[0] + gy * previous.up[1])
      const size = Math.max(previous.size, p.size)
      // Producers often split one font into several subsets (ligatures, symbols), all with the same name
      const sameFont = p.glyph.font === previous.glyph.font ||
        (p.glyph.font.name.length > 0 && p.glyph.font.name === previous.glyph.font.name)
      const sameStyle = sameFont && Math.abs(p.size - previous.size) <= size * 0.01 &&
        p.angle === previous.angle
      // A gap wider than 0.6 em separates columns or cells, as pdf.js splits its items
      if (!sameStyle || across > size * 0.2 || gap > size * 0.6 || gap < -size * 0.5) {
        flush()
      } else {
        const wordGap = previous.glyph.widthsKnown && p.glyph.widthsKnown ? 0.12 : 0.3
        if (gap - previous.glyph.spacing > size * wordGap && !Str.endsWith(" ")(text) && !Str.startsWith(" ")(p.text)) {
          text += " "
        }
      }
    }
    current.push(p)
    text += p.text
  }
  flush()
  return runs
}

/** Groups runs that share a baseline into lines, top to bottom, each read along its baseline. */
const linesOf = (runs: ReadonlyArray<PositionedRun>): ReadonlyArray<PositionedLine> => {
  const angles = Arr.sort(Arr.dedupe(Arr.map(runs, (run) => run.angle)), Num.Order)
  // Horizontal text first, then the other directions
  const ordered = [...Arr.filter(angles, (a) => a === 0), ...Arr.filter(angles, (a) => a !== 0)]
  return Arr.flatMap(ordered, (angle) => {
    const radians = angle * Math.PI / 180
    const along = [Math.cos(radians), -Math.sin(radians)] as const
    const down = [-along[1], along[0]] as const
    const alongOf = (run: PositionedRun) => run.baseline[0] * along[0] + run.baseline[1] * along[1]
    const downOf = (run: PositionedRun) => run.baseline[0] * down[0] + run.baseline[1] * down[1]
    const sorted = Arr.sort(Arr.filter(runs, (run) => run.angle === angle), Order.mapInput(Num.Order, downOf))
    const groups: Array<Array<PositionedRun>> = []
    let group: Array<PositionedRun> = []
    let baseline = 0
    let largest = 0
    for (const run of sorted) {
      if (group.length > 0 && downOf(run) - baseline > Math.max(largest, run.size) * 0.5) {
        groups.push(group)
        group = []
      }
      if (group.length === 0) {
        baseline = downOf(run)
        largest = 0
      }
      largest = Math.max(largest, run.size)
      group.push(run)
    }
    if (group.length > 0) groups.push(group)
    return Arr.map(groups, (members) => {
      const lineRuns = Arr.sort(members, Order.mapInput(Num.Order, alongOf))
      const bounds = unionOf(lineRuns)
      return {
        text: Arr.join(Arr.map(lineRuns, (run) => run.text), " "),
        x: round(bounds.x),
        y: round(bounds.y),
        width: round(bounds.width),
        height: round(bounds.height),
        angle,
        runs: lineRuns
      }
    })
  })
}

/** Lays a page's glyphs out as runs and lines in the page as a viewer shows it. */
export const positionText = (
  glyphs: ReadonlyArray<Glyph>,
  box: Rect,
  rotation: number
): PositionedPage => {
  const view = viewTransform(box, rotation)
  const placed = Arr.flatMap(glyphs, (glyph) => {
    const p = place(glyph, view)
    return p === undefined ? [] : [p]
  })
  const runs = runsOf(placed)
  return { width: round(view.width), height: round(view.height), runs, lines: linesOf(runs) }
}
