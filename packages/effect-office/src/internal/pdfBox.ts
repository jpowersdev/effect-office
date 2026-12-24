/**
 * Box layout for the PDF writer: rows and columns of blocks sized and placed the way CSS
 * flexbox places them (basis, grow, shrink down to the content's narrowest width, wrapping,
 * justify and align), with padding, borders and absolutely positioned children, and the
 * splitting of a box between pages.
 *
 * The engine knows boxes only. The blocks inside them (paragraphs, tables, images) are
 * measured and split through a `Measure` the writer supplies, so what is measured is what
 * the page paints.
 *
 * Coordinates here run down from the top left of each box, in points.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import type { WritingMode } from "./fontShape.ts"

export type Length = number | `${number}%`

export interface BorderSpec {
  readonly width: number
  readonly color: string
  readonly style?: "solid" | "dashed" | "dotted" | undefined
}

export interface SidesSpec<A> {
  readonly top?: A | undefined
  readonly right?: A | undefined
  readonly bottom?: A | undefined
  readonly left?: A | undefined
}

export interface CornersSpec {
  readonly topLeft?: number | undefined
  readonly topRight?: number | undefined
  readonly bottomRight?: number | undefined
  readonly bottomLeft?: number | undefined
}

export interface PositionSpec {
  readonly top?: number | undefined
  readonly right?: number | undefined
  readonly bottom?: number | undefined
  readonly left?: number | undefined
}

export type Justify = "start" | "center" | "end" | "space-between" | "space-around" | "space-evenly"
export type Align = "stretch" | "start" | "center" | "end"

export interface Node {
  readonly _tag: string
}

/** The fields of a box the engine reads; the writer's public box type has these. */
export interface BoxNode extends Node {
  readonly _tag: "Box"
  readonly children: ReadonlyArray<Node>
  readonly direction?: "row" | "column" | undefined
  readonly rightToLeft?: boolean | undefined
  readonly justify?: Justify | undefined
  readonly align?: Align | undefined
  readonly alignSelf?: Align | undefined
  readonly wrap?: boolean | undefined
  readonly gap?: number | undefined
  readonly padding?: number | SidesSpec<number> | undefined
  readonly border?: BorderSpec | SidesSpec<BorderSpec> | undefined
  readonly radius?: number | CornersSpec | undefined
  readonly fill?: string | undefined
  readonly width?: Length | undefined
  readonly height?: Length | undefined
  readonly minWidth?: Length | undefined
  readonly maxWidth?: Length | undefined
  readonly minHeight?: Length | undefined
  readonly maxHeight?: Length | undefined
  readonly grow?: number | undefined
  readonly shrink?: number | undefined
  readonly position?: PositionSpec | undefined
  readonly fixed?: boolean | undefined
  readonly keepTogether?: boolean | undefined
  readonly breakBefore?: boolean | undefined
  readonly spaceBefore?: number | undefined
  readonly spaceAfter?: number | undefined
  readonly writingMode?: WritingMode | undefined
}

/** What is in a box whose lines run another way than those around it. */
export interface Turned {
  /** The engine that lays out blocks for lines that run that way. */
  readonly engine: Engine
  /** The children of the box, in a box of that engine. */
  readonly content: BoxNode
  /** The children that are placed in the box from its sides, for the engine of the box itself. */
  readonly absolute: ReadonlyArray<BoxNode>
  /** Whether lines go up and down in one of the two and across in the other. */
  readonly crosses: boolean
  /** The longest a line gets when nothing else decides. */
  readonly longest: number
}

/** A block cut in two at a page break: what fits, and what carries on (none when all of it fit). */
export interface Split {
  readonly head: Node
  readonly tail: Node | undefined
}

/** How the writer measures and splits the blocks that are not boxes. */
export interface Measure {
  /** The height of a block laid out `width` wide. */
  readonly height: (node: Node, width: number) => number
  /** The width a block takes when nothing wraps. */
  readonly maxContent: (node: Node) => number
  /** The narrowest a block can be without breaking inside a word. */
  readonly minContent: (node: Node) => number
  /** The space a block keeps from the block before it and after it, in a column. */
  readonly spacing: (node: Node) => { readonly before: number; readonly after: number }
  /**
   * Cuts a block laid out `width` wide so its first part is at most `available` tall;
   * undefined when nothing fits. With `force`, something always goes in the first part.
   */
  readonly split: (node: Node, width: number, available: number, force: boolean) => Split | undefined
  /** What is in a box whose lines run another way, the same each time; undefined for other boxes. */
  readonly turned: (box: BoxNode) => Turned | undefined
  readonly fail: (message: string) => never
}

export interface Edges {
  readonly top: number
  readonly right: number
  readonly bottom: number
  readonly left: number
}

export interface Corners {
  readonly topLeft: number
  readonly topRight: number
  readonly bottomRight: number
  readonly bottomLeft: number
}

export interface Borders {
  readonly top: BorderSpec | undefined
  readonly right: BorderSpec | undefined
  readonly bottom: BorderSpec | undefined
  readonly left: BorderSpec | undefined
}

export interface LaidLeaf {
  readonly _tag: "Leaf"
  readonly node: Node
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}

export interface LaidBox {
  readonly _tag: "Box"
  readonly node: BoxNode
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly padding: Edges
  readonly borders: Borders
  readonly borderWidth: Edges
  readonly radii: Corners
  /** Children in the flow, in order, with the wrapped line each sits on. */
  readonly flow: ReadonlyArray<LaidChild>
  readonly lines: ReadonlyArray<{ readonly start: number; readonly end: number }>
  /** Where each line of a row starts, down from the top of the box; empty for a column. */
  readonly lineTops: ReadonlyArray<number>
  /** Absolutely positioned children, painted over the flow. */
  readonly absolute: ReadonlyArray<LaidBox>
  /** What is in the box, laid out by its own engine, when its lines run another way. */
  readonly turned: LaidBox | undefined
}

export type Laid = LaidLeaf | LaidBox

export type LaidChild = Laid

const eps = 1e-6

export const isBox = (node: Node): node is BoxNode => node._tag === "Box"

// -- Resolving a box's style ---------------------------------------------------

const finiteAtLeast = (measure: Measure, value: number, minimum: number, what: string): number => {
  if (!Number.isFinite(value) || value < minimum) {
    return measure.fail(`PDF box ${what} must be a finite number of at least ${minimum}, got ${value}`)
  }
  return value
}

const isBorderSpec = (value: BorderSpec | SidesSpec<BorderSpec>): value is BorderSpec =>
  "width" in value || "color" in value

export const paddingOf = (box: BoxNode, measure: Measure): Edges => {
  const p = box.padding
  if (p === undefined) return { top: 0, right: 0, bottom: 0, left: 0 }
  if (typeof p === "number") {
    const v = finiteAtLeast(measure, p, 0, "padding")
    return { top: v, right: v, bottom: v, left: v }
  }
  const side = (v: number | undefined) => v === undefined ? 0 : finiteAtLeast(measure, v, 0, "padding")
  return { top: side(p.top), right: side(p.right), bottom: side(p.bottom), left: side(p.left) }
}

const checkBorder = (measure: Measure, spec: BorderSpec | undefined): BorderSpec | undefined => {
  if (spec === undefined) return undefined
  finiteAtLeast(measure, spec.width, 0, "border width")
  return spec.width > 0 ? spec : undefined
}

export const bordersOf = (box: BoxNode, measure: Measure): Borders => {
  const b = box.border
  if (b === undefined) return { top: undefined, right: undefined, bottom: undefined, left: undefined }
  if (isBorderSpec(b)) {
    const all = checkBorder(measure, b)
    return { top: all, right: all, bottom: all, left: all }
  }
  return {
    top: checkBorder(measure, b.top),
    right: checkBorder(measure, b.right),
    bottom: checkBorder(measure, b.bottom),
    left: checkBorder(measure, b.left)
  }
}

const widthsOf = (borders: Borders): Edges => ({
  top: borders.top?.width ?? 0,
  right: borders.right?.width ?? 0,
  bottom: borders.bottom?.width ?? 0,
  left: borders.left?.width ?? 0
})

export const radiiOf = (box: BoxNode, measure: Measure): Corners => {
  const r = box.radius
  if (r === undefined) return { topLeft: 0, topRight: 0, bottomRight: 0, bottomLeft: 0 }
  if (typeof r === "number") {
    const v = finiteAtLeast(measure, r, 0, "radius")
    return { topLeft: v, topRight: v, bottomRight: v, bottomLeft: v }
  }
  const corner = (v: number | undefined) => v === undefined ? 0 : finiteAtLeast(measure, v, 0, "radius")
  return {
    topLeft: corner(r.topLeft),
    topRight: corner(r.topRight),
    bottomRight: corner(r.bottomRight),
    bottomLeft: corner(r.bottomLeft)
  }
}

/**
 * Corner radii scaled down together, as CSS does, so the corners on each side never add up
 * to more than the side.
 */
export const fitRadii = (radii: Corners, width: number, height: number): Corners => {
  const ratio = (a: number, b: number, side: number) => a + b > side ? side / (a + b) : 1
  const scale = Math.min(
    ratio(radii.topLeft, radii.topRight, width),
    ratio(radii.bottomLeft, radii.bottomRight, width),
    ratio(radii.topLeft, radii.bottomLeft, height),
    ratio(radii.topRight, radii.bottomRight, height)
  )
  return scale >= 1 ? radii : {
    topLeft: radii.topLeft * scale,
    topRight: radii.topRight * scale,
    bottomRight: radii.bottomRight * scale,
    bottomLeft: radii.bottomLeft * scale
  }
}

/** A length in points, a percentage of `of`, or undefined when it is a percentage of nothing. */
export const resolveLength = (
  measure: Measure,
  length: Length | undefined,
  of: number | undefined,
  what: string
): number | undefined => {
  if (length === undefined) return undefined
  if (typeof length === "number") return finiteAtLeast(measure, length, 0, what)
  const match = /^(\d+(?:\.\d+)?|\.\d+)%$/.exec(length)
  if (match === null) {
    return measure.fail(`PDF box ${what} must be a number or a percentage like "50%", got "${length}"`)
  }
  return of === undefined ? undefined : of * Number(match[1]) / 100
}

/** Holds a value between limits; the minimum wins when they cross, as in CSS. */
const within = (value: number, min: number | undefined, max: number | undefined): number =>
  Math.max(min ?? 0, max === undefined ? value : Math.min(value, max))

/** Holds a width to a box's `minWidth` and `maxWidth`, percentages being of `of`. */
export const limitWidth = (measure: Measure, node: Node, width: number, of: number | undefined): number =>
  isBox(node)
    ? within(
      width,
      resolveLength(measure, node.minWidth, of, "minWidth"),
      resolveLength(measure, node.maxWidth, of, "maxWidth")
    )
    : width

/** Holds a height to a box's `minHeight` and `maxHeight`; percentages of nothing do not count. */
const limitHeight = (measure: Measure, node: Node, height: number, of: number | undefined): number =>
  isBox(node)
    ? within(
      height,
      resolveLength(measure, node.minHeight, of, "minHeight"),
      resolveLength(measure, node.maxHeight, of, "maxHeight")
    )
    : height

const gapOf = (box: BoxNode, measure: Measure): number =>
  box.gap === undefined ? 0 : finiteAtLeast(measure, box.gap, 0, "gap")

const growOf = (node: Node, measure: Measure): number =>
  isBox(node) && node.grow !== undefined ? finiteAtLeast(measure, node.grow, 0, "grow") : 0

const shrinkOf = (node: Node, measure: Measure): number =>
  isBox(node) && node.shrink !== undefined ? finiteAtLeast(measure, node.shrink, 0, "shrink") : 1

const isAbsolute = (node: Node): node is BoxNode => isBox(node) && node.position !== undefined

const flowChildren = (box: BoxNode): ReadonlyArray<Node> => Arr.filter(box.children, (c) => !isAbsolute(c))

const isRow = (box: BoxNode) => box.direction === "row"

const alignOf = (parent: BoxNode, child: Node): Align =>
  (isBox(child) ? child.alignSelf : undefined) ?? parent.align ?? "stretch"

const horizontal = (box: BoxNode, measure: Measure): number => {
  const p = paddingOf(box, measure)
  const b = widthsOf(bordersOf(box, measure))
  return p.left + p.right + b.left + b.right
}

const vertical = (box: BoxNode, measure: Measure): number => {
  const p = paddingOf(box, measure)
  const b = widthsOf(bordersOf(box, measure))
  return p.top + p.bottom + b.top + b.bottom
}

/** How long the lines of a turned box are when its height is not decided by what is around it. */
const lineLength = ({ content, engine, longest }: Turned): number => Math.min(engine.maxContent(content), longest)

// -- Intrinsic widths ----------------------------------------------------------

/** Measures intrinsic widths once per block. */
export interface Engine {
  readonly measure: Measure
  readonly maxContent: (node: Node) => number
  readonly minContent: (node: Node) => number
  /** Boxes already laid out, by box and then by the size they were given. */
  readonly laid: WeakMap<BoxNode, Map<string, LaidBox>>
}

export const makeEngine = (measure: Measure): Engine => {
  const maxCache = new WeakMap<Node, number>()
  const minCache = new WeakMap<Node, number>()
  const fixedWidth = (node: Node): number | undefined =>
    isBox(node) && typeof node.width === "number" ? finiteAtLeast(measure, node.width, 0, "width") : undefined
  const turnedWidth = (box: BoxNode, max: boolean): number => {
    const turned = measure.turned(box)!
    const { content, crosses, engine } = turned
    if (!crosses) return max ? engine.maxContent(content) : engine.minContent(content)
    const set = resolveLength(measure, box.height, undefined, "height")
    const height = limitHeight(measure, box, set ?? lineLength(turned) + vertical(box, measure), undefined)
    return layout(engine, content, Math.max(0, height - vertical(box, measure)), undefined).height
  }
  const intrinsic = (node: Node, max: boolean): number => {
    const cache = max ? maxCache : minCache
    const cached = cache.get(node)
    if (cached !== undefined) return cached
    let value: number
    const fixed = fixedWidth(node)
    if (fixed !== undefined) value = fixed
    else if (!isBox(node)) value = max ? measure.maxContent(node) : measure.minContent(node)
    else if (measure.turned(node) !== undefined) value = turnedWidth(node, max) + horizontal(node, measure)
    else {
      const children = flowChildren(node)
      const widths = Arr.map(children, (c) => intrinsic(c, max))
      const gaps = gapOf(node, measure) * Math.max(0, children.length - 1)
      const inner = isRow(node) && (max || node.wrap !== true)
        ? Num.sumAll(widths) + gaps
        : Arr.reduce(widths, 0, Math.max)
      value = inner + horizontal(node, measure)
    }
    value = limitWidth(measure, node, value, undefined)
    cache.set(node, value)
    return value
  }
  return {
    measure,
    maxContent: (node) => intrinsic(node, true),
    minContent: (node) => intrinsic(node, false),
    laid: new WeakMap()
  }
}

/** CSS's fit-content: as wide as the content, no wider than `available`, no narrower than its words. */
export const fitContent = (engine: Engine, node: Node, available: number): number => {
  const max = engine.maxContent(node)
  return available >= max ? max : Math.max(engine.minContent(node), available)
}

// -- Flexing -------------------------------------------------------------------

interface FlexItem {
  readonly basis: number
  readonly min: number
  readonly max: number
  readonly grow: number
  readonly shrink: number
}

/** An item's size before any flexing: its basis, held to its limits. */
const startSize = (item: FlexItem): number => within(item.basis, item.min, item.max)

/**
 * The main sizes of a line's items once free space is shared out (grow) or taken back
 * (shrink, in proportion to shrink x basis). Items that reach a limit stay there and the
 * rest share again, as CSS resolves flexible lengths.
 */
const flexSizes = (items: ReadonlyArray<FlexItem>, space: number): Array<number> => {
  const sizes = Arr.map(items, startSize)
  const room = space - Num.sumAll(sizes)
  if (Math.abs(room) <= eps) return sizes
  const growing = room > 0
  const factor = (item: FlexItem) => growing ? item.grow : item.shrink
  const frozen = Arr.map(
    items,
    (item, i) => factor(item) === 0 || (growing ? item.basis > sizes[i]! : item.basis < sizes[i]!)
  )
  const freeSpace = () => space - Num.sumAll(Arr.map(items, (item, i) => frozen[i] === true ? sizes[i]! : item.basis))
  const initial = freeSpace()
  while (Arr.some(frozen, (f) => !f)) {
    const factors = Arr.map(items, (item, i) => frozen[i] === true ? 0 : factor(item))
    const total = Num.sumAll(factors)
    // Factors that add up to less than 1 take only that part of the space
    const free = total < 1 && Math.abs(initial * total) < Math.abs(freeSpace()) ? initial * total : freeSpace()
    const weights = growing ? factors : Arr.map(items, (item, i) => factors[i]! * item.basis)
    const weight = Num.sumAll(weights)
    const targets = Arr.map(items, (item, i) => item.basis + (weight > 0 ? free * weights[i]! / weight : 0))
    const held = Arr.map(items, (item, i) => within(targets[i]!, item.min, item.max))
    const violation = Num.sumAll(Arr.map(items, (_, i) => frozen[i] === true ? 0 : held[i]! - targets[i]!))
    Arr.forEach(items, (_, i) => {
      if (frozen[i] === true) return
      const over = held[i]! - targets[i]!
      if (!(Math.abs(violation) > eps) || (violation > 0 ? over > 0 : over < 0)) {
        sizes[i] = held[i]!
        frozen[i] = true
      }
    })
  }
  return sizes
}

/** Where each item starts along the main axis, and the extra space between items. */
const justifyOffsets = (
  justify: Justify | undefined,
  sizes: ReadonlyArray<number>,
  gaps: ReadonlyArray<number>,
  space: number
): Array<number> => {
  const n = sizes.length
  const used = Num.sumAll(sizes) + Num.sumAll(gaps)
  const free = space - used
  let lead = 0
  let between = 0
  switch (justify) {
    case "center":
      lead = free / 2
      break
    case "end":
      lead = free
      break
    case "space-between":
      if (free > 0 && n > 1) between = free / (n - 1)
      break
    case "space-around":
      if (free > 0) {
        between = free / n
        lead = between / 2
      }
      break
    case "space-evenly":
      if (free > 0) {
        between = free / (n + 1)
        lead = between
      }
      break
    default:
      break
  }
  const offsets: Array<number> = []
  let at = lead
  Arr.forEach(sizes, (size, i) => {
    offsets.push(at)
    at += size + (gaps[i] ?? 0) + between
  })
  return offsets
}

const crossOffset = (align: Align, lineSize: number, size: number): number =>
  align === "center" ? (lineSize - size) / 2 : align === "end" ? lineSize - size : 0

/** Breaks items into lines no longer than `space` (all on one line when not wrapping). */
const breakLines = (
  bases: ReadonlyArray<number>,
  gaps: (i: number) => number,
  space: number | undefined,
  wrap: boolean
): Array<{ start: number; end: number }> => {
  if (!wrap || space === undefined || bases.length === 0) return [{ start: 0, end: bases.length }]
  const lines: Array<{ start: number; end: number }> = []
  let start = 0
  let used = 0
  Arr.forEach(bases, (basis, i) => {
    if (i > start && used + gaps(i - 1) + basis > space + eps) {
      lines.push({ start, end: i })
      start = i
      used = basis
    } else used += (i > start ? gaps(i - 1) : 0) + basis
  })
  lines.push({ start, end: bases.length })
  return lines
}

/** The space after each item of a line but the last. */
const gapsBetween = (start: number, end: number, between: (i: number) => number): Array<number> =>
  Array.from({ length: Math.max(0, end - start - 1) }, (_, k) => between(start + k))

// -- Layout --------------------------------------------------------------------

const leaf = (node: Node, x: number, y: number, width: number, height: number): LaidLeaf => ({
  _tag: "Leaf",
  node,
  x,
  y,
  width,
  height
})

const moved = (laid: Laid, x: number, y: number): Laid => ({ ...laid, x, y })

/** Lays out a child `width` wide, `height` tall when that is decided, else as tall as its content. */
const layoutChild = (
  engine: Engine,
  node: Node,
  width: number,
  height: number | undefined,
  of: number | undefined
): Laid =>
  isBox(node)
    ? layout(engine, node, width, height, of)
    : leaf(node, 0, 0, width, engine.measure.height(node, width))

/**
 * Lays out a box `width` wide (padding and border included), `height` tall when that is
 * decided by its parent, otherwise as tall as its content or its own height. Limits of its
 * height in percent are of `of`, the height inside its parent.
 */
export const layout = (
  engine: Engine,
  box: BoxNode,
  width: number,
  height: number | undefined,
  of?: number
): LaidBox => {
  // Stretching lays a box out twice, so without the cache nested rows would double the work at each level
  const known = engine.laid.get(box) ?? new Map<string, LaidBox>()
  engine.laid.set(box, known)
  const own = height ?? resolveLength(engine.measure, box.height, undefined, "height")
  const decided = own === undefined ? undefined : limitHeight(engine.measure, box, own, of)
  const limits = typeof box.minHeight === "string" || typeof box.maxHeight === "string" ? `/${of}` : ""
  const key = `${width}/${decided ?? ""}${limits}`
  const cached = known.get(key)
  if (cached !== undefined) return cached
  const natural = layoutBox(engine, box, width, decided)
  // Content outside the box's height limits is laid out again in the height it gets
  const limited = limitHeight(engine.measure, box, natural.height, of)
  const laid = Math.abs(limited - natural.height) <= eps ? natural : layoutBox(engine, box, width, limited)
  known.set(key, laid)
  return laid
}

const layoutBox = (engine: Engine, box: BoxNode, width: number, height: number | undefined): LaidBox => {
  const { measure } = engine
  const padding = paddingOf(box, measure)
  const borders = bordersOf(box, measure)
  const borderWidth = widthsOf(borders)
  const radii = radiiOf(box, measure)
  const gap = gapOf(box, measure)
  const left = padding.left + borderWidth.left
  const top = padding.top + borderWidth.top
  const innerW = Math.max(0, width - left - padding.right - borderWidth.right)
  const innerH = height === undefined
    ? undefined
    : Math.max(0, height - top - padding.bottom - borderWidth.bottom)
  const turned = measure.turned(box)
  const children = turned === undefined ? flowChildren(box) : []
  const row = isRow(box)

  const explicitWidth = (c: Node) => isBox(c) ? resolveLength(measure, c.width, innerW, "width") : undefined
  const explicitHeight = (c: Node) => isBox(c) ? resolveLength(measure, c.height, innerH, "height") : undefined
  // Spacing between blocks applies in a column, between siblings only
  const between = (i: number) =>
    row ? gap : gap + measure.spacing(children[i]!).after + measure.spacing(children[i + 1]!).before

  const flow: Array<Laid> = []
  let lines: Array<{ start: number; end: number }>
  let contentHeight: number
  const lineTops: Array<number> = []

  if (row) {
    const items = Arr.map(children, (c): FlexItem => {
      // A box given a width keeps it; the rest shrink no narrower than their longest word
      const fixed = explicitWidth(c)
      return {
        basis: fixed ?? engine.maxContent(c),
        min: limitWidth(measure, c, fixed ?? engine.minContent(c), innerW),
        max: limitWidth(measure, c, Number.POSITIVE_INFINITY, innerW),
        grow: growOf(c, measure),
        shrink: shrinkOf(c, measure)
      }
    })
    lines = breakLines(Arr.map(items, startSize), between, innerW, box.wrap === true)
    const laidLines = Arr.map(lines, ({ end, start }) => {
      const lineItems = items.slice(start, end)
      const gaps = gapsBetween(start, end, between)
      const sizes = flexSizes(lineItems, innerW - Num.sumAll(gaps))
      const laid = Arr.map(
        sizes,
        (size, k) => layoutChild(engine, children[start + k]!, size, explicitHeight(children[start + k]!), innerH)
      )
      return { start, end, sizes, gaps, laid, cross: Arr.reduce(laid, 0, (m, l) => Math.max(m, l.height)) }
    })
    // A single line fills a box of decided height; several share out what is left
    const crossSizes = Arr.map(laidLines, (l) => l.cross)
    if (innerH !== undefined) {
      if (box.wrap !== true) crossSizes[0] = innerH
      else {
        const extra = innerH - Num.sumAll(crossSizes) - gap * Math.max(0, laidLines.length - 1)
        if (extra > 0) Arr.forEach(crossSizes, (_, i) => (crossSizes[i] = crossSizes[i]! + extra / laidLines.length))
      }
    }
    let y = top
    Arr.forEach(laidLines, (line, li) => {
      const lineCross = crossSizes[li]!
      lineTops.push(y)
      const offsets = justifyOffsets(box.justify, line.sizes, line.gaps, innerW)
      Arr.forEach(line.laid, (laid, k) => {
        const child = children[line.start + k]!
        const align = alignOf(box, child)
        const stretched = align === "stretch" && isBox(child) && explicitHeight(child) === undefined
        const final = stretched && Math.abs(laid.height - lineCross) > eps
          ? layout(engine, child, line.sizes[k]!, lineCross, innerH)
          : laid
        flow.push(moved(final, left + offsets[k]!, y + crossOffset(align, lineCross, final.height)))
      })
      y += lineCross + (li < laidLines.length - 1 ? gap : 0)
    })
    contentHeight = y - top
  } else {
    const widths = Arr.map(children, (c) => {
      const fixed = explicitWidth(c)
      const free = alignOf(box, c) === "stretch" ? innerW : fitContent(engine, c, innerW)
      return limitWidth(measure, c, fixed ?? free, innerW)
    })
    const natural = Arr.map(children, (c, i) => layoutChild(engine, c, widths[i]!, explicitHeight(c), innerH))
    const items = Arr.map(children, (c, i): FlexItem => {
      const fixed = explicitHeight(c)
      const content = fixed === undefined
        ? natural[i]!.height
        : layoutChild(engine, c, widths[i]!, undefined, innerH).height
      return {
        basis: natural[i]!.height,
        min: limitHeight(measure, c, fixed === undefined ? content : Math.min(fixed, content), innerH),
        max: limitHeight(measure, c, Number.POSITIVE_INFINITY, innerH),
        grow: growOf(c, measure),
        shrink: shrinkOf(c, measure)
      }
    })
    lines = breakLines(Arr.map(items, startSize), between, innerH, box.wrap === true)
    let x = left
    Arr.forEach(lines, ({ end, start }, li) => {
      const lineItems = items.slice(start, end)
      const gaps = gapsBetween(start, end, between)
      const sizes = innerH === undefined
        ? Arr.map(lineItems, startSize)
        : flexSizes(lineItems, innerH - Num.sumAll(gaps))
      const lineCross = lines.length === 1 ? innerW : Arr.reduce(widths.slice(start, end), 0, Math.max)
      const offsets = justifyOffsets(box.justify, sizes, gaps, innerH ?? Num.sumAll(sizes) + Num.sumAll(gaps))
      Arr.forEach(sizes, (size, k) => {
        const i = start + k
        const child = children[i]!
        const align = alignOf(box, child)
        const stretchWidth = align === "stretch" && explicitWidth(child) === undefined && lines.length > 1
        const w = stretchWidth ? limitWidth(measure, child, lineCross, innerW) : widths[i]!
        const decided = explicitHeight(child) !== undefined || Math.abs(size - natural[i]!.height) > eps
        const laid = w === widths[i]! && !decided
          ? natural[i]!
          : isBox(child)
          ? layout(engine, child, w, decided ? size : undefined, innerH)
          : leaf(child, 0, 0, w, decided ? size : engine.measure.height(child, w))
        flow.push(moved(laid, x + crossOffset(align, lineCross, w), top + offsets[k]!))
      })
      x += lineCross + (li < lines.length - 1 ? gap : 0)
    })
    contentHeight = lines.length === 0 || children.length === 0
      ? 0
      : Arr.reduce(flow, 0, (m, l) => Math.max(m, l.y + l.height)) - top
  }

  const inside = turned === undefined
    ? undefined
    : turned.crosses
    ? layout(turned.engine, turned.content, innerH ?? lineLength(turned), innerW)
    : layout(turned.engine, turned.content, innerW, innerH)
  if (inside !== undefined) contentHeight = turned!.crosses ? inside.width : inside.height
  const finalHeight = height ?? contentHeight + top + padding.bottom + borderWidth.bottom

  // From right to left everything is where it would be in a mirror
  const across = (laid: Laid) => box.rightToLeft === true ? left + left + innerW - laid.x - laid.width : laid.x

  // Absolute children sit in the padding box
  const px = borderWidth.left
  const py = borderWidth.top
  const pw = Math.max(0, width - borderWidth.left - borderWidth.right)
  const ph = Math.max(0, finalHeight - borderWidth.top - borderWidth.bottom)
  const absolute = Arr.map(
    turned === undefined ? Arr.filter(box.children, isAbsolute) : turned.absolute,
    (child) => {
      const laid = layoutAbsolute(engine, child, { x: px, y: py, width: pw, height: ph }, { x: left, y: top })
      return child.position?.left === undefined && child.position?.right === undefined
        ? { ...laid, x: across(laid) }
        : laid
    }
  )

  return {
    _tag: "Box",
    node: box,
    x: 0,
    y: 0,
    width,
    height: finalHeight,
    padding,
    borders,
    borderWidth,
    radii: fitRadii(radii, width, finalHeight),
    flow: box.rightToLeft === true ? Arr.map(flow, (laid) => moved(laid, across(laid), laid.y)) : flow,
    lines,
    lineTops,
    absolute,
    turned: inside
  }
}

/**
 * Lays out an absolutely positioned box inside `area` (its parent's padding box, or the
 * page); a side left out of `position` puts the box where the parent's content starts.
 */
export const layoutAbsolute = (
  engine: Engine,
  box: BoxNode,
  area: { readonly x: number; readonly y: number; readonly width: number; readonly height: number },
  start: { readonly x: number; readonly y: number }
): LaidBox => {
  const { measure } = engine
  const pos = box.position ?? {}
  const offset = (v: number | undefined, what: string) =>
    v === undefined
      ? undefined
      : Number.isFinite(v)
      ? v
      : measure.fail(`PDF box position ${what} must be finite, got ${v}`)
  const l = offset(pos.left, "left")
  const r = offset(pos.right, "right")
  const t = offset(pos.top, "top")
  const b = offset(pos.bottom, "bottom")
  const free = resolveLength(measure, box.width, area.width, "width") ??
    (l !== undefined && r !== undefined
      ? Math.max(0, area.width - l - r)
      : l === undefined && r === undefined
      ? fitContent(engine, box, area.width - (start.x - area.x))
      : fitContent(engine, box, area.width - (l ?? 0) - (r ?? 0)))
  const width = limitWidth(measure, box, free, area.width)
  const fixedHeight = resolveLength(measure, box.height, area.height, "height") ??
    (t !== undefined && b !== undefined ? Math.max(0, area.height - t - b) : undefined)
  const laid = layout(engine, box, width, fixedHeight, area.height)
  const x = l !== undefined ? area.x + l : r !== undefined ? area.x + area.width - r - width : start.x
  const y = t !== undefined ? area.y + t : b !== undefined ? area.y + area.height - b - laid.height : start.y
  return { ...laid, x, y }
}

// -- Splitting between pages ---------------------------------------------------

/**
 * A box that is never split between pages: one with a set or greatest height, a column that wraps,
 * or one whose lines run another way.
 */
const unsplittable = (box: BoxNode, measure: Measure): boolean =>
  measure.turned(box) !== undefined || box.height !== undefined || box.maxHeight !== undefined ||
  (box.wrap === true && !isRow(box))

const pinned = (node: Node, width: number): BoxNode =>
  isBox(node)
    ? { ...node, width, minWidth: undefined, maxWidth: undefined, grow: 0, shrink: 0 }
    : { _tag: "Box", children: [node], width, grow: 0, shrink: 0 }

const placeholder = (width: number): BoxNode => ({ _tag: "Box", children: [], width, grow: 0, shrink: 0 })

const sides = (box: BoxNode, measure: Measure) => ({
  padding: paddingOf(box, measure),
  borders: bordersOf(box, measure),
  radii: radiiOf(box, measure)
})

/** The part of a box before a page break: it keeps its top edge and loses its bottom one. */
const headOf = (box: BoxNode, children: ReadonlyArray<Node>, measure: Measure): BoxNode => {
  const { borders, padding, radii } = sides(box, measure)
  return {
    ...box,
    children,
    padding: { ...padding, bottom: 0 },
    border: { ...borders, bottom: undefined },
    radius: { ...radii, bottomLeft: 0, bottomRight: 0 },
    spaceAfter: 0
  }
}

/** The part of a box after a page break: it keeps its bottom edge and loses its top one. */
const tailOf = (box: BoxNode, children: ReadonlyArray<Node>, measure: Measure): BoxNode => {
  const { borders, padding, radii } = sides(box, measure)
  return {
    ...box,
    children,
    padding: { ...padding, top: 0 },
    border: { ...borders, top: undefined },
    radius: { ...radii, topLeft: 0, topRight: 0 },
    breakBefore: false,
    spaceBefore: 0
  }
}

const splitChild = (engine: Engine, node: Node, width: number, available: number, force: boolean): Split | undefined =>
  isBox(node)
    ? split(engine, node, width, undefined, available, force)
    : engine.measure.split(node, width, available, force)

/**
 * Splits the items of a row's line at the same depth, `available` below the line's top,
 * keeping each item's width so the columns line up on both pages. An item that fits stays
 * whole wherever `align` had placed it. The tail is empty when nothing carries on.
 */
const splitRow = (
  engine: Engine,
  items: ReadonlyArray<{ readonly node: Node; readonly laid: Laid }>,
  available: number,
  force: boolean
): { readonly head: Array<Node>; readonly tail: Array<Node> } | undefined => {
  const head: Array<Node> = []
  const tail: Array<Node> = []
  let carried = false
  for (const { laid, node } of items) {
    if (laid.height <= available + eps) {
      head.push(pinned(node, laid.width))
      tail.push(placeholder(laid.width))
      continue
    }
    const piece = splitChild(engine, node, laid.width, available, force)
    if (piece === undefined) return undefined
    if (piece.tail !== undefined) carried = true
    head.push(pinned(piece.head, laid.width))
    tail.push(piece.tail === undefined ? placeholder(laid.width) : pinned(piece.tail, laid.width))
  }
  return { head, tail: carried ? tail : [] }
}

/**
 * Splits a box laid out `width` wide so its first part is at most `available` tall. Undefined
 * when nothing fits; with `force`, something always goes in the first part. A box whose
 * content fits but whose bottom padding and border don't stays whole. One that keeps
 * together is split only when forced: at the top of a page, where it can't fit any better.
 */
export const split = (
  engine: Engine,
  box: BoxNode,
  width: number,
  height: number | undefined,
  available: number,
  force: boolean
): Split | undefined => {
  const { measure } = engine
  const laid = layout(engine, box, width, height)
  if (laid.height <= available + eps) return { head: box, tail: undefined }
  if (unsplittable(box, measure)) return force ? { head: box, tail: undefined } : undefined
  if (box.keepTogether === true && !force) return undefined
  if (box.minHeight !== undefined) {
    // Only content is cut: a box that is just too tall for the room left moves on whole
    const plain: BoxNode = { ...box, minHeight: undefined }
    if (layout(engine, plain, width, height).height > available + eps) {
      return split(engine, plain, width, height, available, force)
    }
    return force ? { head: box, tail: undefined } : undefined
  }
  const top = laid.padding.top + laid.borderWidth.top
  const inner = available - top
  const children = flowChildren(box)
  const absolute = Arr.filter(box.children, isAbsolute)
  const contentBottom = Arr.reduce(laid.flow, top, (m, l) => Math.max(m, l.y + l.height))
  if (contentBottom <= available + eps) return { head: box, tail: undefined }
  if (inner <= eps && !force) return undefined

  if (isRow(box)) {
    // Whole lines go first; the line the break falls in is split like a row of its own
    for (const [li, line] of laid.lines.entries()) {
      const lineLaid = laid.flow.slice(line.start, line.end)
      const lineTop = laid.lineTops[li]! - top
      const lineBottom = lineTop + Arr.reduce(lineLaid, 0, (m, l) => Math.max(m, l.height))
      if (lineBottom <= inner + eps) continue
      const firstLine = li === 0
      const cut = splitRow(
        engine,
        Arr.map(lineLaid, (l, k) => ({ node: children[line.start + k]!, laid: l })),
        inner - lineTop,
        force && firstLine
      )
      const before = children.slice(0, line.start)
      const after = children.slice(line.end)
      if (cut === undefined) {
        if (firstLine) return undefined
        return {
          head: headOf(box, [...before, ...absolute], measure),
          tail: tailOf(box, children.slice(line.start), measure)
        }
      }
      // Nothing carries on, so the box keeps its bottom edge
      if (cut.tail.length === 0 && after.length === 0) return { head: box, tail: undefined }
      return {
        head: headOf(box, [...before, ...cut.head, ...absolute], measure),
        tail: tailOf(box, [...cut.tail, ...after], measure)
      }
    }
    return { head: box, tail: undefined }
  }

  for (const [i, child] of children.entries()) {
    const childLaid = laid.flow[i]!
    const childTop = childLaid.y - top
    if (childTop + childLaid.height <= inner + eps) continue
    const piece = splitChild(engine, child, childLaid.width, inner - childTop, force && i === 0)
    const rest = children.slice(i + 1)
    if (piece === undefined) {
      if (i === 0) return undefined
      return {
        head: headOf(box, [...children.slice(0, i), ...absolute], measure),
        tail: tailOf(box, children.slice(i), measure)
      }
    }
    const headChildren = [...children.slice(0, i), piece.head, ...absolute]
    const tailChildren = piece.tail === undefined ? rest : [piece.tail, ...rest]
    if (tailChildren.length === 0) return { head: box, tail: undefined }
    return { head: headOf(box, headChildren, measure), tail: tailOf(box, tailChildren, measure) }
  }
  return { head: box, tail: undefined }
}
