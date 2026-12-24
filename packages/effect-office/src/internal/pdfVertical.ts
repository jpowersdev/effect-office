/**
 * Vertical pages for the PDF writer. Blocks are laid out as if lines ran across the page and
 * followed each other down it, and the page is then turned: "along" a line is down the page, and
 * the next line is to the left (`vertical-rl`) or the right (`vertical-lr`). What a box says about
 * its sides is about the page as it is seen, so it is translated before layout, and back after.
 *
 * @internal
 */
import type { WritingMode } from "./fontShape.ts"
import type { BoxNode, CornersSpec, Edges, SidesSpec } from "./pdfBox.ts"
import type { Matrix } from "./pdfRichText.ts"

export const isVertical = (mode: WritingMode): boolean => mode !== "horizontal-tb"

type Side = "top" | "right" | "bottom" | "left"
type Corner = "topLeft" | "topRight" | "bottomRight" | "bottomLeft"

/** For each side as laid out, the side of the page it is seen on. */
const seenSides: Readonly<Record<WritingMode, Readonly<Record<Side, Side>>>> = {
  "horizontal-tb": { top: "top", right: "right", bottom: "bottom", left: "left" },
  "vertical-rl": { top: "right", right: "bottom", bottom: "left", left: "top" },
  "vertical-lr": { top: "left", right: "bottom", bottom: "right", left: "top" }
}

const seenCorners: Readonly<Record<WritingMode, Readonly<Record<Corner, Corner>>>> = {
  "horizontal-tb": {
    topLeft: "topLeft",
    topRight: "topRight",
    bottomRight: "bottomRight",
    bottomLeft: "bottomLeft"
  },
  "vertical-rl": {
    topLeft: "topRight",
    topRight: "bottomRight",
    bottomRight: "bottomLeft",
    bottomLeft: "topLeft"
  },
  "vertical-lr": {
    topLeft: "topLeft",
    topRight: "bottomLeft",
    bottomRight: "bottomRight",
    bottomLeft: "topRight"
  }
}

/** Sides seen on the page as the sides that are laid out; with `back`, the other way round. */
const turnSides = <A>(sides: SidesSpec<A>, mode: WritingMode, back: boolean): SidesSpec<A> => {
  const seen = seenSides[mode]
  const out: { -readonly [K in Side]?: A | undefined } = {}
  for (const side of ["top", "right", "bottom", "left"] as const) {
    const [from, to] = back ? [side, seen[side]] : [seen[side], side]
    if (sides[from] !== undefined) out[to] = sides[from]
  }
  return out
}

const turnCorners = (corners: CornersSpec, mode: WritingMode, back: boolean): CornersSpec => {
  const seen = seenCorners[mode]
  const out: { -readonly [K in Corner]?: number | undefined } = {}
  for (const corner of ["topLeft", "topRight", "bottomRight", "bottomLeft"] as const) {
    const [from, to] = back ? [corner, seen[corner]] : [seen[corner], corner]
    if (corners[from] !== undefined) out[to] = corners[from]
  }
  return out
}

/** What a box says about its own size and sides, for the layout of a vertical page or back from it. */
export const turnBox = <B extends BoxNode>(box: B, mode: WritingMode, back: boolean): B => {
  if (!isVertical(mode)) return box
  const { border, height, maxHeight, maxWidth, minHeight, minWidth, padding, position, radius, width } = box
  return {
    ...box,
    width: height,
    height: width,
    minWidth: minHeight,
    minHeight: minWidth,
    maxWidth: maxHeight,
    maxHeight: maxWidth,
    padding: typeof padding === "object" ? turnSides(padding, mode, back) : padding,
    border: border === undefined || "width" in border || "color" in border ? border : turnSides(border, mode, back),
    radius: typeof radius === "object" ? turnCorners(radius, mode, back) : radius,
    position: position === undefined ? undefined : turnSides(position, mode, back)
  }
}

/** A rectangle of a page, `x` and `y` its bottom left. */
export interface Area {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}

/**
 * The matrix from the space that blocks in `area` are laid out in to the page. In that space the
 * area starts at the origin, x is along the lines and y goes up against the order of the lines.
 */
export const areaMatrix = (mode: WritingMode, { height, width, x, y }: Area): Matrix =>
  mode === "horizontal-tb"
    ? [1, 0, 0, 1, x, y]
    : mode === "vertical-rl"
    ? [0, -1, 1, 0, x, y + height]
    : [0, -1, -1, 0, x + width, y + height]

/** The four margins of a page as the sides that are laid out. */
export const turnEdges = ({ bottom, left, right, top }: Edges, mode: WritingMode): Edges =>
  mode === "horizontal-tb"
    ? { top, right, bottom, left }
    : mode === "vertical-rl"
    ? { top: right, right: bottom, bottom: left, left: top }
    : { top: left, right: bottom, bottom: right, left: top }
