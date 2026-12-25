/**
 * Reads how DrawingML says things look: fills, lines and effects, given outright or as references
 * to the styles of the theme.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Option from "effect/Option"
import * as Record from "effect/Record"
import * as Str from "effect/String"
import type { Color } from "../colorGlyphs/paint.ts"
import { child, descend, descendants, elements } from "../xml.ts"
import { black, colorIn, type Scheme, share } from "./drawingColor.ts"
import type { Blend, Effects, Shadow } from "./effect.ts"
import {
  type Edges,
  type Fill,
  type GradientStop,
  noEdges,
  none,
  patternRows,
  type PictureFill,
  solid
} from "./fill.ts"
import type { EndKind, Line, LineEnd } from "./line.ts"
import {
  blackAndWhiteFilter,
  duotoneFilter,
  grayFilter,
  lightFilter,
  type PictureFile,
  pictureFile,
  pictureKind
} from "./pictureFile.ts"
import type { Canvas, Rect } from "./svgCanvas.ts"

/** Where the parts of a drawing are looked up: colors, theme styles and the files it links to. */
export interface DrawingContext {
  readonly canvas: Canvas
  readonly scheme: Scheme
  /** The theme's `a:fmtScheme`. */
  readonly formats: Xml.Element | undefined
  /** The part a relationship leads to. */
  readonly file: (id: string) => { readonly path: string; readonly bytes: Uint8Array | undefined } | undefined
  /** Where the styles of the theme look their pictures up. */
  readonly themeFile: DrawingContext["file"]
  /** The fill of the group a shape is in, for shapes that take it. */
  readonly groupFill: Fill | undefined
  /** Where that group is on the slide. */
  readonly groupBox?: Rect | undefined
}

export const points = (value: string | undefined): number | undefined => {
  if (value === undefined) return undefined
  // Lengths can have a unit, though files hardly ever do
  const [, number = "", unit = ""] = /^\s*(-?[\d.]+)(mm|cm|in|pt|pc|pi)?\s*$/.exec(value) ?? []
  if (number === "") return undefined
  const size = Number(number)
  if (!Number.isFinite(size)) return undefined
  switch (unit) {
    case "mm":
      return size * 72 / 25.4
    case "cm":
      return size * 72 / 2.54
    case "in":
      return size * 72
    case "pt":
      return size
    case "pc":
    case "pi":
      return size * 12
    default:
      return size / 12_700
  }
}

export const isOn = (value: string | undefined): boolean | undefined =>
  value === undefined ? undefined : value === "1" || value === "true" || value === "on"

export const degrees = (value: string | undefined): number => {
  const angle = Number(value ?? 0) / 60_000
  return Number.isFinite(angle) ? angle : 0
}

const edgesOf = (rect: Xml.Element | undefined): Edges =>
  rect === undefined ? noEdges : {
    left: share(rect.attributes.l) ?? 0,
    top: share(rect.attributes.t) ?? 0,
    right: share(rect.attributes.r) ?? 0,
    bottom: share(rect.attributes.b) ?? 0
  }

/** The attribute that names a relationship, whatever prefix the file has for it. */
export const linkOf = (element: Xml.Element | undefined, name: string): string | undefined => {
  if (element === undefined) return undefined
  const { attributes } = element
  const key = Arr.filter(Record.keys(attributes), Str.endsWith(`:${name}`))[0]
  return key === undefined ? undefined : attributes[key]
}

const anchors: Readonly<Record<string, readonly [number, number]>> = {
  tl: [0, 0],
  t: [0.5, 0],
  tr: [1, 0],
  l: [0, 0.5],
  ctr: [0.5, 0.5],
  r: [1, 0.5],
  bl: [0, 1],
  b: [0.5, 1],
  br: [1, 1]
}

const anchorOf = (name: string | undefined): readonly [number, number] | undefined =>
  name !== undefined && Record.has(anchors, name) ? anchors[name] : undefined

/** The colors directly in an element, such as the two of a duotone. */
const colorsIn = (element: Xml.Element, scheme: Scheme): ReadonlyArray<Color> =>
  Arr.flatMap(elements(element), (color) => {
    const read = colorIn({ ...element, children: [color] }, scheme)
    return read === undefined ? [] : [read]
  })

/** The file of a picture: its SVG version when it has one, or the picture itself. */
const pictureOf = (blip: Xml.Element, context: DrawingContext): PictureFile | undefined => {
  const vector = descendants(blip, "asvg:svgBlip")[0]
  let missed: string | undefined
  for (const from of [vector, blip]) {
    const id = linkOf(from, "embed")
    const file = id === undefined || id === "" ? undefined : context.file(id)
    if (file?.bytes === undefined) continue
    const picture = pictureFile(file.bytes, file.path)
    if (picture !== undefined) return picture
    missed = pictureKind(file.path)
  }
  context.canvas.problem(
    missed !== undefined
      ? `a picture of the kind ${missed}, which browsers do not draw`
      : linkOf(blip, "link") !== undefined
      ? "a picture that is not in the file but linked to"
      : "a picture that is missing from the file"
  )
  return undefined
}

/** Reads a picture as a fill, from an element with an `a:blip` and how it fills. */
export const readPicture = (element: Xml.Element, context: DrawingContext): PictureFill | undefined => {
  const blip = child(element, "a:blip")
  if (blip === undefined) return undefined
  const file = pictureOf(blip, context)
  if (file === undefined) return undefined
  const { canvas, scheme } = context
  let opacity = 1
  let recolor: string | undefined
  for (const change of elements(blip)) {
    switch (change.name) {
      case "a:alphaModFix":
        opacity *= share(change.attributes.amt) ?? 1
        break
      case "a:grayscl":
        recolor = grayFilter(canvas)
        break
      case "a:biLevel":
        recolor = blackAndWhiteFilter(canvas, share(change.attributes.thresh) ?? 0.5)
        break
      case "a:lum":
        recolor = lightFilter(canvas, share(change.attributes.bright) ?? 0, share(change.attributes.contrast) ?? 0)
        break
      case "a:duotone": {
        const [dark, light] = colorsIn(change, scheme)
        if (dark !== undefined && light !== undefined) recolor = duotoneFilter(canvas, dark, light)
        break
      }
      case "a:clrChange":
        canvas.problem("a picture with one of its colors replaced by another")
        break
    }
  }
  // A shape filled with a picture that is not said to stretch has it as large as it is, again and again
  const tile = child(element, "a:tile") ??
    (element.name === "a:blipFill" && child(element, "a:stretch") === undefined
      ? { ...element, name: "a:tile", attributes: {}, children: [] }
      : undefined)
  const crop = edgesOf(child(element, "a:srcRect"))
  return {
    _tag: "Picture",
    href: file.href,
    crop,
    inside: edgesOf(descend(element, "a:stretch", "a:fillRect")),
    tile: tile === undefined ? undefined : {
      width: Math.max(0.1, file.width * (share(tile.attributes.sx) ?? 1)),
      height: Math.max(0.1, file.height * (share(tile.attributes.sy) ?? 1)),
      x: points(tile.attributes.tx) ?? 0,
      y: points(tile.attributes.ty) ?? 0,
      flip: tile.attributes.flip ?? "none",
      anchor: anchorOf(tile.attributes.algn) ?? [0, 0]
    },
    opacity,
    recolor,
    turnsWithShape: isOn(element.attributes.rotWithShape) ?? false
  }
}

/** A picture by the id of its link, stretched. */
export const pictureFrom = (id: string, context: DrawingContext): PictureFill | undefined =>
  readPicture({
    name: "p:blipFill",
    attributes: {},
    children: [{ name: "a:blip", attributes: { "r:embed": id }, children: [] }]
  }, context)

const readGradient = (element: Xml.Element, scheme: Scheme): Fill | undefined => {
  const stops = Arr.flatMap(elements(child(element, "a:gsLst") ?? element), (stop): ReadonlyArray<GradientStop> => {
    const color = stop.name === "a:gs" ? colorIn(stop, scheme) : undefined
    return color === undefined ? [] : [{ offset: share(stop.attributes.pos) ?? 0, color }]
  })
  // One without colors leaves them to the style of the shape
  if (stops.length === 0) return undefined
  const path = child(element, "a:path")
  if (path !== undefined) {
    return {
      _tag: "Path",
      stops,
      circle: path.attributes.path === "circle",
      focus: edgesOf(child(path, "a:fillToRect"))
    }
  }
  const straight = child(element, "a:lin")?.attributes
  return {
    _tag: "Linear",
    stops,
    angle: degrees(straight?.ang),
    scaled: isOn(straight?.scaled) ?? false,
    turnsWithShape: isOn(element.attributes.rotWithShape) ?? true
  }
}

/** Reads one fill element, such as `a:solidFill`; `undefined` for anything else. */
export const readFill = (element: Xml.Element, context: DrawingContext): Fill | undefined => {
  const { scheme } = context
  switch (element.name) {
    case "a:noFill":
      return none
    case "a:solidFill": {
      const color = colorIn(element, scheme)
      return color === undefined ? none : solid(color)
    }
    case "a:gradFill":
      return readGradient(element, scheme)
    case "a:blipFill":
      return readPicture(element, context) ?? none
    case "a:pattFill": {
      const front = colorIn(child(element, "a:fgClr"), scheme) ?? black
      const back = colorIn(child(element, "a:bgClr"), scheme) ?? { red: 255, green: 255, blue: 255, alpha: 1 }
      const rows = patternRows(element.attributes.prst ?? "")
      return rows === undefined ? solid(back) : { _tag: "Pattern", rows, front, back }
    }
    case "a:grpFill":
      return context.groupFill ?? none
    default:
      return undefined
  }
}

/** The fill among the children of an element, such as the properties of a shape. */
export const fillIn = (element: Xml.Element | undefined, context: DrawingContext): Fill | undefined => {
  if (element === undefined) return undefined
  for (const node of elements(element)) {
    const fill = readFill(node, context)
    if (fill !== undefined) return fill
  }
  return undefined
}

/**
 * The fill that a shape has of its own, or that of its style. A gradient can say only its colors or
 * only its direction, and has the rest from the style.
 */
export const shapeFill = (
  properties: Xml.Element | undefined,
  reference: Xml.Element | undefined,
  context: DrawingContext
): Fill | undefined => {
  const own = fillIn(properties, context)
  const gradient = child(properties, "a:gradFill")
  if (gradient === undefined) return own ?? referredFill(reference, context)
  const hasWay = child(gradient, "a:lin") !== undefined || child(gradient, "a:path") !== undefined
  if (own !== undefined && hasWay) return own
  const styled = referredFill(reference, context)
  if (own === undefined) {
    const way = readGradient({ ...gradient, children: [...gradient.children, oneStop] }, context.scheme)
    return styled?._tag === "Linear" && way?._tag === "Linear" && hasWay ? { ...way, stops: styled.stops } : styled
  }
  return (styled?._tag === "Linear" || styled?._tag === "Path") && own._tag === "Linear"
    ? { ...styled, stops: own.stops }
    : own
}

const oneStop: Xml.Element = {
  name: "a:gsLst",
  attributes: {},
  children: [{
    name: "a:gs",
    attributes: { pos: "0" },
    children: [{ name: "a:srgbClr", attributes: { val: "000000" }, children: [] }]
  }]
}

/** A context in which `phClr`, the color that styles of the theme leave open, is a color. */
const withPlaceholder = (context: DrawingContext, color: Color | undefined): DrawingContext => ({
  ...context,
  file: context.themeFile,
  scheme: (name) => name === "phClr" ? color : context.scheme(name)
})

const styleAt = (list: Xml.Element | undefined, index: number): Xml.Element | undefined =>
  list === undefined ? undefined : elements(list)[index]

/** The fill that a reference such as `a:fillRef` or `p:bgRef` leads to. */
export const referredFill = (reference: Xml.Element | undefined, context: DrawingContext): Fill | undefined => {
  const index = Number(reference?.attributes.idx ?? 0)
  if (reference === undefined || !(index > 0) || index === 1000) return undefined
  const style = index > 1000
    ? styleAt(child(context.formats, "a:bgFillStyleLst"), index - 1001)
    : styleAt(child(context.formats, "a:fillStyleLst"), index - 1)
  const color = colorIn(reference, context.scheme)
  if (style === undefined) return color === undefined ? undefined : solid(color)
  return readFill(style, withPlaceholder(context, color))
}

const dashes: Readonly<Record<string, ReadonlyArray<number>>> = {
  dot: [1, 3],
  dash: [4, 3],
  lgDash: [8, 3],
  dashDot: [4, 3, 1, 3],
  lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3],
  sysDot: [1, 1],
  sysDash: [3, 1],
  sysDashDot: [3, 1, 1, 1],
  sysDashDotDot: [3, 1, 1, 1, 1, 1]
}

const endSizes: Readonly<Record<string, number>> = { sm: 2, med: 3, lg: 5 }
const endKinds: ReadonlyArray<string> = ["triangle", "stealth", "diamond", "oval", "arrow"]

const readEnd = (element: Xml.Element | undefined): LineEnd | undefined => {
  const kind = element?.attributes.type ?? "none"
  if (element === undefined || !endKinds.includes(kind)) return undefined
  return {
    kind: kind as EndKind,
    width: endSizes[element.attributes.w ?? "med"] ?? 3,
    length: endSizes[element.attributes.len ?? "med"] ?? 3
  }
}

const caps = { rnd: "round", sq: "square", flat: "butt" } as const

/**
 * Reads a line from several `a:ln` elements, each saying what those before it do not. `undefined`
 * when none of them has a fill.
 */
export const readLine = (
  lines: ReadonlyArray<{ readonly element: Xml.Element | undefined; readonly context: DrawingContext }>
): Line | undefined => {
  const given = Arr.flatMap(lines, ({ context, element }) => element === undefined ? [] : [{ context, element }])
  const first = <A>(read: (element: Xml.Element, context: DrawingContext) => A | undefined): A | undefined => {
    for (const { context, element } of given) {
      const value = read(element, context)
      if (value !== undefined) return value
    }
    return undefined
  }
  const fill = first(fillIn)
  if (fill === undefined || fill._tag === "None") return undefined
  const cap = first((line) => line.attributes.cap)
  const compound = first((line) => line.attributes.cmpd)
  return {
    fill,
    width: first((line) => points(line.attributes.w)) ?? 0.75,
    dashes: first((line): ReadonlyArray<number> | undefined => {
      const preset = child(line, "a:prstDash")
      if (preset !== undefined) return dashes[preset.attributes.val ?? "solid"] ?? []
      const custom = child(line, "a:custDash")
      return custom === undefined
        ? undefined
        : Arr.flatMap(elements(custom), ({ attributes }) => [share(attributes.d) ?? 1, share(attributes.sp) ?? 1])
    }) ?? [],
    cap: cap === "rnd" || cap === "sq" ? caps[cap] : "butt",
    join: first((line) =>
      child(line, "a:round") !== undefined
        ? "round" as const
        : child(line, "a:bevel") !== undefined
        ? "bevel" as const
        : child(line, "a:miter") !== undefined
        ? "miter" as const
        : undefined
    ) ?? "round",
    double: compound !== undefined && compound !== "sng",
    start: readEnd(first((line) => child(line, "a:headEnd"))),
    end: readEnd(first((line) => child(line, "a:tailEnd")))
  }
}

/** The line that `a:lnRef` leads to, for `readLine` to go on with. */
export const referredLine = (
  reference: Xml.Element | undefined,
  context: DrawingContext
): { readonly element: Xml.Element | undefined; readonly context: DrawingContext } => {
  const index = Number(reference?.attributes.idx ?? 0)
  return {
    element: index > 0 ? styleAt(child(context.formats, "a:lnStyleLst"), index - 1) : undefined,
    context: withPlaceholder(context, colorIn(reference, context.scheme))
  }
}

const readShadow = (element: Xml.Element, scheme: Scheme): Shadow | undefined => {
  const color = colorIn(element, scheme)
  const { attributes } = element
  return color === undefined ? undefined : {
    color,
    blur: points(attributes.blurRad) ?? 0,
    distance: points(attributes.dist) ?? 0,
    direction: degrees(attributes.dir),
    scale: [share(attributes.sx) ?? 1, share(attributes.sy) ?? 1],
    anchor: anchorOf(attributes.algn) ?? [0.5, 1],
    turnsWithShape: isOn(attributes.rotWithShape) ?? true
  }
}

const blends: Readonly<Record<string, Blend>> = {
  mult: "multiply",
  screen: "screen",
  darken: "darken",
  lighten: "lighten"
}

/** Reads the effects of an `a:effectLst`. */
export const readEffects = (list: Xml.Element | undefined, context: DrawingContext): Effects | undefined => {
  const { scheme } = context
  if (list === undefined) return undefined
  const outer = child(list, "a:outerShdw")
  const inner = child(list, "a:innerShdw")
  const glow = child(list, "a:glow")
  const glowColor = colorIn(glow, scheme)
  const mirror = child(list, "a:reflection")?.attributes
  const over = child(list, "a:fillOverlay")
  const overFill = fillIn(over, context)
  return {
    overlay: overFill === undefined
      ? undefined
      : { fill: overFill, blend: blends[over?.attributes.blend ?? "over"] ?? "normal" },
    outer: outer === undefined ? undefined : readShadow(outer, scheme),
    inner: inner === undefined ? undefined : readShadow(inner, scheme),
    glow: glowColor === undefined
      ? undefined
      : { color: glowColor, radius: points(glow?.attributes.rad) ?? 0 },
    softEdge: points(child(list, "a:softEdge")?.attributes.rad),
    reflection: mirror === undefined ? undefined : {
      blur: points(mirror.blurRad) ?? 0,
      distance: points(mirror.dist) ?? 0,
      from: share(mirror.stA) ?? 1,
      to: share(mirror.endA) ?? 0,
      end: Math.max(0.01, share(mirror.endPos) ?? 1)
    }
  }
}

/** The effects that `a:effectRef` leads to. */
export const referredEffects = (
  reference: Xml.Element | undefined,
  context: DrawingContext
): Effects | undefined => {
  const index = Number(reference?.attributes.idx ?? 0)
  const style = index > 0 ? styleAt(child(context.formats, "a:effectStyleLst"), index - 1) : undefined
  return readEffects(
    child(style, "a:effectLst"),
    withPlaceholder(context, colorIn(reference, context.scheme))
  )
}

/** The first of some elements with a name. */
export const named = (list: ReadonlyArray<Xml.Element>, name: string): Xml.Element | undefined =>
  Option.getOrUndefined(Arr.findFirst(list, (element) => element.name === name))
