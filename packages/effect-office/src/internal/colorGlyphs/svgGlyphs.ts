/**
 * Glyphs in color that are drawings (`SVG `). Reads the part of SVG that fonts may use: shapes,
 * gradients, strokes, clips, masks, pictures, and styles, but no text, filters or animation.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Base64 from "effect/encoding/Base64"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Rec from "effect/Record"
import * as Result from "effect/Result"
import * as Str from "effect/String"
import type { OfficeError } from "../../OfficeError.ts"
import { decompressUpTo } from "../compression.ts"
import { tryInspectImage } from "../images.ts"
import { parseSvgPath } from "../pdfPath.ts"
import { type Box, cubicTo, identity, lineTo, type Matrix, moveTo, multiply, Path } from "../render/geometry.ts"
import { strokePath } from "../render/stroke.ts"
import { fits, u16, u32 } from "../shaping/tables.ts"
import { utf8Encode } from "../text.ts"
import { elements, ownText, parse, print } from "../xml.ts"
import { colorNames } from "./colorNames.ts"
import { type Blend, type Brush, type Color, type Extend, group, moved, type Paint, solid, type Stop } from "./paint.ts"

interface DocumentRange {
  readonly first: number
  readonly last: number
  readonly start: number
  readonly end: number
}

/** The drawings in a font, each for a range of glyphs. */
export const svgDocuments = (svg: Uint8Array): ReadonlyArray<DocumentRange> => {
  const list = u32(svg, 2)
  const count = u16(svg, list)
  if (list === 0 || count === 0 || !fits(svg, list + 2, count, 12)) return []
  return Arr.filter(
    Arr.makeBy(count, (i) => {
      const at = list + 2 + i * 12
      const start = list + u32(svg, at + 4)
      return { first: u16(svg, at), last: u16(svg, at + 2), start, end: start + u32(svg, at + 8) }
    }),
    ({ end, start }) => start < end && end <= svg.length
  )
}

// Styles

type Style = Readonly<Record<string, string>>

interface Rule {
  readonly rank: number
  readonly matches: (element: Xml.Element) => boolean
  readonly style: Style
}

const readStyle = (text: string): Style =>
  Rec.fromEntries(Arr.flatMap(Str.split(";")(text), (part) => {
    const at = Option.getOrElse(Str.indexOf(":")(part), () => 0)
    if (at === 0) return []
    const value = Str.trim(Str.replace(/!\s*important\s*$/, "")(Str.slice(at + 1)(part)))
    return [[Str.toLowerCase(Str.trim(Str.slice(0, at)(part))), value] as const]
  }))

const classesOf = (element: Xml.Element): ReadonlyArray<string> => Str.split(/\s+/)(element.attributes["class"] ?? "")

/** Rules for elements, classes and ids. Others, such as those for children, are left out. */
const readRules = (css: string): ReadonlyArray<Rule> => {
  const rules: Array<Rule> = []
  for (const block of Str.split("}")(Str.replace(/\/\*[\s\S]*?\*\/|<!\[CDATA\[|\]\]>/g, "")(css))) {
    const [selectors, body] = Str.split("{")(block)
    if (body === undefined) continue
    const style = readStyle(body)
    for (const selector of Str.split(",")(selectors)) {
      const found = /^([\w-]*|\*)((?:[.#][\w-]+)*)$/.exec(Str.trim(selector))
      if (found === null || found[0] === "") continue
      const tag = found[1] === "*" ? "" : found[1]!
      const parts = Arr.fromIterable(Str.matchAll(/([.#])([\w-]+)/g)(found[2]!))
      const [classes, ids] = Arr.partition(
        parts,
        (part) => part[1] === "." ? Result.succeed(part[2]!) : Result.fail(part[2]!)
      )
      rules.push({
        rank: ids.length * 10_000 + classes.length * 100 + (tag === "" ? 0 : 1),
        matches: (element) =>
          (tag === "" || element.name === tag) && Arr.every(ids, (id) => element.attributes["id"] === id) &&
          Arr.every(classes, (name) => classesOf(element).includes(name)),
        style
      })
    }
  }
  return Arr.sortWith(rules, (rule) => rule.rank, Num.Order)
}

/** What elements take over from the ones they are in. */
const inherited: ReadonlyArray<string> = [
  "clip-rule",
  "color",
  "fill",
  "fill-opacity",
  "fill-rule",
  "stroke",
  "stroke-dasharray",
  "stroke-dashoffset",
  "stroke-linecap",
  "stroke-linejoin",
  "stroke-miterlimit",
  "stroke-opacity",
  "stroke-width",
  "visibility"
]

const numberIn = (text: string | undefined): number | undefined => {
  const found = /^\s*[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/.exec(text ?? "")
  return found === null ? undefined : Number(found[0])
}

/** A length, where a percentage is a part of `whole`. */
const lengthIn = (text: string | undefined, whole: number): number | undefined => {
  const value = numberIn(text)
  return value === undefined ? undefined : Str.includes("%")(text!) ? value * whole / 100 : value
}

const numbersIn = (text: string): ReadonlyArray<number> =>
  Arr.map(
    Arr.fromIterable(Str.matchAll(/[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/g)(text)),
    (found) => Number(found[0])
  )

const fraction = (text: string | undefined): number => Num.clamp(lengthIn(text, 1) ?? 1, { minimum: 0, maximum: 1 })

export interface SvgColors {
  /** The color of the text. */
  readonly text: Color
  /** The entry of the palette, which drawings can ask for by its number. */
  readonly entry: (index: number) => Color | undefined
}

const byte = (hex: string): number => Number.parseInt(hex, 16)

const colorIn = (text: string, colors: SvgColors, current: Color): Color | undefined => {
  const value = Str.trim(text)
  const variable = /^var\(\s*--color(\d+)\s*(?:,([\s\S]*))?\)$/.exec(value)
  if (variable !== null) {
    return colors.entry(Number(variable[1])) ??
      (variable[2] === undefined ? undefined : colorIn(variable[2], colors, current))
  }
  const name = Str.toLowerCase(value)
  if (name === "currentcolor") return current
  if (name === "context-fill" || name === "context-stroke") return colors.text
  if (name === "transparent") return { red: 0, green: 0, blue: 0, alpha: 0 }
  const hex = colorNames.get(name) ?? /^#([0-9a-f]{3,8})$/.exec(name)?.[1]
  if (hex !== undefined) {
    const isShort = hex.length < 6
    const part = (i: number): number =>
      isShort ? byte(hex[i] ?? "f") * 17 : byte(Str.slice(i * 2, i * 2 + 2)(hex) || "ff")
    return { red: part(0), green: part(1), blue: part(2), alpha: part(3) / 255 }
  }
  const call = /^rgba?\(([^)]*)\)$/.exec(name)
  if (call === null) return undefined
  const parts = Arr.filter(Str.split(/[\s,/]+/)(call[1]!), Str.isNonEmpty)
  if (parts.length < 3) return undefined
  const channel = (i: number): number => Num.clamp(lengthIn(parts[i], 255) ?? 0, { minimum: 0, maximum: 255 })
  return {
    red: channel(0),
    green: channel(1),
    blue: channel(2),
    alpha: parts[3] === undefined ? 1 : fraction(parts[3])
  }
}

// Shapes

const matrixIn = (text: string | undefined): Matrix => {
  let matrix = identity
  for (const [, name, args] of Str.matchAll(/(\w+)\s*\(([^)]*)\)/g)(text ?? "")) {
    const n = numbersIn(args!)
    const angle = (n[0] ?? 0) * Math.PI / 180
    const own: Matrix | undefined = name === "matrix" && n.length >= 6
      ? [n[0]!, n[1]!, n[2]!, n[3]!, n[4]!, n[5]!]
      : name === "translate"
      ? [1, 0, 0, 1, n[0] ?? 0, n[1] ?? 0]
      : name === "scale"
      ? [n[0] ?? 1, 0, 0, n[1] ?? n[0] ?? 1, 0, 0]
      : name === "skewX"
      ? [1, 0, Math.tan(angle), 1, 0, 0]
      : name === "skewY"
      ? [1, Math.tan(angle), 0, 1, 0, 0]
      : name === "rotate"
      ? multiply(
        multiply(
          [1, 0, 0, 1, 0 - (n[1] ?? 0), 0 - (n[2] ?? 0)],
          [Math.cos(angle), Math.sin(angle), 0 - Math.sin(angle), Math.cos(angle), 0, 0]
        ),
        [1, 0, 0, 1, n[1] ?? 0, n[2] ?? 0]
      )
      : undefined
    if (own !== undefined) matrix = multiply(own, matrix)
  }
  return matrix
}

const pathIn = (data: string): Path => {
  const path = new Path()
  try {
    for (const segment of parseSvgPath(data)) {
      if (segment.cmd === "M") path.move(segment.x, segment.y)
      else if (segment.cmd === "L") path.line(segment.x, segment.y)
      else if (segment.cmd === "C") path.cubic(segment.x1, segment.y1, segment.x2, segment.y2, segment.x, segment.y)
      else path.close()
    }
  } catch {
    // A shape with an error in it is not drawn
    return new Path()
  }
  return path
}

const roundness = 0.5522847498307936

const roundedBox = (x: number, y: number, width: number, height: number, rx: number, ry: number): Path => {
  const path = new Path()
  if (!(width > 0 && height > 0)) return path
  if (rx <= 0 || ry <= 0) {
    path.rect(x, y, width, height)
    return path
  }
  const [right, bottom] = [x + width, y + height]
  const [kx, ky] = [rx * (1 - roundness), ry * (1 - roundness)]
  path.move(x + rx, y)
  path.line(right - rx, y)
  path.cubic(right - kx, y, right, y + ky, right, y + ry)
  path.line(right, bottom - ry)
  path.cubic(right, bottom - ky, right - kx, bottom, right - rx, bottom)
  path.line(x + rx, bottom)
  path.cubic(x + kx, bottom, x, bottom - ky, x, bottom - ry)
  path.line(x, y + ry)
  path.cubic(x, y + ky, x + kx, y, x + rx, y)
  path.close()
  return path
}

const polygon = (text: string | undefined, closed: boolean): Path => {
  const points = numbersIn(text ?? "")
  const path = new Path()
  for (let i = 0; i + 1 < points.length; i += 2) {
    if (i === 0) path.move(points[0]!, points[1]!)
    else path.line(points[i]!, points[i + 1]!)
  }
  if (closed) path.close()
  return path
}

const shapeOf = ({ attributes, name }: Xml.Element, whole: number): Path | undefined => {
  const n = (key: string): number => lengthIn(attributes[key], whole) ?? 0
  switch (name) {
    case "path":
      return pathIn(attributes["d"] ?? "")
    case "rect": {
      const [width, height] = [n("width"), n("height")]
      const [rx, ry] = [lengthIn(attributes["rx"], whole), lengthIn(attributes["ry"], whole)]
      return roundedBox(
        n("x"),
        n("y"),
        width,
        height,
        Math.min(rx ?? ry ?? 0, width / 2),
        Math.min(ry ?? rx ?? 0, height / 2)
      )
    }
    case "circle":
      return roundedBox(n("cx") - n("r"), n("cy") - n("r"), n("r") * 2, n("r") * 2, n("r"), n("r"))
    case "ellipse":
      return roundedBox(n("cx") - n("rx"), n("cy") - n("ry"), n("rx") * 2, n("ry") * 2, n("rx"), n("ry"))
    case "line": {
      const path = new Path()
      path.move(n("x1"), n("y1"))
      path.line(n("x2"), n("y2"))
      return path
    }
    case "polyline":
      return polygon(attributes["points"], false)
    case "polygon":
      return polygon(attributes["points"], true)
    default:
      return undefined
  }
}

/** The box around a path itself, which the points that only bend it may be outside of. */
const tightBounds = (path: Path): Box | undefined => {
  if (path.isEmpty) return undefined
  const box = { x0: Infinity, y0: Infinity, x1: -Infinity, y1: -Infinity }
  const add = (x: number, y: number) => {
    box.x0 = Math.min(box.x0, x)
    box.x1 = Math.max(box.x1, x)
    box.y0 = Math.min(box.y0, y)
    box.y1 = Math.max(box.y1, y)
  }
  const { points } = path
  let at = 0
  for (const command of path.commands) {
    if (command === moveTo || command === lineTo) {
      add(points[at]!, points[at + 1]!)
      at += 2
    } else if (command === cubicTo) {
      const p = (i: number, axis: number): number => points[at - 2 + i * 2 + axis]!
      const value = (axis: number, t: number): number =>
        (1 - t) ** 3 * p(0, axis) + 3 * (1 - t) ** 2 * t * p(1, axis) + 3 * (1 - t) * t * t * p(2, axis) +
        t ** 3 * p(3, axis)
      const turns: Array<number> = [1]
      for (const axis of [0, 1]) {
        // Where the curve stops going one way
        const a = p(3, axis) - 3 * p(2, axis) + 3 * p(1, axis) - p(0, axis)
        const b = 2 * (p(2, axis) - 2 * p(1, axis) + p(0, axis))
        const c = p(1, axis) - p(0, axis)
        if (Math.abs(a) < 1e-9) {
          if (b !== 0) turns.push(0 - c / b)
          continue
        }
        const root = Math.sqrt(Math.max(0, b * b - 4 * a * c))
        turns.push((0 - b + root) / (2 * a), (0 - b - root) / (2 * a))
      }
      for (const t of turns) if (t > 0 && t <= 1) add(value(0, t), value(1, t))
      at += 6
    }
  }
  return box
}

const caps: Readonly<Record<string, number>> = { round: 1, square: 2 }
const joins: Readonly<Record<string, number>> = { round: 1, bevel: 2 }

// Lines are cut into straight pieces no further than a tenth of this from their curves
const strokeDetail = 8

const strokeOf = (path: Path, style: Style, whole: number): Path => {
  const out = new Path()
  const width = lengthIn(style["stroke-width"], whole) ?? 1
  if (!(width > 0)) return out
  const dash = numbersIn(style["stroke-dasharray"] === "none" ? "" : style["stroke-dasharray"] ?? "")
  const lines = strokePath(path, [strokeDetail, 0, 0, strokeDetail, 0, 0], {
    width,
    cap: caps[style["stroke-linecap"] ?? ""] ?? 0,
    join: joins[style["stroke-linejoin"] ?? ""] ?? 0,
    miterLimit: numberIn(style["stroke-miterlimit"]) ?? 4,
    dash: Arr.some(dash, (length) => length > 0) ? dash.length % 2 === 0 ? dash : [...dash, ...dash] : [],
    dashPhase: numberIn(style["stroke-dashoffset"]) ?? 0
  })
  for (const { points } of lines) {
    for (let i = 0; i < points.length; i += 2) {
      const [x, y] = [points[i]! / strokeDetail, points[i + 1]! / strokeDetail]
      if (i === 0) out.move(x, y)
      else out.line(x, y)
    }
    out.close()
  }
  return out
}

// Drawing

const blendModes: ReadonlySet<string> = new Set([
  "screen",
  "overlay",
  "darken",
  "lighten",
  "color-dodge",
  "color-burn",
  "hard-light",
  "soft-light",
  "difference",
  "exclusion",
  "multiply",
  "hue",
  "saturation",
  "color",
  "luminosity"
])

const maxElements = 50_000
const maxNesting = 32

/** A drawing, with what is needed to find its parts. */
interface Drawing {
  readonly root: Xml.Element
  readonly byId: ReadonlyMap<string, Xml.Element>
  readonly rules: ReadonlyArray<Rule>
  /** The elements that each element with an id is in, from the outside. */
  readonly parents: ReadonlyMap<string, ReadonlyArray<Xml.Element>>
}

const readDrawing = (root: Xml.Element): Drawing => {
  const byId = new Map<string, Xml.Element>()
  const parents = new Map<string, ReadonlyArray<Xml.Element>>()
  const css: Array<string> = []
  const visit = (element: Xml.Element, above: ReadonlyArray<Xml.Element>) => {
    const id = element.attributes["id"]
    if (id !== undefined && !byId.has(id)) {
      byId.set(id, element)
      parents.set(id, above)
    }
    if (element.name === "style") css.push(ownText(element))
    for (const inner of elements(element)) visit(inner, [...above, element])
  }
  visit(root, [])
  return { root, byId, parents, rules: readRules(Arr.join(css, "\n")) }
}

const hrefOf = ({ attributes }: Xml.Element): string | undefined => {
  const value = attributes["href"] ??
    Option.getOrUndefined(
      Arr.findFirst(Rec.toEntries(attributes), ([key]) => Str.endsWith(":href")(key)).pipe(Option.map(([, own]) => own))
    )
  return value === undefined ? undefined : Str.trim(value)
}

const drawGlyph = (
  { byId, parents, root, rules }: Drawing,
  glyph: number,
  unitsPerEm: number,
  colors: SvgColors
): ReadonlyArray<Paint> | undefined => {
  const start = byId.get(`glyph${glyph}`)
  if (start === undefined) return undefined
  let work = 0

  const styleOf = (element: Xml.Element, above: Style): Style => {
    const own: Record<string, string> = {}
    for (const key of inherited) if (above[key] !== undefined) own[key] = above[key]
    const set = (values: Style) => {
      for (const [key, value] of Rec.toEntries(values)) {
        if (value !== "inherit") own[key] = value
        else if (above[key] !== undefined) own[key] = above[key]
      }
    }
    set(element.attributes)
    for (const rule of rules) if (rule.matches(element)) set(rule.style)
    set(readStyle(element.attributes["style"] ?? ""))
    // The attributes of an element that say something else by the same name
    delete own["style"]
    return own
  }

  const currentOf = (style: Style): Color => colorIn(style["color"] ?? "", colors, colors.text) ?? colors.text

  /** An element that another names, as in `url(#a)`. */
  const named = (text: string | undefined): Xml.Element | undefined => {
    const id = /^(?:url\(\s*["']?)?#([^"')]+)/.exec(Str.trim(text ?? ""))?.[1]
    return id === undefined ? undefined : byId.get(id)
  }

  const gradientOf = (
    element: Xml.Element,
    opacity: number,
    box: Box | undefined,
    matrix: Matrix
  ): Brush | undefined => {
    // A gradient can take what it leaves out from another
    const chain: Array<Xml.Element> = []
    for (
      let next: Xml.Element | undefined = element;
      next !== undefined && chain.length < 16 && !chain.includes(next);
      next = named(hrefOf(next))
    ) chain.push(next)
    const value = (key: string): string | undefined =>
      Option.getOrUndefined(Arr.findFirst(chain, (own) => own.attributes[key] !== undefined))?.attributes[key]
    const source = Option.getOrUndefined(
      Arr.findFirst(chain, (own) => Arr.some(elements(own), (inner) => inner.name === "stop"))
    )
    if (source === undefined) return undefined
    let last = 0
    const above = styleOf(source, {})
    const stops = Arr.map(Arr.filter(elements(source), (inner) => inner.name === "stop"), (stop): Stop => {
      const style = styleOf(stop, above)
      last = Math.max(last, fraction(style["offset"] ?? "0"))
      const color = colorIn(style["stop-color"] ?? "black", colors, currentOf(style)) ?? colors.text
      return {
        offset: last,
        color: { ...color, alpha: color.alpha * fraction(style["stop-opacity"]) * opacity }
      }
    })
    if (stops.length === 1) return solid(stops[0]!.color)
    const isBox = value("gradientUnits") !== "userSpaceOnUse"
    if (isBox && (box === undefined || box.x0 === box.x1 || box.y0 === box.y1)) return undefined
    const units: Matrix = isBox ? [box!.x1 - box!.x0, 0, 0, box!.y1 - box!.y0, box!.x0, box!.y0] : identity
    const place = multiply(multiply(matrixIn(value("gradientTransform")), units), matrix)
    const whole = isBox ? 1 : unitsPerEm
    const n = (key: string, other: string): number => lengthIn(value(key) ?? other, whole) ?? 0
    const extend: Extend = value("spreadMethod") === "repeat"
      ? "repeat"
      : value("spreadMethod") === "reflect"
      ? "reflect"
      : "pad"
    if (element.name === "linearGradient") {
      const [from, to] = [[n("x1", "0%"), n("y1", "0%")], [n("x2", "100%"), n("y2", "0%")]] as const
      return from[0] === to[0] && from[1] === to[1]
        ? solid(stops[stops.length - 1]!.color)
        : { _tag: "Linear", from, to, stops, extend, matrix: place }
    }
    if (element.name !== "radialGradient") return undefined
    const [cx, cy, r] = [n("cx", "50%"), n("cy", "50%"), n("r", "50%")]
    if (r <= 0) return solid(stops[stops.length - 1]!.color)
    return {
      _tag: "Radial",
      from: [n("fx", value("cx") ?? "50%"), n("fy", value("cy") ?? "50%"), n("fr", "0%")],
      to: [cx, cy, r],
      stops,
      extend,
      matrix: place
    }
  }

  const brushOf = (
    text: string,
    opacity: number,
    style: Style,
    box: Box | undefined,
    matrix: Matrix
  ): Brush | undefined => {
    if (text === "none") return undefined
    if (Str.startsWith("url(")(text)) {
      const target = named(text)
      const brush = target === undefined ? undefined : gradientOf(target, opacity, box, matrix)
      if (brush !== undefined || target !== undefined) return brush
      const other = Str.trim(Str.replace(/^[^)]*\)?/, "")(text))
      return other === "" ? undefined : brushOf(other, opacity, style, box, matrix)
    }
    const color = colorIn(text, colors, currentOf(style))
    return color === undefined ? undefined : solid({ ...color, alpha: color.alpha * opacity })
  }

  /** All shapes of an element as one, to cut with. */
  const outlineOf = (element: Xml.Element, matrix: Matrix, above: Style, depth: number): Path => {
    const path = new Path()
    if (++work > maxElements || depth > maxNesting) return path
    for (const inner of elements(element)) {
      const style = styleOf(inner, above)
      const place = multiply(matrixIn(style["transform"]), matrix)
      if (style["display"] === "none") continue
      if (inner.name === "use") {
        const target = named(hrefOf(inner))
        const at = multiply([1, 0, 0, 1, numberIn(style["x"]) ?? 0, numberIn(style["y"]) ?? 0], place)
        if (target !== undefined) {
          path.add(outlineOf({ name: "g", attributes: {}, children: [target] }, at, style, depth + 1), identity)
        }
        continue
      }
      const shape = shapeOf(inner, unitsPerEm)
      if (shape !== undefined) path.add(shape, place)
    }
    return path
  }

  const unitsOf = (element: Xml.Element, key: string, box: Box | undefined, matrix: Matrix): Matrix =>
    element.attributes[key] === "objectBoundingBox" && box !== undefined
      ? multiply([box.x1 - box.x0, 0, 0, box.y1 - box.y0, box.x0, box.y0], matrix)
      : matrix

  const picture = (style: Style, element: Xml.Element, matrix: Matrix): ReadonlyArray<Paint> => {
    const data = /^data:image\/(?:png|jpe?g);base64,([\s\S]*)$/.exec(hrefOf(element) ?? "")?.[1]
    const bytes = data === undefined
      ? undefined
      : Result.getOrUndefined(Base64.decodeLenient(Str.replace(/\s+/g, "")(data)))
    const info = bytes === undefined ? undefined : tryInspectImage(bytes)
    if (bytes === undefined || info === undefined) return []
    const [x, y] = [numberIn(style["x"]) ?? 0, numberIn(style["y"]) ?? 0]
    const [ownWidth, ownHeight] = [numberIn(style["width"]), numberIn(style["height"])]
    const width = ownWidth ?? (ownHeight === undefined ? info.width : ownHeight * info.width / info.height)
    const height = ownHeight ?? width * info.height / info.width
    // The picture keeps its shape, in the middle of the box
    const scale = style["preserveAspectRatio"] === "none"
      ? undefined
      : Math.min(width / info.width, height / info.height)
    const [w, h] = scale === undefined ? [width, height] : [info.width * scale, info.height * scale]
    const at: Matrix = [w, 0, 0, 0 - h, x + (width - w) / 2, y + (height + h) / 2]
    return [{ _tag: "Picture", bytes, matrix: multiply(at, matrix) }]
  }

  const draw = (element: Xml.Element, above: Style, outer: Matrix, depth: number): ReadonlyArray<Paint> => {
    if (++work > maxElements || depth > maxNesting) return []
    const style = styleOf(element, above)
    if (style["display"] === "none") return []
    const matrix = multiply(matrixIn(style["transform"]), outer)
    let box: Box | undefined
    let children: ReadonlyArray<Paint> = []
    const { name } = element
    if (name === "g" || name === "svg" || name === "a") {
      children = Arr.flatMap(elements(element), (inner) => draw(inner, style, matrix, depth + 1))
    } else if (name === "use") {
      const target = named(hrefOf(element))
      const at = multiply([1, 0, 0, 1, numberIn(style["x"]) ?? 0, numberIn(style["y"]) ?? 0], matrix)
      const shown = target?.name === "symbol" ? { ...target, name: "g" } : target
      if (shown !== undefined) children = draw(shown, style, at, depth + 1)
    } else if (name === "image") {
      children = picture(style, element, matrix)
    } else {
      const path = shapeOf(element, unitsPerEm)
      if (path === undefined || path.isEmpty || style["visibility"] === "hidden") return []
      box = tightBounds(path)
      const own: Array<Paint> = []
      const fill = brushOf(style["fill"] ?? "black", fraction(style["fill-opacity"]), style, box, matrix)
      // A line has nothing in it to fill
      const isFlat = box === undefined || box.x0 === box.x1 || box.y0 === box.y1
      if (fill !== undefined && !isFlat) {
        own.push({ _tag: "Fill", path: moved(path, matrix), evenOdd: style["fill-rule"] === "evenodd", brush: fill })
      }
      const stroke = brushOf(style["stroke"] ?? "none", fraction(style["stroke-opacity"]), style, box, matrix)
      if (stroke !== undefined) {
        const line = moved(strokeOf(path, style, unitsPerEm), matrix)
        if (!line.isEmpty) own.push({ _tag: "Fill", path: line, evenOdd: false, brush: stroke })
      }
      children = own
    }
    if (children.length === 0) return []
    const clipper = named(style["clip-path"])
    const clip = clipper?.name === "clipPath"
      ? {
        path: outlineOf(
          clipper,
          multiply(matrixIn(clipper.attributes["transform"]), unitsOf(clipper, "clipPathUnits", box, matrix)),
          {},
          depth + 1
        ),
        evenOdd: Arr.some(elements(clipper), (inner) => styleOf(inner, {})["clip-rule"] === "evenodd")
      }
      : undefined
    const masker = named(style["mask"])
    const mask = masker?.name === "mask"
      ? Arr.flatMap(
        elements(masker),
        (inner) => draw(inner, styleOf(masker, {}), unitsOf(masker, "maskContentUnits", box, matrix), depth + 1)
      )
      : undefined
    const opacity = fraction(style["opacity"])
    const mode = style["mix-blend-mode"] ?? "normal"
    const blend = blendModes.has(mode) ? mode as Blend : "normal"
    if (clip?.path.isEmpty === true || opacity === 0 || mask?.length === 0) return []
    return clip === undefined && mask === undefined && opacity === 1 && blend === "normal"
      ? children
      : [group(children, { clip, mask, opacity, blend })]
  }

  // y goes down in drawings. A drawing with a box of its own is as large as the text
  const box = numbersIn(root.attributes["viewBox"] ?? "")
  const scale = box.length === 4 && box[2]! > 0 && box[3]! > 0
    ? Math.min(unitsPerEm / box[2]!, unitsPerEm / box[3]!)
    : undefined
  const page: Matrix = scale === undefined
    ? [1, 0, 0, -1, 0, 0]
    : [
      scale,
      0,
      0,
      0 - scale,
      (unitsPerEm - box[2]! * scale) / 2 - box[0]! * scale,
      box[1]! * scale - (unitsPerEm - box[3]! * scale) / 2
    ]
  let style: Style = {}
  let matrix = page
  for (const parent of parents.get(`glyph${glyph}`) ?? []) {
    style = styleOf(parent, style)
    if (parent.name !== "svg") matrix = multiply(matrixIn(style["transform"]), matrix)
  }
  return draw(start, style, matrix, 0)
}

// More than any drawing of letters needs
const maxDocument = 1 << 26

/** A drawing of a font, or `undefined` when it is damaged. */
const readDocument = Effect.fnUntraced(function*(data: Uint8Array) {
  const text = data[0] === 0x1f && data[1] === 0x8b
    ? (yield* decompressUpTo(data, "gzip", maxDocument))?.data
    : data
  // Letters whose drawing is damaged show in one color
  const root = text === undefined
    ? undefined
    : yield* Effect.orElseSucceed(parse("SVG", text), () => undefined)
  return root === undefined ? undefined : readDrawing(root)
})

/** The ids that an element and those in it name, as in `href="#a"` and `fill="url(#a)"`. */
const idsIn = (element: Xml.Element): ReadonlyArray<string> => [
  ...Arr.flatMap(
    Rec.values(element.attributes),
    (value) =>
      Arr.map(Arr.fromIterable(Str.matchAll(/^\s*#(.+?)\s*$|url\(\s*["']?#([^"')]+)/g)(value)), ([, a, b]) => a ?? b!)
  ),
  ...Arr.flatMap(elements(element), idsIn)
]

/** A drawing without what only shows in other glyphs. */
const onlyGlyphs = ({ byId, parents, root, rules }: Drawing, ids: ReadonlyArray<string>): Xml.Element => {
  const whole = new Set<Xml.Element>()
  const above = new Set<Xml.Element>()
  const named = Arr.flatMap(rules, ({ style }) => idsIn({ ...root, children: [], attributes: style }))
  const next = [...ids, ...named]
  const seen = new Set<string>()
  for (let id = next.pop(); id !== undefined; id = next.pop()) {
    const element = byId.get(id)
    if (seen.has(id) || element === undefined) continue
    seen.add(id)
    whole.add(element)
    for (const outer of parents.get(id) ?? []) above.add(outer)
    next.push(...idsIn(element))
  }
  const cut = (element: Xml.Element): Xml.Element => ({
    ...element,
    children: Arr.flatMap(element.children, (child) => {
      if (typeof child === "string" || whole.has(child) || child.name === "style") return [child]
      return above.has(child) ? [cut(child)] : []
    })
  })
  return whole.has(root) ? root : cut(root)
}

/** `SVG ` with only the drawings of some of the glyphs. */
export const subsetSvg = Effect.fnUntraced(function*(svg: Uint8Array, kept: ReadonlySet<number>) {
  const glyphsOf = ({ first, last }: DocumentRange) =>
    Arr.filter([...kept], (glyph) => Num.between(glyph, { minimum: first, maximum: last }))
  const ranges = Arr.filter(svgDocuments(svg), (range) => glyphsOf(range).length > 0)
  // Several ranges can share a drawing
  const shared = Arr.groupBy(ranges, ({ start }) => String(start))
  const documents = new Map<number, Uint8Array>()
  for (const same of Rec.values(shared)) {
    const { end, start } = same[0]
    const data = svg.subarray(start, end)
    const wanted = Arr.flatMap(same, glyphsOf)
    const isWhole = wanted.length === Num.sumAll(Arr.map(same, ({ first, last }) => last - first + 1))
    const drawing = isWhole ? undefined : yield* readDocument(data)
    if (drawing === undefined) {
      documents.set(start, data)
      continue
    }
    const text = yield* print("SVG", onlyGlyphs(drawing, Arr.map(wanted, (glyph) => `glyph${glyph}`)))
    documents.set(start, utf8Encode(text))
  }
  const places = new Map<number, number>()
  let length = 12 + ranges.length * 12
  for (const [start, data] of documents) {
    places.set(start, length)
    length += data.length
  }
  const out = new Uint8Array(length)
  const view = new DataView(out.buffer)
  view.setUint32(2, 10)
  view.setUint16(10, ranges.length)
  for (const [i, { first, last, start }] of ranges.entries()) {
    const at = 12 + i * 12
    view.setUint16(at, first)
    view.setUint16(at + 2, last)
    view.setUint32(at + 4, places.get(start)! - 10)
    view.setUint32(at + 8, documents.get(start)!.length)
  }
  for (const [start, data] of documents) out.set(data, places.get(start)!)
  return out
})

export interface SvgGlyphs {
  readonly has: (glyph: number) => boolean
  readonly read: (
    glyph: number,
    colors: SvgColors
  ) => Effect.Effect<ReadonlyArray<Paint> | undefined, OfficeError>
}

export const readSvgGlyphs = (svg: Uint8Array, unitsPerEm: number): SvgGlyphs => {
  const ranges = svgDocuments(svg)
  const drawings = new Map<number, Drawing | undefined>()
  const rangeOf = (glyph: number): DocumentRange | undefined =>
    Option.getOrUndefined(
      Arr.findFirst(ranges, ({ first, last }) => Num.between(glyph, { minimum: first, maximum: last }))
    )
  const drawingOf = Effect.fnUntraced(function*({ end, start }: DocumentRange) {
    if (drawings.has(start)) return drawings.get(start)
    const drawing = yield* readDocument(svg.subarray(start, end))
    drawings.set(start, drawing)
    return drawing
  })
  return {
    has: (glyph) => rangeOf(glyph) !== undefined,
    read: Effect.fnUntraced(function*(glyph, colors) {
      const range = rangeOf(glyph)
      const drawing = range === undefined ? undefined : yield* drawingOf(range)
      return drawing === undefined ? undefined : drawGlyph(drawing, glyph, unitsPerEm, colors)
    })
  }
}
