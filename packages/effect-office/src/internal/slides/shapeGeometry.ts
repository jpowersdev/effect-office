/**
 * The outlines of DrawingML shapes: the presets, and those a file draws for itself. Both come as
 * formulas over the width and height of the shape, which are worked out here.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Record from "effect/Record"
import * as Str from "effect/String"
import { clamp, Path } from "../render/geometry.ts"
import { child, elements } from "../xml.ts"
import { presetShapes } from "./presetShapeData.ts"

/** How a path of a shape takes the shape's fill: as it is, not at all, or a shade lighter or darker. */
export type PathFill = "norm" | "none" | "lighten" | "lightenLess" | "darken" | "darkenLess"

export interface ShapePath {
  readonly path: Path
  readonly fill: PathFill
  readonly stroked: boolean
}

/** Lengths are in the units of the width and height that were given. */
export interface ShapeGeometry {
  readonly paths: ReadonlyArray<ShapePath>
  /** Where the text of the shape goes. */
  readonly text: { readonly x: number; readonly y: number; readonly width: number; readonly height: number }
}

type Guide = readonly [name: string, operation: string, arguments_: ReadonlyArray<string>]

type Command = readonly [kind: string, arguments_: ReadonlyArray<string>]

interface PathRecipe {
  readonly width: number | undefined
  readonly height: number | undefined
  readonly fill: PathFill
  readonly stroked: boolean
  readonly commands: ReadonlyArray<Command>
}

interface Recipe {
  readonly adjustments: ReadonlyArray<Guide>
  readonly guides: ReadonlyArray<Guide>
  readonly text: ReadonlyArray<string> | undefined
  readonly paths: ReadonlyArray<PathRecipe>
}

const degree = 60_000
const radians = (angle: number): number => angle / degree * Math.PI / 180
const angleOf = (value: number): number => value * 180 / Math.PI * degree

const fills: ReadonlyArray<string> = ["norm", "none", "lighten", "lightenLess", "darken", "darkenLess"]

const fillOf = (value: string | undefined): PathFill =>
  value !== undefined && fills.includes(value) ? value as PathFill : "norm"

const words = (text: string): ReadonlyArray<string> => Str.split(" ")(text)

const listed = (text: string): ReadonlyArray<string> => text === "" ? [] : Str.split(",")(text)

const recipes = new Map<string, Recipe>()

/** Unpacks the recipe of a preset shape. */
const presetRecipe = (name: string): Recipe | undefined => {
  const known = recipes.get(name)
  if (known !== undefined) return known
  const packed = Record.has(presetShapes, name) ? presetShapes[name] : undefined
  if (packed === undefined) return undefined
  const [adjustments, guides = "", text = "", paths = ""] = Str.split(";")(packed)
  const recipe: Recipe = {
    adjustments: Arr.map(listed(adjustments), (item) => {
      const [name = "", value = "0"] = words(item)
      return [name, "val", [value]] as const
    }),
    guides: Arr.map(listed(guides), (item) => {
      const [name = "", operation = "", ...rest] = words(item)
      return [name, operation, rest] as const
    }),
    text: text === "" ? undefined : words(text),
    paths: Arr.map(Str.split("|")(paths), (item): PathRecipe => {
      const [head, body = ""] = Str.split(":")(item)
      const flags = listed(head)
      const flag = (letter: string) =>
        Arr.flatMap(flags, (part) => Str.startsWith(letter)(part) ? [Str.slice(1)(part)] : [])[0]
      return {
        width: flag("w") === undefined ? undefined : Number(flag("w")),
        height: flag("h") === undefined ? undefined : Number(flag("h")),
        fill: fillOf(flag("f")),
        stroked: flag("s") === undefined,
        commands: Arr.map(listed(body), (command) => {
          const rest = Str.slice(1)(command)
          return [Str.slice(0, 1)(command), rest === "" ? [] : words(rest)] as const
        })
      }
    })
  }
  recipes.set(name, recipe)
  return recipe
}

const operations: Readonly<Record<string, string>> = { "*/": "*", "+-": "+", "+/": "/", "?:": "?" }

const guidesIn = (list: Xml.Element | undefined): ReadonlyArray<Guide> =>
  list === undefined ? [] : Arr.flatMap(elements(list), (guide) => {
    if (guide.name !== "a:gd") return []
    const [operation, ...rest] = Str.split(/\s+/)(Str.trim(guide.attributes.fmla ?? ""))
    return [[guide.attributes.name ?? "", operations[operation] ?? operation, rest] as const]
  })

const pointsIn = (command: Xml.Element): ReadonlyArray<string> =>
  Arr.flatMap(elements(command), (point) => [point.attributes.x ?? "0", point.attributes.y ?? "0"])

const commandIn = (command: Xml.Element): ReadonlyArray<Command> => {
  switch (command.name) {
    case "a:moveTo":
      return [["M", pointsIn(command)]]
    case "a:lnTo":
      return [["L", pointsIn(command)]]
    case "a:cubicBezTo":
      return [["C", pointsIn(command)]]
    case "a:quadBezTo":
      return [["Q", pointsIn(command)]]
    case "a:close":
      return [["Z", []]]
    case "a:arcTo": {
      const { hR, stAng, swAng, wR } = command.attributes
      return [["A", [wR ?? "0", hR ?? "0", stAng ?? "0", swAng ?? "0"]]]
    }
    default:
      return []
  }
}

const sizeIn = (value: string | undefined): number | undefined => {
  const size = Number(value ?? 0)
  return size > 0 && Number.isFinite(size) ? size : undefined
}

/** The recipe a file has for a shape of its own (`a:custGeom`). */
const customRecipe = (geometry: Xml.Element): Recipe => {
  const rect = child(geometry, "a:rect")?.attributes
  return {
    adjustments: guidesIn(child(geometry, "a:avLst")),
    guides: guidesIn(child(geometry, "a:gdLst")),
    text: rect === undefined ? undefined : [rect.l ?? "l", rect.t ?? "t", rect.r ?? "r", rect.b ?? "b"],
    paths: Arr.map(elements(child(geometry, "a:pathLst") ?? geometry), (path): PathRecipe => ({
      width: sizeIn(path.attributes.w),
      height: sizeIn(path.attributes.h),
      fill: fillOf(path.attributes.fill),
      stroked: path.attributes.stroke !== "0" && path.attributes.stroke !== "false",
      commands: path.name === "a:path" ? Arr.flatMap(elements(path), commandIn) : []
    }))
  }
}

const over = (value: number, divisor: number): number => Option.getOrElse(Num.divide(value, divisor), () => 0)

const apply = (operation: string, x: number, y: number, z: number): number => {
  switch (operation) {
    case "val":
      return x
    case "*":
      return over(x * y, z)
    case "+":
      return x + y - z
    case "/":
      return over(x + y, z)
    case "?":
      return x > 0 ? y : z
    case "abs":
      return Math.abs(x)
    case "at2":
      return angleOf(Math.atan2(y, x))
    case "cat2":
      return x * Math.cos(Math.atan2(z, y))
    case "sat2":
      return x * Math.sin(Math.atan2(z, y))
    case "cos":
      return x * Math.cos(radians(y))
    case "sin":
      return x * Math.sin(radians(y))
    case "tan":
      return x * Math.tan(radians(y))
    case "max":
      return Math.max(x, y)
    case "min":
      return Math.min(x, y)
    case "mod":
      return Math.hypot(x, y, z)
    case "pin":
      return clamp(y, x, z)
    case "sqrt":
      return Math.sqrt(Math.max(0, x))
    default:
      return 0
  }
}

/** The names every shape can use in its formulas. */
const builtIn = (w: number, h: number): Map<string, number> => {
  const [short, long] = [Math.min(w, h), Math.max(w, h)]
  const values = new Map<string, number>([
    ["l", 0],
    ["t", 0],
    ["r", w],
    ["b", h],
    ["w", w],
    ["h", h],
    ["hc", w / 2],
    ["vc", h / 2],
    ["ss", short],
    ["ls", long],
    ["cd2", 180 * degree],
    ["cd4", 90 * degree],
    ["cd8", 45 * degree],
    ["3cd4", 270 * degree],
    ["3cd8", 135 * degree],
    ["5cd8", 225 * degree],
    ["7cd8", 315 * degree]
  ])
  for (const part of [2, 3, 4, 5, 6, 8, 10, 12, 16, 32]) {
    values.set(`wd${part}`, w / part)
    values.set(`hd${part}`, h / part)
    values.set(`ssd${part}`, short / part)
  }
  return values
}

/**
 * Adds a part of an ellipse that starts where the path is. Angles are as they look on the ellipse,
 * clockwise from the right, and not those of the circle it was stretched from. They are measured
 * before the path is stretched to the shape by `sx` and `sy`.
 */
const arc = (
  path: Path,
  wide: number,
  high: number,
  start: number,
  sweep: number,
  sx: number,
  sy: number
): void => {
  const [rx, ry] = [wide * sx, high * sy]
  const total = clamp(sweep, -360 * degree, 360 * degree)
  if (total === 0 || (rx === 0 && ry === 0)) return
  const onCircle = (angle: number): number => {
    const turns = Math.round(angle / (360 * degree))
    const rest = radians(angle - turns * 360 * degree)
    return Math.atan2(wide * Math.sin(rest), high * Math.cos(rest)) + turns * 2 * Math.PI
  }
  const from = onCircle(start)
  let by = Math.abs(total) === 360 * degree ? Math.sign(total) * 2 * Math.PI : onCircle(start + total) - from
  // Rounding at half a turn can lead the wrong way around
  if (by * total < 0) by += Math.sign(total) * 2 * Math.PI
  const count = Math.ceil(Math.abs(by) / (Math.PI / 2) - 1e-9)
  const step = by / count
  const reach = 4 / 3 * Math.tan(step / 4)
  const [cx, cy] = [path.x - rx * Math.cos(from), path.y - ry * Math.sin(from)]
  for (let i = 0; i < count; i++) {
    const [a, b] = [from + i * step, from + (i + 1) * step]
    const [x, y] = [cx + rx * Math.cos(b), cy + ry * Math.sin(b)]
    path.cubic(
      cx + rx * (Math.cos(a) - reach * Math.sin(a)),
      cy + ry * (Math.sin(a) + reach * Math.cos(a)),
      x + rx * reach * Math.sin(b),
      y - ry * reach * Math.cos(b),
      x,
      y
    )
  }
}

/** Works a recipe out for a width and height, in EMUs, with the adjustments a file makes. */
const cook = (
  recipe: Recipe,
  width: number,
  height: number,
  adjustments: ReadonlyArray<Guide>
): ShapeGeometry => {
  const values = builtIn(width, height)
  const valueOf = (name: string | undefined): number => {
    if (name === undefined) return 0
    const known = values.get(name)
    if (known !== undefined) return known
    const number = Number(name)
    return Number.isFinite(number) ? number : 0
  }
  for (const [name, operation, [x, y, z]] of [...recipe.adjustments, ...adjustments, ...recipe.guides]) {
    const value = apply(operation, valueOf(x), valueOf(y), valueOf(z))
    values.set(name, Number.isFinite(value) ? value : 0)
  }
  const paths = Arr.map(recipe.paths, (item): ShapePath => {
    const path = new Path()
    const sx = item.width === undefined ? 1 : width / item.width
    const sy = item.height === undefined ? 1 : height / item.height
    for (const [kind, names] of item.commands) {
      const at = (i: number): number => valueOf(names[i]) * (i % 2 === 0 ? sx : sy)
      if (kind === "M") path.move(at(0), at(1))
      else if (kind === "L") path.line(at(0), at(1))
      else if (kind === "C") path.cubic(at(0), at(1), at(2), at(3), at(4), at(5))
      else if (kind === "Q") path.quadratic(at(0), at(1), at(2), at(3))
      else if (kind === "A") {
        arc(path, valueOf(names[0]), valueOf(names[1]), valueOf(names[2]), valueOf(names[3]), sx, sy)
      } else path.close()
    }
    return { path, fill: item.fill, stroked: item.stroked }
  })
  // The chart shapes list what they fill last, and their lines go over it
  const last = paths[paths.length - 1]
  const covers = last !== undefined && !last.stroked && Arr.every(paths, (one) => one === last || one.fill === "none")
  const [l, t, r, b] = recipe.text === undefined ? [0, 0, width, height] : Arr.map(recipe.text, valueOf)
  return {
    paths: covers ? [last, ...Arr.dropRight(paths, 1)] : paths,
    text: { x: Math.min(l!, r!), y: Math.min(t!, b!), width: Math.abs(r! - l!), height: Math.abs(b! - t!) }
  }
}

/**
 * The outline of a shape, `width` by `height` EMUs, from its properties (`p:spPr`). `undefined` for a
 * preset this library does not know, and for a shape that has none.
 */
export const shapeGeometry = (
  properties: Xml.Element | undefined,
  width: number,
  height: number
): ShapeGeometry | undefined => {
  const custom = child(properties, "a:custGeom")
  if (custom !== undefined) return cook(customRecipe(custom), width, height, [])
  const preset = child(properties, "a:prstGeom")
  const recipe = preset === undefined ? undefined : presetRecipe(preset.attributes.prst ?? "")
  return recipe === undefined ? undefined : cook(recipe, width, height, guidesIn(child(preset, "a:avLst")))
}

/** The outline of a preset shape as it comes. */
export const presetGeometry = (name: string, width: number, height: number): ShapeGeometry | undefined => {
  const recipe = presetRecipe(name)
  return recipe === undefined ? undefined : cook(recipe, width, height, [])
}
