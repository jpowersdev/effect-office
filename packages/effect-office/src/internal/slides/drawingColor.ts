/**
 * Colors as DrawingML writes them: given outright or taken from the theme, and then changed by a
 * list of steps such as "75% of the light" or "20% see-through".
 *
 * @internal
 */
import type * as Xml from "effect/encoding/Xml"
import { pipe } from "effect/Function"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import { colorNames } from "../colorGlyphs/colorNames.ts"
import type { Color } from "../colorGlyphs/paint.ts"
import { clamp } from "../render/geometry.ts"
import { elements } from "../xml.ts"

/** Where names such as `accent1`, `tx1` and `phClr` lead. */
export type Scheme = (name: string) => Color | undefined

const hexDigits = /^[0-9a-fA-F]{6}$/

export const fromHex = (hex: string): Color | undefined =>
  hexDigits.test(hex)
    ? {
      red: Number.parseInt(Str.slice(0, 2)(hex), 16),
      green: Number.parseInt(Str.slice(2, 4)(hex), 16),
      blue: Number.parseInt(Str.slice(4, 6)(hex), 16),
      alpha: 1
    }
    : undefined

/** What Windows shows for its own colors, for files that name one without saying how it looked. */
const systemColors: Readonly<Record<string, string>> = {
  window: "FFFFFF",
  windowText: "000000",
  btnFace: "F0F0F0",
  btnText: "000000",
  btnHighlight: "FFFFFF",
  btnShadow: "A0A0A0",
  captionText: "000000",
  grayText: "6D6D6D",
  highlight: "0078D7",
  highlightText: "FFFFFF",
  infoBk: "FFFFE1",
  infoText: "000000",
  menu: "F0F0F0",
  menuText: "000000"
}

/** A channel of a color, from 0 to 255, as an amount of light from 0 to 1. */
export const linear = (value: number): number => {
  const part = clamp(value, 0, 255) / 255
  return part <= 0.04045 ? part / 12.92 : ((part + 0.055) / 1.055) ** 2.4
}

export const gamma = (value: number): number => {
  const part = clamp(value, 0, 1)
  return (part <= 0.0031308 ? part * 12.92 : 1.055 * part ** (1 / 2.4) - 0.055) * 255
}

const channels = (color: Color, change: (value: number) => number): Color => ({
  red: change(color.red),
  green: change(color.green),
  blue: change(color.blue),
  alpha: color.alpha
})

type Hsl = readonly [hue: number, saturation: number, light: number]

const toHsl = ({ blue, green, red }: Color): Hsl => {
  const [r, g, b] = [red / 255, green / 255, blue / 255]
  const [low, high] = [Math.min(r, g, b), Math.max(r, g, b)]
  const light = (low + high) / 2
  const range = high - low
  if (range === 0) return [0, 0, light]
  const saturation = light > 0.5 ? range / (2 - high - low) : range / (high + low)
  const hue = high === r ? (g - b) / range + (g < b ? 6 : 0) : high === g ? (b - r) / range + 2 : (r - g) / range + 4
  return [hue / 6, saturation, light]
}

const fromHsl = ([hue, saturation, light]: Hsl, alpha: number): Color => {
  const [s, l] = [clamp(saturation, 0, 1), clamp(light, 0, 1)]
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s
  const p = 2 * l - q
  const part = (turn: number): number => {
    const t = turn - Math.floor(turn)
    return (t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p) * 255
  }
  return { red: part(hue + 1 / 3), green: part(hue), blue: part(hue - 1 / 3), alpha }
}

/** A share as files write it: thousandths of a percent, or a number with a percent sign. */
export const share = (value: string | undefined): number | undefined => {
  if (value === undefined) return undefined
  const number = Str.endsWith("%")(value) ? Number(Str.slice(0, -1)(value)) / 100 : Number(value) / 100_000
  return Number.isFinite(number) ? number : undefined
}

const angle = (value: string | undefined): number => {
  const number = Number(value ?? 0) / 21_600_000
  return Number.isFinite(number) ? number : 0
}

const parts: Readonly<Record<string, "red" | "green" | "blue" | "alpha">> = {
  "a:red": "red",
  "a:green": "green",
  "a:blue": "blue",
  "a:alpha": "alpha"
}

const bases: Readonly<Record<string, number>> = { "a:hue": 0, "a:sat": 1, "a:lum": 2 }

/** Sets, scales or moves a value, as the end of a step's name says. */
const changed = (value: number, how: string, by: number): number =>
  how === "Mod" ? value * by : how === "Off" ? value + by : by

const step = (color: Color, element: Xml.Element): Color => {
  const by = share(element.attributes.val)
  const [, base = "", how = ""] = /^(a:[a-z]+?)(Mod|Off)?$/.exec(element.name) ?? []
  const part = parts[base]
  if (part !== undefined && by !== undefined) {
    if (part === "alpha") return { ...color, alpha: clamp(changed(color.alpha, how, by), 0, 1) }
    return { ...color, [part]: gamma(changed(linear(color[part]), how, by)) }
  }
  const index = bases[base]
  if (index !== undefined) {
    const amount = index === 0 && how !== "Mod" ? angle(element.attributes.val) : by
    if (amount === undefined) return color
    const hsl = toHsl(color)
    const value = changed(hsl[index]!, how, amount)
    return fromHsl([
      index === 0 ? value : hsl[0],
      index === 1 ? value : hsl[1],
      index === 2 ? value : hsl[2]
    ], color.alpha)
  }
  switch (element.name) {
    case "a:tint":
      return by === undefined ? color : channels(color, (value) => gamma(1 - (1 - linear(value)) * by))
    case "a:shade":
      return by === undefined ? color : channels(color, (value) => gamma(linear(value) * by))
    case "a:comp": {
      const [hue, saturation, light] = toHsl(color)
      return fromHsl([hue + 0.5, saturation, light], color.alpha)
    }
    case "a:inv":
      return channels(color, (value) => gamma(1 - linear(value)))
    case "a:gray": {
      const gray = gamma(0.2126 * linear(color.red) + 0.7152 * linear(color.green) + 0.0722 * linear(color.blue))
      return channels(color, () => gray)
    }
    case "a:gamma":
      return channels(color, (value) => gamma(value / 255))
    case "a:invGamma":
      return channels(color, (value) => linear(value) * 255)
    default:
      return color
  }
}

// The short names presets have for what CSS writes out
const presetName = (name: string): string =>
  pipe(
    name,
    Str.replace(/^dk(?=[A-Z])/, "dark"),
    Str.replace(/^lt(?=[A-Z])/, "light"),
    Str.replace(/^med(?=[A-Z])/, "medium"),
    Str.toLowerCase
  )

const given = (element: Xml.Element, scheme: Scheme): Color | undefined => {
  const { attributes } = element
  switch (element.name) {
    case "a:srgbClr":
      return fromHex(attributes.val ?? "")
    case "a:schemeClr":
      return scheme(attributes.val ?? "")
    case "a:sysClr":
      return fromHex(attributes.lastClr ?? "") ?? fromHex(systemColors[attributes.val ?? ""] ?? "")
    case "a:prstClr":
      return fromHex(colorNames.get(presetName(attributes.val ?? "")) ?? "")
    case "a:scrgbClr":
      return {
        red: gamma(share(attributes.r) ?? 0),
        green: gamma(share(attributes.g) ?? 0),
        blue: gamma(share(attributes.b) ?? 0),
        alpha: 1
      }
    case "a:hslClr":
      return fromHsl([angle(attributes.hue), share(attributes.sat) ?? 0, share(attributes.lum) ?? 0], 1)
    default:
      return undefined
  }
}

/** The color inside an element, such as a fill, or `undefined` when it has none that can be read. */
export const colorIn = (element: Xml.Element | undefined, scheme: Scheme): Color | undefined => {
  if (element === undefined) return undefined
  for (const node of elements(element)) {
    let color = given(node, scheme)
    if (color === undefined) continue
    for (const change of elements(node)) color = step(color, change)
    return {
      red: Num.round(clamp(color.red, 0, 255), 0),
      green: Num.round(clamp(color.green, 0, 255), 0),
      blue: Num.round(clamp(color.blue, 0, 255), 0),
      alpha: color.alpha
    }
  }
  return undefined
}

/** A color part of the way to another. */
export const mixed = (color: Color, other: Color, amount: number): Color => ({
  red: color.red + (other.red - color.red) * amount,
  green: color.green + (other.green - color.green) * amount,
  blue: color.blue + (other.blue - color.blue) * amount,
  alpha: color.alpha
})

export const black: Color = { red: 0, green: 0, blue: 0, alpha: 1 }
