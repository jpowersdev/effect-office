/**
 * Reads cell formats from `styles.xml`, resolving theme and indexed colours to hex RGB.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Rec from "effect/Record"
import * as Str from "effect/String"
import type { TextStyle } from "../RichText.ts"
import { builtInFormatCodes } from "./numberFormat.ts"
import { child, childrenNamed, el, elements } from "./xml.ts"

const alignments = ["left", "center", "right", "fill", "justify", "distributed"] as const

const verticalAlignments = ["top", "center", "bottom", "justify", "distributed"] as const

const borderStyles = [
  "hair",
  "medium",
  "thick",
  "double",
  "dotted",
  "dashed",
  "dashDot",
  "dashDotDot",
  "mediumDashed",
  "mediumDashDot",
  "mediumDashDotDot",
  "slantDashDot"
] as const

const oneOf = <A extends string>(values: ReadonlyArray<A>, value: string | undefined): A | undefined =>
  Option.getOrUndefined(Arr.findFirst(values, (candidate) => candidate === value))

/** A string is a thin line of that color. */
type BorderSide = string | { readonly color: string; readonly style: (typeof borderStyles)[number] }

/** The parts of a cell format this library reads and writes; see `Xlsx.CellStyle`. */
export interface StyleFields {
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
  readonly underline?: boolean | undefined
  readonly strike?: boolean | undefined
  readonly font?: string | undefined
  readonly size?: number | undefined
  readonly color?: string | undefined
  readonly fill?: string | undefined
  readonly align?: (typeof alignments)[number] | undefined
  readonly vAlign?: (typeof verticalAlignments)[number] | undefined
  readonly wrapText?: boolean | undefined
  readonly shrinkToFit?: boolean | undefined
  readonly indent?: number | undefined
  readonly rotation?: number | "stacked" | undefined
  readonly border?: {
    readonly top?: BorderSide | undefined
    readonly bottom?: BorderSide | undefined
    readonly left?: BorderSide | undefined
    readonly right?: BorderSide | undefined
  } | undefined
  readonly format?: string | undefined
}

// The legacy palette indexed colours refer to (0-7 repeat 8-15)
const legacyPalette: ReadonlyArray<string> = [
  "000000",
  "FFFFFF",
  "FF0000",
  "00FF00",
  "0000FF",
  "FFFF00",
  "FF00FF",
  "00FFFF",
  "000000",
  "FFFFFF",
  "FF0000",
  "00FF00",
  "0000FF",
  "FFFF00",
  "FF00FF",
  "00FFFF",
  "800000",
  "008000",
  "000080",
  "808000",
  "800080",
  "008080",
  "C0C0C0",
  "808080",
  "9999FF",
  "993366",
  "FFFFCC",
  "CCFFFF",
  "660066",
  "FF8080",
  "0066CC",
  "CCCCFF",
  "000080",
  "FF00FF",
  "FFFF00",
  "00FFFF",
  "800080",
  "800000",
  "008080",
  "0000FF",
  "00CCFF",
  "CCFFFF",
  "CCFFCC",
  "FFFF99",
  "99CCFF",
  "FF99CC",
  "CC99FF",
  "FFCC99",
  "3366FF",
  "33CCCC",
  "99CC00",
  "FFCC00",
  "FF9900",
  "FF6600",
  "666699",
  "969696",
  "003366",
  "339966",
  "003300",
  "333300",
  "993300",
  "993366",
  "333399",
  "333333"
]

const emptyElement: Xml.Element = el("")

// Theme colour indexes, in the order cells refer to them (light and dark swapped)
const themeSlots = [
  "lt1",
  "dk1",
  "lt2",
  "dk2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink"
]

/** The theme's colour scheme, by slot, as hex RGB. */
export const themeColors = (theme: Xml.Element | undefined): ReadonlyArray<string | undefined> => {
  // Parts are read with DrawingML canonically prefixed `a:`
  const scheme = child(child(theme, "a:themeElements"), "a:clrScheme")
  return Arr.map(themeSlots, (slot) => {
    const entry = elements(child(scheme, `a:${slot}`) ?? emptyElement)[0]
    const value = entry?.name === "a:srgbClr" ? entry.attributes.val : entry?.attributes.lastClr
    return value === undefined ? undefined : Str.toUpperCase(value)
  })
}

const toHsl = (rgb: string): readonly [number, number, number] => {
  const [r, g, b] = Arr.map([0, 2, 4], (i) => Number.parseInt(Str.slice(i, i + 2)(rgb), 16) / 255)
  const max = Math.max(r!, g!, b!)
  const min = Math.min(r!, g!, b!)
  const l = (max + min) / 2
  if (max === min) return [0, 0, l]
  const d = max - min
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
  const h = max === r
    ? ((g! - b!) / d + (g! < b! ? 6 : 0)) / 6
    : max === g
    ? ((b! - r!) / d + 2) / 6
    : ((r! - g!) / d + 4) / 6
  return [h, s, l]
}

const fromHsl = ([h, s, l]: readonly [number, number, number]): string => {
  const channel = (t0: number) => {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s
    const p = 2 * l - q
    const t = t0 < 0 ? t0 + 1 : t0 > 1 ? t0 - 1 : t0
    const v = t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p
    return Str.padStart(2, "0")(
      Str.toUpperCase(Math.round(Num.clamp(v, { minimum: 0, maximum: 1 }) * 255).toString(16))
    )
  }
  return s === 0 ? Str.repeat(3)(channel(l)) : channel(h + 1 / 3) + channel(h) + channel(h - 1 / 3)
}

/** Lightens (positive) or darkens (negative) a colour as Excel's tint does, on its HSL lightness. */
const applyTint = (rgb: string, tint: number): string => {
  if (tint === 0) return rgb
  const [h, s, l] = toHsl(rgb)
  return fromHsl([h, s, tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint])
}

export interface StyleReader {
  /** The cell format at an index of `cellXfs`. */
  readonly style: (index: number) => StyleFields
  /** The number format code at an index of `cellXfs`, or "General". */
  readonly formatCode: (index: number) => string
  /** What the `rPr` of a piece of text changes from the font of the cell format at an index. */
  readonly run: (index: number, properties: Xml.Element | undefined) => TextStyle
}

/** Reads a workbook's cell formats. Properties the workbook's default font already has are left out. */
export const styleReader = (styles: Xml.Element | undefined, theme: Xml.Element | undefined): StyleReader => {
  const palette = themeColors(theme)
  const custom = Arr.map(
    childrenNamed(child(child(styles, "colors"), "indexedColors") ?? emptyElement, "rgbColor"),
    (c) => Str.slice(-6)(Str.toUpperCase(c.attributes.rgb ?? ""))
  )
  const color = (node: Xml.Element | undefined): string | undefined => {
    if (node === undefined || node.attributes.auto === "1" || node.attributes.auto === "true") return undefined
    const tint = Number(node.attributes.tint ?? 0)
    const { indexed, rgb, theme: themeIndex } = node.attributes
    const base = rgb !== undefined
      ? Str.slice(-6)(Str.toUpperCase(rgb))
      : themeIndex !== undefined
      ? palette[Number(themeIndex)]
      : indexed !== undefined
      ? (custom[Number(indexed)] ?? legacyPalette[Number(indexed)])
      : undefined
    return base === undefined || !/^[0-9A-F]{6}$/.test(base)
      ? undefined
      : applyTint(base, Number.isFinite(tint) ? tint : 0)
  }
  const fonts = elements(child(styles, "fonts") ?? emptyElement)
  const fills = elements(child(styles, "fills") ?? emptyElement)
  const borders = elements(child(styles, "borders") ?? emptyElement)
  const xfs = elements(child(styles, "cellXfs") ?? emptyElement)
  const codes = new Map(
    Arr.map(
      childrenNamed(child(styles, "numFmts") ?? emptyElement, "numFmt"),
      (f) => [Number(f.attributes.numFmtId), f.attributes.formatCode ?? "General"] as const
    )
  )
  const flag = (font: Xml.Element | undefined, name: string): boolean => {
    const node = child(font, name)
    if (node === undefined) return false
    const val = node.attributes.val
    return name === "u" ? val !== "none" : val !== "0" && val !== "false"
  }
  const defaultFont = fonts[0]
  const defaultName = child(defaultFont, "name")?.attributes.val
  const defaultSize = Number(child(defaultFont, "sz")?.attributes.val)
  const defaultColor = color(child(defaultFont, "color"))
  const cache = new Map<number, StyleFields>()

  const formatCode = (index: number): string => {
    const id = Number(xfs[index]?.attributes.numFmtId ?? 0)
    return codes.get(id) ?? builtInFormatCodes[id] ?? "General"
  }

  const style = (index: number): StyleFields => {
    const cached = cache.get(index)
    if (cached !== undefined) return cached
    const xf = xfs[index]
    const font = fonts[Number(xf?.attributes.fontId ?? 0)]
    const fill = fills[Number(xf?.attributes.fillId ?? 0)]
    const border = borders[Number(xf?.attributes.borderId ?? 0)]
    const alignment = child(xf, "alignment")
    const name = child(font, "name")?.attributes.val
    const size = Number(child(font, "sz")?.attributes.val)
    const fontColor = color(child(font, "color"))
    const pattern = child(fill, "patternFill")
    const gradientStop = child(child(fill, "gradientFill"), "stop")
    const fillColor = pattern !== undefined && (pattern.attributes.patternType ?? "none") !== "none"
      ? color(child(pattern, "fgColor")) ??
        (pattern.attributes.patternType === "solid" ? undefined : color(child(pattern, "bgColor")))
      : gradientStop === undefined
      ? undefined
      : color(child(gradientStop, "color"))
    const side = (name: "top" | "bottom" | "left" | "right") => {
      const node = child(border, name)
      if (node === undefined || (node.attributes.style ?? "none") === "none") return undefined
      const line = color(child(node, "color")) ?? "000000"
      const style = oneOf(borderStyles, node.attributes.style)
      return style === undefined ? line : { color: line, style }
    }
    const sides = { top: side("top"), bottom: side("bottom"), left: side("left"), right: side("right") }
    const horizontal = alignment?.attributes.horizontal
    const vertical = alignment?.attributes.vertical
    const indent = Number(alignment?.attributes.indent ?? 0)
    const rotation = Number(alignment?.attributes.textRotation ?? 0)
    const code = formatCode(index)
    const fields: StyleFields = compact({
      bold: flag(font, "b") || undefined,
      italic: flag(font, "i") || undefined,
      underline: flag(font, "u") || undefined,
      strike: flag(font, "strike") || undefined,
      font: name !== undefined && name !== defaultName ? name : undefined,
      size: Number.isFinite(size) && size !== defaultSize ? size : undefined,
      color: fontColor !== undefined && fontColor !== defaultColor ? fontColor : undefined,
      fill: fillColor,
      align: horizontal === "centerContinuous" ? "center" : oneOf(alignments, horizontal),
      vAlign: oneOf(verticalAlignments, vertical),
      wrapText: isTrue(alignment?.attributes.wrapText) || undefined,
      shrinkToFit: isTrue(alignment?.attributes.shrinkToFit) || undefined,
      indent: Number.isInteger(indent) && indent > 0 ? indent : undefined,
      rotation: rotation === 255
        ? "stacked"
        : !Number.isInteger(rotation) || rotation <= 0 || rotation > 180
        ? undefined
        : rotation > 90
        ? 90 - rotation
        : rotation,
      border: Arr.some(Rec.values(sides), (v) => v !== undefined) ? compact(sides) : undefined,
      format: code === "General" ? undefined : code
    })
    cache.set(index, fields)
    return fields
  }
  const run = (index: number, properties: Xml.Element | undefined): TextStyle => {
    if (properties === undefined) return {}
    const cell = fonts[Number(xfs[index]?.attributes.fontId ?? 0)]
    const changed = <A>(value: A, from: A): A | undefined => value === from ? undefined : value
    const size = child(properties, "sz")?.attributes.val
    return compact({
      bold: changed(flag(properties, "b"), flag(cell, "b")),
      italic: changed(flag(properties, "i"), flag(cell, "i")),
      underline: changed(flag(properties, "u"), flag(cell, "u")),
      strike: changed(flag(properties, "strike"), flag(cell, "strike")),
      font: changed(child(properties, "rFont")?.attributes.val, child(cell, "name")?.attributes.val),
      size: size === undefined ? undefined : changed(Number(size), Number(child(cell, "sz")?.attributes.val)),
      color: changed(color(child(properties, "color")) ?? "000000", color(child(cell, "color")) ?? "000000")
    })
  }
  return { style, formatCode, run }
}

const isTrue = (value: string | undefined): boolean => value === "1" || value === "true"

const compact = <A extends object>(fields: A): A =>
  Rec.filter(fields as Record<string, unknown>, (v) => v !== undefined) as A
