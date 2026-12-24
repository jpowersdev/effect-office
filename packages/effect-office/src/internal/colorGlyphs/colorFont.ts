/**
 * The glyphs of a font that have colors of their own, whichever way the font says so.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import type { OfficeError } from "../../OfficeError.ts"
import { type Box, Path } from "../render/geometry.ts"
import type { Outlines } from "../render/outlines.ts"
import { i16 } from "../shaping/tables.ts"
import type { ParsedFont } from "../ttf.ts"
import { colrGlyphs, readColr, writeColr } from "./colr.ts"
import { around, boundsOf, type Color, type Paint, solid } from "./paint.ts"
import { readPalettes } from "./palettes.ts"
import { type Pictures, readCbdt, readSbix, subsetCbdt, subsetSbix } from "./pictures.ts"
import { readSvgGlyphs, subsetSvg } from "./svgGlyphs.ts"

export interface ColorFont {
  /** Whether a glyph has colors of its own. */
  readonly has: (glyph: number) => boolean
  /** What a glyph is made of, when `text` is the color of the text; its outline if it has no more. */
  readonly read: (glyph: number, text: Color) => Effect.Effect<ReadonlyArray<Paint>, OfficeError>
  /** The box around a glyph made of layers or a picture; that of a drawing is not known before it is read. */
  readonly boxOf: (glyph: number) => Box | undefined
}

/** The entry of a palette that stands for the color of the text. */
const textEntry = 0xffff

const black: Color = { red: 0, green: 0, blue: 0, alpha: 1 }

const colorFonts = new WeakMap<ParsedFont, ColorFont>()

/** The colors of a font, whose outlines come from `outlines`. */
export const colorFontOf = (font: ParsedFont, outlines: () => Outlines | undefined): ColorFont => {
  const known = colorFonts.get(font)
  if (known !== undefined) return known
  const color = readColorFont(font, outlines)
  colorFonts.set(font, color)
  return color
}

const readColorFont = (font: ParsedFont, outlines: () => Outlines | undefined): ColorFont => {
  const { numGlyphs, shaping: { face }, unitsPerEm } = font
  const { tables } = face
  const palette = readPalettes(tables.get("CPAL"))[0]?.colors ?? []
  const [colrTable, svgTable, sbix, cblc, cbdt] = [
    tables.get("COLR"),
    tables.get("SVG "),
    tables.get("sbix"),
    tables.get("CBLC"),
    tables.get("CBDT")
  ]
  const colr = colrTable === undefined ? undefined : readColr(colrTable)
  const svg = svgTable === undefined ? undefined : readSvgGlyphs(svgTable, unitsPerEm)
  const glyf = tables.get("glyf")
  const pictures: Pictures | undefined = sbix !== undefined
    ? readSbix(sbix, numGlyphs, unitsPerEm, (glyph) => {
      const [start, end] = face.outlineOf(glyph) ?? [0, 0]
      return glyf === undefined || start === end ? [0, 0] : [i16(glyf, start + 2), i16(glyf, start + 4)]
    })
    : cblc !== undefined && cbdt !== undefined
    ? readCbdt(cblc, cbdt, unitsPerEm)
    : undefined

  const outline = (glyph: number): Path => {
    const drawn = outlines()
    const path = new Path()
    if (drawn === undefined || glyph >= numGlyphs) return path
    const [a, b, c, d, e, f] = drawn.matrix
    path.add(drawn.outline(glyph), [
      a * unitsPerEm,
      b * unitsPerEm,
      c * unitsPerEm,
      d * unitsPerEm,
      e * unitsPerEm,
      f * unitsPerEm
    ])
    return path
  }

  const layersOf = (glyph: number, text: Color): ReadonlyArray<Paint> | undefined =>
    colr?.read(glyph, {
      outline,
      page: {
        x0: 0 - unitsPerEm,
        y0: 0 - unitsPerEm,
        x1: (font.advanceWidths[glyph] ?? 0) + unitsPerEm,
        y1: unitsPerEm * 2
      },
      color: (entry, alpha) => {
        const color = entry === textEntry ? text : palette[entry] ?? text
        return { ...color, alpha: color.alpha * Num.clamp(alpha, { minimum: 0, maximum: 1 }) }
      }
    })

  return {
    boxOf: (glyph) => {
      if (colr?.has(glyph) === true) {
        const clip = colr.clipOf(glyph)
        if (clip !== undefined) return clip
        const layers = colr.layersOf(glyph)
        // The boxes the font gives for the outlines, as HarfBuzz takes them
        return layers.length === 0
          ? boundsOf(layersOf(glyph, black) ?? [])
          : around(Arr.flatMap(layers, (layer) => {
            const box = font.shaping.outlineBox(layer)
            return box === undefined || (box.xMin === box.xMax && box.yMin === box.yMax)
              ? []
              : [{ x0: box.xMin, y0: box.yMin, x1: box.xMax, y1: box.yMax }]
          }))
      }
      const picture = pictures?.read(glyph)
      return picture === undefined ? undefined : boundsOf([picture])
    },
    has: (glyph) => colr?.has(glyph) === true || svg?.has(glyph) === true || pictures?.has(glyph) === true,
    read: (glyph, text) =>
      Effect.gen(function*() {
        const layers = layersOf(glyph, text)
        if (layers !== undefined) return layers
        const drawn = svg === undefined
          ? undefined
          : yield* svg.read(glyph, { text, entry: (index) => palette[index] })
        if (drawn !== undefined) return drawn
        const picture = pictures?.read(glyph)
        if (picture !== undefined) return [picture]
        const path = outline(glyph)
        return path.isEmpty ? [] : [{ _tag: "Fill", path, evenOdd: false, brush: solid(text) }]
      })
  }
}

/** A color as callers write it: 3, 6 or 8 hex digits. */
export const readTextColor = (text: string): Color | undefined => {
  const digits = /^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6}|[0-9a-fA-F]{8})$/.exec(text)?.[1]
  if (digits === undefined) return undefined
  const full = digits.length === 3 ? Arr.join(Arr.map(Array.from(digits), (digit) => digit + digit), "") : digits
  const part = (i: number): number => Number.parseInt(Str.slice(i * 2, i * 2 + 2)(full), 16)
  return { red: part(0), green: part(1), blue: part(2), alpha: full.length === 8 ? part(3) / 255 : 1 }
}

export const hasColors = (font: ParsedFont): boolean =>
  Arr.some(["CBDT", "COLR", "SVG ", "sbix"], (tag) => font.tables.has(tag))

/** The glyphs that some glyphs in color are made of, themselves too. */
export const colorParts = (font: ParsedFont, glyphs: ReadonlySet<number>): ReadonlySet<number> => {
  const { tables } = font.shaping.face
  const colr = tables.get("COLR")
  const parts = colr === undefined ? glyphs : colrGlyphs(colr, glyphs)
  const sbix = tables.get("sbix")
  if (sbix === undefined) return parts
  const { behind } = readSbix(sbix, font.numGlyphs, font.unitsPerEm, () => [0, 0])
  return new Set(Arr.flatMap([...parts], behind))
}

/** The tables of colors for only some of the glyphs, but for that of drawings. */
export const subsetColors = (font: ParsedFont, wanted: ReadonlySet<number>): ReadonlyMap<string, Uint8Array> => {
  const glyphs = colorParts(font, wanted)
  const { tables } = font.shaping.face
  const out = new Map<string, Uint8Array>()
  const [colr, cpal, sbix, cblc, cbdt] = [
    tables.get("COLR"),
    tables.get("CPAL"),
    tables.get("sbix"),
    tables.get("CBLC"),
    tables.get("CBDT")
  ]
  if (colr !== undefined) out.set("COLR", writeColr(colr, glyphs, undefined))
  if (cpal !== undefined) out.set("CPAL", cpal)
  if (sbix !== undefined) out.set("sbix", subsetSbix(sbix, font.numGlyphs, glyphs))
  if (cblc !== undefined && cbdt !== undefined) {
    const [index, data] = subsetCbdt(cblc, cbdt, glyphs)
    out.set("CBLC", index)
    out.set("CBDT", data)
  }
  return out
}

/** The table of drawings for only some of the glyphs. */
export const subsetDrawings = (
  font: ParsedFont,
  glyphs: ReadonlySet<number>
): Effect.Effect<ReadonlyMap<string, Uint8Array>, OfficeError> => {
  const svg = font.shaping.face.tables.get("SVG ")
  return svg === undefined
    ? Effect.succeed(new Map())
    : Effect.map(subsetSvg(svg, glyphs), (table) => new Map([["SVG ", table]]))
}

export const palettesOf = (font: ParsedFont): ReturnType<typeof readPalettes> =>
  readPalettes(font.shaping.face.tables.get("CPAL"))
