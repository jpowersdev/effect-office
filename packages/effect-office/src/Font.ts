/**
 * Fonts: reading font files, laying out and measuring text, and turning text into outlines.
 *
 * Reads TrueType and OpenType fonts (`.ttf`, `.otf`), collections of them (`.ttc`) and web
 * fonts (`.woff`, `.woff2`). Text is laid out the way browsers and word processors do it, with
 * the font's ligatures, kerning, accents and optional features.
 *
 * Give a font to `Pdf.registerFont` to write with it, or to `Pptx.registerFont` to fit text to
 * shapes with it. Both take the bytes of a font file as well.
 *
 * Text of any script is laid out: the joined letters of Arabic, Hebrew with its points, the
 * scripts of India and Southeast Asia, and lines that mix directions. The glyphs and their places
 * are those that HarfBuzz gives, the library that browsers use. Lines run across the page, or down
 * it as in Chinese, Japanese, Korean and Mongolian.
 *
 * @stability experimental
 * @since 0.12.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import { dual } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Predicate from "effect/Predicate"
import * as Rec from "effect/Record"
import * as Str from "effect/String"
import type { Hyphenator } from "./Hyphenation.ts"
import { hasColors, palettesOf, readTextColor, subsetColors, subsetDrawings } from "./internal/colorGlyphs/colorFont.ts"
import type { Color } from "./internal/colorGlyphs/paint.ts"
import { writePalette } from "./internal/colorGlyphs/palettes.ts"
import { hexOf, markupWriter } from "./internal/colorGlyphs/svgPaint.ts"
import { writeWoff, writeWoff2 } from "./internal/fontFile.ts"
import { readVariations } from "./internal/fontInstance.ts"
import { divideByFont } from "./internal/fontList.ts"
import { featuresOf, hasText, type ShapedGlyph, shapeText } from "./internal/fontShape.ts"
import {
  colorsOf,
  drawableFont,
  fontBytes,
  instanceOf,
  link,
  loadFont,
  loadFonts,
  outlinesOf,
  parsedOf,
  readPlainFont,
  subsetFont,
  tablesOf,
  withTables
} from "./internal/fontSource.ts"
import { breakLines as breakText } from "./internal/lineBreak.ts"
import { applyX, applyY, cubicTo, lineTo, type Matrix, moveTo, multiply } from "./internal/render/geometry.ts"
import type { Outlines } from "./internal/render/outlines.ts"
import { charactersFor, glyphsFor } from "./internal/shaping/closure.ts"
import { addSoftHyphens } from "./internal/softHyphens.ts"
import { allNames, fontError, type ParsedFont } from "./internal/ttf.ts"
import { OfficeError, Unsupported } from "./OfficeError.ts"

const TypeId = "~effect-office/Font"

/**
 * A font that a file names but does not bring along.
 *
 * **Details**
 *
 * `name` is the name in the file, such as `"Calibri"`, or `"Calibri-Bold"` in a PDF. The rest is
 * what the file says of the font, or what its name suggests.
 *
 * @stability experimental
 * @category models
 * @since 0.14.0
 */
export interface MissingFont {
  readonly name: string
  readonly bold: boolean
  readonly italic: boolean
  readonly serif: boolean
  readonly monospace: boolean
}

/**
 * A font that was read from a file.
 *
 * **Details**
 *
 * Lengths are in font units, of which there are `unitsPerEm` to the size of the text: at 12
 * points, a length is `length * 12 / unitsPerEm` points. `ascent` is how far letters reach above
 * the baseline and `descent` how far below, as a negative number. `weight` goes from 100 (thin)
 * through 400 (regular) and 700 (bold) to 900 (black).
 *
 * @see decode to read one from a file
 * @stability experimental
 * @category models
 * @since 0.12.0
 */
export interface Font {
  readonly [TypeId]: typeof TypeId
  /** The name of the typeface, such as `"Inter"`. */
  readonly family: string
  /** The name of the face in its family, such as `"Bold Italic"`. */
  readonly style: string
  readonly fullName: string
  readonly postScriptName: string
  readonly weight: number
  readonly italic: boolean
  readonly unitsPerEm: number
  readonly ascent: number
  readonly descent: number
  /** The space the font asks for between lines, beside their ascent and descent. */
  readonly lineGap: number
  readonly capHeight: number
  readonly xHeight: number
  readonly glyphCount: number
  /** The tags of the OpenType features the font has, such as `"liga"` or `"tnum"`. */
  readonly features: ReadonlyArray<string>
  /** What can be changed about a variable font, such as its weight; empty for other fonts. */
  readonly axes: ReadonlyArray<Axis>
  /** The styles a variable font has names for, with the axis values that `instance` takes. */
  readonly instances: ReadonlyArray<{
    readonly name: string
    readonly values: Readonly<Record<string, number>>
  }>
  /** Whether the font has glyphs with colors of their own, as emoji have. */
  readonly hasColors: boolean
  /** The sets of colors a font has for its glyphs, of which the first is used; empty for most fonts. */
  readonly palettes: ReadonlyArray<Palette>
}

/**
 * A set of colors that a font has for its glyphs.
 *
 * **Details**
 *
 * Colors are hex digits, as in `"0F766E"`, with two more for how opaque they are where they are not
 * fully: `"0F766E80"`. `background` says what the font means the colors to be shown on, when it does.
 *
 * @see recolor to write with one of them, or with colors of your own
 * @stability experimental
 * @category models
 * @since 0.13.0
 */
export interface Palette {
  readonly name: string | undefined
  readonly colors: ReadonlyArray<string>
  readonly background: "light" | "dark" | "any" | undefined
}

/**
 * Something that can be changed about a variable font, between `min` and `max`.
 *
 * **Details**
 *
 * Common tags are `"wght"` for the weight, `"wdth"` for the width in percent, `"slnt"` for the slant
 * in degrees, `"ital"` for italics and `"opsz"` for the size the letters are drawn for. Axes that
 * are `hidden` are not meant to be shown to people.
 *
 * @see instance to choose values
 * @stability experimental
 * @category models
 * @since 0.13.0
 */
export interface Axis {
  readonly tag: string
  readonly name: string
  readonly min: number
  readonly default: number
  readonly max: number
  readonly hidden: boolean
}

/**
 * How lines of text run, as CSS's `writing-mode` does.
 *
 * **Details**
 *
 * `"horizontal-tb"`, the default, is for lines across the page, each below the last. In the
 * others, lines run down the page: from right to left with `"vertical-rl"`, as in Chinese and
 * Japanese, and from left to right with `"vertical-lr"`, as in Mongolian. The two lay out a
 * single line the same way.
 *
 * @see TextOrientation for how letters stand in vertical lines
 * @stability experimental
 * @category models
 * @since 0.13.0
 */
export type WritingMode = "horizontal-tb" | "vertical-rl" | "vertical-lr"

/**
 * How letters stand in vertical lines, as CSS's `text-orientation` does.
 *
 * **Details**
 *
 * With `"mixed"`, the default, each character stands as Unicode says it does: Chinese, Japanese
 * and Korean ones upright, and Latin and most others on their side. `"upright"` stands all of them
 * upright, on top of each other, for short words and signs. `"sideways"` turns the whole line.
 * Mongolian and Phags-pa are written downwards to begin with, and look the same in each.
 *
 * @see WritingMode for making lines vertical
 * @stability experimental
 * @category models
 * @since 0.13.0
 */
export type TextOrientation = "mixed" | "upright" | "sideways"

/**
 * A glyph at its place in a line of text. Lengths are in font units, to the right and up.
 *
 * **Details**
 *
 * `text` is what the glyph stands for: `"fi"` for a ligature, and nothing for a glyph that goes
 * with one beside it. `xAdvance` is how far the next glyph is, kerning included. Draw the
 * glyph `xOffset` to the right of its place and `yOffset` above it; accents put on a letter have
 * both.
 *
 * In vertical text, places are on a line down the middle of the letters. `yAdvance` is how far up
 * the next glyph is, so it is below 0, and `xAdvance` is 0. A glyph that is `sideways` is turned a
 * quarter to the right about the point where it is drawn.
 *
 * @see shape
 * @stability experimental
 * @category models
 * @since 0.12.0
 */
export interface Glyph {
  readonly id: number
  readonly text: string
  readonly xAdvance: number
  readonly yAdvance: number
  readonly xOffset: number
  readonly yOffset: number
  readonly sideways: boolean
}

/**
 * How text is laid out.
 *
 * **Details**
 *
 * `features` turns OpenType features on or off by tag, as CSS's `font-feature-settings` does:
 * `{ tnum: true }` for figures that line up in columns, `{ smcp: true }` for small capitals,
 * `{ liga: false }` to keep letters apart, `{ kern: false }` for no kerning. A number above 1
 * picks an alternate. Ligatures, kerning, accents and the forms a language needs are on when
 * left out. `language` is a tag as in HTML, such as `"tr"` or `"zh-Hant"`, for fonts whose
 * letters differ by language. `direction` says which way the line runs, which decides where words
 * of the other direction and the signs around them go; left out, the first letter of the text
 * decides. `writingMode` makes the line run down the page, and `textOrientation` says how letters
 * stand there.
 *
 * @stability experimental
 * @category models
 * @since 0.12.0
 */
export interface ShapeOptions {
  readonly features?: Readonly<Record<string, boolean | number>> | undefined
  readonly language?: string | undefined
  readonly direction?: "ltr" | "rtl" | undefined
  readonly writingMode?: WritingMode | undefined
  readonly textOrientation?: TextOrientation | undefined
}

/**
 * How text is laid out, its size, and the space added after each letter.
 *
 * **Details**
 *
 * Lengths come back in the unit of `size`, whichever that is. Letters set apart with
 * `characterSpacing` are not joined into ligatures unless `features` asks for them. Scripts whose
 * letters join, such as Arabic, get no space between them.
 *
 * @stability experimental
 * @category models
 * @since 0.12.0
 */
export interface TextOptions extends ShapeOptions {
  readonly size: number
  readonly characterSpacing?: number | undefined
}

const readPalettesOf = (parsed: ParsedFont): ReadonlyArray<Palette> => {
  const palettes = palettesOf(parsed)
  if (palettes.length === 0) return []
  const names = allNames(parsed)
  return Arr.map(palettes, ({ colors, dark, light, name }) => ({
    name: name === undefined ? undefined : names.get(name),
    colors: Arr.map(colors, hexOf),
    background: light && dark ? "any" : light ? "light" : dark ? "dark" : undefined
  }))
}

const fromParsed = (parsed: ParsedFont): Font => {
  const { axes, styles } = readVariations(parsed)
  return link({
    [TypeId]: TypeId,
    family: parsed.names.family,
    style: parsed.names.style,
    fullName: parsed.names.fullName,
    postScriptName: parsed.names.postScriptName,
    weight: parsed.weight,
    italic: parsed.italic,
    unitsPerEm: parsed.unitsPerEm,
    ascent: parsed.ascent,
    descent: parsed.descent,
    lineGap: parsed.lineGap,
    capHeight: parsed.capHeight,
    xHeight: parsed.xHeight,
    glyphCount: parsed.numGlyphs,
    features: featuresOf(parsed),
    axes,
    instances: Arr.map(styles, ({ name, values }) => ({ name, values })),
    hasColors: hasColors(parsed),
    palettes: readPalettesOf(parsed)
  }, parsed)
}

const unsupported = (message: string): OfficeError => OfficeError.make({ reason: Unsupported.make({ message }) })

const colorFrom = (text: string): Effect.Effect<Color, OfficeError> => {
  const color = readTextColor(text)
  return color === undefined
    ? Effect.fail(unsupported(`"${text}" is not a color: write it as hex digits, such as "0F766E"`))
    : Effect.succeed(color)
}

/**
 * Returns whether a value is a font.
 *
 * @stability experimental
 * @category guards
 * @since 0.12.0
 */
export const isFont = (value: unknown): value is Font => Predicate.hasProperty(value, TypeId)

/**
 * Reads a font file: TTF, OTF, TTC, WOFF or WOFF2.
 *
 * **Details**
 *
 * A collection gives its first font. Fails with an `OfficeError` when the file is not a font,
 * is damaged, or has no outlines this module reads.
 *
 * **Gotchas**
 *
 * - A variable font is read in its default style. `instance` gives its other weights and widths.
 * - WOFF2 needs a runtime with brotli in `DecompressionStream`, as Node.js 24 has.
 *
 * **Example** (Writing a PDF with a web font)
 *
 * ```ts
 * import { Effect } from "effect"
 * import { Font, Pdf } from "@jpowersdev/effect-office"
 *
 * const letter = Effect.fnUntraced(function*(woff2: Uint8Array) {
 *   const font = yield* Font.decode(woff2)
 *   return yield* Pdf.empty.pipe(
 *     Pdf.registerFont(font.family, font),
 *     Pdf.append([Pdf.page([Pdf.paragraph("Night shift", { font: font.family })])]),
 *     Pdf.encode
 *   )
 * })
 * ```
 *
 * @see decodeAll for every font of a collection
 * @stability experimental
 * @category decoding
 * @since 0.12.0
 */
export const decode = (bytes: Uint8Array): Effect.Effect<Font, OfficeError> => Effect.map(loadFont(bytes), fromParsed)

/**
 * Reads every font of a font file, which is one for all but collections.
 *
 * @see decode for the first or only font
 * @stability experimental
 * @category decoding
 * @since 0.12.0
 */
export const decodeAll = (bytes: Uint8Array): Effect.Effect<ReadonlyArray<Font>, OfficeError> =>
  Effect.map(loadFonts(bytes), Arr.map(fromParsed))

/**
 * Gives a variable font at a weight, width or other place on its axes, as an ordinary font.
 *
 * **When to use**
 *
 * Use to write with a weight that a variable font has, in a PDF or anywhere else. Each weight is a
 * font of its own there.
 *
 * **Details**
 *
 * `values` are by the tag of the axis: `{ wght: 650 }`. Axes left out are at their default.
 * Outlines, spacing, kerning and features come out as they are at that place, and the result
 * does not vary any more. It has the name the font gives to that style, or one made of the values,
 * such as `"wght 650"`. Fails with an `OfficeError` when the font does not have an axis, or when a
 * value is outside of it.
 *
 * **Example** (Writing a PDF with two weights of a variable font)
 *
 * ```ts
 * import { Effect } from "effect"
 * import { Font, Pdf } from "@jpowersdev/effect-office"
 *
 * const letter = Effect.fnUntraced(function*(file: Uint8Array) {
 *   const font = yield* Font.decode(file)
 *   const semibold = yield* Font.instance(font, { wght: 650 })
 *   return yield* Pdf.empty.pipe(
 *     Pdf.registerFont("Text", font),
 *     Pdf.registerFont("Heading", semibold),
 *     Pdf.append([
 *       Pdf.page([
 *         Pdf.paragraph("Night shift", { font: "Heading", size: 18 }),
 *         Pdf.paragraph("Starts at 7.", { font: "Text" })
 *       ])
 *     ]),
 *     Pdf.encode
 *   )
 * })
 * ```
 *
 * @see Font for `axes` and `instances`, which say what a font has
 * @stability experimental
 * @category converting
 * @since 0.13.0
 */
export const instance: {
  (values: Readonly<Record<string, number>>): (self: Font) => Effect.Effect<Font, OfficeError>
  (self: Font, values: Readonly<Record<string, number>>): Effect.Effect<Font, OfficeError>
} = dual(
  2,
  (self: Font, values: Readonly<Record<string, number>>): Effect.Effect<Font, OfficeError> =>
    Effect.try({ try: () => fromParsed(instanceOf(parsedOf(self), values)), catch: fontError })
)

/**
 * Gives a font whose glyphs have other colors: those of another of its palettes, or your own.
 *
 * **Details**
 *
 * `palette` is the place of one in the `palettes` of the font, the first when left out. `colors` are
 * by their place in that palette, as hex digits like `"0F766E"`, with two more digits for how opaque
 * a color is. The result has those colors as its only palette. Fails with an `OfficeError` when the
 * font does not have the palette or the color, or when a color cannot be read.
 *
 * **Gotchas**
 *
 * Emoji that are pictures, as in Apple's font, have no palettes and keep their colors.
 *
 * **Example** (Writing in the colors of a brand)
 *
 * ```ts
 * import { Font } from "@jpowersdev/effect-office"
 *
 * const inBrandColors = (font: Font.Font) => Font.recolor(font, { colors: { 0: "0F766E", 1: "F59E0B" } })
 * ```
 *
 * @see Font for `palettes`, which say what a font has
 * @stability experimental
 * @category converting
 * @since 0.13.0
 */
export const recolor: {
  (
    options: {
      readonly palette?: number | undefined
      readonly colors?: Readonly<Record<number, string>> | undefined
    }
  ): (self: Font) => Effect.Effect<Font, OfficeError>
  (
    self: Font,
    options: {
      readonly palette?: number | undefined
      readonly colors?: Readonly<Record<number, string>> | undefined
    }
  ): Effect.Effect<Font, OfficeError>
} = dual(
  2,
  (
    self: Font,
    options: {
      readonly palette?: number | undefined
      readonly colors?: Readonly<Record<number, string>> | undefined
    }
  ): Effect.Effect<Font, OfficeError> =>
    Effect.gen(function*() {
      const parsed = parsedOf(self)
      const palettes = palettesOf(parsed)
      const place = options.palette ?? 0
      const palette = palettes[place]
      if (palette === undefined) {
        return yield* unsupported(
          palettes.length === 0
            ? "The font has no palettes"
            : `The font has no palette ${place}, only 0 to ${palettes.length - 1}`
        )
      }
      const colors = [...palette.colors]
      for (const [key, value] of Rec.toEntries(options.colors ?? {})) {
        const entry = Number(key)
        if (colors[entry] === undefined) {
          return yield* unsupported(`The palette of the font has no color ${key}, only 0 to ${colors.length - 1}`)
        }
        colors[entry] = yield* colorFrom(value)
      }
      return yield* Effect.try({
        try: () => fromParsed(withTables(parsed, new Map([["CPAL", writePalette(colors)]]))),
        catch: fontError
      })
    })
)

/**
 * Writes a font as a file.
 *
 * **Details**
 *
 * `"sfnt"`, the default, is a plain `.ttf` or `.otf` file, whichever the font's outlines call
 * for. `"woff2"` is the smallest and `"woff"` is for older readers; both are for web pages and
 * e-books. A font read from a collection is written as a file of its own.
 *
 * **Gotchas**
 *
 * Writing WOFF2 needs a runtime with brotli in `CompressionStream`, as Node.js 24 has.
 *
 * @see subset to write only the characters a page needs
 * @stability experimental
 * @category encoding
 * @since 0.12.0
 */
export const encode: {
  (options?: { readonly format?: "sfnt" | "woff" | "woff2" | undefined }): (
    self: Font
  ) => Effect.Effect<Uint8Array, OfficeError>
  (
    self: Font,
    options?: { readonly format?: "sfnt" | "woff" | "woff2" | undefined }
  ): Effect.Effect<Uint8Array, OfficeError>
} = dual(
  (args) => isFont(args[0]),
  (
    self: Font,
    options?: { readonly format?: "sfnt" | "woff" | "woff2" | undefined }
  ): Effect.Effect<Uint8Array, OfficeError> =>
    Effect.suspend(() => {
      const parsed = parsedOf(self)
      return options?.format === "woff"
        ? writeWoff(tablesOf(parsed))
        : options?.format === "woff2"
        ? writeWoff2(tablesOf(parsed))
        : Effect.succeed(fontBytes(parsed).slice())
    })
)

/**
 * Returns whether a font can show all of a text, leaving out characters that are never seen.
 *
 * **When to use**
 *
 * Use to choose between fonts. A character the font does not have shows as an empty box in most
 * fonts.
 *
 * @stability experimental
 * @category predicates
 * @since 0.12.0
 */
export const supports: {
  (text: string): (self: Font) => boolean
  (self: Font, text: string): boolean
} = dual(2, (self: Font, text: string): boolean => Arr.every(shape(self, text), (glyph) => glyph.id !== 0))

/**
 * Lays out one line of text as the glyphs that show it, from left to right or from the top down.
 *
 * **When to use**
 *
 * Use to draw text yourself. `measure`, `breakLines` and `path` cover the common needs.
 *
 * **Details**
 *
 * Accents after a letter are joined to it or placed on it. Characters without a look of their
 * own, such as soft hyphens and joiners, give no glyph; a zero-width non-joiner keeps the letters
 * around it from forming a ligature, or from joining in Arabic.
 *
 * Glyphs come in the order they are seen. In text from right to left, the first glyph is the last
 * letter.
 *
 * In vertical text, signs such as brackets and dashes take the forms the font has for it.
 *
 * @see measure for the width alone
 * @see path for the outlines of a line
 * @stability experimental
 * @category converting
 * @since 0.12.0
 */
export const shape: {
  (text: string, options?: ShapeOptions): (self: Font) => ReadonlyArray<Glyph>
  (self: Font, text: string, options?: ShapeOptions): ReadonlyArray<Glyph>
} = dual(
  (args) => isFont(args[0]),
  (self: Font, text: string, options?: ShapeOptions): ReadonlyArray<Glyph> =>
    Arr.map(
      shapeText(parsedOf(self), text, options),
      ({ id, sideways, text, xAdvance, xOffset, yAdvance, yOffset }) => ({
        id,
        text,
        xAdvance,
        yAdvance,
        xOffset,
        yOffset,
        sideways
      })
    )
)

const laidOut = (self: Font, text: string, options: TextOptions): ReadonlyArray<ShapedGlyph> =>
  shapeText(
    parsedOf(self),
    text,
    (options.characterSpacing ?? 0) === 0
      ? options
      : { ...options, features: { liga: false, clig: false, ...options.features } }
  )

/**
 * Returns the length of one line of text at a size, kerned: its width, or its height when it is
 * vertical.
 *
 * **Example** (Finding the size that fits a width)
 *
 * ```ts
 * import { Font } from "@jpowersdev/effect-office"
 *
 * const fit = (font: Font.Font, text: string, width: number): number =>
 *   width / Font.measure(font, text, { size: 1 })
 * ```
 *
 * @see breakLines for text of several lines
 * @stability experimental
 * @category getters
 * @since 0.12.0
 */
export const measure: {
  (text: string, options: TextOptions): (self: Font) => number
  (self: Font, text: string, options: TextOptions): number
} = dual(3, (self: Font, text: string, options: TextOptions): number => {
  const glyphs = laidOut(self, text, options)
  return Num.sumAll(Arr.map(glyphs, (glyph) => glyph.xAdvance - glyph.yAdvance)) * options.size / self.unitsPerEm +
    Arr.filter(glyphs, (glyph) => glyph.endsLetter).length * (options.characterSpacing ?? 0)
})

/**
 * Divides text into runs by the font each letter comes from, for text that no single font has.
 *
 * **Details**
 *
 * Each letter comes from the first font of the list that has it, with its marks, and one that none
 * has from the first font. Emoji come from the first font that has them in color, unless they are
 * written as plain signs (with U+FE0E). The runs are in the order the text is read, and together they
 * are the whole text.
 *
 * **Gotchas**
 *
 * Fonts for emoji often have digits and a space of their own, so put them after the font for text.
 *
 * **Example** (Measuring text with emoji in it)
 *
 * ```ts
 * import { Array } from "effect"
 * import { Font } from "@jpowersdev/effect-office"
 *
 * const widthOf = (text: Font.Font, emoji: Font.Font, message: string): number =>
 *   Array.reduce(
 *     Font.runs([text, emoji], message),
 *     0,
 *     (width, run) => width + Font.measure(run.font, run.text, { size: 12 })
 *   )
 * ```
 *
 * @see svg to draw each run
 * @stability experimental
 * @category splitting
 * @since 0.13.0
 */
export const runs: {
  (text: string): (
    self: Arr.NonEmptyReadonlyArray<Font>
  ) => ReadonlyArray<{ readonly font: Font; readonly text: string }>
  (self: Arr.NonEmptyReadonlyArray<Font>, text: string): ReadonlyArray<{ readonly font: Font; readonly text: string }>
} = dual(2, (self: Arr.NonEmptyReadonlyArray<Font>, text: string) => {
  const fonts = Arr.map(self, (font) => {
    const parsed = parsedOf(font)
    const colors = colorsOf(parsed)
    return {
      font,
      has: (text: string) => hasText(parsed, text),
      isColored: (text: string) => Arr.some(shapeText(parsed, text), (glyph) => colors.has(glyph.id))
    }
  })
  return Arr.map(divideByFont(fonts, text), (run) => ({ font: run.font.font, text: run.text }))
})

/**
 * Breaks text into lines no wider than `width`, as paragraphs in a PDF are broken.
 *
 * **Details**
 *
 * Lines end where Unicode's line breaking rules (UAX #14) let them: at spaces, after hyphens and
 * dashes, between Chinese and Japanese characters, and at newlines. In Thai, Lao, Khmer and
 * Burmese, which have no spaces between words, they end between words. Soft hyphens show as a
 * hyphen where a line ends at one, and `hyphenate` divides words that have none. A word wider than
 * the line is cut. For vertical text, `width` is how far down the page lines go.
 *
 * **Gotchas**
 *
 * The words of Thai, Lao, Khmer and Burmese come from the `Intl.Segmenter` of the runtime. Its
 * dictionaries can differ a little from one runtime to the next.
 *
 * @see measure for the width of a line
 * @stability experimental
 * @category splitting
 * @since 0.12.0
 */
export const breakLines: {
  (
    text: string,
    options: TextOptions & { readonly width: number; readonly hyphenate?: Hyphenator | undefined }
  ): (self: Font) => ReadonlyArray<string>
  (
    self: Font,
    text: string,
    options: TextOptions & { readonly width: number; readonly hyphenate?: Hyphenator | undefined }
  ): ReadonlyArray<string>
} = dual(
  3,
  (
    self: Font,
    text: string,
    options: TextOptions & { readonly width: number; readonly hyphenate?: Hyphenator | undefined }
  ): ReadonlyArray<string> =>
    breakText(
      addSoftHyphens([{ text, hyphenate: options.hyphenate }])[0] ?? "",
      (line) => measure(self, line, options),
      options.width
    )
)

const shown = (value: number): string => String(Num.round(value, 3) + 0)

/** The glyphs of a line, each with where it goes from text space, where the size is 1 and y goes up. */
const placesOf = (
  self: Font,
  text: string,
  options: TextOptions & { readonly x?: number | undefined; readonly y?: number | undefined }
): ReadonlyArray<{ readonly glyph: ShapedGlyph; readonly place: Matrix }> => {
  const { size } = options
  const scale = size / self.unitsPerEm
  let x = options.x ?? 0
  let y = options.y ?? 0
  const isVertical = options.writingMode !== undefined && options.writingMode !== "horizontal-tb"
  return Arr.map(laidOut(self, text, options), (glyph) => {
    const left = x + glyph.xOffset * scale
    const top = y - glyph.yOffset * scale
    const spacing = glyph.endsLetter ? options.characterSpacing ?? 0 : 0
    x += glyph.xAdvance * scale + (isVertical ? 0 : spacing)
    y += (isVertical ? spacing : 0) - glyph.yAdvance * scale
    return { glyph, place: glyph.sideways ? [0, size, size, 0, left, top] : [size, 0, 0, 0 - size, left, top] }
  })
}

/** The outline of a glyph at its place, as path data. */
const drawn = (font: Outlines | undefined, glyph: number, place: Matrix): string => {
  if (font === undefined) return ""
  const matrix = multiply(font.matrix, place)
  const { commands, points } = font.outline(glyph)
  const out: Array<string> = []
  let at = 0
  const next = (): string => {
    const px = points[at++]!
    const py = points[at++]!
    return `${shown(applyX(matrix, px, py))} ${shown(applyY(matrix, px, py))}`
  }
  for (const command of commands) {
    if (command === moveTo) out.push(`M${next()}`)
    else if (command === lineTo) out.push(`L${next()}`)
    else if (command === cubicTo) out.push(`C${next()} ${next()} ${next()}`)
    else out.push("Z")
  }
  return Arr.join(out, "")
}

/**
 * Draws one line of text as SVG path data, for text that has to look the same without the font.
 *
 * **Details**
 *
 * The baseline starts at `x` and `y`, both 0 when left out, and y goes down the page as it does
 * in SVG. Vertical text starts there too, and goes down with its middle on `x`. A `path` in a PDF
 * drawing takes the result as its `d`. Text without a mark, such as spaces, gives an empty string.
 *
 * **Gotchas**
 *
 * Text drawn as a path cannot be searched, selected or read aloud.
 *
 * **Example** (Showing text in an SVG)
 *
 * ```ts
 * import { Font } from "@jpowersdev/effect-office"
 *
 * const svg = (font: Font.Font, text: string): string => {
 *   const width = Font.measure(font, text, { size: 24 })
 *   const path = Font.path(font, text, { size: 24, y: 24 })
 *   return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="32"><path d="${path}"/></svg>`
 * }
 * ```
 *
 * @see shape for the glyphs and their places
 * @stability experimental
 * @category converting
 * @since 0.12.0
 */
export const path: {
  (
    text: string,
    options: TextOptions & { readonly x?: number | undefined; readonly y?: number | undefined }
  ): (self: Font) => string
  (
    self: Font,
    text: string,
    options: TextOptions & { readonly x?: number | undefined; readonly y?: number | undefined }
  ): string
} = dual(3, (
  self: Font,
  text: string,
  options: TextOptions & { readonly x?: number | undefined; readonly y?: number | undefined }
): string => {
  const font = outlinesOf(parsedOf(self))
  return Arr.join(Arr.map(placesOf(self, text, options), ({ glyph, place }) => drawn(font, glyph.id, place)), "")
})

/**
 * Draws one line of text as SVG elements, with the colors that emoji and other glyphs have.
 *
 * **Details**
 *
 * The result goes inside an `<svg>` element. The baseline starts at `x` and `y`, as for `path`, and y
 * goes down the page. `color` is for the glyphs without colors of their own, as hex digits like
 * `"0F766E"`; they are black when it is left out. Text without a mark gives an empty string. Fails
 * with an `OfficeError` when the color cannot be read.
 *
 * Gradients and masks have names that are made from what is in them, so several results can be in one
 * document.
 *
 * **Gotchas**
 *
 * Text drawn as shapes cannot be searched, selected or read aloud.
 *
 * **Example** (Showing emoji in an SVG)
 *
 * ```ts
 * import { Effect } from "effect"
 * import { Font } from "@jpowersdev/effect-office"
 *
 * const badge = Effect.fnUntraced(function*(font: Font.Font, text: string) {
 *   const width = Font.measure(font, text, { size: 24 })
 *   const drawn = yield* Font.svg(font, text, { size: 24, y: 24, color: "334155" })
 *   return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="32">${drawn}</svg>`
 * })
 * ```
 *
 * @see path for the outlines alone
 * @stability experimental
 * @category converting
 * @since 0.13.0
 */
export const svg: {
  (
    text: string,
    options: TextOptions & {
      readonly x?: number | undefined
      readonly y?: number | undefined
      readonly color?: string | undefined
    }
  ): (self: Font) => Effect.Effect<string, OfficeError>
  (
    self: Font,
    text: string,
    options: TextOptions & {
      readonly x?: number | undefined
      readonly y?: number | undefined
      readonly color?: string | undefined
    }
  ): Effect.Effect<string, OfficeError>
} = dual(
  3,
  Effect.fnUntraced(function*(
    self: Font,
    text: string,
    options: TextOptions & {
      readonly x?: number | undefined
      readonly y?: number | undefined
      readonly color?: string | undefined
    }
  ) {
    const parsed = parsedOf(self)
    const color = yield* colorFrom(options.color ?? "000000")
    const colors = colorsOf(parsed)
    const writer = markupWriter()
    const out: Array<string> = []
    // Glyphs of one color are a single path
    let plain = ""
    const endPlain = () => {
      if (plain !== "") out.push(writer.path(plain, color))
      plain = ""
    }
    for (const { glyph, place } of placesOf(self, text, options)) {
      if (!colors.has(glyph.id)) {
        plain += drawn(outlinesOf(parsed), glyph.id, place)
        continue
      }
      endPlain()
      const paints = yield* colors.read(glyph.id, color)
      const markup = writer.write(paints)
      const unit = 1 / self.unitsPerEm
      const [a, b, c, d, e, f] = place
      if (markup !== "") out.push(writer.moved(markup, [a * unit, b * unit, c * unit, d * unit, e, f]))
    }
    endPlain()
    return `${writer.definitions()}${Arr.join(out, "")}`
  })
)

const cutError = (cause: unknown): OfficeError =>
  Predicate.isTagged(cause, "OfficeError")
    ? cause as OfficeError
    : OfficeError.make({ reason: Unsupported.make({ message: `The font cannot be cut down: ${String(cause)}` }) })

/**
 * Cuts a font down to the characters of a text, for a smaller file to send along with it.
 *
 * **Details**
 *
 * Ligatures, small capitals and other forms the font has for those characters stay, and so does
 * its kerning. Glyphs keep their ids. Fails with an `OfficeError` when the font's outlines are
 * damaged.
 *
 * **Gotchas**
 *
 * - Fonts in a PDF are cut down as it is written, so there is no need to do it before.
 * - A variable font keeps only its default style. Take the `instance` you want first.
 * - The emoji font of Apple stays large, as the rules it has for joining emoji reach most of its glyphs.
 * - Check that the font's license allows it: some forbid changed copies.
 *
 * **Example** (Making a web font for a heading)
 *
 * ```ts
 * import { Effect } from "effect"
 * import { Font } from "@jpowersdev/effect-office"
 *
 * const headingFont = (font: Font.Font, heading: string) =>
 *   Font.subset(font, heading).pipe(Effect.flatMap(Font.encode({ format: "woff2" })))
 * ```
 *
 * @see encode to write the result as a file
 * @stability experimental
 * @category filtering
 * @since 0.12.0
 */
export const subset: {
  (text: string): (self: Font) => Effect.Effect<Font, OfficeError>
  (self: Font, text: string): Effect.Effect<Font, OfficeError>
} = dual(2, (self: Font, text: string): Effect.Effect<Font, OfficeError> =>
  Effect.gen(function*() {
    const cut = yield* Effect.try({
      try: () => {
        const parsed = drawableFont(parsedOf(self))
        const { face } = parsed.shaping
        const characters = new Map<number, number>()
        const glyphs = new Set<number>([0])
        const variants = new Map<number, Map<number, number>>()
        const add = (glyph: number): boolean =>
          glyph !== 0 && glyph < parsed.numGlyphs && glyphs.add(glyph) !== undefined
        const codes = Arr.map(Array.from(text), (char) => Option.getOrElse(Str.codePointAt(0)(char), () => 0))
        for (let i = 1; i < codes.length; i++) {
          const [code, selector] = [codes[i - 1]!, codes[i]!]
          const variant = face.characters.variant(code, selector)
          if (add(variant)) {
            variants.set(selector, (variants.get(selector) ?? new Map<number, number>()).set(code, variant))
          }
        }
        for (const code of charactersFor(face, codes)) {
          const glyph = face.characters.glyph(code)
          if (add(glyph)) characters.set(code, glyph)
        }
        const wanted = glyphsFor(face, glyphs)
        return { parsed, characters, variants, glyphs: wanted, colors: subsetColors(parsed, wanted) }
      },
      catch: cutError
    })
    const drawings = yield* subsetDrawings(cut.parsed, cut.glyphs)
    const colors = new Map([...cut.colors, ...drawings])
    return yield* Effect.try({
      try: () =>
        fromParsed(readPlainFont(subsetFont(cut.parsed, cut.glyphs, cut.characters, true, cut.variants, colors))),
      catch: cutError
    })
  }))
