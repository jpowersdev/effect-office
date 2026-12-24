/**
 * Turns lines of text into the glyphs that show them: splits a line by script and direction,
 * has each part shaped, and puts the parts in the order they are seen. In vertical text, letters
 * that stand upright and letters that lie on their side are parts of their own.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Record from "effect/Record"
import * as Str from "effect/String"
import { bidiClass, lineLevels, resolveBidi, visualOrder } from "./bidi.ts"
import { clusterLevel, GlyphBuffer, isMarkCategory, noFlags } from "./shaping/buffer.ts"
import { categoryOf, scriptOf } from "./shaping/characters.ts"
import { type Orientation, orientationOf, verticalScripts } from "./shaping/orientation.ts"
import { shape } from "./shaping/shape.ts"
import type { FeatureSetting } from "./shaping/shaper.ts"
import type { ParsedFont } from "./ttf.ts"

/**
 * A glyph where text puts it. Lengths are in font units, to the right and up.
 *
 * A vertical line runs down the middle of its letters, and glyphs are placed from there.
 */
export interface ShapedGlyph {
  readonly id: number
  /** The characters the glyph stands for; empty when another glyph beside it stands for them. */
  readonly text: string
  /** How far the next glyph is, kerning included. */
  readonly xAdvance: number
  /** How far up the next glyph is, so below 0 in vertical text and 0 in all other. */
  readonly yAdvance: number
  /** Where to draw the glyph from its place on the line; marks sit above or below letters. */
  readonly xOffset: number
  readonly yOffset: number
  /** Whether the glyph is turned a quarter to the right about its place, as Latin is in vertical text. */
  readonly sideways: boolean
  /** Whether space between letters goes after the glyph: not before a mark, or in joined writing. */
  readonly endsLetter: boolean
}

/** How lines run, as CSS's `writing-mode`. */
export type WritingMode = "horizontal-tb" | "vertical-rl" | "vertical-lr"

/** How letters stand in vertical lines, as CSS's `text-orientation`. */
export type TextOrientation = "mixed" | "upright" | "sideways"

export interface ShapeOptions {
  /** Turns OpenType features on or off by tag. A number above 1 picks an alternate. */
  readonly features?: Readonly<Record<string, boolean | number>> | undefined
  /** The language of the text, as in HTML: `"tr"`, `"sr-Cyrl"`. */
  readonly language?: string | undefined
  /** Which way the line runs. Left out, its first letter decides. */
  readonly direction?: "ltr" | "rtl" | undefined
  readonly writingMode?: WritingMode | undefined
  readonly textOrientation?: TextOrientation | undefined
}

/** How far up from the baseline the middle of a font's letters is, where vertical lines run. */
export const middleOf = (font: { readonly ascent: number; readonly descent: number }): number =>
  (font.ascent + font.descent) / 2

/** A part of a line that runs one way, already told apart by whoever lays the line out. */
export interface TextRun {
  readonly backward: boolean
  /** The characters around it, which decide how the letters at its ends join. */
  readonly before: string
  readonly after: string
}

/** The tags of the features a font has. */
export const featuresOf = ({ shaping: { face } }: ParsedFont): ReadonlyArray<string> =>
  Arr.dedupe([
    ...(face.gsub?.featureTags ?? []),
    ...(face.gpos?.featureTags ?? []),
    ...(face.tables.has("kern") || face.tables.has("kerx") ? ["kern"] : [])
  ])

const codeOf = (char: string): number => Option.getOrElse(Str.codePointAt(0)(char), () => 0)

// Every character that can make text run from right to left, and some around them
const rightToLeftText =
  /[\u0590-\u08ff\u200f\u202b\u202e\u2067\ufb1d-\ufdff\ufe70-\ufefc\u{10800}-\u{10fff}\u{1e800}-\u{1efff}]/u

// Characters that say where lines break and which way text runs, which are no part of what it says
const guides = /[\u00ad\u061c\u200b\u200e\u200f\u202a-\u202e\u2060\u2066-\u2069\ufeff]/gu
/** What a text says, without the characters that only guide how it is laid out. */
const spoken = (text: string): string => text.length === 1 && text < "\u00ad" ? text : Str.replace(guides, "")(text)

/** Scripts whose letters join, so that space between them would tear words apart. */
const cursive: ReadonlySet<string> = new Set(["Arab", "Mand", "Mong", "Nkoo", "Phag", "Rohg", "Syrc"])

/** As far as shaping looks beyond a run to see how its letters join. */
export const contextLength = 5

/** Whether a character belongs to the one before it, as marks and joiners do. */
const continues = (code: number): boolean =>
  code >= 0x300 && (code === 0x200c || code === 0x200d || isMarkCategory(categoryOf(code)))

const pictographic = /\p{Extended_Pictographic}/u

/** Whether a character is a later part of an emoji: a skin tone, or what a joiner joins to it. */
const continuesEmoji = (codes: ReadonlyArray<number>, i: number): boolean =>
  Num.between(codes[i]!, { minimum: 0x1f3fb, maximum: 0x1f3ff }) ||
  (codes[i - 1] === 0x200d && pictographic.test(String.fromCodePoint(codes[i]!)))

interface Run {
  readonly start: number
  readonly end: number
  readonly script: string | undefined
  readonly level: number
  readonly upright: boolean
}

const verticalForms = new WeakMap<ParsedFont, Map<number, boolean>>()

/** Whether a font has a form of a character that is made for vertical text. */
const hasVerticalForm = (font: ParsedFont, code: number): boolean => {
  const known = verticalForms.get(font) ?? new Map<number, boolean>()
  verticalForms.set(font, known)
  const cached = known.get(code)
  if (cached !== undefined) return cached
  const buffer = new GlyphBuffer()
  buffer.direction = "ttb"
  buffer.push(code, 0)
  shape(font.shaping, buffer, { script: scriptOf(code), language: undefined, features: [], pointSize: undefined })
  const found = buffer.length !== 1 || buffer.info[0]!.id !== font.shaping.face.characters.glyph(code)
  known.set(code, found)
  return found
}

const isSidewaysLetter = (code: number | undefined): boolean =>
  code !== undefined && scriptOf(code) !== undefined && orientationOf(code) === "sideways"

/** Which characters of a vertical line stand upright. */
const uprightIn = (
  font: ParsedFont,
  codes: ReadonlyArray<number>,
  orientation: TextOrientation
): ReadonlyArray<boolean> => {
  // Signs and spaces stand as the letters before them, or after them at the start
  const first = Arr.findFirst(codes, (code) => scriptOf(code) !== undefined)
  let isUpright = orientation === "upright" &&
    !Option.exists(first, (code) => verticalScripts.has(scriptOf(code)!))
  return Arr.map(codes, (code, i) => {
    // Marks stand as their letter does
    if (orientation === "sideways" || (i > 0 && (continues(code) || continuesEmoji(codes, i)))) return isUpright
    if (orientation === "upright") {
      const script = scriptOf(code)
      if (script !== undefined) isUpright = !verticalScripts.has(script)
    } else {
      const own: Orientation = orientationOf(code)
      // An apostrophe lies on its side with the word it is in
      const isApostrophe = code === 0x2019 && isSidewaysLetter(codes[i - 1]) && isSidewaysLetter(codes[i + 1])
      isUpright = own === "upright" || (own === "turned" && !isApostrophe && hasVerticalForm(font, code))
    }
    return isUpright
  })
}

/** Splits a line into runs of one script, direction and orientation, in the order they are read. */
const runsOf = (
  codes: ReadonlyArray<number>,
  levels: Uint8Array | undefined,
  upright: ReadonlyArray<boolean> | undefined
): ReadonlyArray<Run> => {
  // One Japanese word may use both, and fonts have the same rules for them
  const own = Arr.map(codes, (code) => {
    const script = scriptOf(code)
    return script === "Hira" ? "Kana" : script
  })
  // Spaces, digits and punctuation go with the script before them, or after them at the start
  let script = Option.getOrUndefined(Arr.findFirst(own, (script) => script !== undefined))
  const runs: Array<Run> = []
  let start = 0
  for (let i = 0; i < codes.length; i++) {
    const next = own[i] ?? script
    const level = levels?.[i] ?? 0
    const isUpright = upright?.[i] ?? false
    const wasUpright = upright?.[i - 1] ?? false
    if (
      i > 0 && (next !== script || level !== (levels?.[i - 1] ?? 0) || isUpright !== wasUpright ||
        // Letters that join in a word are apart when they stand on top of each other
        (isUpright && script !== undefined && cursive.has(script) && !continues(codes[i]!)))
    ) {
      runs.push({ start, end: i, script, level: levels?.[i - 1] ?? 0, upright: wasUpright })
      start = i
    }
    script = next
  }
  if (codes.length > 0) {
    const last = codes.length - 1
    runs.push({ start, end: codes.length, script, level: levels?.[last] ?? 0, upright: upright?.[last] ?? false })
  }
  return runs
}

const settingsOf = (features: ShapeOptions["features"]): ReadonlyArray<FeatureSetting> =>
  Arr.map(Record.toEntries(features ?? {}), ([tag, value]) => ({
    tag: Str.padEnd(4, " ")(tag),
    value: value === true ? 1 : value !== false && value > 0 ? Math.trunc(value) : 0
  }))

/** Whether a font has glyphs for all characters of a text. */
export const hasText = (font: ParsedFont, text: string): boolean =>
  Arr.every(Array.from(text), (char) => (font.cmap.get(codeOf(char)) ?? 0) !== 0) ||
  // It may have them in another form, such as a letter and its mark as one, or a space of another width
  Arr.every(shapeText(font, text), (glyph) => glyph.id !== 0)

/** The glyphs that show one line of text, from left to right, or from the top down. */
export const shapeText = (
  font: ParsedFont,
  text: string,
  options?: ShapeOptions,
  run?: TextRun
): ReadonlyArray<ShapedGlyph> => {
  const chars = Array.from(text)
  const codes = Arr.map(chars, codeOf)
  const isVertical = options?.writingMode !== undefined && options.writingMode !== "horizontal-tb"
  const orientation = options?.textOrientation ?? "mixed"
  const upright = isVertical ? uprightIn(font, codes, orientation) : undefined
  // Letters on top of each other are read from the top, whatever their script
  const stacked = isVertical && orientation === "upright"
  const direction = stacked ? "ltr" : options?.direction
  const middle = isVertical ? middleOf(font) : 0
  const levels = stacked ? undefined : run !== undefined
    ? new Uint8Array(chars.length).fill(run.backward ? 1 : 0)
    : direction === "rtl" || rightToLeftText.test(text)
    ? lineLevels(
      resolveBidi(Arr.map(chars, bidiClass), chars, direction === undefined ? undefined : direction === "rtl" ? 1 : 0),
      0,
      chars.length
    )
    : undefined
  const runs = runsOf(codes, levels, upright)
  const features = settingsOf(options?.features)
  const before = Arr.map(Array.from(run?.before ?? ""), codeOf)
  const after = Arr.map(Array.from(run?.after ?? ""), codeOf)
  const out: Array<ShapedGlyph> = []
  for (const at of visualOrder(Arr.map(runs, (run) => run.level))) {
    const { end, level, script, start, upright } = runs[at]!
    const isBackward = (level & 1) === 1
    const buffer = new GlyphBuffer()
    buffer.flags = { ...noFlags, removeIgnorables: true }
    buffer.level = clusterLevel.monotoneCharacters
    buffer.direction = upright ? isBackward ? "btt" : "ttb" : isBackward ? "rtl" : "ltr"
    const isJoined = script !== undefined && cursive.has(script)
    if (!upright || !isJoined) {
      buffer.before = [...before, ...codes.slice(0, start)].slice(-contextLength).reverse()
      buffer.after = [...codes.slice(end, end + contextLength), ...after].slice(0, contextLength)
    }
    for (let i = start; i < end; i++) buffer.push(codes[i]!, i)
    shape(font.shaping, buffer, { script, language: options?.language, features, pointSize: undefined })

    // Where the letter of each glyph starts, and where the characters of the next one do
    const { info, length } = buffer
    const letterOf = (cluster: number): number => {
      while (cluster > start && continues(codes[cluster]!)) cluster--
      return cluster
    }
    // Most glyphs stand for one character
    const textOf = (from: number, to: number): string =>
      to === from + 1 ? chars[from]! : Arr.join(chars.slice(from, to), "")
    const joins = !upright && isJoined
    const shown: Array<ShapedGlyph> = []
    let next = end
    for (let i = 0; i < length; i++) {
      // Clusters go up in the order the text is read
      const index = isBackward ? i : length - 1 - i
      const { cluster, id, xAdvance, xOffset, yAdvance, yOffset } = info[index]!
      const earlier = info[isBackward ? index + 1 : index - 1]
      const isFirst = i === length - 1 || earlier!.cluster !== cluster
      const after = index === length - 1 ? undefined : info[index + 1]!
      // A damaged font may name glyphs that it does not have
      const isMissing = id >= font.numGlyphs
      const advance = isMissing ? font.advanceWidths[0] ?? 0 : xAdvance
      shown.push({
        id: isMissing ? 0 : id,
        // What was left out at the start goes with the first glyph
        text: isFirst ? spoken(textOf(i === length - 1 ? start : cluster, next)) : "",
        xAdvance: isVertical ? 0 : advance,
        yAdvance: upright ? isMissing ? font.shaping.vAdvance(0) : yAdvance : isVertical ? 0 - advance : 0,
        // Letters on their side have their middle on the line
        xOffset: isVertical && !upright ? yOffset - middle : xOffset,
        yOffset: isVertical && !upright ? 0 - xOffset : yOffset,
        sideways: isVertical && !upright,
        endsLetter: !joins && (after === undefined || letterOf(after.cluster) !== letterOf(cluster))
      })
      if (isFirst) next = cluster
    }
    if (!isBackward) shown.reverse()
    for (const glyph of shown) out.push(glyph)
  }
  return out
}
