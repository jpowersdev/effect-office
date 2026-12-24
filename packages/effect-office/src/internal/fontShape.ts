/**
 * Turns text into the glyphs that show it: picks glyphs for characters, splits text by
 * script, and applies the font's substitutions and positioning.
 *
 * Covers scripts written left to right whose letters keep their order and shape: Latin,
 * Greek, Cyrillic, Armenian, Georgian, Chinese, Japanese, Korean and the like.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Record from "effect/Record"
import * as Str from "effect/String"
import { type LayoutGlyph, makeGlyph } from "./fontLayout.ts"
import { combiningClass, placeMarks } from "./fontMarks.ts"
import type { ParsedFont } from "./ttf.ts"

/** A glyph where text puts it. Lengths are in font units. */
export interface ShapedGlyph {
  readonly id: number
  /** The characters the glyph stands for; empty when the glyph before it stands for them. */
  readonly text: string
  /** How far the next glyph is, kerning included. */
  readonly xAdvance: number
  /** Where to draw the glyph from its place on the line; marks sit above or below letters. */
  readonly xOffset: number
  readonly yOffset: number
}

export interface ShapeOptions {
  /** Turns OpenType features on or off by tag. A number above 1 picks an alternate. */
  readonly features?: Readonly<Record<string, boolean | number>> | undefined
  /** The language of the text, as in HTML: `"tr"`, `"sr-Cyrl"`. */
  readonly language?: string | undefined
}

const codeOf = (char: string): number => Option.getOrElse(Str.codePointAt(0)(char), () => 0)

/** What fonts apply unless told otherwise. */
const defaultFeatures: ReadonlyArray<string> = [
  "abvm",
  "blwm",
  "calt",
  "ccmp",
  "clig",
  "curs",
  "dist",
  "kern",
  "liga",
  "locl",
  "mark",
  "mkmk",
  "rclt",
  "rlig"
]

const defaults: ReadonlyMap<string, number> = new Map(Arr.map(defaultFeatures, (tag) => [tag, 1] as const))

const featuresOf = (options: ShapeOptions | undefined): ReadonlyMap<string, number> => {
  const own = options?.features
  if (own === undefined) return defaults
  const features = new Map(defaults)
  for (const tag of Record.keys(own)) {
    const value = own[tag]
    features.set(tag, value === true ? 1 : typeof value === "number" && value > 0 ? Math.trunc(value) : 0)
  }
  return features
}

/** OpenType language tags where they are not the ISO 639-3 code in capitals, for languages fonts treat apart. */
const languageTags: Readonly<Record<string, string>> = {
  az: "AZE",
  ba: "BSH",
  be: "BEL",
  bg: "BGR",
  bs: "BOS",
  ca: "CAT",
  crh: "CRT",
  cs: "CSY",
  cy: "WEL",
  da: "DAN",
  de: "DEU",
  el: "ELL",
  en: "ENG",
  eo: "NTO",
  es: "ESP",
  et: "ETI",
  eu: "EUQ",
  fi: "FIN",
  fr: "FRA",
  ga: "IRI",
  gag: "GAG",
  gn: "GUA",
  hr: "HRV",
  hu: "HUN",
  is: "ISL",
  it: "ITA",
  ja: "JAN",
  kk: "KAZ",
  ko: "KOR",
  ky: "KIR",
  lt: "LTH",
  lv: "LVI",
  mk: "MKD",
  mo: "MOL",
  mt: "MTS",
  nb: "NOR",
  nl: "NLD",
  nn: "NYN",
  no: "NOR",
  pl: "PLK",
  pt: "PTG",
  ro: "ROM",
  ru: "RUS",
  se: "NSM",
  sk: "SKY",
  sl: "SLV",
  sq: "SQI",
  sr: "SRB",
  sv: "SVE",
  tg: "TAJ",
  tr: "TRK",
  tt: "TAT",
  uk: "UKR",
  uz: "UZB",
  vi: "VIT"
}

const languageTag = (language: string | undefined): string | undefined => {
  if (language === undefined) return undefined
  const parts = Str.split("-")(Str.toLowerCase(language))
  const main = parts[0]
  if (main === "zh") {
    return Arr.contains(parts, "hk") || Arr.contains(parts, "mo")
      ? "ZHH "
      : Arr.contains(parts, "hant") || Arr.contains(parts, "tw")
      ? "ZHT "
      : "ZHS "
  }
  return Str.padEnd(4, " ")(languageTags[main] ?? Str.toUpperCase(main))
}

const scripts: ReadonlyArray<readonly [matches: RegExp, tags: ReadonlyArray<string>]> = [
  [/\p{Script=Latin}/u, ["latn"]],
  [/\p{Script=Greek}/u, ["grek"]],
  [/\p{Script=Cyrillic}/u, ["cyrl"]],
  [/\p{Script=Han}/u, ["hani"]],
  [/\p{Script=Hiragana}|\p{Script=Katakana}/u, ["kana"]],
  [/\p{Script=Hangul}/u, ["hang"]],
  [/\p{Script=Bopomofo}/u, ["bopo"]],
  [/\p{Script=Armenian}/u, ["armn"]],
  [/\p{Script=Georgian}/u, ["geor"]],
  [/\p{Script=Cherokee}/u, ["cher"]],
  [/\p{Script=Ethiopic}/u, ["ethi"]],
  [/\p{Script=Coptic}/u, ["copt"]],
  [/\p{Script=Hebrew}/u, ["hebr"]],
  [/\p{Script=Arabic}/u, ["arab"]],
  [/\p{Script=Thai}/u, ["thai"]]
]

const anyScript = /[^\p{Script=Common}\p{Script=Inherited}\p{Script=Unknown}]/u
const otherScript: ReadonlyArray<string> = []

/** The script of a character, or `undefined` for one that goes with any. */
const scriptOf = (char: string): ReadonlyArray<string> | undefined => {
  if (char < "\u0080") return (char >= "a" && char <= "z") || (char >= "A" && char <= "Z") ? scripts[0]![1] : undefined
  if (!anyScript.test(char)) return undefined
  for (const [matches, tags] of scripts) if (matches.test(char)) return tags
  return otherScript
}

// Characters without a look of their own: joiners, direction marks, break hints, variation selectors
const ignorable: ReadonlyArray<readonly [first: number, last: number]> = [
  [0xad, 0xad],
  [0x34f, 0x34f],
  [0x61c, 0x61c],
  [0x115f, 0x1160],
  [0x17b4, 0x17b5],
  [0x180b, 0x180f],
  [0x200b, 0x200f],
  [0x202a, 0x202e],
  [0x2060, 0x206f],
  [0x3164, 0x3164],
  [0xfe00, 0xfe0f],
  [0xfeff, 0xfeff],
  [0xffa0, 0xffa0],
  [0x1bca0, 0x1bca3],
  [0x1d173, 0x1d17a],
  [0xe0000, 0xe0fff]
]
const isIgnorable = (char: string): boolean => {
  if (char < "\u00ad") return false
  const code = codeOf(char)
  return Arr.some(ignorable, ([minimum, maximum]) => Num.between(code, { minimum, maximum }))
}

const combining = /^\p{M}$/u
const isMark = (char: string): boolean => char >= "\u0300" && combining.test(char)

// Marks that take no room, unlike the vowel signs of Indian scripts
const nonspacing = /^\p{Mn}$/u
const takesNoRoom = (char: string): boolean => char >= "\u0300" && nonspacing.test(char)

const glyphOf = (id: number, char: string): LayoutGlyph =>
  makeGlyph(id, char, takesNoRoom(char), isMark(char) ? combiningClass(char) : undefined)

const joinBreak = "\u200c"

/** The width of the spaces a font may leave out, as a part of the em. */
const spaceWidths: ReadonlyMap<string, number> = new Map([
  ["\u2000", 1 / 2],
  ["\u2001", 1],
  ["\u2002", 1 / 2],
  ["\u2003", 1],
  ["\u2004", 1 / 3],
  ["\u2005", 1 / 4],
  ["\u2006", 1 / 6],
  ["\u2009", 1 / 5],
  ["\u200a", 1 / 16],
  ["\u205f", 4 / 18],
  ["\u3000", 1]
])

interface Picked {
  readonly glyph: LayoutGlyph
  /** The advance of a space that the font has no glyph for. */
  readonly advance: number | undefined
  readonly script: ReadonlyArray<string> | undefined
}

/**
 * Joins letters and marks into one character, or takes them apart, whichever the font has
 * glyphs for.
 */
const composed = (font: ParsedFont, cluster: string): ReadonlyArray<string> => {
  const has = (text: string): boolean => font.cmap.has(codeOf(text))
  const whole = Array.from(Str.normalize("NFC")(cluster))
  if (Arr.every(whole, has)) return whole
  const parts = Array.from(Str.normalize("NFD")(cluster))
  let base = parts[0]!
  const kept: Array<string> = []
  for (const mark of parts.slice(1)) {
    const joined = Str.normalize("NFC")(base + mark)
    // A mark may pass the ones before it only when that is the same text
    const same = Str.normalize("NFC")(joined + Arr.join(kept, "")) ===
      Str.normalize("NFC")(base + Arr.join(kept, "") + mark)
    if (Array.from(joined).length === 1 && same && has(joined)) base = joined
    else kept.push(mark)
  }
  const out = [base, ...kept]
  // A letter that cannot be put together shows as the font shows a missing character
  return Arr.every(out, has) || cluster.length > whole[0]!.length ? out : whole
}

const pick = (font: ParsedFont, chars: ReadonlyArray<string>): ReadonlyArray<Picked> => {
  const { cmap, unitsPerEm } = font
  const out: Array<Picked> = []
  const push = (char: string, script: ReadonlyArray<string> | undefined) => {
    const id = cmap.get(codeOf(char))
    if (id !== undefined) {
      out.push({ glyph: glyphOf(id, char), advance: undefined, script })
      return
    }
    const space = cmap.get(0x20)
    const width = spaceWidths.get(char)
    const like = char === "\u2011" || char === "\u2010"
      ? cmap.get(0x2010) ?? cmap.get(0x2d)
      : char === "\u00a0" || char === "\u202f" || char === "\u2007" || char === "\u2008" || width !== undefined
      ? space
      : undefined
    const advanceLike = char === "\u2007" ? cmap.get(0x30) : char === "\u2008" ? cmap.get(0x2e) : undefined
    const advance = like === undefined
      ? undefined
      : width !== undefined
      ? Math.round(width * unitsPerEm)
      : advanceLike !== undefined
      ? font.advanceWidths[advanceLike]
      : char === "\u202f"
      ? Math.trunc((font.advanceWidths[like] ?? 0) / 2)
      : undefined
    out.push({ glyph: glyphOf(like ?? 0, char), advance, script })
  }
  for (let i = 0; i < chars.length; i++) {
    const char = chars[i]!
    if (char === joinBreak) {
      out.push({
        glyph: makeGlyph(cmap.get(0x200c) ?? 0, "", false, undefined, true),
        advance: undefined,
        script: undefined
      })
      continue
    }
    if (isIgnorable(char)) continue
    const script = scriptOf(char)
    let end = i + 1
    while (end < chars.length && isMark(chars[end]!) && !isIgnorable(chars[end]!)) end++
    if (end === i + 1 && (char < "\u00c0" || cmap.has(codeOf(char)))) {
      push(char, script)
      continue
    }
    for (const part of composed(font, Arr.join(chars.slice(i, end), ""))) push(part, script)
    i = end - 1
  }
  return out
}

/** The glyphs that show one line of text, in order. */
export const shapeText = (font: ParsedFont, text: string, options?: ShapeOptions): ReadonlyArray<ShapedGlyph> => {
  const picked = pick(font, Array.from(text))
  const features = featuresOf(options)
  const language = languageTag(options?.language)
  const out: Array<ShapedGlyph> = []
  let start = 0
  while (start < picked.length) {
    // Spaces, digits and punctuation go with the script around them
    let script = picked[start]!.script
    let end = start + 1
    for (; end < picked.length; end++) {
      const next = picked[end]!.script
      if (next === undefined || next === script) continue
      if (script !== undefined) break
      script = next
    }
    const run = { scripts: script ?? otherScript, language, features }
    const part = picked.slice(start, end)
    const spaces = new Map<LayoutGlyph, number>()
    let glyphs: Array<LayoutGlyph> = []
    for (const { advance, glyph } of part) {
      if (advance !== undefined) spaces.set(glyph, advance)
      glyphs.push(glyph)
    }
    font.layout.substitute(glyphs, run)
    if (Arr.some(glyphs, (glyph) => glyph.joinBreak)) glyphs = Arr.filter(glyphs, (glyph) => !glyph.joinBreak)
    for (const glyph of glyphs) {
      glyph.xAdvance = spaces.get(glyph) ?? font.advanceWidths[glyph.id] ?? 0
    }
    font.layout.position(glyphs, run)
    if (!font.layout.placesMarks) placeMarks(font, glyphs)
    for (const { id, text, xAdvance, xOffset, yOffset } of glyphs) out.push({ id, text, xAdvance, xOffset, yOffset })
    start = end
  }
  return out
}
