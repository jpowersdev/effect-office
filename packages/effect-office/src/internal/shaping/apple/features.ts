/**
 * Chooses the rules of `morx` and `mort` that apply to a run, for the features asked for.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Str from "effect/String"
import type { Face } from "../font.ts"
import { codeOf, isWithin } from "../numbers.ts"
import type { FeatureSetting } from "../shaper.ts"
import { u16, u32, u8 } from "../tables.ts"
import type { FlagRange } from "./state.ts"
import { appleTables, type MorphChain } from "./tables.ts"

/** The type and setting that stand for each OpenType feature, turned on and turned off. */
const settings: ReadonlyMap<string, readonly [type: number, on: number, off: number]> = new Map(
  Arr.map(
    Str.split("|")(
      "afrc 11 1 0|c2pc 38 2 0|c2sc 38 1 0|calt 36 0 1|case 33 0 1|clig 1 18 19|cpsp 33 2 3|cswh 36 4 5|dli" +
        "g 1 4 5|expt 20 10 16|frac 11 2 0|fwid 22 1 7|halt 22 6 7|hist 40 0 1|hkna 34 0 1|hlig 1 20 21|hngl " +
        "23 1 0|hojo 20 12 16|hwid 22 2 7|ital 32 2 3|jp04 20 11 16|jp78 20 2 16|jp83 20 3 16|jp90 20 4 16|li" +
        "ga 1 2 3|lnum 21 1 2|mgrk 15 10 11|nlck 20 13 16|onum 21 0 2|ordn 10 3 0|palt 22 5 7|pcap 37 2 0|pkn" +
        "a 22 0 7|pnum 6 1 4|pwid 22 0 7|qwid 22 4 7|rlig 1 0 1|ruby 28 2 3|sinf 10 4 0|smcp 37 1 0|smpl 20 1" +
        " 16|ss01 35 2 3|ss02 35 4 5|ss03 35 6 7|ss04 35 8 9|ss05 35 10 11|ss06 35 12 13|ss07 35 14 15|ss08 3" +
        "5 16 17|ss09 35 18 19|ss10 35 20 21|ss11 35 22 23|ss12 35 24 25|ss13 35 26 27|ss14 35 28 29|ss15 35 " +
        "30 31|ss16 35 32 33|ss17 35 34 35|ss18 35 36 37|ss19 35 38 39|ss20 35 40 41|subs 10 2 0|sups 10 1 0|" +
        "swsh 36 2 3|titl 19 4 0|tnam 20 14 16|tnum 6 0 4|trad 20 0 16|twid 22 3 7|unic 3 14 15|valt 22 5 7|v" +
        "ert 4 0 1|vhal 22 6 7|vkna 34 2 3|vpal 22 5 7|vrt2 4 0 1|vrtr 4 2 3|zero 14 4 5"
    ),
    (row) => {
      const [tag, type, on, off] = Str.split(" ")(row)
      return [tag, [Number(type), Number(on), Number(off)]]
    }
  )
)

const letterCase = 3
const characterAlternatives = 17
const lowerCase = 37
const languageTag = 39
const smallCaps = 1
const oldSmallCaps = 3

interface Chosen {
  readonly type: number
  readonly setting: number
  readonly isExclusive: boolean
  readonly start: number
  readonly end: number
}

/** Finds a type of feature the font names, and whether only one of its settings applies at once. */
const findType = (face: Face, type: number): { readonly isExclusive: boolean } | undefined => {
  const feat = face.tables.get("feat")
  if (feat === undefined) return undefined
  for (let i = 0; i < u16(feat, 4); i++) {
    const at = 12 + i * 12
    if (u16(feat, at) !== type) continue
    return u16(feat, at + 2) === 0 ? undefined : { isExclusive: (u16(feat, at + 8) & 0x8000) !== 0 }
  }
  return undefined
}

const choose = (face: Face, features: ReadonlyArray<FeatureSetting>): ReadonlyArray<Chosen> => {
  const chosen: Array<Chosen> = []
  if (!face.tables.has("feat")) return chosen
  for (const { end = Infinity, start = 0, tag, value } of features) {
    if (start === end) continue
    if (tag === "aalt") {
      if (findType(face, characterAlternatives) !== undefined && value <= 0xffff) {
        chosen.push({ type: characterAlternatives, setting: value, isExclusive: true, start, end })
      }
      continue
    }
    const setting = settings.get(tag)
    if (setting === undefined) continue
    const [type, on, off] = setting
    const found = findType(face, type) ??
      (type === lowerCase && on === smallCaps ? findType(face, letterCase) : undefined)
    if (found === undefined) continue
    chosen.push({ type, setting: value === 0 ? off : on, isExclusive: found.isExclusive, start, end })
  }
  return chosen
}

const lower = (byte: number): number => byte === 0x5f ? 0x2d : isWithin(byte, 0x41, 0x5a) ? byte + 32 : byte
const isTagByte = (byte: number): boolean => byte === 0x2d || isWithin(byte, 0x30, 0x39) || isWithin(byte, 0x61, 0x7a)

/** Whether a language is the one of a tag in `ltag`, or a kind of it. */
const isLanguage = (face: Face, index: number, language: string | undefined): boolean => {
  const ltag = face.tables.get("ltag")
  if (ltag === undefined || index < 0 || index >= u32(ltag, 8)) return false
  const start = u16(ltag, 12 + index * 4)
  const length = u16(ltag, 12 + index * 4 + 2)
  if (start + length > ltag.length) return false
  if (length === 0 || u8(ltag, start) === 0) return language === undefined
  if (language === undefined) return false
  const codes = Array.from(language, (char) => lower(codeOf(char)))
  let matched = 0
  for (; matched < Math.min(length, 255); matched++) {
    const byte = lower(u8(ltag, start + matched))
    if (!isTagByte(byte)) break
    if (codes[matched] !== byte) return false
  }
  return matched === codes.length || codes[matched] === 0x2d
}

/** The flags that a chain has with some features on. */
const flagsOf = (
  chain: MorphChain,
  has: (type: number, setting: number) => boolean,
  hasLanguage: (setting: number) => boolean
): number => {
  let { flags } = chain
  for (const { disable, enable, setting, type } of chain.features) {
    const applies = has(type, setting) || (type === letterCase && setting === oldSmallCaps
      ? has(lowerCase, smallCaps)
      : type === languageTag && hasLanguage(setting))
    if (applies) flags = (flags & disable) | enable
  }
  return flags
}

/** For each chain, the flags of the parts to use for each stretch of the run. */
export type AatPlan = ReadonlyArray<ReadonlyArray<FlagRange>>

export const planAat = (
  face: Face,
  language: string | undefined,
  features: ReadonlyArray<FeatureSetting>
): AatPlan => {
  const { morph } = appleTables(face)
  if (morph === undefined) return []
  const chosen = choose(face, features)
  const edges = new Set([0, Infinity])
  for (const { end, start } of chosen) edges.add(start).add(end)
  const bounds = [...edges].sort((left, right) => left === right ? 0 : left < right ? -1 : 1)
  const hasLanguage = (setting: number): boolean => isLanguage(face, setting - 1, language)
  const plan: Array<Array<{ flags: number; first: number; last: number }>> = Arr.map(morph.chains, () => [])
  for (let i = 0; i + 1 < bounds.length; i++) {
    const first = bounds[i]!
    const last = bounds[i + 1]! - 1
    // Of settings that shut each other out the last one counts
    const active = new Map<string, Chosen>()
    for (const own of chosen) {
      if (own.start <= first && own.end > first) {
        active.set(`${own.type} ${own.isExclusive ? "" : own.setting & ~1}`, own)
      }
    }
    const has = (type: number, setting: number): boolean => {
      for (const own of active.values()) if (own.type === type && own.setting === setting) return true
      return false
    }
    for (const [index, chain] of morph.chains.entries()) {
      const ranges = plan[index]!
      const flags = flagsOf(chain, has, hasLanguage)
      const previous = ranges[ranges.length - 1]
      if (previous?.flags === flags) previous.last = last
      else ranges.push({ flags, first, last })
    }
  }
  return plan
}
