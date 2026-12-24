/**
 * What characters are to the syllables of Indic scripts, Khmer and Burmese.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { readCharacterRuns } from "../../characterRuns.ts"
import type { Glyph } from "../buffer.ts"
import { indicRuns } from "../syllableData.ts"

export const categories = {
  C: 1,
  V: 2,
  N: 3,
  H: 4,
  ZWNJ: 5,
  ZWJ: 6,
  M: 7,
  SM: 8,
  A: 9,
  PLACEHOLDER: 10,
  DOTTEDCIRCLE: 11,
  RS: 12,
  MPst: 13,
  Repha: 14,
  Ra: 15,
  CM: 16,
  Symbol: 17,
  CS: 18,
  VAbv: 20,
  VBlw: 21,
  VPre: 22,
  VPst: 23,
  Robatic: 25,
  Xgroup: 26,
  Ygroup: 27,
  As: 32,
  MH: 35,
  MR: 36,
  MW: 37,
  MY: 38,
  PT: 39,
  VS: 40,
  ML: 41,
  SMPst: 57
} as const

/** Where a glyph goes in its syllable, in order. */
export const places = {
  start: 0,
  raToBecomeReph: 1,
  preMatra: 2,
  preBase: 3,
  base: 4,
  afterMain: 5,
  beforeSub: 7,
  below: 8,
  afterSub: 9,
  beforePost: 10,
  post: 11,
  afterPost: 12,
  sign: 13,
  end: 14
} as const

const nothing = places.end << 8

let read: ((code: number) => number) | undefined
/** The category of a character, and above it the place. */
export const indicCategoryOf = (code: number): number => {
  if (code < 0x28) return nothing
  read ??= readCharacterRuns(indicRuns)
  return read(code) || nothing
}

/** The bits of some categories, all of which are below 32. */
export const setOf = (...own: ReadonlyArray<number>): number =>
  Arr.reduce(own, 0, (bits, category) => bits | (1 << category))

export const isAmong = (value: number, set: number): boolean => value < 32 && ((1 << value) & set) !== 0

/** Whether a glyph is of some categories and did not become a ligature. */
export const isOneOf = (glyph: Glyph, set: number): boolean => !glyph.isLigated && isAmong(glyph.category, set)

const { C, CM, CS, DOTTEDCIRCLE, PLACEHOLDER, Ra, V } = categories
const consonants = setOf(C, CS, Ra, CM, V, PLACEHOLDER, DOTTEDCIRCLE)
export const isConsonant = (glyph: Glyph): boolean => isOneOf(glyph, consonants)
