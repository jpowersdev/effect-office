/**
 * Shapes Burmese and the other languages of its script.
 *
 * @internal
 */
import type { GlyphBuffer } from "../buffer.ts"
import { featureFlags as flags } from "../featureMap.ts"
import type { ShapingFont } from "../font.ts"
import { Grammar } from "../grammar.ts"
import type { Shaper, ShapePlan } from "../shaper.ts"
import { categories, indicCategoryOf, isConsonant, places } from "./indicCategories.ts"
import {
  clearSyllables,
  findSyllables,
  forEachSyllable,
  insertDottedCircles,
  kindOf,
  type SyllableRules
} from "./syllables.ts"

const kinds = { consonant: 0, broken: 2, other: 3 } as const

let rules: SyllableRules | undefined
const syllableRules = (): SyllableRules =>
  rules ??= {
    grammar: new Grammar(
      categories,
      `
      j = ZWJ | ZWNJ
      kinzi = Ra As H
      sm = SM | SMPst
      c = C | Ra
      dot = (N As?)?
      medial_group = MY? As? MR? ((MW MH? ML? | MH ML? | ML) As?)?
      main_vowel_group = (VPre VS?)* VAbv* VBlw* A* dot
      post_vowel_group = VPst MH? ML? As* VAbv* A* dot
      tone_group = sm | PT A* N? As?
      complex_syllable_tail = As* medial_group main_vowel_group post_vowel_group* tone_group* j?
      syllable_tail = (H (c | V) VS?)* (H | complex_syllable_tail)
      consonant_syllable = (kinzi | CS)? (c | V | PLACEHOLDER | DOTTEDCIRCLE) VS? syllable_tail
      alone = j | SMPst
      broken_cluster = kinzi? VS? syllable_tail
      `,
      ["consonant_syllable", "alone", "broken_cluster"]
    ),
    kinds: [kinds.consonant, kinds.other, kinds.broken],
    other: kinds.other,
    broken: kinds.broken
  }

/** Says where each glyph of a syllable goes. */
const place = (buffer: GlyphBuffer, start: number, end: number): void => {
  const { info } = buffer
  const hasKinzi = start + 3 <= end && info[start]!.category === categories.Ra &&
    info[start + 1]!.category === categories.As && info[start + 2]!.category === categories.H
  const limit = hasKinzi ? start + 3 : start
  let base = hasKinzi ? start : limit
  for (let i = limit; i < end; i++) {
    if (isConsonant(info[i]!)) {
      base = i
      break
    }
  }
  let i = start
  for (; i < limit; i++) info[i]!.auxiliary = places.afterMain
  for (; i < base; i++) info[i]!.auxiliary = places.preBase
  if (i < end) info[i++]!.auxiliary = places.base

  let last: number = places.afterMain
  for (; i < end; i++) {
    const glyph = info[i]!
    switch (glyph.category) {
      case categories.MR:
        glyph.auxiliary = places.preBase
        continue
      case categories.VPre:
        glyph.auxiliary = places.preMatra
        continue
      case categories.VS:
        glyph.auxiliary = info[i - 1]!.auxiliary
        continue
      case categories.VBlw:
        if (last === places.afterMain) last = places.below
        break
      case categories.A:
        if (last === places.below) {
          glyph.auxiliary = places.beforeSub
          continue
        }
        break
      default:
        if (last === places.below) last = places.afterSub
    }
    glyph.auxiliary = last
  }
}

const reorder = (_: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): boolean => {
  const inserted = insertDottedCircles(font, buffer, {
    broken: kinds.broken,
    category: categories.DOTTEDCIRCLE
  })
  const { info } = buffer
  forEachSyllable(buffer, (start, end) => {
    const kind = kindOf(info[start]!)
    if (kind !== kinds.consonant && kind !== kinds.broken) return
    place(buffer, start, end)
    buffer.sort(start, end, (left, right) => left.auxiliary > right.auxiliary)

    // Vowels before the letter are written from the outside in, each with its selector
    let first = start
    while (first < end && info[first]!.auxiliary !== places.preMatra) first++
    let last = first
    while (last < end && info[last]!.auxiliary === places.preMatra) last++
    if (last - first < 2) return
    buffer.reverse(first, last)
    for (let i = first; i < last; i++) {
      if (info[i]!.category !== categories.VPre) continue
      buffer.reverse(first, i + 1)
      first = i + 1
    }
  })
  return inserted
}

export const myanmarShaper: Shaper = {
  normalization: "reconstructed",
  zeroMarks: "early",
  fallbackPosition: false,
  collect: (map) => {
    map.pause((_, __, buffer) => {
      findSyllables(buffer, syllableRules())
      return false
    })
    map.enable("locl", flags.perSyllable)
    map.enable("ccmp", flags.perSyllable)
    map.pause(reorder)
    for (const tag of ["rphf", "pref", "blwf", "pstf"]) {
      map.enable(tag, flags.manualJoiner | flags.perSyllable)
      map.pause()
    }
    map.pause(clearSyllables)
    for (const tag of ["pres", "abvs", "blws", "psts"]) map.enable(tag, flags.manualJoiner)
  },
  setMasks: (_, __, buffer) => {
    for (const glyph of buffer.info) glyph.category = indicCategoryOf(glyph.id) & 0xff
  }
}

/** For fonts that keep Burmese in the order it shows, with characters meant for other things. */
export const zawgyiShaper: Shaper = { normalization: "none", zeroMarks: "never", fallbackPosition: false }
