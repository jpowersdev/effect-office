/**
 * Shapes Khmer: a vowel or a Ro below that shows before its letter goes there.
 *
 * @internal
 */
import type { GlyphBuffer } from "../buffer.ts"
import { isMarkCategory } from "../buffer.ts"
import { categoryOf, putTogether, takeApart } from "../characters.ts"
import { featureFlags as flags } from "../featureMap.ts"
import type { ShapingFont } from "../font.ts"
import { Grammar } from "../grammar.ts"
import { perPlan, type ShapePlan, type Shaper } from "../shaper.ts"
import { categories, indicCategoryOf } from "./indicCategories.ts"
import {
  clearSyllables,
  findSyllables,
  forEachSyllable,
  insertDottedCircles,
  kindOf,
  type SyllableRules
} from "./syllables.ts"

const kinds = { consonant: 0, broken: 1, other: 2 } as const

let rules: SyllableRules | undefined
const syllableRules = (): SyllableRules =>
  rules ??= {
    grammar: new Grammar(
      categories,
      `
      c = C | Ra | V
      joiner = ZWJ | ZWNJ
      cn = c (joiner? Robatic)?
      xgroup = (joiner* Xgroup)*
      ygroup = Ygroup*
      matra_group = VPre? xgroup VBlw? xgroup (joiner? VAbv)? xgroup VPst?
      syllable_tail = xgroup matra_group xgroup (H c)? ygroup
      broken_cluster = Robatic? (H cn)* (H | syllable_tail)
      consonant_syllable = (cn | PLACEHOLDER | DOTTEDCIRCLE) broken_cluster
      joiner_run = joiner joiner+
      `,
      ["consonant_syllable", "broken_cluster", "joiner_run"]
    ),
    kinds: [kinds.consonant, kinds.broken],
    other: kinds.other,
    broken: kinds.broken,
    joiners: 2
  }

const planOf = perPlan(({ map }) => ({
  pref: map.onMask("pref"),
  cfar: map.onMask("cfar"),
  afterBase: map.onMask("blwf") | map.onMask("abvf") | map.onMask("pstf")
}))

const reorder = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): boolean => {
  const inserted = insertDottedCircles(font, buffer, {
    broken: kinds.broken,
    category: categories.DOTTEDCIRCLE,
    after: categories.Repha
  })
  const { afterBase, cfar, pref } = planOf(plan, font)
  const { info } = buffer
  forEachSyllable(buffer, (start, end) => {
    if (kindOf(info[start]!) === kinds.other) return
    for (let i = start + 1; i < end; i++) info[i]!.mask |= afterBase
    let subscripts = 0
    for (let i = start + 1; i < end; i++) {
      const { category } = info[i]!
      if (category === categories.H && subscripts < 2 && i + 1 < end) {
        subscripts++
        if (info[i + 1]!.category !== categories.Ra) continue
        info[i]!.mask |= pref
        info[i + 1]!.mask |= pref
        buffer.mergeClusters(start, i + 2)
        buffer.move(i, start)
        buffer.move(i + 1, start + 1)
        // What follows the Ro can look different, as it no longer has the letter alone before it
        for (let k = i + 2; k < end; k++) info[k]!.mask |= cfar
        subscripts = 2
      } else if (category === categories.VPre) {
        buffer.mergeClusters(start, i + 1)
        buffer.move(i, start)
      }
    }
  })
  return inserted
}

export const khmerShaper: Shaper = {
  normalization: "reconstructed",
  zeroMarks: "never",
  fallbackPosition: false,
  collect: (map) => {
    map.pause((_, __, buffer) => {
      findSyllables(buffer, syllableRules())
      return false
    })
    map.pause(reorder)
    map.enable("locl", flags.perSyllable)
    map.enable("ccmp", flags.perSyllable)
    for (const tag of ["pref", "blwf", "abvf", "pstf", "cfar"]) {
      map.add(tag, flags.manualJoiners | flags.perSyllable)
    }
    map.pause(clearSyllables)
    for (const tag of ["pres", "abvs", "blws", "psts"]) map.enable(tag, flags.manualJoiners)
  },
  override: (map) => {
    map.enable("clig")
    map.disable("liga")
  },
  takeApart: (_, __, code) => {
    switch (code) {
      // Vowels with a part before the letter, which Unicode keeps whole
      case 0x17be:
      case 0x17bf:
      case 0x17c0:
      case 0x17c4:
      case 0x17c5:
        return [0x17c1, code]
    }
    return takeApart(code)
  },
  putTogether: (_, first, second) => isMarkCategory(categoryOf(first)) ? undefined : putTogether(first, second),
  setMasks: (_, __, buffer) => {
    for (const glyph of buffer.info) glyph.category = indicCategoryOf(glyph.id) & 0xff
  }
}
