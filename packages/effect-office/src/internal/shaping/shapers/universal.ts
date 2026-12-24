/**
 * Shapes scripts that have no shaper of their own, following the universal shaping engine of
 * OpenType: Tibetan, Javanese, Sinhala, Mongolian and many more.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { readCharacterRuns } from "../../characterRuns.ts"
import { type Glyph, glyphBits, type GlyphBuffer, isMarkCategory } from "../buffer.ts"
import { categoryOf, putTogether } from "../characters.ts"
import { featureFlags as flags, type FeatureMapBuilder } from "../featureMap.ts"
import type { ShapingFont } from "../font.ts"
import { Grammar } from "../grammar.ts"
import { isWithin } from "../numbers.ts"
import { perPlan, type ShapePlan, type Shaper } from "../shaper.ts"
import { universalRuns } from "../syllableData.ts"
import { separateVowels } from "../vowels.ts"
import { setForms } from "./arabic.ts"
import {
  clearSyllables,
  findSyllables,
  forEachSyllable,
  insertDottedCircles,
  kindOf,
  type SyllableRules
} from "./syllables.ts"

// The names are those of the specification of the engine
const categories = {
  O: 0,
  B: 1,
  N: 4,
  GB: 5,
  CGJ: 6,
  SUB: 11,
  H: 12,
  HN: 13,
  ZWNJ: 14,
  R: 18,
  VPre: 22,
  VMPre: 23,
  FAbv: 24,
  FBlw: 25,
  FPst: 26,
  MAbv: 27,
  MBlw: 28,
  MPst: 29,
  MPre: 30,
  CMAbv: 31,
  CMBlw: 32,
  VAbv: 33,
  VBlw: 34,
  VPst: 35,
  VMAbv: 37,
  VMBlw: 38,
  VMPst: 39,
  SMAbv: 41,
  SMBlw: 42,
  CS: 43,
  IS: 44,
  FMAbv: 45,
  FMBlw: 46,
  FMPst: 47,
  Sk: 48,
  G: 49,
  J: 50,
  SB: 51,
  SE: 52,
  HVM: 53,
  HM: 54,
  HR: 55,
  RK: 56
} as const

const kinds = {
  virama: 1,
  sakot: 2,
  standard: 3,
  numberJoiner: 4,
  numeral: 5,
  symbol: 6,
  hieroglyph: 7,
  broken: 8,
  none: 9
} as const

/** Whether the grammar sees a glyph: not a grapheme joiner, nor a non-joiner before a mark. */
const includes = (info: ReadonlyArray<Glyph>, index: number): boolean => {
  const { category } = info[index]!
  if (category === categories.CGJ) return false
  if (category === categories.ZWNJ) {
    for (let i = index + 1; i < info.length; i++) {
      if (info[i]!.category !== categories.CGJ) return !info[i]!.isUnicodeMark
    }
  }
  return true
}

let rules: SyllableRules | undefined
const syllableRules = (): SyllableRules =>
  rules ??= {
    grammar: new Grammar(
      categories,
      `
      h = H | HVM | IS | Sk
      consonant_modifiers = CMAbv* CMBlw* ((h B | SUB) CMAbv* CMBlw*)*
      medial_consonants = MPre? MAbv? MBlw? MPst?
      dependent_vowels = VPre* VAbv* VBlw* VPst* | H
      vowel_modifiers = HVM? VMPre* VMAbv* VMBlw* VMPst*
      final_consonants = FAbv* FBlw* FPst*
      final_modifiers = FMAbv* FMBlw* | FMPst?
      start = (R | CS)? (B | GB)
      middle = consonant_modifiers medial_consonants dependent_vowels vowel_modifiers (Sk B)*
      standard_tail = middle final_consonants final_modifiers
      number_joiner_tail = (HN N)* HN
      numeral_tail = (HN N)+
      symbol_tail = SMAbv+ SMBlw* | SMBlw+
      virama_tail = consonant_modifiers (IS | RK)
      sakot_tail = middle Sk
      tail = standard_tail | sakot_tail | symbol_tail | virama_tail
      virama = start virama_tail ZWNJ?
      sakot = start sakot_tail ZWNJ?
      standard = start standard_tail ZWNJ?
      number_joiner = N number_joiner_tail ZWNJ?
      numeral = N numeral_tail? ZWNJ?
      symbol = (O | GB | SB+) tail? ZWNJ?
      hieroglyph = SB* G HR? HM? SE* (J SB* (G HR? HM? SE*)?)* ZWNJ?
      lone_modifier = FMPst
      broken = R? (tail | number_joiner_tail | numeral_tail) ZWNJ?
      `,
      [
        "virama",
        "sakot",
        "standard",
        "number_joiner",
        "numeral",
        "symbol",
        "hieroglyph",
        "lone_modifier",
        "broken"
      ]
    ),
    kinds: [
      kinds.virama,
      kinds.sakot,
      kinds.standard,
      kinds.numberJoiner,
      kinds.numeral,
      kinds.symbol,
      kinds.hieroglyph,
      kinds.none,
      kinds.broken
    ],
    other: kinds.none,
    broken: kinds.broken,
    includes
  }

/** Scripts whose letters also join, as those of Arabic do. */
const joiningScripts: ReadonlySet<string> = new Set([
  "Adlm",
  "Arab",
  "Chrs",
  "Rohg",
  "Mand",
  "Mani",
  "Mong",
  "Nkoo",
  "Ougr",
  "Phag",
  "Phlp",
  "Sogd",
  "Syrc"
])

const formTags = ["isol", "init", "medi", "fina"] as const
const isolated = 0
const initial = 1
const medial = 2
const final = 3

const planOf = perPlan(({ map, script }) => {
  const forms = Arr.map(formTags, (tag) => map.isGlobal(tag) ? 0 : map.onMask(tag))
  return {
    rphf: map.onMask("rphf"),
    joins: script !== undefined && joiningScripts.has(script),
    forms,
    anyForm: Arr.reduce(forms, 0, (all, mask) => all | mask)
  }
})

const startSyllables = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): boolean => {
  findSyllables(buffer, syllableRules())
  const { info } = buffer
  const { anyForm, joins, rphf } = planOf(plan, font)
  if (rphf !== 0) {
    forEachSyllable(buffer, (start, end) => {
      const limit = info[start]!.category === categories.R ? start + 1 : Math.min(start + 3, end)
      for (let i = start; i < limit; i++) info[i]!.mask |= rphf
    })
  }
  if (!joins && anyForm !== 0) joinSyllables(plan, font, buffer)
  return false
}

/** Gives syllables next to each other the forms that letters which join have. */
const joinSyllables = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): void => {
  const { anyForm, forms } = planOf(plan, font)
  const { info } = buffer
  const setForm = (start: number, end: number, form: number): void => {
    for (let i = start; i < end; i++) info[i]!.mask = (info[i]!.mask & ~anyForm) | forms[form]!
  }
  let lastStart = 0
  let last: number | undefined
  forEachSyllable(buffer, (start, end) => {
    const kind = kindOf(info[start]!)
    const first = info[start]!.category
    const base = first === categories.R || first === categories.CS ? start + 1 : start
    const standsAlone = kind === kinds.hieroglyph || kind === kinds.none || kind === kinds.symbol ||
      (base < end && info[base]!.category === categories.GB)
    if (standsAlone) {
      if (last !== undefined) buffer.unsafeToConcat(lastStart, end)
      last = undefined
    } else {
      const joins = last === final || last === isolated
      buffer.unsafeToConcat(lastStart, end)
      if (joins) {
        buffer.unsafeToBreak(lastStart, end)
        setForm(lastStart, start, last === final ? medial : initial)
      }
      last = joins ? final : isolated
      setForm(start, end, last)
    }
    for (let i = start; i < end; i++) if (info[i]!.category === categories.ZWNJ) last = undefined
    lastStart = start
  })
}

const clearSubstituted = (_: ShapePlan, __: ShapingFont, buffer: GlyphBuffer): boolean => {
  for (const glyph of buffer.info) glyph.props &= ~glyphBits.substituted
  return false
}

const recordReph = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): boolean => {
  const { rphf } = planOf(plan, font)
  if (rphf === 0) return false
  const { info } = buffer
  forEachSyllable(buffer, (start, end) => {
    for (let i = start; i < end && (info[i]!.mask & rphf) !== 0; i++) {
      if (info[i]!.isSubstituted) {
        info[i]!.category = categories.R
        break
      }
    }
  })
  return false
}

const recordPreBase = (_: ShapePlan, __: ShapingFont, buffer: GlyphBuffer): boolean => {
  const { info } = buffer
  forEachSyllable(buffer, (start, end) => {
    for (let i = start; i < end; i++) {
      if (info[i]!.isSubstituted) {
        info[i]!.category = categories.VPre
        break
      }
    }
  })
  return false
}

const isHalant = (glyph: Glyph): boolean =>
  (glyph.category === categories.H || glyph.category === categories.HVM || glyph.category === categories.IS) &&
  !glyph.isLigated

const isAfterBase = ({ category }: Glyph): boolean =>
  isWithin(category, categories.VPre, categories.MPre) ||
  isWithin(category, categories.VAbv, categories.VPst) ||
  isWithin(category, categories.VMAbv, categories.VMPst) ||
  isWithin(category, categories.FMAbv, categories.FMPst)

const reordered: ReadonlySet<number> = new Set([
  kinds.virama,
  kinds.sakot,
  kinds.standard,
  kinds.symbol,
  kinds.broken
])

const reorder = (_: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): boolean => {
  const inserted = insertDottedCircles(font, buffer, {
    broken: kinds.broken,
    category: categories.B,
    after: categories.R
  })
  const { info } = buffer
  forEachSyllable(buffer, (start, end) => {
    if (!reordered.has(kindOf(info[start]!))) return
    // A reph goes to the end of the letters
    if (info[start]!.category === categories.R && end - start > 1) {
      let to = start + 1
      while (to < end && !isAfterBase(info[to]!) && !isHalant(info[to]!)) to++
      to--
      buffer.mergeClusters(start, to + 1)
      buffer.move(start, to)
    }
    // Vowels that show before the letters go there, or after the last halant
    let to = start
    for (let i = start; i < end; i++) {
      const glyph = info[i]!
      if (isHalant(glyph)) to = i + 1
      else if (
        (glyph.category === categories.VPre || glyph.category === categories.VMPre) && glyph.component === 0 && to < i
      ) {
        buffer.mergeClusters(to, i + 1)
        buffer.move(i, to)
      }
    }
  })
  return inserted
}

const collect = (map: FeatureMapBuilder): void => {
  const own = flags.manualJoiner | flags.perSyllable
  map.pause(startSyllables)
  map.enable("locl", flags.perSyllable)
  map.enable("ccmp", flags.perSyllable)
  map.enable("nukt", flags.perSyllable)
  map.enable("akhn", own)
  map.pause(clearSubstituted)
  map.add("rphf", own)
  map.pause(recordReph)
  map.pause(clearSubstituted)
  map.enable("pref", own)
  map.pause(recordPreBase)
  for (const tag of ["rkrf", "abvf", "blwf", "half", "pstf", "vatu", "cjct"]) map.enable(tag, own)
  map.pause(reorder)
  map.pause(clearSyllables)
  for (const tag of formTags) map.add(tag)
  map.pause()
  for (const tag of ["abvs", "blws", "haln", "pres", "psts"]) map.enable(tag, flags.manualJoiner)
}

let read: ((code: number) => number) | undefined

export const universalShaper: Shaper = {
  normalization: "reconstructed",
  zeroMarks: "early",
  fallbackPosition: false,
  collect,
  preprocess: ({ script }, _, buffer) => separateVowels(script, buffer),
  putTogether: (_, first, second) => isMarkCategory(categoryOf(first)) ? undefined : putTogether(first, second),
  setMasks: (plan, font, buffer) => {
    if (planOf(plan, font).joins) setForms(plan, font, buffer)
    read ??= readCharacterRuns(universalRuns)
    for (const glyph of buffer.info) glyph.category = read(glyph.id)
  }
}
