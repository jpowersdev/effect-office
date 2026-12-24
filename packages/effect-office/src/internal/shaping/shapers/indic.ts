/**
 * Shapes the scripts of India that OpenType has rules of their own for: Devanagari, Bengali,
 * Gurmukhi, Gujarati, Oriya, Tamil, Telugu, Kannada and Malayalam.
 *
 * Glyphs are reordered twice: into the order that the rules of fonts are written for before they
 * apply, and to where what became of them shows after.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { wouldReplace } from "../applyLookup.ts"
import { category, type Glyph, glyphBits, type GlyphBuffer, isMarkCategory } from "../buffer.ts"
import { categoryOf, putTogether, takeApart } from "../characters.ts"
import { featureFlags as flags, type FeatureMapBuilder, substitutions } from "../featureMap.ts"
import type { ShapingFont } from "../font.ts"
import { Grammar } from "../grammar.ts"
import { isWithin } from "../numbers.ts"
import { perPlan, type ShapePlan, type Shaper } from "../shaper.ts"
import { separateVowels } from "../vowels.ts"
import { categories, indicCategoryOf, isAmong, isConsonant, isOneOf, places, setOf } from "./indicCategories.ts"
import {
  clearSyllables,
  cutSyllable,
  findSyllables,
  forEachSyllable,
  insertDottedCircles,
  kindOf,
  type SyllableRules
} from "./syllables.ts"

const kinds = { consonant: 0, vowel: 1, standalone: 2, symbol: 3, broken: 4, other: 5 } as const

let rules: SyllableRules | undefined
const syllableRules = (): SyllableRules =>
  rules ??= {
    grammar: new Grammar(
      categories,
      `
      c = C | Ra
      n = (ZWNJ? RS)? (N N?)?
      z = ZWJ | ZWNJ
      reph = Ra H | Repha
      sm = SM | SMPst
      cn = c ZWJ? n?
      matra_group = z* (M | sm? MPst) N? H?
      syllable_tail = (z? sm sm? ZWNJ?)? A*
      halant_group = z? H (ZWJ N?)?
      halant_or_matra_group = halant_group | H ZWNJ | matra_group*
      complex_syllable_tail = (halant_group cn)* CM? halant_or_matra_group syllable_tail
      consonant_syllable = (Repha | CS)? cn complex_syllable_tail
      vowel_syllable = reph? V n? (ZWJ | complex_syllable_tail)
      standalone_cluster = ((Repha | CS)? PLACEHOLDER | reph? DOTTEDCIRCLE) n? complex_syllable_tail
      symbol_cluster = Symbol N? syllable_tail
      lone_sign = SMPst
      broken_cluster = reph? n? complex_syllable_tail
      joiner_run = z z+
      `,
      [
        "consonant_syllable",
        "vowel_syllable",
        "standalone_cluster",
        "symbol_cluster",
        "lone_sign",
        "broken_cluster",
        "joiner_run"
      ]
    ),
    kinds: [kinds.consonant, kinds.vowel, kinds.standalone, kinds.symbol, kinds.other, kinds.broken],
    other: kinds.other,
    broken: kinds.broken,
    joiners: 6
  }

interface ScriptRules {
  readonly virama: number
  /** Where a Ra that became a reph goes. */
  readonly reph: number
  /** Whether it takes a joiner to make one, or it is a character of its own. */
  readonly rephMode?: "explicit" | "character" | undefined
  /** Whether forms below the base are only for the letters after it. */
  readonly belowAfterBase?: true | undefined
}

const scripts: Readonly<Record<string, ScriptRules>> = {
  Deva: { virama: 0x94d, reph: places.beforePost },
  Beng: { virama: 0x9cd, reph: places.afterSub },
  Guru: { virama: 0xa4d, reph: places.beforeSub },
  Gujr: { virama: 0xacd, reph: places.beforePost },
  Orya: { virama: 0xb4d, reph: places.afterMain },
  Taml: { virama: 0xbcd, reph: places.afterPost },
  Telu: { virama: 0xc4d, reph: places.afterPost, rephMode: "explicit", belowAfterBase: true },
  Knda: { virama: 0xccd, reph: places.afterPost, belowAfterBase: true },
  Mlym: { virama: 0xd4d, reph: places.afterMain, rephMode: "character" }
}

const planOf = perPlan((plan, font) => {
  const { map, script } = plan
  const own = scripts[script ?? ""] ?? { virama: 0, reph: places.beforePost }
  // Fonts for the first version of the rules of a script have the halant after the letter
  const isOld = map.scripts[substitutions]?.tag[3] !== "2"
  const alone = !isOld && script !== "Mlym"
  const replaces = (tag: string) => {
    const stage = map.stageOf(substitutions, tag)
    const lookups = stage === undefined ? [] : map.stages[substitutions][stage]!.lookups
    return (...glyphs: ReadonlyArray<number>): boolean =>
      Arr.some(lookups, ({ index }) => wouldReplace(font.face.gsub?.lookup(index), glyphs, alone))
  }
  const below = [replaces("blwf"), replaces("vatu")]
  const after = [replaces("pstf"), replaces("pref")]
  const virama = own.virama === 0 ? 0 : font.glyph(own.virama)
  const known = new Map<number, number>()
  return {
    ...own,
    virama,
    isOld,
    rephForms: replaces("rphf"),
    preBaseForms: replaces("pref"),
    rphf: map.onMask("rphf"),
    pref: map.onMask("pref"),
    blwf: map.onMask("blwf"),
    abvf: map.onMask("abvf"),
    half: map.onMask("half"),
    pstf: map.onMask("pstf"),
    init: map.onMask("init"),
    /** Where the font has a letter go when it joins the one before it. */
    placeOf: (letter: number): number => {
      const found = known.get(letter)
      if (found !== undefined) return found
      const isIn = (forms: typeof below): boolean =>
        Arr.some(forms, (replaces) => replaces(virama, letter) || replaces(letter, virama))
      const place = isIn(below) ? places.below : isIn(after) ? places.post : places.base
      known.set(letter, place)
      return place
    }
  }
})
type IndicPlan = ReturnType<typeof planOf>

const joiners = setOf(categories.ZWJ, categories.ZWNJ)
const matras = setOf(categories.M, categories.MPst)
const matrasOrHalant = matras | setOf(categories.H)
/** What goes wherever the glyph before it goes. */
const followers = joiners | setOf(categories.N, categories.RS, categories.CM, categories.H)

const isJoiner = (glyph: Glyph): boolean => isOneOf(glyph, joiners)
const isHalant = (glyph: Glyph): boolean => isOneOf(glyph, setOf(categories.H))

// Before the rules of the font apply

const reorderFirst = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): boolean => {
  const own = planOf(plan, font)
  if (own.virama !== 0) {
    for (const glyph of buffer.info) if (glyph.auxiliary === places.base) glyph.auxiliary = own.placeOf(glyph.id)
  }
  const inserted = insertDottedCircles(font, buffer, {
    broken: kinds.broken,
    category: categories.DOTTEDCIRCLE,
    position: places.end,
    after: categories.Repha,
    afterBoth: [categories.Ra, categories.H]
  })
  forEachSyllable(buffer, (start, end) => {
    cutSyllable(buffer, start, end)
    const kind = kindOf(buffer.info[start]!)
    if (kind !== kinds.symbol && kind !== kinds.other) prepareSyllable(plan, own, buffer, start, end)
  })
  return inserted
}

/**
 * Finds the letter that the others gather around: the last one that does not go below or after
 * another. A Ra at the start that becomes a reph is not it, unless there is no other.
 */
const findBase = (
  plan: IndicPlan,
  { info }: GlyphBuffer,
  start: number,
  end: number
): { readonly base: number; readonly hasReph: boolean } => {
  const { rephForms, rephMode, rphf } = plan
  let base = end
  let limit = start
  let hasReph = false
  const isExplicit = rephMode === "explicit"
  if (
    rphf !== 0 && start + 3 <= end && rephMode !== "character" &&
    (isExplicit ? info[start + 2]!.category === categories.ZWJ : !isJoiner(info[start + 2]!))
  ) {
    const [ra, halant, joiner] = [info[start]!.id, info[start + 1]!.id, info[start + 2]!.id]
    hasReph = rephForms(ra, halant) || (isExplicit && rephForms(ra, halant, joiner))
    if (hasReph) limit += 2
  } else if (rephMode === "character" && info[start]!.category === categories.Repha) {
    hasReph = true
    limit++
  }
  if (hasReph) {
    while (limit < end && isJoiner(info[limit]!)) limit++
    base = start
  }

  let seenBelow = false
  let i = end
  do {
    const glyph = info[--i]!
    if (isConsonant(glyph)) {
      base = i
      if (glyph.auxiliary !== places.below && (glyph.auxiliary !== places.post || seenBelow)) break
      if (glyph.auxiliary === places.below) seenBelow = true
    } else if (start < i && glyph.category === categories.ZWJ && info[i - 1]!.category === categories.H) {
      // A joiner after a halant asks for the letter before it to keep its half form
      break
    }
  } while (i > limit)
  return { base, hasReph: hasReph && !(base === start && limit - base <= 2) }
}

/** Says where the glyphs that have no place of their own go. */
const placeFollowers = ({ info }: GlyphBuffer, start: number, base: number, end: number): void => {
  let last: number = places.start
  for (let i = start; i < end; i++) {
    const glyph = info[i]!
    if (isAmong(glyph.category, followers)) {
      glyph.auxiliary = last
      if (glyph.category === categories.H && last === places.preMatra) {
        // A halant after a vowel that moves away stays behind
        for (let j = i; j > start; j--) {
          const before = info[j - 1]!.auxiliary
          if (before !== places.preMatra) {
            glyph.auxiliary = before
            break
          }
        }
      }
    } else if (glyph.auxiliary !== places.sign) {
      if (glyph.category === categories.MPst && i > start && info[i - 1]!.category === categories.SM) {
        info[i - 1]!.auxiliary = glyph.auxiliary
      }
      last = glyph.auxiliary
    }
  }
  // What is between letters after the base goes with the later one
  let before = base
  for (let i = base + 1; i < end; i++) {
    const glyph = info[i]!
    if (isConsonant(glyph)) {
      for (let j = before + 1; j < i; j++) {
        if (info[j]!.auxiliary < places.sign) info[j]!.auxiliary = glyph.auxiliary
      }
      before = i
    } else if (isAmong(glyph.category, matras)) before = i
  }
}

/** Puts the glyphs of a syllable in the order of their places, and answers where its base is now. */
const sortSyllable = (buffer: GlyphBuffer, start: number, end: number, isOld: boolean): number => {
  const { info } = buffer
  const glyphs = info.slice(start, end)
  const placeAt = (index: number): number => glyphs[index]!.auxiliary
  // The index that the glyph at each place had
  const order: Array<number> = []
  for (let i = 0; i < glyphs.length; i++) {
    let to = i
    for (; to > 0 && placeAt(order[to - 1]!) > placeAt(i); to--) order[to] = order[to - 1]!
    order[to] = i
  }
  let base = end
  let first = end
  let last = end
  for (let i = start; i < end; i++) {
    const place = placeAt(order[i - start]!)
    if (place === places.base) {
      base = i
      break
    }
    if (place !== places.preMatra) continue
    if (first === end) first = i
    last = i
  }
  if (first < last) {
    // Vowels before the letters are written from the outside in, each with what belongs to it
    const vowels = order.slice(first - start, last + 1 - start).reverse()
    let group = 0
    for (let i = 0; i < vowels.length; i++) {
      if (!isAmong(glyphs[vowels[i]!]!.category, matras)) continue
      vowels.splice(group, i + 1 - group, ...vowels.slice(group, i + 1).reverse())
      group = i + 1
    }
    order.splice(first - start, vowels.length, ...vowels)
  }
  for (let i = start; i < end; i++) info[i] = glyphs[order[i - start]!]!

  if (isOld) buffer.mergeClusters(base, end)
  else {
    // Those that traded places, directly or through others, become one cluster
    for (let i = base; i < end; i++) {
      let least = i
      let most = i
      for (let j = start + order[i - start]!; j !== i;) {
        least = Math.min(least, j)
        most = Math.max(most, j)
        const next = start + order[j - start]!
        order[j - start] = j - start
        j = next
      }
      buffer.mergeClusters(Math.max(base, least), most + 1)
    }
  }
  return base
}

const prepareSyllable = (
  plan: ShapePlan,
  own: IndicPlan,
  buffer: GlyphBuffer,
  start: number,
  end: number
): void => {
  const { info } = buffer
  const { script } = plan
  const { isOld } = own
  if (
    script === "Knda" && start + 3 <= end && isOneOf(info[start]!, setOf(categories.Ra)) &&
    isHalant(info[start + 1]!) && isOneOf(info[start + 2]!, setOf(categories.ZWJ))
  ) {
    buffer.mergeClusters(start + 1, start + 3)
    buffer.move(start + 1, start + 2)
  }

  const found = findBase(own, buffer, start, end)
  let { base } = found
  for (let i = start; i < base; i++) info[i]!.auxiliary = Math.min(places.preBase, info[i]!.auxiliary)
  if (base < end) info[base]!.auxiliary = places.base
  if (found.hasReph) info[start]!.auxiliary = places.raToBecomeReph

  if (isOld) {
    // The first halant after the base goes after the last letter
    for (let i = base + 1; i < end; i++) {
      if (info[i]!.category !== categories.H) continue
      let j = end - 1
      while (j > i && !isConsonant(info[j]!) && !(script === "Knda" && info[j]!.category === categories.H)) j--
      if (j > i && info[j]!.category !== categories.H) buffer.move(i, j)
      break
    }
  }
  placeFollowers(buffer, start, base, end)
  base = sortSyllable(buffer, start, end, isOld)

  // Which glyphs each feature is for
  for (let i = start; i < end && info[i]!.auxiliary === places.raToBecomeReph; i++) info[i]!.mask |= own.rphf
  const before = own.half | (!isOld && own.belowAfterBase !== true ? own.blwf : 0)
  for (let i = start; i < base; i++) info[i]!.mask |= before
  for (let i = base + 1; i < end; i++) info[i]!.mask |= own.blwf | own.abvf | own.pstf
  if (isOld && script === "Deva") {
    // Old fonts for Devanagari have the form of a Ra below a letter for this
    for (let i = start; i + 1 < base; i++) {
      if (
        info[i]!.category === categories.Ra && info[i + 1]!.category === categories.H &&
        (i + 2 === base || info[i + 2]!.category !== categories.ZWJ)
      ) {
        info[i]!.mask |= own.blwf
        info[i + 1]!.mask |= own.blwf
      }
    }
  }
  if (own.pref !== 0) {
    for (let i = base + 1; i + 1 < end; i++) {
      if (!own.preBaseForms(info[i]!.id, info[i + 1]!.id)) continue
      info[i]!.mask |= own.pref
      info[i + 1]!.mask |= own.pref
      break
    }
  }
  // A non-joiner keeps the letters before it whole
  for (let i = start + 1; i < end; i++) {
    if (!isJoiner(info[i]!) || info[i]!.category !== categories.ZWNJ) continue
    let j = i
    do info[--j]!.mask &= ~own.half
    while (j > start && !isConsonant(info[j]!))
  }
}

// After the rules that make up the letters

const reorderLast = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): boolean => {
  if (buffer.length === 0) return false
  const own = planOf(plan, font)
  forEachSyllable(buffer, (start, end) => finishSyllable(plan, own, buffer, start, end))
  return false
}

const finishSyllable = (
  { script }: ShapePlan,
  own: IndicPlan,
  buffer: GlyphBuffer,
  start: number,
  end: number
): void => {
  const { info } = buffer
  const { init, pref, virama } = own
  if (virama !== 0) {
    // A halant that was made part of a ligature and came out of it again still is one
    for (let i = start; i < end; i++) {
      const glyph = info[i]!
      if (glyph.id === virama && glyph.isLigated && glyph.isMultiplied) {
        glyph.category = categories.H
        glyph.props &= ~(glyphBits.ligated | glyphBits.multiplied)
      }
    }
  }
  // These scripts have vowels before the letters go all the way to the front
  const isWide = script === "Mlym" || script === "Taml"

  let tryPreBase = pref !== 0
  let base = start
  while (base < end && info[base]!.auxiliary < places.base) base++
  if (base < end) {
    if (tryPreBase) {
      for (let i = base + 1; i < end; i++) {
        const glyph = info[i]!
        if ((glyph.mask & pref) === 0) continue
        if (!(glyph.isSubstituted && glyph.isWholeLigature)) {
          // It did not become a form that goes before the base, so it is the base
          base = i
          while (base < end && isHalant(info[base]!)) base++
          if (base < end) info[base]!.auxiliary = places.base
          tryPreBase = false
        }
        break
      }
    }
    if (base < end) {
      if (script === "Mlym") base = skipBelow(buffer, base, end)
      if (start < base && info[base]!.auxiliary > places.base) base--
    }
  }
  if (base === end && start < base && isOneOf(info[base - 1]!, setOf(categories.ZWJ))) base--
  if (base < end) {
    while (start < base && isOneOf(info[base]!, setOf(categories.N, categories.H))) base--
  }

  if (start + 1 < end && start < base) base = moveMatras(buffer, start, base, end, isWide)

  const first = info[start]!
  if (
    start + 1 < end && first.auxiliary === places.raToBecomeReph &&
    (first.category === categories.Repha) !== first.isWholeLigature
  ) {
    const to = rephPlace(buffer, own.reph, start, base, end)
    buffer.mergeClusters(start, to + 1)
    buffer.move(start, to)
    if (start < base && base <= to) base--
  }

  if (tryPreBase) {
    for (let i = base + 1; i < end; i++) {
      if ((info[i]!.mask & pref) === 0) continue
      if (info[i]!.isWholeLigature) {
        let to = base
        if (!isWide) { while (to > start && !isOneOf(info[to - 1]!, matrasOrHalant)) to-- }
        if (to > start && isHalant(info[to - 1]!) && to < end && isJoiner(info[to]!)) to++
        buffer.mergeClusters(to, i + 1)
        buffer.move(i, to)
      }
      break
    }
  }

  if (info[start]!.auxiliary === places.preMatra) {
    const before = start > 0
      ? info[start - 1]!.generalCategory
      : buffer.before.length > 0
      ? categoryOf(buffer.before[0]!)
      : category.spaceSeparator
    if (!isWithin(before, category.format, category.nonSpacingMark)) info[start]!.mask |= init
    else if (start > 0) buffer.unsafeToBreak(start - 1, start + 1)
  }
}

/** In Malayalam, letters that stayed below the base make the last of them the base. */
const skipBelow = ({ info }: GlyphBuffer, base: number, end: number): number => {
  for (let i = base + 1; i < end; i++) {
    while (i < end && isJoiner(info[i]!)) i++
    if (i === end || !isHalant(info[i]!)) break
    i++
    while (i < end && isJoiner(info[i]!)) i++
    if (i < end && isConsonant(info[i]!) && info[i]!.auxiliary === places.below) {
      base = i
      info[i]!.auxiliary = places.base
    }
  }
  return base
}

/** Moves vowels that show before the letters next to those that did not join. */
const moveMatras = (buffer: GlyphBuffer, start: number, base: number, end: number, isWide: boolean): number => {
  const { info } = buffer
  let to = base === end ? base - 2 : base - 1
  while (!isWide) {
    while (to > start && !isOneOf(info[to]!, matrasOrHalant)) to--
    if (!isHalant(info[to]!) || info[to]!.auxiliary === places.preMatra) to = start
    else if (to + 1 < end && info[to + 1]!.category === categories.ZWJ && to > start) {
      // A joiner keeps the letters around it apart, so that the vowel goes before both
      to--
      continue
    }
    break
  }
  if (start < to && info[to]!.auxiliary !== places.preMatra) {
    for (let i = to; i > start; i--) {
      const from = i - 1
      if (info[from]!.auxiliary !== places.preMatra) continue
      if (from < base && base <= to) base--
      buffer.move(from, to)
      buffer.mergeClusters(to, Math.min(end, base + 1))
      to--
    }
  } else {
    for (let i = start; i < base; i++) {
      if (info[i]!.auxiliary !== places.preMatra) continue
      buffer.mergeClusters(i, Math.min(end, base + 1))
      break
    }
  }
  return base
}

/** Finds where the reph at the start of a syllable shows. */
const rephPlace = ({ info }: GlyphBuffer, own: number, start: number, base: number, end: number): number => {
  // After the first halant that shows, and the joiner after it
  let halant = start + 1
  while (halant < base && !isHalant(info[halant]!)) halant++
  if (halant < base) return halant + 1 < base && isJoiner(info[halant + 1]!) ? halant + 1 : halant

  if ((own === places.afterMain || own === places.afterSub) && base < end) {
    const isBefore = (place: number): boolean =>
      own === places.afterMain
        ? place <= places.afterMain
        : place !== places.post && place !== places.afterPost && place !== places.sign
    let to = base
    while (to + 1 < end && isBefore(info[to + 1]!.auxiliary)) to++
    return to
  }

  let to = end - 1
  while (to > start && info[to]!.auxiliary === places.sign) to--
  if (isHalant(info[to]!)) {
    // Before a vowel that is followed by a halant
    for (let i = base + 1, last = to; i < last; i++) if (isAmong(info[i]!.category, matras)) to--
  }
  return to
}

const collect = (map: FeatureMapBuilder): void => {
  const own = flags.manualJoiners | flags.perSyllable
  map.pause((_, __, buffer) => {
    findSyllables(buffer, syllableRules())
    return false
  })
  map.enable("locl", flags.perSyllable)
  map.enable("ccmp", flags.perSyllable)
  map.pause(reorderFirst)
  // Each of these builds on what the ones before it made
  for (const tag of ["nukt", "akhn", "rphf", "rkrf", "pref", "blwf", "abvf", "half", "pstf", "vatu", "cjct"]) {
    const isForAll = tag === "nukt" || tag === "akhn" || tag === "rkrf" || tag === "vatu" || tag === "cjct"
    map.add(tag, isForAll ? own | flags.global : own)
    map.pause()
  }
  map.pause(reorderLast)
  map.add("init", own)
  for (const tag of ["pres", "abvs", "blws", "psts", "haln"]) map.enable(tag, own)
}

export const indicShaper: Shaper = {
  normalization: "reconstructed",
  zeroMarks: "never",
  fallbackPosition: false,
  collect,
  override: (map) => {
    map.add("half", 0, 0)
    map.disable("liga")
    map.pause(clearSyllables)
  },
  preprocess: ({ script }, _, buffer) => separateVowels(script, buffer),
  takeApart: (_, __, code) => {
    switch (code) {
      // Letters that fonts have whole, or that Uniscribe keeps so
      case 0x931:
      case 0x9dc:
      case 0x9dd:
      case 0xb94:
        return undefined
    }
    return takeApart(code)
  },
  putTogether: (_, first, second) => {
    if (isMarkCategory(categoryOf(first))) return undefined
    // Unicode does not put this one together, but fonts expect it
    return first === 0x9af && second === 0x9bc ? 0x9df : putTogether(first, second)
  },
  setMasks: (_, __, buffer) => {
    for (const glyph of buffer.info) {
      const own = indicCategoryOf(glyph.id)
      glyph.category = own & 0xff
      glyph.auxiliary = own >> 8
    }
  }
}
