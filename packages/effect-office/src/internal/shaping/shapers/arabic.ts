/**
 * Shapes Arabic and other scripts whose letters join.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Str from "effect/String"
import { readCharacterRuns } from "../../characterRuns.ts"
import { joiningRuns } from "../../joiningData.ts"
import { category, type Glyph, type GlyphBuffer, scratch } from "../buffer.ts"
import { categoryOf } from "../characters.ts"
import { featureFlags as flags, type FeatureMapBuilder } from "../featureMap.ts"
import type { ShapingFont } from "../font.ts"
import { isWithin } from "../numbers.ts"
import { perPlan, type ShapePlan, type Shaper } from "../shaper.ts"
import { fallbackForms } from "./arabicFallback.ts"

/** The features for the forms, in the order they apply. A form is its index here. */
const formTags = ["isol", "fina", "fin2", "fin3", "medi", "med2", "init"] as const
const isolated = 0
const final = 1
const final2 = 2
const final3 = 3
const medial = 4
const medial2 = 5
const initial = 6
const none = 7
// The parts of a mark that stretches over a word
const fixed = 8
const repeating = 9

type Step = readonly [before: number, own: number, next: number]
const start: Step = [none, none, 0]
const alone = (next: number, before = none): Step => [before, isolated, next]

// By state and how a letter joins: what the letter before it becomes, its own form and the next state
const states: ReadonlyArray<ReadonlyArray<Step>> = [
  // The letter before does not join
  [start, alone(2), alone(1), alone(2), alone(1), alone(6)],
  // The letter before only joins to the one before it
  [start, alone(2), alone(1), alone(2), [none, final2, 5], alone(6)],
  // The letter before stands alone and would join
  [start, alone(2), [initial, final, 1], [initial, final, 3], [initial, final, 4], [initial, final, 6]],
  // The letter before ends a group and would join
  [start, alone(2), [medial, final, 1], [medial, final, 3], [medial, final, 4], [medial, final, 6]],
  // The letter before is an Alaph at the end of a group
  [start, alone(2), alone(1, medial2), alone(2, medial2), [medial2, final2, 5], alone(6, medial2)],
  // The letter before is an Alaph that ended a word
  [start, alone(2), alone(1, isolated), alone(2, isolated), [isolated, final2, 5], alone(6, isolated)],
  // The letter before is a Dalath or Rish
  [start, alone(2), alone(1), alone(2), [none, final3, 5], alone(6)]
]

let joining: ((code: number) => number) | undefined
const right = 2
const transparent = 6
const joiningOf = (code: number, general: number): number => {
  joining ??= readCharacterRuns(joiningRuns)
  const own = joining(code)
  if (own !== 0) return own === 7 ? 0 : own
  return general === category.nonSpacingMark || general === category.enclosingMark || general === category.format
    ? transparent
    : 0
}

const joinLetters = (buffer: GlyphBuffer): void => {
  const { info, length } = buffer
  let last = -1
  let state = 0
  for (const code of buffer.before) {
    const kind = joiningOf(code, categoryOf(code))
    if (kind === transparent) continue
    state = states[state]![kind]![2]
    break
  }
  for (let i = 0; i < length; i++) {
    const glyph = info[i]!
    const kind = joiningOf(glyph.id, glyph.generalCategory)
    if (kind === transparent) {
      glyph.auxiliary = none
      continue
    }
    const [before, own, next] = states[state]![kind]!
    if (before !== none && last >= 0) {
      info[last]!.auxiliary = before
      buffer.safeToInsertTatweel(last, i + 1)
    } else if (last >= 0) {
      if (kind >= right || isWithin(state, 2, 5)) buffer.unsafeToConcat(last, i + 1)
    } else if (kind >= right) buffer.unsafeToConcatWritten(0, i + 1)
    glyph.auxiliary = own
    last = i
    state = next
  }
  for (const code of buffer.after) {
    const kind = joiningOf(code, categoryOf(code))
    if (kind === transparent) continue
    const [before] = states[state]![kind]!
    if (last >= 0) {
      if (before !== none) {
        info[last]!.auxiliary = before
        buffer.safeToInsertTatweel(last, length)
      } else if (isWithin(state, 2, 5)) buffer.unsafeToConcat(last, length)
    }
    break
  }
}

const planOf = perPlan(({ map, userMask }) => ({
  forms: [...Arr.map(formTags, (tag) => map.onMask(tag) & ~userMask), 0],
  hasStretching: map.onMask("stch") !== 0
}))

/** Turns on the features for the forms of the letters of a run. */
export const setForms = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): void => {
  joinLetters(buffer)
  if (plan.script === "Mong") {
    // A selector of a form takes the form of the letter before it
    for (let i = 1; i < buffer.length; i++) {
      const { id } = buffer.info[i]!
      if (isWithin(id, 0x180b, 0x180d) || id === 0x180f) {
        buffer.info[i]!.auxiliary = buffer.info[i - 1]!.auxiliary
      }
    }
  }
  const { forms } = planOf(plan, font)
  for (const glyph of buffer.info) glyph.mask |= forms[glyph.auxiliary]!
}

const collect = (map: FeatureMapBuilder): void => {
  const isArabic = map.script === "Arab"
  map.enable("stch")
  map.pause(recordStretching)
  map.enable("ccmp", flags.manualJoiner)
  map.enable("locl", flags.manualJoiner)
  map.pause()
  let useFallback = isArabic
  for (const tag of formTags) {
    const hasFallback = isArabic && !Str.endsWith("2")(tag) && !Str.endsWith("3")(tag)
    if (hasFallback && map.has(tag)) useFallback = false
    map.add(tag, flags.manualJoiner | (hasFallback ? flags.hasFallback : 0))
    map.pause()
  }
  map.pause()
  map.enable("rlig", flags.manualJoiner | flags.hasFallback)
  if (isArabic) map.pause(useFallback ? fallbackForms : undefined)
  map.enable("calt", flags.manualJoiner)
  // Fonts expect these in one step only if they have `rclt`
  if (!map.has("rclt")) map.pause()
  map.enable("liga", flags.manualJoiner)
  map.enable("clig", flags.manualJoiner)
  map.enable("mset", flags.manualJoiner)
}

// Marks that stretch over a word, as the Syriac abbreviation mark

const recordStretching = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): boolean => {
  if (!planOf(plan, font).hasStretching) return false
  for (const glyph of buffer.info) {
    if (!glyph.isMultiplied) continue
    glyph.auxiliary = glyph.component % 2 === 0 ? fixed : repeating
    buffer.scratch |= scratch.shaper
  }
  return false
}

const isStretching = (glyph: Glyph): boolean => glyph.auxiliary >= fixed

const isWordCategory = (own: number): boolean => {
  switch (own) {
    case category.unassigned:
    case category.privateUse:
    case category.modifierLetter:
    case category.otherLetter:
    case category.spacingMark:
    case category.enclosingMark:
    case category.nonSpacingMark:
    case category.decimalNumber:
    case category.letterNumber:
    case category.otherNumber:
    case category.currencySymbol:
    case category.modifierSymbol:
    case category.mathSymbol:
    case category.otherSymbol:
      return true
  }
  return false
}

const maxStretched = 256

const stretch = (_: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): void => {
  if ((buffer.scratch & scratch.shaper) === 0) return
  const rtl = buffer.direction === "rtl"
  if (!rtl) buffer.reverse()
  const { info } = buffer
  const sign = font.scale.xReal < 0 ? -1 : 1
  // Glyphs are written from the last to the first
  const written: Array<Glyph> = []
  for (let i = buffer.length; i > 0;) {
    if (!isStretching(info[i - 1]!)) {
      written.push(info[--i]!)
      continue
    }
    const end = i
    let widthFixed = 0
    let widthRepeating = 0
    let countRepeating = 0
    for (; i > 0 && isStretching(info[i - 1]!); i--) {
      const width = font.hAdvance(info[i - 1]!.id)
      if (info[i - 1]!.auxiliary === fixed) widthFixed += width
      else {
        widthRepeating += width
        countRepeating++
      }
    }
    const first = i
    let context = i
    let widthTotal = 0
    for (; context > 0; context--) {
      const glyph = info[context - 1]!
      if (isStretching(glyph) || !(glyph.isIgnorable || isWordCategory(glyph.generalCategory))) break
      widthTotal += glyph.xAdvance
    }

    let left = widthTotal - widthFixed
    let copies = 0
    let overlap = 0
    const remaining = left * sign
    const each = widthRepeating * sign
    if (remaining > each && each > 0) copies = Math.trunc(remaining / each) - 1
    const shortfall = remaining - each * (copies + 1)
    if (shortfall <= 0) left = -shortfall * sign
    if (shortfall > 0 && countRepeating > 0) {
      copies++
      const excess = (copies + 1) * each - remaining
      if (excess > 0) {
        overlap = Math.trunc(excess / (copies * countRepeating))
        left = 0
      }
    }
    const parts = end - first
    copies = Math.min(
      copies,
      countRepeating > 0 && parts < maxStretched ? Math.trunc((maxStretched - parts) / countRepeating) : 0
    )

    buffer.unsafeToBreak(context, end)
    let x = Math.trunc(left / 2) * (rtl ? 1 : -1)
    for (let k = end - 1; k >= first; k--) {
      const glyph = info[k]!
      const width = font.hAdvance(glyph.id)
      const times = glyph.auxiliary === repeating ? copies + 1 : 1
      for (let n = 0; n < times; n++) {
        if (rtl) x += (n > 0 ? overlap : 0) - width
        const copy = glyph.clone()
        copy.xAdvance = 0
        copy.xOffset = x
        written.push(copy)
        if (!rtl) x += width - (n > 0 ? overlap : 0)
      }
    }
  }
  if (written.length <= buffer.maxLength) {
    buffer.info = buffer.out = written
    buffer.length = written.length
    buffer.reverse()
  }
  if (!rtl) buffer.reverse()
}

// Marks that change a letter, which go right after it (UTR #53)
const modifiers: ReadonlySet<number> = new Set([
  0x654,
  0x655,
  0x658,
  0x6dc,
  0x6e3,
  0x6e7,
  0x6e8,
  0x8ca,
  0x8cb,
  0x8cd,
  0x8ce,
  0x8cf,
  0x8d3,
  0x8f3,
  0x10ef4,
  0x10ef6,
  0x10ef9
])

const reorderMarks = (_: ShapePlan, buffer: GlyphBuffer, first: number, end: number): void => {
  const { info } = buffer
  let start = first
  let i = start
  for (const order of [220, 230]) {
    while (i < end && info[i]!.combiningClass < order) i++
    if (i === end) break
    if (info[i]!.combiningClass > order) continue
    let j = i
    while (j < end && info[j]!.combiningClass === order && modifiers.has(info[j]!.id)) j++
    if (i === j) continue
    buffer.mergeClusters(start, j)
    const moved = info.slice(i, j)
    for (let k = i - 1; k >= start; k--) info[k + moved.length] = info[k]!
    for (const glyph of moved) {
      // Smaller than any Arabic mark, so that the row stays in order
      glyph.combiningClass = order === 220 ? 25 : 26
      info[start++] = glyph
    }
    i = j
  }
}

export const arabicShaper: Shaper = {
  normalization: "composed",
  zeroMarks: "late",
  fallbackPosition: true,
  collect,
  setMasks: setForms,
  reorderMarks,
  postprocess: stretch
}
