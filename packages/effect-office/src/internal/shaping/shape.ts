/**
 * Turns the characters of a run into the glyphs of a font, in the places they go. The steps
 * are those of HarfBuzz.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { positionKern, positionKerx, removeDeleted, substituteAat, track } from "./aat.ts"
import { useLookup } from "./applyLookup.ts"
import {
  category,
  clusterLevel,
  Glyph,
  glyphBits,
  type GlyphBuffer,
  glyphFlags,
  isBackward,
  isHorizontal,
  scratch
} from "./buffer.ts"
import { describe, isPictographic, mirrorOf, scriptDirection, setContinuation, verticalOf } from "./characters.ts"
import { fallbackSpaces, placeMarks, positionMarks } from "./fallback.ts"
import { positions, type Stage, substitutions } from "./featureMap.ts"
import type { ShapingFont } from "./font.ts"
import { LookupContext } from "./lookupContext.ts"
import { normalize } from "./normalize.ts"
import { isWithin } from "./numbers.ts"
import { planFor, valueInMask } from "./plan.ts"
import { followAttachments } from "./positioning.ts"
import { type FeatureSetting, isGlobal, type ShapePlan } from "./shaper.ts"

export interface ShapeOptions {
  readonly script: string | undefined
  readonly language: string | undefined
  readonly features: ReadonlyArray<FeatureSetting>
  /** The size of the text in points, for tracking. */
  readonly pointSize: number | undefined
}

/** Shapes the characters of a buffer in place. */
export const shape = (font: ShapingFont, buffer: GlyphBuffer, options: ShapeOptions): void => {
  if (buffer.length === 0) return
  const { features, language, script } = options
  const plan = planFor(font, { direction: buffer.direction, script, language, features })
  const target = buffer.direction
  buffer.start()

  describeAll(buffer, plan.map.globalMask)
  insertDottedCircle(font, buffer)
  if ((buffer.scratch & scratch.continuations) !== 0) {
    for (let start = 0; start < buffer.length;) {
      const end = buffer.groupEnd(start, inGrapheme)
      buffer.mergeGraphemes(start, end)
      start = end
    }
  }
  ensureNativeDirection(buffer, script)
  plan.shaper.preprocess?.(plan, font, buffer)

  const aligned = buffer.direction === target
  if (isBackward(target)) mirror(plan, font, buffer)
  if (!isHorizontal(target) && !plan.hasVertical) turnUpright(font, buffer)
  normalize(plan, font, buffer)
  setMasks(plan, font, buffer, features, aligned)
  if (plan.fallbackMarks) placeMarks(buffer)

  startSubstitution(plan, font, buffer)
  if (plan.applyMorx) {
    substituteAat(plan, font, buffer, features)
    if (plan.applyGpos) {
      buffer.updateDigest()
      removeDeleted(buffer)
    }
  } else applyStages(plan, font, buffer, false)

  positionDefault(font, buffer)
  position(plan, font, buffer, options.pointSize)
  if (isBackward(buffer.direction)) buffer.reverse()

  if (plan.applyMorx && !plan.applyGpos) removeDeleted(buffer)
  showSelectors(buffer)
  hideIgnorables(font, buffer)
  plan.shaper.postprocess?.(plan, font, buffer)
  propagateFlags(buffer)
  buffer.direction = target
}

const inGrapheme = (_: Glyph, right: Glyph): boolean => right.isContinuation
const isRegional = (code: number): boolean => isWithin(code, 0x1f1e6, 0x1f1ff)

const describeAll = (buffer: GlyphBuffer, mask: number): void => {
  const { info, length } = buffer
  for (let i = 0; i < length; i++) {
    const glyph = info[i]!
    const code = glyph.id
    glyph.mask = mask
    describe(buffer, glyph)
    if (code < 0x80) continue
    switch (glyph.generalCategory) {
      case category.lowercaseLetter:
      case category.uppercaseLetter:
      case category.titlecaseLetter:
      case category.otherLetter:
      case category.spaceSeparator:
        continue
    }
    if (isWithin(code, 0x1f3fb, 0x1f3ff)) setContinuation(buffer, glyph)
    else if (isRegional(code)) {
      const before = i === 0 ? undefined : info[i - 1]!
      if (before !== undefined && isRegional(before.id) && !before.isContinuation) setContinuation(buffer, glyph)
    } else if (glyph.isJoiner) {
      setContinuation(buffer, glyph)
      const next = i + 1 < length ? info[i + 1]! : undefined
      if (next !== undefined && isPictographic(next.id)) {
        next.mask = mask
        describe(buffer, next)
        setContinuation(buffer, next)
        i++
      }
    } else if (code === 0xff9e || code === 0xff9f || isWithin(code, 0xe0020, 0xe007f)) {
      setContinuation(buffer, glyph)
    } else if (code === 0x2044) buffer.scratch |= scratch.fractionSlash
  }
}

/** Gives a mark at the start of a paragraph something to sit on. */
const insertDottedCircle = (font: ShapingFont, buffer: GlyphBuffer): void => {
  const { flags, info } = buffer
  if (flags.noDottedCircle || !flags.beginningOfText || buffer.before.length > 0) return
  const first = info[0]!
  if (!first.isUnicodeMark || !font.hasGlyph(0x25cc)) return
  const circle = new Glyph(0x25cc, first.cluster)
  circle.mask = first.mask
  describe(buffer, circle)
  buffer.startWriting()
  buffer.output(circle)
  buffer.finishWriting()
}

/** Turns the run to the direction that the rules of its script are written for. */
const ensureNativeDirection = (buffer: GlyphBuffer, script: string | undefined): void => {
  const { direction } = buffer
  let native = scriptDirection(script)
  if (native === "rtl" && direction === "ltr") {
    let isNumber = false
    let isLetter = false
    for (const glyph of buffer.info) {
      const own = glyph.generalCategory
      if (own === category.decimalNumber || isRegional(glyph.id)) isNumber = true
      else if (isWithin(own, category.lowercaseLetter, category.uppercaseLetter)) {
        isLetter = true
        break
      }
    }
    if (isNumber && !isLetter) native = "ltr"
  }
  if (isHorizontal(direction) ? native !== undefined && direction !== native : direction !== "ttb") {
    buffer.reverseGroups(inGrapheme, buffer.level === clusterLevel.monotoneCharacters)
    buffer.direction = direction === "ltr" ? "rtl" : direction === "rtl" ? "ltr" : "ttb"
  }
}

const mirror = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): void => {
  for (const glyph of buffer.info) {
    const other = mirrorOf(glyph.id)
    if (other !== glyph.id && font.hasGlyph(other)) glyph.id = other
    else glyph.mask |= plan.mirrorMask
  }
}

const turnUpright = (font: ShapingFont, buffer: GlyphBuffer): void => {
  for (const glyph of buffer.info) {
    const other = verticalOf(glyph.id)
    if (other !== undefined && font.hasGlyph(other)) glyph.id = other
  }
}

// Masks

const setMasks = (
  plan: ShapePlan,
  font: ShapingFont,
  buffer: GlyphBuffer,
  features: ReadonlyArray<FeatureSetting>,
  aligned: boolean
): void => {
  if (plan.hasFractions && (buffer.scratch & scratch.fractionSlash) !== 0) markFractions(plan, buffer, aligned)
  plan.shaper.setMasks?.(plan, font, buffer)
  for (let i = 0; i < features.length; i++) {
    const feature = features[i]!
    const { tag } = feature
    if (isGlobal(feature) || plan.map.isGlobal(tag)) continue
    // One for the whole run that comes later wins
    if (Arr.some(features, (other, k) => k > i && other.tag === tag && isGlobal(other))) continue
    buffer.setMasks(
      valueInMask(feature) << plan.map.shiftOf(tag),
      plan.map.maskOf(tag),
      feature.start ?? 0,
      feature.end ?? Infinity
    )
  }
}

const maxFractionDigits = 126

const markFractions = (plan: ShapePlan, buffer: GlyphBuffer, aligned: boolean): void => {
  const { denominatorMask, fractionMask, numeratorMask } = plan
  const backward = isBackward(buffer.direction)
  const before = fractionMask | (backward ? denominatorMask : numeratorMask)
  const after = fractionMask | (backward ? numeratorMask : denominatorMask)
  const { info, length } = buffer
  const isDigit = (index: number): boolean => info[index]!.generalCategory === category.decimalNumber
  for (let i = 0; i < length; i++) {
    if (info[i]!.id !== 0x2044) continue
    let start = i
    while (start > 0 && i - start < maxFractionDigits && isDigit(start - 1)) start--
    let end = i + 1
    while (end < length && end - i - 1 < maxFractionDigits && isDigit(end)) end++
    if (aligned) buffer.unsafeToConcat(start, Math.min(end + 1, length))
    else buffer.unsafeToConcat(Math.max(start - 1, 0), end)
    if (start === i || end === i + 1) continue
    buffer.unsafeToBreak(start, end)
    for (let k = start; k < i; k++) info[k]!.mask |= before
    info[i]!.mask |= fractionMask
    for (let k = i + 1; k < end; k++) info[k]!.mask |= after
    i = end - 1
  }
}

// Substitution

/** Turns characters into glyphs, with what the font says of them. */
const startSubstitution = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): void => {
  const { definitions } = font
  const { digest } = buffer
  digest.clear()
  for (const glyph of buffer.info) {
    glyph.id = glyph.nominal
    glyph.ligature = 0
    glyph.syllable = 0
    digest.add(glyph.id)
    glyph.props = !plan.fallbackClasses
      ? definitions.props(glyph.id)
      : glyph.generalCategory !== category.nonSpacingMark || glyph.isIgnorable
      ? glyphBits.base
      : glyphBits.mark
  }
}

const applyStages = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer, positioning: boolean): void => {
  const table = positioning ? font.face.gpos : font.face.gsub
  const stages: ReadonlyArray<Stage> = plan.map.stages[positioning ? positions : substitutions]
  const index = plan.map.lookupIndex(positioning ? positions : substitutions)
  const context = table === undefined ? undefined : new LookupContext({
    buffer,
    definitions: font.definitions,
    scale: font.scale,
    positioning,
    featureStarts: plan.map.starts,
    lookupAt: table.lookup,
    index
  })
  index.changed = true
  for (const { lookups, pause } of stages) {
    if (context !== undefined) for (const use of lookups) useLookup(context, use)
    if (pause === undefined) continue
    if (pause(plan, font, buffer)) buffer.updateDigest()
    index.changed = true
  }
}

// Positioning

const positionDefault = (font: ShapingFont, buffer: GlyphBuffer): void => {
  if (isHorizontal(buffer.direction)) { for (const glyph of buffer.info) glyph.xAdvance = font.hAdvance(glyph.id) }
  else {
    for (const glyph of buffer.info) {
      glyph.yAdvance = font.vAdvance(glyph.id)
      const [x, y] = font.vOrigin(glyph.id)
      glyph.xOffset -= x
      glyph.yOffset -= y
    }
  }
  if ((buffer.scratch & scratch.spaceFallback) !== 0) fallbackSpaces(font, buffer)
}

const zeroMarks = (buffer: GlyphBuffer, adjust: boolean): void => {
  for (const glyph of buffer.info) {
    if (!glyph.isMark) continue
    if (adjust) {
      glyph.xOffset -= glyph.xAdvance
      glyph.yOffset -= glyph.yAdvance
    }
    glyph.xAdvance = 0
    glyph.yAdvance = 0
  }
}

const position = (
  plan: ShapePlan,
  font: ShapingFont,
  buffer: GlyphBuffer,
  pointSize: number | undefined
): void => {
  const adjust = plan.adjustZeroedMarks && !isBackward(buffer.direction)
  const when = plan.zeroMarks ? plan.shaper.zeroMarks : "never"
  if (when === "early") zeroMarks(buffer, adjust)
  if (plan.applyGpos) applyStages(plan, font, buffer, true)
  if (plan.applyKerx) positionKerx(plan, font, buffer)
  if (plan.applyKern) positionKern(plan, font, buffer)
  if (plan.applyTrak) track(font, buffer, pointSize)
  if (when === "late") zeroMarks(buffer, adjust)
  zeroIgnorables(buffer)
  followAttachments(buffer)
  if (plan.fallbackMarks) positionMarks(plan, font, buffer, adjust)
}

// What does not show

const zeroIgnorables = (buffer: GlyphBuffer): void => {
  const { flags } = buffer
  if ((buffer.scratch & scratch.ignorables) === 0 || flags.preserveIgnorables || flags.removeIgnorables) return
  const horizontal = isHorizontal(buffer.direction)
  for (const glyph of buffer.info) {
    if (!glyph.isIgnorable) continue
    glyph.xAdvance = 0
    glyph.yAdvance = 0
    if (horizontal) glyph.xOffset = 0
    else glyph.yOffset = 0
  }
}

const showSelectors = (buffer: GlyphBuffer): void => {
  const { notFoundSelector } = buffer
  if (notFoundSelector === undefined || (buffer.scratch & scratch.selectorFallback) === 0) return
  for (const glyph of buffer.info) {
    if (!glyph.isVariationSelector) continue
    glyph.id = notFoundSelector
    glyph.xAdvance =
      glyph.yAdvance =
      glyph.xOffset =
      glyph.yOffset =
        0
    glyph.setVariationSelector(false)
  }
}

const isIgnorable = (glyph: Glyph): boolean => glyph.isIgnorable

const hideIgnorables = (font: ShapingFont, buffer: GlyphBuffer): void => {
  const { flags } = buffer
  if ((buffer.scratch & scratch.ignorables) === 0 || flags.preserveIgnorables) return
  const invisible = flags.removeIgnorables ? undefined : buffer.invisible ?? (font.glyph(0x20) || undefined)
  if (invisible === undefined) return buffer.deleteGlyphs(isIgnorable)
  for (const glyph of buffer.info) if (glyph.isIgnorable) glyph.id = invisible
}

const { safeToInsertTatweel, unsafeToBreak, unsafeToConcat } = glyphFlags

/** Gives all glyphs of a cluster the same flags. */
const propagateFlags = (buffer: GlyphBuffer): void => {
  const { flags, info, length } = buffer
  const kept = flags.unsafeToConcat ? glyphFlags.all : glyphFlags.all & ~unsafeToConcat
  for (let start = 0; start < length;) {
    const { cluster } = info[start]!
    let mask = 0
    let end = start
    for (; end < length && info[end]!.cluster === cluster; end++) mask |= info[end]!.mask
    if (flags.safeToInsertTatweel) {
      if ((mask & unsafeToBreak) !== 0) mask &= ~safeToInsertTatweel
      if ((mask & safeToInsertTatweel) !== 0) mask |= unsafeToBreak | unsafeToConcat
    }
    mask &= kept
    for (; start < end; start++) info[start]!.mask = mask
  }
}
