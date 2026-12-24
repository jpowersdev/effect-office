/**
 * Takes characters apart and puts them together so that the font can show them, sorts marks,
 * and finds the glyph of each character.
 *
 * @internal
 */
import { type Glyph, type GlyphBuffer, scratch, unicodeBits } from "./buffer.ts"
import * as Characters from "./characters.ts"
import { describe, isVariationSelector, spaceKindOf } from "./characters.ts"
import type { ShapingFont } from "./font.ts"
import type { ShapePlan } from "./shaper.ts"

const maxMarks = 32
const isAfter = (left: Glyph, right: Glyph): boolean => left.combiningClass > right.combiningClass

export const normalize = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): void => {
  if (buffer.length === 0) return
  const { shaper } = plan
  const mode = shaper.normalization
  const apart = shaper.takeApart
  const together = shaper.putTogether
  const takeApart = apart === undefined ? Characters.takeApart : (code: number) => apart(plan, font, code)
  const putTogether = together === undefined
    ? Characters.putTogether
    : (first: number, second: number) => together(plan, first, second)
  const notFound = buffer.notFound ?? 0

  const current = (): Glyph => buffer.info[buffer.index]!
  const next = (nominal: number): void => {
    current().nominal = nominal
    buffer.nextGlyph()
  }
  const nextAsIs = (): void => next(font.glyph(current().id) || notFound)
  const write = (code: number, nominal: number): void => {
    current().nominal = nominal
    buffer.outputGlyph(code)
    if (buffer.successful) describe(buffer, buffer.out[buffer.outLength - 1]!)
  }
  /** Writes the parts of a character if the font has them all. Answers how many. */
  const writeParts = (code: number, shortest: boolean): number => {
    const parts = takeApart(code)
    if (parts === undefined) return 0
    const [first, second] = parts
    const own = font.glyph(first)
    const other = second === undefined ? 0 : font.glyph(second)
    if (second !== undefined && other === 0) return 0
    let count = own !== 0 && shortest ? 0 : writeParts(first, shortest)
    if (count === 0) {
      if (own === 0) return 0
      write(first, own)
      count = 1
    }
    if (second === undefined) return count
    write(second, other)
    return count + 1
  }
  const nextCharacter = (shortest: boolean): void => {
    const code = current().id
    const own = font.glyph(code)
    if (own !== 0 && shortest) return next(own)
    if (writeParts(code, shortest) > 0) return buffer.deleteGlyph()
    if (own !== 0) return next(own)
    if (current().isUnicodeSpace) {
      const kind = spaceKindOf(code)
      const space = font.glyph(0x20) || buffer.invisible
      if (kind !== 0 && space !== undefined) {
        current().spaceFallback = kind
        next(space)
        buffer.scratch |= scratch.spaceFallback
        return
      }
    }
    // A hyphen that does not break looks like one that does
    next((code === 0x2011 ? font.glyph(0x2010) : 0) || notFound)
  }
  const nextWithSelectors = (end: number): void => {
    while (buffer.index < end - 1 && buffer.successful) {
      const selector = buffer.info[buffer.index + 1]!.id
      if (!isVariationSelector(selector)) {
        nextAsIs()
        continue
      }
      const base = current()
      const variant = font.face.characters.variant(base.id, selector)
      if (variant !== 0) {
        base.nominal = variant
        buffer.replaceGlyphs(2, [base.id])
      } else {
        nextAsIs()
        buffer.scratch |= scratch.selectorFallback
        current().setVariationSelector(true)
        if (buffer.notFoundSelector !== undefined) current().unicode &= ~unicodeBits.ignorable
        nextAsIs()
      }
      while (buffer.index < end && buffer.successful && isVariationSelector(current().id)) nextAsIs()
    }
    if (buffer.index < end && buffer.successful) nextAsIs()
  }
  const nextCluster = (end: number, shortest: boolean): void => {
    for (let i = buffer.index; i < end; i++) if (isVariationSelector(buffer.info[i]!.id)) return nextWithSelectors(end)
    while (buffer.index < end && buffer.successful) nextCharacter(shortest)
  }

  const always = mode === "none"
  const might = always || mode === "composed"
  let simple = true
  const count = buffer.length
  buffer.startWriting()
  while (buffer.successful) {
    let end = buffer.index + 1
    while (end < count && !buffer.info[end]!.isUnicodeMark) end++
    // Leaves the character that the marks belong to
    if (end < count) end--
    while (buffer.index < end && buffer.successful) nextCharacter(might)
    if (buffer.index === count || !buffer.successful) break
    simple = false
    end = buffer.index + 1
    while (end < count && buffer.info[end]!.isUnicodeMark) end++
    nextCluster(end, always)
    if (buffer.index >= count) break
  }
  if (buffer.successful && buffer.outLength !== count) simple = false
  buffer.finishWriting()

  if (!simple) sortMarks(plan, buffer)
  if ((buffer.scratch & scratch.graphemeJoiner) !== 0) showJoiners(buffer)

  if (simple || !buffer.successful || mode === "none" || mode === "decomposed") return
  let starter = 0
  buffer.startWriting()
  buffer.nextGlyph()
  while (buffer.index < buffer.length && buffer.successful) {
    const glyph = current()
    const { out, outLength } = buffer
    if (
      glyph.isUnicodeMark &&
      (starter === outLength - 1 || out[outLength - 1]!.combiningClass < glyph.combiningClass)
    ) {
      const whole = putTogether(out[starter]!.id, glyph.id)
      const nominal = whole === undefined ? 0 : font.glyph(whole)
      if (whole !== undefined && nominal !== 0) {
        buffer.nextGlyph()
        if (!buffer.successful) return
        buffer.mergeOutClusters(starter, buffer.outLength)
        buffer.outLength--
        const own = buffer.out[starter]!
        own.id = whole
        own.nominal = nominal
        describe(buffer, own)
        continue
      }
    }
    buffer.nextGlyph()
    if (buffer.successful && buffer.out[buffer.outLength - 1]!.combiningClass === 0) starter = buffer.outLength - 1
  }
  buffer.finishWriting()
}

const sortMarks = (plan: ShapePlan, buffer: GlyphBuffer): void => {
  const { info, length } = buffer
  for (let i = 0; i < length; i++) {
    if (info[i]!.combiningClass === 0) continue
    let end = i + 1
    while (end < length && info[end]!.combiningClass !== 0) end++
    if (end - i <= maxMarks) {
      buffer.sort(i, end, isAfter)
      plan.shaper.reorderMarks?.(plan, buffer, i, end)
    }
    i = end
  }
}

/** A grapheme joiner that kept no marks from being sorted may be passed over as others are. */
const showJoiners = (buffer: GlyphBuffer): void => {
  const { info, length } = buffer
  for (let i = 1; i + 1 < length; i++) {
    if (info[i]!.id !== 0x34f) continue
    const after = info[i + 1]!.combiningClass
    if (after === 0 || info[i - 1]!.combiningClass <= after) info[i]!.unicode &= ~unicodeBits.hidden
  }
}
