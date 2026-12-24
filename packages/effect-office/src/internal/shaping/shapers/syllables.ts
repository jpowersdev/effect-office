/**
 * What the shapers of scripts whose glyphs change places within a syllable have in common.
 *
 * @internal
 */
import { Glyph, type GlyphBuffer, maxSyllableLength, scratch } from "../buffer.ts"
import type { ShapingFont } from "../font.ts"
import type { Grammar } from "../grammar.ts"
import type { ShapePlan } from "../shaper.ts"

/** A syllable is numbered in the high bits of `Glyph.syllable`, with its kind in the low ones. */
export const kindOf = (glyph: Glyph): number => glyph.syllable & 0x0f

export interface SyllableRules {
  readonly grammar: Grammar
  /** The kind of syllable that each rule of the grammar makes. */
  readonly kinds: ReadonlyArray<number>
  /** The kind of a character that is not in any syllable. */
  readonly other: number
  /** The kind that lacks a letter to hold it together. */
  readonly broken: number
  /** The rule for a run of joiners, each of which stands alone but the last, which is read again. */
  readonly joiners?: number | undefined
  /** Which glyphs the grammar sees. The others go with the one before them. */
  readonly includes?: ((info: ReadonlyArray<Glyph>, index: number) => boolean) | undefined
}

export const forEachSyllable = (buffer: GlyphBuffer, each: (start: number, end: number) => void): void => {
  let start = 0
  let end = buffer.nextSyllable(0)
  while (start < buffer.length) {
    each(start, end)
    start = end
    end = buffer.nextSyllable(start)
  }
}

/** Finds the syllables of a run and numbers them. */
export const findSyllables = (buffer: GlyphBuffer, rules: SyllableRules): void => {
  const { info } = buffer
  const indexes: Array<number> = []
  const categories: Array<number> = []
  for (let i = 0; i < buffer.length; i++) {
    if (rules.includes?.(info, i) === false) continue
    indexes.push(i)
    categories.push(info[i]!.category)
  }
  indexes.push(buffer.length)
  let serial = 1
  const mark = (start: number, end: number, kind: number): void => {
    for (let i = indexes[start]!; i < indexes[end]!; i++) info[i]!.syllable = (serial << 4) | kind
    serial = serial === 15 ? 1 : serial + 1
  }
  for (let start = 0; start < categories.length;) {
    const { end, rule } = rules.grammar.next(categories, start)
    if (rule >= 0 && rule === rules.joiners) {
      for (; start < end - 1; start++) mark(start, start + 1, rules.other)
      continue
    }
    const kind = rules.kinds[rule] ?? rules.other
    if (kind === rules.broken) buffer.scratch |= scratch.brokenSyllable
    mark(start, end, kind)
    start = end
  }
  forEachSyllable(buffer, (start, end) => {
    cutSyllable(buffer, start, end)
    buffer.unsafeToBreak(start, end)
  })
}

/** Numbers the parts of a syllable that is too long to handle at once as syllables of their own. */
export const cutSyllable = (buffer: GlyphBuffer, start: number, end: number): void => {
  const { info, length } = buffer
  if (end - start < maxSyllableLength) return
  const { syllable } = info[start]!
  if (end === length || info[end]!.syllable !== syllable) return
  while (end < length && info[end]!.syllable === syllable) end++
  const before = start === 0 ? 0 : info[start - 1]!.syllable >> 4
  const serials: Array<number> = []
  for (let serial = 1; serials.length < 2; serial++) {
    if (serial !== before && serial !== syllable >> 4) serials.push(serial)
  }
  buffer.mergeClusters(start, end)
  for (let part = 0; end - start > maxSyllableLength; part ^= 1) {
    const own = (serials[part]! << 4) | (syllable & 0x0f)
    for (const stop = start + maxSyllableLength; start < stop; start++) info[start]!.syllable = own
  }
}

export interface DottedCircle {
  readonly broken: number
  readonly category: number
  readonly position?: number | undefined
  /** The category of a glyph that the circle goes after. */
  readonly after?: number | undefined
  /** Two categories in a row that the circle goes after. */
  readonly afterBoth?: readonly [number, number] | undefined
}

/** Gives syllables without a letter a circle to hold them. Answers whether it looked for any. */
export const insertDottedCircles = (font: ShapingFont, buffer: GlyphBuffer, options: DottedCircle): boolean => {
  if (buffer.flags.noDottedCircle || (buffer.scratch & scratch.brokenSyllable) === 0) return false
  const id = font.glyph(0x25cc)
  if (id === 0) return false
  const { after, afterBoth, broken, category, position = 0 } = options
  const { info, length } = buffer
  buffer.startWriting()
  let last = 0
  while (buffer.index < length && buffer.successful) {
    const { cluster, mask, syllable } = info[buffer.index]!
    if (syllable === last || (syllable & 0x0f) !== broken) {
      buffer.nextGlyph()
      continue
    }
    last = syllable
    const has = (index: number, own: number): boolean =>
      index < length && info[index]!.syllable === syllable && info[index]!.category === own
    while (after !== undefined && buffer.successful && has(buffer.index, after)) buffer.nextGlyph()
    if (afterBoth !== undefined && has(buffer.index, afterBoth[0]) && has(buffer.index + 1, afterBoth[1])) {
      buffer.nextGlyphs(2)
    }
    const circle = new Glyph(id, cluster)
    circle.mask = mask
    circle.syllable = syllable
    circle.category = category
    circle.auxiliary = position
    buffer.output(circle)
  }
  buffer.finishWriting()
  return true
}

export const clearSyllables = (_: ShapePlan, __: ShapingFont, buffer: GlyphBuffer): boolean => {
  for (const glyph of buffer.info) glyph.syllable = 0
  return false
}
