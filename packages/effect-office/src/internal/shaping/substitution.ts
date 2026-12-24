/**
 * The lookups of `GSUB`, which replace glyphs with others.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { category, Digest, glyphBits, maxNesting } from "./buffer.ts"
import { coveragesAt, readChainedContext, readContext } from "./contextLookups.ts"
import { isGlyph, type LookupContext, type Subtable, type Values } from "./lookupContext.ts"
import { isWithin } from "./numbers.ts"
import { type Bytes, type Coverage, coverageFrom, fits, i16, u16, u24, u32, uint } from "./tables.ts"

export interface ReadSubtable {
  readonly coverage: Coverage | undefined
  readonly subtable: Subtable
}

const onlyOne = (coverage: Coverage | undefined) => (glyphs: ReadonlyArray<number>): boolean =>
  coverage !== undefined && glyphs.length === 1 && coverage.get(glyphs[0]!) >= 0

/** The place of the coverage table, which the wide formats give in 32 bits. */
const coverageOf = (bytes: Bytes, at: number, wide: boolean): Coverage | undefined =>
  coverageFrom(bytes, at, wide ? u32(bytes, at + 2) : u16(bytes, at + 2))

const glyphOf = (values: Values, index: number): number =>
  uint(values.bytes, values.at + index * values.width, values.width)

/** Every value of a list, such as the glyphs that a glyph is replaced with. */
const glyphsOf = (values: Values | undefined): ReadonlyArray<number> => {
  const glyphs: Array<number> = []
  if (values !== undefined) { for (let i = 0; i < values.count; i++) glyphs.push(glyphOf(values, i)) }
  return glyphs
}

/** Whether every value of a list passes, stopping at the first that does not: damaged fonts have very long lists. */
const hasEach = (values: Values, has: (glyph: number) => boolean): boolean => {
  for (let i = 0; i < values.count; i++) if (!has(glyphOf(values, i))) return false
  return true
}

const readSingle = (bytes: Bytes, at: number): ReadSubtable | undefined => {
  const format = u16(bytes, at)
  if (!isWithin(format, 1, 4)) return undefined
  const wide = format > 2
  const coverage = coverageOf(bytes, at, wide)
  const wouldApply = onlyOne(coverage)
  const after = at + (wide ? 6 : 4)
  if (format === 1 || format === 3) {
    const delta = wide ? (u24(bytes, after) << 8) >> 8 : i16(bytes, after)
    const mask = wide ? 0xffffff : 0xffff
    return {
      coverage,
      subtable: {
        wouldApply,
        apply: (context) => {
          context.replace((context.buffer.info[context.buffer.index]!.id + delta) & mask)
          return true
        },
        results: (glyph) => [(glyph + delta) & mask]
      }
    }
  }
  const width = wide ? 3 : 2
  const count = uint(bytes, after, width)
  const glyphs = after + width
  if (!fits(bytes, glyphs, count, width)) return undefined
  return {
    coverage,
    subtable: {
      wouldApply,
      apply: (context, index) => {
        if (index >= count) return false
        context.replace(uint(bytes, glyphs + index * width, width))
        return true
      },
      results: (_, index) => index < count ? [uint(bytes, glyphs + index * width, width)] : []
    }
  }
}

/** The lists of glyphs that `at` gives offsets to, as the values of a rule. */
const glyphLists = (bytes: Bytes, at: number, wide: boolean): (index: number) => Values | undefined => {
  const width = wide ? 3 : 2
  const countAt = at + (wide ? 6 : 4)
  const count = uint(bytes, countAt, width)
  const offsets = countAt + width
  const usable = fits(bytes, offsets, count, width) ? count : 0
  return (index) => {
    if (index >= usable) return undefined
    const offset = uint(bytes, offsets + index * width, width)
    if (offset === 0) return undefined
    const list = at + offset
    const length = u16(bytes, list)
    return list + 2 + length * width > bytes.length
      ? undefined
      : { bytes, at: list + 2, count: length, width }
  }
}

const readMultiple = (bytes: Bytes, at: number): ReadSubtable | undefined => {
  const format = u16(bytes, at)
  if (format !== 1 && format !== 2) return undefined
  const coverage = coverageOf(bytes, at, format === 2)
  const sequences = glyphLists(bytes, at, format === 2)
  return {
    coverage,
    subtable: {
      wouldApply: onlyOne(coverage),
      apply: (context, index) => {
        const { buffer } = context
        const sequence = sequences(index)
        if (sequence === undefined) return false
        if (sequence.count === 0) {
          context.index.changed = true
          buffer.deleteGlyph()
        } else if (sequence.count === 1) context.replace(glyphOf(sequence, 0))
        else {
          const glyph = buffer.info[buffer.index]!
          const guess = glyph.isLigature ? glyphBits.base : 0
          const single = glyph.ligatureId === 0
          for (let i = 0; i < sequence.count; i++) {
            // The parts of a ligature that is taken apart again keep pointing at it.
            if (single) glyph.setComponent(0, i)
            context.outputComponent(glyphOf(sequence, i), guess)
          }
          buffer.index++
        }
        return true
      },
      results: (_, index) => glyphsOf(sequences(index))
    }
  }
}

const lowestBit = (value: number): number => 31 - Math.clz32(value & -value)

/** The number of the alternate that the value of a feature asks for, from 1. */
const alternateOf = (context: LookupContext, count: number): number => {
  const { buffer, mask } = context
  let value = mask & buffer.info[buffer.index]!.mask
  let shift = lowestBit(mask)
  // A lookup that several features share takes the value of the first that is on.
  let starts = mask & context.featureStarts
  while (starts !== 0) {
    starts &= starts - 1
    if (starts === 0) break
    const next = lowestBit(starts)
    const below = (1 << next) - 1
    if ((value & below) !== 0) {
      value &= below
      break
    }
    shift = next
  }
  const alternate = value >>> shift
  if (alternate !== 255 || shift !== context.randomShift) return alternate
  buffer.unsafeToBreak(0, buffer.length)
  return context.nextRandom() % count + 1
}

const readAlternate = (bytes: Bytes, at: number): ReadSubtable | undefined => {
  const format = u16(bytes, at)
  if (format !== 1 && format !== 2) return undefined
  const coverage = coverageOf(bytes, at, format === 2)
  const sets = glyphLists(bytes, at, format === 2)
  return {
    coverage,
    subtable: {
      wouldApply: onlyOne(coverage),
      apply: (context, index) => {
        const set = sets(index)
        if (set === undefined || set.count === 0) return false
        const alternate = alternateOf(context, set.count)
        if (alternate === 0 || alternate > set.count) return false
        context.replace(glyphOf(set, alternate - 1))
        return true
      },
      results: (_, index) => glyphsOf(sets(index))
    }
  }
}

interface Ligature {
  readonly glyph: number
  readonly components: Values
  /** The second glyph of the ligature, or -1 for one of a single glyph. */
  readonly second: number
}

interface LigatureSet {
  readonly ligatures: ReadonlyArray<Ligature>
  /** The second glyphs of the ligatures, which rule out most sets at once. */
  readonly seconds: Digest
  /** Whether one of the ligatures is of a single glyph. */
  readonly hasSingle: boolean
}

const ligate = (context: LookupContext, count: number, glyph: number): void => {
  const { buffer, matchEnd, positions } = context
  const { info } = buffer
  const first = info[buffer.index]!
  // A ligature of marks alone, or of a base and marks, stays what its first glyph is.
  let marks = first.isMark
  let base = first.isBase
  for (let i = 1; i < count; i++) if (!info[positions[i]!]!.isMark) base = marks = false
  buffer.mergeClusters(buffer.index, matchEnd)
  const whole = !base && !marks
  const id = whole ? buffer.nextLigatureId() : 0
  let lastId = first.ligatureId
  let lastCount = first.componentCount
  let soFar = lastCount
  if (whole) {
    first.setLigature(id, context.components)
    if (first.generalCategory === category.nonSpacingMark) first.generalCategory = category.otherLetter
  }
  context.replaceWithLigature(glyph, whole ? glyphBits.ligature : 0)
  for (let i = 1; i < count; i++) {
    while (buffer.index < positions[i]! && buffer.successful) {
      if (whole) {
        const mark = buffer.info[buffer.index]!
        mark.setComponent(id, soFar - lastCount + Math.min(mark.component || lastCount, lastCount))
      }
      buffer.nextGlyph()
    }
    const part = buffer.info[buffer.index]!
    lastId = part.ligatureId
    lastCount = part.ligatingCount
    soFar += lastCount
    buffer.index++
  }
  if (marks || lastId === 0) return
  // Marks after the last part that sat on a ligature themselves move over to this one.
  for (let i = buffer.index; i < buffer.length; i++) {
    const mark = buffer.info[i]!
    if (mark.ligatureId !== lastId || mark.component === 0) break
    mark.setComponent(id, soFar - lastCount + Math.min(mark.component, lastCount))
  }
}

const applyLigature = (context: LookupContext, ligature: Ligature): boolean => {
  const { buffer } = context
  if (!buffer.successful) return false
  const { components, glyph } = ligature
  if (components.count === 0) {
    context.replace(glyph)
    return true
  }
  if (!context.matchInput(components, isGlyph)) {
    buffer.unsafeToConcat(buffer.index, context.matchEnd)
    return false
  }
  ligate(context, components.count + 1, glyph)
  return true
}

const readLigature = (bytes: Bytes, at: number): ReadSubtable | undefined => {
  const format = u16(bytes, at)
  if (format !== 1 && format !== 2) return undefined
  const wide = format === 2
  const width = wide ? 3 : 2
  const coverage = coverageOf(bytes, at, wide)
  const lists = glyphLists(bytes, at, wide)
  const known = new Map<number, LigatureSet>()
  // The list of offsets to the ligatures of a set has the form of a list of glyphs.
  const setAt = (index: number): LigatureSet => {
    const own = known.get(index)
    if (own !== undefined) return own
    const offsets = lists(index)
    const ligatures: Array<Ligature> = []
    const seconds = new Digest()
    let hasSingle = false
    if (offsets !== undefined) {
      for (let i = 0; i < offsets.count; i++) {
        const offset = glyphOf(offsets, i)
        if (offset === 0) continue
        const from = offsets.at - 2 + offset
        const count = Math.max(u16(bytes, from + width) - 1, 0)
        const components: Values = { bytes, at: from + width + 2, count, width }
        if (from + width + 2 + count * width > bytes.length) continue
        const second = count === 0 ? -1 : glyphOf(components, 0)
        if (count === 0) hasSingle = true
        else seconds.add(second)
        ligatures.push({ glyph: uint(bytes, from, width), components, second })
      }
    }
    const set = { ligatures, seconds, hasSingle }
    known.set(index, set)
    return set
  }
  return {
    coverage,
    subtable: {
      wouldApply: (glyphs) => {
        const index = coverage!.get(glyphs[0]!)
        if (index < 0) return false
        return Arr.some(setAt(index).ligatures, ({ components }) => {
          if (components.count + 1 !== glyphs.length) return false
          for (let i = 0; i < components.count; i++) if (glyphOf(components, i) !== glyphs[i + 1]) return false
          return true
        })
      },
      apply: (context, index) => {
        const { hasSingle, ligatures, seconds } = setAt(index)
        const { buffer } = context
        const second = context.follower()?.id
        if (second === undefined) {
          for (let i = 0; i < ligatures.length; i++) if (applyLigature(context, ligatures[i]!)) return true
          return false
        }
        const { followerEnd } = context
        let passed = ligatures.length > 0
        let applied = false
        if (hasSingle || seconds.has(second)) {
          passed = false
          for (let i = 0; i < ligatures.length; i++) {
            const ligature = ligatures[i]!
            if (ligature.second >= 0 && ligature.second !== second) passed = true
            else if (applyLigature(context, ligature)) {
              applied = true
              break
            }
          }
        }
        if (passed) buffer.unsafeToConcat(buffer.index, followerEnd)
        return applied
      },
      results: (_, index, has) =>
        Arr.flatMap(setAt(index).ligatures, ({ components, glyph }) => hasEach(components, has) ? [glyph] : [])
    }
  }
}

const readReversed = (bytes: Bytes, at: number): ReadSubtable | undefined => {
  const format = u16(bytes, at)
  if (format !== 1 && format !== 2) return undefined
  const wide = format === 2
  const width = wide ? 3 : 2
  const coverage = coverageOf(bytes, at, wide)
  const beforeAt = at + (wide ? 6 : 4)
  const beforeCount = u16(bytes, beforeAt)
  const afterAt = beforeAt + 2 + beforeCount * width
  const afterCount = u16(bytes, afterAt)
  const countAt = afterAt + 2 + afterCount * width
  const count = uint(bytes, countAt, width)
  const glyphs = countAt + width
  if (!fits(bytes, glyphs, count, width)) return undefined
  const before = coveragesAt(bytes, at, beforeAt + 2, beforeCount, width)
  const after = coveragesAt(bytes, at, afterAt + 2, afterCount, width)
  return {
    coverage,
    subtable: {
      wouldApply: onlyOne(coverage),
      apply: (context, index) => {
        const { buffer } = context
        if (context.nesting !== maxNesting || index >= count) return false
        context.aroundEnd = 0
        if (
          context.matchBefore(before.values, before.test) &&
          context.matchAfter(after.values, after.test, buffer.index + 1)
        ) {
          buffer.unsafeToBreakWritten(context.aroundStart, context.aroundEnd)
          context.replaceInPlace(uint(bytes, glyphs + index * width, width))
          return true
        }
        buffer.unsafeToConcatWritten(context.aroundStart, context.aroundEnd)
        return false
      },
      results: (_, index) => index < count ? [uint(bytes, glyphs + index * width, width)] : []
    }
  }
}

export const readSubstitution = (bytes: Bytes, at: number, type: number): ReadSubtable | undefined => {
  switch (type) {
    case 1:
      return readSingle(bytes, at)
    case 2:
      return readMultiple(bytes, at)
    case 3:
      return readAlternate(bytes, at)
    case 4:
      return readLigature(bytes, at)
    case 5:
      return readContext(bytes, at)
    case 6:
      return readChainedContext(bytes, at)
    case 8:
      return readReversed(bytes, at)
  }
  return undefined
}
