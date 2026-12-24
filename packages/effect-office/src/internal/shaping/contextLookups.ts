/**
 * The rules of `GSUB` and `GPOS` that apply other lookups to glyphs in a certain context.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { identity } from "effect/Function"
import { type Glyph, maxContextLength } from "./buffer.ts"
import {
  isAny,
  isGlyph,
  type LookupContext,
  skipNever,
  type Subtable,
  type Test,
  valueOf,
  type Values
} from "./lookupContext.ts"
import { rememberWhether } from "./memo.ts"
import {
  type Bytes,
  classesFrom,
  type ClassOf,
  type Coverage,
  coverageFrom,
  fits,
  noClasses,
  u16,
  u24,
  u32,
  uint
} from "./tables.ts"

/** A rule: the glyphs before, the ones it is about after the first, those after, and its lookups. */
interface Rule {
  readonly before: Values
  readonly input: Values
  readonly after: Values
  readonly records: number
  readonly recordCount: number
  readonly chained: boolean
  /** What the first two glyphs after the one the rule starts at have to be. */
  readonly first: Next
  readonly second: Next
}

/** A value that a glyph has to have as part of the input of a rule or after it. */
interface Next {
  readonly kind: typeof isFree | typeof isInput | typeof isAfter
  readonly value: number
}
const isFree = 0
const isInput = 1
const isAfter = 2
const free: Next = { kind: isFree, value: 0 }
const nextOf = (input: Values, after: Values, index: number): Next =>
  index < input.count
    ? { kind: isInput, value: valueOf(input, index) }
    : index - input.count < after.count
    ? { kind: isAfter, value: valueOf(after, index - input.count) }
    : free

const none = (bytes: Bytes): Values => ({ bytes, at: 0, count: 0, width: 2 })

const readRule = (bytes: Bytes, at: number, width: number, chained: boolean): Rule | undefined => {
  if (!chained) {
    const count = Math.max(u16(bytes, at) - 1, 0)
    const recordCount = u16(bytes, at + 2)
    const records = at + 4 + count * width
    if (!fits(bytes, records, recordCount, 4)) return undefined
    const input = { bytes, at: at + 4, count, width }
    return {
      before: none(bytes),
      input,
      after: none(bytes),
      records,
      recordCount,
      chained,
      first: nextOf(input, none(bytes), 0),
      second: nextOf(input, none(bytes), 1)
    }
  }
  const beforeCount = u16(bytes, at)
  const inputAt = at + 2 + beforeCount * width
  const inputCount = Math.max(u16(bytes, inputAt) - 1, 0)
  const afterAt = inputAt + 2 + inputCount * width
  const afterCount = u16(bytes, afterAt)
  const recordsAt = afterAt + 2 + afterCount * width
  const recordCount = u16(bytes, recordsAt)
  if (!fits(bytes, recordsAt, 1, 2) || !fits(bytes, recordsAt + 2, recordCount, 4)) return undefined
  const input = { bytes, at: inputAt + 2, count: inputCount, width }
  const after = { bytes, at: afterAt + 2, count: afterCount, width }
  return {
    before: { bytes, at: at + 2, count: beforeCount, width },
    input,
    after,
    records: recordsAt + 2,
    recordCount,
    chained,
    first: nextOf(input, after, 0),
    second: nextOf(input, after, 1)
  }
}

interface Tests {
  /** The values that rules know a glyph by, as part of their input or after it. */
  readonly inputOf: ClassOf
  readonly afterOf: ClassOf
  readonly before: Test
  readonly input: Test
  readonly after: Test
}

const applyRule = (context: LookupContext, rule: Rule, tests: Tests): boolean => {
  const { buffer } = context
  if (!buffer.successful) return false
  if (!context.matchInput(rule.input, tests.input)) return false
  const { matchEnd } = context
  const { index } = buffer
  if (!rule.chained) buffer.unsafeToBreak(index, matchEnd)
  else {
    if (!context.matchAfter(rule.after, tests.after, matchEnd)) {
      buffer.unsafeToConcat(index, context.aroundEnd)
      return false
    }
    if (!context.matchBefore(rule.before, tests.before)) {
      buffer.unsafeToConcatWritten(context.aroundStart, context.aroundEnd)
      return false
    }
    buffer.unsafeToBreakWritten(context.aroundStart, context.aroundEnd)
  }
  context.applyAll(rule.input.count + 1, rule.input.bytes, rule.records, rule.recordCount)
  return true
}

/** The rules of a set, read once, without those that are cut off. */
interface Rules {
  readonly rules: ReadonlyArray<Rule>
  /**
   * The values the glyph after the first can have, each modulo 64, or `undefined` if it can be
   * any. As in HarfBuzz, whose flags depend on it.
   */
  readonly seconds: ReadonlySet<number> | undefined
}

const secondsBits = 63

const readRules = (
  bytes: Bytes,
  at: number,
  offsetWidth: number,
  valueWidth: number,
  chained: boolean
): Rules | undefined => {
  const count = u16(bytes, at)
  if (!fits(bytes, at + 2, count, offsetWidth)) return undefined
  const rules: Array<Rule> = []
  const seconds = new Set<number>()
  let isAnySecond = count === 0
  for (let i = 0; i < count; i++) {
    const rule = readRule(bytes, at + uint(bytes, at + 2 + i * offsetWidth, offsetWidth), valueWidth, chained)
    if (rule !== undefined) rules.push(rule)
    if (rule === undefined || rule.input.count === 0) isAnySecond = true
    else seconds.add(rule.first.value & secondsBits)
  }
  return { rules, seconds: isAnySecond ? undefined : seconds }
}

/** The set of rules at each place of a subtable, read when first asked for. */
const ruleSets = (
  bytes: Bytes,
  subtable: number,
  offsets: number,
  count: number,
  offsetWidth: number,
  ruleOffsetWidth: number,
  valueWidth: number,
  chained: boolean
): (index: number) => Rules | undefined => {
  const known = new Map<number, Rules | undefined>()
  const usable = fits(bytes, offsets, count, offsetWidth) ? count : 0
  return (index) => {
    if (index < 0 || index >= usable) return undefined
    if (known.has(index)) return known.get(index)
    const offset = uint(bytes, offsets + index * offsetWidth, offsetWidth)
    const rules = offset === 0 || subtable + offset + 2 > bytes.length
      ? undefined
      : readRules(bytes, subtable + offset, ruleOffsetWidth, valueWidth, chained)
    known.set(index, rules)
    return rules
  }
}

const allows = ({ kind, value }: Next, input: number, after: number): boolean =>
  kind === isFree || value === (kind === isInput ? input : after)

/**
 * Applies the first rule of a set that matches. The two glyphs that follow are looked up once, as
 * they rule out most rules. With `isClassed`, the first of them can rule out the whole set.
 */
const applyRules = (
  context: LookupContext,
  { rules, seconds }: Rules,
  tests: Tests,
  isClassed: boolean
): boolean => {
  const { buffer, skipper } = context
  const { index } = buffer
  const follower = context.follower()
  skipper.reset(true, index, isAny)
  if (follower !== undefined) skipper.at = context.followerEnd - 1
  else if (!skipper.next()) {
    const { unsafe } = skipper
    let flagged = false
    let applied = false
    for (const rule of rules) {
      if (rule.input.count > 0 || rule.after.count > 0) flagged = true
      else if (applyRule(context, rule, tests)) {
        applied = true
        break
      }
    }
    if (flagged) buffer.unsafeToConcat(buffer.index, unsafe)
    return applied
  }
  const first = buffer.info[skipper.at]!
  let tryAll = skipper.skips(first) !== skipNever
  const firstEnd = skipper.at + 1
  if (!tryAll && isClassed && seconds?.has(tests.inputOf(first.id) & secondsBits) === false) {
    buffer.unsafeToConcat(index, firstEnd)
    return false
  }
  let second: Glyph | undefined
  let secondEnd = 0
  if (!tryAll && skipper.next()) {
    second = buffer.info[skipper.at]!
    tryAll = skipper.skips(second) !== skipNever
    secondEnd = skipper.at + 1
  }
  if (tryAll) {
    for (const rule of rules) if (applyRule(context, rule, tests)) return true
    return false
  }
  let unsafe = 0
  let applied = false
  const firstInput = tests.inputOf(first.id)
  const firstAfter = tests.afterOf(first.id)
  const secondInput = second === undefined ? 0 : tests.inputOf(second.id)
  const secondAfter = second === undefined ? 0 : tests.afterOf(second.id)
  for (let i = 0; i < rules.length; i++) {
    const rule = rules[i]!
    if (!allows(rule.first, firstInput, firstAfter)) {
      if (unsafe === 0) unsafe = firstEnd
      continue
    }
    if (second !== undefined && !allows(rule.second, secondInput, secondAfter)) unsafe = secondEnd
    else if (applyRule(context, rule, tests)) {
      applied = true
      break
    }
  }
  if (unsafe !== 0) buffer.unsafeToConcat(buffer.index, unsafe)
  return applied
}

const rulesWouldApply = (
  set: Rules | undefined,
  glyphs: ReadonlyArray<number>,
  alone: boolean,
  matches: (glyph: number, value: number) => boolean
): boolean =>
  set !== undefined && Arr.some(set.rules, (rule) => {
    if (alone && (rule.before.count > 0 || rule.after.count > 0)) return false
    const { input } = rule
    if (glyphs.length !== input.count + 1) return false
    for (let i = 0; i < input.count; i++) {
      if (!matches(glyphs[i + 1]!, uint(input.bytes, input.at + i * input.width, input.width))) return false
    }
    return true
  })

interface Read {
  readonly coverage: Coverage | undefined
  readonly subtable: Subtable
}

const byGlyphs = (
  bytes: Bytes,
  at: number,
  wide: boolean,
  chained: boolean
): Read => {
  const coverage = coverageFrom(bytes, at, wide ? u32(bytes, at + 2) : u16(bytes, at + 2))
  const sets = wide
    ? ruleSets(bytes, at, at + 9, u24(bytes, at + 6), 3, chained ? 3 : 2, 3, chained)
    : ruleSets(bytes, at, at + 6, u16(bytes, at + 4), 2, 2, 2, chained)
  const tests: Tests = { inputOf: identity, afterOf: identity, before: isGlyph, input: isGlyph, after: isGlyph }
  return {
    coverage,
    subtable: {
      apply: (context, index) => {
        const rules = sets(index)
        return rules !== undefined && applyRules(context, rules, tests, false)
      },
      wouldApply: (glyphs, alone) =>
        rulesWouldApply(sets(coverage!.get(glyphs[0]!)), glyphs, alone, (glyph, value) => glyph === value)
    }
  }
}

const byClasses = (bytes: Bytes, at: number, wide: boolean, chained: boolean): Read => {
  const size = wide ? 4 : 2
  const offset = (place: number) => wide ? u32(bytes, at + 2 + place * 4) : u16(bytes, at + 2 + place * 2)
  const classes = (place: number): ClassOf => classesFrom(bytes, at, offset(place))
  const inputOf = classes(chained ? 2 : 1)
  const beforeOf = chained ? classes(1) : noClasses
  const afterOf = chained ? classes(3) : noClasses
  const countAt = at + 2 + size * (chained ? 4 : 2)
  // Only a wide table without surroundings counts its sets in 24 bits.
  const countWidth = wide && !chained ? 3 : 2
  const sets = ruleSets(
    bytes,
    at,
    countAt + countWidth,
    uint(bytes, countAt, countWidth),
    wide ? 3 : 2,
    wide ? 3 : 2,
    2,
    chained
  )
  const tests: Tests = {
    inputOf,
    afterOf,
    before: (glyph, value) => beforeOf(glyph.id) === value,
    input: (glyph, value) => inputOf(glyph.id) === value,
    after: (glyph, value) => afterOf(glyph.id) === value
  }
  return {
    coverage: coverageFrom(bytes, at, offset(0)),
    subtable: {
      apply: (context) => {
        const rules = sets(inputOf(context.buffer.info[context.buffer.index]!.id))
        return rules !== undefined && applyRules(context, rules, tests, true)
      },
      wouldApply: (glyphs, alone) =>
        rulesWouldApply(sets(inputOf(glyphs[0]!)), glyphs, alone, (glyph, value) => inputOf(glyph) === value)
    }
  }
}

export interface Coverages {
  readonly values: Values
  readonly test: Test
  readonly covers: (index: number, glyph: number) => boolean
}

/** The coverage tables of a list of offsets, one for each glyph a rule asks for. */
export const coveragesAt = (
  bytes: Bytes,
  subtable: number,
  at: number,
  count: number,
  width: number
): Coverages => {
  const coverages: Array<Coverage | undefined> = []
  const usable = fits(bytes, at, count, width) ? count : 0
  for (let i = 0; i < Math.min(usable, 64); i++) {
    const offset = uint(bytes, at + i * width, width)
    coverages.push(coverageFrom(bytes, subtable, offset))
  }
  const covered = Arr.map(coverages, (coverage) => rememberWhether((glyph) => (coverage?.get(glyph) ?? -1) >= 0))
  const covers = (index: number, glyph: number): boolean =>
    coverages[index]?.digest.has(glyph) === true && covered[index]!(glyph)
  return {
    values: { bytes, at: 0, count: usable, width: 0 },
    covers,
    test: (glyph, index) => covers(index, glyph.id)
  }
}

const byCoverages = (bytes: Bytes, at: number, wide: boolean, chained: boolean): Read => {
  const width = wide ? 3 : 2
  let before: Coverages
  let input: Coverages
  let after: Coverages
  let first: number
  let records: number
  let recordCount: number
  if (chained) {
    const beforeCount = u16(bytes, at + 2)
    const inputAt = at + 4 + beforeCount * width
    const inputCount = u16(bytes, inputAt)
    const afterAt = inputAt + 2 + inputCount * width
    const afterCount = u16(bytes, afterAt)
    const recordsAt = afterAt + 2 + afterCount * width
    first = inputCount === 0 ? 0 : uint(bytes, inputAt + 2, width)
    before = coveragesAt(bytes, at, at + 4, beforeCount, width)
    input = coveragesAt(bytes, at, inputAt + 2 + width, Math.max(inputCount - 1, 0), width)
    after = coveragesAt(bytes, at, afterAt + 2, afterCount, width)
    recordCount = u16(bytes, recordsAt)
    records = recordsAt + 2
  } else {
    const inputCount = u16(bytes, at + 2)
    first = inputCount === 0 ? 0 : uint(bytes, at + 6, width)
    before = after = coveragesAt(bytes, at, 0, 0, width)
    input = coveragesAt(bytes, at, at + 6 + width, Math.max(inputCount - 1, 0), width)
    recordCount = u16(bytes, at + 4)
    records = at + 6 + inputCount * width
  }
  if (!fits(bytes, records, recordCount, 4)) recordCount = 0
  const count = input.values.count + 1
  const hasInput = count > 1
  const rulesOutFirst = count <= maxContextLength && (hasInput || after.values.count > 0)
  return {
    coverage: coverageFrom(bytes, at, first),
    subtable: {
      apply: (context) => {
        const { buffer } = context
        const { index } = buffer
        if (rulesOutFirst) {
          const follower = context.follower()
          if (follower !== undefined && !(hasInput ? input : after).covers(0, follower.id)) {
            if (!hasInput || !chained) buffer.unsafeToConcat(index, context.followerEnd)
            return false
          }
        }
        const matched = context.matchInput(input.values, input.test)
        const { matchEnd } = context
        if (!chained) {
          if (!matched) {
            buffer.unsafeToConcat(index, matchEnd)
            return false
          }
          buffer.unsafeToBreak(index, matchEnd)
        } else {
          if (!matched) {
            buffer.unsafeToConcat(index, index)
            return false
          }
          if (!context.matchAfter(after.values, after.test, matchEnd)) {
            buffer.unsafeToConcat(index, context.aroundEnd)
            return false
          }
          if (!context.matchBefore(before.values, before.test)) {
            buffer.unsafeToConcatWritten(context.aroundStart, context.aroundEnd)
            return false
          }
          buffer.unsafeToBreakWritten(context.aroundStart, context.aroundEnd)
        }
        context.applyAll(count, bytes, records, recordCount)
        return true
      },
      wouldApply: (glyphs, alone) =>
        (!alone || (before.values.count === 0 && after.values.count === 0)) && glyphs.length === count &&
        Arr.every(glyphs, (glyph, i) => i === 0 || input.covers(i - 1, glyph))
    }
  }
}

export const readContext = (bytes: Bytes, at: number): Read | undefined => {
  switch (u16(bytes, at)) {
    case 1:
      return byGlyphs(bytes, at, false, false)
    case 2:
      return byClasses(bytes, at, false, false)
    case 3:
      return byCoverages(bytes, at, false, false)
    case 4:
      return byGlyphs(bytes, at, true, false)
    case 5:
      return byClasses(bytes, at, true, false)
    case 6:
      return byCoverages(bytes, at, true, false)
  }
  return undefined
}

export const readChainedContext = (bytes: Bytes, at: number): Read | undefined => {
  switch (u16(bytes, at)) {
    case 1:
      return byGlyphs(bytes, at, false, true)
    case 2:
      return byClasses(bytes, at, false, true)
    case 3:
      return byCoverages(bytes, at, false, true)
    case 4:
      return byGlyphs(bytes, at, true, true)
    case 5:
      return byClasses(bytes, at, true, true)
  }
  return undefined
}
