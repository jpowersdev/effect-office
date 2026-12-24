/**
 * What a lookup sees of a run while it applies: the glyphs it passes over, the ones it matches,
 * and the lookups it starts at the matched ones.
 *
 * @internal
 */
import {
  type Digest,
  type Direction,
  type Glyph,
  glyphBits,
  type GlyphBuffer,
  maxContextLength,
  maxNesting
} from "./buffer.ts"
import type { LookupIndex } from "./lookupIndex.ts"
import type { Scale } from "./scale.ts"
import { type Bytes, u16, uint } from "./tables.ts"

export const lookupFlags = {
  rightToLeft: 0x01,
  ignoreBases: 0x02,
  ignoreLigatures: 0x04,
  ignoreMarks: 0x08,
  ignored: 0x0e,
  markSet: 0x10,
  markClass: 0xff00
} as const

/** What the font says of its glyphs, from `GDEF`. */
export interface GlyphDefinitions {
  readonly hasClasses: boolean
  /** The class of a glyph as `glyphBits`, with the class of a mark above them. */
  readonly props: (glyph: number) => number
  readonly inMarkSet: (glyph: number, set: number) => boolean
  /** How far a variation moves a value, or `undefined` in a font set at no variation. */
  readonly delta: ((outer: number, inner: number) => number) | undefined
}

export interface Subtable {
  /** Applies at the current glyph, which is the one at `index` of the coverage. */
  readonly apply: (context: LookupContext, index: number) => boolean
  /** Whether the subtable would replace exactly these glyphs. */
  readonly wouldApply: (glyphs: ReadonlyArray<number>, alone: boolean) => boolean
  /** What a glyph, at `index` of the coverage, can turn into in a text of the glyphs of `has`. */
  readonly results?:
    | ((glyph: number, index: number, has: (glyph: number) => boolean) => ReadonlyArray<number>)
    | undefined
}

export interface Lookup {
  readonly props: number
  readonly reversed: boolean
  /** Whether any glyph of the digest of a buffer may be one the lookup starts at. */
  readonly digest: Digest
  /** The subtables that start at a glyph, with its place in the coverage of each. */
  readonly startsAt: (glyph: number) => ReadonlyArray<Start>
}

export interface Start {
  readonly subtable: Subtable
  readonly index: number
}

/** Whether a lookup with `props` sees a glyph. */
export const isSeen = (definitions: GlyphDefinitions, glyph: Glyph, props: number): boolean => {
  const own = glyph.props
  if ((own & props & lookupFlags.ignored) !== 0) return false
  if ((own & glyphBits.mark) === 0) return true
  if ((props & lookupFlags.markSet) !== 0) return definitions.inMarkSet(glyph.id, props >>> 16)
  if ((props & lookupFlags.markClass) !== 0) return (props & lookupFlags.markClass) === (own & lookupFlags.markClass)
  return true
}

/** Whether a glyph is the one a rule asks for with `value`. */
export type Test = (glyph: Glyph, value: number) => boolean

export const isGlyph: Test = (glyph, value) => glyph.id === value
export const isAny: Test = () => true

/** Numbers of a rule. With a width of 0 they are the places 0, 1, 2 and so on. */
export interface Values {
  readonly bytes: Bytes
  readonly at: number
  readonly count: number
  readonly width: number
}
export const valueOf = (values: Values, index: number): number =>
  values.width === 0 ? index : uint(values.bytes, values.at + index * values.width, values.width)

const match = 0
const mismatch = 1
const skip = 2

/** Whether a lookup passes over a glyph: never, always, or unless a rule asks for it. */
export const skipNever = 0
const skipAlways = 1
const skipUnlessAsked = 2

/** Goes from glyph to glyph, passing over those a lookup does not see. */
export class Skipper {
  /** The glyph reached. */
  at = 0
  /** How far the text cannot be cut or joined, after a step that failed. */
  unsafe = 0
  props = 0
  private readonly context: LookupContext
  private mask = 0
  private syllable = 0
  private ignoreNonJoiner = false
  private ignoreJoiner = false
  private ignoreHidden = false
  private test: Test | undefined
  constructor(context: LookupContext) {
    this.context = context
  }
  /** `around` tells the glyphs around the input of a rule from the input itself. */
  reset(around: boolean, start: number, test?: Test): void {
    const context = this.context
    this.at = start
    this.test = test
    this.props = context.props
    this.mask = around ? -1 : context.mask
    this.ignoreNonJoiner = context.positioning || (around && context.autoNonJoiner)
    this.ignoreJoiner = around || context.autoJoiner
    this.ignoreHidden = context.positioning
    this.syllable = !context.positioning && context.perSyllable
      ? context.buffer.info[context.buffer.index]?.syllable ?? 0
      : 0
  }
  skips(glyph: Glyph): number {
    if (!isSeen(this.context.definitions, glyph, this.props)) return skipAlways
    return glyph.isIgnorable && (this.ignoreNonJoiner || !glyph.isNonJoiner) &&
        (this.ignoreJoiner || !glyph.isJoiner) && (this.ignoreHidden || !glyph.isHidden)
      ? skipUnlessAsked
      : skipNever
  }
  see(glyph: Glyph, value: number): number {
    if (this.syllable !== 0 && this.syllable !== glyph.syllable) return mismatch
    const skips = this.skips(glyph)
    if (skips === skipAlways) return skip
    if ((glyph.mask & this.mask) !== 0) {
      if (this.test === undefined ? skips === skipNever : this.test(glyph, value)) return match
    }
    return skips === skipNever ? mismatch : skip
  }
  next(value = 0): boolean {
    const buffer = this.context.buffer
    const start = this.at
    while (this.at < buffer.length - 1) {
      const seen = this.see(buffer.info[++this.at]!, value)
      if (seen === skip) continue
      this.spend(this.at - start)
      if (seen === match) return true
      this.unsafe = this.at + 1
      return false
    }
    this.spend(this.at - start)
    this.unsafe = this.at + 1
    return false
  }
  /** Steps back over the glyphs written so far, or before the current one when positioning. */
  previous(value = 0): boolean {
    const buffer = this.context.buffer
    const start = this.at
    while (this.at > 0) {
      const seen = this.see(buffer.out[--this.at]!, value)
      if (seen === skip) continue
      this.spend(start - this.at)
      if (seen === match) return true
      this.unsafe = Math.max(this.at, 1) - 1
      return false
    }
    this.spend(start - this.at)
    this.unsafe = 0
    return false
  }
  private spend(steps: number): void {
    if (steps > 32) this.context.buffer.charge(steps >> 5)
  }
}

export class LookupContext {
  readonly buffer: GlyphBuffer
  readonly definitions: GlyphDefinitions
  readonly scale: Scale
  readonly direction: Direction
  /** Whether the lookups are those of `GPOS`, which move glyphs and never replace them. */
  readonly positioning: boolean
  private readonly lookupAt: (index: number) => Lookup | undefined
  /** The lookups that apply to the run, by the glyphs they start at. */
  readonly index: LookupIndex
  readonly skipper: Skipper
  mask = 1
  /** The first bit of the value of each feature, of all features. */
  readonly featureStarts: number
  props = 0
  autoNonJoiner = true
  autoJoiner = true
  perSyllable = false
  /** The bit where the value of the feature that picks at random starts. */
  randomShift = 255
  private random = 1
  nesting = maxNesting
  /** The base that marks from some glyph up to another belong to. */
  lastBase = -1
  lastBaseUntil = 0
  /** Where the glyphs of the input of a rule were found. */
  positions: Array<number> = []
  /** The end of the input, how many characters its ligatures stand for, and the ends around it. */
  matchEnd = 0
  components = 0
  aroundStart = 0
  aroundEnd = 0
  /** The second glyph of a pair, found once for all subtables of a lookup. -1 for none. */
  second: number | undefined = undefined
  /** Where the glyph of `follower` is: -1 for none, and `undefined` before it was looked for. */
  private followerAt: number | undefined = undefined

  constructor(options: {
    readonly buffer: GlyphBuffer
    readonly definitions: GlyphDefinitions
    readonly scale: Scale
    readonly positioning: boolean
    readonly featureStarts: number
    readonly lookupAt: (index: number) => Lookup | undefined
    readonly index: LookupIndex
  }) {
    this.buffer = options.buffer
    this.definitions = options.definitions
    this.scale = options.scale
    this.direction = options.buffer.direction
    this.positioning = options.positioning
    this.featureStarts = options.featureStarts
    this.lookupAt = options.lookupAt
    this.index = options.index
    this.skipper = new Skipper(this)
  }

  nextRandom(): number {
    return this.random = (Math.imul(this.random, 48271) >>> 0) % 0x7fffffff
  }

  apply(lookup: Lookup): boolean {
    const { buffer } = this
    this.second = undefined
    this.followerAt = undefined
    const starts = lookup.startsAt(buffer.info[buffer.index]!.id)
    for (let i = 0; i < starts.length; i++) {
      const start = starts[i]!
      if (start.subtable.apply(this, start.index)) return true
      if (!buffer.successful) return false
    }
    return false
  }

  /**
   * The glyph after the current one that any rule has to match next, found once for all subtables,
   * as it rules out most of them. `undefined` if there is none, or if rules may pass over it.
   */
  follower(): Glyph | undefined {
    this.followerAt ??= this.findFollower()
    return this.followerAt < 0 ? undefined : this.buffer.info[this.followerAt]
  }
  /** The place after the follower, if there is one. */
  get followerEnd(): number {
    return (this.followerAt ?? -1) + 1
  }
  private findFollower(): number {
    const { buffer, definitions, positioning, props } = this
    const { index, info, length } = buffer
    const syllable = !positioning && this.perSyllable ? info[index]!.syllable : 0
    for (let at = index + 1; at < length; at++) {
      const glyph = info[at]!
      if (syllable !== 0 && glyph.syllable !== syllable) return -1
      if (!isSeen(definitions, glyph, props)) continue
      if (at - index > 32) buffer.charge((at - index) >> 5)
      const mayPass = glyph.isIgnorable &&
        (positioning || (!glyph.isHidden && (this.autoNonJoiner || !glyph.isNonJoiner)))
      return mayPass ? -1 : at
    }
    return -1
  }

  /** Applies another lookup at the current glyph. */
  private recurse(index: number): boolean {
    if (this.nesting === 0) {
      this.buffer.successful = false
      return false
    }
    if (!this.buffer.charge(1)) return false
    const lookup = this.lookupAt(index)
    if (lookup === undefined) return false
    const { positions, props } = this
    this.nesting--
    this.positions = []
    this.props = lookup.props
    const applied = this.apply(lookup)
    this.props = props
    this.positions = positions
    this.nesting++
    return applied
  }

  /**
   * Matches the input of a rule after the current glyph. Marks on different parts of a ligature
   * do not go together.
   */
  matchInput(values: Values, test: Test): boolean {
    const { buffer, positions } = this
    const count = values.count + 1
    const first = buffer.info[buffer.index]!
    if (count === 1) {
      positions[0] = buffer.index
      this.matchEnd = buffer.index + 1
      this.components = first.componentCount
      return true
    }
    this.matchEnd = 0
    if (count > maxContextLength) return false
    const skipper = this.skipper
    skipper.reset(false, buffer.index, test)
    const firstId = first.ligatureId
    const firstComponent = first.component
    let components = 0
    let base: boolean | undefined
    for (let i = 1; i < count; i++) {
      if (!skipper.next(valueOf(values, i - 1))) {
        this.matchEnd = skipper.unsafe
        return false
      }
      positions[i] = skipper.at
      const glyph = buffer.info[skipper.at]!
      const id = glyph.ligatureId
      const component = glyph.component
      if (firstId !== 0 && firstComponent !== 0) {
        if (firstId !== id || firstComponent !== component) {
          if (base === undefined) base = this.skipsBase(firstId)
          if (!base) return false
        }
      } else if (id !== 0 && component !== 0 && id !== firstId) return false
      components += glyph.ligatingCount
    }
    this.matchEnd = skipper.at + 1
    this.components = components + first.componentCount
    positions[0] = buffer.index
    return true
  }
  /** Whether the ligature that marks sit on is one the lookup passes over. */
  private skipsBase(id: number): boolean {
    const { out, outLength } = this.buffer
    for (let i = outLength - 1; i >= 0 && out[i]!.ligatureId === id; i--) {
      if (out[i]!.component === 0) return this.skipper.skips(out[i]!) === skipAlways
    }
    return false
  }
  matchBefore(values: Values, test: Test): boolean {
    const start = this.buffer.backtrackLength
    this.aroundStart = start
    if (values.count === 0) return true
    const skipper = this.skipper
    skipper.reset(true, start, test)
    for (let i = 0; i < values.count; i++) {
      if (!skipper.previous(valueOf(values, i))) {
        this.aroundStart = skipper.unsafe
        return false
      }
    }
    this.aroundStart = skipper.at
    return true
  }
  matchAfter(values: Values, test: Test, start: number): boolean {
    this.aroundEnd = start
    if (values.count === 0) return true
    const skipper = this.skipper
    skipper.reset(true, start - 1, test)
    for (let i = 0; i < values.count; i++) {
      if (!skipper.next(valueOf(values, i))) {
        this.aroundEnd = skipper.unsafe
        return false
      }
    }
    this.aroundEnd = skipper.at + 1
    return true
  }

  /** Applies the lookups of a rule at the glyphs its input matched, `count` of them. */
  applyAll(count: number, bytes: Bytes, records: number, recordCount: number): void {
    const { buffer, positions } = this
    const shift = buffer.backtrackLength - buffer.index
    for (let i = 0; i < count; i++) positions[i] = positions[i]! + shift
    let end = this.matchEnd + shift
    for (let i = 0; i < recordCount && buffer.successful; i++) {
      const place = u16(bytes, records + i * 4)
      const before = buffer.backtrackLength + buffer.length - buffer.index
      if (place >= count || positions[place]! >= before) {
        buffer.charge(1)
        continue
      }
      if (!buffer.moveTo(positions[place]!) || buffer.operations <= 0) break
      if (!this.recurse(u16(bytes, records + i * 4 + 2))) continue
      let delta = buffer.backtrackLength + buffer.length - buffer.index - before
      if (delta === 0) continue
      end += delta
      if (end < positions[place]!) {
        delta += positions[place]! - end
        end = positions[place]!
      }
      let next = place + 1
      if (delta > 0) {
        if (delta + count > maxContextLength) break
      } else {
        delta = Math.max(delta, next - count)
        next -= delta
      }
      const moved = positions.slice(next, count)
      next += delta
      count += delta
      for (let k = 0; k < moved.length; k++) positions[next + k] = moved[k]! + delta
      for (let k = place + 1; k < next; k++) positions[k] = positions[k - 1]! + 1
    }
    buffer.moveTo(end)
  }

  // Replacing glyphs

  private classify(id: number, guess: number, ligature: boolean, component: boolean): void {
    const { buffer, definitions, index } = this
    buffer.digest.add(id)
    if (ligature || component || buffer.backtrackLength !== buffer.index) index.changed = true
    else if (!index.changed) index.replace(buffer.index, id)
    const glyph = buffer.info[buffer.index]!
    let props = glyph.props | glyphBits.substituted
    if (ligature) props = (props | glyphBits.ligated) & ~glyphBits.multiplied
    if (component) props |= glyphBits.multiplied
    if (definitions.hasClasses) props = (props & glyphBits.preserved) | definitions.props(id)
    else if (guess !== 0) props = (props & glyphBits.preserved) | guess
    glyph.props = props
  }
  replace(id: number): void {
    this.classify(id, 0, false, false)
    this.buffer.replaceGlyph(id)
  }
  replaceInPlace(id: number): void {
    this.classify(id, 0, false, false)
    this.buffer.info[this.buffer.index]!.id = id
  }
  replaceWithLigature(id: number, guess: number): void {
    this.classify(id, guess, true, false)
    this.buffer.replaceGlyph(id)
  }
  outputComponent(id: number, guess: number): void {
    this.classify(id, guess, false, true)
    this.buffer.outputGlyph(id)
  }
}
