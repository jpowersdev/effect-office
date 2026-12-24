/**
 * Reads `GSUB` and `GPOS`: which features a script and language have, and the lookups the
 * features apply.
 *
 * @internal
 */
import { Digest } from "./buffer.ts"
import { type Lookup, lookupFlags, type Start } from "./lookupContext.ts"
import { readPositioning } from "./positioning.ts"
import { readSubstitution, type ReadSubtable } from "./substitution.ts"
import { type Bytes, fits, tagAt, u16, u24, u32 } from "./tables.ts"
import { conditionHolds, type Delta, type Place } from "./variations.ts"

const maxVariedLookups = 65536

export interface ChosenScript {
  /** Whether the script is the one asked for, and not one that stands in for all. */
  readonly found: boolean
  readonly index: number
  readonly tag: string
}

export interface FeatureRecord {
  readonly index: number
  readonly tag: string
}

/** The features and lookups that apply at a place in the design space. */
export interface Varied {
  readonly place: Place
  readonly delta: Delta | undefined
}

/** Reads a lookup from its flags and the subtables it has. */
export const makeLookup = (
  props: number,
  reversed: boolean,
  subtables: ReadonlyArray<ReadSubtable>
): Lookup => {
  const digest = new Digest()
  for (const { coverage } of subtables) if (coverage !== undefined) digest.union(coverage.digest)
  const known = new Map<number, ReadonlyArray<Start>>()
  return {
    props,
    reversed,
    digest,
    startsAt: (glyph) => {
      const own = known.get(glyph)
      if (own !== undefined) return own
      const starts: Array<Start> = []
      for (const { coverage, subtable } of subtables) {
        const index = coverage === undefined ? -1 : coverage.get(glyph)
        if (index >= 0) starts.push({ subtable, index })
      }
      known.set(glyph, starts)
      return starts
    }
  }
}

export class LayoutTable {
  readonly positioning: boolean
  readonly lookupCount: number
  private readonly bytes: Bytes
  /** How many bytes an offset in the header and the list of lookups has. */
  private readonly width: number
  private readonly scripts: number
  private readonly features: number
  private readonly lookupList: number
  private readonly variations: number
  private readonly lookups = new Map<number, Lookup | undefined>()
  /** The tags of the features of all scripts, one for each script that has it. */
  readonly featureTags: ReadonlyArray<string>

  constructor(bytes: Bytes, positioning: boolean) {
    this.bytes = bytes
    this.positioning = positioning
    const major = u16(bytes, 0)
    const width = major === 2 ? 3 : 2
    this.width = width
    this.scripts = this.offset(4)
    this.features = this.offset(4 + width)
    this.lookupList = this.offset(4 + width * 2)
    this.variations = major === 2 || u16(bytes, 2) >= 1 ? u32(bytes, 4 + width * 3) : 0
    const count = this.lookupList === 0 ? 0 : u16(bytes, this.lookupList)
    this.lookupCount = fits(bytes, this.lookupList + 2, count, width) ? count : 0
    const tags: Array<string> = []
    if (this.features !== 0 && fits(bytes, this.features + 2, u16(bytes, this.features), 6)) {
      for (let i = 0; i < u16(bytes, this.features); i++) tags.push(tagAt(bytes, this.features + 2 + i * 6))
    }
    this.featureTags = tags
  }
  private offset(at: number): number {
    return this.width === 2 ? u16(this.bytes, at) : u24(this.bytes, at)
  }

  // Scripts and languages

  selectScript(tags: ReadonlyArray<string>): ChosenScript | undefined {
    if (this.scripts === 0) return undefined
    const count = u16(this.bytes, this.scripts)
    const find = (tag: string): number => {
      for (let i = 0; i < count; i++) if (tagAt(this.bytes, this.scripts + 2 + i * 6) === tag) return i
      return -1
    }
    for (const tag of tags) {
      const index = find(tag)
      if (index >= 0) return { found: true, index, tag }
    }
    for (const tag of ["DFLT", "dflt", "latn"]) {
      const index = find(tag)
      if (index >= 0) return { found: false, index, tag }
    }
    return undefined
  }
  private scriptAt(index: number): number {
    return this.scripts + u16(this.bytes, this.scripts + 2 + index * 6 + 4)
  }
  selectLanguage(script: number, tags: ReadonlyArray<string>): number | undefined {
    const at = this.scriptAt(script)
    const count = u16(this.bytes, at + 2)
    for (const tag of [...tags, "dflt"]) {
      for (let i = 0; i < count; i++) if (tagAt(this.bytes, at + 4 + i * 6) === tag) return i
    }
    return undefined
  }
  private languageAt(script: number, language: number | undefined): number {
    const at = this.scriptAt(script)
    const offset = language === undefined ? u16(this.bytes, at) : u16(this.bytes, at + 4 + language * 6 + 4)
    return offset === 0 ? -1 : at + offset
  }
  requiredFeature(script: number, language: number | undefined): FeatureRecord | undefined {
    const at = this.languageAt(script, language)
    if (at < 0 || at + 6 > this.bytes.length) return undefined
    const index = u16(this.bytes, at + 2)
    const tag = this.featureTags[index]
    return index === 0xffff || tag === undefined ? undefined : { index, tag }
  }
  languageFeatures(script: number, language: number | undefined): ReadonlyArray<FeatureRecord> {
    const at = this.languageAt(script, language)
    if (at < 0) return []
    const count = u16(this.bytes, at + 4)
    if (!fits(this.bytes, at + 6, count, 2)) return []
    const features: Array<FeatureRecord> = []
    for (let i = 0; i < count; i++) {
      const index = u16(this.bytes, at + 6 + i * 2)
      const tag = this.featureTags[index]
      if (tag !== undefined) features.push({ index, tag })
    }
    return features
  }
  /** The first feature with a tag, of any script. */
  featureIndex(tag: string): number | undefined {
    const index = this.featureTags.indexOf(tag)
    return index < 0 ? undefined : index
  }

  // Features

  /** Which of the sets of varied features applies, or -1. */
  variationAt({ delta, place }: Varied): number {
    const { bytes, variations } = this
    if (variations === 0) return -1
    const count = u32(bytes, variations + 4)
    if (!fits(bytes, variations + 8, count, 8)) return -1
    for (let i = 0; i < count; i++) {
      const offset = u32(bytes, variations + 8 + i * 8)
      if (offset === 0) return i
      const set = variations + offset
      if (set + 2 > bytes.length) continue
      let holds = true
      for (let k = 0; k < u16(bytes, set) && holds; k++) {
        const condition = u32(bytes, set + 2 + k * 4)
        if (condition !== 0) holds = conditionHolds(bytes, set + condition, place, delta)
      }
      if (holds) return i
    }
    return -1
  }
  /** The lookups of a feature, as the variation changes them. */
  lookupsOf(feature: number, varied: Varied | undefined): ReadonlyArray<number> {
    const { bytes } = this
    let at = this.features + u16(bytes, this.features + 2 + feature * 6 + 4)
    if (varied !== undefined) at = this.substituteOf(feature, varied) ?? at
    const lookups: Array<number> = []
    this.addList(lookups, at + 2)
    return varied === undefined ? lookups : this.variedLookups(feature, varied, lookups)
  }
  private addList(lookups: Array<number>, at: number): void {
    const count = u16(this.bytes, at)
    if (!fits(this.bytes, at + 2, count, 2)) return
    for (let i = 0; i < count; i++) lookups.push(u16(this.bytes, at + 2 + i * 2))
  }
  private substituteOf(feature: number, varied: Varied): number | undefined {
    const { bytes, variations } = this
    const variation = this.variationAt(varied)
    if (variation < 0) return undefined
    const offset = u32(bytes, variations + 8 + variation * 8 + 4)
    if (offset === 0) return undefined
    const table = variations + offset
    for (let i = 0; i < u16(bytes, table + 4); i++) {
      const record = table + 6 + i * 6
      if (u16(bytes, record) === feature) return table + u32(bytes, record + 2)
    }
    return undefined
  }
  /** Lookups that a variation adds one by one, or instead of all the others. */
  private variedLookups(feature: number, varied: Varied, lookups: Array<number>): ReadonlyArray<number> {
    const { bytes, variations } = this
    if (variations === 0 || u16(bytes, variations + 2) < 1) return lookups
    const list = variations + 8 + u32(bytes, variations + 4) * 8
    const count = u32(bytes, list)
    if (!fits(bytes, list + 4, count, 6)) return lookups
    for (let i = 0; i < count; i++) {
      const record = list + 4 + i * 6
      if (u16(bytes, record) !== feature) continue
      const offset = u32(bytes, record + 2)
      const table = variations + offset
      const conditions = u32(bytes, table + 6)
      if (offset === 0 || u16(bytes, table) !== 1 || !fits(bytes, table + 10, conditions, 8)) return lookups
      const added = new Set<number>()
      const all = (u16(bytes, table + 4) & 1) === 0 ? [] : [...lookups]
      for (let k = 0; k < conditions; k++) {
        const condition = u32(bytes, table + 10 + k * 8)
        const own = u32(bytes, table + 10 + k * 8 + 4)
        if (own === 0 || added.has(own)) continue
        if (condition !== 0 && !conditionHolds(bytes, table + condition, varied.place, varied.delta)) continue
        added.add(own)
        this.addList(all, table + own)
        if (all.length > maxVariedLookups) return lookups
      }
      return all
    }
    return lookups
  }

  // Lookups

  readonly lookup = (index: number): Lookup | undefined => {
    if (index >= this.lookupCount) return undefined
    if (this.lookups.has(index)) return this.lookups.get(index)
    const lookup = this.readLookup(index)
    this.lookups.set(index, lookup)
    return lookup
  }
  private readLookup(index: number): Lookup | undefined {
    const { bytes, positioning } = this
    const offset = this.offset(this.lookupList + 2 + index * this.width)
    if (offset === 0) return undefined
    const at = this.lookupList + offset
    const type = u16(bytes, at)
    const flags = u16(bytes, at + 2)
    const count = u16(bytes, at + 4)
    if (at + 6 > bytes.length || !fits(bytes, at + 6, count, 2)) return undefined
    const props = (flags & lookupFlags.markSet) === 0
      ? flags
      : (flags | (u16(bytes, at + 6 + count * 2) << 16)) >>> 0
    const extension = positioning ? 9 : 7
    let reversed = !positioning && type === 8
    const subtables: Array<ReadSubtable> = []
    for (let i = 0; i < count; i++) {
      const own = u16(bytes, at + 6 + i * 2)
      if (own === 0) continue
      let subtable = at + own
      let kind = type
      if (type === extension) {
        kind = u16(bytes, subtable + 2)
        if (u16(bytes, subtable) !== 1 || kind === extension) continue
        subtable += u32(bytes, subtable + 4)
        if (!positioning) {
          if (i === 0) reversed = kind === 8
          if ((kind === 8) !== reversed) continue
        }
      }
      const read = positioning ? readPositioning(bytes, subtable, kind) : readSubstitution(bytes, subtable, kind)
      if (read !== undefined) subtables.push(read)
    }
    return makeLookup(props, reversed, subtables)
  }
}
