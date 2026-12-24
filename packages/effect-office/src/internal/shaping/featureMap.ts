/**
 * Works out which lookups a run applies, in which order and to which of its glyphs, from the
 * features that are asked for.
 *
 * A feature that is on for the whole run needs no bit of its own. The others have some bits in
 * the mask of each glyph, which hold the value of the feature there.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import type { LookupUse } from "./applyLookup.ts"
import type { Direction, GlyphBuffer } from "./buffer.ts"
import type { ShapingFont } from "./font.ts"
import { LookupIndex } from "./lookupIndex.ts"
import type { ChosenScript, LayoutTable, Varied } from "./layoutTable.ts"
import type { ShapePlan } from "./shaper.ts"
import { type RunTags, tagsFor } from "./tags.ts"

export const featureFlags = {
  /** On for the whole run. */
  global: 0x01,
  /** Kept even if the font does not have it, as something else does the work then. */
  hasFallback: 0x02,
  manualNonJoiner: 0x04,
  manualJoiner: 0x08,
  manualJoiners: 0x0c,
  /** Taken from another script when the one of the run does not have it. */
  globalSearch: 0x10,
  random: 0x20,
  perSyllable: 0x40
} as const

export const maxFeatureValue = 255
const maxFeatureBits = 8
const globalShift = 31
const globalBit = 1 << globalShift
// Those below are the flags of the glyph
const firstBit = 4
const noShift = 255

/** `GSUB` and `GPOS`, as the index of what is kept for each of them. */
export const substitutions = 0
export const positions = 1
export type TableIndex = 0 | 1

/** Runs between two groups of lookups. Answers whether glyphs were changed. */
export type Pause = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer) => boolean

export interface Stage {
  readonly lookups: ReadonlyArray<LookupUse>
  readonly pause: Pause | undefined
}

interface Request {
  readonly tag: string
  flags: number
  most: number
  standard: number
  stages: readonly [number, number]
}

interface Feature {
  readonly tag: string
  readonly flags: number
  readonly indexes: readonly [number | undefined, number | undefined]
  readonly stages: readonly [number, number]
  readonly shift: number
  readonly mask: number
}

export class FeatureMap {
  readonly globalMask: number
  /** The first bit of every feature. */
  readonly starts: number
  readonly scripts: readonly [ChosenScript | undefined, ChosenScript | undefined]
  readonly stages: readonly [ReadonlyArray<Stage>, ReadonlyArray<Stage>]
  private readonly indexes: readonly [() => LookupIndex, () => LookupIndex]
  private readonly features: ReadonlyMap<string, Feature>
  constructor(options: {
    readonly globalMask: number
    readonly scripts: readonly [ChosenScript | undefined, ChosenScript | undefined]
    readonly stages: readonly [ReadonlyArray<Stage>, ReadonlyArray<Stage>]
    readonly indexes: readonly [() => LookupIndex, () => LookupIndex]
    readonly features: ReadonlyMap<string, Feature>
  }) {
    this.globalMask = options.globalMask
    this.scripts = options.scripts
    this.stages = options.stages
    this.indexes = options.indexes
    this.features = options.features
    let starts = globalBit
    for (const { mask, shift } of options.features.values()) starts |= (1 << shift) & mask
    this.starts = starts
  }
  /** The lookups of all groups by the glyphs they start at, read when first asked for. */
  lookupIndex(table: TableIndex): LookupIndex {
    return this.indexes[table]()
  }
  maskOf(tag: string): number {
    return this.features.get(tag)?.mask ?? 0
  }
  shiftOf(tag: string): number {
    return this.features.get(tag)?.shift ?? 0
  }
  /** The mask that turns a feature on, or 0 if the run does not have it. */
  onMask(tag: string): number {
    const feature = this.features.get(tag)
    return feature === undefined ? 0 : (1 << feature.shift) & feature.mask
  }
  isGlobal(tag: string): boolean {
    return ((this.features.get(tag)?.flags ?? 0) & featureFlags.global) !== 0
  }
  indexOf(table: TableIndex, tag: string): number | undefined {
    return this.features.get(tag)?.indexes[table]
  }
  /** The group of lookups that a feature is in. */
  stageOf(table: TableIndex, tag: string): number | undefined {
    return this.features.get(tag)?.stages[table]
  }
}

const lowestBit = (mask: number): number => 31 - Math.clz32(mask & -mask)

export class FeatureMapBuilder {
  readonly direction: Direction
  readonly script: string | undefined
  readonly scripts: readonly [ChosenScript | undefined, ChosenScript | undefined]
  private readonly tables: readonly [LayoutTable | undefined, LayoutTable | undefined]
  private readonly languages: readonly [number | undefined, number | undefined]
  private readonly varied: Varied
  private readonly glyphCount: number
  private readonly requests: Array<Request> = []
  private readonly pauses: readonly [Array<Pause | undefined>, Array<Pause | undefined>] = [[], []]

  constructor(font: ShapingFont, direction: Direction, script: string | undefined, language: string | undefined) {
    this.direction = direction
    this.script = script
    this.varied = font.varied
    this.glyphCount = font.face.glyphCount
    this.tables = [font.face.gsub, font.face.gpos]
    const tags: RunTags = tagsFor(script, language)
    const select = (table: LayoutTable | undefined) => table?.selectScript(tags.scripts)
    this.scripts = [select(this.tables[0]), select(this.tables[1])]
    const selectLanguage = (table: TableIndex): number | undefined => {
      const own = this.scripts[table]
      return own === undefined ? undefined : this.tables[table]?.selectLanguage(own.index, tags.languages)
    }
    this.languages = [selectLanguage(0), selectLanguage(1)]
  }

  /** Whether the font has a feature for the script and language of the run. */
  has(tag: string): boolean {
    return this.indexOf(0, tag) !== undefined || this.indexOf(1, tag) !== undefined
  }
  private indexOf(table: TableIndex, tag: string): number | undefined {
    const script = this.scripts[table]
    if (script === undefined) return undefined
    for (const feature of this.tables[table]!.languageFeatures(script.index, this.languages[table])) {
      if (feature.tag === tag) return feature.index
    }
    return undefined
  }
  required(table: TableIndex): { readonly index: number; readonly tag: string } | undefined {
    const script = this.scripts[table]
    return script === undefined ? undefined : this.tables[table]?.requiredFeature(script.index, this.languages[table])
  }
  add(tag: string, flags = 0, value = 1): void {
    this.requests.push({
      tag,
      flags,
      most: value,
      standard: (flags & featureFlags.global) === 0 ? 0 : value,
      stages: [this.pauses[0].length, this.pauses[1].length]
    })
  }
  enable(tag: string, flags = 0, value = 1): void {
    this.add(tag, flags | featureFlags.global, value)
  }
  disable(tag: string): void {
    this.add(tag, featureFlags.global, 0)
  }
  /** Ends a group of lookups: those of features added from now on apply after it. */
  pause(pause?: Pause): void {
    this.pauses[substitutions].push(pause)
  }

  /** Makes one request of all those for the same feature. */
  private merged(): Iterable<Request> {
    const merged = new Map<string, Request>()
    for (const request of this.requests) {
      const own = merged.get(request.tag)
      if (own === undefined) {
        merged.set(request.tag, { ...request })
        continue
      }
      if ((request.flags & featureFlags.global) !== 0) {
        own.flags |= featureFlags.global
        own.most = request.most
        own.standard = request.standard
      } else {
        own.flags &= ~featureFlags.global
        own.most = Math.max(own.most, request.most)
      }
      own.flags |= request.flags & featureFlags.hasFallback
      own.stages = [Math.min(own.stages[0], request.stages[0]), Math.min(own.stages[1], request.stages[1])]
    }
    return merged.values()
  }

  compile(): FeatureMap {
    const required = [this.required(0), this.required(1)] as const
    const requiredStages: [number, number] = [0, 0]
    const features = new Map<string, Feature>()
    let globalMask = globalBit
    let nextBit = firstBit
    for (const { flags, most, stages, standard, tag } of this.merged()) {
      for (const table of [0, 1] as const) if (required[table]?.tag === tag) requiredStages[table] = stages[table]
      const isPlain = (flags & featureFlags.global) !== 0 && most === 1
      const bits = isPlain ? 0 : Math.min(maxFeatureBits, 32 - Math.clz32(most))
      if (most === 0 || nextBit + bits > globalShift) continue
      let indexes = [this.indexOf(0, tag), this.indexOf(1, tag)] as const
      let found = indexes[0] !== undefined || indexes[1] !== undefined
      if (!found && (flags & featureFlags.globalSearch) !== 0) {
        indexes = [this.tables[0]?.featureIndex(tag), this.tables[1]?.featureIndex(tag)]
        found = indexes[0] !== undefined || indexes[1] !== undefined
      }
      if (!found && (flags & featureFlags.hasFallback) === 0) continue
      let shift = globalShift
      let mask = globalBit
      if (!isPlain) {
        shift = nextBit
        mask = ((1 << (nextBit + bits)) - (1 << nextBit)) | 0
        nextBit += bits
        globalMask |= (standard << shift) & mask
      }
      features.set(tag, { tag, flags, indexes, stages, shift, mask })
    }
    this.pauses[0].push(undefined)
    this.pauses[1].push(undefined)
    const slots: readonly [Array<number>, Array<number>] = [[], []]
    const stagesOf = (table: TableIndex): ReadonlyArray<Stage> => {
      const stages: Array<Stage> = []
      for (let i = 0; i < this.pauses[table].length; i++) {
        const own = required[table]
        const lookups = this.lookupsOf(
          table,
          i,
          features.values(),
          own !== undefined && requiredStages[table] === i ? own.index : undefined,
          slots[table]
        )
        stages.push({ lookups, pause: this.pauses[table][i] })
      }
      return stages
    }
    const indexOf = (table: TableIndex): () => LookupIndex => {
      const { glyphCount, tables } = this
      let index: LookupIndex | undefined
      return () =>
        index ??= new LookupIndex(Arr.map(slots[table], (own) => tables[table]?.lookup(own)), glyphCount)
    }
    return new FeatureMap({
      globalMask,
      features,
      scripts: this.scripts,
      stages: [stagesOf(0), stagesOf(1)],
      indexes: [indexOf(0), indexOf(1)]
    })
  }
  private lookupsOf(
    tableIndex: TableIndex,
    stage: number,
    features: Iterable<Feature>,
    required: number | undefined,
    slots: Array<number>
  ): ReadonlyArray<LookupUse> {
    const table = this.tables[tableIndex]
    if (table === undefined) return []
    const uses = new Map<number, Omit<LookupUse, "slot">>()
    const add = (feature: number, mask: number, flags: number): void => {
      const own = {
        mask,
        autoNonJoiner: (flags & featureFlags.manualNonJoiner) === 0,
        autoJoiner: (flags & featureFlags.manualJoiner) === 0,
        randomShift: (flags & featureFlags.random) === 0 ? noShift : lowestBit(mask),
        perSyllable: (flags & featureFlags.perSyllable) !== 0
      }
      for (const index of table.lookupsOf(feature, this.varied)) {
        if (index >= table.lookupCount) continue
        const known = uses.get(index)
        uses.set(
          index,
          known === undefined ? { index, ...own } : {
            index,
            mask: known.mask | mask,
            autoNonJoiner: known.autoNonJoiner && own.autoNonJoiner,
            autoJoiner: known.autoJoiner && own.autoJoiner,
            randomShift: Math.min(known.randomShift, own.randomShift),
            perSyllable: known.perSyllable
          }
        )
      }
    }
    if (required !== undefined) add(required, globalBit, 0)
    for (const { flags, indexes, mask, stages } of features) {
      const index = indexes[tableIndex]
      if (index !== undefined && stages[tableIndex] === stage) add(index, mask, flags)
    }
    return Arr.map([...uses.values()].sort((a, b) => a.index - b.index), (use) => ({
      ...use,
      slot: slots.push(use.index) - 1
    }))
  }
}
