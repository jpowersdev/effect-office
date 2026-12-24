/**
 * Replaces glyphs by the rules of `morx`, and of `mort` before it.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { type GlyphBuffer, isBackward, isHorizontal, maxContextLength, scratch } from "../buffer.ts"
import type { Face } from "../font.ts"
import type { GlyphDefinitions } from "../lookupContext.ts"
import { isWithin } from "../numbers.ts"
import { type Bytes, i32, u16, u32 } from "../tables.ts"
import type { AatPlan } from "./features.ts"
import {
  deletedGlyph,
  drive,
  type Entry,
  type EntryKind,
  type Machine,
  makeRangeTest,
  readLookup,
  readMachine,
  readOldMachine,
  type ValueOf
} from "./state.ts"
import { appleTables, type MorphTable, type Part } from "./tables.ts"

/** Marks a glyph as deleted. It stays in the run until the rules are done, as they may see it. */
const deleted = scratch.shaper

/** Changes glyphs of a run, keeping what is known of them right. */
class Changes {
  readonly buffer: GlyphBuffer
  private readonly definitions: GlyphDefinitions
  /** The glyphs that are or were in the run, for one long enough to be worth it. */
  private readonly seen: Set<number> | undefined
  constructor(buffer: GlyphBuffer, definitions: GlyphDefinitions) {
    this.buffer = buffer
    this.definitions = definitions
    if (buffer.length >= 4) this.seen = new Set(Arr.map(buffer.info, ({ id }) => id))
  }
  /** Whether any glyph of the run passes. */
  some(test: (glyph: number) => boolean): boolean {
    if (this.seen === undefined) return Arr.some(this.buffer.info, ({ id }) => test(id))
    for (const id of this.seen) if (test(id)) return true
    return false
  }
  private note(id: number): void {
    this.buffer.digest.add(id)
    this.seen?.add(id)
    if (id === deletedGlyph) this.buffer.scratch |= deleted
  }
  replaceAt(index: number, id: number): void {
    const glyph = this.buffer.info[index]!
    this.note(id)
    glyph.id = id
    if (id === deletedGlyph) glyph.setDeleted()
    if (this.definitions.hasClasses) glyph.props = this.definitions.props(id)
  }
  replace(id: number): void {
    const { buffer } = this
    this.replaceAt(buffer.index, id)
    buffer.replaceGlyph(id)
  }
  delete(): void {
    const { buffer } = this
    this.note(deletedGlyph)
    buffer.info[buffer.index]!.setDeleted()
    buffer.replaceGlyph(deletedGlyph)
  }
  insert(id: number): void {
    const { buffer } = this
    this.note(id)
    const atEnd = buffer.index === buffer.length
    if (atEnd) {
      const before = buffer.outLength
      buffer.outputGlyph(id)
      if (buffer.outLength === before) return
    }
    const glyph = atEnd ? buffer.out[buffer.outLength - 1]! : buffer.info[buffer.index]!
    if (id === deletedGlyph) glyph.setDeleted()
    else if (this.definitions.hasClasses) glyph.props = this.definitions.props(id)
    if (!atEnd) buffer.outputGlyph(id)
  }
}

interface MorphPart {
  readonly coverage: number
  readonly flags: number
  readonly machine: Machine | undefined
  /** Starts going over a run. */
  readonly begin: (changes: Changes, applies: ((cluster: number) => boolean) | undefined) => void
}

type Transition = (changes: Changes) => (entry: Entry) => void

const byMachine = (part: Part, machine: Machine, inPlace: boolean, transition: Transition): MorphPart => ({
  coverage: part.coverage,
  flags: part.flags,
  machine,
  begin: (changes, applies) => drive(machine, changes.buffer, { inPlace, applies, transition: transition(changes) })
})

// Rearrangement

const rearranging: EntryKind = { numbers: 0, acts: (flags) => (flags & 0xf) !== 0 }

/**
 * For each action how many glyphs trade places at the start, in the high digit, and the end. 3
 * stands for two that are turned around as well.
 */
const moves = [0x00, 0x10, 0x01, 0x11, 0x20, 0x30, 0x02, 0x03, 0x12, 0x13, 0x21, 0x31, 0x22, 0x32, 0x23, 0x33]

const rearrange: Transition = ({ buffer }) => {
  let start = 0
  let end = 0
  return ({ flags }) => {
    const next = Math.min(buffer.index + 1, buffer.length)
    if ((flags & 0x8000) !== 0) start = buffer.index
    if ((flags & 0x2000) !== 0) end = next
    const action = flags & 0xf
    if (action === 0 || start >= end) return
    const move = moves[action]!
    const left = Math.min(move >> 4, 2)
    const right = Math.min(move & 0xf, 2)
    if (!isWithin(end - start, left + right, maxContextLength)) return
    buffer.mergeClusters(start, next)
    buffer.mergeClusters(start, end)
    const run = buffer.info.slice(start, end)
    const first = run.slice(0, left)
    const last = run.slice(run.length - right)
    if (move >> 4 === 3) first.reverse()
    if ((move & 0xf) === 3) last.reverse()
    const turned = [...last, ...run.slice(left, run.length - right), ...first]
    for (let i = 0; i < turned.length; i++) buffer.info[start + i] = turned[i]!
  }
}

// Replacement by context

/** Counts an action that may repeat without going on in the run. */
const chargeRepeated = (buffer: GlyphBuffer, cost: number): boolean => {
  buffer.operations -= cost
  if (buffer.operations > 0) return true
  buffer.successful = false
  return false
}

type Replace = (rules: number, glyph: number) => number | undefined

const replaceMarked = (replacement: Replace, none: number): Transition => (changes) => {
  const { buffer } = changes
  let mark = 0
  let isMarked = false
  return ({ acts, advances, first, marks, second }) => {
    if (buffer.index === buffer.length && !isMarked) return
    if (acts && (advances || chargeRepeated(buffer, 64))) {
      const marked = buffer.info[mark]
      const forMark = first === none || marked === undefined ? undefined : replacement(first, marked.id)
      if (forMark !== undefined) {
        const end = Math.min(buffer.index + 1, buffer.length)
        if (end >= mark && end - mark <= 255) buffer.operations -= end - mark
        buffer.unsafeToBreak(mark, end)
        changes.replaceAt(mark, forMark)
      }
      const index = Math.min(buffer.index, buffer.length - 1)
      const forCurrent = second === none ? undefined : replacement(second, buffer.info[index]!.id)
      if (forCurrent !== undefined) changes.replaceAt(index, forCurrent)
    }
    if (marks) {
      isMarked = true
      mark = buffer.index
    }
  }
}

const contextual: EntryKind = { numbers: 2, acts: (_, mark, current) => mark !== 0xffff || current !== 0xffff }
const oldContextual: EntryKind = { numbers: 2, acts: (_, mark, current) => mark !== 0 || current !== 0 }

const readReplacements = (bytes: Bytes): Replace => {
  const start = u32(bytes, 16)
  const lookups = new Map<number, ValueOf | undefined>()
  return (index, glyph) => {
    if (!lookups.has(index)) {
      const offset = u32(bytes, start + index * 4)
      lookups.set(index, offset === 0 ? undefined : readLookup(bytes, start + offset))
    }
    return lookups.get(index)?.(glyph)
  }
}
const readOldReplacements = (bytes: Bytes): Replace => (offset, glyph) => {
  const at = (((offset << 16) >> 16) + glyph) * 2
  return (at < 0 ? 0 : u16(bytes, at)) || undefined
}

// Ligatures

interface LigatureRules {
  /** Where the actions of an entry start, or `undefined` for an entry without. */
  readonly start: (entry: Entry) => number | undefined
  readonly action: (index: number) => number | undefined
  readonly step: number
  readonly component: (index: number) => number | undefined
  readonly ligature: (index: number) => number | undefined
}

const maxComponents = 64
const lastAction = 0x80000000
const storeAction = 0x40000000

const ligate = (rules: LigatureRules): Transition => (changes) => {
  const { buffer } = changes
  /** Where the glyphs that may join were written, and how many there are. */
  const places = Arr.replicate(0, maxComponents)
  let count = 0
  const placeOf = (index: number): number => places[index % maxComponents]!
  const join = (index: number, advances: boolean): void => {
    if (count === 0 || buffer.index >= buffer.length) return
    if (!advances && !chargeRepeated(buffer, 16)) return
    const end = buffer.outLength
    let cursor = count
    let ligature = 0
    while (true) {
      if (cursor === 0) {
        count = 0
        break
      }
      cursor--
      if (!buffer.moveTo(placeOf(cursor))) return
      const action = rules.action(index)
      if (action === undefined) break
      const component = rules.component(buffer.info[buffer.index]!.id + ((action << 2) >> 2))
      if (component === undefined) break
      ligature += component
      if (ligature > 0xffffffff) break
      if ((action & (storeAction | lastAction)) !== 0) {
        const id = rules.ligature(ligature)
        if (id === undefined) break
        changes.replace(id)
        const ligatureEnd = placeOf(count - 1) + 1
        while (count - 1 > cursor) {
          count--
          if (!buffer.moveTo(placeOf(count))) return
          changes.delete()
        }
        if (!buffer.moveTo(ligatureEnd)) return
        buffer.mergeOutClusters(placeOf(cursor), buffer.outLength)
      }
      index += rules.step
      if ((action & lastAction) !== 0) break
    }
    buffer.moveTo(end)
  }
  return (entry) => {
    if (entry.marks) {
      if (count !== 0 && placeOf(count - 1) === buffer.outLength) count--
      places[count % maxComponents] = buffer.outLength
      count++
    }
    const start = rules.start(entry)
    if (start !== undefined) join(start, entry.advances)
  }
}

const ligatures: EntryKind = { numbers: 1, acts: (flags) => (flags & 0x2000) !== 0 }
const oldLigatures: EntryKind = { numbers: 0, acts: (flags) => (flags & 0x3fff) !== 0 }

const wordAt = (bytes: Bytes, at: number): number | undefined =>
  at < 0 || at + 2 > bytes.length ? undefined : u16(bytes, at)
const longAt = (bytes: Bytes, at: number): number | undefined => at + 4 > bytes.length ? undefined : i32(bytes, at)

const readLigatureRules = (bytes: Bytes): LigatureRules => {
  const actions = u32(bytes, 16)
  const components = u32(bytes, 20)
  const own = u32(bytes, 24)
  return {
    start: (entry) => entry.acts ? entry.first : undefined,
    action: (index) => longAt(bytes, actions + index * 4),
    step: 1,
    component: (index) => index < 0 ? undefined : wordAt(bytes, components + index * 2),
    ligature: (index) => wordAt(bytes, own + index * 2)
  }
}
const readOldLigatureRules = (bytes: Bytes): LigatureRules => ({
  start: (entry) => entry.acts ? entry.flags & 0x3fff : undefined,
  action: (at) => longAt(bytes, at),
  step: 4,
  component: (index) => wordAt(bytes, index * 2),
  ligature: (at) => wordAt(bytes, at)
})

// Insertion

const none = 0xffff
const inserting: EntryKind = {
  numbers: 2,
  acts: (flags, current, marked) => (flags & 0x3ff) !== 0 && (current !== none || marked !== none)
}

const insert = (bytes: Bytes, glyphs: number): Transition => (changes) => {
  const { buffer } = changes
  let mark = 0
  /** Inserts glyphs at the current one, before or after it. */
  const insertAt = (start: number, count: number, isBefore: boolean): boolean => {
    const isAfter = !isBefore && buffer.index < buffer.length
    if (isAfter) buffer.output(buffer.info[buffer.index]!.clone())
    for (let i = 0; i < count; i++) {
      const id = wordAt(bytes, glyphs + (start + i) * 2)
      if (id === undefined) return false
      changes.insert(id)
    }
    if (isAfter) buffer.index++
    return true
  }
  return ({ advances, first, flags, marks, second }) => {
    const place = buffer.outLength
    if (second !== none) {
      const count = flags & 0x1f
      buffer.operations -= count
      if (buffer.operations <= 0) return
      if (!buffer.moveTo(mark) || !insertAt(second, count, (flags & 0x400) !== 0)) return
      if (!buffer.moveTo(place + count)) return
      buffer.unsafeToBreakWritten(mark, Math.min(buffer.index + 1, buffer.length))
    }
    if (marks) mark = place
    if (first !== none) {
      const count = (flags & 0x3e0) >> 5
      buffer.operations -= count
      if (buffer.operations < 0) return
      const end = buffer.outLength
      if (!insertAt(first, count, (flags & 0x800) !== 0)) return
      buffer.moveTo(advances ? end + count : end)
    }
  }
}

// Replacement whatever the context

const replaceAll = (part: Part, valueOf: ValueOf): MorphPart => ({
  coverage: part.coverage,
  flags: part.flags,
  machine: undefined,
  begin: (changes, applies) => {
    const { info, length } = changes.buffer
    for (let i = 0; i < length; i++) {
      if (applies !== undefined && !applies(info[i]!.cluster)) continue
      const id = valueOf(info[i]!.id)
      if (id !== undefined) changes.replaceAt(i, id)
    }
  }
})

const readPart = (part: Part, isOld: boolean): MorphPart | undefined => {
  const { bytes, coverage } = part
  const read = isOld ? readOldMachine : readMachine
  const make = (kind: EntryKind, inPlace: boolean, transition: () => Transition): MorphPart | undefined => {
    const machine = read(bytes, kind)
    return machine === undefined ? undefined : byMachine(part, machine, inPlace, transition())
  }
  switch (coverage & 0xff) {
    case 0:
      return make(rearranging, true, () => rearrange)
    case 1:
      return isOld
        ? make(oldContextual, true, () => replaceMarked(readOldReplacements(bytes), 0))
        : make(contextual, true, () => replaceMarked(readReplacements(bytes), none))
    case 2:
      return isOld
        ? make(oldLigatures, false, () => ligate(readOldLigatureRules(bytes)))
        : make(ligatures, false, () => ligate(readLigatureRules(bytes)))
    case 4: {
      const valueOf = readLookup(bytes, 0)
      return valueOf === undefined ? undefined : replaceAll(part, valueOf)
    }
    case 5:
      return make(inserting, false, () => insert(bytes, isOld ? u16(bytes, 8) : u32(bytes, 16)))
  }
  return undefined
}

// What glyphs can turn into

/** The glyphs of a list that goes on to the end of its table. */
const listAt = (bytes: Bytes, start: number): ReadonlyArray<number> => {
  const glyphs: Array<number> = []
  for (let at = start; at + 2 <= bytes.length; at += 2) glyphs.push(u16(bytes, at))
  return glyphs
}

/**
 * The glyphs that those of a text can turn into by one rule, and maybe some more, or `undefined`
 * when that is not known.
 */
export const morphResults = (face: Face, glyphs: Iterable<number>): ReadonlyArray<number> | undefined => {
  const { morph: table } = appleTables(face)
  if (table === undefined) return []
  if (table.isOld) return undefined
  const found: Array<number> = []
  const add = (valueOf: ValueOf | undefined): void => {
    if (valueOf === undefined) return
    for (const glyph of glyphs) found.push(valueOf(glyph) ?? glyph)
  }
  for (const { bytes, coverage } of Arr.flatMap(table.chains, ({ parts }) => parts)) {
    switch (coverage & 0xff) {
      case 1: {
        const start = u32(bytes, 16)
        // The tables that offsets point to come after the last offset
        let end = bytes.length
        for (let at = start; at + 4 <= end; at += 4) {
          const offset = u32(bytes, at)
          if (offset === 0) continue
          end = Math.min(end, start + offset)
          add(readLookup(bytes, start + offset))
        }
        break
      }
      case 2:
        found.push(...listAt(bytes, u32(bytes, 24)))
        break
      case 4:
        add(readLookup(bytes, 0))
        break
      case 5:
        found.push(...listAt(bytes, u32(bytes, 16)))
    }
  }
  return found
}

const known = new WeakMap<MorphTable, ReadonlyArray<ReadonlyArray<MorphPart>>>()

const partsOf = (morph: MorphTable): ReadonlyArray<ReadonlyArray<MorphPart>> => {
  const found = known.get(morph)
  if (found !== undefined) return found
  const own = Arr.map(morph.chains, ({ parts }) =>
    Arr.flatMap(parts, (part) => {
      const read = readPart(part, morph.isOld)
      return read === undefined ? [] : [read]
    }))
  known.set(morph, own)
  return own
}

export const morph = (
  face: Face,
  definitions: GlyphDefinitions,
  buffer: GlyphBuffer,
  plan: AatPlan
): void => {
  const { morph: table } = appleTables(face)
  if (table === undefined) return
  buffer.unsafeToConcatAll()
  const changes = new Changes(buffer, definitions)
  const horizontal = isHorizontal(buffer.direction)
  const backward = isBackward(buffer.direction)
  for (const [index, parts] of partsOf(table).entries()) {
    const ranges = plan[index]
    if (ranges === undefined || ranges.length === 0) continue
    let isReversed = false
    for (const part of parts) {
      const { coverage, flags, machine } = part
      if (ranges.length === 1 && (ranges[0]!.flags & flags) === 0) continue
      const isVertical = (coverage & 0x80000000) !== 0
      if ((coverage & 0x20000000) === 0 && horizontal === isVertical) continue
      if (machine !== undefined) {
        if (!changes.some(machine.starts)) continue
        if (machine.completes !== undefined && !changes.some(machine.completes)) continue
      }
      const isDescending = (coverage & 0x40000000) !== 0
      const isLogical = (coverage & 0x10000000) !== 0
      if ((isLogical ? isDescending : isDescending !== backward) !== isReversed) {
        buffer.reverse()
        isReversed = !isReversed
      }
      part.begin(changes, ranges.length === 1 ? undefined : makeRangeTest(ranges, flags))
      if (!buffer.successful) break
    }
    if (isReversed) buffer.reverse()
    if (!buffer.successful) break
  }
}

export const removeDeleted = (buffer: GlyphBuffer): void => {
  if ((buffer.scratch & deleted) !== 0) buffer.deleteGlyphs((glyph) => glyph.isDeleted)
}
