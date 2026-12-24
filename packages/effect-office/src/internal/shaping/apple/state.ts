/**
 * Reads what the tables of Apple's fonts share: lookups that give each glyph a value, and state
 * machines that go over a run glyph by glyph.
 *
 * @internal
 */
import type { GlyphBuffer } from "../buffer.ts"
import { rememberNumber } from "../memo.ts"
import { type Bytes, fits, u16, u32, u8 } from "../tables.ts"

/** The value of each glyph, or `undefined` for a glyph the lookup leaves out. */
export type ValueOf = (glyph: number) => number | undefined

/** The glyph that stands for one that was deleted. */
export const deletedGlyph = 0xffff

/** Finds the last of `count` records that starts at a glyph or before it. */
const lastFrom = (bytes: Bytes, at: number, count: number, size: number, glyph: number): number => {
  let low = 0
  let high = count
  while (low < high) {
    const middle = (low + high) >> 1
    if (u16(bytes, at + middle * size) <= glyph) low = middle + 1
    else high = middle
  }
  return low - 1
}

/** Reads a lookup whose values have `width` bytes, 2 or 4. */
export const readLookup = (bytes: Bytes, at: number, width: 2 | 4 = 2): ValueOf | undefined => {
  if (at + 2 > bytes.length) return undefined
  const read = width === 2 ? u16 : u32
  const valueAt = (from: number): number | undefined => from + width <= bytes.length ? read(bytes, from) : undefined
  const count = u16(bytes, at + 4)
  const records = at + 12
  switch (u16(bytes, at)) {
    case 0:
      return (glyph) => valueAt(at + 2 + glyph * width)
    case 2: {
      const size = 4 + width
      if (!fits(bytes, records, count, size)) return undefined
      return (glyph) => {
        const record = records + lastFrom(bytes, records + 2, count, size, glyph) * size
        return record < records || u16(bytes, record) < glyph ? undefined : read(bytes, record + 4)
      }
    }
    case 4:
      if (!fits(bytes, records, count, 6)) return undefined
      return (glyph) => {
        const record = records + lastFrom(bytes, records + 2, count, 6, glyph) * 6
        if (record < records || u16(bytes, record) < glyph) return undefined
        return valueAt(at + u16(bytes, record + 4) + (glyph - u16(bytes, record + 2)) * width)
      }
    case 6: {
      const size = 2 + width
      if (!fits(bytes, records, count, size)) return undefined
      return (glyph) => {
        const record = records + lastFrom(bytes, records, count, size, glyph) * size
        return record < records || u16(bytes, record) !== glyph ? undefined : read(bytes, record + 2)
      }
    }
    case 8: {
      const first = u16(bytes, at + 2)
      if (!fits(bytes, at + 6, count, 2)) return undefined
      return (glyph) => glyph < first || glyph - first >= count ? undefined : u16(bytes, at + 6 + (glyph - first) * 2)
    }
    case 10: {
      const size = u16(bytes, at + 2)
      const first = u16(bytes, at + 4)
      if (size !== 1 && size !== 2 && size !== 4) return undefined
      return (glyph) => {
        const from = at + 8 + (glyph - first) * size
        if (glyph < first || from + size > bytes.length) return undefined
        const value = size === 1 ? u8(bytes, from) : size === 2 ? u16(bytes, from) : u32(bytes, from)
        return width === 2 ? value & 0xffff : value
      }
    }
  }
  return undefined
}

/** What a machine does at a glyph. The two numbers mean something else to each kind of table. */
export interface Entry {
  readonly next: number
  readonly flags: number
  readonly first: number
  readonly second: number
  /** Whether the entry changes the run, and whether it remembers a glyph to change later. */
  readonly acts: boolean
  readonly marks: boolean
  readonly advances: boolean
}

export interface EntryKind {
  /** How many numbers follow the flags of an entry. */
  readonly numbers: 0 | 1 | 2
  readonly acts: (flags: number, first: number, second: number) => boolean
}

const endOfText = 0
const outOfBounds = 1
const deletedClass = 2
const startState = 0

export interface Machine {
  readonly classOf: (glyph: number) => number
  readonly entry: (state: number, own: number) => Entry | undefined
  /** Whether the machine does anything at a glyph from its first state. */
  readonly starts: (glyph: number) => boolean
  /** Whether the machine may change the run at a glyph, where that is known. */
  readonly completes: ((glyph: number) => boolean) | undefined
}

const makeMachine = (
  classCount: number,
  rawClassOf: ValueOf,
  read: (state: number, own: number) => Entry | undefined,
  findCompleting: boolean
): Machine => {
  const known = new Map<number, Entry | undefined>()
  const entry = (state: number, own: number): Entry | undefined => {
    const key = state * 0x10000 + (own >= classCount ? outOfBounds : own)
    const found = known.get(key)
    if (found !== undefined || known.has(key)) return found
    const value = read(state, own >= classCount ? outOfBounds : own)
    known.set(key, value)
    return value
  }
  const isAmong = (classes: ReadonlySet<number>) => (glyph: number): boolean => {
    const own = glyph === deletedGlyph ? deletedClass : rawClassOf(glyph)
    return own !== undefined && classes.has(own)
  }

  const starting = new Set<number>()
  for (let own = 0; own < Math.min(classCount, 0x10000); own++) {
    const first = read(startState, own)
    if (first === undefined) break
    if (first.next !== startState || first.marks || first.acts) starting.add(own)
  }

  const completing = (): ReadonlySet<number> | undefined => {
    if (!findCompleting || classCount < 4 || classCount > 512) return undefined
    const classes = new Set<number>()
    const seen = new Set([startState])
    for (const state of seen) {
      for (let own = 0; own < classCount; own++) {
        const found = read(state, own)
        if (found === undefined) return undefined
        if (found.acts) {
          if (own === endOfText || own === outOfBounds) return undefined
          classes.add(own)
        }
        seen.add(found.next)
      }
    }
    return classes
  }
  const last = completing()
  return {
    classOf: rememberNumber((glyph) => glyph === deletedGlyph ? deletedClass : rawClassOf(glyph) ?? outOfBounds),
    entry,
    starts: isAmong(starting),
    completes: last === undefined ? undefined : isAmong(last)
  }
}

const readEntry = (bytes: Bytes, at: number, kind: EntryKind, next: (value: number) => number): Entry | undefined => {
  if (at + 4 + kind.numbers * 2 > bytes.length) return undefined
  const flags = u16(bytes, at + 2)
  const first = kind.numbers > 0 ? u16(bytes, at + 4) : 0
  const second = kind.numbers > 1 ? u16(bytes, at + 6) : 0
  return {
    next: next(u16(bytes, at)),
    flags,
    first,
    second,
    acts: kind.acts(flags, first, second),
    marks: (flags & 0x8000) !== 0,
    advances: (flags & 0x4000) === 0
  }
}

/** Reads the machine at the start of a table with 32-bit offsets. */
export const readMachine = (bytes: Bytes, kind: EntryKind): Machine | undefined => {
  const classCount = u32(bytes, 0)
  const classes = u32(bytes, 4)
  const states = u32(bytes, 8)
  const entries = u32(bytes, 12)
  const classOf = classes === 0 ? undefined : readLookup(bytes, classes)
  if (classOf === undefined || states === 0 || states > bytes.length || entries === 0) return undefined
  const size = 4 + kind.numbers * 2
  return makeMachine(classCount, classOf, (state, own) => {
    const at = states + (state * classCount + own) * 2
    return at + 2 > bytes.length ? undefined : readEntry(bytes, entries + u16(bytes, at) * size, kind, (next) => next)
  }, true)
}

/** Reads the machine at the start of a table with 16-bit offsets, whose states are places in the table. */
export const readOldMachine = (bytes: Bytes, kind: EntryKind): Machine | undefined => {
  const classCount = u16(bytes, 0)
  const classes = u16(bytes, 2)
  const states = u16(bytes, 4)
  const entries = u16(bytes, 6)
  if (classCount === 0 || classes === 0 || states === 0 || states > bytes.length || entries === 0) return undefined
  const first = u16(bytes, classes)
  const count = u16(bytes, classes + 2)
  if (classes + 4 + count > bytes.length) return undefined
  const size = 4 + kind.numbers * 2
  return makeMachine(
    classCount,
    (glyph) => glyph < first || glyph - first >= count ? undefined : u8(bytes, classes + 4 + glyph - first),
    (state, own) => {
      const at = states + state * classCount + own
      if (at < 0 || at >= bytes.length) return undefined
      return readEntry(
        bytes,
        entries + u8(bytes, at) * size,
        kind,
        (next) => Math.trunc((next - states) / classCount)
      )
    },
    false
  )
}

/** The value of a chain of rules for the clusters from `first` up to and including `last`. */
export interface FlagRange {
  readonly flags: number
  readonly first: number
  readonly last: number
}

/** Tells for one glyph after another whether the rules with some flags apply to it. */
export const makeRangeTest = (ranges: ReadonlyArray<FlagRange>, flags: number): (cluster: number) => boolean => {
  let at = 0
  return (cluster) => {
    while (at > 0 && cluster < ranges[at]!.first) at--
    while (at < ranges.length - 1 && cluster > ranges[at]!.last) at++
    return (ranges[at]!.flags & flags) !== 0
  }
}

export interface Drive {
  /** Whether the machine changes glyphs where they are, rather than writing them anew. */
  readonly inPlace: boolean
  /** Whether the machine sees a glyph, where that is not the same for the whole run. */
  readonly applies?: ((cluster: number) => boolean) | undefined
  readonly transition: (entry: Entry) => void
}

/** Runs a machine over a run. */
export const drive = (machine: Machine, buffer: GlyphBuffer, { applies, inPlace, transition }: Drive): void => {
  if (inPlace) buffer.index = 0
  else buffer.startWriting()
  const endsSafely = (state: number): boolean => {
    const end = machine.entry(state, endOfText)
    return end === undefined ? state < 64 : !end.acts
  }
  let state = startState
  let applied = true
  while (true) {
    const glyph = buffer.index < buffer.length ? buffer.info[buffer.index]! : undefined
    if (applies !== undefined) {
      if (glyph !== undefined) applied = applies(glyph.cluster)
      if (!applied) {
        if (glyph === undefined || !buffer.successful) break
        state = startState
        buffer.nextGlyph()
        continue
      }
    }
    const own = glyph === undefined ? endOfText : machine.classOf(glyph.id)
    const entry = machine.entry(state, own)
    if (entry === undefined) break
    // Cutting the text before this glyph is safe when starting afresh here would do the same
    if (glyph !== undefined && buffer.backtrackLength > 0) {
      let safe = !entry.acts
      if (safe && state !== startState && (entry.advances || entry.next !== startState)) {
        const fresh = machine.entry(startState, own)
        safe = fresh !== undefined && !fresh.acts && fresh.next === entry.next && fresh.advances === entry.advances
      }
      if (!safe || !endsSafely(state)) buffer.unsafeToBreakWritten(buffer.backtrackLength - 1, buffer.index + 1)
    }
    transition(entry)
    state = entry.next
    if (buffer.index >= buffer.length || !buffer.successful) break
    if (entry.advances) buffer.nextGlyph()
    else buffer.charge(1)
    if (!buffer.successful) break
  }
  if (!inPlace) buffer.finishWriting()
}
