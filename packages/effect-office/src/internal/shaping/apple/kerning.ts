/**
 * Moves glyphs by the rules of `kerx` and `kern`.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { type Glyph, type GlyphBuffer, isBackward, isHorizontal, saturate, scratch } from "../buffer.ts"
import type { ShapingFont } from "../font.ts"
import { LookupContext, lookupFlags } from "../lookupContext.ts"
import { LookupIndex } from "../lookupIndex.ts"
import { isWithin } from "../numbers.ts"
import { attachments, crossOffset } from "../positioning.ts"
import type { ShapePlan } from "../shaper.ts"
import { type Bytes, fits, i16, i32, u16, u32, u8 } from "../tables.ts"
import { drive, type Entry, type EntryKind, type Machine, readLookup, readMachine, readOldMachine } from "./state.ts"
import { appleTables, type KerningPart } from "./tables.ts"

interface Kerning {
  readonly font: ShapingFont
  readonly plan: ShapePlan
  readonly buffer: GlyphBuffer
  readonly isCross: boolean
  /** Whether the run is turned around for now. */
  readonly isReversed: boolean
}

/** The change between two glyphs, in font units. */
type PairValue = (left: number, right: number) => number

interface Rules {
  /** Whether the rules have anything for a glyph to start with. */
  readonly starts: (glyph: number) => boolean
  readonly completes: ((glyph: number) => boolean) | undefined
  /** Whether the rules only kern, so that they do not apply where that is off. */
  readonly isPlain: boolean
  readonly isMachine: boolean
  readonly apply: (kerning: Kerning) => void
}

const detach = -0x8000

const movePair = ({ buffer, font, isCross }: Kerning, first: Glyph, second: Glyph, value: number): void => {
  const horizontal = isHorizontal(buffer.direction)
  if (isCross) {
    const isDetached = value === detach
    if (isDetached) second.attachment = second.chain = 0
    if (horizontal) second.yOffset = isDetached ? 0 : font.scale.y(value)
    else second.xOffset = isDetached ? 0 : font.scale.x(value)
    return
  }
  const change = horizontal ? font.scale.x(value) : font.scale.y(value)
  const half = change >> 1
  const rest = change - half
  if (horizontal) {
    first.xAdvance = saturate(first.xAdvance + half)
    second.xAdvance = saturate(second.xAdvance + rest)
    second.xOffset = saturate(second.xOffset + rest)
  } else {
    first.yAdvance = saturate(first.yAdvance - half)
    second.yAdvance = saturate(second.yAdvance - rest)
    second.yOffset = saturate(second.yOffset - rest)
  }
}

const noLookups = new LookupIndex([], 0)

/** Kerns each glyph with the next one, passing over marks. */
const kernPairs = (kerning: Kerning, valueOf: PairValue): void => {
  const { buffer, font, plan } = kerning
  const context = new LookupContext({
    buffer,
    definitions: font.definitions,
    scale: font.scale,
    positioning: true,
    featureStarts: 0,
    lookupAt: () => undefined,
    index: noLookups
  })
  context.mask = plan.kernMask
  context.props = lookupFlags.ignoreMarks
  const { skipper } = context
  buffer.unsafeToConcatAll()
  for (let i = 0; i < buffer.length;) {
    const first = buffer.info[i]!
    if ((first.mask & plan.kernMask) === 0) {
      i++
      continue
    }
    skipper.reset(false, i)
    if (!skipper.next()) {
      i = Math.max(skipper.unsafe, i + 1)
      continue
    }
    const second = buffer.info[skipper.at]!
    const value = valueOf(first.id, second.id)
    if (value !== 0) {
      movePair(kerning, first, second, value)
      if (kerning.isCross) buffer.scratch |= scratch.attachment
      buffer.unsafeToBreak(i, skipper.at + 1)
    }
    i = skipper.at
  }
}

const byPairs = (starts: (glyph: number) => boolean, valueOf: PairValue): Rules => ({
  starts,
  completes: undefined,
  isPlain: true,
  isMachine: false,
  apply: (kerning) => kernPairs(kerning, valueOf)
})

/** Moves a glyph the way a state machine asks for. */
const moveGlyph = ({ buffer, font, isCross, plan }: Kerning, glyph: Glyph, value: number): void => {
  const horizontal = isHorizontal(buffer.direction)
  if (isCross) {
    if (value === detach) {
      glyph.attachment = glyph.chain = 0
      if (horizontal) glyph.yOffset = 0
      else glyph.xOffset = 0
    } else if (glyph.attachment !== 0) {
      if (horizontal) glyph.yOffset = saturate(glyph.yOffset + font.scale.y(value))
      else glyph.xOffset = saturate(glyph.xOffset + font.scale.x(value))
      buffer.scratch |= scratch.attachment
    }
  } else if ((glyph.mask & plan.kernMask) !== 0) {
    if (horizontal) {
      const change = font.scale.x(value)
      glyph.xAdvance = saturate(glyph.xAdvance + change)
      glyph.xOffset = saturate(glyph.xOffset + change)
    } else {
      const change = font.scale.y(value)
      glyph.yAdvance = saturate(glyph.yAdvance - change)
      glyph.yOffset = saturate(glyph.yOffset - change)
    }
  }
}

const byMachine = (machine: Machine, transition: (kerning: Kerning) => (entry: Entry) => void): Rules => ({
  starts: machine.starts,
  completes: machine.completes,
  isPlain: false,
  isMachine: true,
  apply: (kerning) => drive(machine, kerning.buffer, { inPlace: true, transition: transition(kerning) })
})

const maxRemembered = 8

// The formats of `kerx` and `kern`

/** Pairs of glyphs in order, each with a value. */
const readPairs = (
  bytes: Bytes,
  at: number,
  count: number,
  resolve: (value: number) => number
): Rules | undefined => {
  if (!fits(bytes, at, count, 6)) return undefined
  const lefts = new Set<number>()
  for (let i = 0; i < count; i++) lefts.add(u16(bytes, at + i * 6))
  return byPairs((glyph) => lefts.has(glyph), (left, right) => {
    if (!lefts.has(left) || right > 0xffff) return 0
    const key = left * 0x10000 + right
    let low = 0
    let high = count
    while (low < high) {
      const middle = (low + high) >> 1
      const found = u32(bytes, at + middle * 6)
      if (found === key) return resolve(i16(bytes, at + middle * 6 + 4))
      if (found < key) low = middle + 1
      else high = middle
    }
    return 0
  })
}

/** Values that stand for offsets to the value, when there is one for each tuple of a variation. */
const resolveIn = (bytes: Bytes, tupleCount: number) => (value: number): number =>
  tupleCount === 0 ? value : value < 0 ? 0 : i16(bytes, value)

const extendedKind: EntryKind = { numbers: 1, acts: (_, action) => action !== 0xffff }

const readStack = (bytes: Bytes, tupleCount: number): Rules | undefined => {
  const machine = readMachine(bytes, extendedKind)
  if (machine === undefined) return undefined
  const values = u32(bytes, 16)
  const step = Math.max(tupleCount, 1)
  return byMachine(machine, (kerning) => {
    const { buffer } = kerning
    const stack = Arr.replicate(0, maxRemembered)
    let depth = 0
    let place = 0
    return ({ acts, first, marks }) => {
      if (marks) {
        stack[place] = buffer.index
        place = (place + 1) % maxRemembered
        depth = Math.min(depth + 1, maxRemembered)
      }
      if (!acts || depth === 0) return
      let cursor = place
      for (let index = first;; index += step) {
        if (buffer.operations <= 0) {
          buffer.successful = false
          return
        }
        buffer.operations--
        if (!fits(bytes, values, index + 1, 2)) return
        const value = i16(bytes, values + index * 2)
        if (value === -1 || !fits(bytes, values, index + step, 2)) return
        cursor = (cursor + maxRemembered - 1) % maxRemembered
        const glyph = stack[cursor]!
        if (glyph >= buffer.length) continue
        buffer.unsafeToBreak(glyph, buffer.index + 1)
        moveGlyph(kerning, buffer.info[glyph]!, value)
      }
    }
  })
}

const oldKind: EntryKind = { numbers: 0, acts: (flags) => (flags & 0x3fff) !== 0 }

const readOldStack = (bytes: Bytes): Rules | undefined => {
  const machine = readOldMachine(bytes, oldKind)
  if (machine === undefined) return undefined
  return byMachine(machine, (kerning) => {
    const { buffer } = kerning
    const stack: Array<number> = []
    return ({ acts, flags, marks }) => {
      if (marks) {
        if (stack.length < maxRemembered) stack.push(buffer.index)
        else stack.length = 0
      }
      if (!acts) return
      let at = flags & 0x3fff
      if (at + 2 > bytes.length) {
        stack.length = 0
        return
      }
      for (let isLast = false; !isLast && stack.length > 0; at += 2) {
        const glyph = stack.pop()!
        if (glyph >= buffer.length) continue
        const value = i16(bytes, at)
        isLast = (value & 1) !== 0
        moveGlyph(kerning, buffer.info[glyph]!, value & ~1)
      }
    }
  })
}

/** Rows and columns of values, with a lookup that finds the row and one that finds the column. */
const readGrid = (bytes: Bytes, header: number, tupleCount: number): Rules | undefined => {
  const lefts = readLookup(bytes, u32(bytes, 4) - header)
  const rights = readLookup(bytes, u32(bytes, 8) - header)
  const values = u32(bytes, 12) - header
  if (lefts === undefined || rights === undefined || values < 0) return undefined
  const resolve = resolveIn(bytes, tupleCount)
  return byPairs((glyph) => lefts(glyph) !== undefined, (left, right) => {
    const row = lefts(left)
    const column = rights(right)
    return row === undefined || column === undefined
      ? 0
      : resolve(i16(bytes, values + Math.trunc((row + column) / 2) * 2))
  })
}

const readOldGrid = (bytes: Bytes, header: number): Rules | undefined => {
  const lefts = u16(bytes, 2) - header
  const rights = u16(bytes, 4) - header
  const values = u16(bytes, 6) - header
  if (lefts < 0 || rights < 0 || values < 0) return undefined
  const offsetOf = (at: number, glyph: number): number | undefined => {
    const first = u16(bytes, at)
    return glyph < first || glyph - first >= u16(bytes, at + 2) ? undefined : u16(bytes, at + 4 + (glyph - first) * 2)
  }
  return byPairs((glyph) => offsetOf(lefts, glyph) !== undefined, (left, right) => {
    const row = offsetOf(lefts, left)
    const column = offsetOf(rights, right)
    if (row === undefined || column === undefined || row - header < values) return 0
    return i16(bytes, row - header + column)
  })
}

/** A small grid, whose cells are numbers of values. */
const readSmallGrid = (bytes: Bytes): Rules | undefined => {
  const glyphs = u16(bytes, 0)
  const valueCount = u8(bytes, 2)
  const rows = u8(bytes, 3)
  const columns = u8(bytes, 4)
  const lefts = 6 + valueCount * 2
  const rights = lefts + glyphs
  const cells = rights + glyphs
  if (cells + rows * columns > bytes.length) return undefined
  return byPairs((glyph) => glyph < glyphs, (left, right) => {
    if (left >= glyphs || right >= glyphs) return 0
    const cell = u8(bytes, lefts + left) * columns + u8(bytes, rights + right)
    if (cell >= rows * columns) return 0
    const index = u8(bytes, cells + cell)
    return index < valueCount ? i16(bytes, 6 + index * 2) : 0
  })
}

/** A grid with room for larger values. */
const readWideGrid = (bytes: Bytes, header: number, tupleCount: number): Rules | undefined => {
  const isLong = (u32(bytes, 0) & 1) !== 0
  const width = isLong ? 4 : 2
  const lefts = readLookup(bytes, u32(bytes, 8) - header, width)
  const rights = readLookup(bytes, u32(bytes, 12) - header, width)
  const values = u32(bytes, 16) - header
  const vector = u32(bytes, 20) - header
  if (lefts === undefined || rights === undefined || values < 0) return undefined
  if (tupleCount !== 0 && vector < 0) return undefined
  return byPairs((glyph) => lefts(glyph) !== undefined, (left, right) => {
    const row = lefts(left)
    const column = rights(right)
    if (row === undefined || column === undefined) return 0
    const at = values + (row + column) * width
    const value = isLong ? i32(bytes, at) : i16(bytes, at)
    if (tupleCount === 0) return value
    return value < 0 ? 0 : i16(bytes, vector + (value >> 1) * 2)
  })
}

type Point = readonly [x: number, y: number]

/** The points of a glyph that others attach to. */
const anchorOf = (ankr: Bytes, glyph: number, index: number): Point => {
  const offset = readLookup(ankr, u32(ankr, 4))?.(glyph)
  if (offset === undefined) return [0, 0]
  const at = u32(ankr, 8) + offset
  const count = u32(ankr, at)
  if (index >= count || !fits(ankr, at + 4, count, 4)) return [0, 0]
  return [i16(ankr, at + 4 + index * 4), i16(ankr, at + 6 + index * 4)]
}

const readAttachment = (bytes: Bytes, ankr: Bytes | undefined): Rules | undefined => {
  const machine = readMachine(bytes, extendedKind)
  if (machine === undefined) return undefined
  const flags = u32(bytes, 16)
  const kind = flags >>> 30
  const actions = flags & 0xffffff
  if (kind === 3 || actions > bytes.length) return undefined
  /** The points of the marked glyph and the current one that go together. */
  const pointsOf = (action: number, marked: number, current: number): readonly [Point, Point] | "none" | undefined => {
    if (kind === 2) {
      const at = actions + action * 8
      if (at + 8 > bytes.length) return undefined
      return [[i16(bytes, at), i16(bytes, at + 2)], [i16(bytes, at + 4), i16(bytes, at + 6)]]
    }
    if (ankr === undefined) return "none"
    const at = actions + action * 4
    if (at + 4 > bytes.length) return undefined
    return [anchorOf(ankr, marked, u16(bytes, at)), anchorOf(ankr, current, u16(bytes, at + 2))]
  }
  return byMachine(machine, ({ buffer, font: { scale }, isReversed }) => {
    let mark: number | undefined
    /** Whether the glyph was dealt with, also when it stays where it is. */
    const attach = (action: number, from: number): boolean => {
      const glyph = buffer.info[buffer.index]!
      const chain = isReversed ? buffer.index - from : from - buffer.index
      if (!isWithin(chain, -0x8000, 0x7fff)) {
        glyph.chain = 0
        return true
      }
      if (kind === 0) return true
      const points = pointsOf(action, buffer.info[from]?.id ?? 0, glyph.id)
      const across = points === undefined ? undefined : crossOffset(buffer, from, isReversed)
      if (points === undefined || across === undefined) return false
      if (points !== "none") {
        const [marked, current] = points
        glyph.xOffset = saturate(scale.x(marked[0]) - scale.x(current[0]))
        glyph.yOffset = saturate(scale.y(marked[1]) - scale.y(current[1]))
      }
      if (isHorizontal(buffer.direction)) glyph.yOffset = saturate(glyph.yOffset + across)
      else glyph.xOffset = saturate(glyph.xOffset + across)
      glyph.attachment = attachments.mark
      glyph.chain = chain
      buffer.scratch |= scratch.attachment
      return true
    }
    return ({ acts, first, marks }) => {
      if (mark !== undefined && acts && buffer.index < buffer.length && !attach(first, mark)) return
      if (marks) mark = buffer.index
    }
  })
}

const readRules = (part: KerningPart, isExtended: boolean, ankr: Bytes | undefined): Rules | undefined => {
  const { bytes, format, headerLength, tupleCount } = part
  if (!isExtended) {
    switch (format) {
      case 0:
        return readPairs(bytes, 8, u16(bytes, 0), (value) => value)
      case 1:
        return readOldStack(bytes)
      case 2:
        return readOldGrid(bytes, headerLength)
      case 3:
        return readSmallGrid(bytes)
    }
    return undefined
  }
  switch (format) {
    case 0:
      return readPairs(bytes, 16, u32(bytes, 0), resolveIn(bytes, tupleCount))
    case 1:
      return readStack(bytes, tupleCount)
    case 2:
      return readGrid(bytes, headerLength, tupleCount)
    case 4:
      return readAttachment(bytes, ankr)
    case 6:
      return readWideGrid(bytes, headerLength, tupleCount)
  }
  return undefined
}

const known = new WeakMap<KerningPart, { readonly rules: Rules | undefined }>()

const rulesOf = (part: KerningPart, isExtended: boolean, ankr: Bytes | undefined): Rules | undefined => {
  let own = known.get(part)
  if (own === undefined) known.set(part, own = { rules: readRules(part, isExtended, ankr) })
  return own.rules
}

const applyParts = (
  parts: ReadonlyArray<KerningPart>,
  isExtended: boolean,
  plan: ShapePlan,
  font: ShapingFont,
  buffer: GlyphBuffer
): void => {
  const backward = isBackward(buffer.direction)
  const ankr = font.face.tables.get("ankr")
  let isReversed = false
  let hasCross = false
  for (const part of parts) {
    const { isCross } = part
    if (part.isVariable || isHorizontal(buffer.direction) !== part.isHorizontal) continue
    const rules = rulesOf(part, isExtended, ankr)
    if (rules === undefined || (plan.applyGpos && (isCross || rules.isMachine))) continue
    if (!Arr.some(buffer.info, ({ id }) => rules.starts(id))) continue
    if (rules.completes !== undefined && !Arr.some(buffer.info, ({ id }) => rules.completes!(id))) continue
    if (!hasCross && isCross) {
      hasCross = true
      for (const glyph of buffer.info) {
        glyph.attachment = attachments.cursive
        glyph.chain = backward ? 1 : -1
      }
    }
    if ((part.isBackward !== backward) !== isReversed) {
      buffer.reverse()
      isReversed = !isReversed
    }
    if (!rules.isPlain || plan.requestedKerning) rules.apply({ font, plan, buffer, isCross, isReversed })
    if (!buffer.successful) break
  }
  if (isReversed) buffer.reverse()
  if (hasCross && (buffer.scratch & scratch.attachment) !== 0) buffer.unsafeToBreakAll()
}

export const positionKerx = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): void => {
  buffer.unsafeToConcatAll()
  applyParts(appleTables(font.face).kerx ?? [], true, plan, font, buffer)
}

export const positionKern = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): void =>
  applyParts(appleTables(font.face).kern ?? [], false, plan, font, buffer)
