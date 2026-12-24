/**
 * The lookups of `GPOS`, which move glyphs, and what brings marks and joined letters to where
 * the glyphs they are attached to end up.
 *
 * @internal
 */
import { type Glyph, type GlyphBuffer, isBackward, isHorizontal, maxNesting, saturate, scratch } from "./buffer.ts"
import { readChainedContext, readContext } from "./contextLookups.ts"
import { type LookupContext, lookupFlags } from "./lookupContext.ts"
import { isWithin } from "./numbers.ts"
import { roundUp } from "./scale.ts"
import type { ReadSubtable } from "./substitution.ts"
import { type Bytes, classesFrom, type Coverage, coverageFrom, fits, i16, u16, u24, u32, uint } from "./tables.ts"

export const attachments = { mark: 1, cursive: 2 } as const

const never = () => false

const bitCount = (value: number): number => {
  let count = 0
  for (let bits = value & 0xff; bits !== 0; bits &= bits - 1) count++
  return count
}

const coverageOf = (bytes: Bytes, at: number, wide: boolean): Coverage | undefined =>
  coverageFrom(bytes, at, wide ? u32(bytes, at + 2) : u16(bytes, at + 2))

const variationOf = (context: LookupContext, bytes: Bytes, base: number, offset: number): number => {
  const { delta } = context.definitions
  if (offset === 0 || delta === undefined) return 0
  const at = base + offset
  return u16(bytes, at + 4) === 0x8000 ? delta(u16(bytes, at), u16(bytes, at + 2)) : 0
}

/** Moves a glyph by a value record. `base` is where the offsets of the record count from. */
const applyValue = (
  context: LookupContext,
  glyph: Glyph,
  bytes: Bytes,
  at: number,
  format: number,
  base: number
): boolean => {
  if (at + bitCount(format) * 2 > bytes.length) return false
  const { scale } = context
  const horizontal = isHorizontal(context.direction)
  if (format === 4) {
    const value = horizontal ? i16(bytes, at) : 0
    glyph.xAdvance += scale.x(value)
    return value !== 0
  }
  let worked = false
  let field = at
  const next = (): number => {
    const value = i16(bytes, field)
    field += 2
    return value
  }
  if ((format & 1) !== 0) {
    const value = next()
    if (value !== 0) worked = true
    glyph.xOffset += scale.x(value)
  }
  if ((format & 2) !== 0) {
    const value = next()
    if (value !== 0) worked = true
    glyph.yOffset += scale.y(value)
  }
  if ((format & 4) !== 0) {
    const value = next()
    if (horizontal) {
      if (value !== 0) worked = true
      glyph.xAdvance += scale.x(value)
    }
  }
  if ((format & 8) !== 0) {
    const value = next()
    if (!horizontal) {
      if (value !== 0) worked = true
      glyph.yAdvance -= scale.y(value)
    }
  }
  if ((format & 0xf0) === 0 || context.definitions.delta === undefined) return worked
  const move = (): number => {
    const value = variationOf(context, bytes, base, u16(bytes, field))
    field += 2
    return value
  }
  if ((format & 0x10) !== 0) {
    const value = move()
    if (value !== 0) worked = true
    glyph.xOffset += scale.xFrom(value)
  }
  if ((format & 0x20) !== 0) {
    const value = move()
    if (value !== 0) worked = true
    glyph.yOffset += scale.yFrom(value)
  }
  if ((format & 0x40) !== 0) {
    const value = move()
    if (horizontal) {
      if (value !== 0) worked = true
      glyph.xAdvance += scale.xFrom(value)
    }
  }
  if ((format & 0x80) !== 0) {
    const value = move()
    if (!horizontal) {
      if (value !== 0) worked = true
      glyph.yAdvance -= scale.yFrom(value)
    }
  }
  return worked
}

const readSingle = (bytes: Bytes, at: number): ReadSubtable | undefined => {
  const format = u16(bytes, at)
  if (!isWithin(format, 1, 4)) return undefined
  const wide = format > 2
  const valueAt = at + (wide ? 6 : 4)
  const values = u16(bytes, valueAt)
  const listed = format === 2 || format === 4
  const count = !listed ? Infinity : wide ? u24(bytes, valueAt + 2) : u16(bytes, valueAt + 2)
  const records = valueAt + 2 + (!listed ? 0 : wide ? 3 : 2)
  const size = listed ? bitCount(values) * 2 : 0
  return {
    coverage: coverageOf(bytes, at, wide),
    subtable: {
      wouldApply: never,
      apply: (context, index) => {
        if (index >= count) return false
        const { buffer } = context
        applyValue(context, buffer.info[buffer.index]!, bytes, records + index * size, values, at)
        buffer.index++
        return true
      }
    }
  }
}

/** Finds the second glyph of a pair, or answers -1. */
const secondOf = (context: LookupContext): number => {
  const { buffer, skipper } = context
  if (context.second === undefined) {
    const follower = context.follower()
    if (follower !== undefined && (follower.mask & context.mask) !== 0) {
      return context.second = context.followerEnd - 1
    }
    skipper.reset(false, buffer.index)
    if (skipper.next()) context.second = skipper.at
    else {
      context.second = -1
      buffer.unsafeToConcat(buffer.index, skipper.unsafe)
    }
  }
  return context.second
}

const applyPair = (
  context: LookupContext,
  second: number,
  bytes: Bytes,
  at: number,
  first: number,
  last: number,
  base: number
): boolean => {
  const { buffer } = context
  const { index, info } = buffer
  const moved = first !== 0 && applyValue(context, info[index]!, bytes, at, first, base)
  const movedSecond = last !== 0 && applyValue(context, info[second]!, bytes, at + bitCount(first) * 2, last, base)
  if (moved || movedSecond) buffer.unsafeToBreak(index, second + 1)
  else buffer.unsafeToConcat(index, second + 1)
  if (last !== 0) buffer.unsafeToBreak(index, second + 2)
  buffer.index = last === 0 ? second : second + 1
  return true
}

// A damaged font may claim any number of pairs, one list over another
const maxKeptPairs = 2048

const readPairs = (bytes: Bytes, at: number, wide: boolean): ReadSubtable => {
  const width = wide ? 3 : 2
  const formats = at + (wide ? 6 : 4)
  const first = u16(bytes, formats)
  const last = u16(bytes, formats + 2)
  const count = uint(bytes, formats + 4, width)
  const offsets = formats + 4 + width
  const usable = fits(bytes, offsets, count, width) ? count : 0
  const size = width + (bitCount(first) + bitCount(last)) * 2
  // The second glyphs of the pairs that start with each first one
  const seconds = new Map<number, Int32Array | undefined>()
  const secondsOf = (index: number, set: number): Int32Array | undefined => {
    if (seconds.has(index)) return seconds.get(index)
    const count = uint(bytes, set, width)
    const isKept = count <= maxKeptPairs && fits(bytes, set + width, count, size)
    const own = isKept
      ? Int32Array.from({ length: count }, (_, i) => uint(bytes, set + width + i * size, width))
      : undefined
    seconds.set(index, own)
    return own
  }
  return {
    coverage: coverageOf(bytes, at, wide),
    subtable: {
      wouldApply: never,
      apply: (context, index) => {
        const { buffer } = context
        const second = secondOf(context)
        if (second < 0 || index >= usable) return false
        const offset = uint(bytes, offsets + index * width, width)
        if (offset === 0) return false
        const set = at + offset
        const glyph = buffer.info[second]!.id
        const known = secondsOf(index, set)
        let low = 0
        let high = known === undefined ? uint(bytes, set, width) : known.length
        while (low < high) {
          const middle = (low + high) >> 1
          const record = set + width + middle * size
          if (record + width > bytes.length) return false
          const found = known === undefined ? uint(bytes, record, width) : known[middle]!
          if (found < glyph) low = middle + 1
          else if (found > glyph) high = middle
          else return applyPair(context, second, bytes, record + width, first, last, set)
        }
        buffer.unsafeToConcat(buffer.index, second + 1)
        return false
      }
    }
  }
}

const readPairClasses = (bytes: Bytes, at: number, wide: boolean): ReadSubtable | undefined => {
  const formats = at + (wide ? 6 : 4)
  const first = u16(bytes, formats)
  const last = u16(bytes, formats + 2)
  const classes = (place: number) =>
    classesFrom(bytes, at, wide ? u32(bytes, formats + 4 + place * 4) : u16(bytes, formats + 4 + place * 2))
  const counts = formats + (wide ? 12 : 8)
  const firstCount = u16(bytes, counts)
  const secondCount = u16(bytes, counts + 2)
  const matrix = counts + 4
  const size = (bitCount(first) + bitCount(last)) * 2
  if (!fits(bytes, matrix, firstCount * secondCount, size)) return undefined
  const firstOf = classes(0)
  const lastOf = classes(1)
  return {
    coverage: coverageOf(bytes, at, wide),
    subtable: {
      wouldApply: never,
      apply: (context) => {
        const { buffer } = context
        const second = secondOf(context)
        if (second < 0) return false
        const firstClass = firstOf(buffer.info[buffer.index]!.id)
        const secondClass = lastOf(buffer.info[second]!.id)
        if (firstClass >= firstCount || secondClass >= secondCount) {
          buffer.unsafeToConcat(buffer.index, second + 1)
          return false
        }
        const record = matrix + (firstClass * secondCount + secondClass) * size
        return applyPair(context, second, bytes, record, first, last, at)
      }
    }
  }
}

const readPair = (bytes: Bytes, at: number): ReadSubtable | undefined => {
  switch (u16(bytes, at)) {
    case 1:
      return readPairs(bytes, at, false)
    case 2:
      return readPairClasses(bytes, at, false)
    case 3:
      return readPairs(bytes, at, true)
    case 4:
      return readPairClasses(bytes, at, true)
  }
  return undefined
}

/** A point of a glyph that another glyph is put on. */
interface Anchor {
  readonly x: number
  readonly y: number
}

const anchorAt = (context: LookupContext, bytes: Bytes, at: number): Anchor | undefined => {
  const format = u16(bytes, at)
  if (!isWithin(format, 1, 3) || at + 6 > bytes.length) return undefined
  const x = i16(bytes, at + 2)
  const y = i16(bytes, at + 4)
  if (format !== 3 || context.definitions.delta === undefined) return { x, y }
  return {
    x: Math.fround(x + variationOf(context, bytes, at, u16(bytes, at + 6))),
    y: Math.fround(y + variationOf(context, bytes, at, u16(bytes, at + 8)))
  }
}

/** Turns around the chain that starts at a glyph, so that it ends there. */
const reverseChain = (info: ReadonlyArray<Glyph>, start: number, horizontal: boolean, parent: number): void => {
  const links: Array<readonly [Glyph, Glyph, number, number]> = []
  let at = start
  for (let i = 0; i <= maxNesting; i++) {
    const glyph = info[at]!
    const { attachment, chain } = glyph
    if (chain === 0 || (attachment & attachments.cursive) === 0) break
    glyph.chain = 0
    const next = at + chain
    if (next < 0 || next >= info.length || next === parent) break
    links.push([glyph, info[next]!, chain, attachment])
    at = next
  }
  for (let i = links.length - 1; i >= 0; i--) {
    const [glyph, next, chain, attachment] = links[i]!
    if (horizontal) next.yOffset = -glyph.yOffset
    else next.xOffset = -glyph.xOffset
    next.chain = -chain
    next.attachment = attachment
  }
}

const readCursive = (bytes: Bytes, at: number): ReadSubtable | undefined => {
  const format = u16(bytes, at)
  if (format !== 1 && format !== 2) return undefined
  const wide = format === 2
  const width = wide ? 3 : 2
  const coverage = coverageOf(bytes, at, wide)
  if (coverage === undefined) return undefined
  const countAt = at + (wide ? 6 : 4)
  const count = uint(bytes, countAt, width) * 2
  const offsets = countAt + width
  const usable = fits(bytes, offsets, count, width) ? count : 0
  const point = (context: LookupContext, index: number): Anchor | undefined => {
    const offset = index < usable ? uint(bytes, offsets + index * width, width) : 0
    return offset === 0 ? undefined : anchorAt(context, bytes, at + offset)
  }
  return {
    coverage,
    subtable: {
      wouldApply: never,
      apply: (context, index) => {
        const { buffer, direction, scale, skipper } = context
        const entry = point(context, index * 2)
        if (entry === undefined) return false
        const current = buffer.index
        skipper.reset(false, current)
        if (!skipper.previous()) {
          buffer.unsafeToConcatWritten(skipper.unsafe, current + 1)
          return false
        }
        const before = skipper.at
        const previous = buffer.info[before]!
        const glyph = buffer.info[current]!
        const previousIndex = coverage.get(previous.id)
        if (previousIndex < 0) return false
        const exit = point(context, previousIndex * 2 + 1)
        if (exit === undefined) {
          buffer.unsafeToConcatWritten(before, current + 1)
          return false
        }
        const realExitX = Math.fround(exit.x * scale.xReal)
        const realExitY = Math.fround(exit.y * scale.yReal)
        const realEntryX = Math.fround(entry.x * scale.xReal)
        const realEntryY = Math.fround(entry.y * scale.yReal)
        let xOffset = roundUp(Math.fround(realEntryX - realExitX))
        let yOffset = roundUp(Math.fround(realEntryY - realExitY))
        const exitX = roundUp(realExitX)
        const exitY = roundUp(realExitY)
        const entryX = roundUp(realEntryX)
        const entryY = roundUp(realEntryY)
        buffer.unsafeToBreak(before, current + 1)
        switch (direction) {
          case "ltr": {
            previous.xAdvance = exitX + previous.xOffset
            const moved = entryX + glyph.xOffset
            glyph.xAdvance -= moved
            glyph.xOffset -= moved
            break
          }
          case "rtl": {
            const moved = exitX + previous.xOffset
            previous.xAdvance -= moved
            previous.xOffset -= moved
            glyph.xAdvance = entryX + glyph.xOffset
            break
          }
          case "ttb": {
            previous.yAdvance = exitY + previous.yOffset
            const moved = entryY + glyph.yOffset
            glyph.yAdvance -= moved
            glyph.yOffset -= moved
            break
          }
          case "btt": {
            const moved = exitY + previous.yOffset
            previous.yAdvance -= moved
            previous.yOffset -= moved
            glyph.yAdvance = entryY
            break
          }
        }
        // One of the two glyphs follows the other in height. Which one, the lookup says.
        let child = before
        let parent = current
        if ((context.props & lookupFlags.rightToLeft) === 0) {
          child = current
          parent = before
          xOffset = -xOffset
          yOffset = -yOffset
        }
        const horizontal = isHorizontal(direction)
        reverseChain(buffer.info, child, horizontal, parent)
        const follower = buffer.info[child]!
        const chain = parent - child
        follower.attachment = attachments.cursive
        follower.chain = Math.abs(chain) > 0x7fff ? 0 : chain
        if (horizontal) follower.yOffset = yOffset
        else follower.xOffset = xOffset
        buffer.scratch |= scratch.attachment
        const leader = buffer.info[parent]!
        if (leader.chain === -follower.chain) {
          leader.chain = 0
          if (horizontal) leader.yOffset = 0
          else leader.xOffset = 0
        }
        buffer.index++
        return true
      }
    }
  }
}

/** How far a glyph is moved across the line, with the glyphs it follows. `undefined` on overwork. */
export const crossOffset = (buffer: GlyphBuffer, index: number, reversed: boolean): number | undefined => {
  const { info, length } = buffer
  const horizontal = isHorizontal(buffer.direction)
  let glyph = info[index]!
  let offset = horizontal ? glyph.yOffset : glyph.xOffset
  let links = 0
  while (links < length - 1 && (glyph.attachment & attachments.cursive) !== 0 && glyph.chain !== 0) {
    index += reversed ? -glyph.chain : glyph.chain
    if (index < 0 || index >= length) break
    glyph = info[index]!
    offset += horizontal ? glyph.yOffset : glyph.xOffset
    links++
  }
  return buffer.charge(links) ? offset : undefined
}

const attachMark = (context: LookupContext, base: Anchor, mark: Anchor, at: number): boolean => {
  const { buffer, scale } = context
  const { index } = buffer
  const across = crossOffset(buffer, at, false)
  if (across === undefined) return false
  buffer.unsafeToBreak(at, index + 1)
  const glyph = buffer.info[index]!
  const chain = at - index
  buffer.index++
  if (chain < -0x8000) {
    glyph.chain = 0
    return true
  }
  glyph.xOffset = scale.xFrom(Math.fround(base.x - mark.x))
  glyph.yOffset = scale.yFrom(Math.fround(base.y - mark.y))
  if (isHorizontal(context.direction)) glyph.yOffset = saturate(glyph.yOffset + across)
  else glyph.xOffset = saturate(glyph.xOffset + across)
  glyph.attachment = attachments.mark
  glyph.chain = chain
  buffer.scratch |= scratch.attachment
  return true
}

/** Whether marks may sit on a glyph: of the glyphs one was split into, only the first takes them. */
const takesMarks = (info: ReadonlyArray<Glyph>, index: number): boolean => {
  const glyph = info[index]!
  if (!glyph.isMultiplied || glyph.component === 0 || index === 0) return true
  const previous = info[index - 1]!
  return previous.isMark || !previous.isMultiplied || glyph.ligatureId !== previous.ligatureId ||
    glyph.component !== previous.component + 1
}
const isLigatureItself = (info: ReadonlyArray<Glyph>, index: number): boolean =>
  !info[index]!.isMultiplied || info[index]!.component === 0

/** Finds what the current mark sits on, going on from where the last mark stopped looking. */
const findBase = (
  context: LookupContext,
  accepts: (info: ReadonlyArray<Glyph>, index: number) => boolean,
  coverage: Coverage
): number => {
  const { buffer, skipper } = context
  const { index, info } = buffer
  if (context.lastBaseUntil > index) {
    context.lastBaseUntil = 0
    context.lastBase = -1
  }
  let base = context.lastBase
  skipper.reset(false, index)
  skipper.props = lookupFlags.ignoreMarks
  let at = index
  for (; at > context.lastBaseUntil; at--) {
    let seen = skipper.see(info[at - 1]!, 0)
    if (seen === 0 && !accepts(info, at - 1) && coverage.get(info[at - 1]!.id) < 0) seen = 2
    if (seen !== 2) {
      base = seen === 0 ? at - 1 : -1
      break
    }
  }
  if (!buffer.charge(index - at)) return -1
  context.lastBaseUntil = index
  context.lastBase = base
  if (base < 0) buffer.unsafeToConcatWritten(0, index + 1)
  return base
}

/** The anchors of marks, each with the class that says which anchor of a base it goes on. */
interface Marks {
  readonly classOf: (index: number) => number
  readonly anchor: (context: LookupContext, index: number) => Anchor | undefined
}
const marksAt = (bytes: Bytes, at: number, width: number): Marks => {
  const count = uint(bytes, at, width)
  const record = (index: number) => at + width + index * (2 + width)
  return {
    classOf: (index) => index >= count || record(index + 1) > bytes.length ? -1 : u16(bytes, record(index)),
    anchor: (context, index) => anchorAt(context, bytes, at + uint(bytes, record(index) + 2, width))
  }
}

/** Finds the anchor in a row and column of a table that starts with how many rows it has. */
const rowAnchor = (
  context: LookupContext,
  bytes: Bytes,
  at: number,
  countWidth: number,
  width: number,
  columns: number,
  row: number,
  column: number
): Anchor | undefined => {
  const rows = uint(bytes, at, countWidth)
  const offsets = at + countWidth
  if (row >= rows || column < 0 || column >= columns || !fits(bytes, offsets, rows * columns, width)) return undefined
  const offset = uint(bytes, offsets + (row * columns + column) * width, width)
  return offset === 0 ? undefined : anchorAt(context, bytes, at + offset)
}

/** What the three kinds of lookups for marks have in common: a mark goes on some other glyph. */
const readMarks = (
  bytes: Bytes,
  at: number,
  attach: (
    context: LookupContext,
    coverage: Coverage,
    array: number,
    columns: number,
    width: number,
    classOf: number
  ) => readonly [anchor: Anchor, at: number] | undefined
): ReadSubtable | undefined => {
  const format = u16(bytes, at)
  if (format !== 1 && format !== 2) return undefined
  const wide = format === 2
  const width = wide ? 3 : 2
  const offset = (place: number) => wide ? u32(bytes, at + place * 4 - 2) : u16(bytes, at + place * 2)
  const targets = coverageFrom(bytes, at, offset(2))
  const columnsAt = at + (wide ? 10 : 6)
  const columns = u16(bytes, columnsAt)
  const arrays = columnsAt + 2
  const markArray = wide ? u32(bytes, arrays) : u16(bytes, arrays)
  const array = wide ? u32(bytes, arrays + 4) : u16(bytes, arrays + 2)
  const marks = marksAt(bytes, at + markArray, width)
  return {
    coverage: coverageFrom(bytes, at, offset(1)),
    subtable: {
      wouldApply: never,
      apply: (context, index) => {
        if (targets === undefined || markArray === 0 || array === 0) return false
        const found = attach(context, targets, at + array, columns, width, marks.classOf(index))
        const mark = found === undefined ? undefined : marks.anchor(context, index)
        return mark !== undefined && attachMark(context, found![0], mark, found![1])
      }
    }
  }
}

const readMarkToBase = (bytes: Bytes, at: number): ReadSubtable | undefined =>
  readMarks(bytes, at, (context, coverage, array, columns, width, markClass) => {
    const { buffer } = context
    const base = findBase(context, takesMarks, coverage)
    if (base < 0) return undefined
    const row = coverage.get(buffer.info[base]!.id)
    if (row < 0) {
      buffer.unsafeToConcatWritten(base, buffer.index + 1)
      return undefined
    }
    const anchor = rowAnchor(context, bytes, array, width, width, columns, row, markClass)
    return anchor === undefined ? undefined : [anchor, base]
  })

const readMarkToLigature = (bytes: Bytes, at: number): ReadSubtable | undefined =>
  readMarks(bytes, at, (context, coverage, array, columns, width, markClass) => {
    const { buffer } = context
    const base = findBase(context, isLigatureItself, coverage)
    if (base < 0) return undefined
    const ligature = buffer.info[base]!
    const row = coverage.get(ligature.id)
    if (row < 0) {
      buffer.unsafeToConcatWritten(base, buffer.index + 1)
      return undefined
    }
    const count = uint(bytes, array, width)
    const offset = row < count && fits(bytes, array + width, count, width)
      ? uint(bytes, array + width + row * width, width)
      : 0
    if (offset === 0) return undefined
    const parts = u16(bytes, array + offset)
    if (!fits(bytes, array + offset + 2, parts * columns, width)) return undefined
    if (parts === 0) {
      buffer.unsafeToConcatWritten(base, buffer.index + 1)
      return undefined
    }
    // The mark goes on the part it was typed after, or on the last part.
    const mark = buffer.info[buffer.index]!
    const { component, ligatureId } = mark
    const part = ligatureId !== 0 && ligatureId === ligature.ligatureId && component > 0
      ? Math.min(component, parts)
      : parts
    const anchor = rowAnchor(context, bytes, array + offset, 2, width, columns, part - 1, markClass)
    return anchor === undefined ? undefined : [anchor, base]
  })

const readMarkToMark = (bytes: Bytes, at: number): ReadSubtable | undefined =>
  readMarks(bytes, at, (context, coverage, array, columns, width, markClass) => {
    const { buffer, skipper } = context
    const { index } = buffer
    skipper.reset(false, index)
    skipper.props = context.props & ~lookupFlags.ignored
    if (!skipper.previous()) {
      buffer.unsafeToConcatWritten(skipper.unsafe, index + 1)
      return undefined
    }
    const below = skipper.at
    const other = buffer.info[below]!
    const mark = buffer.info[index]!
    const same = mark.ligatureId === other.ligatureId
      ? mark.ligatureId === 0 || mark.component === other.component
      // One of the marks may be a ligature of marks itself.
      : (mark.ligatureId > 0 && mark.component === 0) || (other.ligatureId > 0 && other.component === 0)
    if (!other.isMark || !same) {
      buffer.unsafeToConcatWritten(below, index + 1)
      return undefined
    }
    const row = coverage.get(other.id)
    const anchor = row < 0 ? undefined : rowAnchor(context, bytes, array, 2, width, columns, row, markClass)
    return anchor === undefined ? undefined : [anchor, below]
  })

export const readPositioning = (bytes: Bytes, at: number, type: number): ReadSubtable | undefined => {
  switch (type) {
    case 1:
      return readSingle(bytes, at)
    case 2:
      return readPair(bytes, at)
    case 3:
      return readCursive(bytes, at)
    case 4:
      return readMarkToBase(bytes, at)
    case 5:
      return readMarkToLigature(bytes, at)
    case 6:
      return readMarkToMark(bytes, at)
    case 7:
      return readContext(bytes, at)
    case 8:
      return readChainedContext(bytes, at)
  }
  return undefined
}

/** Moves a glyph along with the one it is attached to, after moving that one. */
const follow = (
  buffer: GlyphBuffer,
  xSums: ReadonlyArray<number>,
  ySums: ReadonlyArray<number>,
  index: number,
  nesting: number
): void => {
  const { info } = buffer
  const glyph = info[index]!
  const { attachment, chain } = glyph
  glyph.chain = 0
  const at = index + chain
  if (at < 0 || at >= buffer.length || nesting === 0) return
  const parent = info[at]!
  if (parent.chain !== 0) follow(buffer, xSums, ySums, at, nesting - 1)
  const horizontal = isHorizontal(buffer.direction)
  if (attachment === attachments.cursive) {
    if (horizontal) glyph.yOffset += parent.yOffset
    else glyph.xOffset += parent.xOffset
  } else if (attachment === attachments.mark) {
    if (horizontal) glyph.xOffset += parent.xOffset
    else glyph.yOffset += parent.yOffset
    // The pen moves between the two, which the offset takes back.
    const step = isBackward(buffer.direction) ? 1 : 0
    const start = Math.min(at, index) + step
    const end = Math.max(at, index) + step
    const sign = (at < index) === (step === 1) ? 1 : -1
    glyph.xOffset = saturate(glyph.xOffset + sign * (xSums[end]! - xSums[start]!))
    glyph.yOffset = saturate(glyph.yOffset + sign * (ySums[end]! - ySums[start]!))
  }
}

/** Brings attached glyphs to where the glyphs they are attached to are. */
export const followAttachments = (buffer: GlyphBuffer): void => {
  if ((buffer.scratch & scratch.attachment) === 0) return
  const { info, length } = buffer
  const xSums = [0]
  const ySums = [0]
  for (let i = 0; i < length; i++) {
    xSums.push(xSums[i]! + info[i]!.xAdvance)
    ySums.push(ySums[i]! + info[i]!.yAdvance)
  }
  if (isBackward(buffer.direction)) {
    for (let i = length - 1; i >= 0; i--) if (info[i]!.chain !== 0) follow(buffer, xSums, ySums, i, maxNesting)
  } else for (let i = 0; i < length; i++) if (info[i]!.chain !== 0) follow(buffer, xSums, ySums, i, maxNesting)
}
