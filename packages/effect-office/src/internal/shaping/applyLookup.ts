/**
 * Applies a lookup to all glyphs of a run.
 *
 * @internal
 */
import { isSeen, type Lookup, type LookupContext } from "./lookupContext.ts"

export interface LookupUse {
  readonly index: number
  /** Where the lookup is among those of the plan. Those of a group follow one another. */
  readonly slot: number
  readonly mask: number
  readonly autoNonJoiner: boolean
  readonly autoJoiner: boolean
  readonly randomShift: number
  readonly perSyllable: boolean
}

/** Applies the lookup in a slot of the index of the context, wherever it starts. */
export const applyLookup = (context: LookupContext, slot: number): void => {
  const { buffer, definitions, index, mask } = context
  const lookup = index.lookups[slot]
  if (lookup === undefined || buffer.length === 0 || mask === 0 || !buffer.charge(buffer.length >> 4)) return
  const { props } = lookup
  context.props = props
  const { info, length } = buffer
  if (lookup.reversed) {
    for (let i = length - 1; i >= 0 && buffer.successful; i--) {
      const glyph = info[i]!
      if ((glyph.mask & mask) === 0 || !index.starts(slot, glyph.id) || !isSeen(definitions, glyph, props)) continue
      buffer.index = i
      context.apply(lookup)
    }
    buffer.index = 0
    return
  }
  let next = nextStart(context, slot, 0)
  if (next === length) return
  if (!context.positioning) buffer.startWriting()
  buffer.index = 0
  while (buffer.successful) {
    if (next > buffer.index) buffer.nextGlyphs(next - buffer.index)
    if (buffer.index >= buffer.length) break
    if (!context.apply(lookup)) buffer.nextGlyph()
    next = nextStart(context, slot, buffer.index)
  }
  if (!context.positioning) buffer.finishWriting()
}

/** The first glyph from `from` on that a lookup applies to, or the length of the run. */
const nextStart = ({ buffer, definitions, index, mask, props }: LookupContext, slot: number, from: number): number => {
  const { info, length } = buffer
  for (; from < length; from++) {
    if (!index.changed) {
      from = index.next(slot, from)
      if (from >= length) break
    }
    const glyph = info[from]!
    if (
      (glyph.mask & mask) !== 0 && (!index.changed || index.starts(slot, glyph.id)) && isSeen(definitions, glyph, props)
    ) break
  }
  return from
}

/** Applies the lookups of a group that start at any glyph of the run, the way their features ask to. */
export const useLookups = (context: LookupContext, uses: ReadonlyArray<LookupUse>): void => {
  if (uses.length === 0) return
  const { buffer, index } = context
  const first = uses[0]!.slot
  const end = first + uses.length
  for (let slot = first; slot < end; slot++) {
    if (index.changed) index.startRun(buffer.info, buffer.length)
    slot = index.nextSlot(slot, end)
    if (slot === end) return
    if (!index.lookups[slot]!.digest.meets(buffer.digest)) continue
    const use = uses[slot - first]!
    context.mask = use.mask
    context.lastBase = -1
    context.lastBaseUntil = 0
    context.autoNonJoiner = use.autoNonJoiner
    context.autoJoiner = use.autoJoiner
    context.randomShift = use.randomShift
    context.perSyllable = use.perSyllable
    applyLookup(context, slot)
  }
}

/** Whether a lookup would replace exactly these glyphs. */
export const wouldReplace = (
  lookup: Lookup | undefined,
  glyphs: ReadonlyArray<number>,
  alone: boolean
): boolean => {
  if (lookup === undefined || glyphs.length === 0) return false
  for (const { subtable } of lookup.startsAt(glyphs[0]!)) if (subtable.wouldApply(glyphs, alone)) return true
  return false
}
