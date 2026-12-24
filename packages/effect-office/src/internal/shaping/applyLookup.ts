/**
 * Applies a lookup to all glyphs of a run.
 *
 * @internal
 */
import { isSeen, type Lookup, type LookupContext } from "./lookupContext.ts"

export interface LookupUse {
  readonly index: number
  readonly mask: number
  readonly autoNonJoiner: boolean
  readonly autoJoiner: boolean
  readonly randomShift: number
  readonly perSyllable: boolean
}

export const applyLookup = (context: LookupContext, lookup: Lookup): void => {
  const { buffer, definitions, mask } = context
  if (buffer.length === 0 || mask === 0 || !buffer.charge(buffer.length >> 4)) return
  const { digest, props } = lookup
  context.props = props
  if (lookup.reversed) {
    for (let i = buffer.length - 1; i >= 0 && buffer.successful; i--) {
      const glyph = buffer.info[i]!
      if (!digest.has(glyph.id) || (glyph.mask & mask) === 0 || !isSeen(definitions, glyph, props)) continue
      buffer.index = i
      context.apply(lookup)
    }
    buffer.index = 0
    return
  }
  if (!context.positioning) buffer.startWriting()
  buffer.index = 0
  while (buffer.successful) {
    const { index, info, length } = buffer
    let next = index
    for (; next < length; next++) {
      const glyph = info[next]!
      if (digest.has(glyph.id) && (glyph.mask & mask) !== 0 && isSeen(definitions, glyph, props)) break
    }
    if (next > index) buffer.nextGlyphs(next - index)
    if (buffer.index >= buffer.length) break
    if (!context.apply(lookup)) buffer.nextGlyph()
  }
  if (!context.positioning) buffer.finishWriting()
}

/** Applies a lookup the way a feature asks to. */
export const useLookup = (context: LookupContext, lookup: Lookup, use: LookupUse): void => {
  if (!lookup.digest.meets(context.buffer.digest)) return
  context.mask = use.mask
  context.lastBase = -1
  context.lastBaseUntil = 0
  context.autoNonJoiner = use.autoNonJoiner
  context.autoJoiner = use.autoJoiner
  context.randomShift = use.randomShift
  context.perSyllable = use.perSyllable
  applyLookup(context, lookup)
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
