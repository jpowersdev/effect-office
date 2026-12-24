/**
 * Shapes Hangul: puts jamo together to syllables the font has, and leaves the rest to its rules.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import type { GlyphBuffer } from "../buffer.ts"
import { describe } from "../characters.ts"
import type { ShapingFont } from "../font.ts"
import { perPlan, type Shaper } from "../shaper.ts"

const leadBase = 0x1100
const vowelBase = 0x1161
const tailBase = 0x11a7
const leadCount = 19
const vowelCount = 21
const tailCount = 28
const perLead = vowelCount * tailCount
const syllableBase = 0xac00
const syllableCount = leadCount * perLead

const lead = 1
const vowel = 2
const tail = 3

const inBlock = (code: number, start: number, count: number): boolean => code >= start && code < start + count
const isLead = (code: number): boolean => inBlock(code, 0x1100, 0x60) || inBlock(code, 0xa960, 29)
const isVowel = (code: number): boolean => inBlock(code, 0x1160, 0x48) || inBlock(code, 0xd7b0, 23)
const isTail = (code: number): boolean => inBlock(code, 0x11a8, 0x58) || inBlock(code, 0xd7cb, 49)
const isModernTail = (code: number): boolean => inBlock(code, tailBase + 1, tailCount - 1)
const isTone = (code: number): boolean => code === 0x302e || code === 0x302f

const isZeroWidth = (font: ShapingFont, code: number): boolean => {
  const glyph = font.glyph(code)
  return glyph !== 0 && font.hAdvance(glyph) === 0
}

const composeJamo = (font: ShapingFont, buffer: GlyphBuffer): void => {
  buffer.startWriting()
  // The last syllable written
  let start = 0
  let end = 0
  const codeAt = (ahead: number): number =>
    buffer.index + ahead < buffer.length ? buffer.info[buffer.index + ahead]!.id : 0
  while (buffer.index < buffer.length && buffer.successful) {
    const code = codeAt(0)
    if (isTone(code)) {
      if (start < end && end === buffer.outLength) {
        // A tone goes before its syllable, unless the font lays it over
        buffer.unsafeToBreakWritten(start, buffer.index)
        buffer.nextGlyph()
        if (buffer.successful && !isZeroWidth(font, code)) {
          buffer.mergeOutClusters(start, end + 1)
          const { out } = buffer
          const tone = out[end]!
          for (let i = end; i > start; i--) out[i] = out[i - 1]!
          out[start] = tone
        }
      } else if (!buffer.flags.noDottedCircle && font.hasGlyph(0x25cc)) {
        const overlaid = isZeroWidth(font, code)
        buffer.replaceGlyphs(1, overlaid ? [0x25cc, code] : [code, 0x25cc])
        if (!buffer.successful) break
        describe(buffer, buffer.out[buffer.outLength - (overlaid ? 2 : 1)]!)
      } else buffer.nextGlyph()
      start = end = buffer.outLength
      continue
    }

    start = buffer.outLength
    if (isLead(code) && isVowel(codeAt(1))) {
      const second = codeAt(1)
      const third = isTail(codeAt(2)) ? codeAt(2) : 0
      const count = third === 0 ? 2 : 3
      buffer.unsafeToBreak(buffer.index, buffer.index + count)
      if (
        inBlock(code, leadBase, leadCount) && inBlock(second, vowelBase, vowelCount) &&
        (third === 0 || isModernTail(third))
      ) {
        const syllable = syllableBase + (code - leadBase) * perLead + (second - vowelBase) * tailCount +
          (third === 0 ? 0 : third - tailBase)
        if (font.hasGlyph(syllable)) {
          buffer.replaceGlyphs(count, [syllable])
          end = start + 1
          continue
        }
      }
      for (let i = 0; i < count; i++) {
        buffer.info[buffer.index]!.auxiliary = lead + i
        buffer.nextGlyph()
      }
      end = start + count
      if (buffer.successful) buffer.mergeOutGraphemes(start, end)
      continue
    }
    if (inBlock(code, syllableBase, syllableCount)) {
      const hasGlyph = font.hasGlyph(code)
      const index = code - syllableBase
      const own = index % tailCount
      const next = codeAt(1)
      if (own === 0 && isModernTail(next)) {
        const closed = code + next - tailBase
        if (font.hasGlyph(closed)) {
          buffer.replaceGlyphs(2, [closed])
          end = start + 1
          continue
        }
        buffer.unsafeToBreak(buffer.index, buffer.index + 2)
      }
      const isOpened = own === 0 && isTail(next)
      if (!hasGlyph || isOpened) {
        const parts = [leadBase + Math.floor(index / perLead), vowelBase + Math.floor((index % perLead) / tailCount)]
        if (own !== 0) parts.push(tailBase + own)
        if (Arr.every(parts, (part) => font.hasGlyph(part))) {
          buffer.replaceGlyphs(1, parts)
          let count = parts.length
          if (hasGlyph && own === 0) {
            buffer.nextGlyph()
            count++
          }
          if (!buffer.successful) break
          end = start + count
          for (let i = 0; i < count; i++) buffer.out[start + i]!.auxiliary = [lead, vowel, tail][i]!
          buffer.mergeOutGraphemes(start, end)
          continue
        }
        if (isOpened) buffer.unsafeToBreak(buffer.index, buffer.index + 2)
      }
      if (hasGlyph) end = start + 1
    } else if (code === 0x25cc) end = start + 1
    buffer.nextGlyph()
  }
  buffer.finishWriting()
}

const masksOf = perPlan(({ map }) => ({
  jamo: [0, map.onMask("ljmo"), map.onMask("vjmo"), map.onMask("tjmo")],
  alternates: map.onMask("calt")
}))

export const hangulShaper: Shaper = {
  normalization: "none",
  zeroMarks: "never",
  fallbackPosition: true,
  collect: (map) => {
    map.add("ljmo")
    map.add("vjmo")
    map.add("tjmo")
  },
  // Rules for whole syllables would take jamo apart again
  override: (map) => map.add("calt"),
  preprocess: (_, font, buffer) => {
    for (const glyph of buffer.info) glyph.auxiliary = 0
    composeJamo(font, buffer)
  },
  setMasks: (plan, font, buffer) => {
    const { alternates, jamo } = masksOf(plan, font)
    for (const glyph of buffer.info) {
      glyph.mask |= jamo[glyph.auxiliary]!
      if (isLead(glyph.id) || isVowel(glyph.id) || isTail(glyph.id)) glyph.mask &= ~alternates
    }
  }
}
