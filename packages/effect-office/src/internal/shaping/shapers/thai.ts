/**
 * Shapes Thai and Lao: takes Sara Am apart, and picks the shifted marks that fonts from before
 * OpenType keep as private characters.
 *
 * @internal
 */
import { category, type GlyphBuffer } from "../buffer.ts"
import { setContinuation } from "../characters.ts"
import { substitutions } from "../featureMap.ts"
import type { ShapingFont } from "../font.ts"
import { isWithin } from "../numbers.ts"
import type { Shaper } from "../shaper.ts"

type Shift = "none" | "down" | "left" | "downLeft" | "cut"

// Each character with where fonts for Windows and for the Mac keep its shifted form
const shifted: Readonly<Record<Exclude<Shift, "none">, ReadonlyMap<number, readonly [number, number]>>> = {
  down: new Map([
    [0xe48, [0xf70a, 0xf88b]],
    [0xe49, [0xf70b, 0xf88e]],
    [0xe4a, [0xf70c, 0xf891]],
    [0xe4b, [0xf70d, 0xf894]],
    [0xe4c, [0xf70e, 0xf897]],
    [0xe38, [0xf718, 0xf89b]],
    [0xe39, [0xf719, 0xf89c]],
    [0xe3a, [0xf71a, 0xf89d]]
  ]),
  downLeft: new Map([
    [0xe48, [0xf705, 0xf88c]],
    [0xe49, [0xf706, 0xf88f]],
    [0xe4a, [0xf707, 0xf892]],
    [0xe4b, [0xf708, 0xf895]],
    [0xe4c, [0xf709, 0xf898]]
  ]),
  left: new Map([
    [0xe48, [0xf713, 0xf88a]],
    [0xe49, [0xf714, 0xf88d]],
    [0xe4a, [0xf715, 0xf890]],
    [0xe4b, [0xf716, 0xf893]],
    [0xe4c, [0xf717, 0xf896]],
    [0xe31, [0xf710, 0xf884]],
    [0xe34, [0xf701, 0xf885]],
    [0xe35, [0xf702, 0xf886]],
    [0xe36, [0xf703, 0xf887]],
    [0xe37, [0xf704, 0xf888]],
    [0xe47, [0xf712, 0xf889]],
    [0xe4d, [0xf711, 0xf899]]
  ]),
  cut: new Map([
    [0xe0d, [0xf70f, 0xf89a]],
    [0xe10, [0xf700, 0xf89e]]
  ])
}

const shiftedForm = (font: ShapingFont, code: number, shift: Shift): number => {
  const forms = shift === "none" ? undefined : shifted[shift].get(code)
  if (forms === undefined) return code
  return font.hasGlyph(forms[0]) ? forms[0] : font.hasGlyph(forms[1]) ? forms[1] : code
}

const consonants = { plain: 0, ascending: 1, removable: 2, descending: 3, none: 4 } as const
const consonantOf = (code: number): number => {
  if (code === 0xe1b || code === 0xe1d || code === 0xe1f) return consonants.ascending
  if (code === 0xe0d || code === 0xe10) return consonants.removable
  if (code === 0xe0e || code === 0xe0f) return consonants.descending
  return isWithin(code, 0xe01, 0xe2e) ? consonants.plain : consonants.none
}

const marks = { above: 0, below: 1, tone: 2, none: 3 } as const
const markOf = (code: number): number => {
  if (code === 0xe31 || isWithin(code, 0xe34, 0xe37) || code === 0xe47 || code === 0xe4d || code === 0xe4e) {
    return marks.above
  }
  if (isWithin(code, 0xe38, 0xe3a)) return marks.below
  return isWithin(code, 0xe48, 0xe4c) ? marks.tone : marks.none
}

type Edge = readonly [shift: Shift, next: number]
const aboveStarts = [0, 1, 0, 0, 3]
// By state and kind of mark
const above: ReadonlyArray<ReadonlyArray<Edge>> = [
  [["none", 3], ["none", 0], ["down", 3]],
  [["left", 2], ["none", 1], ["downLeft", 2]],
  [["none", 3], ["none", 2], ["left", 3]],
  [["none", 3], ["none", 3], ["none", 3]]
]
const belowStarts = [0, 0, 1, 2, 2]
const below: ReadonlyArray<ReadonlyArray<Edge>> = [
  [["none", 0], ["none", 2], ["none", 0]],
  [["none", 1], ["cut", 2], ["none", 1]],
  [["none", 2], ["down", 2], ["none", 2]]
]

const shiftMarks = (font: ShapingFont, buffer: GlyphBuffer): void => {
  let aboveState = aboveStarts[consonants.none]!
  let belowState = belowStarts[consonants.none]!
  let base = 0
  for (let i = 0; i < buffer.length; i++) {
    const glyph = buffer.info[i]!
    const mark = markOf(glyph.id)
    if (mark === marks.none) {
      const consonant = consonantOf(glyph.id)
      aboveState = aboveStarts[consonant]!
      belowState = belowStarts[consonant]!
      base = i
      continue
    }
    const [aboveShift, aboveNext] = above[aboveState]![mark]!
    const [belowShift, belowNext] = below[belowState]![mark]!
    aboveState = aboveNext
    belowState = belowNext
    const shift = aboveShift === "none" ? belowShift : aboveShift
    buffer.unsafeToBreak(base, i)
    const target = shift === "cut" ? buffer.info[base]! : glyph
    target.id = shiftedForm(font, target.id, shift)
  }
}

/** Whether a mark sits right above a base, in Thai and in Lao. */
const isAboveBase = (code: number): boolean => {
  const own = code & ~0x80
  return isWithin(own, 0xe34, 0xe37) || isWithin(own, 0xe47, 0xe4e) || own === 0xe31 || own === 0xe3b
}

/** Takes Sara Am apart into Nikhahit and Sara Aa, with Nikhahit before the tone marks. */
const splitSaraAm = (buffer: GlyphBuffer): void => {
  buffer.startWriting()
  while (buffer.index < buffer.length && buffer.successful) {
    const code = buffer.info[buffer.index]!.id
    if ((code & ~0x80) !== 0xe33) {
      buffer.nextGlyph()
      continue
    }
    buffer.outputGlyph(code - 0xe33 + 0xe4d)
    if (!buffer.successful) break
    const nikhahit = buffer.out[buffer.outLength - 1]!
    setContinuation(buffer, nikhahit)
    buffer.replaceGlyph(code - 1)
    if (!buffer.successful) break
    const { out, outLength: end } = buffer
    nikhahit.generalCategory = category.nonSpacingMark
    let start = end - 2
    while (start > 0 && isAboveBase(out[start - 1]!.id)) start--
    if (start < end - 2) {
      buffer.mergeOutClusters(start, end)
      for (let i = end - 2; i > start; i--) out[i] = out[i - 1]!
      out[start] = nikhahit
    }
    if (start > 0) buffer.mergeOutGraphemes(start - 1, end)
  }
  buffer.finishWriting()
}

export const thaiShaper: Shaper = {
  normalization: "composed",
  zeroMarks: "late",
  fallbackPosition: false,
  preprocess: (plan, font, buffer) => {
    splitSaraAm(buffer)
    if (plan.script === "Thai" && plan.map.scripts[substitutions]?.found !== true) shiftMarks(font, buffer)
  }
}
