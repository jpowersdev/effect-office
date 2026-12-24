/**
 * Stands in for what a font lacks: widths of spaces, and places for marks.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { category, type Direction, type Glyph, type GlyphBuffer, isBackward, isHorizontal } from "./buffer.ts"
import { scriptDirection, spaces } from "./characters.ts"
import type { ShapingFont } from "./font.ts"
import type { Extents } from "./scale.ts"
import type { ShapePlan } from "./shaper.ts"

/** Where a mark goes, as combining classes of Unicode. */
const places = {
  belowLeftAttached: 200,
  belowAttached: 202,
  aboveAttached: 214,
  aboveRightAttached: 216,
  belowLeft: 218,
  below: 220,
  belowRight: 222,
  aboveLeft: 228,
  above: 230,
  aboveRight: 232,
  doubleBelow: 233,
  doubleAbove: 234
} as const

// Those of Hebrew and Arabic are the ones `combiningClassOf` changed
const placeByClass: ReadonlyMap<number, number> = new Map([
  [22, places.below],
  [15, places.below],
  [16, places.below],
  [17, places.below],
  [23, places.below],
  [18, places.below],
  [19, places.below],
  [20, places.below],
  [21, places.below],
  [24, places.below],
  [25, places.below],
  [13, places.aboveAttached],
  [10, places.aboveRight],
  [11, places.aboveLeft],
  [14, places.aboveLeft],
  [26, places.above],
  [28, places.above],
  [29, places.above],
  [31, places.above],
  [32, places.above],
  [27, places.above],
  [34, places.above],
  [35, places.above],
  [36, places.above],
  [30, places.below],
  [33, places.below],
  [3, places.belowRight],
  [107, places.aboveRight],
  [118, places.below],
  [122, places.above],
  [129, places.below],
  [132, places.above],
  [131, places.below]
])

// Thai and Lao vowels, which Unicode gives no place
const placeByCode: ReadonlyMap<number, number> = new Map([
  ...Arr.map(
    [0xe31, 0xe34, 0xe35, 0xe36, 0xe37, 0xe47, 0xe4c, 0xe4d, 0xe4e],
    (code) => [code, places.aboveRight] as const
  ),
  ...Arr.map([0xeb1, 0xeb4, 0xeb5, 0xeb6, 0xeb7, 0xebb, 0xecc, 0xecd], (code) => [code, places.above] as const),
  [0xebc, places.below]
])

/** Turns the classes of marks into the places they go. */
export const placeMarks = (buffer: GlyphBuffer): void => {
  for (const glyph of buffer.info) {
    if (glyph.generalCategory !== category.nonSpacingMark) continue
    const own = glyph.combiningClass
    if (own >= 200) continue
    const place = own === 0 ? placeByCode.get(glyph.id) ?? 0 : glyph.id === 0xe3a ? places.belowRight : own
    glyph.combiningClass = placeByClass.get(place) ?? place
  }
}

const isPassedOver = (glyph: Glyph): boolean => glyph.isUnicodeMark || glyph.isHidden || glyph.isIgnorable

type Box = { -readonly [K in keyof Extents]: number }

const attachedPlaces: ReadonlySet<number> = new Set([
  places.belowLeftAttached,
  places.belowAttached,
  places.aboveAttached,
  places.aboveRightAttached
])
const belowPlaces: ReadonlySet<number> = new Set([
  places.doubleBelow,
  places.belowLeft,
  places.below,
  places.belowRight,
  places.belowLeftAttached,
  places.belowAttached
])
const abovePlaces: ReadonlySet<number> = new Set([
  places.doubleAbove,
  places.aboveLeft,
  places.above,
  places.aboveRight,
  places.aboveAttached,
  places.aboveRightAttached
])
const leftPlaces: ReadonlySet<number> = new Set([places.belowLeftAttached, places.belowLeft, places.aboveLeft])
const rightPlaces: ReadonlySet<number> = new Set([places.aboveRightAttached, places.belowRight, places.aboveRight])

const positionMark = (font: ShapingFont, direction: Direction, mark: Glyph, base: Box, place: number): void => {
  const own = font.extents(mark.id)
  if (own === undefined) return
  const gap = font.scale.y(Math.trunc(font.face.unitsPerEm / 16))
  if ((place === places.doubleBelow || place === places.doubleAbove) && isHorizontal(direction)) {
    mark.xOffset = base.x + (isBackward(direction) ? 0 : base.width) - Math.trunc(own.width / 2) - own.x
  } else if (leftPlaces.has(place)) mark.xOffset = base.x - own.x
  else if (rightPlaces.has(place)) mark.xOffset = base.x + base.width - own.width - own.x
  else mark.xOffset = base.x + Math.trunc((base.width - own.width) / 2) - own.x

  mark.yOffset = 0
  if (belowPlaces.has(place)) {
    if (!attachedPlaces.has(place)) base.height -= gap
    mark.yOffset = base.y + base.height - own.y
    // Never moves a mark up that is drawn below
    if ((gap > 0) === (mark.yOffset > 0)) {
      base.height -= mark.yOffset
      mark.yOffset = 0
    }
    base.height += own.height
  } else if (abovePlaces.has(place)) {
    if (!attachedPlaces.has(place)) {
      base.y += gap
      base.height -= gap
    }
    mark.yOffset = base.y - (own.y + own.height)
    // Moves a mark down only half of the way
    if ((gap > 0) !== (mark.yOffset > 0)) {
      const correction = -Math.trunc(mark.yOffset / 2)
      base.y += correction
      base.height -= correction
      mark.yOffset += correction
    }
    base.y -= own.height
    base.height += own.height
  }
}

const zeroMarks = (buffer: GlyphBuffer, start: number, end: number, adjust: boolean): void => {
  for (let i = start; i < end; i++) {
    const glyph = buffer.info[i]!
    if (glyph.generalCategory !== category.nonSpacingMark) continue
    if (adjust) {
      glyph.xOffset -= glyph.xAdvance
      glyph.yOffset -= glyph.yAdvance
    }
    glyph.xAdvance = 0
    glyph.yAdvance = 0
  }
}

const positionAround = (
  plan: ShapePlan,
  font: ShapingFont,
  buffer: GlyphBuffer,
  start: number,
  end: number,
  adjust: boolean
): void => {
  buffer.unsafeToBreak(start, end)
  const base = buffer.info[start]!
  const extents = font.extents(base.id)
  if (extents === undefined) {
    zeroMarks(buffer, start + 1, end, adjust)
    return
  }
  // A mark goes with the width of the base, not with its ink
  const whole: Box = {
    x: base.xOffset,
    y: extents.y + base.yOffset,
    width: font.hAdvance(base.id),
    height: extents.height
  }
  const id = base.ligatureId
  const count = base.componentCount
  const forward = !isBackward(buffer.direction)
  let x = forward ? -base.xAdvance : 0
  let y = forward ? -base.yAdvance : 0
  let lastComponent = -1
  let lastPlace = 255
  let part = whole
  let cluster = { ...whole }
  for (let i = start + 1; i < end; i++) {
    const mark = buffer.info[i]!
    const place = mark.combiningClass
    if (place === 0) {
      x += forward ? -mark.xAdvance : mark.xAdvance
      y += forward ? -mark.yAdvance : mark.yAdvance
      continue
    }
    if (count > 1) {
      let component = mark.component - 1
      if (id === 0 || id !== mark.ligatureId || component >= count) component = count - 1
      if (lastComponent !== component) {
        lastComponent = component
        lastPlace = 255
        const direction = isHorizontal(plan.direction) ? plan.direction : scriptDirection(plan.script) ?? "ltr"
        const from = direction === "ltr" ? component : count - 1 - component
        part = {
          ...whole,
          x: whole.x + Math.trunc((from * whole.width) / count),
          width: Math.trunc(whole.width / count)
        }
      }
    }
    if (lastPlace !== place) {
      lastPlace = place
      cluster = { ...part }
    }
    positionMark(font, buffer.direction, mark, cluster, place)
    mark.xAdvance = 0
    mark.yAdvance = 0
    mark.xOffset += x
    mark.yOffset += y
  }
}

/** Places marks by the boxes around the ink of the glyphs. */
export const positionMarks = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer, adjust: boolean): void => {
  const { info, length } = buffer
  const position = (start: number, end: number): void => {
    for (let i = start; i < end; i++) {
      if (info[i]!.isUnicodeMark) continue
      let last = i + 1
      while (last < end && isPassedOver(info[last]!)) last++
      positionAround(plan, font, buffer, i, last, adjust)
      i = last - 1
    }
  }
  let start = 0
  for (let i = 1; i <= length; i++) {
    if (i < length && isPassedOver(info[i]!)) continue
    if (i - start > 1) position(start, i)
    start = i
  }
}

export const fallbackSpaces = (font: ShapingFont, buffer: GlyphBuffer): void => {
  const horizontal = isHorizontal(buffer.direction)
  const { unitsPerEm } = font.face
  for (const glyph of buffer.info) {
    if (!glyph.isUnicodeSpace || glyph.isLigated) continue
    const kind = glyph.spaceFallback
    const set = (length: number): void => {
      if (horizontal) glyph.xAdvance = font.scale.x(length)
      else glyph.yAdvance = 0 - font.scale.y(length)
    }
    const copy = (other: number): void => {
      if (horizontal) glyph.xAdvance = font.hAdvance(other)
      else glyph.yAdvance = font.vAdvance(other)
    }
    if (kind > 0 && kind <= 16) set(Math.trunc((unitsPerEm + (kind >> 1)) / kind))
    else if (kind === spaces.fourOfEighteen) set(Math.trunc((unitsPerEm * 4) / 18))
    else if (kind === spaces.figure) {
      for (let digit = 0x30; digit <= 0x39; digit++) {
        const own = font.glyph(digit)
        if (own === 0) continue
        copy(own)
        break
      }
    } else if (kind === spaces.punctuation) {
      const own = font.glyph(0x2e) || font.glyph(0x2c)
      if (own !== 0) copy(own)
    } else if (kind === spaces.narrow) {
      if (horizontal) glyph.xAdvance = Math.trunc(glyph.xAdvance / 2)
      else glyph.yAdvance = Math.trunc(glyph.yAdvance / 2)
    }
  }
}
