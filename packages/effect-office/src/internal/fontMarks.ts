/**
 * Puts marks on letters for fonts that do not say where they go, by the shapes of both. The
 * rules follow HarfBuzz.
 *
 * @internal
 */
import type { LayoutGlyph } from "./fontLayout.ts"
import { type Outlines, readSfnt } from "./render/outlines.ts"
import type { ParsedFont } from "./ttf.ts"

/** The box around a glyph's shape. `top` is its upper edge, and `height` goes down from it. */
interface Box {
  readonly left: number
  readonly top: number
  readonly width: number
  readonly height: number
}

const empty: Box = { left: 0, top: 0, width: 0, height: 0 }

const outlinesOf = new WeakMap<ParsedFont, { readonly outlines: Outlines | undefined }>()

/** The box a TrueType glyph says it has, moved to where its metrics start it. */
const headerBox = (font: ParsedFont, glyph: number): Box => {
  const { bytes, tables } = font
  const loca = tables.get("loca")
  const glyf = tables.get("glyf")
  const hhea = tables.get("hhea")
  const hmtx = tables.get("hmtx")
  if (loca === undefined || glyf === undefined || hhea === undefined || hmtx === undefined) return empty
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const wide = font.indexToLocFormat !== 0
  const size = wide ? 4 : 2
  if (glyph >= font.numGlyphs || (glyph + 2) * size > loca.length) return empty
  const offsetOf = (index: number) =>
    wide ? view.getUint32(loca.offset + index * 4) : view.getUint16(loca.offset + index * 2) * 2
  const start = offsetOf(glyph)
  if (offsetOf(glyph + 1) - start < 10 || start + 10 > glyf.length) return empty
  const at = glyf.offset + start
  const measured = view.getUint16(hhea.offset + 34)
  const bearing = glyph < measured ? glyph * 4 + 2 : measured * 4 + (glyph - measured) * 2
  const left = view.getInt16(at + 2)
  const top = view.getInt16(at + 8)
  return {
    left: bearing + 2 <= hmtx.length ? view.getInt16(hmtx.offset + bearing) : left,
    top,
    width: view.getInt16(at + 6) - left,
    height: top - view.getInt16(at + 4)
  }
}

const boxOf = (font: ParsedFont, glyph: number): Box => {
  if (font.format === "truetype") return headerBox(font, glyph)
  let known = outlinesOf.get(font)
  if (known === undefined) {
    known = { outlines: readSfnt(font.bytes, font.directory) }
    outlinesOf.set(font, known)
  }
  const { outlines } = known
  if (outlines === undefined) return empty
  const { points } = outlines.outline(glyph)
  if (points.length === 0) return empty
  let left = Infinity
  let right = -Infinity
  let bottom = Infinity
  let top = -Infinity
  for (let i = 0; i < points.length; i += 2) {
    left = Math.min(left, points[i]!)
    right = Math.max(right, points[i]!)
    bottom = Math.min(bottom, points[i + 1]!)
    top = Math.max(top, points[i + 1]!)
  }
  const x = Math.round(left)
  const y = Math.round(top)
  return { left: x, top: y, width: Math.round(right) - x, height: y - Math.round(bottom) }
}

// Combining classes by what they ask for
const doubled: ReadonlySet<number> = new Set([233, 234])
const atLeft: ReadonlySet<number> = new Set([200, 218, 228])
const atRight: ReadonlySet<number> = new Set([216, 222, 232])
const below: ReadonlySet<number> = new Set([200, 202, 218, 220, 222, 233])
const above: ReadonlySet<number> = new Set([214, 216, 228, 230, 232, 234])
/** Marks that touch the letter; the others keep a gap. */
const touching: ReadonlySet<number> = new Set([200, 202, 214, 216])

/** Puts a mark on a box; answers the box around both, for the next mark of its kind. */
const placeMark = (font: ParsedFont, around: Box, mark: LayoutGlyph, rightToLeft: boolean): Box => {
  const box = boxOf(font, mark.id)
  const kind = mark.combining ?? 0
  mark.xOffset = 0
  mark.yOffset = 0
  if (doubled.has(kind)) {
    mark.xOffset = around.left + (rightToLeft ? 0 : around.width) - Math.trunc(box.width / 2) - box.left
  } else if (atLeft.has(kind)) mark.xOffset = around.left - box.left
  else if (atRight.has(kind)) mark.xOffset = around.left + around.width - box.width - box.left
  else mark.xOffset = around.left + Math.trunc((around.width - box.width) / 2) - box.left

  const gap = touching.has(kind) ? 0 : Math.trunc(font.unitsPerEm / 16)
  let { height, top } = around
  if (below.has(kind)) {
    height += gap
    mark.yOffset = top - height - box.top
    // A mark below never moves up
    if (mark.yOffset > 0) {
      height += mark.yOffset
      mark.yOffset = 0
    }
    height += box.height
  } else if (above.has(kind)) {
    top += gap
    height += gap
    mark.yOffset = top - (box.top - box.height)
    // A mark above moves down half as far as it could, for letters that are lower than usual
    if (mark.yOffset <= 0) {
      const up = Math.trunc(-mark.yOffset / 2)
      top += up
      height += up
      mark.yOffset += up
    }
    top += box.height
    height += box.height
  }
  return { ...around, top, height }
}

const placeAround = (
  font: ParsedFont,
  glyphs: ReadonlyArray<LayoutGlyph>,
  at: number,
  end: number,
  rightToLeft: boolean
): void => {
  const base = glyphs[at]!
  const own = boxOf(font, base.id)
  const letter: Box = { ...own, left: 0, top: own.top + base.yOffset, width: font.advanceWidths[base.id] ?? 0 }
  const parts = Math.max(1, base.components)
  let x = rightToLeft ? 0 : -base.xAdvance
  let part = letter
  let around = letter
  let lastPart = -1
  let lastKind = -1
  for (let i = at + 1; i < end; i++) {
    const mark = glyphs[i]!
    const kind = mark.combining ?? 0
    if (kind === 0) {
      x += rightToLeft ? mark.xAdvance : -mark.xAdvance
      continue
    }
    if (parts > 1) {
      const onPart = base.ligature !== 0 && base.ligature === mark.ligature && mark.component <= parts
        ? mark.component - 1
        : parts - 1
      if (onPart !== lastPart) {
        lastPart = onPart
        lastKind = -1
        part = {
          ...letter,
          left: Math.trunc(((rightToLeft ? parts - 1 - onPart : onPart) * letter.width) / parts),
          width: Math.trunc(letter.width / parts)
        }
      }
    }
    if (kind !== lastKind) {
      lastKind = kind
      around = part
    }
    around = placeMark(font, around, mark, rightToLeft)
    mark.xAdvance = 0
    mark.xOffset += x
  }
}

/** Puts the marks of a run on the letters before them. Glyphs have their advances already. */
export const placeMarks = (font: ParsedFont, glyphs: ReadonlyArray<LayoutGlyph>, rightToLeft: boolean): void => {
  for (let at = 0; at < glyphs.length;) {
    let end = at + 1
    while (end < glyphs.length && glyphs[end]!.combining !== undefined) end++
    if (glyphs[at]!.combining === undefined && end > at + 1) placeAround(font, glyphs, at, end, rightToLeft)
    at = end
  }
}
