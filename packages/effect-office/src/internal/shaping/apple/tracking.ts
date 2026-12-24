/**
 * Spaces text out for its size, by the values of `trak`.
 *
 * @internal
 */
import { type Glyph, type GlyphBuffer, isHorizontal, saturate } from "../buffer.ts"
import type { ShapingFont } from "../font.ts"
import { type Bytes, fits, i16, i32, u16, u32 } from "../tables.ts"

const { fround } = Math
const defaultSize = 12

const between = (from: number, to: number, part: number): number => fround(from + fround(part * fround(to - from)))

/** The value of a track for a size, between those of the sizes the font has values for. */
const valueFor = (trak: Bytes, track: number, sizes: number, sizeCount: number, size: number): number => {
  const values = u16(trak, track + 6)
  if (!fits(trak, values, sizeCount, 2)) return 0
  const sizeAt = (index: number): number => fround(i32(trak, sizes + index * 4) / 65536)
  const valueAt = (index: number): number => i16(trak, values + index * 2)
  for (let i = 0; i < sizeCount; i++) {
    const upper = sizeAt(i)
    if (upper < size) continue
    if (i === 0) return valueAt(0)
    const lower = sizeAt(i - 1)
    if (upper === lower) return (valueAt(i - 1) + valueAt(i)) / 2
    return between(valueAt(i - 1), valueAt(i), fround(fround(size - lower) / fround(upper - lower)))
  }
  return valueAt(sizeCount - 1)
}

/** The value of the track that is neither tight nor loose. */
const normalTracking = (trak: Bytes, at: number, size: number): number => {
  if (at === 0) return 0
  const trackCount = u16(trak, at)
  const sizeCount = u16(trak, at + 2)
  const sizes = u32(trak, at + 4)
  if (trackCount === 0 || sizeCount === 0 || !fits(trak, sizes, sizeCount, 4)) return 0
  const trackAt = (index: number): number => at + 8 + index * 8
  const kindOf = (index: number): number => i32(trak, trackAt(index))
  const valueOf = (index: number): number => valueFor(trak, trackAt(index), sizes, sizeCount, size)
  if (trackCount === 1) return valueOf(0)
  let from = 0
  while (from + 1 < trackCount && kindOf(from + 1) <= 0) from++
  let to = trackCount - 1
  while (to > 0 && kindOf(to - 1) >= 0) to--
  if (from === to) return valueOf(from)
  if (kindOf(from) === kindOf(to)) return (valueOf(from) + valueOf(to)) / 2
  return between(valueOf(from), valueOf(to), fround(-kindOf(from) / (kindOf(to) - kindOf(from))))
}

const inGrapheme = (_: Glyph, right: Glyph): boolean => right.isContinuation

export const track = (font: ShapingFont, buffer: GlyphBuffer, pointSize: number | undefined): void => {
  const trak = font.face.tables.get("trak")
  if (trak === undefined) return
  const size = pointSize === undefined || pointSize <= 0 ? defaultSize : fround(pointSize)
  const horizontal = isHorizontal(buffer.direction)
  const value = normalTracking(trak, u16(trak, horizontal ? 6 : 8), size)
  const change = horizontal ? font.scale.xFrom(value) : font.scale.yFrom(value)
  for (let start = 0; start < buffer.length; start = buffer.groupEnd(start, inGrapheme)) {
    const glyph = buffer.info[start]!
    if (horizontal) glyph.xAdvance = saturate(glyph.xAdvance + change)
    else glyph.yAdvance = saturate(glyph.yAdvance - change)
  }
}
