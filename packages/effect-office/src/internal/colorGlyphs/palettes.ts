/**
 * The colors a font has for its glyphs (`CPAL`).
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { u16, u32 } from "../shaping/tables.ts"
import type { Color } from "./paint.ts"

export interface Palette {
  readonly colors: ReadonlyArray<Color>
  readonly name: number | undefined
  /** Whether the font says the palette is for light or dark backgrounds. */
  readonly light: boolean
  readonly dark: boolean
}

const none = 0xffff

/** Palettes can share their colors, so a small table could ask for a great many. */
const maxColors = 1 << 20

/** Reads the palettes of a font, up to the first that is damaged. */
export const readPalettes = (cpal: Uint8Array | undefined): ReadonlyArray<Palette> => {
  if (cpal === undefined || cpal.length < 12) return []
  const [version, entries, count, records] = [u16(cpal, 0), u16(cpal, 2), u16(cpal, 4), u32(cpal, 8)]
  if (count === 0 || entries === 0) return []
  const extra = 12 + count * 2
  const [types, labels] = version === 0 ? [0, 0] : [u32(cpal, extra), u32(cpal, extra + 4)]
  const nameAt = (at: number): number | undefined => {
    const id = at + 2 <= cpal.length ? u16(cpal, at) : none
    return id === none ? undefined : id
  }
  const colorAt = (at: number): Color => ({
    red: cpal[at + 2] ?? 0,
    green: cpal[at + 1] ?? 0,
    blue: cpal[at] ?? 0,
    alpha: (cpal[at + 3] ?? 255) / 255
  })
  const firsts = Arr.takeWhile(
    Arr.makeBy(Math.min(count, Math.ceil(maxColors / entries)), (i) => ({
      i,
      at: extra > cpal.length ? cpal.length : records + u16(cpal, 12 + i * 2) * 4
    })),
    ({ at }) => at + entries * 4 <= cpal.length
  )
  return Arr.map(firsts, ({ at, i }): Palette => {
    const type = types === 0 ? 0 : u32(cpal, types + i * 4)
    return {
      colors: Arr.makeBy(entries, (k) => colorAt(at + k * 4)),
      name: labels === 0 ? undefined : nameAt(labels + i * 2),
      light: (type & 1) !== 0,
      dark: (type & 2) !== 0
    }
  })
}

/** Writes a font's colors as one palette. */
export const writePalette = (colors: ReadonlyArray<Color>): Uint8Array => {
  const out = new Uint8Array(14 + colors.length * 4)
  const view = new DataView(out.buffer)
  view.setUint16(2, colors.length)
  view.setUint16(4, 1)
  view.setUint16(6, colors.length)
  view.setUint32(8, 14)
  for (const [i, { alpha, blue, green, red }] of colors.entries()) {
    out.set([blue, green, red, Math.round(alpha * 255)], 14 + i * 4)
  }
  return out
}
