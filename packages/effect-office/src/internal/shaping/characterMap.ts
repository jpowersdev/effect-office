/**
 * Finds the glyphs of characters, from `cmap`.
 *
 * @internal
 */
import * as Str from "effect/String"
import { simplifiedArabicCodes, traditionalArabicCodes } from "./symbolData.ts"
import { type Bytes, fits, i16, u16, u24, u32, u8 } from "./tables.ts"

export interface CharacterMap {
  /** The glyph of a character, or 0. */
  readonly glyph: (code: number) => number
  /** The glyph of a character with a variation selector after it, or 0. */
  readonly variant: (code: number, selector: number) => number
}

type Lookup = (code: number) => number

const readFormat = (bytes: Bytes, at: number): Lookup | undefined => {
  switch (u16(bytes, at)) {
    case 0:
      return (code) => code < 256 ? u8(bytes, at + 6 + code) : 0
    case 4: {
      const count = u16(bytes, at + 6) >> 1
      const ends = at + 14
      const starts = ends + count * 2 + 2
      const deltas = starts + count * 2
      const ranges = deltas + count * 2
      return (code) => {
        if (code > 0xffff) return 0
        let low = 0
        let high = count
        while (low < high) {
          const middle = (low + high) >> 1
          if (u16(bytes, ends + middle * 2) < code) low = middle + 1
          else high = middle
        }
        if (low >= count) return 0
        const start = u16(bytes, starts + low * 2)
        if (code < start) return 0
        const delta = u16(bytes, deltas + low * 2)
        const range = u16(bytes, ranges + low * 2)
        if (range === 0) return (code + delta) & 0xffff
        const glyph = u16(bytes, ranges + low * 2 + range + (code - start) * 2)
        return glyph === 0 ? 0 : (glyph + delta) & 0xffff
      }
    }
    case 6: {
      const first = u16(bytes, at + 6)
      const count = u16(bytes, at + 8)
      return (code) => code >= first && code - first < count ? u16(bytes, at + 10 + (code - first) * 2) : 0
    }
    case 10: {
      const first = u32(bytes, at + 12)
      const count = u32(bytes, at + 16)
      return (code) => code >= first && code - first < count ? u16(bytes, at + 20 + (code - first) * 2) : 0
    }
    case 12:
    case 13: {
      const each = u16(bytes, at) === 12 ? 1 : 0
      const count = u32(bytes, at + 12)
      const groups = at + 16
      if (!fits(bytes, groups, count, 12)) return () => 0
      return (code) => {
        let low = 0
        let high = count
        while (low < high) {
          const middle = (low + high) >> 1
          if (u32(bytes, groups + middle * 12 + 4) < code) low = middle + 1
          else high = middle
        }
        const group = groups + low * 12
        const first = u32(bytes, group)
        return low >= count || code < first ? 0 : u32(bytes, group + 8) + (code - first) * each
      }
    }
  }
  return undefined
}

/** How good a table is to find characters with, best first. */
const rankOf = (platform: number, encoding: number): number => {
  if (platform === 3) return encoding === 10 ? 100 : encoding === 1 ? 85 : encoding === 0 ? 75 : 10
  if (platform === 0) return encoding === 4 ? 95 : encoding === 6 ? 90 : encoding === 3 ? 80 : encoding < 3 ? 70 : 10
  return platform === 1 && encoding === 0 ? 40 : 10
}

// The characters of Mac OS Roman from 0x80 on
const macintosh = "ÄÅÇÉÑÖÜáàâäãåçéèêëíìîïñóòôöõúùûü†°¢£§•¶ß®©™´¨≠ÆØ∞±≤≥¥µ∂∑∏π∫ªºΩæø¿¡¬√ƒ≈∆«»…\u00a0ÀÃÕŒœ–—“”‘’÷◊ÿŸ⁄€‹›ﬁﬂ" +
  "‡·‚„‰ÂÊÁËÈÍÎÏÌÓÔ\uf8ffÒÚÛÙıˆ˜¯˘˙˚¸˝˛ˇ"

const macCode = (code: number): number => {
  if (code < 0x80) return code
  const index = code > 0xffff ? -1 : macintosh.indexOf(String.fromCharCode(code))
  return index < 0 ? -1 : index + 0x80
}

const readCodes = (runs: string): ReadonlyMap<number, number> => {
  const codes = new Map<number, number>()
  for (const [, from, to, more] of Str.matchAll(/([0-9a-f]+)>([0-9a-f]+)(?:\+([0-9a-f]+))?/g)(runs)) {
    const count = more === undefined ? 0 : Number.parseInt(more, 16)
    for (let i = 0; i <= count; i++) codes.set(Number.parseInt(from!, 16) + i, Number.parseInt(to!, 16) + i)
  }
  return codes
}
let simplified: ReadonlyMap<number, number> | undefined
let traditional: ReadonlyMap<number, number> | undefined

/** Where a font from before Unicode keeps Arabic, by what it notes in `OS/2`. */
const arabicCodes = (os2: Bytes | undefined): ReadonlyMap<number, number> | undefined => {
  if (os2 === undefined || u16(os2, 0) !== 0) return undefined
  const page = u16(os2, 62) & 0xff00
  if (page === 0xb200) return simplified ??= readCodes(simplifiedArabicCodes)
  if (page === 0xb300) return traditional ??= readCodes(traditionalArabicCodes)
  return undefined
}

const variantsAt = (bytes: Bytes, at: number, glyph: Lookup) => (code: number, selector: number): number => {
  const count = u32(bytes, at + 6)
  let low = 0
  let high = count
  while (low < high) {
    const middle = Math.floor((low + high) / 2)
    if (u24(bytes, at + 10 + middle * 11) < selector) low = middle + 1
    else high = middle
  }
  const record = at + 10 + low * 11
  if (low >= count || u24(bytes, record) !== selector) return 0
  const usual = u32(bytes, record + 3)
  if (usual !== 0) {
    const ranges = u32(bytes, at + usual)
    let from = 0
    let to = ranges
    while (from < to) {
      const middle = Math.floor((from + to) / 2)
      const range = at + usual + 4 + middle * 4
      if (u24(bytes, range) + u8(bytes, range + 3) < code) from = middle + 1
      else to = middle
    }
    const range = at + usual + 4 + from * 4
    if (from < ranges && range + 4 <= bytes.length && code >= u24(bytes, range)) return glyph(code)
  }
  const own = u32(bytes, record + 7)
  if (own !== 0) {
    const pairs = u32(bytes, at + own)
    let from = 0
    let to = pairs
    while (from < to) {
      const middle = Math.floor((from + to) / 2)
      if (u24(bytes, at + own + 4 + middle * 5) < code) from = middle + 1
      else to = middle
    }
    const pair = at + own + 4 + from * 5
    if (from < pairs && u24(bytes, pair) === code) return u16(bytes, pair + 3)
  }
  return 0
}

const none: CharacterMap = { glyph: () => 0, variant: () => 0 }

export const readCharacterMap = (bytes: Bytes | undefined, os2: Bytes | undefined): CharacterMap => {
  if (bytes === undefined) return none
  let best: Lookup | undefined
  let rank = 0
  let kind = ""
  let variants = -1
  for (let i = 0; i < u16(bytes, 2) && 4 + i * 8 + 8 <= bytes.length; i++) {
    const platform = u16(bytes, 4 + i * 8)
    const encoding = i16(bytes, 4 + i * 8 + 2)
    const at = u32(bytes, 4 + i * 8 + 4)
    if (platform === 0 && encoding === 5 && u16(bytes, at) === 14) {
      if (variants < 0) variants = at
      continue
    }
    const own = rankOf(platform, encoding)
    if (own <= rank || at + 2 > bytes.length) continue
    const read = readFormat(bytes, at)
    if (read === undefined) continue
    best = read
    rank = own
    kind = `${platform} ${encoding}`
  }
  const raw = best ?? (() => 0)
  const arabic = kind === "3 0" ? arabicCodes(os2) : undefined
  const find: Lookup = kind === "1 0"
    ? (code) => {
      const own = macCode(code)
      return own < 0 ? 0 : raw(own)
    }
    : kind === "3 0"
    ? (code) => {
      const own = raw(code) || (code <= 0xff ? raw(code + 0xf000) : 0)
      if (own !== 0 || arabic === undefined) return own
      const other = arabic.get(code)
      return other === undefined ? 0 : raw(other)
    }
    : raw
  // Text repeats the same few characters
  const known = new Map<number, number>()
  const glyph: Lookup = (code) => {
    const own = known.get(code)
    if (own !== undefined) return own
    const found = find(code)
    known.set(code, found)
    return found
  }
  return { glyph, variant: variants < 0 ? none.variant : variantsAt(bytes, variants, glyph) }
}
