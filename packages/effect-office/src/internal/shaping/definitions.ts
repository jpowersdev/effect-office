/**
 * What `GDEF` says of the glyphs of a font.
 *
 * @internal
 */
import { glyphBits } from "./buffer.ts"
import type { GlyphDefinitions } from "./lookupContext.ts"
import { rememberNumber } from "./memo.ts"
import { type Bytes, classesFrom, type Coverage, coverageFrom, u16, u32, uint } from "./tables.ts"
import { type Delta, type Place, readStore } from "./variations.ts"

/**
 * The lengths of the `GDEF`, `GSUB` and `GPOS` of fonts whose `GDEF` says that marks are not
 * marks, so that it is better not to read it.
 */
const wrong: ReadonlySet<string> = new Set([
  "442 2874 42038",
  "430 2874 40662",
  "442 2874 39116",
  "430 2874 39374",
  "490 3046 41638",
  "478 3046 41902",
  "898 12554 46470",
  "910 12566 47732",
  "928 23298 59332",
  "940 23310 60732",
  "964 23836 60072",
  "976 23832 61456",
  "994 24474 60336",
  "1006 24470 61740",
  "1006 24576 61346",
  "1018 24572 62828",
  "1006 24576 61352",
  "1018 24572 62834",
  "832 7324 47162",
  "844 7302 45474",
  "180 13054 7254",
  "192 12638 7254",
  "192 12690 7254",
  "188 248 3852",
  "188 264 3426",
  "1058 47032 11818",
  "1046 47030 12600",
  "1058 71796 16770",
  "1046 71790 17862",
  "1046 71788 17112",
  "1058 71794 17514",
  "1330 109904 57938",
  "1330 109904 58972",
  "1004 59092 14836",
  "588 5078 14418",
  "588 5078 14238",
  "894 17162 33960",
  "894 17154 34472",
  "816 7868 17052",
  "816 7868 17138"
])

export interface Definitions {
  /** The definitions with the amounts of the variations at a place. */
  readonly at: (place: Place | undefined) => GlyphDefinitions
}

const none: GlyphDefinitions = { hasClasses: false, props: () => 0, inMarkSet: () => false, delta: undefined }

const readMarkSets = (bytes: Bytes, at: number): ReadonlyArray<Coverage | undefined> => {
  if (u16(bytes, at) !== 1) return []
  const count = u16(bytes, at + 2)
  const sets: Array<Coverage | undefined> = []
  for (let i = 0; i < count && at + 8 + i * 4 <= bytes.length; i++) {
    sets.push(coverageFrom(bytes, at, u32(bytes, at + 4 + i * 4)))
  }
  return sets
}

export const readDefinitions = (
  gdef: Bytes | undefined,
  gsub: Bytes | undefined,
  gpos: Bytes | undefined
): Definitions => {
  if (
    gdef === undefined || u16(gdef, 0) !== 1 ||
    wrong.has(`${gdef.length} ${gsub?.length ?? 0} ${gpos?.length ?? 0}`)
  ) return { at: () => none }
  const minor = u16(gdef, 2)
  const wide = minor >= 4
  const classesAt = wide && u32(gdef, 18) !== 0 ? u32(gdef, 18) : u16(gdef, 4)
  const attachAt = wide && u32(gdef, 30) !== 0 ? u32(gdef, 30) : u16(gdef, 10)
  const setsAt = wide && u32(gdef, 34) !== 0 ? u32(gdef, 34) : minor >= 2 ? u16(gdef, 12) : 0
  const store = minor >= 3 ? u32(gdef, 14) : 0
  const hasClasses = classesAt !== 0 && uint(gdef, classesAt, 2) !== 0
  const classOf = classesFrom(gdef, 0, classesAt)
  const attachOf = classesFrom(gdef, 0, attachAt)
  const sets = setsAt === 0 ? [] : readMarkSets(gdef, setsAt)
  const props = rememberNumber((glyph) => {
    switch (classOf(glyph)) {
      case 1:
        return glyphBits.base
      case 2:
        return glyphBits.ligature
      case 3:
        return glyphBits.mark | ((attachOf(glyph) & 0xff) << 8)
      default:
        return 0
    }
  })
  const inMarkSet = (glyph: number, set: number): boolean => (sets[set]?.get(glyph) ?? -1) >= 0
  return {
    at: (place) => {
      const delta: Delta | undefined = place === undefined || store === 0 ? undefined : readStore(gdef, store, place)
      return { hasClasses, props, inMarkSet, delta }
    }
  }
}
