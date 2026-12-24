/**
 * Finds the parts of the tables of Apple's fonts that change glyphs, and those that move them.
 *
 * @internal
 */
import type { Face } from "../font.ts"
import { type Bytes, u16, u32 } from "../tables.ts"

export interface MorphFeature {
  readonly type: number
  readonly setting: number
  readonly enable: number
  readonly disable: number
}

export interface Part {
  /** What the header says of the part. The format is its low byte. */
  readonly coverage: number
  readonly flags: number
  /** The bytes after the header. */
  readonly bytes: Bytes
}

export interface MorphChain {
  readonly flags: number
  readonly features: ReadonlyArray<MorphFeature>
  readonly parts: ReadonlyArray<Part>
}

export interface MorphTable {
  /** Whether the table is `mort`, the older one. */
  readonly isOld: boolean
  readonly chains: ReadonlyArray<MorphChain>
}

export interface KerningPart {
  readonly format: number
  readonly bytes: Bytes
  readonly headerLength: number
  readonly isHorizontal: boolean
  readonly isCross: boolean
  readonly isVariable: boolean
  /** Whether the part goes over the run from its other end. */
  readonly isBackward: boolean
  /** How many values stand for one, in a font with variations. */
  readonly tupleCount: number
}

const maxParts = 1024

/** Splits what follows a header into parts that each start with their length. */
const split = (
  bytes: Bytes,
  at: number,
  count: number,
  lengthAt: (at: number) => number,
  read: (at: number, end: number) => void
): void => {
  for (let i = 0; i < count && at < bytes.length; i++) {
    const length = lengthAt(at)
    if (length === 0 || at + length > bytes.length) return
    read(at, at + length)
    at += length
  }
}

const readMorph = (bytes: Bytes | undefined, isOld: boolean): MorphTable | undefined => {
  if (bytes === undefined || bytes.length < 8) return undefined
  const chains: Array<MorphChain> = []
  let total = 0
  split(bytes, 8, u32(bytes, 4), (at) => u32(bytes, at + 4), (at, end) => {
    const featureCount = isOld ? u16(bytes, at + 8) : u32(bytes, at + 8)
    const partCount = isOld ? u16(bytes, at + 10) : u32(bytes, at + 12)
    total += partCount
    const start = at + (isOld ? 12 : 16)
    const partsAt = start + featureCount * 12
    if (partsAt > end) return
    const features: Array<MorphFeature> = []
    for (let i = 0; i < featureCount; i++) {
      const feature = start + i * 12
      features.push({
        type: u16(bytes, feature),
        setting: u16(bytes, feature + 2),
        enable: u32(bytes, feature + 4),
        disable: u32(bytes, feature + 8)
      })
    }
    const parts: Array<Part> = []
    const chain = bytes.subarray(0, end)
    if (total <= maxParts) {
      split(chain, partsAt, partCount, (part) => isOld ? u16(chain, part) : u32(chain, part), (part, partEnd) => {
        const header = isOld ? 8 : 12
        if (part + header > partEnd) return
        const coverage = isOld ? u16(chain, part + 2) : u32(chain, part + 4)
        parts.push({
          // The flags are in the high bits of either, and the format in the low ones
          coverage: isOld ? ((coverage << 16) | (coverage & 0xff)) >>> 0 : coverage,
          flags: u32(chain, part + header - 4),
          bytes: chain.subarray(part + header, partEnd)
        })
      })
    }
    chains.push({ flags: u32(bytes, at), features, parts })
  })
  return total > maxParts ? undefined : { isOld, chains }
}

const readKerx = (bytes: Bytes | undefined): ReadonlyArray<KerningPart> | undefined => {
  if (bytes === undefined || bytes.length < 8 || u32(bytes, 4) > maxParts) return undefined
  const parts: Array<KerningPart> = []
  split(bytes, 8, u32(bytes, 4), (at) => u32(bytes, at), (at, end) => {
    const coverage = u32(bytes, at + 4)
    if (at + 12 > end) return
    parts.push({
      format: coverage & 0xff,
      bytes: bytes.subarray(at + 12, end),
      headerLength: 12,
      isHorizontal: (coverage & 0x80000000) === 0,
      isCross: (coverage & 0x40000000) !== 0,
      isVariable: false,
      isBackward: (coverage & 0x10000000) !== 0,
      tupleCount: u32(bytes, at + 8)
    })
  })
  return parts
}

/** Reads `kern`, which has one form from Apple and one of Windows. */
const readKern = (bytes: Bytes | undefined): ReadonlyArray<KerningPart> | undefined => {
  if (bytes === undefined || bytes.length < 4) return undefined
  const isApple = u16(bytes, 0) !== 0
  if (isApple && bytes.length < 8) return undefined
  const count = isApple ? u32(bytes, 4) : u16(bytes, 2)
  if (count > maxParts) return undefined
  const parts: Array<KerningPart> = []
  const common = { isBackward: false, tupleCount: 0 }
  if (isApple) {
    split(bytes, 8, count, (at) => u32(bytes, at), (at, end) => {
      if (at + 8 > end) return
      const coverage = u16(bytes, at + 4)
      parts.push({
        ...common,
        format: coverage & 0xff,
        bytes: bytes.subarray(at + 8, end),
        headerLength: 8,
        isHorizontal: (coverage & 0x8000) === 0,
        isCross: (coverage & 0x4000) !== 0,
        isVariable: (coverage & 0x2000) !== 0
      })
    })
    return parts
  }
  let left = count
  // The last one goes on to the end, as it may be too long for its length to be right
  split(bytes, 4, count, (at) => --left === 0 ? bytes.length - at : u16(bytes, at + 2), (at, end) => {
    if (at + 6 > end) return
    const coverage = u16(bytes, at + 4)
    parts.push({
      ...common,
      format: coverage >> 8,
      bytes: bytes.subarray(at + 6, end),
      headerLength: 6,
      isHorizontal: (coverage & 1) !== 0,
      isCross: (coverage & 4) !== 0,
      isVariable: false
    })
  })
  return parts
}

export interface AppleTables {
  readonly morph: MorphTable | undefined
  readonly kerx: ReadonlyArray<KerningPart> | undefined
  readonly kern: ReadonlyArray<KerningPart> | undefined
}

const known = new WeakMap<Face, AppleTables>()

export const appleTables = (face: Face): AppleTables => {
  const found = known.get(face)
  if (found !== undefined) return found
  const { tables } = face
  const morx = tables.get("morx")
  // One release of a font for the Maghreb has `morx` rules that are broken
  const isBroken = morx?.length === 19892 && tables.get("GSUB")?.length === 2794 && tables.get("GDEF")?.length === 340
  const own = {
    morph: (isBroken ? undefined : readMorph(morx, false)) ?? readMorph(tables.get("mort"), true),
    kerx: readKerx(tables.get("kerx")),
    kern: readKern(tables.get("kern"))
  }
  known.set(face, own)
  return own
}
