/**
 * The glyphs of a run on their way through shaping. The model is the one of HarfBuzz: a list of
 * glyphs read from `index` and, while glyphs are substituted, a second list written alongside.
 *
 * Every step counts against `operations`, so a damaged or hostile font lays text out wrongly at
 * worst.
 *
 * @internal
 */
import * as Num from "effect/Number"
import { isWithin } from "./numbers.ts"

/** What is known of the character a glyph came from, as bits of `Glyph.unicode`. */
export const unicodeBits = {
  category: 0x1f,
  ignorable: 0x20,
  hidden: 0x40,
  continuation: 0x80,
  joiner: 0x100,
  nonJoiner: 0x200,
  variationSelector: 0x400,
  deleted: 0x800
} as const

/** What the font says of a glyph, as bits of `Glyph.props`. The class of a mark is above them. */
export const glyphBits = {
  base: 0x02,
  ligature: 0x04,
  mark: 0x08,
  substituted: 0x10,
  ligated: 0x20,
  multiplied: 0x40,
  preserved: 0x70
} as const

/** What a later step may do between glyphs, as the low bits of `Glyph.mask`. */
export const glyphFlags = {
  unsafeToBreak: 1,
  unsafeToConcat: 2,
  safeToInsertTatweel: 4,
  all: 7
} as const

/** General categories, in the order of HarfBuzz. */
export const category = {
  control: 0,
  format: 1,
  unassigned: 2,
  privateUse: 3,
  surrogate: 4,
  lowercaseLetter: 5,
  modifierLetter: 6,
  otherLetter: 7,
  titlecaseLetter: 8,
  uppercaseLetter: 9,
  spacingMark: 10,
  enclosingMark: 11,
  nonSpacingMark: 12,
  decimalNumber: 13,
  letterNumber: 14,
  otherNumber: 15,
  connectPunctuation: 16,
  dashPunctuation: 17,
  closePunctuation: 18,
  finalPunctuation: 19,
  initialPunctuation: 20,
  otherPunctuation: 21,
  openPunctuation: 22,
  currencySymbol: 23,
  modifierSymbol: 24,
  mathSymbol: 25,
  otherSymbol: 26,
  lineSeparator: 27,
  paragraphSeparator: 28,
  spaceSeparator: 29
} as const

export const isMarkCategory = (value: number): boolean => isWithin(value, 10, 12)

/** How marks and the glyphs they belong to share a cluster. */
export const clusterLevel = {
  monotoneGraphemes: 0,
  monotoneCharacters: 1,
  characters: 2,
  graphemes: 3
} as const

export type Direction = "ltr" | "rtl" | "ttb" | "btt"

export const isHorizontal = (direction: Direction): boolean => direction === "ltr" || direction === "rtl"
export const isBackward = (direction: Direction): boolean => direction === "rtl" || direction === "btt"

/** What a step found out about the buffer that a later one acts on. */
export const scratch = {
  fractionSlash: 1,
  ignorables: 2,
  spaceFallback: 4,
  attachment: 8,
  graphemeJoiner: 16,
  brokenSyllable: 32,
  selectorFallback: 64,
  continuations: 128,
  /** Reserved for the shaper of a script. */
  shaper: 0x01000000
} as const

export const maxContextLength = 64
export const maxNesting = 64
export const maxSyllableLength = 64
const maxInt = 0x7fffffff

/** Adds in 32 bits, stopping at the ends of the range. */
export const saturate = (value: number): number => value > maxInt ? maxInt : value < -maxInt - 1 ? -maxInt - 1 : value

export class Glyph {
  /** The character, and once the text is mapped to the font its glyph. */
  id: number
  cluster: number
  mask = 0
  unicode = 0
  props = 0
  ligature = 0
  syllable = 0
  category = 0
  auxiliary = 0
  /** The glyph found for the character while text is normalized. */
  nominal = 0
  xAdvance = 0
  yAdvance = 0
  xOffset = 0
  yOffset = 0
  /** How far away the glyph this one is attached to is, 0 for none, and how it is attached. */
  chain = 0
  attachment = 0
  constructor(id: number, cluster: number) {
    this.id = id
    this.cluster = cluster
  }
  clone(): Glyph {
    const copy = new Glyph(this.id, this.cluster)
    copy.mask = this.mask
    copy.unicode = this.unicode
    copy.props = this.props
    copy.ligature = this.ligature
    copy.syllable = this.syllable
    copy.category = this.category
    copy.auxiliary = this.auxiliary
    copy.nominal = this.nominal
    copy.xAdvance = this.xAdvance
    copy.yAdvance = this.yAdvance
    copy.xOffset = this.xOffset
    copy.yOffset = this.yOffset
    copy.chain = this.chain
    copy.attachment = this.attachment
    return copy
  }

  get generalCategory(): number {
    return this.unicode & unicodeBits.category
  }
  /** Sets the category and clears what only the old one could have. */
  set generalCategory(value: number) {
    this.unicode = value | (this.unicode & 0xe0)
  }
  get isUnicodeMark(): boolean {
    return isMarkCategory(this.unicode & unicodeBits.category)
  }
  get combiningClass(): number {
    return this.isUnicodeMark ? this.unicode >> 8 : 0
  }
  set combiningClass(value: number) {
    if (this.isUnicodeMark) this.unicode = (value << 8) | (this.unicode & 0xff)
  }
  get isUnicodeSpace(): boolean {
    return (this.unicode & unicodeBits.category) === category.spaceSeparator
  }
  get spaceFallback(): number {
    return this.isUnicodeSpace ? this.unicode >> 8 : 0
  }
  set spaceFallback(value: number) {
    if (this.isUnicodeSpace) this.unicode = (value << 8) | (this.unicode & 0xff)
  }
  hasFormat(bit: number): boolean {
    return (this.unicode & unicodeBits.category) === category.format && (this.unicode & bit) !== 0
  }
  get isVariationSelector(): boolean {
    return this.hasFormat(unicodeBits.variationSelector)
  }
  setVariationSelector(customize: boolean): void {
    if (customize) {
      this.generalCategory = category.format
      this.unicode |= unicodeBits.variationSelector
    } else this.generalCategory = category.nonSpacingMark
  }
  get isNonJoiner(): boolean {
    return this.hasFormat(unicodeBits.nonJoiner)
  }
  get isJoiner(): boolean {
    return this.hasFormat(unicodeBits.joiner)
  }
  get isDeleted(): boolean {
    return this.hasFormat(unicodeBits.deleted)
  }
  setDeleted(): void {
    this.generalCategory = category.format
    this.unicode |= unicodeBits.deleted | unicodeBits.hidden
  }
  get isIgnorable(): boolean {
    return (this.unicode & unicodeBits.ignorable) !== 0 && (this.props & glyphBits.substituted) === 0
  }
  get isHidden(): boolean {
    return (this.unicode & unicodeBits.hidden) !== 0
  }
  get isContinuation(): boolean {
    return (this.unicode & unicodeBits.continuation) !== 0
  }

  get isBase(): boolean {
    return (this.props & glyphBits.base) !== 0
  }
  get isLigature(): boolean {
    return (this.props & glyphBits.ligature) !== 0
  }
  get isMark(): boolean {
    return (this.props & glyphBits.mark) !== 0
  }
  get isSubstituted(): boolean {
    return (this.props & glyphBits.substituted) !== 0
  }
  get isLigated(): boolean {
    return (this.props & glyphBits.ligated) !== 0
  }
  get isMultiplied(): boolean {
    return (this.props & glyphBits.multiplied) !== 0
  }
  /** Whether the glyph is a ligature that was not taken apart again. */
  get isWholeLigature(): boolean {
    return (this.props & (glyphBits.ligated | glyphBits.multiplied)) === glyphBits.ligated
  }

  get ligatureId(): number {
    return this.ligature >> 5
  }
  /** The part of a ligature a mark belongs to, from 1, or 0 for the ligature itself. */
  get component(): number {
    return (this.ligature & 0x10) === 0 ? this.ligature & 0x0f : 0
  }
  get componentCount(): number {
    return (this.props & glyphBits.ligature) !== 0 && (this.ligature & 0x10) !== 0 ? this.ligature & 0x0f : 1
  }
  get ligatingCount(): number {
    return this.isMultiplied && this.component !== 0 ? 0 : this.componentCount
  }
  setLigature(id: number, count: number): void {
    this.ligature = ((id << 5) | 0x10 | (count & 0x0f)) & 0xff
  }
  setComponent(id: number, component: number): void {
    this.ligature = ((id << 5) | (component & 0x0f)) & 0xff
  }
  setCluster(cluster: number, mask: number): void {
    if (this.cluster !== cluster) {
      this.mask = (this.mask & ~glyphFlags.all) | (mask & glyphFlags.all)
      this.cluster = cluster
    }
  }
}

/** The bits of 96 that a set of glyphs has set, to tell at once that a glyph is not among them. */
export class Digest {
  high = 0
  low = 0
  higher = 0
  add(glyph: number): void {
    this.low |= 1 << (glyph & 31)
    this.high |= 1 << ((glyph >> 4) & 31)
    this.higher |= 1 << ((glyph >> 9) & 31)
  }
  addRange(first: number, last: number): void {
    if (last - first >= 31) this.low = -1
    if ((last >> 4) - (first >> 4) >= 31) this.high = -1
    if ((last >> 9) - (first >> 9) >= 31) this.higher = -1
    if (this.low !== -1) { for (let glyph = first; glyph <= last; glyph++) this.low |= 1 << (glyph & 31) }
    if (this.high !== -1) { for (let bit = first >> 4; bit <= last >> 4; bit++) this.high |= 1 << (bit & 31) }
    if (this.higher !== -1) { for (let bit = first >> 9; bit <= last >> 9; bit++) this.higher |= 1 << (bit & 31) }
  }
  fill(): void {
    this.low = this.high = this.higher = -1
  }
  clear(): void {
    this.low = this.high = this.higher = 0
  }
  has(glyph: number): boolean {
    return (this.low & (1 << (glyph & 31))) !== 0 && (this.high & (1 << ((glyph >> 4) & 31))) !== 0
      && (this.higher & (1 << ((glyph >> 9) & 31))) !== 0
  }
  meets(other: Digest): boolean {
    return (this.low & other.low) !== 0 && (this.high & other.high) !== 0 && (this.higher & other.higher) !== 0
  }
  union(other: Digest): void {
    this.low |= other.low
    this.high |= other.high
    this.higher |= other.higher
  }
}

export interface BufferFlags {
  /** Whether the text starts, or ends, where the paragraph does. */
  readonly beginningOfText: boolean
  readonly endOfText: boolean
  readonly preserveIgnorables: boolean
  readonly removeIgnorables: boolean
  readonly noDottedCircle: boolean
  readonly unsafeToConcat: boolean
  readonly safeToInsertTatweel: boolean
}

export const noFlags: BufferFlags = {
  beginningOfText: false,
  endOfText: false,
  preserveIgnorables: false,
  removeIgnorables: false,
  noDottedCircle: false,
  unsafeToConcat: false,
  safeToInsertTatweel: false
}

export class GlyphBuffer {
  flags: BufferFlags = noFlags
  level: number = clusterLevel.monotoneGraphemes
  direction: Direction = "ltr"
  /** The glyph shown for characters that do not show, instead of a space. */
  invisible: number | undefined = undefined
  /** The glyph shown for characters the font lacks. */
  notFound: number | undefined = undefined
  notFoundSelector: number | undefined = undefined
  /** The characters before the run, nearest first, and those after it. */
  before: ReadonlyArray<number> = []
  after: ReadonlyArray<number> = []

  info: Array<Glyph> = []
  out: Array<Glyph> = this.info
  /** Whether glyphs are being written to `out`. */
  writing = false
  index = 0
  length = 0
  outLength = 0
  scratch = 0
  serial = 0
  readonly digest = new Digest()
  successful = true
  maxLength = 0
  operations = 0

  push(character: number, cluster: number): void {
    this.info.push(new Glyph(character, cluster))
    this.length = this.info.length
  }
  start(): void {
    this.serial = 0
    this.scratch = 0
    this.successful = true
    this.out = this.info
    this.maxLength = Math.max(this.length * 512, 65536)
    this.operations = Num.clamp(this.length * 65536, { minimum: 524288, maximum: 0x3fffffff })
  }

  /** Counts work, and gives up when there was too much of it. */
  charge(count: number): boolean {
    this.operations -= count
    if (this.operations < 0) {
      this.successful = false
      return false
    }
    return true
  }

  get monotone(): boolean {
    return this.level <= 1
  }
  get graphemes(): boolean {
    return this.level === 0 || this.level === 3
  }

  updateDigest(): void {
    const digest = this.digest
    digest.clear()
    for (let i = 0; i < this.length; i++) digest.add(this.info[i]!.id)
  }
  get backtrackLength(): number {
    return this.writing ? this.outLength : this.index
  }

  // Reading and writing

  startWriting(): void {
    this.writing = true
    this.index = 0
    this.outLength = 0
    this.out = this.info
  }
  /** Copies what is left and makes the written glyphs those of the buffer. */
  finishWriting(): boolean {
    if (this.successful) this.nextGlyphs(this.length - this.index)
    const complete = this.successful
    if (complete) {
      this.info = this.out
      this.length = this.outLength
      if (this.info.length !== this.length) this.info.length = this.length
    }
    this.out = this.info
    this.writing = false
    this.outLength = 0
    this.index = 0
    return complete
  }
  private makeRoom(read: number, written: number): boolean {
    if (this.outLength + written > this.maxLength) {
      this.successful = false
      return false
    }
    if (this.out === this.info && this.outLength + written > this.index + read) {
      this.out = this.info.slice(0, this.outLength)
    }
    return true
  }
  replaceGlyphs(read: number, ids: ReadonlyArray<number>): void {
    const written = ids.length
    if (!this.makeRoom(read, written)) return
    this.mergeClusters(this.index, this.index + read)
    const original = this.info[this.index]!
    for (let i = 0; i < written; i++) {
      const glyph = original.clone()
      glyph.id = ids[i]!
      this.out[this.outLength + i] = glyph
    }
    this.index += read
    this.outLength += written
  }
  replaceGlyph(id: number): void {
    const glyph = this.info[this.index]!
    if (this.out !== this.info || this.outLength !== this.index) {
      if (!this.makeRoom(1, 1)) return
      this.out[this.outLength] = glyph
    }
    glyph.id = id
    this.index++
    this.outLength++
  }
  outputGlyph(id: number): void {
    if (!this.makeRoom(0, 1)) return
    if (this.index === this.length && this.outLength === 0) return
    const glyph = (this.index < this.length ? this.info[this.index]! : this.out[this.outLength - 1]!).clone()
    glyph.id = id
    this.out[this.outLength] = glyph
    this.outLength++
  }
  /** Writes a glyph that is not in the buffer yet. */
  output(glyph: Glyph): void {
    if (!this.makeRoom(0, 1)) return
    this.out[this.outLength] = glyph
    this.outLength++
  }
  nextGlyph(): void {
    if (this.writing) {
      if (this.out !== this.info || this.outLength !== this.index) {
        if (this.outLength >= this.maxLength) {
          this.successful = false
          return
        }
        this.out[this.outLength] = this.info[this.index]!
      }
      this.outLength++
    }
    this.index++
  }
  nextGlyphs(count: number): void {
    if (this.writing) {
      if (this.out !== this.info || this.outLength !== this.index) {
        if (this.outLength + count > this.maxLength) {
          this.successful = false
          return
        }
        const { index, info, out, outLength } = this
        for (let i = 0; i < count; i++) out[outLength + i] = info[index + i]!
      }
      this.outLength += count
    }
    this.index += count
  }
  /** Moves so that `position` glyphs are written, reading written ones again if need be. */
  moveTo(position: number): boolean {
    if (!this.writing) {
      this.index = position
      return true
    }
    if (!this.successful) return false
    if (this.outLength < position) {
      const count = position - this.outLength
      if (!this.makeRoom(count, count) || !this.charge(count)) return false
      for (let i = 0; i < count; i++) this.out[this.outLength + i] = this.info[this.index + i]!
      this.index += count
      this.outLength += count
    } else if (this.outLength > position) {
      const count = this.outLength - position
      if (this.index < count && !this.shiftForward(count - this.index)) return false
      if (!this.charge(count)) return false
      this.index -= count
      this.outLength -= count
      for (let i = count - 1; i >= 0; i--) this.info[this.index + i] = this.out[this.outLength + i]!
    }
    return true
  }
  private shiftForward(count: number): boolean {
    if (this.length + count > this.maxLength) {
      this.successful = false
      return false
    }
    if (!this.charge(this.length - this.index)) return false
    if (this.out === this.info) this.out = this.info.slice(0, this.outLength)
    for (let i = this.length - 1; i >= this.index; i--) this.info[i + count] = this.info[i]!
    // The gap this leaves shows if there is no work left to fill it
    for (let i = this.length; i < this.index + count; i++) this.info[i] = new Glyph(0, 0)
    this.length += count
    this.index += count
    return true
  }
  /** Drops the glyph at `index`, leaving its cluster to a neighbour. */
  deleteGlyph(): void {
    const { cluster, mask } = this.info[this.index]!
    const kept = (this.index + 1 < this.length && this.info[this.index + 1]!.cluster === cluster)
      || (this.outLength > 0 && this.out[this.outLength - 1]!.cluster === cluster)
    if (!kept) {
      if (this.outLength > 0) {
        const old = this.out[this.outLength - 1]!.cluster
        if (cluster < old) {
          let i = this.outLength
          while (i > 0 && this.out[i - 1]!.cluster === old) this.out[--i]!.setCluster(cluster, mask)
          this.charge(this.outLength - i)
        }
      } else if (this.index + 1 < this.length) this.mergeClusters(this.index, this.index + 2)
    }
    this.index++
  }
  /** Drops glyphs once they are positioned. */
  deleteGlyphs(filter: (glyph: Glyph) => boolean): void {
    const info = this.info
    let kept = 0
    for (let i = 0; i < this.length; i++) {
      const glyph = info[i]!
      if (!filter(glyph)) {
        info[kept++] = glyph
        continue
      }
      const cluster = glyph.cluster
      if (i + 1 < this.length && info[i + 1]!.cluster === cluster) continue
      if (kept > 0) {
        const old = info[kept - 1]!.cluster
        if (cluster < old) {
          for (let k = kept - 1; k >= 0 && info[k]!.cluster === old; k--) info[k]!.setCluster(cluster, glyph.mask)
        }
        continue
      }
      if (i + 1 < this.length) this.mergeClusters(i, i + 2)
    }
    this.length = kept
    info.length = kept
  }

  // Order

  reverse(start = 0, end = this.length): void {
    const info = this.info
    for (let i = start, j = end - 1; i < j; i++, j--) {
      const glyph = info[i]!
      info[i] = info[j]!
      info[j] = glyph
    }
  }
  /** Reverses groups of glyphs, keeping the order inside each. */
  reverseGroups(together: (left: Glyph, right: Glyph) => boolean, merge: boolean): void {
    if (this.length === 0) return
    let start = 0
    let i = 1
    for (; i < this.length; i++) {
      if (together(this.info[i - 1]!, this.info[i]!)) continue
      if (merge) this.mergeClusters(start, i)
      this.reverse(start, i)
      start = i
    }
    if (merge) this.mergeClusters(start, i)
    this.reverse(start, i)
    this.reverse()
  }
  groupEnd(start: number, together: (left: Glyph, right: Glyph) => boolean): number {
    let end = start + 1
    while (end < this.length && together(this.info[end - 1]!, this.info[end]!)) end++
    return end
  }
  /** Sorts a few glyphs, merging the clusters of those that trade places. */
  sort(start: number, end: number, after: (left: Glyph, right: Glyph) => boolean): void {
    for (let i = start + 1; i < end; i++) {
      const glyph = this.info[i]!
      let j = i
      while (j > start && after(this.info[j - 1]!, glyph)) j--
      if (i === j) continue
      this.mergeClusters(j, i + 1)
      for (let k = i; k > j; k--) this.info[k] = this.info[k - 1]!
      this.info[j] = glyph
    }
  }
  /** Takes a glyph from its place to another, and those between one closer to where it was. */
  move(from: number, to: number): void {
    const { info } = this
    const glyph = info[from]!
    for (; from < to; from++) info[from] = info[from + 1]!
    for (; from > to; from--) info[from] = info[from - 1]!
    info[to] = glyph
  }
  nextSyllable(start: number): number {
    if (start >= this.length) return start
    const stop = Math.min(this.length, start + maxSyllableLength)
    const syllable = this.info[start]!.syllable
    let end = start
    while (end < stop && this.info[end]!.syllable === syllable) end++
    return end
  }

  // Clusters

  setMasks(value: number, mask: number, start: number, end: number): void {
    if (mask === 0) return
    const all = start === 0 && end === Infinity
    for (let i = 0; i < this.length; i++) {
      const glyph = this.info[i]!
      if (all || (glyph.cluster >= start && glyph.cluster < end)) glyph.mask = (glyph.mask & ~mask) | (value & mask)
    }
  }
  mergeClusters(start: number, end: number): void {
    if (end - start < 2) return
    if (this.monotone) this.merge(start, end)
    else this.unsafeToBreak(start, end)
  }
  mergeGraphemes(start: number, end: number): void {
    if (end - start < 2) return
    if (this.graphemes) this.merge(start, end)
    else this.unsafeToBreak(start, end)
  }
  private merge(start: number, end: number): void {
    if (!this.charge(end - start)) return
    const { info, out } = this
    let cluster = info[start]!.cluster
    for (let i = start + 1; i < end; i++) cluster = Math.min(cluster, info[i]!.cluster)
    if (cluster !== info[end - 1]!.cluster) {
      while (end < this.length && info[end - 1]!.cluster === info[end]!.cluster) end++
    }
    if (cluster !== info[start]!.cluster) {
      while (this.index < start && info[start - 1]!.cluster === info[start]!.cluster) start--
    }
    const first = info[start]!.cluster
    if (this.index === start && first !== cluster) {
      for (let i = this.outLength; i > 0 && out[i - 1]!.cluster === first; i--) out[i - 1]!.setCluster(cluster, 0)
    }
    for (let i = start; i < end; i++) info[i]!.setCluster(cluster, 0)
  }
  mergeOutClusters(start: number, end: number): void {
    if (end - start >= 2 && this.monotone) this.mergeOut(start, end)
  }
  mergeOutGraphemes(start: number, end: number): void {
    if (end - start < 2) return
    if (this.graphemes) this.mergeOut(start, end)
    else this.unsafeToBreakOut(start, end)
  }
  private mergeOut(start: number, end: number): void {
    if (!this.charge(end - start)) return
    const { info, out } = this
    let cluster = out[start]!.cluster
    for (let i = start + 1; i < end; i++) cluster = Math.min(cluster, out[i]!.cluster)
    if (cluster !== out[start]!.cluster) {
      while (start > 0 && out[start - 1]!.cluster === out[start]!.cluster) start--
    }
    if (cluster !== out[end - 1]!.cluster) {
      while (end < this.outLength && out[end - 1]!.cluster === out[end]!.cluster) end++
    }
    const last = out[end - 1]!.cluster
    if (end === this.outLength && last !== cluster) {
      for (let i = this.index; i < this.length && info[i]!.cluster === last; i++) info[i]!.setCluster(cluster, 0)
    }
    for (let i = start; i < end; i++) out[i]!.setCluster(cluster, 0)
  }

  // Flags

  unsafeToBreak(start: number, end: number): void {
    this.flag(3, start, end)
  }
  /** As `unsafeToBreak` for the whole buffer, however long it is. */
  unsafeToBreakAll(): void {
    if (this.length < 2) return
    this.flagOthers(this.info, 0, this.length, this.leastCluster(this.info, 0, this.length, Infinity), 3)
  }
  safeToInsertTatweel(start: number, end: number): void {
    this.flag(this.flags.safeToInsertTatweel ? glyphFlags.safeToInsertTatweel : 3, start, end)
  }
  private flag(mask: number, start: number, end: number): void {
    if (end - start > 255) return
    end = Math.min(end, this.length)
    if (end - start < 2) return
    this.flagOthers(this.info, start, end, this.leastCluster(this.info, start, end, Infinity), mask)
  }
  unsafeToConcat(start: number, end: number): void {
    if (!this.flags.unsafeToConcat || end - start > 255) return
    end = Math.min(end, this.length)
    for (let i = start; i < end; i++) this.info[i]!.mask |= glyphFlags.unsafeToConcat
  }
  /** As `unsafeToConcat` for the whole buffer, however long it is. */
  unsafeToConcatAll(): void {
    if (!this.flags.unsafeToConcat) return
    for (const glyph of this.info) glyph.mask |= glyphFlags.unsafeToConcat
  }
  /** As `unsafeToBreak`, from a glyph that was written to one that is still to be read. */
  unsafeToBreakWritten(start: number, end: number): void {
    if (end - start > 255 || end < start) return
    end = Math.min(end, this.length)
    if (!this.writing) {
      this.flagOthers(this.info, start, end, this.leastCluster(this.info, start, end, Infinity), 3)
      return
    }
    const cluster = this.leastCluster(
      this.out,
      start,
      this.outLength,
      this.leastCluster(this.info, this.index, end, Infinity)
    )
    this.flagOthers(this.out, start, this.outLength, cluster, 3)
    this.flagOthers(this.info, this.index, end, cluster, 3)
  }
  /** As `unsafeToBreak`, for glyphs that were written. */
  unsafeToBreakOut(start: number, end: number): void {
    if (end - start < 2) return
    this.flagOthers(this.out, start, end, this.leastCluster(this.out, start, end, Infinity), 3)
  }
  unsafeToConcatWritten(start: number, end: number): void {
    if (!this.flags.unsafeToConcat || end - start > 255 || end < start) return
    end = Math.min(end, this.length)
    if (!this.writing) {
      for (let i = start; i < end; i++) this.info[i]!.mask |= glyphFlags.unsafeToConcat
      return
    }
    for (let i = start; i < this.outLength; i++) this.out[i]!.mask |= glyphFlags.unsafeToConcat
    for (let i = this.index; i < end; i++) this.info[i]!.mask |= glyphFlags.unsafeToConcat
  }
  private leastCluster(info: ReadonlyArray<Glyph>, start: number, end: number, cluster: number): number {
    if (start >= end) return cluster
    if (!this.monotone) { for (let i = start; i < end; i++) cluster = Math.min(cluster, info[i]!.cluster) }
    return Math.min(cluster, info[start]!.cluster, info[end - 1]!.cluster)
  }
  /** Flags the glyphs that are not of `cluster`. */
  private flagOthers(
    info: ReadonlyArray<Glyph>,
    start: number,
    end: number,
    cluster: number,
    mask: number
  ): void {
    if (start >= end) return
    this.charge(end - start)
    const first = info[start]!.cluster
    const last = info[end - 1]!.cluster
    if (!this.monotone || (cluster !== first && cluster !== last)) {
      for (let i = start; i < end; i++) if (info[i]!.cluster !== cluster) info[i]!.mask |= mask
    } else if (cluster === first) {
      for (let i = end - 1; i >= start && info[i]!.cluster !== first; i--) info[i]!.mask |= mask
    } else for (let i = start; i < end && info[i]!.cluster !== last; i++) info[i]!.mask |= mask
  }

  nextLigatureId(): number {
    do {
      this.serial = this.serial === 255 ? 1 : this.serial + 1
    } while ((this.serial & 7) === 0)
    return this.serial & 7
  }
}
