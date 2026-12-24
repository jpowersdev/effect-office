/**
 * Which of the lookups of a plan start at which glyphs. Most lookups start at few glyphs, so
 * knowing this lets a run pass over nearly all of them without a look at its glyphs.
 *
 * @internal
 */
import type { Glyph } from "./buffer.ts"
import type { Lookup } from "./lookupContext.ts"

const maxNear = 65536

export class LookupIndex {
  /** The lookups by the slots that `starts` and `next` ask for. */
  readonly lookups: ReadonlyArray<Lookup | undefined>
  private readonly words: number
  /** Where the bits of a glyph start, or 0 for one not seen before. */
  private readonly near: Int32Array
  private readonly far = new Map<number, number>()
  /** A bit for each lookup, for each glyph seen so far. */
  private bits: Int32Array
  private used: number
  /** The bits of all glyphs of the run. */
  private readonly run: Int32Array
  /** The bits of each glyph of the run: first those of all glyphs for lookups 0 to 31, and so on. */
  private places = new Int32Array(0)
  private length = 0
  /** Whether the run has other glyphs by now than those given to `startRun`. */
  changed = false

  constructor(lookups: ReadonlyArray<Lookup | undefined>, glyphCount: number) {
    this.lookups = lookups
    this.words = (lookups.length + 31) >>> 5
    this.near = new Int32Array(Math.min(glyphCount, maxNear))
    this.bits = new Int32Array(this.words * 64)
    this.used = this.words
    this.run = new Int32Array(this.words)
  }

  private rowOf(glyph: number): number {
    const row = glyph < this.near.length ? this.near[glyph]! : this.far.get(glyph) ?? 0
    return row === 0 ? this.addRow(glyph) : row
  }
  private addRow(glyph: number): number {
    const row = this.used
    this.used += this.words
    if (this.used > this.bits.length) {
      const bits = new Int32Array(this.bits.length * 2)
      bits.set(this.bits)
      this.bits = bits
    }
    for (let slot = 0; slot < this.lookups.length; slot++) {
      const lookup = this.lookups[slot]
      if (lookup === undefined || !lookup.digest.has(glyph) || lookup.startsAt(glyph).length === 0) continue
      this.bits[row + (slot >>> 5)]! |= 1 << (slot & 31)
    }
    if (glyph < this.near.length) this.near[glyph] = row
    else this.far.set(glyph, row)
    return row
  }

  /** Whether the lookup of a slot starts at a glyph. */
  starts(slot: number, glyph: number): boolean {
    const row = this.rowOf(glyph)
    return (this.bits[row + (slot >>> 5)]! & (1 << (slot & 31))) !== 0
  }

  /** Takes the glyphs of a run as those that `nextSlot` and `next` answer for. */
  startRun(info: ReadonlyArray<Glyph>, length: number): void {
    const { run, words } = this
    if (length * words > this.places.length) this.places = new Int32Array(length * words * 2)
    const { places } = this
    run.fill(0)
    for (let i = 0; i < length; i++) {
      const row = this.rowOf(info[i]!.id)
      const { bits } = this
      for (let word = 0; word < words; word++) {
        const own = bits[row + word]!
        places[word * length + i] = own
        run[word]! |= own
      }
    }
    this.length = length
    this.changed = false
  }
  /** Puts another glyph in a place of the run. */
  replace(at: number, glyph: number): void {
    const row = this.rowOf(glyph)
    const { bits, length, places, run, words } = this
    for (let word = 0; word < words; word++) {
      const own = bits[row + word]!
      places[word * length + at] = own
      run[word]! |= own
    }
  }
  /** The first slot from `from` up to `end` of a lookup that starts at any glyph of the run, or `end`. */
  nextSlot(from: number, end: number): number {
    const { run } = this
    while (from < end) {
      const bits = run[from >>> 5]! >>> (from & 31)
      if (bits !== 0) return Math.min(from + 31 - Math.clz32(bits & -bits), end)
      from = (from | 31) + 1
    }
    return end
  }
  /** The first place from `from` on where the lookup of a slot starts, while the run has not `changed`. */
  next(slot: number, from: number): number {
    const { length, places } = this
    const bit = 1 << (slot & 31)
    const start = (slot >>> 5) * length
    const end = start + length
    let at = start + from
    while (at < end && (places[at]! & bit) === 0) at++
    return at - start
  }
}
