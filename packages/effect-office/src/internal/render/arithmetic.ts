/**
 * The adaptive arithmetic decoder that JBIG2 and JPEG 2000 share: annex E of ITU-T T.88 and
 * annex C of T.800.
 *
 * @internal
 */

// For each state: the chance of the less likely symbol, the states that follow, and whether
// the likely symbol changes
const states: ReadonlyArray<readonly [chance: number, likely: number, unlikely: number, turns: number]> = [
  [0x5601, 1, 1, 1],
  [0x3401, 2, 6, 0],
  [0x1801, 3, 9, 0],
  [0x0ac1, 4, 12, 0],
  [0x0521, 5, 29, 0],
  [0x0221, 38, 33, 0],
  [0x5601, 7, 6, 1],
  [0x5401, 8, 14, 0],
  [0x4801, 9, 14, 0],
  [0x3801, 10, 14, 0],
  [0x3001, 11, 17, 0],
  [0x2401, 12, 18, 0],
  [0x1c01, 13, 20, 0],
  [0x1601, 29, 21, 0],
  [0x5601, 15, 14, 1],
  [0x5401, 16, 14, 0],
  [0x5101, 17, 15, 0],
  [0x4801, 18, 16, 0],
  [0x3801, 19, 17, 0],
  [0x3401, 20, 18, 0],
  [0x3001, 21, 19, 0],
  [0x2801, 22, 19, 0],
  [0x2401, 23, 20, 0],
  [0x2201, 24, 21, 0],
  [0x1c01, 25, 22, 0],
  [0x1801, 26, 23, 0],
  [0x1601, 27, 24, 0],
  [0x1401, 28, 25, 0],
  [0x1201, 29, 26, 0],
  [0x1101, 30, 27, 0],
  [0x0ac1, 31, 28, 0],
  [0x09c1, 32, 29, 0],
  [0x08a1, 33, 30, 0],
  [0x0521, 34, 31, 0],
  [0x0441, 35, 32, 0],
  [0x02a1, 36, 33, 0],
  [0x0221, 37, 34, 0],
  [0x0141, 38, 35, 0],
  [0x0111, 39, 36, 0],
  [0x0085, 40, 37, 0],
  [0x0049, 41, 38, 0],
  [0x0025, 42, 39, 0],
  [0x0015, 43, 40, 0],
  [0x0009, 44, 41, 0],
  [0x0005, 45, 42, 0],
  [0x0001, 45, 43, 0],
  [0x5601, 46, 46, 0]
]

// By twice the state plus the likely symbol, which is how contexts are kept
const chances = new Uint16Array(states.length * 2)
const afterLikely = new Uint8Array(states.length * 2)
const afterUnlikely = new Uint8Array(states.length * 2)
for (const [i, [chance, likely, unlikely, turns]] of states.entries()) {
  for (let symbol = 0; symbol < 2; symbol++) {
    chances[i * 2 + symbol] = chance
    afterLikely[i * 2 + symbol] = likely * 2 + symbol
    afterUnlikely[i * 2 + symbol] = unlikely * 2 + (symbol ^ turns)
  }
}

/** Reads bits by what each context has seen before. */
export class ArithmeticDecoder {
  private readonly data: Uint8Array
  private readonly end: number
  private at: number
  private code: number
  private range = 0x8000
  private left = 0

  constructor(data: Uint8Array, start = 0, end = data.length) {
    this.data = data
    this.at = start
    this.end = end
    this.code = this.byte(start) << 16
    this.fill()
    this.code <<= 7
    this.left -= 7
  }

  private byte(at: number): number {
    return at < this.end ? this.data[at]! : 0xff
  }

  private fill(): void {
    if (this.byte(this.at) === 0xff) {
      const next = this.byte(this.at + 1)
      if (next > 0x8f) {
        this.code += 0xff00
        this.left = 8
      } else {
        this.at++
        this.code += next << 9
        this.left = 7
      }
    } else {
      this.at++
      this.code += this.byte(this.at) << 8
      this.left = 8
    }
  }

  /** The next bit in a context, whose state is kept in `contexts`. */
  bit(contexts: Uint8Array, context: number): number {
    const state = contexts[context]!
    const chance = chances[state]!
    let symbol = state & 1
    this.range -= chance
    if (this.code >>> 16 < chance) {
      // The lower part, which is the unlikely one unless it is the larger
      if (this.range < chance) contexts[context] = afterLikely[state]!
      else {
        contexts[context] = afterUnlikely[state]!
        symbol ^= 1
      }
      this.range = chance
    } else {
      this.code -= chance << 16
      if ((this.range & 0x8000) !== 0) return symbol
      if (this.range < chance) {
        contexts[context] = afterUnlikely[state]!
        symbol ^= 1
      } else contexts[context] = afterLikely[state]!
    }
    do {
      if (this.left === 0) this.fill()
      this.range <<= 1
      this.code <<= 1
      this.left--
    } while ((this.range & 0x8000) === 0)
    return symbol
  }
}
