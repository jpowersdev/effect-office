/**
 * Decodes fax images: Group 3 and Group 4 of ITU-T T.4 and T.6, which PDF calls CCITT and
 * JBIG2 calls MMR.
 *
 * @internal
 */
import * as Str from "effect/String"

// The codes of runs of 0 to 63 pixels, then of 64, 128 and so on to 1728
const whiteCodes =
  "00110101 000111 0111 1000 1011 1100 1110 1111 10011 10100 00111 01000 001000 000011 110100 110101 101010 101011 " +
  "0100111 0001100 0001000 0010111 0000011 0000100 0101000 0101011 0010011 0100100 0011000 00000010 00000011 00011010 " +
  "00011011 00010010 00010011 00010100 00010101 00010110 00010111 00101000 00101001 00101010 00101011 00101100 00101101 " +
  "00000100 00000101 00001010 00001011 01010010 01010011 01010100 01010101 00100100 00100101 01011000 01011001 01011010 " +
  "01011011 01001010 01001011 00110010 00110011 00110100 " +
  "11011 10010 010111 0110111 00110110 00110111 01100100 01100101 01101000 01100111 011001100 011001101 011010010 " +
  "011010011 011010100 011010101 011010110 011010111 011011000 011011001 011011010 011011011 010011000 010011001 " +
  "010011010 011000 010011011"
const blackCodes =
  "0000110111 010 11 10 011 0011 0010 00011 000101 000100 0000100 0000101 0000111 00000100 00000111 000011000 0000010111 " +
  "0000011000 0000001000 00001100111 00001101000 00001101100 00000110111 00000101000 00000010111 00000011000 " +
  "000011001010 000011001011 000011001100 000011001101 000001101000 000001101001 000001101010 000001101011 000011010010 " +
  "000011010011 000011010100 000011010101 000011010110 000011010111 000001101100 000001101101 000011011010 000011011011 " +
  "000001010100 000001010101 000001010110 000001010111 000001100100 000001100101 000001010010 000001010011 000000100100 " +
  "000000110111 000000111000 000000100111 000000101000 000001011000 000001011001 000000101011 000000101100 000001011010 " +
  "000001100110 000001100111 " +
  "0000001111 000011001000 000011001001 000001011011 000000110011 000000110100 000000110101 0000001101100 0000001101101 " +
  "0000001001010 0000001001011 0000001001100 0000001001101 0000001110010 0000001110011 0000001110100 0000001110101 " +
  "0000001110110 0000001110111 0000001010010 0000001010011 0000001010100 0000001010101 0000001011010 0000001011011 " +
  "0000001100100 0000001100101"
// Runs of 1792, 1856 and so on, in either colour
const longCodes =
  "00000001000 00000001100 00000001101 000000010010 000000010011 000000010100 000000010101 000000010110 " +
  "000000010111 000000011100 000000011101 000000011110 000000011111"

const longest = 13

/** For each 13 bits, the run they start with times 16, plus the length of its code. */
const runTable = (codes: string): Int32Array => {
  const table = new Int32Array(1 << longest).fill(-1)
  const put = (code: string, run: number) => {
    const room = longest - code.length
    const from = Number.parseInt(code, 2) << room
    table.fill(run * 16 + code.length, from, from + (1 << room))
  }
  for (const [i, code] of Str.split(" ")(codes).entries()) put(code, i < 64 ? i : (i - 63) * 64)
  for (const [i, code] of Str.split(" ")(longCodes).entries()) put(code, 1792 + i * 64)
  return table
}

let tables: readonly [white: Int32Array, black: Int32Array] | undefined

export interface FaxOptions {
  /** Below 0 for Group 4, 0 for Group 3 in one dimension, above 0 for Group 3 in two. */
  readonly k: number
  readonly columns: number
  readonly rows: number
  /** Whether each row starts at a byte. */
  readonly aligned: boolean
  /** Whether a mark can end the image before its last row. */
  readonly endOfBlock: boolean
}

export interface DecodedFax {
  /** Rows of bits, each from a new byte, where 1 is black. */
  readonly data: Uint8Array
  /** The bytes that were read. */
  readonly length: number
}

/** Reads the rows of a fax. Rows that a damaged file lacks are white. */
export const decodeFax = (data: Uint8Array, options: FaxOptions): DecodedFax => {
  tables ??= [runTable(whiteCodes), runTable(blackCodes)]
  const [white, black] = tables
  const { columns, k } = options
  const end = data.length * 8
  let at = 0

  const peek = (count: number): number => {
    const byte = at >> 3
    const bits = ((data[byte] ?? 0) << 16) | ((data[byte + 1] ?? 0) << 8) | (data[byte + 2] ?? 0)
    return (bits >> (24 - (at & 7) - count)) & ((1 << count) - 1)
  }
  /** The length of a run, or -1 where there is no such code. */
  const readRun = (table: Int32Array): number => {
    let total = 0
    while (at < end) {
      const found = table[peek(longest)]!
      if (found < 0) return -1
      at += found & 15
      total += found >> 4
      if (found >> 4 < 64) return total
    }
    return -1
  }
  /** Passes over the mark that ends a line, which any number of zeros can come before. */
  const skipEndOfLine = (): boolean => {
    let zeros = 0
    let to = at
    while (to < end && ((data[to >> 3]! >> (7 - (to & 7))) & 1) === 0) {
      zeros++
      to++
    }
    if (zeros < 11 || to >= end) return false
    at = to + 1
    return true
  }

  /** Reads a row by the lengths of its runs. Returns whether it was whole. */
  const readRuns = (row: Array<number>): boolean => {
    let x = 0
    for (let color = 0; x < columns; color ^= 1) {
      const run = readRun(color === 0 ? white : black)
      if (run < 0) return false
      x = Math.min(columns, x + run)
      row.push(x)
    }
    return true
  }

  /** Reads a row by how it differs from the one above. Returns whether it was whole. */
  const readDifferences = (row: Array<number>, above: ReadonlyArray<number>): boolean => {
    let x = -1
    let color = 0
    let next = 0
    while (x < columns) {
      // The first change above, to the right of here and to the other colour
      while (next > 0 && (above[next - 1] ?? columns) > x) next--
      while (((next & 1) !== color || (above[next] ?? columns) <= x) && (above[next] ?? columns) < columns) next++
      if ((next & 1) !== color) next++
      const b1 = above[next] ?? columns
      const code = peek(7)
      let shift: number
      if ((code & 64) !== 0) {
        at += 1
        shift = 0
      } else if (code >> 4 === 1) {
        // Two runs
        at += 3
        const first = readRun(color === 0 ? white : black)
        const second = first < 0 ? -1 : readRun(color === 0 ? black : white)
        if (second < 0) return false
        const middle = Math.min(columns, Math.max(0, x) + first)
        x = Math.min(columns, middle + second)
        row.push(middle, x)
        continue
      } else if (code >> 3 === 1) {
        // The run goes on below the next one above
        at += 4
        x = above[next + 1] ?? columns
        continue
      } else if (code >> 4 === 3 || code >> 4 === 2) {
        at += 3
        shift = code >> 4 === 3 ? 1 : -1
      } else if (code >> 1 === 3 || code >> 1 === 2) {
        at += 6
        shift = code >> 1 === 3 ? 2 : -2
      } else if (code === 3 || code === 2) {
        at += 7
        shift = code === 3 ? 3 : -3
      } else return false
      if (at > end) return false
      x = Math.min(columns, Math.max(0, x, b1 + shift))
      row.push(x)
      color ^= 1
    }
    return true
  }

  const rowBytes = (columns + 7) >> 3
  const out = new Uint8Array(rowBytes * options.rows)
  /** Paints the black runs of a row, which start at every other change. */
  const paint = (y: number, row: ReadonlyArray<number>) => {
    for (let i = 0; i < row.length; i += 2) {
      const to = row[i + 1] ?? columns
      for (let x = row[i]!; x < to;) {
        const cell = y * rowBytes + (x >> 3)
        if ((x & 7) === 0 && to - x >= 8) {
          out[cell] = 255
          x += 8
        } else {
          out[cell] = out[cell]! | (128 >> (x & 7))
          x++
        }
      }
    }
  }

  let above: ReadonlyArray<number> = []
  for (let y = 0; y < options.rows && at < end; y++) {
    if (options.aligned) at = (at + 7) & ~7
    const start = at
    let marks = 0
    let isRuns = k === 0
    if (k < 0) {
      if (options.endOfBlock && peek(12) === 1) {
        at += 12
        if (peek(12) === 1) at += 12
        break
      }
    } else {
      while (skipEndOfLine()) {
        marks++
        if (k > 0) isRuns = peek(1) === 1
        if (k > 0) at++
        if (at >= end) break
      }
      // Several in a row end the image
      if (marks > 1 && (options.endOfBlock || at >= end)) break
      if (marks === 0 && k > 0) {
        isRuns = peek(1) === 1
        at++
      }
      if (at >= end) break
    }
    const row: Array<number> = []
    const whole = isRuns ? readRuns(row) : readDifferences(row, above)
    if (!whole) {
      if (k < 0) {
        // The rest of a damaged row stays white
        if ((row.length & 1) === 1) row.pop()
        paint(y, row)
        break
      }
      // Group 3 can go on from the next mark
      while (at < end) {
        const before = at
        if (skipEndOfLine()) {
          at = Math.max(before, at - 12)
          break
        }
        at++
      }
      if (at >= end && row.length === 0) break
    }
    paint(y, row)
    above = row
    if (at <= start) break
  }
  // A mark can still follow the last row
  if (k < 0 && options.endOfBlock && peek(12) === 1) {
    at += 12
    if (peek(12) === 1) at += 12
  }
  return { data: out, length: Math.min(data.length, (at + 7) >> 3) }
}
