/**
 * Picks the characters to show a text with: takes letters and marks apart, puts the marks in
 * the order fonts expect, and joins them again where the font has the whole character. The
 * rules follow HarfBuzz.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { readCharacterRuns } from "./characterRuns.ts"
import { combiningClassRuns } from "./combiningClassData.ts"
import { rememberByCharacter } from "./remember.ts"

const codeOf = (char: string): number => Option.getOrElse(Str.codePointAt(0)(char), () => 0)

const mark = /^\p{M}$/u
const isAnyMark = rememberByCharacter((char) => mark.test(char))
export const isMark = (char: string): boolean => char >= "\u0300" && isAnyMark(char)

// Orders Hebrew points as fonts expect them, Arabic shadda before vowels, and the like
const orders: ReadonlyMap<number, number> = new Map([
  [10, 22],
  [11, 15],
  [12, 16],
  [13, 17],
  [14, 23],
  [15, 18],
  [16, 19],
  [17, 20],
  [18, 21],
  [19, 14],
  [20, 24],
  [21, 12],
  [22, 25],
  [23, 13],
  [24, 10],
  [25, 11],
  [27, 28],
  [28, 29],
  [29, 30],
  [30, 31],
  [31, 32],
  [32, 33],
  [33, 27],
  [84, 4],
  [91, 5],
  [103, 3],
  [130, 132],
  [132, 131]
])

let classes: ((code: number) => number) | undefined

/** Where a mark goes in the order of marks: its combining class, changed for some scripts. */
export const markOrder = (char: string): number => {
  if (char < "\u0300") return 0
  const code = codeOf(char)
  if (code === 0x1a60 || code === 0x0fc6) return 254
  if (code === 0x0f39) return 127
  classes ??= readCharacterRuns(combiningClassRuns)
  const kind = classes(code)
  return orders.get(kind) ?? kind
}

const thaiAbove = new Set("\u0e31\u0e34\u0e35\u0e36\u0e37\u0e47\u0e4c\u0e4d\u0e4e")
const laoAbove = new Set("\u0eb1\u0eb4\u0eb5\u0eb6\u0eb7\u0ebb\u0ecc\u0ecd")
const placesBelow = new Set([22, 15, 16, 17, 23, 18, 19, 20, 21, 24, 25, 30, 33, 118, 129, 131])
const placesAbove = new Set([26, 28, 29, 31, 32, 27, 34, 35, 36, 122, 132])

/** Where a mark goes on its letter, as one of the combining classes from 200 up. */
export const markPlace = (char: string, order: number): number => {
  if (order >= 200) return order
  if (order === 0) return thaiAbove.has(char) ? 232 : laoAbove.has(char) ? 230 : char === "\u0ebc" ? 220 : 0
  if (char === "\u0e3a") return 222
  if (placesBelow.has(order)) return 220
  if (placesAbove.has(order)) return 230
  if (order === 13) return 214
  if (order === 10 || order === 107) return 232
  if (order === 11 || order === 14) return 228
  return order === 3 ? 222 : order
}

/** A character with its place among marks. */
export interface Ordered {
  readonly char: string
  order: number
}

const orderOf = rememberByCharacter(markOrder)
const ordered = (char: string): Ordered => ({ char, order: char < "\u0300" ? 0 : orderOf(char) })

/** The two characters a character is made of, or one it is the same as. */
const takeApart = (char: string): readonly [string, string | undefined] | undefined => {
  if (char < "\u00c0") return undefined
  const parts = Array.from(Str.normalize("NFD")(char))
  if (parts.length === 1) return parts[0] === char ? undefined : [parts[0]!, undefined]
  // Korean syllables come apart in letters, which fonts do not mix with whole syllables
  if (char >= "\uac00" && char <= "\ud7a3") return undefined
  const rest = Str.normalize("NFC")(Arr.join(parts.slice(0, -1), ""))
  return [rest, parts[parts.length - 1]!]
}

const joined = (first: string, second: string): string | undefined => {
  const whole = Str.normalize("NFC")(first + second)
  return Array.from(whole).length === 1 ? whole : undefined
}

const dagesh = "\ufb30\ufb31\ufb32\ufb33\ufb34\ufb35\ufb36\0\ufb38\ufb39\ufb3a\ufb3b\ufb3c\0\ufb3e\0\ufb40\ufb41\0" +
  "\ufb43\ufb44\0\ufb46\ufb47\ufb48\ufb49\ufb4a"

const hebrewWholes: ReadonlyMap<string, string> = new Map([
  ["\u05d9\u05b4", "\ufb1d"],
  ["\u05f2\u05b7", "\ufb1f"],
  ["\u05d0\u05b7", "\ufb2e"],
  ["\u05d0\u05b8", "\ufb2f"],
  ["\u05d5\u05b9", "\ufb4b"],
  ["\ufb2a\u05bc", "\ufb2c"],
  ["\ufb2b\u05bc", "\ufb2d"],
  ["\u05d1\u05bf", "\ufb4c"],
  ["\u05db\u05bf", "\ufb4d"],
  ["\u05e4\u05bf", "\ufb4e"],
  ["\u05e9\u05c1", "\ufb2a"],
  ["\ufb49\u05c1", "\ufb2c"],
  ["\u05e9\u05c2", "\ufb2b"],
  ["\ufb49\u05c2", "\ufb2d"],
  ...Arr.flatMap(
    Array.from(dagesh),
    (whole, i): ReadonlyArray<readonly [string, string]> =>
      whole === "\0" ? [] : [[`${String.fromCharCode(0x5d0 + i)}\u05bc`, whole]]
  )
])

/** Joins Hebrew letters and points that Unicode keeps apart, for fonts that cannot place points. */
export const joinHebrew = (first: string, second: string): string | undefined => hebrewWholes.get(first + second)

const maxMarks = 32

export interface NormalizeOptions {
  readonly has: (char: string) => boolean
  /** Changes the order of a row of marks, from `start` to `end`. */
  readonly reorder: ((items: Array<Ordered>, start: number, end: number) => void) | undefined
  readonly join: ((first: string, second: string) => string | undefined) | undefined
}

/** Answers the characters to look up glyphs for. */
export const normalizeFor = (chars: ReadonlyArray<string>, options: NormalizeOptions): Array<Ordered> => {
  const { has, join, reorder } = options
  const out: Array<Ordered> = []

  // Taking a character apart needs glyphs for its parts, and stops early when `shortest`
  const apart = (char: string, shortest: boolean): ReadonlyArray<string> | undefined => {
    const parts = takeApart(char)
    if (parts === undefined) return undefined
    const [first, second] = parts
    if (second !== undefined && !has(second)) return undefined
    const end = second === undefined ? [] : [second]
    const several = Array.from(first)
    if (several.length > 1) return Arr.every(several, has) ? [...several, ...end] : undefined
    const whole = has(first)
    if (shortest && whole) return [first, ...end]
    const deeper = apart(first, shortest)
    if (deeper !== undefined) return [...deeper, ...end]
    return whole ? [first, ...end] : undefined
  }

  let simple = true
  for (let i = 0; i < chars.length; i++) {
    const char = chars[i]!
    let end = i + 1
    while (end < chars.length && isMark(chars[end]!)) end++
    if (end === i + 1) {
      if (char < "\u00c0" || has(char)) out.push(ordered(char))
      else for (const part of apart(char, true) ?? [char]) out.push(ordered(part))
      continue
    }
    simple = false
    for (; i < end; i++) for (const part of apart(chars[i]!, false) ?? [chars[i]!]) out.push(ordered(part))
    i--
  }
  if (simple) return out

  for (let i = 0; i < out.length; i++) {
    if (out[i]!.order === 0) continue
    let end = i + 1
    while (end < out.length && out[end]!.order !== 0) end++
    if (end - i <= maxMarks) {
      const row = out.slice(i, end).sort((a, b) => a.order - b.order)
      for (let k = 0; k < row.length; k++) out[i + k] = row[k]!
      reorder?.(out, i, end)
    }
    i = end
  }

  const whole: Array<Ordered> = []
  let starter = 0
  for (const item of out) {
    const last = whole[whole.length - 1]
    if (last !== undefined && isMark(item.char) && (starter === whole.length - 1 || last.order < item.order)) {
      const base = whole[starter]!.char
      const both = joined(base, item.char) ?? join?.(base, item.char)
      if (both !== undefined && has(both)) {
        whole[starter] = ordered(both)
        continue
      }
    }
    whole.push(item)
    if (item.order === 0) starter = whole.length - 1
  }
  return whole
}
