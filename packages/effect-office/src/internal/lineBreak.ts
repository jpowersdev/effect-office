/**
 * Breaks text into lines that fit a width, at the places a reader expects:
 *
 * - after spaces, which are dropped at the end of a line;
 * - after a zero-width space (U+200B), which never shows;
 * - at a soft hyphen (U+00AD), which shows as a hyphen only when the line breaks there;
 * - after a hyphen or dash inside a word (not before a number: "-5" stays whole);
 * - between ideographs, kana and Hangul syllables, keeping closing punctuation on the line
 *   before it and opening punctuation on the line after;
 * - inside a word only when the word alone is wider than the line.
 *
 * No-break spaces (U+00A0, U+202F) and word joiners (U+2060) never break. A newline always does.
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"

const zeroWidthSpace = "\u200b"
const softHyphen = "\u00ad"
const dashes = new Set(["-", "\u05be", "\u2010", "\u2012", "\u2013", "\u2014"])
const closing = new Set(Array.from("、。，．・：；？！ー」』）】〉》〕｝〙〗〟’”)]},.!?%"))
const opening = new Set(Array.from("「『（【〈《〔｛〘〖〝‘“([{"))

const codeOf = (char: string): number => Option.getOrElse(Str.codePointAt(0)(char), () => 0)

const inRanges = (ranges: ReadonlyArray<readonly [number, number]>) => (char: string): boolean => {
  const code = codeOf(char)
  return Arr.some(ranges, ([minimum, maximum]) => Num.between(code, { minimum, maximum }))
}

const isIdeographic = inRanges([
  [0x2e80, 0x9fff],
  [0xac00, 0xd7af],
  [0xf900, 0xfaff],
  [0xff00, 0xffef],
  [0x20000, 0x3ffff]
])

const isDigit = (char: string | undefined): boolean => char !== undefined && char >= "0" && char <= "9"

const mark = /^(?:\p{M}|[\u200c\u200d]|[\u{1f3fb}-\u{1f3ff}])$/u

// The signs of Indic scripts that join the letter before them to the one after
const joiner = /^[\u094d\u09cd\u0a4d\u0acd\u0b4d\u0c4d\u0ccd\u0d4d\u1039\u17d2\u200d]$/

/** Whether a character shows as one letter with those before it, so a word is not split there. */
const joinsPrevious = (chars: ReadonlyArray<string>, index: number): boolean =>
  mark.test(chars[index]!) || (index > 0 && joiner.test(chars[index - 1]!))

/** Whether a line may break between `before` and `after`. */
const breaksBetween = (before: string, after: string, beforeBefore: string | undefined): boolean => {
  if (before === "\u00a0" || after === "\u00a0" || before === "\u202f" || after === "\u202f") return false
  if (before === "\u2060" || after === "\u2060") return false
  if (before === " ") return after !== " "
  if (before === zeroWidthSpace || before === softHyphen) return true
  if (after === " " || after === zeroWidthSpace || after === softHyphen) return false
  if (dashes.has(before)) {
    return beforeBefore !== undefined && beforeBefore !== " " && !(before === "-" && isDigit(after))
  }
  if (closing.has(after) || opening.has(before)) return false
  return isIdeographic(before) || isIdeographic(after)
}

/** Splits one paragraph line into segments that each end at a break opportunity. */
export const segmentsOf = (line: string): ReadonlyArray<string> => {
  const chars = Array.from(line)
  const segments: Array<string> = []
  let current = ""
  Arr.forEach(chars, (char, i) => {
    current += char
    const next = chars[i + 1]
    if (next !== undefined && breaksBetween(char, next, chars[i - 1])) {
      segments.push(current)
      current = ""
    }
  })
  if (current.length > 0) segments.push(current)
  return segments
}

const invisible = new Set([zeroWidthSpace, softHyphen])

/** A line of text, as positions in its characters (code points). */
export interface LineRange {
  /** The first character of the line. */
  readonly start: number
  /** Just past the last character shown: trailing spaces and break hints are left out. */
  readonly end: number
  /** Whether a soft hyphen ends the line, so it shows as "-". */
  readonly hyphen: boolean
  /** Whether the line ends a paragraph: at a newline or the end of the text. */
  readonly last: boolean
}

/** Whether a line may break before each character (index 0 never does). */
export const breakPoints = (chars: ReadonlyArray<string>, start: number, end: number): ReadonlyArray<number> => {
  const points: Array<number> = []
  for (let i = start + 1; i < end; i++) {
    if (breaksBetween(chars[i - 1]!, chars[i]!, i - 2 >= start ? chars[i - 2] : undefined)) points.push(i)
  }
  return points
}

/**
 * Breaks characters into lines no wider than `widthOf(line)`, the width of each line in
 * turn. `measure(start, end, hyphen)` gives the width of the characters from `start` to
 * `end`, plus a hyphen when `hyphen` is true; it should leave out zero-width spaces and soft
 * hyphens, which never show. Line breaks follow the rules above.
 */
export const breakRanges = (
  chars: ReadonlyArray<string>,
  measure: (start: number, end: number, hyphen: boolean) => number,
  widthOf: (line: number) => number
): ReadonlyArray<LineRange> => {
  const out: Array<LineRange> = []
  // Where a line ending at `end` stops showing, and whether it shows a hyphen
  const shownEnd = (start: number, end: number, last: boolean): readonly [number, boolean] => {
    if (last && end > start && chars[end - 1] === softHyphen) return [end, true]
    let e = end
    while (e > start && (chars[e - 1] === " " || invisible.has(chars[e - 1]!))) e--
    return [e, false]
  }
  const fits = (start: number, end: number, last: boolean): boolean => {
    const [e, hyphen] = shownEnd(start, end, last)
    // A tolerance, so text laid out at exactly its own width (as a box sized to it is) stays on one line
    return measure(start, e, hyphen) <= widthOf(out.length) + 1e-6
  }
  const push = (start: number, end: number, last: boolean, paragraphEnd: boolean) => {
    const [e, hyphen] = shownEnd(start, end, last)
    out.push({ start, end: e, hyphen, last: paragraphEnd })
  }
  let paragraphStart = 0
  while (paragraphStart <= chars.length) {
    let paragraphEnd = paragraphStart
    while (paragraphEnd < chars.length && chars[paragraphEnd] !== "\n") paragraphEnd++
    if (paragraphEnd === paragraphStart) {
      out.push({ start: paragraphStart, end: paragraphStart, hyphen: false, last: true })
    } else {
      const pending: Array<readonly [number, number]> = []
      let segmentStart = paragraphStart
      for (const point of breakPoints(chars, paragraphStart, paragraphEnd)) {
        pending.push([segmentStart, point])
        segmentStart = point
      }
      pending.push([segmentStart, paragraphEnd])
      let lineStart = paragraphStart
      let lineEnd = paragraphStart
      while (pending.length > 0) {
        const [segStart, segEnd] = pending.shift()!
        if (fits(lineStart, segEnd, true)) {
          lineEnd = segEnd
          continue
        }
        if (lineEnd > lineStart) {
          push(lineStart, lineEnd, true, false)
          lineStart = segStart
          lineEnd = segStart
          pending.unshift([segStart, segEnd])
          continue
        }
        // The segment alone is too wide: split it inside the word, at least one character
        let end = segStart + 1
        while (end < segEnd && joinsPrevious(chars, end)) end++
        let fitEnd = end
        for (let i = end + 1; i <= segEnd; i++) {
          if (i < segEnd && joinsPrevious(chars, i)) continue
          if (!fits(segStart, i, false)) break
          fitEnd = i
        }
        const rest = fitEnd < segEnd
        push(segStart, fitEnd, false, !rest && pending.length === 0)
        lineStart = fitEnd
        lineEnd = fitEnd
        if (rest) pending.unshift([fitEnd, segEnd])
      }
      if (lineEnd > lineStart) push(lineStart, lineEnd, true, true)
    }
    paragraphStart = paragraphEnd + 1
  }
  return out
}

/** The characters of a line as it shows: break hints removed, and a hyphen if it has one. */
export const shownText = (chars: ReadonlyArray<string>, line: LineRange): string =>
  Arr.join(Arr.filter(chars.slice(line.start, line.end), (c) => !invisible.has(c)), "") + (line.hyphen ? "-" : "")

/**
 * Breaks text into lines no wider than `maxWidth`, as `measure` measures them. The lines
 * are returned as they show: break hints removed, a soft hyphen that ends a line shown as
 * "-", and spaces at the end of a wrapped line dropped.
 */
export const breakLines = (
  text: string,
  measure: (text: string) => number,
  maxWidth: number
): ReadonlyArray<string> => {
  const chars = Array.from(Str.replace(/\r\n?/g, "\n")(text))
  const lines = breakRanges(
    chars,
    (start, end, hyphen) => measure(shownText(chars, { start, end, hyphen, last: false })),
    () => maxWidth
  )
  return Arr.map(lines, (line) => shownText(chars, line))
}
