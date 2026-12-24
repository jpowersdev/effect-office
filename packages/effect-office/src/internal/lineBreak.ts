/**
 * Breaks text into lines that fit a width, where Unicode's UAX #14 lets lines start:
 *
 * - spaces are dropped at the end of a line;
 * - a zero-width space (U+200B) never shows;
 * - a soft hyphen (U+00AD) shows as a hyphen only when the line breaks there;
 * - words are divided only when a word alone is wider than the line.
 */
import * as Arr from "effect/Array"
import * as Str from "effect/String"
import { lineStarts } from "./lineStarts.ts"

const zeroWidthSpace = "\u200b"
const softHyphen = "\u00ad"

const mark = /^(?:\p{M}|[\u200c\u200d]|[\u{1f3fb}-\u{1f3ff}])$/u

// The signs of Indic scripts that join the letter before them to the one after
const joiner = /^[\u094d\u09cd\u0a4d\u0acd\u0b4d\u0c4d\u0ccd\u0d4d\u1039\u17d2\u200d]$/

/** Whether a character shows as one letter with those before it, so a word is not split there. */
const joinsPrevious = (chars: ReadonlyArray<string>, index: number): boolean =>
  mark.test(chars[index]!) || (index > 0 && joiner.test(chars[index - 1]!))

/** Splits one paragraph line into segments that each end at a break opportunity. */
export const segmentsOf = (line: string): ReadonlyArray<string> => {
  const chars = Array.from(line)
  const segments: Array<string> = []
  let from = 0
  for (const start of lineStarts(chars, 0, chars.length)) {
    segments.push(Arr.join(chars.slice(from, start), ""))
    from = start
  }
  if (from < chars.length) segments.push(Arr.join(chars.slice(from), ""))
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
      for (const point of lineStarts(chars, paragraphStart, paragraphEnd)) {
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
