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
      const segments: Array<readonly [number, number]> = []
      let segmentStart = paragraphStart
      for (const point of lineStarts(chars, paragraphStart, paragraphEnd)) {
        segments.push([segmentStart, point])
        segmentStart = point
      }
      segments.push([segmentStart, paragraphEnd])
      let hasSoftHyphen = false
      for (let k = paragraphStart; k < paragraphEnd; k++) {
        if (chars[k] === softHyphen) {
          hasSoftHyphen = true
          break
        }
      }
      let pIdx = 0
      while (pIdx < segments.length) {
        const [firstStart, firstEnd] = segments[pIdx]!
        if (!fits(firstStart, firstEnd, true)) {
          // The segment alone is too wide: split it inside the word with exponential + binary search
          let cur = firstStart
          while (cur < firstEnd) {
            // Find the end of the first grapheme cluster (at least one cluster per line)
            let minEnd = cur + 1
            while (minEnd < firstEnd && joinsPrevious(chars, minEnd)) minEnd++
            let fitEnd = minEnd
            if (minEnd < firstEnd) {
              // Exponential search for an upper bound that does not fit
              let lo = minEnd
              let hi = minEnd
              let step = 1
              while (hi < firstEnd) {
                let next = Math.min(firstEnd, hi + step)
                while (next < firstEnd && joinsPrevious(chars, next)) next++
                if (fits(cur, next, false)) {
                  lo = next
                  hi = next
                  step *= 2
                } else {
                  hi = next
                  break
                }
              }
              // Binary search between lo (fits) and hi (does not fit, or firstEnd)
              if (lo < hi) {
                let left = lo
                let right = hi
                while (left + 1 < right) {
                  let mid = (left + right) >>> 1
                  while (mid < right && joinsPrevious(chars, mid)) mid++
                  if (mid >= right) {
                    mid = (left + right) >>> 1
                    while (mid > left && joinsPrevious(chars, mid)) mid--
                    if (mid <= left) break
                  }
                  if (fits(cur, mid, false)) left = mid
                  else right = mid
                }
                fitEnd = left
              } else {
                fitEnd = lo
              }
            }
            const rest = fitEnd < firstEnd
            if (!rest && cur > firstStart && pIdx + 1 < segments.length && fits(cur, firstEnd, true)) {
              segments[pIdx] = [cur, firstEnd]
              break
            }
            push(cur, fitEnd, false, !rest && pIdx + 1 === segments.length)
            cur = fitEnd
          }
          if (segments[pIdx]![0] === firstStart) pIdx++
          continue
        }
        // At least segments[pIdx] fits; find the furthest segment that fits on this line
        let endIdx = pIdx
        if (hasSoftHyphen) {
          while (endIdx + 1 < segments.length && fits(firstStart, segments[endIdx + 1]![1], true)) {
            endIdx++
          }
        } else {
          let lo = pIdx
          let hi = pIdx
          let step = 1
          while (hi + 1 < segments.length) {
            const next = Math.min(segments.length - 1, hi + step)
            if (fits(firstStart, segments[next]![1], true)) {
              lo = next
              hi = next
              step *= 2
            } else {
              hi = next
              break
            }
          }
          while (lo + 1 < hi) {
            const mid = (lo + hi) >>> 1
            if (fits(firstStart, segments[mid]![1], true)) lo = mid
            else hi = mid
          }
          endIdx = lo
        }
        const isLast = endIdx + 1 === segments.length
        push(firstStart, segments[endIdx]![1], true, isLast)
        pIdx = endIdx + 1
      }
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
