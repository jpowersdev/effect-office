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
const dashes = new Set(["-", "\u2010", "\u2012", "\u2013", "\u2014"])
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

// Combining marks stay with the character before them when a word is split
const isMark = inRanges([
  [0x0300, 0x036f],
  [0x1ab0, 0x1aff],
  [0x20d0, 0x20ff],
  [0xfe20, 0xfe2f],
  [0x200d, 0x200d],
  [0xfe00, 0xfe0f]
])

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

/** The text of a segment as it shows on a line it ends (`last`) or continues. */
const shown = (segment: string, last: boolean): string => {
  const ends = last && Str.endsWith(softHyphen)(segment)
  const visible = Str.replace(/[\u200b\u00ad]/g, "")(segment)
  return ends ? `${visible}-` : visible
}

const trimEnd = (text: string): string => Str.replace(/ +$/, "")(text)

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

/** Splits a word wider than the line into pieces that fit, at least one character each. */
const splitWord = (
  word: string,
  measure: (text: string) => number,
  maxWidth: number
): readonly [string, string] => {
  const chars = Array.from(word)
  let end = 1
  while (end < chars.length && isMark(chars[end]!)) end++
  let fits = end
  for (let i = end + 1; i <= chars.length; i++) {
    if (i < chars.length && isMark(chars[i]!)) continue
    if (measure(trimEnd(shown(Arr.join(Arr.take(chars, i), ""), false))) > maxWidth) break
    fits = i
  }
  return [Arr.join(Arr.take(chars, fits), ""), Arr.join(Arr.drop(chars, fits), "")]
}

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
  const out: Array<string> = []
  for (const paragraph of Str.split("\n")(Str.replace(/\r\n?/g, "\n")(text))) {
    if (paragraph.length === 0) {
      out.push("")
      continue
    }
    const pending = [...segmentsOf(paragraph)]
    let line = ""
    while (pending.length > 0) {
      const segment = pending.shift()!
      const candidate = line + segment
      if (measure(trimEnd(shown(candidate, true))) <= maxWidth) {
        line = candidate
        continue
      }
      if (line.length > 0) {
        out.push(trimEnd(shown(line, true)))
        line = ""
        pending.unshift(segment)
        continue
      }
      // The segment alone is too wide: split it inside the word
      const [head, rest] = splitWord(segment, measure, maxWidth)
      out.push(trimEnd(shown(head, false)))
      if (rest.length > 0) pending.unshift(rest)
    }
    if (line.length > 0) out.push(trimEnd(shown(line, true)))
  }
  return out
}
