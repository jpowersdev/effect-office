/**
 * Where lines may break, by Unicode's UAX #14.
 *
 * Words of Thai, Lao, Khmer and Burmese, which have no spaces between them, come from
 * `Intl.Segmenter`, whose dictionaries are part of JavaScript runtimes.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { lineClasses, lineClassRuns } from "./lineBreakData.ts"

interface Runs {
  readonly starts: Uint32Array
  readonly classes: ReadonlyArray<string>
  /** Whether each run is of wide characters of East Asia. */
  readonly wide: ReadonlyArray<boolean>
}

let runs: Runs | undefined

const readRuns = (): Runs => {
  const items = Array.from(Str.matchAll(/[0-9a-f]*[^0-9a-f]/g)(lineClassRuns), ([item]) => item)
  const starts = new Uint32Array(items.length)
  const classes: Array<string> = []
  const wide: Array<boolean> = []
  let at = 0
  for (const [i, item] of items.entries()) {
    starts[i] = at
    at += (item.length === 1 ? 0 : Number.parseInt(Str.slice(0, -1)(item), 16)) + 1
    const name = lineClasses[item[item.length - 1]!]!
    classes.push(Str.replace("+", "")(name))
    wide.push(Str.endsWith("+")(name))
  }
  return { starts, classes, wide }
}

const runOf = ({ starts }: Runs, code: number): number => {
  let low = 0
  let high = starts.length - 1
  while (low < high) {
    const middle = (low + high + 1) >> 1
    if (starts[middle]! <= code) low = middle
    else high = middle - 1
  }
  return low
}

type Classes = ReadonlySet<string>
const setOf = (names: string): Classes => new Set(Str.split(" ")(names))

const hard = setOf("BK CR LF NL")
/** What a combining mark does not go with. */
const alone = setOf("BK CR LF NL SP ZW")
const notBefore = setOf("CL CP EX SY")
const beforeOpenQuote = setOf("BK CR LF NL OP QU QI QF GL SP ZW")
const afterCloseQuote = setOf("SP GL WJ CL QU QI QF CP EX IS SY BK CR LF NL ZW")
const beforeHyphen = setOf("BK CR LF NL SP ZW CB GL")
const nonStarters = setOf("BA HH HY NS")
const hyphens = setOf("HY HH")
const quotes = setOf("QU QI QF")
const letters = setOf("AL HL DC XP")
const ideographs = setOf("ID EB EM")
const syllables = setOf("JL JV JT H2 H3")
const prefixes = setOf("PR PO")
const aksaras = setOf("AK DC AS")

let segmenter: Intl.Segmenter | undefined

/** The scripts that runtimes have dictionaries for. */
const dictionaryScripts = /[\u0e00-\u0eff\u1000-\u109f\u1780-\u17ff\u19e0-\u19ff\ua9e0-\ua9ff\uaa60-\uaa7f]/

/** Adds where words start in a run of letters without spaces, as places in `chars`. */
const addWords = (chars: ReadonlyArray<string>, start: number, end: number, starts: Set<number>): void => {
  const text = Arr.join(chars.slice(start, end), "")
  if (!dictionaryScripts.test(text) || typeof Intl === "undefined" || Intl.Segmenter === undefined) return
  // The dictionaries go by script, so the language does not matter
  segmenter ??= new Intl.Segmenter("en", { granularity: "word" })
  let at = start
  let position = 0
  for (const { index } of segmenter.segment(text)) {
    while (position < index) position += chars[at++]!.length
    if (at > start) starts.add(at)
  }
}

interface Sequence {
  /** The class of each character, which has the marks on it. */
  readonly classes: ReadonlyArray<string>
  readonly wide: ReadonlyArray<boolean>
}

/** The last class before a place that is not a space, and where it is. */
const beforeSpaces = (classes: ReadonlyArray<string>, index: number): number => {
  let at = index - 1
  while (at >= 0 && classes[at] === "SP") at--
  return at
}

/** Whether a number ends before a place, which may have a bracket closed after it if `closed`. */
const endsNumber = (classes: ReadonlyArray<string>, index: number, closed: boolean): boolean => {
  let at = index - 1
  if (closed && (classes[at] === "CL" || classes[at] === "CP")) at--
  while (at >= 0 && (classes[at] === "SY" || classes[at] === "IS")) at--
  return classes[at] === "NU"
}

const startsNumber = (classes: ReadonlyArray<string>, index: number): boolean =>
  classes[index] === "NU" ||
  (classes[index] === "OP" &&
    (classes[index + 1] === "NU" || (classes[index + 1] === "IS" && classes[index + 2] === "NU")))

const isPairedFlag = (classes: ReadonlyArray<string>, index: number): boolean => {
  let at = index
  while (at > 0 && classes[at - 1] === "RI") at--
  return (index - at) % 2 === 1
}

/** The rules from LB11 on, in the order and with the numbers they have in UAX #14. */
const mayStart = ({ classes, wide }: Sequence, index: number, startsWord: boolean): boolean => {
  const before = classes[index - 1]!
  const after = classes[index]!
  const first = classes[index - 2]
  const next = classes[index + 1]
  if (before === "WJ" || after === "WJ" || before === "GL") return false // LB11, LB12
  if (after === "GL" && before !== "SP" && before !== "BA" && !hyphens.has(before)) return false // LB12a
  if (notBefore.has(after)) return false // LB13
  const at = beforeSpaces(classes, index)
  const word = classes[at]
  if (word === "OP") return false // LB14
  if (word === "QI" && (at === 0 || beforeOpenQuote.has(classes[at - 1]!))) return false // LB15a
  if (after === "QF" && (next === undefined || afterCloseQuote.has(next))) return false // LB15b
  if (after === "IS") return before === "SP" && next === "NU" // LB15c, LB15d
  if ((word === "CL" || word === "CP") && after === "NS") return false // LB16
  if (word === "B2" && after === "B2") return false // LB17
  if (before === "SP") return true // LB18
  if (after === "QU" || after === "QF" || before === "QU" || before === "QI") return false // LB19
  if (quotes.has(after) && (wide[index - 1] !== true || next === undefined || wide[index + 1] !== true)) return false // LB19a
  if (quotes.has(before) && (wide[index] !== true || first === undefined || wide[index - 2] !== true)) return false
  if (before === "CB" || after === "CB") return true // LB20
  if (hyphens.has(before) && letters.has(after) && (first === undefined || beforeHyphen.has(first))) return false // LB20a
  if (nonStarters.has(after) || before === "BB") return false // LB21
  if (hyphens.has(before) && first === "HL" && after !== "HL") return false // LB21a
  if (before === "SY" && after === "HL") return false // LB21b
  if (after === "IN") return false // LB22
  if ((letters.has(before) && after === "NU") || (before === "NU" && letters.has(after))) return false // LB23
  if (before === "PR" && ideographs.has(after)) return false // LB23a
  if (ideographs.has(before) && after === "PO") return false
  if (prefixes.has(before) && letters.has(after)) return false // LB24
  if (letters.has(before) && prefixes.has(after)) return false
  if (prefixes.has(after) && endsNumber(classes, index, true)) return false // LB25
  if (after === "NU" && endsNumber(classes, index, false)) return false
  if (prefixes.has(before) && startsNumber(classes, index)) return false
  if ((before === "HY" || before === "IS") && after === "NU") return false
  if (before === "JL" && syllables.has(after) && after !== "JT") return false // LB26
  if ((before === "JV" || before === "H2") && (after === "JV" || after === "JT")) return false
  if ((before === "JT" || before === "H3") && after === "JT") return false
  if (syllables.has(before) && after === "PO") return false // LB27
  if (before === "PR" && syllables.has(after)) return false
  if (letters.has(before) && letters.has(after)) return startsWord // LB28
  if (before === "AP" && aksaras.has(after)) return false // LB28a
  if (aksaras.has(before) && (after === "VF" || after === "VI")) return false
  if (before === "VI" && first !== undefined && aksaras.has(first) && (after === "AK" || after === "DC")) return false
  if (aksaras.has(before) && aksaras.has(after) && next === "VF") return false
  if (before === "IS" && letters.has(after)) return false // LB29
  if ((letters.has(before) || before === "NU") && after === "OP" && wide[index] !== true) return false // LB30
  if (before === "CP" && wide[index - 1] !== true && (letters.has(after) || after === "NU")) return false
  if (before === "RI" && after === "RI") return !isPairedFlag(classes, index) // LB30a
  return !((before === "EB" || before === "XP") && after === "EM") // LB30b, LB31
}

/** The places in `chars` from `start` to `end` where a line may start, `start` itself left out. */
export const lineStarts = (chars: ReadonlyArray<string>, start: number, end: number): ReadonlyArray<number> => {
  runs ??= readRuns()
  // Characters with the marks on them, which count as one
  const classes: Array<string> = []
  const wide: Array<boolean> = []
  const places: Array<number> = []
  const wordStarts = new Set<number>()
  let wordRun = -1
  let previous = ""
  for (let i = start; i < end; i++) {
    const run = runOf(runs, Option.getOrElse(Str.codePointAt(0)(chars[i]!), () => 0))
    let name = runs.classes[run]!
    const isWord = name === "SA" || name === "SM"
    if (isWord && wordRun < 0) wordRun = i
    if (!isWord && name !== "CM" && name !== "ZWJ" && wordRun >= 0) {
      addWords(chars, wordRun, i, wordStarts)
      wordRun = -1
    }
    if (isWord) name = name === "SM" ? "CM" : "AL"
    if (name === "CM" || name === "ZWJ") {
      if (previous !== "" && !alone.has(previous)) continue
      name = "AL"
    }
    previous = name
    classes.push(name)
    wide.push(runs.wide[run]!)
    places.push(i)
  }
  if (wordRun >= 0) addWords(chars, wordRun, end, wordStarts)
  return Arr.filter(places, (place, i) => {
    if (i === 0) return false
    const before = classes[i - 1]!
    const after = classes[i]!
    if (hard.has(before)) return !(before === "CR" && after === "LF") // LB4, LB5
    if (hard.has(after) || after === "SP" || after === "ZW") return false // LB6, LB7
    if (classes[beforeSpaces(classes, i)] === "ZW") return true // LB8
    if (chars[place - 1] === "\u200d") return false // LB8a
    return mayStart({ classes, wide }, i, wordStarts.has(place))
  })
}
