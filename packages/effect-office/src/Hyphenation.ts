/**
 * Finds where words may be divided at the end of a line.
 *
 * Text is not hyphenated unless it is asked for. Give a {@link Hyphenator} to a PDF's text
 * as its `hyphenate` style, to `Pdf.flow` for all of its text, or to a conversion to PDF.
 *
 * @stability experimental
 * @since 0.8.0
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import { englishExceptions, englishPatterns } from "./internal/hyphenationEnglish.ts"

/**
 * Splits a word into the parts that a line may end between, such as `["hy", "phen", "ation"]`.
 *
 * **Details**
 *
 * The parts join up to the word that was given. A word that must stay whole is one part.
 * A hyphenator is given words of letters only, without the punctuation around them.
 *
 * @stability experimental
 * @category models
 * @since 0.8.0
 */
export type Hyphenator = (word: string) => ReadonlyArray<string>

interface Rules {
  /** The digits of each pattern by its letters, one for each place around them. */
  readonly patterns: ReadonlyMap<string, ReadonlyArray<number>>
  readonly longest: number
  /** Where the words in the list of exceptions divide. */
  readonly exceptions: ReadonlyMap<string, ReadonlyArray<number>>
}

const wordsOf = (text: string): ReadonlyArray<string> => Arr.filter(Str.split(/\s+/)(text), Str.isNonEmpty)

const parseRules = (patterns: string, exceptions: string): Rules => {
  const table = new Map<string, ReadonlyArray<number>>()
  let longest = 0
  for (const pattern of wordsOf(patterns)) {
    const values: Array<number> = [0]
    let letters = ""
    for (const char of pattern) {
      if (char >= "0" && char <= "9") values[values.length - 1] = Number(char)
      else {
        letters += char
        values.push(0)
      }
    }
    table.set(letters, values)
    longest = Math.max(longest, letters.length)
  }
  const divided = new Map(Arr.map(wordsOf(exceptions), (word) => {
    const points: Array<number> = []
    let letters = ""
    for (const part of Str.split("-")(word)) {
      if (letters.length > 0) points.push(letters.length)
      letters += part
    }
    return [letters, points] as const
  }))
  return { patterns: table, longest, exceptions: divided }
}

/** The places a word divides by Liang's algorithm: those with an odd number after every pattern in it has had its say. */
const divisionsOf = (rules: Rules, word: string): ReadonlyArray<number> => {
  const exception = rules.exceptions.get(word)
  if (exception !== undefined) return exception
  // Patterns use a dot for the start and the end of a word
  const bounded = `.${word}.`
  const values = Arr.makeBy(bounded.length + 1, () => 0)
  for (let start = 0; start < bounded.length; start++) {
    const last = Math.min(bounded.length, start + rules.longest)
    for (let end = start + 1; end <= last; end++) {
      const pattern = rules.patterns.get(Str.slice(start, end)(bounded))
      if (pattern === undefined) continue
      for (let i = 0; i < pattern.length; i++) values[start + i] = Math.max(values[start + i]!, pattern[i]!)
    }
  }
  const points: Array<number> = []
  for (let i = 1; i < word.length; i++) {
    if (values[i + 1]! % 2 === 1) points.push(i)
  }
  return points
}

/**
 * Creates a hyphenator for a language from its TeX patterns.
 *
 * **When to use**
 *
 * Use to hyphenate languages other than English. The patterns of about 80 languages are at
 * https://www.hyphenation.org/tex, each under its own license.
 *
 * **Details**
 *
 * `patterns` and `exceptions` are lists with spaces or line breaks between them, as in the
 * `.pat.txt` and `.hyp.txt` files there. `leftMin` and `rightMin` are the fewest letters to
 * leave before and after a hyphen, 2 and 3 when left out. The patterns are parsed the first
 * time a word is hyphenated.
 *
 * **Example** (Hyphenating with patterns)
 *
 * ```ts import.meta.vitest
 * import { Hyphenation } from "@jpowersdev/effect-office"
 *
 * const hyphenate = Hyphenation.fromPatterns({ patterns: "1ba 1na", exceptions: "ta-ble", rightMin: 2 })
 * hyphenate("banana") // => ["ba", "na", "na"]
 * hyphenate("Table") // => ["Ta", "ble"]
 * ```
 *
 * @stability experimental
 * @category constructors
 * @since 0.8.0
 */
export const fromPatterns = (options: {
  readonly patterns: string
  readonly exceptions?: string | undefined
  readonly leftMin?: number | undefined
  readonly rightMin?: number | undefined
}): Hyphenator => {
  const leftMin = Math.max(1, options.leftMin ?? 2)
  const rightMin = Math.max(1, options.rightMin ?? 3)
  let rules: Rules | undefined
  return (word) => {
    const lower = Str.toLowerCase(word)
    // Lowercase letters that take another number of characters would move the places
    if (word.length < leftMin + rightMin || lower.length !== word.length) return [word]
    rules ??= parseRules(options.patterns, options.exceptions ?? "")
    const points = Arr.filter(
      divisionsOf(rules, lower),
      (point) => Num.between(point, { minimum: leftMin, maximum: word.length - rightMin })
    )
    return Arr.map([0, ...points], (start, i) => Str.slice(start, points[i])(word))
  }
}

/**
 * Hyphenates American English, by the patterns that TeX uses.
 *
 * **Example** (Hyphenating a paragraph)
 *
 * ```ts import.meta.vitest
 * import { Hyphenation, Pdf } from "@jpowersdev/effect-office"
 *
 * Hyphenation.english("documentation") // => ["doc", "u", "men", "ta", "tion"]
 *
 * const layout = Pdf.standardTextMetrics.layout("Read the documentation", {
 *   width: 75,
 *   hyphenate: Hyphenation.english
 * })
 * layout.lines.map((line) => line.text) // => ["Read the docu-", "mentation"]
 * ```
 *
 * @see fromPatterns for other languages
 * @stability experimental
 * @category constants
 * @since 0.8.0
 */
export const english: Hyphenator = fromPatterns({ patterns: englishPatterns, exceptions: englishExceptions })
