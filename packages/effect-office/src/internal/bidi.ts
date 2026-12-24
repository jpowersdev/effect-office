/**
 * The Unicode bidirectional algorithm (UAX #9): which way each part of a text runs, and the
 * order to show its characters in. The names of the rules are those of the standard.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { bidiClassNames, bidiClassRuns, bracketPairs, mirrorPairs } from "./bidiData.ts"
import { readCharacterRuns } from "./characterRuns.ts"

// The classes, by their numbers in the data
const L = 0
const R = 1
const AL = 2
const EN = 3
const ES = 4
const ET = 5
const AN = 6
const CS = 7
const NSM = 8
const BN = 9
const B = 10
const S = 11
const WS = 12
const ON = 13
const LRE = 14
const LRO = 15
const RLE = 16
const RLO = 17
const PDF = 18
const LRI = 19
const RLI = 20
const FSI = 21
const PDI = 22

/** Finds a class by its name in the standard, such as `"AL"`. */
export const bidiClassNamed = (name: string): number => Str.split(" ")(bidiClassNames).indexOf(name)

const codeOf = (char: string): number => Option.getOrElse(Str.codePointAt(0)(char), () => 0)

let classes: ((code: number) => number) | undefined
const latin1: Array<number> = []

export const bidiClass = (char: string): number => {
  const code = codeOf(char)
  classes ??= readCharacterRuns(bidiClassRuns)
  if (code < 0x100) return latin1[code] ??= classes(code)
  return classes(code)
}

const both = (pairs: string): ReadonlyMap<string, string> => {
  const chars = Array.from(pairs)
  const map = new Map<string, string>()
  for (let i = 0; i + 1 < chars.length; i += 2) {
    map.set(chars[i]!, chars[i + 1]!)
    map.set(chars[i + 1]!, chars[i]!)
  }
  return map
}

let mirrors: ReadonlyMap<string, string> | undefined

/** The character that shows a character in text from right to left: `(` for `)`. */
export const mirrored = (char: string): string => (mirrors ??= both(mirrorPairs)).get(char) ?? char

let closings: ReadonlyMap<string, string> | undefined
let openings: ReadonlySet<string> | undefined

// These brackets are the same characters twice in Unicode
const sameBracket = (char: string): string => char === "\u2329" ? "\u3008" : char === "\u232a" ? "\u3009" : char

const isolates = (kind: number): boolean => kind === LRI || kind === RLI || kind === FSI
const removed = (kind: number): boolean =>
  kind === BN || kind === LRE || kind === RLE || kind === LRO || kind === RLO || kind === PDF
const neutral = (kind: number): boolean =>
  kind === B || kind === S || kind === WS || kind === ON || kind === PDI || isolates(kind)

const maxDepth = 125
const maxOpenBrackets = 63

/** P2 and P3: the level that the first strong character asks for, or `undefined` without one. */
const firstStrong = (
  kinds: ReadonlyArray<number>,
  partners: ReadonlyMap<number, number>,
  start: number,
  end: number
): 0 | 1 | undefined => {
  for (let i = start; i < end; i++) {
    const kind = kinds[i]!
    if (kind === L) return 0
    if (kind === R || kind === AL) return 1
    if (isolates(kind)) {
      const partner = partners.get(i)
      if (partner === undefined) return undefined
      i = partner
    }
  }
  return undefined
}

/** BD9: where each isolate ends. */
const matchIsolates = (kinds: ReadonlyArray<number>, start: number, end: number): ReadonlyMap<number, number> => {
  const partners = new Map<number, number>()
  const open: Array<number> = []
  for (let i = start; i < end; i++) {
    if (isolates(kinds[i]!)) open.push(i)
    else if (kinds[i] === PDI) {
      const from = open.pop()
      if (from !== undefined) partners.set(from, i)
    }
  }
  return partners
}

/** One paragraph, from `start` to `end`: rules P2 to I2. Answers the paragraph's level. */
const resolveParagraph = (
  original: ReadonlyArray<number>,
  chars: ReadonlyArray<string> | undefined,
  start: number,
  end: number,
  asked: 0 | 1 | undefined,
  levels: Uint8Array
): 0 | 1 => {
  const partners = matchIsolates(original, start, end)
  const base = asked ?? firstStrong(original, partners, start, end) ?? 0
  const kinds = original.slice(start, end)

  // X1 to X8: explicit levels
  const stack: Array<{ readonly level: number; readonly override: number; readonly isolate: boolean }> = [
    { level: base, override: ON, isolate: false }
  ]
  let overflowIsolates = 0
  let overflowEmbeddings = 0
  let validIsolates = 0
  for (let i = start; i < end; i++) {
    const kind = original[i]!
    const top = stack[stack.length - 1]!
    if (kind === LRE || kind === RLE || kind === LRO || kind === RLO) {
      levels[i] = top.level
      const level = kind === RLE || kind === RLO ? (top.level + 1) | 1 : (top.level + 2) & ~1
      if (level <= maxDepth && overflowIsolates === 0 && overflowEmbeddings === 0) {
        stack.push({ level, override: kind === LRO ? L : kind === RLO ? R : ON, isolate: false })
      } else if (overflowIsolates === 0) overflowEmbeddings++
    } else if (isolates(kind)) {
      levels[i] = top.level
      if (top.override !== ON) kinds[i - start] = top.override
      const rtl = kind === RLI ||
        (kind === FSI && firstStrong(original, partners, i + 1, partners.get(i) ?? end) === 1)
      const level = rtl ? (top.level + 1) | 1 : (top.level + 2) & ~1
      if (level <= maxDepth && overflowIsolates === 0 && overflowEmbeddings === 0) {
        validIsolates++
        stack.push({ level, override: ON, isolate: true })
      } else overflowIsolates++
    } else if (kind === PDI) {
      if (overflowIsolates > 0) overflowIsolates--
      else if (validIsolates > 0) {
        overflowEmbeddings = 0
        while (!stack[stack.length - 1]!.isolate) stack.pop()
        stack.pop()
        validIsolates--
      }
      const now = stack[stack.length - 1]!
      levels[i] = now.level
      if (now.override !== ON) kinds[i - start] = now.override
    } else if (kind === PDF) {
      levels[i] = top.level
      if (overflowIsolates === 0) {
        if (overflowEmbeddings > 0) overflowEmbeddings--
        else if (!top.isolate && stack.length > 1) stack.pop()
      }
    } else if (kind === B) levels[i] = base
    else {
      levels[i] = top.level
      if (top.override !== ON && kind !== BN) kinds[i - start] = top.override
    }
  }

  // X9 and X10: isolating run sequences, over the characters that count
  const sequences: Array<Array<number>> = []
  const bounds: Array<{ readonly before: number }> = []
  const continues = new Map<number, number>()
  let previous = -1
  let current = -1
  for (let i = start; i < end; i++) {
    if (removed(original[i]!)) continue
    if (previous < 0 || levels[previous] !== levels[i] || current < 0) {
      const joined = original[i] === PDI ? continues.get(i) : undefined
      if (joined === undefined) {
        current = sequences.length
        sequences.push([])
        bounds.push({ before: previous < 0 ? base : levels[previous]! })
      } else current = joined
    }
    sequences[current]!.push(i)
    if (isolates(original[i]!)) {
      const partner = partners.get(i)
      if (partner !== undefined) continues.set(partner, current)
      // What follows an isolate's start is another sequence, even at the same level
      current = -1
    }
    previous = i
  }
  const next = new Int32Array(end - start + 1).fill(-1)
  for (let i = end - 1, after = -1; i >= start; i--) {
    next[i - start] = after
    if (!removed(original[i]!)) after = i
  }
  for (let s = 0; s < sequences.length; s++) {
    const at = sequences[s]!
    const last = at[at.length - 1]!
    const level = levels[last]!
    const following = isolates(original[last]!) ? -1 : next[last - start]!
    const after = following < 0 ? base : levels[following]!
    resolveSequence(
      Arr.map(at, (i) => kinds[i - start]!),
      Arr.map(at, (i) => original[i]!),
      chars === undefined ? undefined : Arr.map(at, (i) => chars[i]!),
      (Math.max(level, bounds[s]!.before) & 1) === 1 ? R : L,
      (Math.max(level, after) & 1) === 1 ? R : L,
      (level & 1) === 1 ? R : L,
      // I1 and I2: the levels that follow from the classes
      (k, kind) => {
        levels[at[k]!] = level + ((level & 1) === 0 ? kind === R ? 1 : kind === L ? 0 : 2 : kind === R ? 0 : 1)
      }
    )
  }
  return base
}

/** The rules within a sequence of runs that belong together: W1 to N2. */
const resolveSequence = (
  kinds: Array<number>,
  original: ReadonlyArray<number>,
  chars: ReadonlyArray<string> | undefined,
  before: number,
  after: number,
  direction: number,
  done: (index: number, kind: number) => void
): void => {
  const count = kinds.length
  let strong = before
  for (let i = 0; i < count; i++) {
    // W1: marks are as the character they sit on
    if (kinds[i] === NSM) {
      const on = i === 0 ? before : kinds[i - 1]!
      kinds[i] = i > 0 && (isolates(on) || on === PDI) ? ON : on
    }
  }
  for (let i = 0; i < count; i++) {
    // W2: numbers after Arabic letters
    const kind = kinds[i]!
    if (kind === L || kind === R || kind === AL) strong = kind
    else if (kind === EN && strong === AL) kinds[i] = AN
  }
  // W3
  for (let i = 0; i < count; i++) if (kinds[i] === AL) kinds[i] = R
  for (let i = 1; i < count - 1; i++) {
    // W4: a separator inside a number
    const left = kinds[i - 1]!
    if (left !== kinds[i + 1]) continue
    if (kinds[i] === ES && left === EN) kinds[i] = EN
    else if (kinds[i] === CS && (left === EN || left === AN)) kinds[i] = left
  }
  for (let i = 0; i < count; i++) {
    // W5 and W6: signs that go with a number, and those that do not
    if (kinds[i] === ET) {
      let end = i
      while (end < count && kinds[end] === ET) end++
      const kind = (i > 0 && kinds[i - 1] === EN) || (end < count && kinds[end] === EN) ? EN : ON
      for (; i < end; i++) kinds[i] = kind
      i = end - 1
    } else if (kinds[i] === ES || kinds[i] === CS) kinds[i] = ON
  }
  strong = before
  for (let i = 0; i < count; i++) {
    // W7: numbers after letters from left to right
    const kind = kinds[i]!
    if (kind === L || kind === R) strong = kind
    else if (kind === EN && strong === L) kinds[i] = L
  }

  if (chars !== undefined) resolveBrackets(kinds, original, chars, before, direction)

  for (let i = 0; i < count; i++) {
    // N1 and N2: what is neutral goes with its surroundings, or with the run
    if (!neutral(kinds[i]!)) continue
    let end = i
    while (end < count && neutral(kinds[end]!)) end++
    const left = i === 0 ? before : kinds[i - 1] === L ? L : R
    const right = end === count ? after : kinds[end] === L ? L : R
    const kind = left === right ? left : direction
    for (; i < end; i++) kinds[i] = kind
    i = end - 1
  }
  for (let i = 0; i < count; i++) done(i, kinds[i]!)
}

/** N0: a pair of brackets goes with the text in it. */
const resolveBrackets = (
  kinds: Array<number>,
  original: ReadonlyArray<number>,
  chars: ReadonlyArray<string>,
  before: number,
  direction: number
): void => {
  if (closings === undefined || openings === undefined) {
    const all = Array.from(bracketPairs)
    closings = both(bracketPairs)
    openings = new Set(Arr.filter(all, (_, i) => i % 2 === 0))
  }
  const open: Array<readonly [closing: string, at: number]> = []
  const pairs: Array<readonly [number, number]> = []
  for (let i = 0; i < chars.length; i++) {
    const char = chars[i]!
    if (kinds[i] !== ON || !closings.has(char)) continue
    if (openings.has(char)) {
      if (open.length === maxOpenBrackets) break
      open.push([sameBracket(closings.get(char)!), i])
      continue
    }
    for (let k = open.length - 1; k >= 0; k--) {
      if (open[k]![0] !== sameBracket(char)) continue
      pairs.push([open[k]![1], i])
      open.length = k
      break
    }
  }
  pairs.sort((a, b) => a[0] - b[0])
  const strongOf = (kind: number): number | undefined =>
    kind === L ? L : kind === R || kind === EN || kind === AN ? R : undefined
  for (const [from, to] of pairs) {
    let opposite = false
    let found: number | undefined
    for (let i = from + 1; i < to && found === undefined; i++) {
      const strong = strongOf(kinds[i]!)
      if (strong === direction) found = direction
      else if (strong !== undefined) opposite = true
    }
    if (found === undefined) {
      if (!opposite) continue
      let context: number | undefined
      for (let i = from - 1; i >= 0 && context === undefined; i--) context = strongOf(kinds[i]!)
      context ??= before
      found = context !== direction ? context : direction
    }
    for (const at of [from, to]) {
      kinds[at] = found
      // Marks on a bracket go with it
      for (let i = at + 1; i < kinds.length && original[i] === NSM; i++) kinds[i] = found
    }
  }
}

export interface Bidi {
  /** The level of each character: even ones run left to right, odd ones right to left. */
  readonly levels: Uint8Array
  /** The level of the paragraph that each character is in. */
  readonly bases: Uint8Array
  readonly kinds: ReadonlyArray<number>
}

/** Finds the levels of characters by their classes. Without `chars`, brackets are like other signs. */
export const resolveBidi = (
  kinds: ReadonlyArray<number>,
  chars: ReadonlyArray<string> | undefined,
  base: 0 | 1 | undefined
): Bidi => {
  const levels = new Uint8Array(kinds.length)
  const bases = new Uint8Array(kinds.length)
  for (let start = 0; start < kinds.length;) {
    let end = start
    while (end < kinds.length && kinds[end] !== B) end++
    end = Math.min(kinds.length, end + 1)
    bases.fill(resolveParagraph(kinds, chars, start, end, base, levels), start, end)
    start = end
  }
  return { levels, bases, kinds }
}

/** L1: the levels of one line, where spaces at its end and before tabs go with the paragraph. */
export const lineLevels = ({ bases, kinds, levels }: Bidi, start: number, end: number): Uint8Array => {
  const line = levels.slice(start, end)
  let trailing = true
  for (let i = end - 1; i >= start; i--) {
    const kind = kinds[i]!
    if (kind === B || kind === S) trailing = true
    else if (kind !== WS && !isolates(kind) && kind !== PDI && !removed(kind)) trailing = false
    if (trailing) line[i - start] = bases[i]!
  }
  // Characters that only steer the text stay with their neighbor, so they do not split a run
  let level = -1
  for (let i = start; i < end; i++) {
    if (!removed(kinds[i]!)) {
      if (level < 0) line.fill(line[i - start]!, 0, i - start)
      level = line[i - start]!
    } else if (level >= 0) line[i - start] = level
  }
  return line
}

/** L2: the order to show items in, from left to right, by the level of each. */
export const visualOrder = (levels: ArrayLike<number>): Array<number> => {
  const order = levels.length === 0 ? [] : Arr.makeBy(levels.length, (i) => i)
  let highest = 0
  let lowestOdd = 255
  for (let i = 0; i < levels.length; i++) {
    const level = levels[i]!
    highest = Math.max(highest, level)
    if ((level & 1) === 1) lowestOdd = Math.min(lowestOdd, level)
  }
  for (let level = highest; level >= lowestOdd; level--) {
    for (let i = 0; i < order.length; i++) {
      if (levels[order[i]!]! < level) continue
      let end = i
      while (end < order.length && levels[order[end]!]! >= level) end++
      for (let a = i, b = end - 1; a < b; a++, b--) {
        const kept = order[a]!
        order[a] = order[b]!
        order[b] = kept
      }
      i = end
    }
  }
  return order
}
