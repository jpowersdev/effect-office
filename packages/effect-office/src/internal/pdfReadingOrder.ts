/**
 * Reading order: text that runs from right to left, put back from how a page shows it to
 * how it is written.
 *
 * A page only says which glyph goes where. Programs draw Hebrew and Arabic from left to
 * right, from right to left, or word by word, so the order of the drawing says nothing.
 * What a reader sees does: the glyphs of a line are sorted by place, and the bidirectional
 * algorithm, which is its own inverse, turns the order seen into the order read.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Order from "effect/Order"
import * as Str from "effect/String"
import { bidiClass, bidiClassNamed, mirrored, resolveBidi, visualOrder } from "./bidi.ts"

const rightToLeft = /[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc\u{10800}-\u{10fff}\u{1e800}-\u{1efff}]/u

/** Whether text holds characters of a script that runs from right to left. */
export const hasRightToLeft = (text: string): boolean => rightToLeft.test(text)

const presentationForm = /[\ufb1d-\ufb28\ufb2a-\ufdfb\ufe70-\ufefc]/

/** Writes letters stored by their shape (initial, medial, final, joined) as the plain letters. */
export const plainLetters = (text: string): string =>
  presentationForm.test(text)
    ? Arr.join(
      Arr.map(Array.from(text), (char) =>
        presentationForm.test(char)
          // The shape of a mark alone decomposes to a space and the mark
          ? Str.replace(/^ /, "")(Str.normalize("NFKC")(char))
          : char),
      ""
    )
    : text

/** Something drawn on a baseline: where it starts and ends along it, and how far up it sits. */
export interface Drawn {
  readonly text: string
  readonly from: number
  readonly to: number
  readonly up: number
  readonly size: number
}

const loneMarks = /^\p{M}+$/u

const isLoneMark = (text: string) => loneMarks.test(text) && hasRightToLeft(text)

/**
 * Finds the parts of letters that repeat the text of the letter: some programs draw a
 * letter and its dots as two glyphs and give both the same text.
 */
const repeats = (drawn: ReadonlyArray<Drawn>): ReadonlyArray<boolean> => {
  const repeated = Arr.map(drawn, () => false)
  for (let i = 0; i < drawn.length;) {
    const { text } = drawn[i]!
    let end = i + 1
    while (end < drawn.length && drawn[end]!.text === text) end++
    if (end - i > 1 && hasRightToLeft(text)) {
      // The letter is the next glyph with a width, or the last one before
      const look = (from: number, to: number, step: number) => {
        let letter: Drawn | undefined
        for (let k = from; k !== to; k += step) {
          const part = drawn[k]!
          if (part.to - part.from > part.size * 0.05) letter = part
          else if (holds(letter, part)) repeated[k] = true
        }
      }
      look(i, end, 1)
      look(end - 1, i - 1, -1)
    }
    i = end
  }
  return repeated
}

/** Whether a letter has something without a width of its own on it. */
const holds = (base: Drawn | undefined, mark: Drawn): boolean => {
  if (base === undefined || !hasRightToLeft(base.text)) return false
  const at = (mark.from + mark.to) / 2
  const slack = base.size * 0.15
  return Num.between(at, { minimum: base.from - slack, maximum: base.to + slack }) &&
    Math.abs(base.up - mark.up) < base.size * 1.2
}

/**
 * Joins Hebrew and Arabic marks drawn as glyphs of their own to the letter they sit on.
 * Answers the letters, by their index, with the text of each and its marks.
 */
export const attachMarks = (
  all: ReadonlyArray<Drawn>
): ReadonlyArray<{ readonly index: number; readonly text: string }> => {
  const repeated = repeats(all)
  const kept = Arr.filter(Arr.map(all, (_, index) => index), (index) => !repeated[index]!)
  const drawn = Arr.map(kept, (index) => all[index]!)
  const isMark = Arr.map(drawn, (item) => isLoneMark(item.text))
  // Where letters are drawn from left to right, their marks come before them
  let steps = 0
  for (let i = 1; i < drawn.length; i++) {
    const [a, b] = [drawn[i - 1]!, drawn[i]!]
    if (isMark[i - 1]! || isMark[i]! || !hasRightToLeft(a.text) || !hasRightToLeft(b.text)) continue
    if (Math.abs(a.up - b.up) < b.size * 0.5) steps += Math.sign(b.from - a.from)
  }
  const out: Array<{ readonly index: number; readonly text: string }> = []
  let i = 0
  while (i < drawn.length) {
    if (!isMark[i]!) {
      out.push({ index: kept[i]!, text: drawn[i]!.text })
      i++
      continue
    }
    let end = i
    while (end < drawn.length && isMark[end]!) end++
    const before = i > 0 ? drawn[i - 1] : undefined
    const after = drawn[end]
    let split = i
    while (split < end && holds(before, drawn[split]!) && !(steps > 0 && holds(after, drawn[split]!))) split++
    const last = out[out.length - 1]
    if (split > i && last !== undefined) {
      const text = last.text + Arr.join(Arr.map(drawn.slice(i, split), (mark) => mark.text), "")
      out[out.length - 1] = { index: last.index, text: Str.normalize("NFC")(text) }
    }
    const rest = drawn.slice(split, end)
    if (after !== undefined && Arr.every(rest, (mark) => holds(after, mark))) {
      if (rest.length > 0) {
        const marks = Arr.join(Arr.map(Arr.reverse(rest), (mark) => mark.text), "")
        out.push({ index: kept[end]!, text: Str.normalize("NFC")(after.text + marks) })
        end++
      }
    } else for (let k = split; k < end; k++) out.push({ index: kept[k]!, text: drawn[k]!.text })
    i = end
  }
  return out
}

/** An item of a line: a letter with its marks, a ligature, a sign or a space. */
export interface Seen extends Drawn {
  /** The character spacing the file asked for after it. */
  readonly spacing: number
  readonly widthsKnown: boolean
  /** The font, by identity. */
  readonly font: object
}

/** What the lines of a page say together about how to read each of them. */
export interface PageReading {
  /** The direction of most words on the page. */
  readonly base: 0 | 1
  /** Fonts whose brackets are written the way they are read, not the way they look. */
  readonly swapped: ReadonlySet<object>
}

const classL = bidiClassNamed("L")
const classR = bidiClassNamed("R")
const classAL = bidiClassNamed("AL")
const classEN = bidiClassNamed("EN")
const classAN = bidiClassNamed("AN")
const classWS = bidiClassNamed("WS")
const classON = bidiClassNamed("ON")
const classNSM = bidiClassNamed("NSM")
const steering = new Set(Arr.map(
  ["BN", "LRE", "LRO", "RLE", "RLO", "PDF", "LRI", "RLI", "FSI", "PDI"],
  bidiClassNamed
))
const breaks = new Set(Arr.map(["B", "S"], bidiClassNamed))

const isStrong = (kind: number) => kind === classL || kind === classR || kind === classAL

/** The class of an item: that of its first letter, or else of its first character. */
const kindOf = (text: string): number => {
  let first: number | undefined
  for (const char of text) {
    const kind = bidiClass(char)
    if (isStrong(kind)) return kind
    first ??= kind
  }
  if (first === undefined || breaks.has(first)) return classWS
  if (steering.has(first)) return classON
  return first === classNSM ? hasRightToLeft(text) ? classR : classON : first
}

const isBlank = (text: string) => Str.trim(text).length === 0

const countWords = (texts: ReadonlyArray<string>): { readonly left: number; readonly right: number } => {
  let left = 0
  let right = 0
  let counted = false
  for (const text of texts) {
    if (isBlank(text)) counted = false
    else if (!counted) {
      const kind = kindOf(text)
      if (!isStrong(kind)) continue
      if (kind === classL) left++
      else right++
      counted = true
    }
  }
  return { left, right }
}

const pairs = new Map([["(", ")"], ["[", "]"], ["{", "}"], ["«", "»"], ["‹", "›"]])

/** Counts the pairs of brackets in the order seen, as opening then closing or the other way round. */
const countPairs = (texts: ReadonlyArray<string>, swapped: boolean): number => {
  const open: Array<string> = []
  let count = 0
  for (const text of texts) {
    const char = swapped ? mirrored(text) : text
    const closing = pairs.get(char)
    if (closing !== undefined) open.push(closing)
    else if (open.length > 0 && open[open.length - 1] === char) {
      open.pop()
      count++
    }
  }
  return count
}

const byPlace = Order.mapInput(Num.Order, (item: { readonly from: number }) => item.from)

/** Puts the items of a line in the order seen, from left to right. */
const seenOrder = <A extends Seen>(line: ReadonlyArray<A>): ReadonlyArray<A> => {
  const sorted = Arr.sort(line, byPlace)
  // Some programs draw text twice, a little apart, to make it bold
  return Arr.filter(sorted, (item, i) => {
    const previous = sorted[i - 1]
    return previous === undefined || previous.text !== item.text || isBlank(item.text) ||
      item.from - previous.from > item.size * 0.1
  })
}

/** Looks at all lines of a page for what one line alone does not say. */
export const readPage = (lines: ReadonlyArray<ReadonlyArray<Seen>>): PageReading => {
  let left = 0
  let right = 0
  const looks = new Map<object, number>()
  for (const line of lines) {
    const seen = seenOrder(line)
    const words = countWords(Arr.map(seen, (item) => item.text))
    left += words.left
    right += words.right
    const byFont = new Map<object, Array<string>>()
    for (const item of seen) {
      if (mirrored(item.text) === item.text) continue
      const texts = byFont.get(item.font)
      if (texts === undefined) byFont.set(item.font, [item.text])
      else texts.push(item.text)
    }
    for (const [font, texts] of byFont) {
      looks.set(font, (looks.get(font) ?? 0) + countPairs(texts, false) - countPairs(texts, true))
    }
  }
  const swapped = new Set<object>()
  for (const [font, count] of looks) if (count < 0) swapped.add(font)
  return { base: right > left ? 1 : 0, swapped }
}

const sentenceEnd = /^(?:[.,:;!?\u2026\u060c\u061b\u061f\u06d4]|\.\.\.)$/

/** The direction of a line as its own items show it, or else that of what is around it. */
const baseOf = (items: ReadonlyArray<Seen>, around: 0 | 1): 0 | 1 => {
  const shown = Arr.filter(items, (item) => !isBlank(item.text))
  const { left, right } = countWords(Arr.map(items, (item) => item.text))
  if (left + right === 0) return around
  // A sentence ends on the left when it runs from right to left
  const endsLeft = sentenceEnd.test(shown[0]!.text)
  const endsRight = sentenceEnd.test(shown[shown.length - 1]!.text)
  if (endsLeft !== endsRight) return endsLeft ? 1 : 0
  if (left === 0 || right === 0) return right > 0 ? 1 : 0
  // Only a line mostly in the other direction goes against what is around it
  const [most, least] = [Math.max(left, right), Math.min(left, right)]
  return most >= least * 2 && most - least >= 4 ? right > left ? 1 : 0 : around
}

/** One item of a line as read: which item it is, and its text there. A space between words has no item. */
export interface Read<A> {
  readonly item: A | undefined
  readonly text: string
}

/** Reads the items of a line that has right-to-left text, given in any order. */
export const readLine = <A extends Seen>(line: ReadonlyArray<A>, page: PageReading): ReadonlyArray<Read<A>> => {
  const seen = seenOrder(line)
  // Cells and columns are read one after another, each on its own
  const cells: Array<Array<Read<A>>> = []
  let cell: Array<Read<A>> = []
  let previous: A | undefined
  let end = 0
  for (const item of seen) {
    if (previous !== undefined) {
      const size = Math.max(previous.size, item.size)
      const gap = item.from - end - previous.spacing
      if (gap > size * 1.5) {
        cells.push(cell)
        cell = []
      } else if (gap > size * (previous.widthsKnown && item.widthsKnown ? 0.12 : 0.3)) {
        const last = cell[cell.length - 1]
        if (last !== undefined && !isBlank(last.text) && !isBlank(item.text)) cell.push({ item: undefined, text: " " })
      }
    }
    cell.push({ item, text: page.swapped.has(item.font) ? mirrored(item.text) : item.text })
    end = previous === undefined ? item.to : Math.max(end, item.to)
    previous = item
  }
  cells.push(cell)
  const base = baseOf(seen, page.base)
  const read = Arr.map(
    cells,
    (items) => readCell(items, baseOf(Arr.flatMap(items, ({ item }) => item === undefined ? [] : [item]), base))
  )
  const ordered = base === 1 ? Arr.reverse(read) : read
  return Arr.flatMap(ordered, (items, i) => i === 0 ? items : [{ item: undefined, text: " " }, ...items])
}

const readCell = <A extends Seen>(items: ReadonlyArray<Read<A>>, base: 0 | 1): ReadonlyArray<Read<A>> => {
  const kinds = Arr.map(items, ({ text }) => kindOf(text))
  // Digits after an Arabic letter do not join with signs, and "after" is to the right of them here
  let right = -1
  const beforeArabic = Arr.map(kinds, () => false)
  for (let i = kinds.length - 1; i >= 0; i--) {
    if (isStrong(kinds[i]!)) right = kinds[i]!
    beforeArabic[i] = right === classAL
  }
  let left = -1
  const resolved = Arr.map(kinds, (kind, i) => {
    if (isStrong(kind)) left = kind
    if (kind === classAL) return classR
    return kind === classEN && beforeArabic[i]! && left !== classL ? classAN : kind
  })
  const { levels } = resolveBidi(resolved, Arr.map(items, ({ text }) => text), base)
  return Arr.map(visualOrder(levels), (i) => {
    const { item, text } = items[i]!
    return { item, text: (levels[i]! & 1) === 1 ? mirrored(text) : text }
  })
}
