/**
 * Finds the form that each letter of a connected script takes: alone, or at the start, middle
 * or end of a joined group.
 *
 * @internal
 */
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { readCharacterRuns } from "./characterRuns.ts"
import type { Ordered } from "./fontNormalize.ts"
import { joiningRuns } from "./joiningData.ts"

/** The features for the forms, in the order they apply. */
export const joiningForms = ["isol", "fina", "fin2", "fin3", "medi", "med2", "init"] as const

type Form = typeof joiningForms[number] | undefined
type Step = readonly [before: Form, own: Form, next: number]

const none: Step = [undefined, undefined, 0]
const alone = (next: number, before?: Form): Step => [before, "isol", next]

// By state and how a letter joins: what the letter before it becomes, its own form and the next state
const states: ReadonlyArray<ReadonlyArray<Step>> = [
  // The letter before does not join
  [none, alone(2), alone(1), alone(2), alone(1), alone(6)],
  // The letter before only joins to the one before it
  [none, alone(2), alone(1), alone(2), [undefined, "fin2", 5], alone(6)],
  // The letter before stands alone and would join
  [none, alone(2), ["init", "fina", 1], ["init", "fina", 3], ["init", "fina", 4], ["init", "fina", 6]],
  // The letter before ends a group and would join
  [none, alone(2), ["medi", "fina", 1], ["medi", "fina", 3], ["medi", "fina", 4], ["medi", "fina", 6]],
  // The letter before is an Alaph at the end of a group
  [none, alone(2), alone(1, "med2"), alone(2, "med2"), ["med2", "fin2", 5], alone(6, "med2")],
  // The letter before is an Alaph that ended a word
  [none, alone(2), alone(1, "isol"), alone(2, "isol"), ["isol", "fin2", 5], alone(6, "isol")],
  // The letter before is a Dalath or Rish
  [none, alone(2), alone(1), alone(2), [undefined, "fin3", 5], alone(6)]
]

let joining: ((code: number) => number) | undefined
const transparent = /^[\p{Mn}\p{Me}\p{Cf}]$/u

const joiningOf = (char: string): number => {
  joining ??= readCharacterRuns(joiningRuns)
  const known = joining(Str.codePointAt(0)(char).pipe(Option.getOrElse(() => 0)))
  return known === 7 ? 0 : known !== 0 ? known : transparent.test(char) ? 6 : 0
}

/** The form of each character, `undefined` for those without one. */
export const formsOf = (items: ReadonlyArray<{ readonly char: string }>): ReadonlyArray<Form> => {
  const forms: Array<Form> = []
  let previous = -1
  let state = 0
  for (let i = 0; i < items.length; i++) {
    const kind = joiningOf(items[i]!.char)
    forms.push(undefined)
    if (kind === 6) continue
    const [before, own, next] = states[state]![kind]!
    if (before !== undefined && previous >= 0) forms[previous] = before
    forms[i] = own
    previous = i
    state = next
  }
  return forms
}

// Marks that change a letter, which go right after it (UTR #53)
const modifiers = new Set("\u0654\u0655\u0658\u06dc\u06e3\u06e7\u06e8\u08ca\u08cb\u08cd\u08ce\u08cf\u08d3\u08f3")

export const reorderArabicMarks = (items: Array<Ordered>, first: number, end: number): void => {
  let start = first
  let i = start
  for (const order of [220, 230]) {
    while (i < end && items[i]!.order < order) i++
    if (i === end) break
    if (items[i]!.order > order) continue
    let j = i
    while (j < end && items[j]!.order === order && modifiers.has(items[j]!.char)) j++
    if (i === j) continue
    const moved = items.splice(i, j - i)
    items.splice(start, 0, ...moved)
    // Smaller than any Arabic mark, so that the row stays in order
    for (const item of moved) item.order = order === 220 ? 25 : 26
    start += j - i
    i = j
  }
}

export const reorderHebrewMarks = (items: Array<Ordered>, start: number, end: number): void => {
  for (let i = start + 2; i < end; i++) {
    const a = items[i - 2]!.order
    const b = items[i - 1]!.order
    const c = items[i]!.order
    // Patah or qamats, then sheva or hiriq, then meteg
    if ((a === 20 || a === 21) && (b === 22 || b === 23) && (c === 25 || c === 220)) {
      const kept = items[i - 1]!
      items[i - 1] = items[i]!
      items[i] = kept
      break
    }
  }
}
