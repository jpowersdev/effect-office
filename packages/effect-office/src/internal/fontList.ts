/**
 * Text in a list of fonts: which of them each letter comes from, as browsers choose with
 * `font-family`. Letters stay whole with their marks, and so do emoji of several characters.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import { pipe } from "effect/Function"
import * as Option from "effect/Option"
import * as Str from "effect/String"

/** What a font can show of a text. */
export interface Coverage {
  /** Whether the font has all characters of a text. */
  readonly has: (text: string) => boolean
  /** Whether the font shows a text in colors of its own. */
  readonly isColored: (text: string) => boolean
}

export interface FontRun<A> {
  readonly font: A
  readonly text: string
}

let segmenter: Intl.Segmenter | undefined

const letterWithMarks = /\P{M}[\p{M}\u200c\u200d]*|\p{M}+/gsu

/** The letters of a text as people see them, each with its marks. */
const lettersOf = (text: string): ReadonlyArray<string> => {
  if (typeof Intl === "undefined" || Intl.Segmenter === undefined) {
    return Arr.map(Arr.fromIterable(Str.matchAll(letterWithMarks)(text)), ([letter]) => letter)
  }
  // Where letters end does not depend on the language
  segmenter ??= new Intl.Segmenter("en", { granularity: "grapheme" })
  return Arr.map(Arr.fromIterable(segmenter.segment(text)), ({ segment }) => segment)
}

/** Text that shows nothing, and so can be in any font. */
const unseen = /^[\n\r\p{Default_Ignorable_Code_Point}]+$/u
const emojiSelector = /\ufe0f/
const textSelector = /\ufe0e/
const shownAsEmoji = /\p{Emoji_Presentation}/u

/** Whether a letter asks to be an emoji in color or a plain sign, if it asks for one of them. */
const asksForColor = (letter: string): boolean | undefined =>
  textSelector.test(letter) ? false : emojiSelector.test(letter) || shownAsEmoji.test(letter) ? true : undefined

/** The font of a list to show a letter in: the first that has it, or the first of all when none does. */
const fontFor = <A extends Coverage>(fonts: Arr.NonEmptyReadonlyArray<A>, letter: string): A => {
  const able = Arr.filter(fonts, (font) => font.has(letter))
  const color = asksForColor(letter)
  return pipe(
    color === undefined ? Option.none() : Arr.findFirst(able, (font) => font.isColored(letter) === color),
    Option.orElse(() => Arr.head(able)),
    // A mark that no font has beside its letter does not take the letter along
    Option.orElse(() => Arr.findFirst(fonts, (font) => font.has(Array.from(letter)[0]!))),
    Option.getOrElse(() => fonts[0])
  )
}

/** Divides text into runs, each in the font of a list that its letters come from. */
export const divideByFont = <A extends Coverage>(
  fonts: Arr.NonEmptyReadonlyArray<A>,
  text: string
): ReadonlyArray<FontRun<A>> => {
  if (fonts.length === 1) return [{ font: fonts[0], text }]
  const known = new Map<string, A>()
  const runs: Array<{ font: A; text: string }> = []
  // What shows nothing goes with the letter before it, or after it at the start
  let waiting = ""
  for (const letter of lettersOf(text)) {
    const last = runs[runs.length - 1]
    if (unseen.test(letter)) {
      if (last === undefined) waiting += letter
      else last.text += letter
      continue
    }
    const font = known.get(letter) ?? fontFor(fonts, letter)
    known.set(letter, font)
    if (last?.font === font) last.text += letter
    else runs.push({ font, text: waiting + letter })
    waiting = ""
  }
  return waiting === "" ? runs : [{ font: fonts[0], text: waiting }]
}
