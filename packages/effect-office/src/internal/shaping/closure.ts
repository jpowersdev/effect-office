/**
 * Finds what a font needs to show some characters: the other characters that shaping may put in
 * their place, and the glyphs that the glyphs of them can turn into.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Str from "effect/String"
import { morphResults } from "./aat.ts"
import { category, isMarkCategory } from "./buffer.ts"
import { categoryOf, mirrorOf, putTogether, takeApart, verticalOf } from "./characters.ts"
import type { Face } from "./font.ts"
import { codeOf, isWithin } from "./numbers.ts"

type Ranges = ReadonlyArray<readonly [first: number, last: number]>

/** Characters that stand for Hebrew and Arabic letters and points together, for fonts without rules for them. */
const presentation: Ranges = [[0xfb1d, 0xfdff], [0xfe70, 0xfefc]]
/** Where fonts from before OpenType keep the shapes of Thai letters and marks. */
const thaiShapes: Ranges = [[0xf700, 0xf71a], [0xf884, 0xf89e]]
/** Where the characters are that stand for a letter and its marks. */
const composed: Ranges = [[0xc0, 0x33ff], [0xfb1d, 0xfb4f], [0x11000, 0x11fff], [0x16100, 0x16fff]]

const dottedCircle = 0x25cc
const tatweel = 0x640

const isMark = (code: number): boolean => isMarkCategory(categoryOf(code))

const lettersOf = (code: number): ReadonlyArray<number> => {
  const parts = takeApart(code)
  if (parts === undefined) return [code]
  return Arr.flatMap(parts, (part) => part === undefined ? [] : lettersOf(part))
}

let wholes: ReadonlyArray<readonly [code: number, letters: ReadonlyArray<number>]> | undefined
const wholeCharacters = (): ReadonlyArray<readonly [code: number, letters: ReadonlyArray<number>]> => {
  if (wholes !== undefined) return wholes
  const found: Array<readonly [number, ReadonlyArray<number>]> = []
  for (const [first, last] of composed) {
    for (let code = first; code <= last; code++) {
      const letters = lettersOf(code)
      if (letters.length > 1) found.push([code, letters])
    }
  }
  return wholes = found
}

/** The characters that a text of `characters` may be shown with, and `characters` themselves. */
export const charactersFor = (face: Face, characters: Iterable<number>): ReadonlySet<number> => {
  const found = new Set<number>()
  // Marks that the text has apart from the letters they go on
  const loose = new Set<number>()
  const add = (code: number): void => {
    if (found.has(code)) return
    found.add(code)
    for (const part of takeApart(code) ?? []) if (part !== undefined) add(part)
    add(mirrorOf(code))
    const upright = verticalOf(code)
    if (upright !== undefined) add(upright)
  }
  const addRanges = (ranges: Ranges, belongs: (code: number) => boolean): void => {
    for (const [first, last] of ranges) {
      for (let code = first; code <= last; code++) {
        if (face.characters.glyph(code) !== 0 && belongs(code)) found.add(code)
      }
    }
  }
  let last: number | undefined
  for (const code of characters) {
    add(code)
    const whole = last === undefined ? undefined : putTogether(last, code)
    if (whole !== undefined) add(whole)
    last = whole ?? code
    if (isMark(code)) { for (const letter of lettersOf(code)) loose.add(letter) }
    if (code === 0x200c || code === 0x200d || isMark(code)) add(dottedCircle)
    // Spaces that fonts lack are made as wide as other characters
    if (categoryOf(code) === category.spaceSeparator) { for (const other of [0x20, 0x2c, 0x2e, 0x30]) add(other) }
    // A line that ends at a soft hyphen shows one
    if (code === 0x2011 || code === 0xad) { for (const other of [0x2010, 0x2d]) add(other) }
    // Vowels that go on two sides of a letter
    if (code === 0xe33) { for (const other of [0xe4d, 0xe32]) add(other) }
    if (code === 0xeb3) { for (const other of [0xecd, 0xeb2]) add(other) }
    if (isWithin(code, 0x17be, 0x17c5)) add(0x17c1)
    if (isWithin(code, 0xe00, 0xe7f) && !found.has(thaiShapes[0]![0])) addRanges(thaiShapes, () => true)
  }
  if (loose.size > 0) {
    for (const [code, letters] of wholeCharacters()) {
      if (Arr.some(letters, (letter) => loose.has(letter)) && Arr.every(letters, (letter) => found.has(letter))) {
        found.add(code)
      }
    }
  }
  addRanges(presentation, (code) => {
    const parts = Array.from(Str.normalize("NFKD")(String.fromCharCode(code)), codeOf)
    return Arr.every(parts, (part) => part === 0x20 || part === tatweel || found.has(part))
  })
  return found
}

const maxSteps = 5_000_000

/** The glyphs that some glyphs can turn into with any feature, and those glyphs themselves. */
export const glyphsFor = (face: Face, glyphs: Iterable<number>): ReadonlySet<number> => {
  const found = new Set(glyphs)
  const has = (glyph: number): boolean => found.has(glyph)
  const { glyphCount, gsub } = face
  const add = (results: ReadonlyArray<number>): void => {
    for (const glyph of results) if (glyph < glyphCount) found.add(glyph)
  }
  let steps = 0
  // Rules feed each other, so this goes around until nothing new turns up
  for (let size = -1; size !== found.size && steps < maxSteps;) {
    size = found.size
    const morphed = morphResults(face, [...found])
    if (morphed === undefined) { for (let glyph = 0; glyph < glyphCount; glyph++) found.add(glyph) }
    else add(morphed)
    for (let index = 0; index < (gsub?.lookupCount ?? 0) && steps < maxSteps; index++) {
      const lookup = gsub!.lookup(index)
      if (lookup === undefined) continue
      for (const glyph of Arr.fromIterable(found)) {
        steps++
        if (!lookup.digest.has(glyph)) continue
        for (const { index: place, subtable } of lookup.startsAt(glyph)) {
          const results = subtable.results?.(glyph, place, has) ?? []
          steps += results.length
          add(results)
        }
      }
    }
  }
  return found
}
