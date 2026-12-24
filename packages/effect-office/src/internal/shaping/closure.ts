/**
 * Finds what a font needs to show some characters: the other characters that shaping may put in
 * their place, and the glyphs that the glyphs of them can turn into.
 *
 * @internal
 */
import { morphResults } from "./aat.ts"
import { category } from "./buffer.ts"
import { categoryOf, mirrorOf, putTogether, takeApart, verticalOf } from "./characters.ts"
import type { Face } from "./font.ts"

/** Characters that stand for Hebrew and Arabic letters and points together, for fonts without rules for them. */
const presentation: ReadonlyArray<readonly [first: number, last: number]> = [[0xfb1d, 0xfdff], [0xfe70, 0xfefc]]

const dottedCircle = 0x25cc
const tatweel = 0x640

/** The characters that a text of `characters` may be shown with, and `characters` themselves. */
export const charactersFor = (face: Face, characters: Iterable<number>): ReadonlySet<number> => {
  const found = new Set<number>()
  const add = (code: number): void => {
    if (found.has(code)) return
    found.add(code)
    for (const part of takeApart(code) ?? []) if (part !== undefined) add(part)
    add(mirrorOf(code))
    const upright = verticalOf(code)
    if (upright !== undefined) add(upright)
  }
  let last: number | undefined
  for (const code of characters) {
    add(code)
    const whole = last === undefined ? undefined : putTogether(last, code)
    if (whole !== undefined) add(whole)
    last = whole ?? code
    const own = categoryOf(code)
    if (own === category.nonSpacingMark || own === category.spacingMark) add(dottedCircle)
    // Spaces that fonts lack are made as wide as other characters
    if (own === category.spaceSeparator) for (const other of [0x20, 0x2c, 0x2e, 0x30]) add(other)
    // A line that ends at a soft hyphen shows one
    if (code === 0x2011 || code === 0xad) for (const other of [0x2010, 0x2d]) add(other)
  }
  for (const [first, last] of presentation) {
    for (let code = first; code <= last; code++) {
      if (face.characters.glyph(code) === 0) continue
      const parts = Array.from(String.fromCharCode(code).normalize("NFKD"), (char) => char.charCodeAt(0))
      if (parts.every((part) => part === 0x20 || part === tatweel || found.has(part))) found.add(code)
    }
  }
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
    if (morphed === undefined) for (let glyph = 0; glyph < glyphCount; glyph++) found.add(glyph)
    else add(morphed)
    for (let index = 0; index < (gsub?.lookupCount ?? 0) && steps < maxSteps; index++) {
      const lookup = gsub!.lookup(index)
      if (lookup === undefined) continue
      for (const glyph of [...found]) {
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
