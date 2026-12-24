/**
 * Joins Arabic letters in fonts without rules for it, when they have the forms as characters,
 * as fonts from before OpenType do. The rules follow HarfBuzz.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { arabicForms, arabicMarkPairs, arabicPairs } from "./arabicFormsData.ts"
import type { LayoutGlyph, RunOptions } from "./fontLayout.ts"

type Cmap = ReadonlyMap<number, number>
type Pairs = ReadonlyMap<number, ReadonlyMap<number, number>>

const formOrder = ["init", "medi", "fina", "isol"]
const glyphFor = (cmap: Cmap, char: string): number | undefined =>
  Str.codePointAt(0)(char).pipe(Option.map((code) => cmap.get(code)), Option.getOrUndefined)

interface Forms {
  readonly singles: ReadonlyMap<string, ReadonlyMap<number, number>>
  readonly pairs: Pairs
  readonly markPairs: Pairs
}

const readPairs = (cmap: Cmap, data: string): Pairs => {
  const pairs = new Map<number, Map<number, number>>()
  for (let i = 0; i < data.length; i += 3) {
    const first = glyphFor(cmap, data[i]!)
    const second = glyphFor(cmap, data[i + 1]!)
    const both = glyphFor(cmap, data[i + 2]!)
    if (first === undefined || second === undefined || both === undefined) continue
    const own = pairs.get(first) ?? new Map<number, number>()
    if (!own.has(second)) own.set(second, both)
    pairs.set(first, own)
  }
  return pairs
}

const formsByFont = new WeakMap<Cmap, Forms>()

const readForms = (cmap: Cmap): Forms => {
  const known = formsByFont.get(cmap)
  if (known !== undefined) return known
  const singles = new Map<string, Map<number, number>>()
  for (let i = 0; i < arabicForms.length; i += 5) {
    const letter = glyphFor(cmap, arabicForms[i]!)
    if (letter === undefined) continue
    Arr.forEach(formOrder, (form, k) => {
      const shown = glyphFor(cmap, arabicForms[i + 1 + k]!)
      if (arabicForms[i + 1 + k] === "-" || shown === undefined || shown === letter) return
      singles.set(form, (singles.get(form) ?? new Map<number, number>()).set(letter, shown))
    })
  }
  const forms = { singles, pairs: readPairs(cmap, arabicPairs), markPairs: readPairs(cmap, arabicMarkPairs) }
  formsByFont.set(cmap, forms)
  return forms
}

export const useArabicForms = (cmap: Cmap, glyphs: Array<LayoutGlyph>, run: RunOptions): void => {
  const { markPairs, pairs, singles } = readForms(cmap)
  for (const glyph of glyphs) {
    glyph.id = glyph.form === undefined ? glyph.id : singles.get(glyph.form)?.get(glyph.id) ?? glyph.id
  }
  if (Arr.some(run.stages, (stage) => stage.features.get("rlig")?.value === 0)) return
  let ligature = 0
  for (let at = 0; at < glyphs.length; at++) {
    const first = glyphs[at]!
    const own = first.mark ? undefined : pairs.get(first.id)
    if (own === undefined) continue
    let next = at + 1
    while (next < glyphs.length && glyphs[next]!.mark) next++
    const second = glyphs[next]
    const both = second === undefined ? undefined : own.get(second.id)
    if (second === undefined || both === undefined) continue
    ligature--
    // Marks keep the part of the ligature they sit on
    for (let i = at + 1; i < glyphs.length && (i <= next || glyphs[i]!.mark); i++) {
      glyphs[i]!.ligature = ligature
      glyphs[i]!.component = i < next ? 1 : 2
    }
    first.id = both
    first.text += second.text
    first.ligature = ligature
    first.components = 2
    glyphs.splice(next, 1)
  }
  for (let at = 0; at + 1 < glyphs.length; at++) {
    const both = markPairs.get(glyphs[at]!.id)?.get(glyphs[at + 1]!.id)
    if (both === undefined) continue
    glyphs[at]!.id = both
    glyphs[at]!.text += glyphs[at + 1]!.text
    glyphs.splice(at + 1, 1)
  }
}
