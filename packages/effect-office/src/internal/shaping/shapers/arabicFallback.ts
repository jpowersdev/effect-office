/**
 * Joins Arabic letters in fonts without rules for it, when they have the forms as characters,
 * or as glyphs in the order that old fonts for Windows have them.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Str from "effect/String"
import { arabicForms, arabicMarkPairs, arabicPairs } from "../../arabicFormsData.ts"
import { applyLookup } from "../applyLookup.ts"
import type { GlyphBuffer } from "../buffer.ts"
import type { ShapingFont } from "../font.ts"
import { makeLookup } from "../layoutTable.ts"
import { type Lookup, LookupContext, lookupFlags } from "../lookupContext.ts"
import { LookupIndex } from "../lookupIndex.ts"
import { codeOf } from "../numbers.ts"
import { perPlan, type ShapePlan } from "../shaper.ts"
import { readSubstitution } from "../substitution.ts"

// Three forms and the ligature of all
const triples = "\ufedf\ufee4\ufea4\ufd88\ufedf\ufee0\ufeea\uf201\ufedf\ufee4\ufea0\uf211"

/** Glyphs to replace, and what with. */
type Rules = ReadonlyArray<readonly [glyphs: ReadonlyArray<number>, whole: number]>

const formOrder = ["init", "medi", "fina", "isol"]

// Glyphs of the fonts for Windows
const windowsSignature: ReadonlyArray<readonly [code: number, glyph: number]> = [
  [0x627, 199],
  [0x644, 225],
  [0x649, 236],
  [0x64a, 237],
  [0x652, 250]
]
const singles = (pairs: ReadonlyArray<readonly [from: number, to: number]>): Rules =>
  Arr.map(pairs, ([from, to]) => [[from], to] as const)
const windowsInitials = singles([
  [198, 162],
  [200, 4],
  [201, 5],
  [202, 5],
  [203, 6],
  [204, 7],
  [205, 9],
  [206, 11],
  [211, 13],
  [212, 14],
  [213, 15],
  [214, 26],
  [218, 27],
  [219, 30],
  [221, 128],
  [222, 131],
  [223, 140],
  [225, 141],
  [227, 142],
  [228, 143],
  [229, 144],
  [236, 154],
  [237, 154]
])
const windowsMedials = singles([
  [165, 170],
  [178, 179],
  [180, 185],
  [198, 162],
  [200, 4],
  [201, 5],
  [202, 5],
  [203, 6],
  [204, 7],
  [205, 9],
  [206, 11],
  [211, 13],
  [212, 14],
  [213, 15],
  [214, 26],
  [218, 28],
  [219, 31],
  [221, 129],
  [222, 138],
  [223, 140],
  [225, 141],
  [227, 142],
  [228, 143],
  [229, 149],
  [236, 154],
  [237, 154],
  [252, 255]
])
const windowsFinals = singles([
  [165, 170],
  [178, 179],
  [180, 185],
  [194, 2],
  [195, 1],
  [197, 3],
  [198, 181],
  [199, 0],
  [201, 159],
  [204, 8],
  [205, 10],
  [206, 12],
  [218, 29],
  [219, 127],
  [229, 152],
  [236, 160],
  [237, 156],
  [252, 255]
])
const windowsLamAlefs: Rules = [[[225, 199], 165], [[225, 195], 178], [[225, 194], 180], [[225, 197], 252]]
const windowsShaddas: Rules = [[[248, 243], 172], [[248, 245], 173], [[248, 246], 175]]

const bytesOf = (values: ReadonlyArray<number>): Uint8Array =>
  Uint8Array.from(Arr.flatMap(values, (value) => [value >> 8, value & 0xff]))

const byGlyph = (a: readonly [number, ...ReadonlyArray<unknown>], b: readonly [number, ...ReadonlyArray<unknown>]) =>
  a[0] - b[0]

const singleTable = (rules: Rules): Uint8Array => {
  const pairs = Arr.map(rules, ([glyphs, to]) => [glyphs[0]!, to] as const).sort(byGlyph)
  const count = pairs.length
  return bytesOf([
    2,
    6 + count * 2,
    count,
    ...Arr.map(pairs, ([, to]) => to),
    1,
    count,
    ...Arr.map(pairs, ([from]) => from)
  ])
}

const ligatureTable = (rules: Rules): Uint8Array => {
  const groups = new Map<number, Array<ReadonlyArray<number>>>()
  for (const [[first = 0, ...rest], whole] of rules) {
    const own = groups.get(first) ?? []
    own.push([whole, rest.length + 1, ...rest])
    groups.set(first, own)
  }
  const sets = [...groups].sort(byGlyph)
  const values = [1, 6 + sets.length * 2, sets.length]
  const body = [1, sets.length, ...Arr.map(sets, ([first]) => first)]
  const start = 6 + sets.length * 2
  for (const [, ligatures] of sets) {
    values.push(start + body.length * 2)
    let offset = 2 + ligatures.length * 2
    body.push(ligatures.length)
    for (const ligature of ligatures) {
      body.push(offset)
      offset += ligature.length * 2
    }
    for (const ligature of ligatures) body.push(...ligature)
  }
  return bytesOf([...values, ...body])
}

const single = 1
const ligature = 4

const lookupOf = (rules: Rules, type: number, props: number): Lookup | undefined => {
  if (rules.length === 0) return undefined
  const read = readSubstitution(type === single ? singleTable(rules) : ligatureTable(rules), 0, type)
  return read === undefined ? undefined : makeLookup(props, false, [read])
}

interface Fallback {
  readonly mask: number
  readonly lookup: Lookup
}

const createFallbacks = (plan: ShapePlan, font: ShapingFont): ReadonlyArray<Fallback> => {
  const fallbacks: Array<Fallback> = []
  const add = (tag: string, rules: () => Rules, type: number, props: number): void => {
    const mask = plan.map.onMask(tag)
    const lookup = mask === 0 ? undefined : lookupOf(rules(), type, props)
    if (lookup !== undefined) fallbacks.push({ mask, lookup })
  }
  const glyphOf = (char: string): number => {
    const glyph = char === "-" ? 0 : font.glyph(codeOf(char))
    return glyph > 0xffff ? 0 : glyph
  }
  /** Reads rules of `size` characters, the last of which stands for the others. */
  const read = (data: string, size: number) => (): Rules => {
    const rules: Array<readonly [ReadonlyArray<number>, number]> = []
    for (let i = 0; i < data.length; i += size) {
      const glyphs = Array.from(Str.slice(i, i + size)(data), glyphOf)
      const whole = glyphs.pop()!
      if (whole !== 0 && !glyphs.includes(0)) rules.push([glyphs, whole])
    }
    return rules
  }
  const formsOf = (form: number) => (): Rules => {
    const rules: Array<readonly [ReadonlyArray<number>, number]> = []
    for (let i = 0; i < arabicForms.length; i += 5) {
      const from = glyphOf(arabicForms[i]!)
      const to = glyphOf(arabicForms[i + 1 + form]!)
      if (from !== 0 && to !== 0 && from !== to) rules.push([[from], to])
    }
    return rules
  }
  for (let form = 0; form < formOrder.length; form++) {
    add(formOrder[form]!, formsOf(form), single, lookupFlags.ignoreMarks)
  }
  add("rlig", read(triples, 4), ligature, lookupFlags.ignoreMarks)
  add("rlig", read(arabicPairs, 3), ligature, lookupFlags.ignoreMarks)
  add("rlig", read(arabicMarkPairs, 3), ligature, 0)
  if (fallbacks.length > 0 || !Arr.every(windowsSignature, ([code, glyph]) => font.glyph(code) === glyph)) {
    return fallbacks
  }

  add("rlig", () => windowsLamAlefs, ligature, lookupFlags.ignoreMarks)
  add("init", () => windowsInitials, single, lookupFlags.ignoreMarks)
  add("medi", () => windowsMedials, single, lookupFlags.ignoreMarks)
  add("fina", () => windowsFinals, single, lookupFlags.ignoreMarks)
  add("rlig", () => windowsShaddas, ligature, 0)
  return fallbacks
}

const fallbacksOf = perPlan((plan, font) => {
  const fallbacks = createFallbacks(plan, font)
  return {
    masks: Arr.map(fallbacks, ({ mask }) => mask),
    index: new LookupIndex(Arr.map(fallbacks, ({ lookup }) => lookup), font.face.glyphCount)
  }
})

export const fallbackForms = (plan: ShapePlan, font: ShapingFont, buffer: GlyphBuffer): boolean => {
  const { index, masks } = fallbacksOf(plan, font)
  if (masks.length === 0) return true
  const context = new LookupContext({
    buffer,
    definitions: font.definitions,
    scale: font.scale,
    positioning: false,
    featureStarts: plan.map.starts,
    lookupAt: () => undefined,
    index
  })
  index.changed = true
  for (let i = 0; i < masks.length; i++) {
    context.mask = masks[i]!
    applyLookup(context, i)
  }
  return true
}
