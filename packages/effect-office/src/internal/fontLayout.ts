/**
 * OpenType layout: applies the substitutions (`GSUB`) and positioning (`GPOS`) of a font to
 * a run of glyphs, or the kerning of its older `kern` table. The rules follow HarfBuzz, which
 * the tests compare against.
 *
 * Reads outside a table answer 0 and all work is counted, so a damaged or hostile font lays
 * text out wrongly at worst.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"

export interface TableRecord {
  readonly offset: number
  readonly length: number
}

/** A glyph on its way through layout. Lengths are in font units. */
export interface LayoutGlyph {
  id: number
  /** The characters the glyph stands for. */
  text: string
  /** Whether the glyph's character is a combining mark. */
  mark: boolean
  /** The canonical combining class of a mark, or `undefined` for other characters. */
  readonly combining: number | undefined
  /** 1 for a zero-width non-joiner, 2 for a joiner, which never show, and 0 for other glyphs. */
  joiner: 0 | 1 | 2
  /** The feature that gives the letter its form in connected writing. */
  readonly form: string | undefined
  /** Whether the glyph shows the mirror image of its character, in text from right to left. */
  readonly turned: boolean
  /** The class the font gives the glyph, found when first asked for. */
  glyphClass: number
  /** The ligature a glyph came from or a mark sits on, 0 for none. */
  ligature: number
  /** The part of the ligature a mark sits on, from 1. */
  component: number
  /** How many parts a ligature has. */
  components: number
  /** Whether a substitution made several glyphs of one, and this is not the first of them. */
  later: boolean
  xAdvance: number
  xOffset: number
  yOffset: number
  /** The glyph a mark sits on. */
  attachedTo: LayoutGlyph | undefined
  /** The glyph whose height on the line this one follows, as in connected writing. */
  follows: LayoutGlyph | undefined
}

export const makeGlyph = (
  id: number,
  text: string,
  mark: boolean,
  combining: number | undefined,
  joiner: 0 | 1 | 2 = 0,
  form?: string,
  turned = false
): LayoutGlyph => ({
  id,
  text,
  mark,
  combining,
  joiner,
  form,
  turned,
  glyphClass: -1,
  ligature: 0,
  component: 0,
  components: 0,
  later: false,
  xAdvance: 0,
  xOffset: 0,
  yOffset: 0,
  attachedTo: undefined,
  follows: undefined
})

export interface FeatureUse {
  /** 0 turns a feature off, 1 on, and more picks an alternate. */
  readonly value: number
  /** Limits the feature to glyphs of its form, or to those that are not mirrored. */
  readonly only?: "form" | "unturned" | undefined
  /** Whether a zero-width joiner keeps the feature from applying across it. */
  readonly stopsAtJoiner?: boolean | undefined
}

/** Features that apply together, by tag. */
export interface Stage {
  /** Tells stages with different features apart. */
  readonly key: string
  readonly features: ReadonlyMap<string, FeatureUse>
}

export interface Layout {
  /** The features the font has in any script. */
  readonly features: ReadonlyArray<string>
  readonly substitute: (glyphs: Array<LayoutGlyph>, run: RunOptions) => void
  /** Adjusts the glyphs' offsets and advances, which start as the font's own. */
  readonly position: (glyphs: Array<LayoutGlyph>, run: RunOptions) => void
  /** Whether the font can say where the marks of a run go. */
  readonly placesMarks: (run: RunOptions) => boolean
  /** Whether the font has forms for connected letters in the run's script. */
  readonly hasForms: (run: RunOptions) => boolean
  /** Whether positioning has a feature for the run's script. */
  readonly positions: (run: RunOptions, tag: string) => boolean
  /** Every glyph that substitutions can make of these glyphs. */
  readonly closure: (glyphs: Iterable<number>) => ReadonlySet<number>
}

export interface RunOptions {
  /** OpenType script tags, the preferred first. */
  readonly scripts: ReadonlyArray<string>
  /** An OpenType language tag. */
  readonly language: string | undefined
  /** Substitutions apply stage by stage. */
  readonly stages: ReadonlyArray<Stage>
  readonly positioning: Stage
  readonly rightToLeft: boolean
  /** Positions glyphs only with rules made for this script. */
  readonly needsScript?: string | undefined
}

const makeReader = (bytes: Uint8Array, table: TableRecord) => {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const end = Math.min(bytes.length, table.offset + table.length)
  const inside = (at: number, size: number) => at >= table.offset && at + size <= end
  return {
    u16: (at: number): number => inside(at, 2) ? view.getUint16(at) : 0,
    i16: (at: number): number => inside(at, 2) ? view.getInt16(at) : 0,
    u32: (at: number): number => inside(at, 4) ? view.getUint32(at) : 0,
    tag: (at: number): string =>
      inside(at, 4) ? String.fromCharCode(bytes[at]!, bytes[at + 1]!, bytes[at + 2]!, bytes[at + 3]!) : ""
  }
}

type Reader = ReturnType<typeof makeReader>

const bitCount = (n: number): number => {
  let count = 0
  for (let bits = n; bits !== 0; bits &= bits - 1) count++
  return count
}

/** The coverage index of a glyph, or -1 when the coverage table does not list it. */
const coverageIndex = (r: Reader, at: number, glyph: number): number => {
  const format = r.u16(at)
  let low = 0
  let high = r.u16(at + 2) - 1
  if (format === 1) {
    while (low <= high) {
      const mid = (low + high) >> 1
      const value = r.u16(at + 4 + mid * 2)
      if (value === glyph) return mid
      if (value < glyph) low = mid + 1
      else high = mid - 1
    }
  } else if (format === 2) {
    while (low <= high) {
      const mid = (low + high) >> 1
      const record = at + 4 + mid * 6
      const start = r.u16(record)
      if (glyph < start) high = mid - 1
      else if (glyph > r.u16(record + 2)) low = mid + 1
      else return r.u16(record + 4) + glyph - start
    }
  }
  return -1
}

/** Calls `visit` with each glyph a coverage table lists, in order. Stops when it answers false. */
const eachCovered = (r: Reader, at: number, visit: (glyph: number, index: number) => boolean): void => {
  const format = r.u16(at)
  const count = r.u16(at + 2)
  if (format === 1) {
    for (let i = 0; i < count; i++) if (!visit(r.u16(at + 4 + i * 2), i)) return
  } else if (format === 2) {
    let from = 0
    for (let i = 0; i < count; i++) {
      const record = at + 4 + i * 6
      const start = r.u16(record)
      const end = r.u16(record + 2)
      const first = r.u16(record + 4)
      // Ranges go up; damaged ones would be work without a glyph to show for it
      if (start < from) return
      if (end < start) return
      from = end + 1
      for (let glyph = start; glyph <= end; glyph++) if (!visit(glyph, first + glyph - start)) return
    }
  }
}

const classOf = (r: Reader, at: number, glyph: number): number => {
  const format = r.u16(at)
  if (format === 1) {
    const start = r.u16(at + 2)
    return glyph >= start && glyph - start < r.u16(at + 4) ? r.u16(at + 6 + (glyph - start) * 2) : 0
  }
  if (format === 2) {
    let low = 0
    let high = r.u16(at + 2) - 1
    while (low <= high) {
      const mid = (low + high) >> 1
      const record = at + 4 + mid * 6
      if (glyph < r.u16(record)) high = mid - 1
      else if (glyph > r.u16(record + 2)) low = mid + 1
      else return r.u16(record + 4)
    }
  }
  return 0
}

const baseClass = 1
const ligatureClass = 2
const markClass = 3

interface Definitions {
  readonly classOf: (glyph: LayoutGlyph) => number
  readonly markAttachClass: (glyph: number) => number
  readonly inMarkSet: (set: number, glyph: number) => boolean
  readonly hasClasses: boolean
}

const readDefinitions = (bytes: Uint8Array, table: TableRecord | undefined): Definitions => {
  const r = table === undefined ? undefined : makeReader(bytes, table)
  const at = table?.offset ?? 0
  const classes = r === undefined ? 0 : r.u16(at + 4)
  const attach = r === undefined ? 0 : r.u16(at + 10)
  const sets = r === undefined || r.u32(at) < 0x00010002 ? 0 : r.u16(at + 12)
  return {
    hasClasses: classes !== 0,
    classOf: (glyph) => {
      if (glyph.glyphClass < 0) {
        const own = r !== undefined && classes !== 0 ? classOf(r, at + classes, glyph.id) : undefined
        // Some versions of Times New Roman call the straight quote a mark, which would take its width
        glyph.glyphClass = own !== undefined
          ? own === markClass && glyph.text.length === 1 && glyph.text < "\u0080" ? baseClass : own
          : glyph.mark
          ? markClass
          : baseClass
      }
      return glyph.glyphClass
    },
    markAttachClass: (glyph) => r === undefined || attach === 0 ? 0 : classOf(r, at + attach, glyph),
    inMarkSet: (set, glyph) => {
      if (r === undefined || sets === 0 || set >= r.u16(at + sets + 2)) return false
      return coverageIndex(r, at + sets + r.u32(at + sets + 4 + set * 4), glyph) >= 0
    }
  }
}

interface Lookup {
  readonly type: number
  readonly flags: number
  readonly markSet: number
  readonly subtables: ReadonlyArray<number>
  /** Whether a glyph can start a match. */
  readonly mayStart: (glyph: number) => boolean
}

/** A lookup with the features that use it. */
interface PlannedLookup {
  readonly index: number
  readonly value: number
  /** Limits the lookup to glyphs of a form, or to those that are `"unturned"`. */
  readonly only: string | undefined
  readonly stopsAtJoiner: boolean
}

const allows = ({ only }: PlannedLookup, glyph: LayoutGlyph): boolean =>
  only === undefined || (only === "unturned" ? !glyph.turned : glyph.form === only)

const maxWork = 200_000
// Many times what the largest fonts have
const maxLookups = 8192
const maxSubtables = 200_000
const maxDepth = 16
const maxContext = 64

/** Reads the parts that `GSUB` and `GPOS` share. */
const readTable = (bytes: Uint8Array, table: TableRecord, extension: number) => {
  const r = makeReader(bytes, table)
  const at = table.offset
  const scriptList = at + r.u16(at + 4)
  const featureList = at + r.u16(at + 6)
  const lookupList = at + r.u16(at + 8)
  const featureCount = r.u16(featureList)
  const lookupCount = Math.min(r.u16(lookupList), maxLookups)

  const lookups = new Map<number, Lookup | undefined>()
  // Marking what lookups cover makes most of them free; a font that covers absurdly much is not marked
  let marking = 4_000_000
  let subtablesLeft = maxSubtables
  const readLookup = (index: number): Lookup | undefined => {
    if (index >= lookupCount) return undefined
    const lookup = lookupList + r.u16(lookupList + 2 + index * 2)
    let type = r.u16(lookup)
    const flags = r.u16(lookup + 2)
    const count = Math.min(r.u16(lookup + 4), subtablesLeft)
    subtablesLeft -= count
    const subtables: Array<number> = []
    for (let i = 0; i < count; i++) {
      const subtable = lookup + r.u16(lookup + 6 + i * 2)
      if (r.u16(lookup) !== extension) subtables.push(subtable)
      else {
        type = r.u16(subtable + 2)
        subtables.push(subtable + r.u32(subtable + 4))
      }
    }
    const starts = new Uint8Array(8192)
    let all = false
    const mark = (glyph: number): boolean => {
      starts[glyph >> 3]! |= 1 << (glyph & 7)
      if (--marking < 0) all = true
      return !all
    }
    // Contextual lookups keep the coverage of their third format elsewhere
    const chain = extension === 7 ? 6 : 8
    for (const subtable of subtables) {
      if (all) break
      const third = r.u16(subtable) === 3
      const coverage = third && type === chain - 1
        ? r.u16(subtable + 6)
        : third && type === chain
        ? r.u16(subtable + 6 + r.u16(subtable + 2) * 2)
        : r.u16(subtable + 2)
      eachCovered(r, subtable + coverage, mark)
    }
    return {
      type,
      flags,
      markSet: (flags & 0x10) === 0 ? 0 : r.u16(lookup + 6 + count * 2),
      subtables,
      mayStart: (glyph) => all || (starts[glyph >> 3]! & (1 << (glyph & 7))) !== 0
    }
  }
  const lookupAt = (index: number): Lookup | undefined => {
    if (!lookups.has(index)) lookups.set(index, readLookup(index))
    return lookups.get(index)
  }

  const findRecord = (list: number, tag: string): number | undefined => {
    const count = r.u16(list)
    for (let i = 0; i < count; i++) {
      if (r.tag(list + 2 + i * 6) === tag) return r.u16(list + 6 + i * 6)
    }
    return undefined
  }

  const plans = new Map<string, ReadonlyArray<PlannedLookup>>()
  /** The script of the font that a run uses. */
  const chosenScript = (run: RunOptions): string | undefined =>
    Arr.findFirst([...run.scripts, "DFLT", "dflt", "latn"], (tag) => findRecord(scriptList, tag) !== undefined).pipe(
      Option.getOrUndefined
    )
  /** The lookups that a stage of features uses in a run, in the order to apply them. */
  const plan = (run: RunOptions, stage: Stage, requiredToo: boolean): ReadonlyArray<PlannedLookup> => {
    const key = `${Arr.join(run.scripts, ",")} ${run.language ?? ""} ${requiredToo} ${stage.key}`
    const known = plans.get(key)
    if (known !== undefined) return known
    const uses = new Map<number, PlannedLookup>()
    const chosen = chosenScript(run)
    const script = chosen === undefined ? undefined : findRecord(scriptList, chosen)
    if (script !== undefined) {
      const at = scriptList + script
      const own = run.language === undefined ? undefined : findRecord(at + 2, run.language)
      const language = own ?? r.u16(at)
      if (language !== 0) {
        const system = at + language
        const use = (feature: number, { only, stopsAtJoiner = false, value }: FeatureUse, tag: string) => {
          const features = featureList + r.u16(featureList + 6 + feature * 6)
          const count = r.u16(features + 2)
          for (let i = 0; i < count; i++) {
            const lookup = r.u16(features + 4 + i * 2)
            const other = uses.get(lookup)
            uses.set(lookup, {
              index: lookup,
              value: Math.max(other?.value ?? 0, value),
              // A lookup that two features share works on the glyphs of either
              only: other !== undefined && other.only === undefined
                ? undefined
                : only === "form"
                ? tag
                : only,
              stopsAtJoiner: stopsAtJoiner || other?.stopsAtJoiner === true
            })
          }
        }
        const required = r.u16(system + 2)
        if (requiredToo && required < featureCount) use(required, { value: 1 }, "")
        const count = r.u16(system + 4)
        for (let i = 0; i < count; i++) {
          const feature = r.u16(system + 6 + i * 2)
          if (feature >= featureCount) continue
          const tag = r.tag(featureList + 2 + feature * 6)
          const wanted = stage.features.get(tag)
          if (wanted !== undefined && wanted.value > 0) use(feature, wanted, tag)
        }
      }
    }
    const out = Arr.sortWith([...uses.values()], (use) => use.index, Num.Order)
    if (plans.size < 256) plans.set(key, out)
    return out
  }

  const features = (): ReadonlyArray<string> => {
    const tags = new Set<string>()
    for (let i = 0; i < featureCount; i++) tags.add(r.tag(featureList + 2 + i * 6))
    return [...tags]
  }

  /** Whether the run's script and language have a feature. */
  const has = (run: RunOptions, tag: string): boolean =>
    plan(run, { key: `has ${tag}`, features: new Map([[tag, { value: 1 }]]) }, false).length > 0

  return { r, plan, features, has, chosenScript, lookupAt, lookupCount }
}

type LayoutTable = ReturnType<typeof readTable>

/** Matching and contextual lookups, which work the same in both tables. */
const makeMatcher = (
  table: LayoutTable,
  definitions: Definitions,
  glyphs: Array<LayoutGlyph>,
  substituting: boolean,
  planned: () => PlannedLookup,
  applyAt: (lookup: Lookup, at: number, value: number, depth: number) => number
) => {
  const { r } = table
  const ignores = (lookup: Lookup, glyph: LayoutGlyph): boolean => {
    const { flags } = lookup
    if ((flags & 0xff1e) === 0) return false
    const kind = definitions.classOf(glyph)
    if (kind === baseClass) return (flags & 2) !== 0
    if (kind === ligatureClass) return (flags & 4) !== 0
    if (kind !== markClass) return false
    if ((flags & 8) !== 0) return true
    if ((flags & 0x10) !== 0) return !definitions.inMarkSet(lookup.markSet, glyph.id)
    return (flags & 0xff00) !== 0 && definitions.markAttachClass(glyph.id) !== flags >> 8
  }

  type Match = (index: number, glyph: number) => boolean

  /**
   * The next glyph in a direction that the lookup does not ignore, or -1 when that is not one
   * that `matches`. Joiners are passed over unless they match or keep the glyphs apart.
   */
  const step = (
    lookup: Lookup,
    from: number,
    direction: 1 | -1,
    context: boolean,
    matches?: (glyph: LayoutGlyph) => boolean
  ): number => {
    for (let at = from + direction; at >= 0 && at < glyphs.length; at += direction) {
      const glyph = glyphs[at]!
      if (ignores(lookup, glyph)) continue
      const passes = glyph.joiner !== 0 &&
        (context || !substituting || (glyph.joiner === 2 && !planned().stopsAtJoiner))
      if (matches === undefined ? !passes : matches(glyph)) return at
      if (!passes) return -1
    }
    return -1
  }

  /** Where the glyphs of a match are, the first at `at`, or `undefined` when they are not there. */
  const input = (lookup: Lookup, at: number, count: number, matches: Match): Array<number> | undefined => {
    if (!Num.between(count, { minimum: 1, maximum: maxContext })) return undefined
    const positions = [at]
    const first = glyphs[at]!
    let last = at
    for (let i = 1; i < count; i++) {
      last = step(lookup, last, 1, false, (glyph) => allows(planned(), glyph) && matches(i, glyph.id))
      if (last < 0) return undefined
      const glyph = glyphs[last]!
      // Marks on different parts of a ligature do not go together
      if (first.ligature !== 0 && first.component !== 0) {
        if (first.ligature !== glyph.ligature || first.component !== glyph.component) return undefined
      } else if (
        glyph.ligature !== 0 && glyph.component !== 0 && glyph.ligature !== first.ligature
      ) return undefined
      positions.push(last)
    }
    return positions
  }

  const around = (lookup: Lookup, from: number, direction: 1 | -1, count: number, matches: Match): boolean => {
    let at = from
    for (let i = 0; i < count; i++) {
      at = step(lookup, at, direction, true, (glyph) => matches(i, glyph.id))
      if (at < 0) return false
    }
    return true
  }

  /** Applies the lookups of a contextual match; answers where to go on. */
  const applyRecords = (positions: Array<number>, count: number, records: number, depth: number): number => {
    let end = positions[positions.length - 1]! + 1
    for (let i = 0; i < count; i++) {
      const index = r.u16(records + i * 4)
      if (index >= positions.length) continue
      const at = positions[index]!
      if (at >= glyphs.length) continue
      const lookup = table.lookupAt(r.u16(records + i * 4 + 2))
      if (lookup === undefined) continue
      const before = glyphs.length
      if (depth < maxDepth && !ignores(lookup, glyphs[at]!)) applyAt(lookup, at, 1, depth + 1)
      let delta = glyphs.length - before
      if (delta === 0) continue
      end += delta
      if (end < at) {
        delta += at - end
        end = at
      }
      let next = index + 1
      if (delta > 0) {
        if (positions.length + delta > maxContext) break
        positions.splice(next, 0, ...Arr.makeBy(delta, (k) => at + k + 1))
        next += delta
      } else {
        delta = Math.max(delta, next - positions.length)
        positions.splice(next, -delta)
      }
      for (; next < positions.length; next++) positions[next]! += delta
    }
    return end
  }

  const byGlyph = (values: number): Match => (i, glyph) => glyph === r.u16(values + i * 2)
  const byClass = (values: number, classes: number): Match => (i, glyph) =>
    classOf(r, classes, glyph) === r.u16(values + i * 2)
  const byCoverage = (subtable: number, values: number): Match => (i, glyph) =>
    coverageIndex(r, subtable + r.u16(values + i * 2), glyph) >= 0

  const context = (lookup: Lookup, subtable: number, at: number, depth: number): number => {
    const format = r.u16(subtable)
    const glyph = glyphs[at]!.id
    if (format === 3) {
      const count = r.u16(subtable + 2)
      const coverages = byCoverage(subtable, subtable + 6)
      if (count === 0 || !coverages(0, glyph)) return -1
      const positions = input(lookup, at, count, coverages)
      return positions === undefined
        ? -1
        : applyRecords(positions, r.u16(subtable + 4), subtable + 6 + count * 2, depth)
    }
    const covered = coverageIndex(r, subtable + r.u16(subtable + 2), glyph)
    if (covered < 0 || (format !== 1 && format !== 2)) return -1
    const classes = subtable + r.u16(subtable + 4)
    const set = format === 1 ? covered : classOf(r, classes, glyph)
    const sets = subtable + (format === 1 ? 4 : 6)
    if (set >= r.u16(sets) || r.u16(sets + 2 + set * 2) === 0) return -1
    const rules = subtable + r.u16(sets + 2 + set * 2)
    const ruleCount = r.u16(rules)
    for (let i = 0; i < ruleCount; i++) {
      const rule = rules + r.u16(rules + 2 + i * 2)
      const count = r.u16(rule)
      // The first glyph is not listed
      const values = rule + 2
      const positions = input(lookup, at, count, format === 1 ? byGlyph(values) : byClass(values, classes))
      if (positions !== undefined) {
        return applyRecords(positions, r.u16(rule + 2), rule + 4 + (count - 1) * 2, depth)
      }
    }
    return -1
  }

  const chainContext = (lookup: Lookup, subtable: number, at: number, depth: number): number => {
    const format = r.u16(subtable)
    const glyph = glyphs[at]!.id
    if (format === 3) {
      const before = subtable + 2
      const inputs = before + 2 + r.u16(before) * 2
      const count = r.u16(inputs)
      const after = inputs + 2 + count * 2
      const records = after + 2 + r.u16(after) * 2
      const coverages = byCoverage(subtable, inputs + 2)
      if (count === 0 || !coverages(0, glyph)) return -1
      const positions = input(lookup, at, count, coverages)
      return positions === undefined ||
          !around(lookup, at, -1, r.u16(before), byCoverage(subtable, before + 2)) ||
          !around(lookup, positions[positions.length - 1]!, 1, r.u16(after), byCoverage(subtable, after + 2))
        ? -1
        : applyRecords(positions, r.u16(records), records + 2, depth)
    }
    const covered = coverageIndex(r, subtable + r.u16(subtable + 2), glyph)
    if (covered < 0 || (format !== 1 && format !== 2)) return -1
    const classes = (i: number) => subtable + r.u16(subtable + 4 + i * 2)
    const set = format === 1 ? covered : classOf(r, classes(1), glyph)
    const sets = subtable + (format === 1 ? 4 : 10)
    if (set >= r.u16(sets) || r.u16(sets + 2 + set * 2) === 0) return -1
    const rules = subtable + r.u16(sets + 2 + set * 2)
    const ruleCount = r.u16(rules)
    const match = (values: number, kind: number) => format === 1 ? byGlyph(values) : byClass(values, classes(kind))
    for (let i = 0; i < ruleCount; i++) {
      const before = rules + r.u16(rules + 2 + i * 2)
      const inputs = before + 2 + r.u16(before) * 2
      const count = r.u16(inputs)
      const after = inputs + 2 + Math.max(0, count - 1) * 2
      const records = after + 2 + r.u16(after) * 2
      const positions = input(lookup, at, count, match(inputs, 1))
      if (
        positions !== undefined && around(lookup, at, -1, r.u16(before), match(before + 2, 0)) &&
        around(lookup, positions[positions.length - 1]!, 1, r.u16(after), match(after + 2, 2))
      ) return applyRecords(positions, r.u16(records), records + 2, depth)
    }
    return -1
  }

  return { ignores, step, input, around, byCoverage, context, chainContext }
}

type ApplySubtable = (lookup: Lookup, subtable: number, at: number, value: number, depth: number) => number

/**
 * Applies lookups to a run in order. `apply` answers the glyph to go on from, or -1 when a
 * subtable does not match.
 */
const run = (
  table: LayoutTable,
  definitions: Definitions,
  glyphs: Array<LayoutGlyph>,
  substituting: boolean,
  makeApply: (matcher: ReturnType<typeof makeMatcher>) => ApplySubtable
) => {
  let work = maxWork + glyphs.length * 256
  const applyAt = (lookup: Lookup, at: number, value: number, depth: number): number => {
    if (!lookup.mayStart(glyphs[at]!.id)) return -1
    for (const subtable of lookup.subtables) {
      if (--work < 0) return -1
      const next = apply(lookup, subtable, at, value, depth)
      if (next >= 0) return next
    }
    return -1
  }
  let planned: PlannedLookup = { index: 0, value: 0, only: undefined, stopsAtJoiner: false }
  const matcher = makeMatcher(table, definitions, glyphs, substituting, () => planned, applyAt)
  const apply = makeApply(matcher)
  return (use: PlannedLookup) => {
    const lookup = table.lookupAt(use.index)
    if (lookup === undefined) return
    planned = use
    const { value } = use
    if (substituting && lookup.type === 8) {
      for (let at = glyphs.length - 1; at >= 0; at--) {
        if (allows(use, glyphs[at]!) && !matcher.ignores(lookup, glyphs[at]!)) applyAt(lookup, at, value, 0)
      }
      return
    }
    let at = 0
    while (at < glyphs.length && work > 0) {
      const glyph = glyphs[at]!
      const next = lookup.mayStart(glyph.id) && allows(use, glyph) && !matcher.ignores(lookup, glyph)
        ? applyAt(lookup, at, value, 0)
        : -1
      at = next < 0 ? at + 1 : Math.max(next, 0)
    }
  }
}

// -- Substitution -------------------------------------------------------------------

const replace = (definitions: Definitions, glyph: LayoutGlyph, id: number, kind: number): void => {
  glyph.id = id
  // What a font makes of a joiner shows
  glyph.joiner = 0
  // Without classes from the font, what a glyph was made by says what it is
  glyph.glyphClass = definitions.hasClasses ? -1 : kind
}

const maxGlyphs = 65_536

const substituter = (table: LayoutTable, definitions: Definitions, glyphs: Array<LayoutGlyph>) => {
  const { r } = table
  // A substitution can add glyphs without end; a run may grow to a few times its length
  const limit = Math.min(maxGlyphs, glyphs.length * 64 + 1024)
  let ligatures = 0
  return run(
    table,
    definitions,
    glyphs,
    true,
    (matcher) => (lookup, subtable, at, value, depth) => {
      if (lookup.type === 5) return matcher.context(lookup, subtable, at, depth)
      if (lookup.type === 6) return matcher.chainContext(lookup, subtable, at, depth)
      const glyph = glyphs[at]!
      const covered = coverageIndex(r, subtable + r.u16(subtable + 2), glyph.id)
      if (covered < 0) return -1
      const kind = definitions.classOf(glyph)
      const format = r.u16(subtable)
      switch (lookup.type) {
        case 1: {
          if (format === 1) {
            replace(definitions, glyph, (glyph.id + r.u16(subtable + 4)) & 0xffff, kind)
            return at + 1
          }
          if (format !== 2 || covered >= r.u16(subtable + 4)) return -1
          replace(definitions, glyph, r.u16(subtable + 6 + covered * 2), kind)
          return at + 1
        }
        case 2: {
          if (format !== 1 || covered >= r.u16(subtable + 4)) return -1
          const sequence = subtable + r.u16(subtable + 6 + covered * 2)
          const count = r.u16(sequence)
          if (glyphs.length + count > limit) return -1
          if (count === 0) {
            // What it stood for goes to the glyph before it
            if (at > 0) glyphs[at - 1]!.text += glyph.text
            else if (glyphs.length > 1) glyphs[1]!.text = glyph.text + glyphs[1]!.text
            glyphs.splice(at, 1)
            return at
          }
          const made = Arr.makeBy(count, (i): LayoutGlyph => {
            const next = i === 0 ? glyph : { ...glyph, text: "", later: true }
            replace(definitions, next, r.u16(sequence + 2 + i * 2), kind === ligatureClass ? baseClass : kind)
            return next
          })
          glyphs.splice(at, 1, ...made)
          return at + count
        }
        case 3: {
          if (format !== 1 || covered >= r.u16(subtable + 4)) return -1
          const set = subtable + r.u16(subtable + 6 + covered * 2)
          if (!Num.between(value, { minimum: 1, maximum: r.u16(set) })) return -1
          replace(definitions, glyph, r.u16(set + value * 2), kind)
          return at + 1
        }
        case 4: {
          if (format !== 1 || covered >= r.u16(subtable + 4)) return -1
          const set = subtable + r.u16(subtable + 6 + covered * 2)
          const count = r.u16(set)
          for (let i = 0; i < count; i++) {
            const ligature = set + r.u16(set + 2 + i * 2)
            const parts = r.u16(ligature + 2)
            if (parts === 1) {
              replace(definitions, glyph, r.u16(ligature), kind)
              return at + 1
            }
            const positions = matcher.input(lookup, at, parts, (k, id) => id === r.u16(ligature + 2 + k * 2))
            if (positions === undefined) continue
            return ligate(positions, r.u16(ligature))
          }
          return -1
        }
        case 8: {
          const before = subtable + 4
          const after = before + 2 + r.u16(before) * 2
          const values = after + 2 + r.u16(after) * 2
          if (
            format !== 1 || covered >= r.u16(values) ||
            !matcher.around(lookup, at, -1, r.u16(before), matcher.byCoverage(subtable, before + 2)) ||
            !matcher.around(lookup, at, 1, r.u16(after), matcher.byCoverage(subtable, after + 2))
          ) return -1
          replace(definitions, glyph, r.u16(values + 2 + covered * 2), kind)
          return at + 1
        }
        default:
          return -1
      }
    }
  )

  /** Joins glyphs into a ligature; marks between them remember the part they sat on. */
  function ligate(positions: ReadonlyArray<number>, id: number): number {
    const parts = Arr.map(positions, (at) => glyphs[at]!)
    const first = parts[0]!
    const isMark = (glyph: LayoutGlyph) => definitions.classOf(glyph) === markClass
    const allMarks = Arr.every(parts, isMark)
    const isLigature = !allMarks && !(isMark(first) === false && Arr.every(parts.slice(1), isMark))
    const number = isLigature ? ++ligatures : 0
    let total = 0
    for (const part of parts) total += Math.max(1, part.components)
    let lastLigature = first.ligature
    let lastComponents = Math.max(1, first.components)
    let soFar = lastComponents
    const firstAt = positions[0]!
    const removed = new Set(positions.slice(1))
    const place = (mark: LayoutGlyph) => {
      const component = mark.component === 0 ? lastComponents : mark.component
      mark.component = soFar - lastComponents + Math.min(component, lastComponents)
      mark.ligature = number
    }
    for (let i = 1; i < positions.length; i++) {
      if (isLigature) {
        for (let at = positions[i - 1]! + 1; at < positions[i]!; at++) place(glyphs[at]!)
      }
      lastLigature = parts[i]!.ligature
      lastComponents = Math.max(1, parts[i]!.components)
      soFar += lastComponents
    }
    if (isLigature && lastLigature !== 0) {
      // Marks after the last part may already sit on it
      for (let at = positions[positions.length - 1]! + 1; at < glyphs.length; at++) {
        const glyph = glyphs[at]!
        if (glyph.ligature !== lastLigature || glyph.component === 0) break
        place(glyph)
      }
    }
    if (isLigature) {
      first.ligature = number
      first.component = 0
      first.components = total
    }
    first.text = Arr.join(Arr.map(parts, (part) => part.text), "")
    replace(definitions, first, id, isLigature ? ligatureClass : definitions.classOf(first))
    const last = positions[positions.length - 1]!
    let write = firstAt + 1
    for (let at = firstAt + 1; at <= last; at++) if (!removed.has(at)) glyphs[write++] = glyphs[at]!
    glyphs.splice(write, last + 1 - write)
    return write
  }
}

// -- Positioning --------------------------------------------------------------------

const positioner = (
  table: LayoutTable,
  definitions: Definitions,
  glyphs: Array<LayoutGlyph>,
  rightToLeft: boolean
) => {
  const { r } = table
  const addValue = (glyph: LayoutGlyph, format: number, at: number): void => {
    let p = at
    if ((format & 1) !== 0) {
      glyph.xOffset += r.i16(p)
      p += 2
    }
    if ((format & 2) !== 0) {
      glyph.yOffset += r.i16(p)
      p += 2
    }
    if ((format & 4) !== 0) glyph.xAdvance += r.i16(p)
  }

  /** Puts a mark's anchor on the anchor of the glyph it goes with. */
  const attach = (
    mark: LayoutGlyph,
    marks: number,
    markIndex: number,
    base: LayoutGlyph,
    bases: number,
    baseIndex: number,
    classes: number
  ): boolean => {
    if (markIndex >= r.u16(marks)) return false
    const kind = r.u16(marks + 2 + markIndex * 4)
    if (kind >= classes || baseIndex >= r.u16(bases)) return false
    const anchor = r.u16(bases + 2 + (baseIndex * classes + kind) * 2)
    if (anchor === 0) return false
    const from = marks + r.u16(marks + 4 + markIndex * 4)
    mark.xOffset = r.i16(bases + anchor + 2) - r.i16(from + 2)
    mark.yOffset = r.i16(bases + anchor + 4) - r.i16(from + 4)
    mark.attachedTo = base
    mark.follows = undefined
    return true
  }

  /** The glyph before a mark that marks go on. */
  const baseBefore = (at: number, coverage: number): number => {
    for (let k = at - 1; k >= 0; k--) {
      if (definitions.classOf(glyphs[k]!) === markClass) continue
      const glyph = glyphs[k]!
      if (glyph.later && coverageIndex(r, coverage, glyph.id) < 0) continue
      return k
    }
    return -1
  }

  return run(
    table,
    definitions,
    glyphs,
    false,
    (matcher) => (lookup, subtable, at, _value, depth) => {
      if (lookup.type === 7) return matcher.context(lookup, subtable, at, depth)
      if (lookup.type === 8) return matcher.chainContext(lookup, subtable, at, depth)
      const glyph = glyphs[at]!
      const covered = coverageIndex(r, subtable + r.u16(subtable + 2), glyph.id)
      if (covered < 0) return -1
      const format = r.u16(subtable)
      switch (lookup.type) {
        case 1: {
          const values = r.u16(subtable + 4)
          if (format === 1) addValue(glyph, values, subtable + 6)
          else if (format === 2 && covered < r.u16(subtable + 6)) {
            addValue(glyph, values, subtable + 8 + covered * bitCount(values) * 2)
          } else return -1
          return at + 1
        }
        case 2: {
          const next = matcher.step(lookup, at, 1, false)
          if (next < 0) return -1
          const other = glyphs[next]!
          const first = r.u16(subtable + 4)
          const second = r.u16(subtable + 6)
          const size = (bitCount(first) + bitCount(second)) * 2
          const adjust = (record: number): number => {
            addValue(glyph, first, record)
            addValue(other, second, record + bitCount(first) * 2)
            return second === 0 ? next : next + 1
          }
          if (format === 1) {
            if (covered >= r.u16(subtable + 8)) return -1
            const pairs = subtable + r.u16(subtable + 10 + covered * 2)
            let low = 0
            let high = r.u16(pairs) - 1
            while (low <= high) {
              const mid = (low + high) >> 1
              const record = pairs + 2 + mid * (size + 2)
              const id = r.u16(record)
              if (id === other.id) return adjust(record + 2)
              if (id < other.id) low = mid + 1
              else high = mid - 1
            }
            return -1
          }
          if (format !== 2) return -1
          const class1 = classOf(r, subtable + r.u16(subtable + 8), glyph.id)
          const class2 = classOf(r, subtable + r.u16(subtable + 10), other.id)
          const count2 = r.u16(subtable + 14)
          if (class1 >= r.u16(subtable + 12) || class2 >= count2) return -1
          return adjust(subtable + 16 + (class1 * count2 + class2) * size)
        }
        case 3: {
          const anchorOf = (index: number, exit: number): number =>
            index < 0 || index >= r.u16(subtable + 4) ? 0 : r.u16(subtable + 6 + index * 4 + exit * 2)
          const entry = anchorOf(covered, 0)
          const before = format === 1 && entry !== 0 ? matcher.step(lookup, at, -1, false) : -1
          if (before < 0) return -1
          const previous = glyphs[before]!
          const exit = anchorOf(coverageIndex(r, subtable + r.u16(subtable + 2), previous.id), 1)
          if (exit === 0) return -1
          const leaves = r.i16(subtable + exit + 2) + previous.xOffset
          const enters = r.i16(subtable + entry + 2) + glyph.xOffset
          if (rightToLeft) {
            previous.xAdvance -= leaves
            previous.xOffset -= leaves
            glyph.xAdvance = enters
          } else {
            previous.xAdvance = leaves
            glyph.xAdvance -= enters
            glyph.xOffset -= enters
          }
          const up = r.i16(subtable + exit + 4) - r.i16(subtable + entry + 4)
          // The flag says which end of a connected word stays on the line
          if ((lookup.flags & 1) !== 0) follow(previous, glyph, -up)
          else follow(glyph, previous, up)
          return at + 1
        }
        case 4: {
          const coverage = subtable + r.u16(subtable + 4)
          const before = baseBefore(at, coverage)
          if (format !== 1 || before < 0) return -1
          const base = glyphs[before]!
          const baseIndex = coverageIndex(r, coverage, base.id)
          return baseIndex >= 0 &&
              attach(
                glyph,
                subtable + r.u16(subtable + 8),
                covered,
                base,
                subtable + r.u16(subtable + 10),
                baseIndex,
                r.u16(subtable + 6)
              )
            ? at + 1
            : -1
        }
        case 5: {
          const coverage = subtable + r.u16(subtable + 4)
          const before = baseBefore(at, coverage)
          if (format !== 1 || before < 0) return -1
          const base = glyphs[before]!
          const index = coverageIndex(r, coverage, base.id)
          const ligatures = subtable + r.u16(subtable + 10)
          if (index < 0 || index >= r.u16(ligatures)) return -1
          const parts = ligatures + r.u16(ligatures + 2 + index * 2)
          const count = r.u16(parts)
          if (count === 0) return -1
          const part = base.ligature !== 0 && base.ligature === glyph.ligature && glyph.component > 0
            ? Math.min(count, glyph.component) - 1
            : count - 1
          return attach(
              glyph,
              subtable + r.u16(subtable + 8),
              covered,
              base,
              parts,
              part,
              r.u16(subtable + 6)
            )
            ? at + 1
            : -1
        }
        case 6: {
          // Only the flags about which marks count apply when looking for the mark below
          const before = matcher.step({ ...lookup, flags: lookup.flags & ~0xe }, at, -1, false)
          if (format !== 1 || before < 0) return -1
          const base = glyphs[before]!
          if (definitions.classOf(base) !== markClass) return -1
          const together = glyph.ligature === base.ligature
            ? glyph.ligature === 0 || glyph.component === base.component
            : (glyph.ligature > 0 && glyph.component === 0) || (base.ligature > 0 && base.component === 0)
          const baseIndex = coverageIndex(r, subtable + r.u16(subtable + 4), base.id)
          return together && baseIndex >= 0 &&
              attach(
                glyph,
                subtable + r.u16(subtable + 8),
                covered,
                base,
                subtable + r.u16(subtable + 10),
                baseIndex,
                r.u16(subtable + 6)
              )
            ? at + 1
            : -1
        }
        default:
          return -1
      }
    }
  )
}

/** Keeps a glyph at a height from another. What it followed before turns around to follow it. */
const follow = (glyph: LayoutGlyph, other: LayoutGlyph, height: number): void => {
  let follower = glyph
  let up = glyph.yOffset
  let next = glyph.follows
  glyph.follows = undefined
  while (next !== undefined && next !== other) {
    const after = next.follows
    const own = next.yOffset
    next.yOffset = -up
    next.follows = follower
    follower = next
    up = own
    next = after
  }
  glyph.follows = other
  glyph.attachedTo = undefined
  glyph.yOffset = height
  if (other.follows === glyph) {
    other.follows = undefined
    other.yOffset = 0
  }
}

/** Adds the heights of the glyphs that each glyph follows or sits on. */
const settleHeights = (glyphs: ReadonlyArray<LayoutGlyph>): void => {
  const settled = new Set<LayoutGlyph>()
  for (const glyph of glyphs) {
    const chain: Array<LayoutGlyph> = []
    let next: LayoutGlyph | undefined = glyph
    while (next !== undefined && !settled.has(next)) {
      settled.add(next)
      chain.push(next)
      next = next.attachedTo ?? next.follows
    }
    let up = next?.yOffset ?? 0
    for (let i = chain.length - 1; i >= 0; i--) up = chain[i]!.yOffset += up
  }
}

/** The pairs of the older `kern` table, or `undefined` without any. */
const readLegacyKerning = (
  bytes: Uint8Array,
  table: TableRecord
): ((left: number, right: number) => number) | undefined => {
  const r = makeReader(bytes, table)
  const at = table.offset
  // Apple's own version of the table has a longer header
  const apple = r.u32(at) === 0x00010000
  if (!apple && r.u16(at) !== 0) return undefined
  const count = Math.min(apple ? r.u32(at + 4) : r.u16(at + 2), 64)
  const pairs = new Map<number, number>()
  let subtable = at + (apple ? 8 : 4)
  for (let t = 0; t < count; t++) {
    const length = apple ? r.u32(subtable) : r.u16(subtable + 2)
    const coverage = r.u16(subtable + 4)
    const header = apple ? 8 : 6
    // Horizontal pairs, not across the line, limits or variations
    const wanted = apple ? (coverage & 0xe0ff) === 0 : (coverage & 0xff07) === 1
    if (wanted) {
      const size = r.u16(subtable + header)
      const own = new Set<number>()
      for (let i = 0; i < size; i++) {
        const record = subtable + header + 8 + i * 6
        const key = r.u16(record) * 65_536 + r.u16(record + 2)
        if (own.has(key)) continue
        own.add(key)
        pairs.set(key, (pairs.get(key) ?? 0) + r.i16(record + 4))
      }
    }
    if (length < header) break
    subtable += length
  }
  return pairs.size === 0 ? undefined : (left, right) => pairs.get(left * 65_536 + right) ?? 0
}

/** Reads how a font lays out text; a font without layout tables leaves glyphs as they are. */
export const readLayout = (bytes: Uint8Array, tables: ReadonlyMap<string, TableRecord>): Layout => {
  const definitions = readDefinitions(bytes, tables.get("GDEF"))
  const read = (tag: string, extension: number) => {
    const record = tables.get(tag)
    return record === undefined || record.length < 10 ? undefined : readTable(bytes, record, extension)
  }
  const gsub = read("GSUB", 7)
  const gpos = read("GPOS", 9)
  const kern = tables.get("kern")
  const legacy = kern === undefined ? undefined : readLegacyKerning(bytes, kern)
  const kernsByPosition = new Map<string, boolean>()

  const placer = (run: RunOptions) =>
    gpos === undefined || (run.needsScript !== undefined && gpos.chosenScript(run) !== run.needsScript)
      ? undefined
      : gpos

  return {
    placesMarks: (run) => placer(run) !== undefined,
    hasForms: (run) =>
      gsub !== undefined && Arr.some(["isol", "fina", "medi", "init", "rlig"], (tag) => gsub.has(run, tag)),
    positions: (run, tag) => gpos?.has(run, tag) === true,
    features: Arr.dedupe([
      ...(gsub?.features() ?? []),
      ...(gpos?.features() ?? []),
      ...(legacy === undefined ? [] : ["kern"])
    ]),
    substitute: (glyphs, options) => {
      if (gsub === undefined) return
      let apply: ReturnType<typeof substituter> | undefined
      for (let i = 0; i < options.stages.length; i++) {
        for (const use of gsub.plan(options, options.stages[i]!, i === 0)) {
          apply ??= substituter(gsub, definitions, glyphs)
          apply(use)
        }
      }
    },
    position: (glyphs, options) => {
      const placing = placer(options)
      const plan = placing?.plan(options, options.positioning, true) ?? []
      if (placing !== undefined && plan.length > 0) {
        const apply = positioner(placing, definitions, glyphs, options.rightToLeft)
        for (const use of plan) apply(use)
      }
      if (legacy !== undefined && (options.positioning.features.get("kern")?.value ?? 0) > 0) {
        const key = `${Arr.join(options.scripts, ",")} ${options.language ?? ""}`
        const kerned = kernsByPosition.get(key) ?? (placing?.has(options, "kern") === true)
        kernsByPosition.set(key, kerned)
        if (!kerned) {
          let left: LayoutGlyph | undefined
          for (let i = 0; i < glyphs.length; i++) {
            const glyph = glyphs[options.rightToLeft ? glyphs.length - 1 - i : i]!
            if (definitions.classOf(glyph) === markClass) continue
            if (left !== undefined) left.xAdvance += legacy(left.id, glyph.id)
            left = glyph
          }
        }
      }
      settleHeights(glyphs)
      // Marks take no room of their own, and go where the glyph they sit on goes
      let x = 0
      const starts = new Map<LayoutGlyph, number>()
      const marksPlaced = placing !== undefined
      for (const glyph of glyphs) {
        if (definitions.classOf(glyph) === markClass || (glyph.mark && !marksPlaced && starts.size > 0)) {
          if (!marksPlaced && !options.rightToLeft) glyph.xOffset -= glyph.xAdvance
          glyph.xAdvance = 0
        }
        starts.set(glyph, x)
        const base = glyph.attachedTo
        if (base !== undefined) {
          const from = starts.get(base) ?? x
          // From right to left, the mark comes before the letter once the line is turned around
          glyph.xOffset += base.xOffset + (options.rightToLeft ? x - from - base.xAdvance + glyph.xAdvance : from - x)
        }
        x += glyph.xAdvance
      }
    },
    closure: (initial) => {
      const found = new Set(initial)
      if (gsub === undefined) return found
      const { r } = gsub
      let budget = 5_000_000
      // Substitutions feed each other, so go around until nothing new turns up
      for (let size = -1; size !== found.size && budget > 0;) {
        size = found.size
        for (let index = 0; index < gsub.lookupCount && budget > 0; index++) {
          const lookup = gsub.lookupAt(index)
          if (lookup === undefined) continue
          for (const subtable of lookup.subtables) {
            const { type } = lookup
            if (type === 5 || type === 6 || type > 8) continue
            const format = r.u16(subtable)
            eachCovered(r, subtable + r.u16(subtable + 2), (glyph, covered) => {
              if (--budget < 0) return false
              if (!found.has(glyph)) return true
              if (type === 1) {
                if (format === 1) found.add((glyph + r.u16(subtable + 4)) & 0xffff)
                else if (covered < r.u16(subtable + 4)) found.add(r.u16(subtable + 6 + covered * 2))
              } else if (type === 8) {
                const after = subtable + 6 + r.u16(subtable + 4) * 2
                const values = after + 2 + r.u16(after) * 2
                if (covered < r.u16(values)) found.add(r.u16(values + 2 + covered * 2))
              } else if (covered < r.u16(subtable + 4)) {
                const set = subtable + r.u16(subtable + 6 + covered * 2)
                const count = r.u16(set)
                for (let i = 0; i < count && --budget > 0; i++) {
                  if (type !== 4) found.add(r.u16(set + 2 + i * 2))
                  else {
                    const ligature = set + r.u16(set + 2 + i * 2)
                    const parts = r.u16(ligature + 2)
                    let whole = true
                    for (let k = 1; k < parts && whole; k++) whole = found.has(r.u16(ligature + 2 + k * 2))
                    if (whole) found.add(r.u16(ligature))
                  }
                }
              }
              return true
            })
          }
        }
      }
      return found
    }
  }
}
