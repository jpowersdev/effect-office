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
  /** Which of the features limited to some glyphs apply to this one, as bits of `glyphMasks`. */
  mask: number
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

/** Bits for the glyphs that a feature applies to. */
export const glyphMasks = {
  every: 1,
  /** Glyphs whose character has no mirror image of its own, in text from right to left. */
  unturned: 2,
  /** The digits before a fraction slash, those after it, and all of them with the slash. */
  numerator: 4,
  denominator: 8,
  fraction: 16,
  /** The first of the bits for the forms of connected letters. */
  forms: 32
}

/** The value of an alternate feature that picks one at random. */
export const anyAlternate = 0x100

export const makeGlyph = (
  id: number,
  text: string,
  mark: boolean,
  combining: number | undefined,
  joiner: 0 | 1 | 2 = 0,
  form?: string,
  mask: number = glyphMasks.every
): LayoutGlyph => ({
  id,
  text,
  mark,
  combining,
  joiner,
  form,
  mask,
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
  /** Limits the feature to glyphs with one of these bits. */
  readonly mask?: number | undefined
  /** Whether a zero-width joiner keeps the feature from applying across it. */
  readonly stopsAtJoiner?: boolean | undefined
}

/** Features that apply together, by tag. */
export interface Stage {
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
  /** Whether the font can write digits around a slash as a fraction. */
  readonly hasFractions: (run: RunOptions) => boolean
  /** Whether the font has places for the marks of the run's script. */
  readonly hasMarks: (run: RunOptions) => boolean
  /** Every glyph that substitutions can make of these glyphs. */
  readonly closure: (glyphs: Iterable<number>) => ReadonlySet<number>
}

/** How to lay out a run. Fonts remember what these mean to them, so runs alike share one object. */
export interface RunOptions {
  /** OpenType script tags, the preferred first. */
  readonly scripts: ReadonlyArray<string>
  /** OpenType language tags, the preferred first. */
  readonly languages: ReadonlyArray<string>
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
    u8: (at: number): number => inside(at, 1) ? bytes[at]! : 0,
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

/** What a coverage or class table says of glyphs. */
interface GlyphValues {
  readonly at: number
  /** What an entry of 0 in `flat` stands for: 1 less in coverage tables, where it means "not listed". */
  readonly less: 0 | 1
  /** The table as an array, from the glyph `first`, once it has been read often. */
  flat: Uint16Array | undefined
  first: number
  /** How many reads are left until the table is worth flattening; 0 when it stays as it is. */
  left: number
}

const noValues = new Uint16Array(0)

/** Reads coverage and class tables, and keeps the busy ones as flat arrays. */
const makeGlyphTables = (r: Reader) => {
  const known: ReadonlyArray<Map<number, GlyphValues>> = [new Map(), new Map()]
  // How much a font may keep flat; most need a hundredth of it
  let room = 2_000_000
  const table = (from: number, offset: number, less: 0 | 1): GlyphValues => {
    // Without an offset there is no table: nothing is covered, and everything is of class 0
    if (offset === 0) return { at: 0, less, flat: noValues, first: 0, left: 0 }
    const at = from + offset
    const own = known[less]!.get(at)
    if (own !== undefined) return own
    const made: GlyphValues = { at, less, flat: undefined, first: 0, left: 32 }
    known[less]!.set(at, made)
    return made
  }

  /** Fills `flat`, unless the table is out of order, or mostly holes. */
  const flatten = (values: GlyphValues): void => {
    const { at, less } = values
    const format = r.u16(at)
    const isList = format === 1 && less === 0
    const count = r.u16(at + (isList ? 4 : 2))
    if (count === 0 || (format !== 1 && format !== 2)) return
    const size = format === 1 ? 2 : 6
    const from = at + (isList ? 6 : 4)
    const first = r.u16(isList ? at + 2 : from)
    const last = isList
      ? Math.min(first + count - 1, 65_535)
      : r.u16(from + (count - 1) * size + (format === 1 ? 0 : 2))
    const span = last - first + 1
    if (span <= 0 || span > room || (span > 4096 && span > count * 64)) return
    const flat = new Uint16Array(span)
    if (isList) {
      for (let i = 0; i < span; i++) flat[i] = r.u16(from + i * 2)
    } else {
      let next = first
      for (let i = 0; i < count; i++) {
        const record = from + i * size
        const start = r.u16(record)
        const end = format === 1 ? start : r.u16(record + 2)
        if (Num.max(next)(start) !== start || end < start || end > last) return
        const value = format === 1 ? i : r.u16(record + 4)
        for (let glyph = start; glyph <= end; glyph++) {
          flat[glyph - first] = less === 1 ? value + glyph - start + 1 : value
        }
        next = end + 1
      }
    }
    room -= span
    values.first = first
    values.flat = flat
  }

  return {
    coverage: (from: number, offset: number): GlyphValues => table(from, offset, 1),
    classes: (from: number, offset: number): GlyphValues => table(from, offset, 0),
    /** The coverage index of a glyph, or -1; for class tables, its class. */
    valueOf: (values: GlyphValues, glyph: number): number => {
      const { flat, less } = values
      if (flat !== undefined) {
        const i = glyph - values.first
        return (i < 0 ? 0 : flat[i] ?? 0) - less
      }
      if (values.left > 0 && --values.left === 0) flatten(values)
      return less === 1 ? coverageIndex(r, values.at, glyph) : classOf(r, values.at, glyph)
    }
  }
}

/**
 * A summary of a set of glyphs in three words. When the summaries of two sets share no bit in
 * one of the words, the sets share no glyph.
 */
type Digest = [number, number, number]

const addToDigest = (digest: Digest, glyph: number): void => {
  digest[0] |= 1 << (glyph & 31)
  digest[1] |= 1 << ((glyph >> 4) & 31)
  digest[2] |= 1 << ((glyph >> 9) & 31)
}

const mayShare = (one: Digest, other: Digest): boolean =>
  (one[0] & other[0]) !== 0 && (one[1] & other[1]) !== 0 && (one[2] & other[2]) !== 0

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
  if (table === undefined) {
    return {
      hasClasses: false,
      classOf: (glyph) =>
        glyph.glyphClass < 0 ? (glyph.glyphClass = glyph.mark ? markClass : baseClass) : glyph.glyphClass,
      markAttachClass: () => 0,
      inMarkSet: () => false
    }
  }
  const r = makeReader(bytes, table)
  const at = table.offset
  const { classes, coverage, valueOf } = makeGlyphTables(r)
  const kinds = classes(at, r.u16(at + 4))
  const hasClasses = kinds.at !== 0
  const attach = classes(at, r.u16(at + 10))
  const sets = r.u32(at) < 0x00010002 ? 0 : r.u16(at + 12)
  const setCount = sets === 0 ? 0 : r.u16(at + sets + 2)
  const markSets = new Map<number, GlyphValues>()
  return {
    hasClasses,
    classOf: (glyph) => {
      if (glyph.glyphClass < 0) {
        const own = hasClasses ? valueOf(kinds, glyph.id) : undefined
        // Some versions of Times New Roman call the straight quote a mark, which would take its width
        glyph.glyphClass = own !== undefined
          ? own === markClass && glyph.text === "\"" ? baseClass : own
          : glyph.mark
          ? markClass
          : baseClass
      }
      return glyph.glyphClass
    },
    markAttachClass: (glyph) => valueOf(attach, glyph),
    inMarkSet: (set, glyph) => {
      if (set >= setCount) return false
      let marks = markSets.get(set)
      if (marks === undefined) {
        marks = coverage(at + sets, r.u32(at + sets + 4 + set * 4))
        markSets.set(set, marks)
      }
      return valueOf(marks, glyph) >= 0
    }
  }
}

interface Subtable {
  readonly at: number
  readonly format: number
  /** The glyphs that marks go on, in positioning. */
  readonly bases: GlyphValues
  /** For pairs of glyphs: which numbers change either glyph, and how many bytes they take. */
  readonly first: number
  readonly second: number
  readonly firstSize: number
  readonly size: number
  /** The classes of the second glyph of a pair, and how many there are. */
  readonly classes: GlyphValues
  readonly classCount: number
}

/** The glyphs that a contextual rule asks for on one side: by number, by class or by coverage. */
interface Side {
  readonly count: number
  readonly values: ReadonlyArray<number>
  readonly classes: GlyphValues | undefined
  readonly coverages: ReadonlyArray<GlyphValues> | undefined
}

interface Rule {
  readonly before: Side
  /** The glyphs after the first one, which is known to match. */
  readonly input: Side
  readonly after: Side
  /** The lookups to apply to a match. */
  readonly records: number
  readonly recordCount: number
}

/** What a subtable does with a glyph that it covers. */
interface Start {
  readonly subtable: Subtable
  readonly covered: number
  /** The contextual rules that start with the glyph. */
  readonly rules: ReadonlyArray<Rule>
  /** Where the pairs that start with the glyph are. */
  readonly pairs: number
}

interface Lookup {
  readonly type: number
  readonly flags: number
  readonly markSet: number
  readonly subtables: ReadonlyArray<Subtable>
  readonly digest: Digest
  /** The same lookup when it looks for the mark below another. */
  readonly marksOnly: Lookup | undefined
  /** A bit for each glyph, on when it can start a match. */
  readonly bits: Uint8Array
  /** What the subtables do with a glyph, once it is known. */
  readonly starts: Map<number, ReadonlyArray<Start>>
}

const mayStart = ({ bits }: Lookup, glyph: number): boolean => (bits[glyph >> 3]! & (1 << (glyph & 7))) !== 0

/** A lookup with the features that use it. */
interface PlannedLookup {
  readonly index: number
  readonly value: number
  /** The lookup applies to glyphs with one of these bits. */
  readonly mask: number
  readonly stopsAtJoiner: boolean
}

const allows = ({ mask }: PlannedLookup, glyph: LayoutGlyph): boolean => (glyph.mask & mask) !== 0

const maxWork = 200_000
// Many times what the largest fonts have
const maxLookups = 8192
const maxSubtables = 200_000
const maxDepth = 16
const maxContext = 64

/** Reads the parts that `GSUB` and `GPOS` share. */
const readTable = (bytes: Uint8Array, table: TableRecord, extension: number) => {
  const r = makeReader(bytes, table)
  const tables = makeGlyphTables(r)
  const at = table.offset
  const isPositioning = extension === 9
  // Contextual lookups, whose rules can come with the glyphs around them
  const contextType = extension - 2
  const chainType = extension - 1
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
    const places: Array<number> = []
    for (let i = 0; i < count; i++) {
      const subtable = lookup + r.u16(lookup + 6 + i * 2)
      if (r.u16(lookup) !== extension) places.push(subtable)
      else {
        type = r.u16(subtable + 2)
        places.push(subtable + r.u32(subtable + 4))
      }
    }
    const bits = new Uint8Array(8192)
    const digest: Digest = [0, 0, 0]
    let all = false
    const mark = (glyph: number): boolean => {
      bits[glyph >> 3]! |= 1 << (glyph & 7)
      addToDigest(digest, glyph)
      if (--marking < 0) all = true
      return !all
    }
    for (const place of places) {
      if (all) break
      eachCovered(r, coverageOf(type, place), mark)
    }
    if (all) {
      digest.fill(-1)
      bits.fill(255)
    }
    const isPair = isPositioning && type === 2
    const hasBases = isPositioning && type >= 4 && type <= 6
    const subtables = Arr.map(places, (at): Subtable => {
      const first = isPair ? r.u16(at + 4) : 0
      const second = isPair ? r.u16(at + 6) : 0
      const firstSize = bitCount(first) * 2
      return {
        at,
        format: r.u16(at),
        bases: tables.coverage(at, hasBases ? r.u16(at + 4) : 0),
        first,
        second,
        firstSize,
        size: firstSize + bitCount(second) * 2,
        classes: tables.classes(at, isPair && r.u16(at) === 2 ? r.u16(at + 10) : 0),
        classCount: isPair ? r.u16(at + 14) : 0
      }
    })
    const made: Lookup = {
      type,
      flags,
      markSet: (flags & 0x10) === 0 ? 0 : r.u16(lookup + 6 + r.u16(lookup + 4) * 2),
      subtables,
      digest,
      marksOnly: undefined,
      bits,
      starts: new Map()
    }
    return isPositioning && type === 6 ? { ...made, marksOnly: { ...made, flags: flags & ~0xe } } : made
  }

  /** Where a subtable lists the glyphs it starts with; contextual ones can keep the list elsewhere. */
  const coverageOf = (type: number, at: number): number => {
    const third = r.u16(at) === 3
    return at + (third && type === contextType
      ? r.u16(at + 6)
      : third && type === chainType
      ? r.u16(at + 6 + r.u16(at + 2) * 2)
      : r.u16(at + 2))
  }

  // Rules are kept once read; a font that repeats them absurdly often loses the rest
  let ruleRoom = 4_000_000
  const noSide: Side = { count: 0, values: [], classes: undefined, coverages: undefined }
  const sideOf = (at: number, count: number, classes: GlyphValues | undefined, from: number): Side => {
    if (count === 0) return noSide
    const values = Arr.makeBy(count, (i) => r.u16(at + i * 2))
    return {
      count,
      values,
      classes,
      coverages: from < 0 ? undefined : Arr.map(values, (offset) => tables.coverage(from, offset))
    }
  }

  const rulesBySet = new Map<number, ReadonlyArray<Rule>>()
  /**
   * The rules at an offset in a subtable: a list of them, or a single one when `coverages` says
   * where its coverage tables are. Subtables can share rules but not classes.
   */
  const readRules = (
    subtable: number,
    offset: number,
    chained: boolean,
    classes: readonly [before: GlyphValues, input: GlyphValues, after: GlyphValues] | undefined,
    coverages: number
  ): ReadonlyArray<Rule> => {
    const key = subtable * 65_536 + offset
    const known = rulesBySet.get(key)
    if (known !== undefined) return known
    const set = subtable + offset
    const rules: Array<Rule> = []
    const single = coverages >= 0
    // A rule leaves out its first glyph, unless its glyphs are listed by coverage
    const left = single ? 0 : 1
    const count = single ? 1 : r.u16(set)
    for (let i = 0; i < count; i++) {
      const at = single ? set : set + r.u16(set + 2 + i * 2)
      const beforeCount = chained ? r.u16(at) : 0
      const inputs = chained ? at + 2 + beforeCount * 2 : at
      const inputCount = r.u16(inputs)
      const first = inputs + (chained ? 2 : 4)
      const after = first + Math.max(0, inputCount - left) * 2
      const afterCount = chained ? r.u16(after) : 0
      const records = chained ? after + 2 + afterCount * 2 : after - 2
      ruleRoom -= beforeCount + inputCount + afterCount + 8
      if (ruleRoom < 0) break
      if (inputCount === 0 || inputCount > maxContext) continue
      rules.push({
        before: sideOf(at + 2, beforeCount, classes?.[0], coverages),
        input: sideOf(first + (1 - left) * 2, inputCount - 1, classes?.[1], coverages),
        after: sideOf(after + 2, afterCount, classes?.[2], coverages),
        recordCount: r.u16(chained ? records : inputs + 2),
        records: chained ? records + 2 : after
      })
    }
    rulesBySet.set(key, rules)
    return rules
  }

  /** Ligatures are rules too, with a glyph in place of records. */
  const readLigatures = (set: number): ReadonlyArray<Rule> => {
    const rules: Array<Rule> = []
    const count = r.u16(set)
    for (let i = 0; i < count; i++) {
      const at = set + r.u16(set + 2 + i * 2)
      const parts = r.u16(at + 2)
      ruleRoom -= parts + 8
      if (ruleRoom < 0) break
      if (parts === 0 || parts > maxContext) continue
      const input = sideOf(at + 4, parts - 1, undefined, -1)
      rules.push({ before: noSide, input, after: noSide, records: r.u16(at), recordCount: 0 })
    }
    return rules
  }

  const rulesOf = (type: number, { at, format }: Subtable, covered: number, glyph: number): ReadonlyArray<Rule> => {
    const chained = type === chainType
    if (!isPositioning && type === 8) {
      // Reverse substitutions list the glyphs around, and then what to put in place of each glyph
      const before = at + 4
      const after = before + 2 + r.u16(before) * 2
      const records = after + 2 + r.u16(after) * 2
      ruleRoom -= r.u16(before) + r.u16(after) + 8
      return format !== 1 || ruleRoom < 0 ? [] : [{
        before: sideOf(before + 2, r.u16(before), undefined, at),
        input: noSide,
        after: sideOf(after + 2, r.u16(after), undefined, at),
        recordCount: r.u16(records),
        records: records + 2
      }]
    }
    if (!isPositioning && type === 4) {
      return format === 1 && covered < r.u16(at + 4) ? readLigatures(at + r.u16(at + 6 + covered * 2)) : []
    }
    if (!chained && type !== contextType) return []
    if (format === 3) return readRules(at, 2, chained, undefined, at)
    if (format !== 1 && format !== 2) return []
    const classes = (i: number) => tables.classes(at, r.u16(at + 4 + i * 2))
    const inputClasses = classes(chained ? 1 : 0)
    const sets = at + (format === 1 ? 4 : chained ? 10 : 6)
    const set = format === 1 ? covered : tables.valueOf(inputClasses, glyph)
    const offset = set < r.u16(sets) ? r.u16(sets + 2 + set * 2) : 0
    if (offset === 0) return []
    return readRules(
      at,
      offset,
      chained,
      format === 1
        ? undefined
        : chained
        ? [classes(0), inputClasses, classes(2)]
        : [inputClasses, inputClasses, inputClasses],
      -1
    )
  }

  // What lookups do with each glyph is kept as well, up to a point
  let startRoom = 1_000_000
  /** What a lookup does with a glyph. */
  const readStarts = (lookup: Lookup, glyph: number): ReadonlyArray<Start> => {
    const { type } = lookup
    const starts: Array<Start> = []
    for (const subtable of lookup.subtables) {
      const { at, format } = subtable
      const covered = coverageIndex(r, coverageOf(type, at), glyph)
      if (covered < 0) continue
      let pairs = -1
      if (isPositioning && type === 2) {
        if (format === 1 && covered < r.u16(at + 8)) pairs = at + r.u16(at + 10 + covered * 2)
        if (format === 2) {
          const row = tables.valueOf(tables.classes(at, r.u16(at + 8)), glyph)
          if (row < r.u16(at + 12)) pairs = at + 16 + row * subtable.classCount * subtable.size
        }
      }
      starts.push({ subtable, covered, rules: rulesOf(type, subtable, covered, glyph), pairs })
    }
    startRoom -= starts.length + 1
    if (startRoom > 0) lookup.starts.set(glyph, starts)
    return starts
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

  /** The script of the font that a run uses. */
  const chosenScript = (run: RunOptions): string | undefined =>
    Arr.findFirst([...run.scripts, "DFLT", "dflt", "latn"], (tag) => findRecord(scriptList, tag) !== undefined).pipe(
      Option.getOrUndefined
    )
  /** The lookups that a stage of features uses in a run, in the order to apply them. */
  const plan = (run: RunOptions, stage: Stage, requiredToo: boolean): ReadonlyArray<PlannedLookup> => {
    const uses = new Map<number, PlannedLookup>()
    const chosen = chosenScript(run)
    const script = chosen === undefined ? undefined : findRecord(scriptList, chosen)
    if (script !== undefined) {
      const at = scriptList + script
      const own = Arr.findFirst(run.languages, (tag) => findRecord(at + 2, tag) !== undefined).pipe(
        Option.map((tag) => findRecord(at + 2, tag)),
        Option.getOrUndefined
      )
      const language = own ?? r.u16(at)
      if (language !== 0) {
        const system = at + language
        const use = (feature: number, { mask = glyphMasks.every, stopsAtJoiner = false, value }: FeatureUse) => {
          const features = featureList + r.u16(featureList + 6 + feature * 6)
          const count = r.u16(features + 2)
          for (let i = 0; i < count; i++) {
            const lookup = r.u16(features + 4 + i * 2)
            const other = uses.get(lookup)
            uses.set(lookup, {
              index: lookup,
              value: Math.max(other?.value ?? 0, value),
              // A lookup that two features share works on the glyphs of either
              mask: mask | (other?.mask ?? 0),
              stopsAtJoiner: stopsAtJoiner || other?.stopsAtJoiner === true
            })
          }
        }
        const required = r.u16(system + 2)
        if (requiredToo && required < featureCount) use(required, { value: 1 })
        const count = r.u16(system + 4)
        for (let i = 0; i < count; i++) {
          const feature = r.u16(system + 6 + i * 2)
          if (feature >= featureCount) continue
          const tag = r.tag(featureList + 2 + feature * 6)
          const wanted = stage.features.get(tag)
          if (wanted !== undefined && wanted.value > 0) use(feature, wanted)
        }
      }
    }
    return Arr.sortWith([...uses.values()], (use) => use.index, Num.Order)
  }

  const features = (): ReadonlyArray<string> => {
    const tags = new Set<string>()
    for (let i = 0; i < featureCount; i++) tags.add(r.tag(featureList + 2 + i * 6))
    return [...tags]
  }

  /** Whether the run's script and language have a feature. */
  const has = (run: RunOptions, tag: string): boolean =>
    plan(run, { features: new Map([[tag, { value: 1 }]]) }, false).length > 0

  return { r, tables, plan, features, has, chosenScript, lookupAt, lookupCount, readStarts }
}

type LayoutTable = ReturnType<typeof readTable>

type ApplyStart = (lookup: Lookup, start: Start, at: number, value: number, depth: number) => number

const everyGlyph: PlannedLookup = { index: 0, value: 0, mask: glyphMasks.every, stopsAtJoiner: false }

/** Matching and contextual lookups, which work the same in both tables. */
const makeMatcher = (
  table: LayoutTable,
  definitions: Definitions,
  glyphs: Array<LayoutGlyph>,
  substituting: boolean,
  applyAt: (lookup: Lookup, at: number, value: number, depth: number) => number
) => {
  const { r, tables: { valueOf } } = table
  let planned = everyGlyph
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

  const fits = (side: Side, i: number, glyph: number): boolean =>
    side.coverages !== undefined
      ? valueOf(side.coverages[i]!, glyph) >= 0
      : side.classes !== undefined
      ? valueOf(side.classes, glyph) === side.values[i]
      : side.values[i] === glyph

  /** The next glyph in a direction that the lookup does not ignore, joiners included, or -1. */
  const next = (lookup: Lookup, from: number, direction: 1 | -1): number => {
    for (let at = from + direction; at >= 0 && at < glyphs.length; at += direction) {
      if (!ignores(lookup, glyphs[at]!)) return at
    }
    return -1
  }

  /** Whether a joiner lets a match go on across it. */
  const passes = (glyph: LayoutGlyph, context: boolean): boolean =>
    glyph.joiner !== 0 && (context || !substituting || (glyph.joiner === 2 && !planned.stopsAtJoiner))

  /** The next glyph in a direction that the lookup does not ignore, joiners passed over, or -1. */
  const step = (lookup: Lookup, from: number, direction: 1 | -1): number => {
    let at = next(lookup, from, direction)
    while (at >= 0 && passes(glyphs[at]!, false)) at = next(lookup, at, direction)
    return at
  }

  // Where the glyphs of the last match are; matches go into rules, which copy them
  const found: Array<number> = []
  /** Finds the glyphs of a match, the first at `at`. */
  const input = (lookup: Lookup, at: number, side: Side): boolean => {
    found.length = 1
    found[0] = at
    const first = glyphs[at]!
    let last = at
    for (let i = 0; i < side.count; i++) {
      for (;;) {
        last = next(lookup, last, 1)
        if (last < 0) return false
        const glyph = glyphs[last]!
        if (allows(planned, glyph) && fits(side, i, glyph.id)) break
        if (!passes(glyph, false)) return false
      }
      const glyph = glyphs[last]!
      // Marks on different parts of a ligature do not go together
      if (first.ligature !== 0 && first.component !== 0) {
        if (first.ligature !== glyph.ligature || first.component !== glyph.component) return false
      } else if (glyph.ligature !== 0 && glyph.component !== 0 && glyph.ligature !== first.ligature) return false
      found.push(last)
    }
    return true
  }

  const around = (lookup: Lookup, from: number, direction: 1 | -1, side: Side): boolean => {
    let at = from
    for (let i = 0; i < side.count; i++) {
      for (;;) {
        at = next(lookup, at, direction)
        if (at < 0) return false
        const glyph = glyphs[at]!
        if (fits(side, i, glyph.id)) break
        if (!passes(glyph, true)) return false
      }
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

  /** The first rule that matches, whose glyphs are then in `found`. */
  const firstMatch = (lookup: Lookup, rules: ReadonlyArray<Rule>, at: number): Rule | undefined => {
    if (rules.length === 0) return undefined
    // Most rules fail on the glyph next to the first, so that one is only looked for once
    const after = next(lookup, at, 1)
    const second = after < 0 || glyphs[after]!.joiner !== 0 ? undefined : glyphs[after]!.id
    for (const rule of rules) {
      const { input: inputs } = rule
      if (inputs.count > 0) {
        if (after < 0 || (second !== undefined && !fits(inputs, 0, second))) continue
      } else if (rule.after.count > 0) {
        if (after < 0 || (second !== undefined && !fits(rule.after, 0, second))) continue
      }
      if (
        input(lookup, at, inputs) && around(lookup, at, -1, rule.before) &&
        around(lookup, found[found.length - 1]!, 1, rule.after)
      ) return rule
    }
    return undefined
  }

  const contextual = (lookup: Lookup, rules: ReadonlyArray<Rule>, at: number, depth: number): number => {
    const rule = firstMatch(lookup, rules, at)
    return rule === undefined ? -1 : applyRecords(found.slice(), rule.recordCount, rule.records, depth)
  }

  return {
    ignores,
    step,
    around,
    firstMatch,
    contextual,
    found,
    use: (lookup: PlannedLookup): void => {
      planned = lookup
    }
  }
}

/**
 * Applies lookups to a run in order. `apply` answers the glyph to go on from, or -1 when a
 * subtable does not match.
 */
const run = (
  table: LayoutTable,
  definitions: Definitions,
  glyphs: Array<LayoutGlyph>,
  /** Every glyph there has been in the run. */
  digest: Digest,
  substituting: boolean,
  makeApply: (matcher: ReturnType<typeof makeMatcher>) => ApplyStart
) => {
  let work = maxWork + glyphs.length * 256
  const applyAt = (lookup: Lookup, at: number, value: number, depth: number): number => {
    const { id } = glyphs[at]!
    if (!mayStart(lookup, id)) return -1
    let starts = lookup.starts.get(id)
    if (starts === undefined) {
      work -= lookup.subtables.length
      if (work < 0) return -1
      starts = table.readStarts(lookup, id)
    }
    for (const start of starts) {
      if (--work < 0) return -1
      const next = apply(lookup, start, at, value, depth)
      if (next >= 0) return next
    }
    return -1
  }
  const matcher = makeMatcher(table, definitions, glyphs, substituting, applyAt)
  const apply = makeApply(matcher)
  return (use: PlannedLookup) => {
    const lookup = table.lookupAt(use.index)
    if (lookup === undefined || !mayShare(digest, lookup.digest)) return
    matcher.use(use)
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
      const next = mayStart(lookup, glyph.id) && allows(use, glyph) && !matcher.ignores(lookup, glyph)
        ? applyAt(lookup, at, value, 0)
        : -1
      at = next < 0 ? at + 1 : next
    }
  }
}

const digestOf = (glyphs: ReadonlyArray<LayoutGlyph>): Digest => {
  const digest: Digest = [0, 0, 0]
  for (const glyph of glyphs) addToDigest(digest, glyph.id)
  return digest
}

// -- Substitution -------------------------------------------------------------------

const maxGlyphs = 65_536

const substituter = (table: LayoutTable, definitions: Definitions, glyphs: Array<LayoutGlyph>) => {
  const { r } = table
  // A substitution can add glyphs without end; a run may grow to a few times its length
  const limit = Math.min(maxGlyphs, glyphs.length * 64 + 1024)
  let ligatures = 0
  let random = 1
  const digest = digestOf(glyphs)
  const replace = (glyph: LayoutGlyph, id: number, kind: number): void => {
    glyph.id = id
    addToDigest(digest, id)
    // What a font makes of a joiner shows
    glyph.joiner = 0
    // Without classes from the font, what a glyph was made by says what it is
    glyph.glyphClass = definitions.hasClasses ? -1 : kind
  }
  return run(
    table,
    definitions,
    glyphs,
    digest,
    true,
    (matcher) => (lookup, { covered, rules, subtable: { at: subtable, format } }, at, value, depth) => {
      if (lookup.type === 5 || lookup.type === 6) return matcher.contextual(lookup, rules, at, depth)
      const glyph = glyphs[at]!
      const kind = definitions.classOf(glyph)
      switch (lookup.type) {
        case 1: {
          if (format === 1) {
            replace(glyph, (glyph.id + r.u16(subtable + 4)) & 0xffff, kind)
            return at + 1
          }
          if (format !== 2 || covered >= r.u16(subtable + 4)) return -1
          replace(glyph, r.u16(subtable + 6 + covered * 2), kind)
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
            replace(next, r.u16(sequence + 2 + i * 2), kind === ligatureClass ? baseClass : kind)
            return next
          })
          glyphs.splice(at, 1, ...made)
          return at + count
        }
        case 3: {
          if (format !== 1 || covered >= r.u16(subtable + 4)) return -1
          const set = subtable + r.u16(subtable + 6 + covered * 2)
          const count = r.u16(set)
          let wanted = value
          if (value === anyAlternate && count > 0) {
            // The same text always gets the same alternates
            random = (Math.imul(random, 48_271) >>> 0) % 2_147_483_647
            wanted = random % count + 1
          }
          if (!Num.between(wanted, { minimum: 1, maximum: count })) return -1
          replace(glyph, r.u16(set + wanted * 2), kind)
          return at + 1
        }
        case 4: {
          const rule = matcher.firstMatch(lookup, rules, at)
          if (rule === undefined) return -1
          if (rule.input.count > 0) return ligate(matcher.found, rule.records)
          replace(glyph, rule.records, kind)
          return at + 1
        }
        case 8: {
          const rule = rules[0]
          if (
            rule === undefined || covered >= rule.recordCount || !matcher.around(lookup, at, -1, rule.before) ||
            !matcher.around(lookup, at, 1, rule.after)
          ) return -1
          replace(glyph, r.u16(rule.records + covered * 2), kind)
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
    // Glyphs made of one letter count as one part together
    const partsIn = (glyph: LayoutGlyph) => glyph.later ? 0 : Math.max(1, glyph.components)
    let total = 0
    for (const [i, part] of parts.entries()) total += i > 0 ? partsIn(part) : Math.max(1, part.components)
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
      lastComponents = partsIn(parts[i]!)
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
      first.later = false
    }
    first.text = Arr.join(Arr.map(parts, (part) => part.text), "")
    replace(first, id, isLigature ? ligatureClass : definitions.classOf(first))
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
  const { r, tables: { valueOf } } = table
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

  /** How high a glyph is by now. Marks keep to that when a later lookup moves their letter. */
  const heightOf = (glyph: LayoutGlyph): number => {
    let height = glyph.yOffset
    let next = glyph.follows
    for (let i = 0; next !== undefined && i < glyphs.length; i++) {
      height += next.yOffset
      next = next.follows
    }
    return height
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
    mark.yOffset = r.i16(bases + anchor + 4) - r.i16(from + 4) + heightOf(base)
    mark.attachedTo = base
    mark.follows = undefined
    return true
  }

  /** The glyph before a mark that marks go on. */
  const baseBefore = (at: number, bases: GlyphValues): number => {
    for (let k = at - 1; k >= 0; k--) {
      if (definitions.classOf(glyphs[k]!) === markClass) continue
      const glyph = glyphs[k]!
      if (glyph.later && valueOf(bases, glyph.id) < 0) continue
      return k
    }
    return -1
  }

  return run(
    table,
    definitions,
    glyphs,
    digestOf(glyphs),
    false,
    (matcher) => (lookup, { covered, pairs, rules, subtable: own }, at, _value, depth) => {
      if (lookup.type === 7 || lookup.type === 8) return matcher.contextual(lookup, rules, at, depth)
      const { at: subtable, bases, format } = own
      const glyph = glyphs[at]!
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
          if (pairs < 0) return -1
          const next = matcher.step(lookup, at, 1)
          if (next < 0) return -1
          const other = glyphs[next]!
          let record = -1
          if (format === 2) {
            const kind = valueOf(own.classes, other.id)
            if (kind >= own.classCount) return -1
            record = pairs + kind * own.size
          } else {
            let low = 0
            let high = r.u16(pairs) - 1
            while (low <= high && record < 0) {
              const mid = (low + high) >> 1
              const pair = pairs + 2 + mid * (own.size + 2)
              const id = r.u16(pair)
              if (id === other.id) record = pair + 2
              else if (id < other.id) low = mid + 1
              else high = mid - 1
            }
            if (record < 0) return -1
          }
          if (own.first !== 0) addValue(glyph, own.first, record)
          if (own.second === 0) return next
          addValue(other, own.second, record + own.firstSize)
          return next + 1
        }
        case 3: {
          const anchorOf = (index: number, exit: number): number =>
            index < 0 || index >= r.u16(subtable + 4) ? 0 : r.u16(subtable + 6 + index * 4 + exit * 2)
          const entry = anchorOf(covered, 0)
          const before = format === 1 && entry !== 0 ? matcher.step(lookup, at, -1) : -1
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
          const before = baseBefore(at, bases)
          if (format !== 1 || before < 0) return -1
          const base = glyphs[before]!
          const baseIndex = valueOf(bases, base.id)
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
          const before = baseBefore(at, bases)
          if (format !== 1 || before < 0) return -1
          const base = glyphs[before]!
          const index = valueOf(bases, base.id)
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
          const before = matcher.step(lookup.marksOnly ?? lookup, at, -1)
          if (format !== 1 || before < 0) return -1
          const base = glyphs[before]!
          if (definitions.classOf(base) !== markClass) return -1
          const together = glyph.ligature === base.ligature
            ? glyph.ligature === 0 || glyph.component === base.component
            : (glyph.ligature > 0 && glyph.component === 0) || (base.ligature > 0 && base.component === 0)
          const baseIndex = valueOf(bases, base.id)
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

/** Adds the heights of the glyphs that each glyph follows. */
const settleHeights = (glyphs: ReadonlyArray<LayoutGlyph>): void => {
  const settled = new Set<LayoutGlyph>()
  for (const glyph of glyphs) {
    const chain: Array<LayoutGlyph> = []
    let next: LayoutGlyph | undefined = glyph
    while (next !== undefined && !settled.has(next)) {
      settled.add(next)
      chain.push(next)
      next = next.follows
    }
    let up = next?.yOffset ?? 0
    for (let i = chain.length - 1; i >= 0; i--) up = chain[i]!.yOffset += up
  }
}

/** One of the lists of kerning in the older `kern` table. */
interface Kerning {
  /** Whether it moves the second glyph up instead of along the line. */
  readonly isUp: boolean
  readonly valueOf: (left: number, right: number) => number
}

const readLegacyKerning = (bytes: Uint8Array, table: TableRecord): ReadonlyArray<Kerning> => {
  const r = makeReader(bytes, table)
  const at = table.offset
  // Apple's own version of the table has a longer header
  const apple = r.u32(at) === 0x00010000
  if (!apple && r.u16(at) !== 0) return []
  const count = Math.min(apple ? r.u32(at + 4) : r.u16(at + 2), 64)
  const header = apple ? 8 : 6
  const kernings: Array<Kerning> = []

  const pairList = (subtable: number): Kerning["valueOf"] => {
    const size = r.u16(subtable + header)
    const pairs = new Map<number, number>()
    for (let i = 0; i < size; i++) {
      const record = subtable + header + 8 + i * 6
      const key = r.u16(record) * 65_536 + r.u16(record + 2)
      if (!pairs.has(key)) pairs.set(key, r.i16(record + 4))
    }
    return (left, right) => pairs.get(left * 65_536 + right) ?? 0
  }
  /** Classes here are places in a grid of values, counted from the start of the list. */
  const classGrid = (subtable: number): Kerning["valueOf"] => {
    const place = (field: number, glyph: number): number => {
      const classes = subtable + r.u16(subtable + header + field)
      const i = glyph - r.u16(classes)
      return Num.between(i, { minimum: 0, maximum: r.u16(classes + 2) - 1 }) ? r.u16(classes + 4 + i * 2) : 0
    }
    const grid = r.u16(subtable + header + 6)
    return (left, right) => {
      const value = place(2, left) + place(4, right)
      return value < grid ? 0 : r.i16(subtable + value)
    }
  }
  const smallGrid = (subtable: number): Kerning["valueOf"] => {
    const start = subtable + header
    const glyphs = r.u16(start)
    const [valueCount, leftCount, rightCount] = [r.u8(start + 2), r.u8(start + 3), r.u8(start + 4)]
    const lefts = start + 6 + valueCount * 2
    const rights = lefts + glyphs
    const grid = rights + glyphs
    return (left, right) => {
      if (left >= glyphs || right >= glyphs) return 0
      const row = r.u8(lefts + left)
      const column = r.u8(rights + right)
      if (row >= leftCount || column >= rightCount) return 0
      const value = r.u8(grid + row * rightCount + column)
      return value < valueCount ? r.i16(start + 6 + value * 2) : 0
    }
  }

  let subtable = at + (apple ? 8 : 4)
  for (let t = 0; t < count; t++) {
    const length = apple ? r.u32(subtable) : r.u16(subtable + 2)
    const coverage = r.u16(subtable + 4)
    // For lines of text along the page, without limits or variations
    const wanted = apple ? (coverage & 0xa000) === 0 : (coverage & 3) === 1
    const format = apple ? coverage & 0xff : coverage >> 8
    const valueOf = !wanted
      ? undefined
      : format === 0
      ? pairList(subtable)
      : format === 2
      ? classGrid(subtable)
      : format === 3
      ? smallGrid(subtable)
      : undefined
    if (valueOf !== undefined) kernings.push({ isUp: (coverage & (apple ? 0x4000 : 4)) !== 0, valueOf })
    if (length < header) break
    subtable += length
  }
  return kernings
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
  const legacy = kern === undefined ? [] : readLegacyKerning(bytes, kern)
  const placer = (run: RunOptions) =>
    gpos === undefined || (run.needsScript !== undefined && gpos.chosenScript(run) !== run.needsScript)
      ? undefined
      : gpos

  const makePlan = (run: RunOptions) => {
    const placing = placer(run)
    const kerns = (run.positioning.features.get("kern")?.value ?? 0) > 0
    return {
      placing,
      substitutions: gsub === undefined ? [] : Arr.flatMap(run.stages, (stage, i) => gsub.plan(run, stage, i === 0)),
      positions: placing?.plan(run, run.positioning, true) ?? [],
      hasForms: gsub !== undefined &&
        Arr.some(["isol", "fina", "medi", "init", "rlig"], (tag) => gsub.has(run, tag)),
      hasFractions: gsub !== undefined &&
        (gsub.has(run, "frac") || (gsub.has(run, "numr") && gsub.has(run, "dnom"))),
      hasMarks: gpos?.has(run, "mark") === true,
      legacy: kerns && placing?.has(run, "kern") !== true ? legacy : []
    }
  }
  const plans = new WeakMap<RunOptions, ReturnType<typeof makePlan>>()
  const planOf = (run: RunOptions): ReturnType<typeof makePlan> => {
    const known = plans.get(run)
    if (known !== undefined) return known
    const plan = makePlan(run)
    plans.set(run, plan)
    return plan
  }

  return {
    placesMarks: (run) => planOf(run).placing !== undefined,
    hasForms: (run) => planOf(run).hasForms,
    hasFractions: (run) => planOf(run).hasFractions,
    hasMarks: (run) => planOf(run).hasMarks,
    features: Arr.dedupe([
      ...(gsub?.features() ?? []),
      ...(gpos?.features() ?? []),
      ...(legacy.length === 0 ? [] : ["kern"])
    ]),
    substitute: (glyphs, options) => {
      const { substitutions } = planOf(options)
      if (gsub === undefined || substitutions.length === 0) return
      const apply = substituter(gsub, definitions, glyphs)
      for (const use of substitutions) apply(use)
    },
    position: (glyphs, options) => {
      const { legacy, placing, positions } = planOf(options)
      if (placing !== undefined && positions.length > 0) {
        const apply = positioner(placing, definitions, glyphs, options.rightToLeft)
        for (const use of positions) apply(use)
      }
      for (const { isUp, valueOf } of legacy) {
        let left: LayoutGlyph | undefined
        for (let i = 0; i < glyphs.length; i++) {
          const glyph = glyphs[options.rightToLeft ? glyphs.length - 1 - i : i]!
          if (definitions.classOf(glyph) === markClass) continue
          const pair = left === undefined ? 0 : valueOf(left.id, glyph.id)
          // The lowest number brings text back to its line, where it already is
          const value = isUp && pair === -32_768 ? 0 : pair
          if (value !== 0) {
            if (isUp) glyph.yOffset = value
            else left!.xAdvance += value
          }
          left = glyph
        }
      }
      const attached = Arr.some(glyphs, (glyph) => glyph.attachedTo !== undefined)
      if (Arr.some(glyphs, (glyph) => glyph.follows !== undefined)) settleHeights(glyphs)
      // Marks take no room of their own, and go where the glyph they sit on goes
      let x = 0
      const starts = new Map<LayoutGlyph, number>()
      const marksPlaced = placing !== undefined
      for (let i = 0; i < glyphs.length; i++) {
        const glyph = glyphs[i]!
        if (definitions.classOf(glyph) === markClass || (glyph.mark && !marksPlaced && i > 0)) {
          if (!marksPlaced && !options.rightToLeft) glyph.xOffset -= glyph.xAdvance
          glyph.xAdvance = 0
        }
        if (attached) starts.set(glyph, x)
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
          for (const { at: subtable } of lookup.subtables) {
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
