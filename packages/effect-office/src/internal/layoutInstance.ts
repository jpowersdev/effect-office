/**
 * The layout tables of a variable font at one place in its design space: the amounts that depend
 * on the place are added to the values they belong to, and features get the lookups they have
 * there. Tables keep their shape, so nothing in them has to move.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Str from "effect/String"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import type { ShapingFont } from "./shaping/font.ts"
import type { LayoutTable } from "./shaping/layoutTable.ts"
import { roundUp } from "./shaping/scale.ts"
import { fits, i16, u16, u32 } from "./shaping/tables.ts"
import { type Delta, type Place, readStore } from "./shaping/variations.ts"

/** A table that is changed as it is read. */
class Editor {
  readonly bytes: Uint8Array
  private readonly delta: Delta
  // Parts of a table may be shared, and are changed once. In a damaged table they can be shared
  // so often that going over them again would never end.
  private readonly done = new Set<number>()

  constructor(table: Uint8Array, delta: Delta) {
    this.bytes = new Uint8Array(table)
    this.delta = delta
  }
  isNew(at: number): boolean {
    if (this.done.has(at)) return false
    this.done.add(at)
    return true
  }
  put(at: number, value: number): void {
    if (at + 2 > this.bytes.length) return
    this.bytes[at] = value >> 8
    this.bytes[at + 1] = value
  }
  /** The amount that a table of variations at `base + offset` stands for. */
  amount(base: number, offset: number): number {
    const at = base + offset
    return offset === 0 || u16(this.bytes, at + 4) !== 0x8000
      ? 0
      : this.delta(u16(this.bytes, at), u16(this.bytes, at + 2))
  }
  add(at: number, amount: number): void {
    if (amount !== 0) this.put(at, roundUp(i16(this.bytes, at) + amount))
  }
}

/** Which values a record has once amounts are in them, in as many fields as before. */
const settledFormat = (format: number): number => {
  const values = format & 15
  const varying = (format >> 4) & 15
  return values | varying | ((values & varying) << 4)
}

const bitCount = (value: number): number => {
  let count = 0
  for (let bits = value & 0xff; bits !== 0; bits &= bits - 1) count++
  return count
}

/** Adds amounts to a value record, whose offsets count from `base`. */
const settleRecord = (editor: Editor, at: number, format: number, base: number): void => {
  const { bytes } = editor
  if ((format & 0xf0) === 0 || at + bitCount(format) * 2 > bytes.length || !editor.isNew(at)) return
  const fields = [0, 0, 0, 0]
  let field = at
  for (let i = 0; i < 8; i++) {
    if ((format & (1 << i)) === 0) continue
    if (i < 4) fields[i] = i16(bytes, field)
    else fields[i - 4]! += editor.amount(base, u16(bytes, field))
    field += 2
  }
  const settled = settledFormat(format)
  field = at
  for (let i = 0; i < 8; i++) {
    if ((settled & (1 << i)) === 0) continue
    editor.put(field, i < 4 ? roundUp(fields[i]!) : 0)
    field += 2
  }
}

const settleSingle = (editor: Editor, at: number): void => {
  const { bytes } = editor
  const kind = u16(bytes, at)
  if (kind !== 1 && kind !== 2) return
  const format = u16(bytes, at + 4)
  const size = bitCount(format) * 2
  const count = kind === 1 ? 1 : u16(bytes, at + 6)
  const records = at + (kind === 1 ? 6 : 8)
  if (!fits(bytes, records, count, size)) return
  for (let i = 0; i < count; i++) settleRecord(editor, records + i * size, format, at)
  editor.put(at + 4, settledFormat(format))
}

const settlePairs = (editor: Editor, at: number): void => {
  const { bytes } = editor
  const kind = u16(bytes, at)
  if (kind !== 1 && kind !== 2) return
  const [first, last] = [u16(bytes, at + 4), u16(bytes, at + 6)]
  if (((first | last) & 0xf0) === 0) return
  const firstSize = bitCount(first) * 2
  const size = firstSize + bitCount(last) * 2
  const settle = (record: number, base: number) => {
    settleRecord(editor, record, first, base)
    settleRecord(editor, record + firstSize, last, base)
  }
  if (kind === 1) {
    const sets = u16(bytes, at + 8)
    if (!fits(bytes, at + 10, sets, 2)) return
    for (let i = 0; i < sets; i++) {
      const set = at + u16(bytes, at + 10 + i * 2)
      const count = u16(bytes, set)
      if (set === at || !fits(bytes, set + 2, count, size + 2) || !editor.isNew(set)) continue
      for (let k = 0; k < count; k++) settle(set + 4 + k * (size + 2), set)
    }
  } else {
    const count = u16(bytes, at + 12) * u16(bytes, at + 14)
    if (!fits(bytes, at + 16, count, size)) return
    for (let i = 0; i < count; i++) settle(at + 16 + i * size, at)
  }
  editor.put(at + 4, settledFormat(first))
  editor.put(at + 6, settledFormat(last))
}

const settleAnchor = (editor: Editor, base: number, offset: number): void => {
  const { bytes } = editor
  const at = base + offset
  if (offset === 0 || u16(bytes, at) !== 3) return
  editor.add(at + 2, editor.amount(at, u16(bytes, at + 6)))
  editor.add(at + 4, editor.amount(at, u16(bytes, at + 8)))
  // The format with only a place, so one that is shared is not changed again
  editor.put(at, 1)
}

/** Anchors in rows and columns, in a table that starts with how many rows it has. */
const settleRows = (editor: Editor, at: number, columns: number): void => {
  const { bytes } = editor
  const count = u16(bytes, at) * columns
  if (!fits(bytes, at + 2, count, 2) || !editor.isNew(at)) return
  for (let i = 0; i < count; i++) settleAnchor(editor, at, u16(bytes, at + 2 + i * 2))
}

const settleMarks = (editor: Editor, at: number, type: number): void => {
  const { bytes } = editor
  if (u16(bytes, at) !== 1) return
  const classes = u16(bytes, at + 6)
  const marks = at + u16(bytes, at + 8)
  const bases = at + u16(bytes, at + 10)
  for (let i = 0; i < u16(bytes, marks) && fits(bytes, marks + 2, i + 1, 4); i++) {
    settleAnchor(editor, marks, u16(bytes, marks + 4 + i * 4))
  }
  if (type !== 5) return settleRows(editor, bases, classes)
  for (let i = 0; i < u16(bytes, bases) && fits(bytes, bases + 2, i + 1, 2); i++) {
    settleRows(editor, bases + u16(bytes, bases + 2 + i * 2), classes)
  }
}

const settleCursive = (editor: Editor, at: number): void => {
  const { bytes } = editor
  const count = u16(bytes, at + 4) * 2
  if (!fits(bytes, at + 6, count, 2)) return
  for (let i = 0; i < count; i++) settleAnchor(editor, at, u16(bytes, at + 6 + i * 2))
}

const settleSubtable = (editor: Editor, at: number, type: number): void => {
  if (!editor.isNew(at)) return
  switch (type) {
    case 1:
      return settleSingle(editor, at)
    case 2:
      return settlePairs(editor, at)
    case 3:
      // An entry and an exit for each glyph
      return u16(editor.bytes, at) === 1 ? settleCursive(editor, at) : undefined
    case 4:
    case 5:
    case 6:
      return settleMarks(editor, at, type)
  }
}

const extension = 9

const settlePositions = (table: Uint8Array, delta: Delta): Uint8Array => {
  const editor = new Editor(table, delta)
  const { bytes } = editor
  const lookups = u16(bytes, 8)
  if (lookups === 0) return bytes
  for (let i = 0; i < u16(bytes, lookups); i++) {
    const at = lookups + u16(bytes, lookups + 2 + i * 2)
    const type = u16(bytes, at)
    if (!fits(bytes, at + 6, u16(bytes, at + 4), 2) || !editor.isNew(at)) continue
    for (let k = 0; k < u16(bytes, at + 4); k++) {
      const subtable = at + u16(bytes, at + 6 + k * 2)
      if (type === extension) settleSubtable(editor, subtable + u32(bytes, subtable + 4), u16(bytes, subtable + 2))
      else settleSubtable(editor, subtable, type)
    }
  }
  return bytes
}

/** Where the cursor goes inside ligatures. */
const settleCarets = (table: Uint8Array, delta: Delta): Uint8Array => {
  const editor = new Editor(table, delta)
  const { bytes } = editor
  const list = u16(bytes, 8)
  if (list === 0) return bytes
  for (let i = 0; i < u16(bytes, list + 2) && fits(bytes, list + 4, i + 1, 2); i++) {
    const glyph = list + u16(bytes, list + 4 + i * 2)
    if (!editor.isNew(glyph)) continue
    for (let k = 0; k < u16(bytes, glyph) && fits(bytes, glyph + 2, k + 1, 2); k++) {
      const caret = glyph + u16(bytes, glyph + 2 + k * 2)
      if (u16(bytes, caret) !== 3) continue
      editor.add(caret + 2, editor.amount(caret, u16(bytes, caret + 4)))
      editor.put(caret, 1)
    }
  }
  return bytes
}

/** Where lines of other scripts sit, and how far their letters reach. */
const settleBaselines = (table: Uint8Array, place: Place): Uint8Array => {
  const store = u32(table, 8)
  const editor = new Editor(table, store === 0 ? () => 0 : readStore(table, store, place))
  const { bytes } = editor
  const settleCoordinate = (base: number, offset: number): void => {
    const at = base + offset
    if (offset === 0 || u16(bytes, at) !== 3) return
    editor.add(at + 2, editor.amount(at, u16(bytes, at + 4)))
    editor.put(at, 1)
  }
  const settleReach = (base: number, offset: number): void => {
    const at = base + offset
    if (offset === 0 || !editor.isNew(at)) return
    for (const field of [0, 2]) settleCoordinate(at, u16(bytes, at + field))
    for (let i = 0; i < u16(bytes, at + 4) && fits(bytes, at + 6, i + 1, 8); i++) {
      for (const field of [4, 6]) settleCoordinate(at, u16(bytes, at + 6 + i * 8 + field))
    }
  }
  for (const axis of [u16(bytes, 4), u16(bytes, 6)]) {
    const scripts = axis + u16(bytes, axis + 2)
    if (axis === 0 || scripts === axis) continue
    for (let i = 0; i < u16(bytes, scripts) && fits(bytes, scripts + 2, i + 1, 6); i++) {
      const script = scripts + u16(bytes, scripts + 2 + i * 6 + 4)
      const values = script + u16(bytes, script)
      if (!editor.isNew(script)) continue
      if (values !== script && editor.isNew(values)) {
        for (let k = 0; k < u16(bytes, values + 2) && fits(bytes, values + 4, k + 1, 2); k++) {
          settleCoordinate(values, u16(bytes, values + 4 + k * 2))
        }
      }
      settleReach(script, u16(bytes, script + 2))
      for (let k = 0; k < u16(bytes, script + 4) && fits(bytes, script + 6, k + 1, 6); k++) {
        settleReach(script, u16(bytes, script + 6 + k * 6 + 4))
      }
    }
  }
  // Without the store
  bytes[3] = 0
  return bytes
}

/** How long the parameters of a feature are. */
const paramsLength = (tag: string, bytes: Uint8Array, at: number): number =>
  tag === "size" ? 10 : Str.startsWith("ss")(tag) ? 4 : Str.startsWith("cv")(tag) ? 14 + u16(bytes, at + 12) * 3 : 0

const word = (value: number): Uint8Array => new Uint8Array([value >> 8, value])

/** Gives each feature the lookups it has at the place of a font, for good. */
const settleFeatures = (bytes: Uint8Array, table: LayoutTable | undefined, font: ShapingFont): Uint8Array => {
  if (u16(bytes, 0) === 2 && (font.varied.delta !== undefined || u32(bytes, 13) !== 0)) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: "A variable font with layout tables of version 2 cannot be made plain" })
    })
  }
  if (u16(bytes, 0) !== 1 || u16(bytes, 2) === 0) return bytes
  const settled = new Uint8Array(bytes)
  settled[3] = 0
  if (table === undefined || table.variationAt(font.varied) < 0) return settled
  const list = u16(bytes, 6)
  const records: Array<Uint8Array> = [word(table.featureTags.length)]
  const features: Array<Uint8Array> = []
  let at = 2 + table.featureTags.length * 6
  for (const [i, tag] of table.featureTags.entries()) {
    const lookups = table.lookupsOf(i, font.varied)
    const feature = list + u16(bytes, list + 2 + i * 6 + 4)
    const params = u16(bytes, feature)
    const length = params === 0 ? 0 : paramsLength(tag, bytes, feature + params)
    const own = Bytes.concat([
      word(length === 0 ? 0 : 4 + lookups.length * 2),
      word(lookups.length),
      ...Arr.map(lookups, word),
      bytes.slice(feature + params, feature + params + length)
    ])
    records.push(bytes.slice(list + 2 + i * 6, list + 6 + i * 6), word(at))
    features.push(own)
    at += own.length
  }
  const [scripts, lookups] = [u16(bytes, 4), u16(bytes, 8)]
  // The new list goes first, and moves all else down
  if (Math.max(at, scripts + at, lookups + at) > 0xffff) {
    throw OfficeError.make({ reason: Unsupported.make({ message: "The features of the variable font are too large" }) })
  }
  return Bytes.concat([
    new Uint8Array([0, 1, 0, 0]),
    word(scripts === 0 ? 0 : scripts + at),
    word(10),
    word(lookups === 0 ? 0 : lookups + at),
    ...records,
    ...features,
    bytes.subarray(10)
  ])
}

/** The layout tables that differ at the place of a font. */
export const placeLayout = (font: ShapingFont): ReadonlyMap<string, Uint8Array> => {
  const { face, varied } = font
  const { delta } = varied
  const out = new Map<string, Uint8Array>()
  const base = face.tables.get("BASE")
  if (base !== undefined && u16(base, 0) === 1 && u16(base, 2) === 1) {
    out.set("BASE", settleBaselines(base, varied.place))
  }
  const gdef = face.tables.get("GDEF")
  const gsub = face.tables.get("GSUB")
  const gpos = face.tables.get("GPOS")
  if (gdef !== undefined && u16(gdef, 0) === 1 && u16(gdef, 2) === 3) {
    const settled = delta === undefined ? new Uint8Array(gdef) : settleCarets(gdef, delta)
    // Without the store of variations, which is the last thing in the header
    settled[3] = 2
    out.set("GDEF", settled)
  }
  if (gsub !== undefined) out.set("GSUB", settleFeatures(gsub, face.gsub, font))
  if (gpos !== undefined) {
    const moved = delta === undefined || u16(gpos, 0) !== 1 ? gpos : settlePositions(gpos, delta)
    out.set("GPOS", settleFeatures(moved, face.gpos, font))
  }
  return out
}
