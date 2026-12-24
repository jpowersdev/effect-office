/**
 * What shaping asks of a font: glyphs for characters, how far glyphs go, how large they are,
 * and the rules for them.
 *
 * @internal
 */
import { saturate } from "./buffer.ts"
import { type CharacterMap, readCharacterMap } from "./characterMap.ts"
import { type Box, charstringBoxes, emptyBox } from "./charstringBoxes.ts"
import { type Definitions, readDefinitions } from "./definitions.ts"
import { LayoutTable, type Varied } from "./layoutTable.ts"
import type { GlyphDefinitions } from "./lookupContext.ts"
import { rememberNumber } from "./memo.ts"
import { type Extents, Scale } from "./scale.ts"
import { type Bytes, fits, i16, tagAt, u16, u32, u8 } from "./tables.ts"
import {
  type AxisValue,
  type Delta,
  mappedDelta,
  type Place,
  placeOf,
  pointChanges,
  readStore,
  spreadChange
} from "./variations.ts"

/** The font of a file at an index, by the tags of its tables. */
export const fontTables = (bytes: Bytes, index = 0): ReadonlyMap<string, Bytes> => {
  const start = tagAt(bytes, 0) === "ttcf" ? u32(bytes, 12 + index * 4) : 0
  const tables = new Map<string, Bytes>()
  for (let i = 0; i < u16(bytes, start + 4); i++) {
    const record = start + 12 + i * 16
    const at = u32(bytes, record + 8)
    const length = u32(bytes, record + 12)
    const tag = tagAt(bytes, record)
    if (record + 16 <= bytes.length && at + length <= bytes.length && !tables.has(tag)) {
      tables.set(tag, bytes.subarray(at, at + length))
    }
  }
  return tables
}

export interface Outline {
  readonly ends: ReadonlyArray<number>
  /** The flags of each point, of which the first bit says that it is on the curve. */
  readonly flags: ReadonlyArray<number>
  readonly x: ReadonlyArray<number>
  readonly y: ReadonlyArray<number>
}

/** The parts of a font that do not depend on its size or variation. */
export class Face {
  readonly tables: ReadonlyMap<string, Bytes>
  readonly unitsPerEm: number
  readonly glyphCount: number
  readonly characters: CharacterMap
  readonly definitions: Definitions
  readonly gsub: LayoutTable | undefined
  readonly gpos: LayoutTable | undefined

  constructor(tables: ReadonlyMap<string, Bytes>) {
    this.tables = tables
    const head = tables.get("head")
    const maxp = tables.get("maxp")
    this.unitsPerEm = (head === undefined ? 0 : u16(head, 18)) || 1000
    this.glyphCount = maxp === undefined ? 0 : u16(maxp, 4)
    this.characters = readCharacterMap(tables.get("cmap"), tables.get("OS/2"))
    const gsub = tables.get("GSUB")
    const gpos = tables.get("GPOS")
    this.gsub = gsub === undefined || u16(gsub, 0) === 0 ? undefined : new LayoutTable(gsub, false)
    this.gpos = gpos === undefined || u16(gpos, 0) === 0 ? undefined : new LayoutTable(gpos, true)
    this.definitions = readDefinitions(tables.get("GDEF"), gsub, gpos)
  }

  /** Where the outline of a glyph is in `glyf`, or `undefined` in a font without it. */
  outlineOf(glyph: number): readonly [start: number, end: number] | undefined {
    const head = this.tables.get("head")
    const loca = this.tables.get("loca")
    const glyf = this.tables.get("glyf")
    if (head === undefined || loca === undefined || glyf === undefined) return undefined
    const long = i16(head, 50) !== 0
    if (!fits(loca, 0, glyph + 2, long ? 4 : 2)) return undefined
    const start = long ? u32(loca, glyph * 4) : u16(loca, glyph * 2) * 2
    const end = long ? u32(loca, glyph * 4 + 4) : u16(loca, glyph * 2 + 2) * 2
    return start >= end || end > glyf.length ? [0, 0] : [start, end]
  }
}

export const compositeFlags = { words: 1, scale: 8, more: 0x20, scales: 0x40, matrix: 0x80 } as const

/** How many points `gvar` counts for a glyph, without those it adds for the metrics. */
const countPoints = (glyf: Bytes, start: number, end: number): number => {
  const contours = start >= end ? 0 : i16(glyf, start)
  if (contours === 0) return 0
  if (contours > 0) return u16(glyf, start + 10 + (contours - 1) * 2) + 1
  let at = start + 10
  let parts = 0
  while (at + 4 <= end) {
    const flags = u16(glyf, at)
    parts++
    at += 4 + ((flags & compositeFlags.words) !== 0 ? 4 : 2)
    if ((flags & compositeFlags.scale) !== 0) at += 2
    else if ((flags & compositeFlags.scales) !== 0) at += 4
    else if ((flags & compositeFlags.matrix) !== 0) at += 8
    if ((flags & compositeFlags.more) === 0) break
  }
  return parts
}

export const readOutline = (glyf: Bytes, start: number, end: number): Outline | undefined => {
  const contours = i16(glyf, start)
  if (contours <= 0) return undefined
  const ends: Array<number> = []
  for (let i = 0; i < contours; i++) ends.push(u16(glyf, start + 10 + i * 2))
  const count = ends[contours - 1]! + 1
  let at = start + 10 + contours * 2
  at += 2 + u16(glyf, at)
  const flags: Array<number> = []
  while (flags.length < count && at < end) {
    const flag = u8(glyf, at++)
    let run = (flag & 8) === 0 ? 1 : 1 + u8(glyf, at++)
    while (run-- > 0 && flags.length < count) flags.push(flag)
  }
  if (flags.length !== count) return undefined
  const read = (short: number, same: number): Array<number> => {
    const values: Array<number> = []
    let value = 0
    for (const flag of flags) {
      if ((flag & short) !== 0) value += (flag & same) === 0 ? -u8(glyf, at++) : u8(glyf, at++)
      else if ((flag & same) === 0) {
        value += i16(glyf, at)
        at += 2
      }
      values.push(value)
    }
    return values
  }
  const x = read(2, 0x10)
  const y = read(4, 0x20)
  return { ends, flags, x, y }
}

type Line = readonly [ascender: number, descender: number]

/** How far lines reach above and below the baseline, from the first place that says. */
const readLine = (hhea: Bytes | undefined, os2: Bytes | undefined): Line => {
  const usual: Line = hhea === undefined ? [0, 0] : [i16(hhea, 4), i16(hhea, 6)]
  if (os2 === undefined || os2.length < 78) return usual
  const typographic: Line = [i16(os2, 68), i16(os2, 70)]
  if ((u16(os2, 62) & 0x80) !== 0) return typographic
  if (usual[0] !== 0 || usual[1] !== 0) return usual
  return typographic[0] !== 0 || typographic[1] !== 0 ? typographic : [u16(os2, 74), 0 - u16(os2, 76)]
}

export interface FontOptions {
  /** How many units an em has across and down. By default as many as in the font. */
  readonly size?: readonly [x: number, y: number] | undefined
  readonly axes?: ReadonlyArray<AxisValue> | undefined
}

const pointsForMetrics = 4

/** A font at a size and a place in its design space. */
export class ShapingFont {
  readonly face: Face
  readonly scale: Scale
  readonly place: Place | undefined
  readonly definitions: GlyphDefinitions
  readonly varied: Varied
  /** The box around a glyph with colors of its own, which its outline says nothing about. */
  colorBox: ((glyph: number) => Box | undefined) | undefined
  private readonly ascender: number
  private readonly descender: number

  constructor(face: Face, options?: FontOptions) {
    this.face = face
    const [x, y] = options?.size ?? [face.unitsPerEm, face.unitsPerEm]
    this.scale = new Scale(x, y, face.unitsPerEm)
    const { tables } = face
    this.place = placeOf(tables.get("fvar"), tables.get("avar"), options?.axes ?? [])
    this.definitions = face.definitions.at(this.place)
    // Rules may also depend on the default place
    this.varied = { place: this.place ?? [], delta: this.definitions.delta }
    const line = readLine(tables.get("hhea"), tables.get("OS/2"))
    this.ascender = line[0] + this.metricDelta("hasc")
    this.descender = line[1] + this.metricDelta("hdsc")
  }

  private readonly stores = new Map<string, Delta>()
  private storeOf(tag: string, bytes: Bytes, at: number, place: Place): Delta {
    let store = this.stores.get(tag)
    if (store === undefined) {
      store = readStore(bytes, at, place)
      this.stores.set(tag, store)
    }
    return store
  }
  private metricDelta(tag: string): number {
    const bytes = this.face.tables.get("MVAR")
    if (this.place === undefined || bytes === undefined) return 0
    const size = u16(bytes, 6)
    const store = u16(bytes, 10)
    if (size < 8 || store === 0) return 0
    for (let i = 0; i < u16(bytes, 8); i++) {
      const at = 12 + i * size
      if (tagAt(bytes, at) === tag) {
        return this.storeOf("MVAR", bytes, store, this.place)(u16(bytes, at + 4), u16(bytes, at + 6))
      }
    }
    return 0
  }

  glyph(code: number): number {
    return this.face.characters.glyph(code)
  }
  hasGlyph(code: number): boolean {
    return this.face.characters.glyph(code) !== 0
  }

  readonly hAdvance = rememberNumber((glyph) => this.scale.clampX(this.readAdvance(glyph)))
  private readAdvance(glyph: number): number {
    const { glyphCount, tables, unitsPerEm } = this.face
    if (glyphCount > 0 && glyph >= glyphCount) return 0
    const hmtx = tables.get("hmtx")
    const hhea = tables.get("hhea")
    const count = hhea === undefined ? 0 : u16(hhea, 34)
    if (hmtx === undefined || count === 0) return this.scale.x(unitsPerEm >> 1)
    const advance = u16(hmtx, Math.min(glyph, count - 1) * 4)
    if (this.place === undefined) return this.scale.x(advance)
    return this.scale.xFrom(Math.max(advance + this.advanceDelta(glyph, this.place), 0))
  }
  private advanceDelta(glyph: number, place: Place): number {
    const { tables } = this.face
    const hvar = tables.get("HVAR")
    if (hvar !== undefined) {
      return mappedDelta(hvar, u32(hvar, 8), this.storeOf("HVAR", hvar, u32(hvar, 4), place), glyph)
    }
    const gvar = tables.get("gvar")
    const glyf = tables.get("glyf")
    const outline = this.face.outlineOf(glyph)
    if (gvar === undefined || glyf === undefined || outline === undefined) return 0
    const count = countPoints(glyf, outline[0], outline[1])
    let delta = 0
    for (const { part, points, x } of pointChanges(gvar, glyph, count + pointsForMetrics, place)) {
      const amountOf = (point: number): number => x[points === undefined ? point : points.lastIndexOf(point)] ?? 0
      delta += (amountOf(count + 1) - amountOf(count)) * part
    }
    return delta
  }

  private verticalMetrics(): { readonly bytes: Bytes; readonly count: number } | undefined {
    const vhea = this.face.tables.get("vhea")
    const bytes = this.face.tables.get("vmtx")
    const count = vhea === undefined ? 0 : u16(vhea, 34)
    return bytes === undefined || count === 0 ? undefined : { bytes, count }
  }
  private verticalDelta(map: number, glyph: number, isOptional: boolean): number {
    const vvar = this.face.tables.get("VVAR")
    if (vvar === undefined || this.place === undefined) return 0
    const at = u32(vvar, map)
    if (at === 0 && isOptional) return 0
    return mappedDelta(vvar, at, this.storeOf("VVAR", vvar, u32(vvar, 4), this.place), glyph)
  }
  /** How far a glyph goes in vertical text, which is down and so below 0. */
  vAdvance(glyph: number): number {
    const metrics = this.verticalMetrics()
    if (metrics === undefined) return saturate(this.scale.yFrom(this.descender) - this.scale.yFrom(this.ascender))
    const advance = u16(metrics.bytes, Math.min(glyph, metrics.count - 1) * 4)
    return 0 - this.scale.clampY(
      this.place === undefined
        ? this.scale.y(advance)
        : this.scale.yFrom(Math.max(advance + this.verticalDelta(8, glyph, false), 0))
    )
  }
  /** Where a glyph hangs from in vertical text, from its origin on the baseline. */
  vOrigin(glyph: number): readonly [x: number, y: number] {
    return [Math.trunc(this.hAdvance(glyph) / 2), this.vOriginY(glyph)]
  }
  private vOriginY(glyph: number): number {
    const { scale } = this
    const vorg = this.face.tables.get("VORG")
    if (vorg !== undefined && vorg.length >= 6) {
      let origin = i16(vorg, 4)
      let low = 0
      let high = u16(vorg, 6)
      while (low < high) {
        const middle = (low + high) >> 1
        const own = u16(vorg, 8 + middle * 4)
        if (own === glyph) {
          origin = i16(vorg, 8 + middle * 4 + 2)
          break
        }
        if (own < glyph) low = middle + 1
        else high = middle
      }
      return scale.yFrom(origin + this.verticalDelta(20, glyph, true))
    }
    const metrics = this.verticalMetrics()
    const outline = this.face.outlineOf(glyph)
    const glyf = this.face.tables.get("glyf")
    if (metrics !== undefined && outline !== undefined && glyf !== undefined) {
      const { bytes, count } = metrics
      const at = glyph < count ? glyph * 4 + 2 : count * 4 + (glyph - count) * 2
      if (at + 2 <= bytes.length) {
        // HarfBuzz hangs a glyph without an outline from the baseline, also one that has a picture above it
        const top = outline[0] === outline[1] ? this.colorBox?.(glyph)?.yMax ?? 0 : i16(glyf, outline[0] + 8)
        return scale.yFrom(top + i16(bytes, at) + this.topDelta(glyph, glyf, outline))
      }
    }
    const extents = this.extents(glyph)
    const ascender = scale.yFrom(this.ascender)
    if (extents === undefined) return ascender
    return extents.y + (saturate(saturate(ascender - scale.yFrom(this.descender)) + extents.height) >> 1)
  }
  /** How a variation moves the point above a glyph. */
  private topDelta(glyph: number, glyf: Bytes, [start, end]: readonly [number, number]): number {
    const gvar = this.face.tables.get("gvar")
    if (gvar === undefined || this.place === undefined || start === end) return 0
    const count = countPoints(glyf, start, end)
    let delta = 0
    for (const { part, points, y } of pointChanges(gvar, glyph, count + pointsForMetrics, this.place)) {
      delta += (y[points === undefined ? count + 2 : points.lastIndexOf(count + 2)] ?? 0) * part
    }
    return delta
  }

  /** The box around the ink of a glyph. */
  extents(glyph: number): Extents | undefined {
    const box = this.colorBox?.(glyph) ?? this.outlineBox(glyph)
    if (box === undefined) return undefined
    const { xMax, xMin, yMax, yMin } = box
    return this.scale.extents({ x: xMin, y: yMax, width: xMax - xMin, height: yMin - yMax })
  }
  private sideBearing(glyph: number): number {
    const hmtx = this.face.tables.get("hmtx")
    const hhea = this.face.tables.get("hhea")
    if (hmtx === undefined || hhea === undefined) return 0
    const count = u16(hhea, 34)
    const at = glyph < count ? glyph * 4 + 2 : count * 4 + (glyph - count) * 2
    return at + 2 <= hmtx.length ? i16(hmtx, at) : 0
  }
  private charstrings: ((glyph: number) => Box | undefined) | undefined
  /** The box around the outline of a glyph. */
  outlineBox(glyph: number): Box | undefined {
    const { tables } = this.face
    const outline = this.face.outlineOf(glyph)
    const glyf = tables.get("glyf")
    if (glyf === undefined) {
      this.charstrings ??= charstringBoxes(tables, this.face.unitsPerEm, this.place)
      return this.charstrings(glyph)
    }
    if (outline === undefined) return undefined
    const [start, end] = outline
    if (start === end) return emptyBox
    const gvar = tables.get("gvar")
    const points = this.place === undefined || gvar === undefined ? undefined : readOutline(glyf, start, end)
    if (points === undefined || this.place === undefined || gvar === undefined) {
      if (i16(glyf, start) === 0) return emptyBox
      // As in HarfBuzz, `hmtx` says where the ink starts
      const xMin = this.sideBearing(glyph)
      const [bottom, top] = [i16(glyf, start + 4), i16(glyf, start + 8)]
      return {
        xMin,
        yMin: Math.min(bottom, top),
        xMax: xMin + Math.abs(i16(glyf, start + 6) - i16(glyf, start + 2)),
        yMax: Math.max(bottom, top)
      }
    }
    const x = [...points.x]
    const y = [...points.y]
    for (const change of pointChanges(gvar, glyph, x.length + pointsForMetrics, this.place)) {
      const across = change.points === undefined
        ? change.x
        : spreadChange(points.x, points.ends, change.points, change.x)
      const up = change.points === undefined ? change.y : spreadChange(points.y, points.ends, change.points, change.y)
      for (let i = 0; i < x.length; i++) {
        x[i]! += (across[i] ?? 0) * change.part
        y[i]! += (up[i] ?? 0) * change.part
      }
    }
    let box: Box | undefined
    for (let i = 0; i < x.length; i++) {
      const [left, up] = [x[i]!, y[i]!]
      box = box === undefined ? { xMin: left, yMin: up, xMax: left, yMax: up } : {
        xMin: Math.min(box.xMin, left),
        yMin: Math.min(box.yMin, up),
        xMax: Math.max(box.xMax, left),
        yMax: Math.max(box.yMax, up)
      }
    }
    return box ?? emptyBox
  }
}
