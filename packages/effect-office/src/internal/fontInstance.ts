/**
 * Turns a variable font into a plain one, as it is at one place in its design space.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Rec from "effect/Record"
import * as Str from "effect/String"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import { writeCff } from "./cffSubset.ts"
import { writeColr } from "./colorGlyphs/colr.ts"
import { renamed } from "./fontNames.ts"
import { type Box, placeGlyphs, placeValues } from "./glyphInstance.ts"
import { placeLayout } from "./layoutInstance.ts"
import { readCff2 } from "./render/outlines.ts"
import { ShapingFont } from "./shaping/font.ts"
import { roundUp } from "./shaping/scale.ts"
import { fits, i16, i32, tagAt, u16, u32 } from "./shaping/tables.ts"
import { type Place, readRegions, readStore } from "./shaping/variations.ts"
import { allNames, type ParsedFont } from "./ttf.ts"

export interface FontAxis {
  readonly tag: string
  readonly name: string
  readonly min: number
  readonly default: number
  readonly max: number
  readonly hidden: boolean
}

export interface FontStyle {
  readonly name: string
  readonly values: Readonly<Record<string, number>>
}

interface NamedStyle extends FontStyle {
  readonly postScriptName: string | undefined
}

interface Variations {
  readonly axes: ReadonlyArray<FontAxis>
  readonly styles: ReadonlyArray<NamedStyle>
}

const unsupported = (message: string) => OfficeError.make({ reason: Unsupported.make({ message }) })

const fixed = (bytes: Uint8Array, at: number): number => i32(bytes, at) / 65536

/** The axes along which a font varies, and the styles it has names for. */
export const readVariations = (font: ParsedFont): Variations => {
  const fvar = font.shaping.face.tables.get("fvar")
  if (fvar === undefined) return { axes: [], styles: [] }
  const [start, count, size] = [u16(fvar, 4), u16(fvar, 8), u16(fvar, 10)]
  if (size < 20 || !fits(fvar, start, count, size)) return { axes: [], styles: [] }
  const names = allNames(font)
  if (count === 0) return { axes: [], styles: [] }
  const axes = Arr.makeBy(count, (i): FontAxis => {
    const at = start + i * size
    const tag = tagAt(fvar, at)
    const middle = fixed(fvar, at + 8)
    return {
      tag,
      name: names.get(u16(fvar, at + 18)) ?? tag,
      min: Math.min(fixed(fvar, at + 4), middle),
      default: middle,
      max: Math.max(fixed(fvar, at + 12), middle),
      hidden: (u16(fvar, at + 16) & 1) !== 0
    }
  })
  const [styleCount, styleSize] = [u16(fvar, 12), u16(fvar, 14)]
  const first = start + count * size
  const styles: Array<NamedStyle> = []
  if (styleSize < 4 + count * 4 || !fits(fvar, first, styleCount, styleSize)) return { axes, styles }
  for (let i = 0; i < styleCount; i++) {
    const at = first + i * styleSize
    const name = names.get(u16(fvar, at))
    if (name === undefined) continue
    styles.push({
      name,
      values: Rec.fromEntries(Arr.map(axes, ({ tag }, k) => [tag, fixed(fvar, at + 4 + k * 4)])),
      postScriptName: styleSize >= 6 + count * 4 ? names.get(u16(fvar, at + 4 + count * 4)) : undefined
    })
  }
  return { axes, styles }
}

const checkValues = (axes: ReadonlyArray<FontAxis>, values: Readonly<Record<string, number>>): void => {
  for (const [tag, value] of Rec.toEntries(values)) {
    const axis = Arr.findFirst(axes, (axis) => axis.tag === tag)
    if (Option.isNone(axis)) {
      throw unsupported(
        axes.length === 0
          ? `The font has no axis "${tag}": it is not a variable font`
          : `The font has no axis "${tag}", only ${Arr.join(Arr.map(axes, (axis) => `"${axis.tag}"`), ", ")}`
      )
    }
    const { max, min } = axis.value
    if (!Num.between(value, { minimum: min, maximum: max })) {
      throw unsupported(`The axis "${tag}" of the font goes from ${min} to ${max}, not to ${value}`)
    }
  }
}

type Tables = Map<string, Uint8Array>

/** A table that is changed in place, with numbers at places that may be past its end. */
const editor = (tables: Tables, tag: string) => {
  const table = tables.get(tag)
  if (table === undefined) return { has: () => false, i16: () => 0, put: () => {}, put32: () => {} }
  const copy = new Uint8Array(table)
  tables.set(tag, copy)
  const view = new DataView(copy.buffer)
  const has = (at: number): boolean => at + 2 <= copy.length
  return {
    has,
    i16: (at: number): number => i16(copy, at),
    put: (at: number, value: number): void => {
      if (has(at)) view.setUint16(at, value & 0xffff)
    },
    put32: (at: number, value: number): void => {
      if (at + 4 <= copy.length) view.setInt32(at, value)
    }
  }
}

/** The numbers in other tables that `MVAR` changes, by its tags. */
const metrics: Readonly<Record<string, ReadonlyArray<readonly [table: string, at: number]>>> = {
  hasc: [["OS/2", 68], ["hhea", 4]],
  hdsc: [["OS/2", 70], ["hhea", 6]],
  hlgp: [["OS/2", 72], ["hhea", 8]],
  hcla: [["OS/2", 74]],
  hcld: [["OS/2", 76]],
  vasc: [["vhea", 4]],
  vdsc: [["vhea", 6]],
  vlgp: [["vhea", 8]],
  hcrs: [["hhea", 18]],
  hcrn: [["hhea", 20]],
  hcof: [["hhea", 22]],
  vcrs: [["vhea", 18]],
  vcrn: [["vhea", 20]],
  vcof: [["vhea", 22]],
  xhgt: [["OS/2", 86]],
  cpht: [["OS/2", 88]],
  sbxs: [["OS/2", 10]],
  sbys: [["OS/2", 12]],
  sbxo: [["OS/2", 14]],
  sbyo: [["OS/2", 16]],
  spxs: [["OS/2", 18]],
  spys: [["OS/2", 20]],
  spxo: [["OS/2", 22]],
  spyo: [["OS/2", 24]],
  strs: [["OS/2", 26]],
  stro: [["OS/2", 28]],
  undo: [["post", 8]],
  unds: [["post", 10]]
}

const placeMetrics = (tables: Tables, place: Place): void => {
  const mvar = tables.get("MVAR")
  if (mvar === undefined) return
  const [size, count, store] = [u16(mvar, 6), u16(mvar, 8), u16(mvar, 10)]
  if (size < 8 || store === 0) return
  const delta = readStore(mvar, store, place)
  for (let i = 0; i < count; i++) {
    const at = 12 + i * size
    const amount = delta(u16(mvar, at + 4), u16(mvar, at + 6))
    if (amount === 0) continue
    for (const [tag, field] of metrics[tagAt(mvar, at)] ?? []) {
      const table = editor(tables, tag)
      table.put(field, roundUp(table.i16(field) + amount))
    }
  }
}

/** How far a glyph goes, and where its ink starts. */
interface Space {
  readonly advance: number
  readonly bearing: number
  /** How far the ink goes, or `undefined` for a glyph without any. */
  readonly ink: number | undefined
}

/** Writes `hmtx` or `vmtx`, with the largest and smallest of its numbers in the table before it. */
const writeSpaces = (tables: Tables, headTag: string, tag: string, spaces: ReadonlyArray<Space>): void => {
  // Glyphs at the end that go as far as the one before do not say so again
  let count = spaces.length
  while (count > 1 && spaces[count - 1]!.advance === spaces[count - 2]!.advance) count--
  const out = new Uint8Array(count * 4 + (spaces.length - count) * 2)
  const view = new DataView(out.buffer)
  let [most, start, end, reach] = [0, Infinity, Infinity, -Infinity]
  for (const [i, { advance, bearing, ink }] of spaces.entries()) {
    if (i < count) {
      view.setUint16(i * 4, advance)
      view.setInt16(i * 4 + 2, bearing)
    } else view.setInt16(count * 4 + (i - count) * 2, bearing)
    most = Math.max(most, advance)
    if (ink === undefined) continue
    start = Math.min(start, bearing)
    end = Math.min(end, advance - bearing - ink)
    reach = Math.max(reach, bearing + ink)
  }
  tables.set(tag, out)
  if (tag === "hmtx") {
    const wide = Arr.filter(Arr.map(spaces, ({ advance }) => advance), (advance) => advance > 0)
    if (wide.length > 0) editor(tables, "OS/2").put(2, Math.round(Num.sumAll(wide) / wide.length))
  }
  const head = editor(tables, headTag)
  head.put(10, most)
  if (Number.isFinite(start)) { for (const [i, value] of [start, end, reach].entries()) head.put(12 + i * 2, value) }
  head.put(34, count)
}

/** Writes where glyphs hang from in vertical text, for a font whose glyphs differ in it. */
const placeOrigins = (tables: Tables, font: ShapingFont, count: number): void => {
  const vorg = tables.get("VORG")
  const vvar = tables.get("VVAR")
  if (vorg === undefined || vvar === undefined || u32(vvar, 20) === 0) return
  const usual = i16(vorg, 4)
  const own = Arr.filter(Arr.makeBy(count, (glyph) => [glyph, font.vOrigin(glyph)[1]] as const), ([, y]) => y !== usual)
  const out = new Uint8Array(8 + own.length * 4)
  const view = new DataView(out.buffer)
  out.set(vorg.subarray(0, 6))
  view.setUint16(6, own.length)
  for (const [i, [glyph, y]] of own.entries()) {
    view.setUint16(8 + i * 4, glyph)
    view.setInt16(10 + i * 4, y)
  }
  tables.set("VORG", out)
}

const hasVertical = (tables: Tables): boolean =>
  tables.has("vmtx") && u16(tables.get("vhea") ?? new Uint8Array(0), 34) > 0

const placeOutlines = (tables: Tables, font: ShapingFont, place: Place): void => {
  const count = font.face.glyphCount
  const read = placeGlyphs(font, place)
  const glyphs = Arr.makeBy(count, read)
  let size = 0
  for (const { bytes } of glyphs) size += (bytes.length + 3) & ~3
  // A font whose glyphs are all empty still has to have the table
  const glyf = new Uint8Array(Math.max(size, 4))
  const loca = new Uint8Array((count + 1) * 4)
  const view = new DataView(loca.buffer)
  let at = 0
  for (const [i, { bytes }] of glyphs.entries()) {
    view.setUint32(i * 4, at)
    glyf.set(bytes, at)
    at += (bytes.length + 3) & ~3
  }
  view.setUint32(count * 4, at)
  tables.set("glyf", glyf)
  tables.set("loca", loca)
  const vertical = hasVertical(tables)
  writeSpaces(
    tables,
    "hhea",
    "hmtx",
    Arr.map(glyphs, ({ box, left }, i) => ({
      advance: font.hAdvance(i),
      bearing: box === undefined ? 0 : box[0] - left,
      ink: box === undefined ? undefined : box[2] - box[0]
    }))
  )
  if (vertical) {
    writeSpaces(
      tables,
      "vhea",
      "vmtx",
      Arr.map(glyphs, ({ box, top }, i) => ({
        advance: -font.vAdvance(i),
        bearing: box === undefined ? 0 : top - box[3],
        ink: box === undefined ? undefined : box[3] - box[1]
      }))
    )
  }
  const head = editor(tables, "head")
  head.put(50, 1)
  if (Arr.some(glyphs, ({ left }) => left !== 0)) head.put(16, head.i16(16) & ~2)
  putBox(tables, Arr.flatMap(glyphs, ({ box }) => box === undefined ? [] : [box]))
  const [cvt, cvar] = [tables.get("cvt "), tables.get("cvar")]
  if (cvt !== undefined && cvar !== undefined) tables.set("cvt ", placeValues(cvt, cvar, place.length, place))
}

const putBox = (tables: Tables, boxes: ReadonlyArray<Box>): void => {
  if (boxes.length === 0) return
  let [xMin, yMin, xMax, yMax] = boxes[0]!
  for (const box of boxes) {
    xMin = Math.min(xMin, box[0])
    yMin = Math.min(yMin, box[1])
    xMax = Math.max(xMax, box[2])
    yMax = Math.max(yMax, box[3])
  }
  const head = editor(tables, "head")
  for (const [i, value] of [xMin, yMin, xMax, yMax].entries()) head.put(36 + i * 2, value)
}

// Glyphs of a damaged font can share a long outline
const maxNumbers = 1 << 26

/** Draws the glyphs of `CFF2`, which only variable fonts have, as `CFF`, which every reader knows. */
const placePrograms = (tables: Tables, font: ShapingFont, name: string): void => {
  const cff2 = tables.get("CFF2")!
  const drawn = readCff2(cff2)
  if (drawn === undefined) throw unsupported("The outlines of the variable font are damaged")
  const { partsOf } = drawn.store === undefined
    ? { partsOf: () => [] }
    : readRegions(cff2, drawn.store, font.place ?? [])
  const count = font.face.glyphCount
  let work = 0
  const outline = (glyph: number) => {
    const path = drawn.outline(glyph, partsOf)
    work += path?.points.length ?? 0
    if (work > maxNumbers) throw unsupported("The outlines of the variable font are too large")
    return path
  }
  tables.set("CFF ", writeCff(name, drawn.matrix, count, outline, font.hAdvance))
  const post = tables.get("post")
  if (post !== undefined && post.length >= 32) {
    // Glyphs go by number, so their names are left out
    const short = post.slice(0, 32)
    short.set([0, 3, 0, 0])
    tables.set("post", short)
  }
  if (font.place === undefined) return
  const boxes = Arr.makeBy(count, (glyph): Box | undefined => {
    const extents = font.extents(glyph)
    return extents === undefined || extents.width === 0 && extents.height === 0
      ? undefined
      : [extents.x, extents.y + extents.height, extents.x + extents.width, extents.y]
  })
  writeSpaces(
    tables,
    "hhea",
    "hmtx",
    Arr.map(boxes, (box, i) => ({
      advance: font.hAdvance(i),
      bearing: box === undefined ? 0 : box[0],
      ink: box === undefined ? undefined : box[2] - box[0]
    }))
  )
  if (hasVertical(tables)) {
    writeSpaces(
      tables,
      "vhea",
      "vmtx",
      Arr.map(boxes, (box, i) => ({
        advance: -font.vAdvance(i),
        bearing: box === undefined ? 0 : font.vOrigin(i)[1] - box[3],
        ink: box === undefined ? undefined : box[3] - box[1]
      }))
    )
  }
  putBox(tables, Arr.flatMap(boxes, (box) => box === undefined ? [] : [box]))
}

const widthClasses: ReadonlyArray<number> = [50, 62.5, 75, 87.5, 100, 112.5, 125, 150, 200]

const nearestWidth = (width: number): number => {
  let best = 0
  for (const [i, own] of widthClasses.entries()) {
    if (Math.abs(own - width) < Math.abs(widthClasses[best]! - width)) best = i
  }
  return best + 1
}

/** Styles that a family can have under one name in every program. */
const basicStyles: ReadonlyArray<string> = ["Regular", "Italic", "Bold", "Bold Italic"]

/** Says what the font now is: its names, and how heavy, wide and slanted it is. */
const nameFont = (
  tables: Tables,
  font: ParsedFont,
  { axes, styles }: Variations,
  values: Readonly<Record<string, number>>
): void => {
  const valueOf = (axis: FontAxis): number => values[axis.tag] ?? axis.default
  const moved = Arr.filter(axes, (axis) => valueOf(axis) !== axis.default)
  if (moved.length === 0) return
  const { family, postScriptName } = font.names
  const known = Option.getOrUndefined(
    Arr.findFirst(styles, (style) => Arr.every(axes, (axis) => style.values[axis.tag] === valueOf(axis)))
  )
  const style = known?.name ?? Arr.join(Arr.map(moved, (axis) => `${axis.tag} ${valueOf(axis)}`), " ")

  const of = (tag: string): number | undefined =>
    Arr.findFirst(axes, (axis) => axis.tag === tag).pipe(Option.map(valueOf), Option.getOrUndefined)
  const [weight, width, slant, italics] = [of("wght"), of("wdth"), of("slnt"), of("ital")]
  const italic = slant !== undefined || italics !== undefined
    ? (slant ?? 0) !== 0 || (italics ?? 0) > 0
    : font.italic
  const isBasic = basicStyles.includes(style)
  const bold = isBasic && Str.startsWith("Bold")(style)

  // The name before the axes, as Adobe's Technical Note 5902 builds the names of instances
  const prefix = allNames(font).get(25) ??
    (Str.replace(/[^A-Za-z0-9]+/g, "")(family) || Str.split("-")(postScriptName)[0])
  const ownName = known?.postScriptName ??
    (known === undefined
      ? `${prefix}_${Arr.join(Arr.map(moved, (axis) => `${valueOf(axis)}${Str.trim(axis.tag)}`), "_")}`
      : `${prefix}-${Str.replace(/[^A-Za-z0-9]+/g, "")(style)}`)
  const fullName = `${family} ${style}`
  tables.set(
    "name",
    renamed(
      tables.get("name"),
      new Map([
        [1, isBasic ? family : fullName],
        [2, isBasic ? style : italic ? "Italic" : "Regular"],
        [3, ownName],
        [4, fullName],
        [6, ownName],
        [16, isBasic ? undefined : family],
        [17, isBasic ? undefined : style],
        [18, undefined],
        [21, undefined],
        [22, undefined],
        [25, undefined]
      ])
    )
  )

  const os2 = editor(tables, "OS/2")
  // Older fonts from Apple count from 1, for regular, instead of in hundreds
  const counts = (tag: string): boolean => Arr.some(axes, (axis) => axis.tag === tag && axis.max > 10)
  if (weight !== undefined && counts("wght")) {
    os2.put(4, Num.clamp(Math.round(weight), { minimum: 1, maximum: 1000 }))
  }
  if (width !== undefined && counts("wdth")) os2.put(6, nearestWidth(width))
  const plain = !bold && !italic
  const oblique = slant === undefined || slant !== 0 ? os2.i16(62) & 0x200 : 0
  os2.put(62, (os2.i16(62) & ~0x261) | (italic ? 1 : 0) | (bold ? 0x20 : 0) | (plain ? 0x40 : 0) | oblique)
  const head = editor(tables, "head")
  head.put(44, (head.i16(44) & ~3) | (bold ? 1 : 0) | (italic ? 2 : 0))
  if (slant !== undefined) editor(tables, "post").put32(4, Math.round(slant * 65536))
}

/** Tables that say how a font varies, or that no longer hold for one that was changed. */
const dropped: ReadonlyArray<string> = [
  "CFF2",
  "DSIG",
  "HVAR",
  "LTSH",
  "MVAR",
  "VDMX",
  "VVAR",
  "avar",
  "cvar",
  "fvar",
  "gvar",
  "hdmx"
]

/**
 * The tables of a font at a place in its design space, where axes without a value are at their
 * default. Throws an `OfficeError` for axes and values the font does not have.
 */
export const placeFont = (
  font: ParsedFont,
  values: Readonly<Record<string, number>>
): ReadonlyMap<string, Uint8Array> => {
  const variations = readVariations(font)
  checkValues(variations.axes, values)
  const { face } = font.shaping
  const placed = new ShapingFont(face, {
    axes: Arr.map(Rec.toEntries(values), ([tag, value]) => ({ tag, value }))
  })
  const tables: Tables = new Map(face.tables)
  const { place } = placed
  for (const [tag, table] of placeLayout(placed)) tables.set(tag, table)
  if (place !== undefined) placeOrigins(tables, placed, face.glyphCount)
  if (tables.has("glyf")) {
    if (place !== undefined) placeOutlines(tables, placed, place)
  } else if (tables.has("CFF2")) placePrograms(tables, placed, font.postScriptName)
  const colr = tables.get("COLR")
  // The first version has nothing that varies
  if (colr !== undefined && u16(colr, 0) > 0) tables.set("COLR", writeColr(colr, undefined, place))
  if (place !== undefined) placeMetrics(tables, place)
  nameFont(tables, font, variations, values)
  for (const tag of dropped) tables.delete(tag)
  return tables
}
