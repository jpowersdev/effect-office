/**
 * Cuts the outlines of an OpenType font (`CFF`) down to some of its glyphs.
 *
 * Glyphs keep their numbers. The ones left out become empty, and so do the subroutines that
 * nothing calls any more. Glyphs are known by number instead of by name in the result, which
 * is what PDF asks for and saves the names.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { drawType2, type Subroutines } from "./render/charstrings.ts"
import { cubicTo, lineTo, type Matrix, moveTo, type Path } from "./render/geometry.ts"
import { type CffDict, type CffFont, parseCff, readCff } from "./render/outlines.ts"

const empty = new Uint8Array(0)
const endGlyph = new Uint8Array([14])
const endSubroutine = new Uint8Array([11])

const maxIndexSize = 256 * 1024 * 1024

const writeIndex = (items: ReadonlyArray<Uint8Array>): Uint8Array => {
  if (items.length === 0) return new Uint8Array(2)
  let total = 1
  for (const item of items) total += item.length
  // Parts of a damaged font can overlap, and come out far larger than the file
  if (total > maxIndexSize) throw new RangeError("The font is too large")
  const size = total < 0x100 ? 1 : total < 0x10000 ? 2 : total < 0x1000000 ? 3 : 4
  const out = new Uint8Array(3 + (items.length + 1) * size + total - 1)
  out[0] = items.length >> 8
  out[1] = items.length
  out[2] = size
  let at = 3
  const offset = (value: number) => {
    for (let shift = (size - 1) * 8; shift >= 0; shift -= 8) out[at++] = value >>> shift
  }
  let position = 1
  offset(position)
  for (const item of items) offset(position += item.length)
  for (const item of items) {
    out.set(item, at)
    at += item.length
  }
  return out
}

/** Writes a number; `wide` ones always take five bytes, so what they say can be filled in later. */
const writeNumber = (value: number, wide = false): ReadonlyArray<number> => {
  if (wide) return [29, value >>> 24, value >>> 16, value >>> 8, value]
  if (Number.isInteger(value) && Math.abs(value) <= 0x7fffffff) {
    if (Math.abs(value) <= 107) return [value + 139]
    if (value > 0 && value <= 1131) return [247 + ((value - 108) >> 8), value - 108]
    if (value < 0 && value >= -1131) return [251 + ((-value - 108) >> 8), -value - 108]
    if (Math.abs(value) <= 32_767) return [28, value >> 8, value]
    return writeNumber(value, true)
  }
  const text = Str.replace("E-", "_")(Str.replace("E+", "E")(Str.toUpperCase(String(value))))
  const nibbles = [
    ...Arr.map(
      Array.from(text),
      (char) => char === "_" ? 12 : char === "." ? 10 : char === "E" ? 11 : char === "-" ? 14 : Number(char)
    ),
    15
  ]
  if (nibbles.length % 2 === 1) nibbles.push(15)
  const out = [30]
  for (let i = 0; i < nibbles.length; i += 2) out.push((nibbles[i]! << 4) | nibbles[i + 1]!)
  return out
}

type Entry = readonly [operator: number, operands: ReadonlyArray<number>, wide?: boolean]

const writeDict = (entries: ReadonlyArray<Entry>): Uint8Array =>
  new Uint8Array(Arr.flatMap(entries, ([operator, operands, wide]) => [
    ...Arr.flatMap(operands, (value) => writeNumber(value, wide)),
    ...(operator >= 1200 ? [12, operator - 1200] : [operator])
  ]))

const keepEntries = (dict: CffDict, operators: ReadonlyArray<number>): ReadonlyArray<Entry> =>
  Arr.flatMap(operators, (operator) => {
    const operands = dict.get(operator)
    return operands === undefined ? [] : [[operator, operands] as const]
  })

/** Notes which subroutines a glyph calls while it is drawn. */
const watched = (subroutines: Subroutines, used: Set<number>): Subroutines =>
  new Proxy(subroutines, {
    get: (target, key) => {
      if (typeof key === "string") {
        const index = Number(key)
        if (index >= 0 && index < target.length) used.add(index)
      }
      return Reflect.get(target, key)
    }
  })

const thinned = (subroutines: Subroutines, used: ReadonlySet<number>): ReadonlyArray<Uint8Array> =>
  used.size === 0 ? [] : Arr.map(subroutines, (program, i) => used.has(i) ? program : endSubroutine)

/** Writes a drawn glyph as a program of its own. */
const writeOutline = (path: Path, width: number | undefined): Uint8Array => {
  const out: Array<number> = width === undefined ? [] : [...writeNumber(Math.round(width))]
  const { commands, points } = path
  let at = 0
  let x = 0
  let y = 0
  const move = () => {
    const nextX = Math.round(points[at++]!)
    const nextY = Math.round(points[at++]!)
    out.push(...writeNumber(nextX - x), ...writeNumber(nextY - y))
    x = nextX
    y = nextY
  }
  for (const command of commands) {
    if (command === moveTo) {
      move()
      out.push(21)
    } else if (command === lineTo) {
      move()
      out.push(5)
    } else if (command === cubicTo) {
      move()
      move()
      move()
      out.push(8)
    }
  }
  out.push(14)
  return new Uint8Array(out)
}

const top16 = (value: number): readonly [number, number] => [value >> 8, value & 255]

interface CffParts {
  readonly name: Uint8Array
  readonly top: ReadonlyArray<Entry>
  readonly global: ReadonlyArray<Uint8Array>
  readonly programs: ReadonlyArray<Uint8Array>
  /** Which of `parts` each glyph uses. */
  readonly selected: ReadonlyArray<number>
  readonly parts: ReadonlyArray<{
    readonly dict: ReadonlyArray<Entry>
    readonly entries: ReadonlyArray<Entry>
    readonly local: ReadonlyArray<Uint8Array>
  }>
}

/** Writes a `CFF` table whose glyphs go by number. */
const assemble = ({ global, name, parts, programs, selected, top }: CffParts): Uint8Array => {
  const count = programs.length
  const strings = Arr.map(
    ["Adobe", "Identity"],
    (text) => Uint8Array.from(Array.from(text), (char) => Option.getOrElse(Str.charCodeAt(0)(char), () => 0))
  )
  const names = writeIndex([name.length === 0 ? new Uint8Array([0x46]) : name])
  const globals = writeIndex(global)
  const charset = count > 1 ? new Uint8Array([2, 0, 1, ...top16(count - 2)]) : new Uint8Array([0])
  // Runs of glyphs that share a part of the font
  const ranges: Array<number> = []
  for (let glyph = 0; glyph < count; glyph++) {
    const part = selected[glyph]!
    if (glyph === 0 || part !== selected[glyph - 1]!) ranges.push(...top16(glyph), part)
  }
  const select = new Uint8Array([3, ...top16(ranges.length / 3), ...ranges, ...top16(count)])
  const programsIndex = writeIndex(programs)
  const layout = (offsets: ReadonlyArray<number>, places: ReadonlyArray<readonly [size: number, at: number]>) => {
    const [charsetAt = 0, selectAt = 0, programsAt = 0, partsAt = 0] = offsets
    const topDict = writeDict([
      // First in the dictionary, it says that glyphs go by number
      [1230, [391, 392, 0]],
      ...top,
      [1234, [count]],
      [15, [charsetAt], true],
      [1237, [selectAt], true],
      [17, [programsAt], true],
      [1236, [partsAt], true]
    ])
    const partDicts = Arr.map(parts, (own, i) =>
      writeDict([
        ...own.dict,
        [18, places[i] ?? [0, 0], true]
      ]))
    return [
      new Uint8Array([1, 0, 4, 4]),
      names,
      writeIndex([topDict]),
      writeIndex(strings),
      globals,
      charset,
      select,
      programsIndex,
      writeIndex(partDicts)
    ]
  }
  const privateParts = Arr.map(parts, ({ entries, local }) => {
    if (local.length === 0) return { dict: writeDict(entries), local: empty }
    const size = writeDict([...entries, [19, [0], true]]).length
    return { dict: writeDict([...entries, [19, [size], true]]), local: writeIndex(local) }
  })
  // Offsets take the same room whatever they are, so a first pass says where all goes
  const measured = Arr.map(layout([], []), (part) => part.length)
  const startOf = (index: number) => Num.sumAll(measured.slice(0, index))
  const places: Array<readonly [number, number]> = []
  let at = startOf(measured.length)
  for (const part of privateParts) {
    places.push([part.dict.length, at])
    at += part.dict.length + part.local.length
  }
  return Bytes.concat([
    ...layout([startOf(5), startOf(6), startOf(7), startOf(8)], places),
    ...Arr.flatMap(privateParts, (part) => [part.dict, part.local])
  ])
}

const write = (
  font: CffFont,
  size: number,
  glyphs: ReadonlySet<number>,
  extra: ReadonlyArray<number>
): Uint8Array => {
  const { global, isCid, privates, programs, top } = font
  const usedGlobal = new Set<number>()
  const usedLocal = Arr.map(privates, () => new Set<number>())
  const watchedGlobal = watched(global, usedGlobal)
  const watchedLocal = Arr.map(privates, (own, i) => watched(own.local, usedLocal[i]!))
  const kept: Array<Uint8Array> = []
  const partOf = (glyph: number): number => {
    const part = font.selected[glyph] ?? 0
    return part < privates.length ? part : 0
  }
  const outlines = readCff(font.data)
  const keep = (glyph: number) => {
    const program = programs[glyph]
    if (program === undefined) return endGlyph
    const drawn = drawType2(program, watchedGlobal, watchedLocal[partOf(glyph)] ?? [])
    // An accented letter made of two others finds them by name, and the names are going away
    return drawn.accented === undefined || outlines === undefined
      ? program
      : writeOutline(outlines.outline(glyph), drawn.width)
  }
  for (let glyph = 0; glyph < size; glyph++) {
    kept.push(glyph === 0 || glyphs.has(glyph) ? keep(glyph) : endGlyph)
  }
  for (const glyph of extra) kept.push(keep(glyph))
  const selected = [...Array.from({ length: size }, (_, glyph) => partOf(glyph)), ...Arr.map(extra, partOf)]

  return assemble({
    name: font.name,
    top: keepEntries(top, [1201, 1202, 1203, 1204, 1205, 1207, 5, 1208]),
    global: thinned(global, usedGlobal),
    programs: kept,
    selected,
    parts: Arr.map(privates, (own, i) => ({
      dict: isCid ? keepEntries(own.dict, [1207]) : [],
      entries: Arr.filter([...own.entries], ([operator]) => operator !== 19) as ReadonlyArray<Entry>,
      local: thinned(own.local, usedLocal[i]!)
    }))
  })
}

/**
 * The `CFF` table with only some glyphs, or `undefined` when it cannot be read. The glyphs in
 * `extra` are there again, numbered from `size` on, how many glyphs the font has.
 */
export const subsetCff = (
  table: Uint8Array,
  size: number,
  glyphs: ReadonlySet<number>,
  extra: ReadonlyArray<number> = []
): Uint8Array | undefined => {
  try {
    const font = parseCff(table)
    return font === undefined || font.programs.length === 0 || font.privates.length === 0
      ? undefined
      : write(font, size, glyphs, extra)
  } catch {
    // A font cut short reads past its end
    return undefined
  }
}

/** Writes drawn glyphs as a `CFF` table, for `matrix` from their units to those of the text. */
export const writeCff = (
  name: string,
  matrix: Matrix,
  count: number,
  outline: (glyph: number) => Path | undefined,
  advance: (glyph: number) => number
): Uint8Array =>
  assemble({
    name: Uint8Array.from(Array.from(name), (char) => Option.getOrElse(Str.charCodeAt(0)(char), () => 0)),
    top: [[1207, matrix]],
    global: [],
    programs: Arr.makeBy(count, (glyph) => {
      const path = outline(glyph)
      return path === undefined ? endGlyph : writeOutline(path, advance(glyph))
    }),
    selected: Arr.makeBy(count, () => 0),
    parts: [{ dict: [], entries: [[20, [0]], [21, [0]]], local: [] }]
  })
