/**
 * Reads the glyph outlines of the fonts in a PDF file: TrueType, CFF and Type 1. Embedded
 * fonts are often cut down to what the file needs, so nothing but outlines is required.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { glyphNameToText } from "../glyphNames.ts"
import { macRomanEncoding, standardEncoding } from "../pdfFontData.ts"
import { bytesToBinaryString } from "../text.ts"
import { cffStandardStrings } from "./cffStrings.ts"
import { type Blending, type Drawn, drawType1, drawType2, type Subroutines } from "./charstrings.ts"
import { identity, type Matrix, Path } from "./geometry.ts"

export interface Outlines {
  /** Maps glyph units to text space, where the font size is 1. */
  readonly matrix: Matrix
  readonly glyphCount: number
  readonly outline: (glyph: number) => Path
  /** The advance of a glyph for a font size of 1, when the font tells. */
  readonly width: (glyph: number) => number | undefined
  readonly byName: (name: string) => number | undefined
  /** The glyph for a character, by the font's Unicode table or glyph names. */
  readonly byText: (text: string) => number | undefined
  /** The glyph for a code by the encoding the font brings. */
  readonly byCode: (code: number) => number | undefined
  /** The glyph for a character id, in fonts keyed by them. */
  readonly byCid: ((cid: number) => number | undefined) | undefined
}

/**
 * The expert encoding of the Compact Font Format, for fonts of small capitals and old style
 * figures: runs of a first code, the number of its glyph's name, and a length.
 */
const expertEncoding: ReadonlyArray<readonly [code: number, id: number, length: number]> = [
  [32, 1, 1],
  [33, 229, 2],
  [36, 231, 8],
  [44, 13, 3],
  [47, 99, 1],
  [48, 239, 10],
  [58, 27, 2],
  [60, 249, 4],
  [65, 253, 5],
  [73, 258, 1],
  [76, 259, 4],
  [82, 263, 3],
  [86, 266, 1],
  [87, 109, 2],
  [89, 267, 3],
  [93, 270, 34],
  [161, 304, 3],
  [166, 307, 6],
  [175, 313, 1],
  [178, 314, 2],
  [182, 316, 3],
  [188, 158, 1],
  [189, 155, 1],
  [190, 163, 1],
  [191, 319, 5],
  [196, 324, 2],
  [200, 326, 1],
  [201, 150, 1],
  [202, 164, 1],
  [203, 169, 1],
  [204, 327, 52]
]

/** Glyph names by StandardEncoding code, for accented glyphs. */
const standardNameIndex = (byText: (text: string) => number | undefined) => (code: number): number | undefined => {
  const char = standardEncoding[code]
  return char === undefined || char === "\u0000" ? undefined : byText(char)
}

const textIndex = (names: ReadonlyMap<string, number>) => {
  let table: Map<string, number> | undefined
  return (text: string): number | undefined => {
    if (table === undefined) {
      table = new Map()
      for (const [name, glyph] of names) {
        const char = glyphNameToText(name)
        // "a" before "a.alt", which stands for the same text
        if (char !== undefined && (!table.has(char) || !Str.includes(".")(name))) table.set(char, glyph)
      }
    }
    return table.get(text)
  }
}

/** Keeps each glyph once it is drawn, and adds the parts of accented glyphs. */
const cachedOutline = (
  draw: (glyph: number) => Drawn | undefined,
  byStandardCode: (code: number) => number | undefined
) => {
  const cache = new Map<number, Path>()
  const outline = (glyph: number, depth: number): Path => {
    const known = cache.get(glyph)
    if (known !== undefined) return known
    const drawn = draw(glyph)
    const path = drawn?.path ?? new Path()
    if (drawn?.accented !== undefined && depth === 0) {
      const base = byStandardCode(drawn.accented.base)
      const accent = byStandardCode(drawn.accented.accent)
      if (base !== undefined) path.add(outline(base, 1), identity)
      if (accent !== undefined) path.add(outline(accent, 1), [1, 0, 0, 1, drawn.accented.dx, drawn.accented.dy])
    }
    cache.set(glyph, path)
    return path
  }
  return (glyph: number): Path => outline(glyph, 0)
}

// -- CFF ----------------------------------------------------------------------------

export type CffDict = ReadonlyMap<number, ReadonlyArray<number>>

/** Reads a list of byte strings, whose length takes up 2 bytes, or 4 in CFF2. */
const readCffIndex = (
  bytes: Uint8Array,
  start: number,
  countSize: 2 | 4 = 2
): readonly [ReadonlyArray<Uint8Array>, number] => {
  const numberAt = (at: number, size: number): number => {
    let value = 0
    for (let k = 0; k < size; k++) value = value * 256 + (bytes[at + k] ?? 0)
    return value
  }
  const count = numberAt(start, countSize)
  const offsets = start + countSize + 1
  if (count === 0 || count > bytes.length) return [[], start + countSize]
  const size = bytes[offsets - 1]!
  const offsetAt = (i: number): number => numberAt(offsets + i * size, size)
  const base = offsets - 1 + (count + 1) * size
  const items: Array<Uint8Array> = []
  let from = offsetAt(0)
  for (let i = 1; i <= count; i++) {
    const to = offsetAt(i)
    items.push(bytes.subarray(base + from, Math.max(base + from, base + to)))
    from = to
  }
  return [items, base + from]
}

/** Far more than a dictionary needs, so that a damaged size does not take in the whole file. */
const maxDictSize = 8192

const readCffDict = (bytes: Uint8Array): CffDict => {
  const dict = new Map<number, ReadonlyArray<number>>()
  let operands: Array<number> = []
  let at = 0
  while (at < bytes.length) {
    const b = bytes[at++]!
    // 22 and 24 are only in CFF2, as is 23, which makes the numbers before it vary
    if (b <= 24 && b !== 23) {
      dict.set(b === 12 ? 1200 + bytes[at++]! : b, operands)
      operands = []
    } else if (b === 28) {
      operands.push(((bytes[at]! << 24) | (bytes[at + 1]! << 16)) >> 16)
      at += 2
    } else if (b === 29) {
      operands.push((bytes[at]! << 24) | (bytes[at + 1]! << 16) | (bytes[at + 2]! << 8) | bytes[at + 3]!)
      at += 4
    } else if (b === 30) {
      let text = ""
      for (let done = false; !done && at < bytes.length;) {
        const pair = bytes[at++]!
        for (const nibble of [pair >> 4, pair & 15]) {
          if (nibble === 15) {
            done = true
            break
          }
          text += nibble < 10
            ? String(nibble)
            : nibble === 10
            ? "."
            : nibble === 11
            ? "E"
            : nibble === 12
            ? "E-"
            : nibble === 14
            ? "-"
            : ""
        }
      }
      const value = Number.parseFloat(text)
      operands.push(Number.isFinite(value) ? value : 0)
    } else if (b > 31 && b < 247) operands.push(b - 139)
    else if (b > 246 && b < 251) operands.push((b - 247) * 256 + bytes[at++]! + 108)
    else if (b > 250 && b < 255) operands.push(-(b - 251) * 256 - bytes[at++]! - 108)
  }
  return dict
}

let standardStrings: ReadonlyArray<string> | undefined

const matrixOf = (values: ReadonlyArray<number> | undefined): Matrix | undefined =>
  values !== undefined && values.length === 6 && values[0] !== 0
    ? [values[0]!, values[1]!, values[2]!, values[3]!, values[4]!, values[5]!]
    : undefined

interface PrivateDict {
  /** The dictionary of the part of the font it belongs to, and its own entries. */
  readonly dict: CffDict
  readonly entries: CffDict
  readonly local: Subroutines
  readonly defaultWidth: number
  readonly nominalWidth: number
  readonly matrix: Matrix | undefined
}

/** The parts of a CFF font, before anything is drawn. */
export interface CffFont {
  readonly data: Uint8Array
  readonly name: Uint8Array
  readonly top: CffDict
  readonly strings: ReadonlyArray<Uint8Array>
  readonly global: Subroutines
  readonly programs: ReadonlyArray<Uint8Array>
  /** Whether glyphs go by number instead of by name. */
  readonly isCid: boolean
  readonly privates: ReadonlyArray<PrivateDict>
  /** Which of `privates` each glyph uses. */
  readonly selected: Uint8Array
}

/** Reads which part of the font each glyph belongs to. */
const readCffSelection = (data: Uint8Array, start: number, selected: Uint8Array): void => {
  if (data[start] === 0) selected.set(data.subarray(start + 1, start + 1 + selected.length))
  else if (data[start] === 3) {
    const ranges = (data[start + 1]! << 8) | data[start + 2]!
    for (let i = 0; i < ranges; i++) {
      const at = start + 3 + i * 3
      selected.fill(data[at + 2]!, (data[at]! << 8) | data[at + 1]!, (data[at + 3]! << 8) | data[at + 4]!)
    }
  }
}

export const parseCff = (bytes: Uint8Array): CffFont | undefined => {
  // Some files have stray bytes before the header
  let start = 0
  while (start < 16 && bytes[start] !== 1) start++
  const data = start === 0 || start === 16 ? bytes : bytes.subarray(start)
  if (data.length < 8) return undefined
  const [names, afterNames] = readCffIndex(data, data[2]!)
  const [topDicts, afterTop] = readCffIndex(data, afterNames)
  const [strings, afterStrings] = readCffIndex(data, afterTop)
  const [global] = readCffIndex(data, afterStrings)
  if (topDicts.length === 0) return undefined
  const top = readCffDict(topDicts[0]!)
  const programsAt = top.get(17)?.[0]
  if (programsAt === undefined) return undefined
  const [programs] = readCffIndex(data, programsAt)

  const readPrivate = (dict: CffDict): PrivateDict => {
    const [size = 0, offset = 0] = dict.get(18) ?? []
    const entries = readCffDict(data.subarray(offset, offset + Math.min(size, maxDictSize)))
    const localAt = entries.get(19)?.[0]
    return {
      dict,
      entries,
      local: localAt === undefined ? [] : readCffIndex(data, offset + localAt)[0],
      defaultWidth: entries.get(20)?.[0] ?? 0,
      nominalWidth: entries.get(21)?.[0] ?? 0,
      matrix: matrixOf(dict.get(1207))
    }
  }

  const isCid = top.has(1230)
  const fontDicts = isCid ? readCffIndex(data, top.get(1236)?.[0] ?? 0)[0] : []
  const privates = isCid
    ? Arr.map(fontDicts, (dict) => readPrivate(readCffDict(dict)))
    : [readPrivate(top)]
  const selectAt = top.get(1237)?.[0]
  const selected = new Uint8Array(programs.length)
  if (isCid && selectAt !== undefined) readCffSelection(data, selectAt, selected)

  return { data, name: names[0] ?? new Uint8Array(0), top, strings, global, programs, isCid, privates, selected }
}

export const readCff = (bytes: Uint8Array): Outlines | undefined => {
  const font = parseCff(bytes)
  if (font === undefined) return undefined
  const { data, global, isCid, privates, programs, selected, strings, top } = font
  const topMatrix = matrixOf(top.get(1207))
  standardStrings ??= Str.split(" ")(cffStandardStrings)
  const known = standardStrings
  const stringOf = (id: number): string => {
    if (id < known.length) return known[id]!
    const own = strings[id - known.length]
    return own === undefined ? "" : bytesToBinaryString(own)
  }

  // Each glyph's name or character id. Glyph 0 is always .notdef
  const charset: Array<number> = [0]
  const charsetAt = top.get(15)?.[0] ?? 0
  if (charsetAt <= 2) {
    for (let i = 1; i < programs.length; i++) charset.push(i)
  } else {
    let at = charsetAt + 1
    const format = data[charsetAt]!
    while (charset.length < programs.length && at + 1 < data.length) {
      const first = (data[at]! << 8) | data[at + 1]!
      at += 2
      let left = 0
      if (format === 1) left = data[at++]!
      else if (format === 2) {
        left = (data[at]! << 8) | data[at + 1]!
        at += 2
      }
      for (let i = 0; i <= left && charset.length < programs.length; i++) charset.push(first + i)
    }
  }

  const names = new Map<string, number>()
  const cids = new Map<number, number>()
  for (const [glyph, id] of charset.entries()) {
    if (isCid) cids.set(id, glyph)
    else if (!names.has(stringOf(id))) names.set(stringOf(id), glyph)
  }
  const byText = textIndex(names)
  const byStandardCode = standardNameIndex(byText)

  const codes = new Map<number, number>()
  const encodingAt = top.get(16)?.[0] ?? 0
  if (!isCid && encodingAt === 1) {
    for (const [code, id, length] of expertEncoding) {
      for (let k = 0; k < length; k++) {
        const glyph = names.get(stringOf(id + k))
        if (glyph !== undefined) codes.set(code + k, glyph)
      }
    }
  }
  if (!isCid && encodingAt > 1) {
    const format = data[encodingAt]!
    const count = data[encodingAt + 1]!
    let at = encodingAt + 2
    if ((format & 127) === 0) {
      for (let i = 1; i <= count; i++) codes.set(data[at++]!, i)
    } else {
      let glyph = 1
      for (let i = 0; i < count; i++) {
        const first = data[at++]!
        const left = data[at++]!
        for (let k = 0; k <= left; k++) codes.set(first + k, glyph++)
      }
    }
    if ((format & 128) !== 0) {
      const extra = data[at++]!
      for (let i = 0; i < extra; i++) {
        const glyph = names.get(stringOf((data[at + 1]! << 8) | data[at + 2]!))
        if (glyph !== undefined) codes.set(data[at]!, glyph)
        at += 3
      }
    }
  }

  const draw = (glyph: number): Drawn | undefined => {
    const program = programs[glyph]
    if (program === undefined) return undefined
    const own = privates[selected[glyph]!] ?? privates[0]
    const drawn = drawType2(program, global, own?.local ?? [])
    // Fonts of several parts can scale each of them
    if (!isCid || topMatrix === undefined || own?.matrix === undefined) return drawn
    const path = new Path()
    path.add(drawn.path, own.matrix)
    return { ...drawn, path }
  }
  const widths = new Map<number, number | undefined>()
  const matrix = topMatrix ?? (isCid ? privates[0]?.matrix : undefined) ?? [0.001, 0, 0, 0.001, 0, 0]
  return {
    matrix,
    glyphCount: programs.length,
    outline: cachedOutline(draw, byStandardCode),
    width: (glyph) => {
      if (!widths.has(glyph)) {
        const own = privates[selected[glyph]!] ?? privates[0]
        const drawn = draw(glyph)
        widths.set(
          glyph,
          drawn === undefined || own === undefined
            ? undefined
            : (drawn.width === undefined ? own.defaultWidth : own.nominalWidth + drawn.width) * matrix[0]
        )
      }
      return widths.get(glyph)
    },
    byName: (name) => names.get(name),
    byText,
    byCode: (code) => codes.size > 0 ? codes.get(code) : byStandardCode(code),
    byCid: isCid ? (cid) => cids.get(cid) : undefined
  }
}

// -- CFF2 ---------------------------------------------------------------------------

export interface Cff2Font {
  readonly matrix: Matrix
  /** Where the store of variations starts, if there is one. */
  readonly store: number | undefined
  /** The outline of a glyph where the regions of each set count for `partsOf`. */
  readonly outline: (glyph: number, partsOf: Blending["partsOf"]) => Path | undefined
}

export const readCff2 = (data: Uint8Array): Cff2Font | undefined => {
  if (data.length < 5 || data[0] !== 2) return undefined
  const topAt = data[2]!
  const topEnd = topAt + ((data[3]! << 8) | data[4]!)
  const top = readCffDict(data.subarray(topAt, topEnd))
  const programsAt = top.get(17)?.[0]
  if (programsAt === undefined) return undefined
  const [global] = readCffIndex(data, topEnd, 4)
  const [programs] = readCffIndex(data, programsAt, 4)
  const parts = Arr.map(readCffIndex(data, top.get(1236)?.[0] ?? data.length, 4)[0], (bytes) => {
    const [size = 0, offset = 0] = readCffDict(bytes).get(18) ?? []
    const entries = readCffDict(data.subarray(offset, offset + Math.min(size, maxDictSize)))
    const localAt = entries.get(19)?.[0]
    return {
      local: localAt === undefined ? [] : readCffIndex(data, offset + localAt, 4)[0],
      set: entries.get(22)?.[0] ?? 0
    }
  })
  const selected = new Uint8Array(programs.length)
  const selectAt = top.get(1237)?.[0]
  if (selectAt !== undefined) readCffSelection(data, selectAt, selected)
  const storeAt = top.get(24)?.[0]
  return {
    matrix: matrixOf(top.get(1207)) ?? [0.001, 0, 0, 0.001, 0, 0],
    // A length of two bytes comes first
    store: storeAt === undefined ? undefined : storeAt + 2,
    outline: (glyph, partsOf) => {
      const program = programs[glyph]
      const part = parts[selected[glyph] ?? 0]
      if (program === undefined || part === undefined) return undefined
      return drawType2(program, global, part.local, { set: part.set, partsOf }).path
    }
  }
}

// -- Type 1 -------------------------------------------------------------------------

const decryptType1 = (bytes: Uint8Array, key: number, skip: number): Uint8Array => {
  const out = new Uint8Array(Math.max(0, bytes.length - skip))
  let r = key
  for (let i = 0; i < bytes.length; i++) {
    const cipher = bytes[i]!
    if (i >= skip) out[i - skip] = cipher ^ (r >> 8)
    r = ((cipher + r) * 52_845 + 22_719) & 0xffff
  }
  return out
}

/** Joins the parts of a PFB file, which have a six-byte header each. */
const withoutPfbHeaders = (bytes: Uint8Array): Uint8Array => {
  if (bytes[0] !== 0x80) return bytes
  const out = new Uint8Array(bytes.length)
  let length = 0
  let at = 0
  while (at + 6 <= bytes.length && bytes[at] === 0x80 && bytes[at + 1] !== 3) {
    const size = bytes[at + 2]! | (bytes[at + 3]! << 8) | (bytes[at + 4]! << 16) | (bytes[at + 5]! << 24)
    if (size < 0) break
    const part = bytes.subarray(at + 6, at + 6 + size)
    out.set(part, length)
    length += part.length
    at += 6 + size
  }
  return out.subarray(0, length)
}

const isHexText = (text: string): boolean => /^[0-9a-fA-F\s]{8}/.test(text)

export const readType1 = (file: Uint8Array): Outlines | undefined => {
  const bytes = withoutPfbHeaders(file)
  const text = bytesToBinaryString(bytes)
  const marker = /currentfile\s+eexec\s*?(?:\r\n|\n|\r| )/.exec(text)
  if (marker === null) return undefined
  const clear = Str.slice(0, marker.index)(text)
  let from = marker.index + marker[0].length
  let secret = bytes.subarray(from)
  if (isHexText(Str.slice(from, from + 8)(text))) {
    const digits = Str.replaceAll(/[^0-9a-fA-F]/g, "")(Str.slice(from)(text))
    secret = new Uint8Array(digits.length >> 1)
    for (let i = 0; i < secret.length; i++) {
      secret[i] = Number.parseInt(Str.slice(i * 2, i * 2 + 2)(digits), 16)
    }
  } else {
    while (bytes[from] === 0x0a || bytes[from] === 0x0d) from++
    secret = bytes.subarray(from)
  }
  const data = decryptType1(secret, 55_665, 4)
  const body = bytesToBinaryString(data)
  const skip = Number(/\/lenIV\s+(-?\d+)/.exec(body)?.[1] ?? 4)
  const program = (start: number, length: number): Uint8Array => {
    const part = data.subarray(start, start + length)
    return skip < 0 ? part : decryptType1(part, 4330, skip)
  }

  const subroutines = new Map<number, Uint8Array>()
  const programs: Array<Uint8Array> = []
  const names = new Map<string, number>()
  const programsAt = Option.getOrElse(Str.search(/\/CharStrings\b/)(body), () => -1)
  // A length and a word such as RD or -|, one space, then that many bytes
  const entryStart = /dup/g
  const subroutine = /dup\s+(\d+)\s+(\d+)\s+(?:RD|-\||\S+) /y
  let at = Option.getOrElse(Str.search(/\/Subrs\b/)(body), () => -1)
  if (at >= 0) {
    while (at < body.length && at !== programsAt) {
      entryStart.lastIndex = at
      const next = entryStart.exec(body)?.index ?? -1
      if (next < 0 || (programsAt >= 0 && next > programsAt && at < programsAt)) break
      subroutine.lastIndex = next
      const found = subroutine.exec(body)
      if (found === null) {
        at = next + 3
        continue
      }
      const start = subroutine.lastIndex
      const length = Number(found[2])
      // A font can bring a second set for coarse printers after the first
      const number = Number(found[1])
      if (!subroutines.has(number)) subroutines.set(number, program(start, length))
      at = start + length
    }
  }
  const charstring = /\/(\S+)\s+(\d+)\s+(?:RD|-\||\S+) /g
  charstring.lastIndex = programsAt < 0 ? 0 : programsAt + 12
  while (programsAt >= 0) {
    const found = charstring.exec(body)
    if (found === null) break
    const start = charstring.lastIndex
    const length = Number(found[2])
    if (!names.has(found[1]!)) {
      names.set(found[1]!, programs.length)
      programs.push(program(start, length))
    }
    charstring.lastIndex = start + length
  }
  if (programs.length === 0) return undefined

  const codes = new Map<number, string>()
  for (const found of Str.matchAll(/dup\s+(\d+)\s*\/(\S+)\s+put/g)(clear)) codes.set(Number(found[1]), found[2]!)
  const isStandard = /\/Encoding\s+StandardEncoding/.test(clear)
  const matrixText = /\/FontMatrix\s*\[([^\]]*)\]/.exec(clear)?.[1]
  const matrix = matrixText === undefined
    ? undefined
    : matrixOf(Arr.map(Arr.filter(Str.split(/\s+/)(matrixText), Str.isNonEmpty), Number))
  const byText = textIndex(names)
  const byStandardCode = standardNameIndex(byText)
  const draw = (glyph: number): Drawn | undefined => {
    const code = programs[glyph]
    return code === undefined ? undefined : drawType1(code, subroutines)
  }
  const scale = matrix ?? [0.001, 0, 0, 0.001, 0, 0]
  return {
    matrix: scale,
    glyphCount: programs.length,
    outline: cachedOutline(draw, byStandardCode),
    width: (glyph) => {
      const width = draw(glyph)?.width
      return width === undefined ? undefined : width * scale[0]
    },
    byName: (name) => names.get(name),
    byText,
    byCode: (code) => {
      const name = codes.get(code)
      return name !== undefined ? names.get(name) : isStandard ? byStandardCode(code) : undefined
    },
    byCid: undefined
  }
}

// -- TrueType -----------------------------------------------------------------------

interface CharacterMaps {
  /** Platform 3, encoding 1 or 10, or platform 0. */
  readonly unicode: ((code: number) => number) | undefined
  /** Platform 3, encoding 0. */
  readonly symbol: ((code: number) => number) | undefined
  /** Platform 1, encoding 0. */
  readonly mac: ((code: number) => number) | undefined
}

export interface TrueTypeOutlines extends Outlines {
  readonly maps: CharacterMaps
}

const readCharacterMap = (view: DataView, at: number): ((code: number) => number) | undefined => {
  const u16 = (offset: number): number => offset + 2 <= view.byteLength ? view.getUint16(offset) : 0
  const u32 = (offset: number): number => offset + 4 <= view.byteLength ? view.getUint32(offset) : 0
  switch (u16(at)) {
    case 0:
      return (code) => code < 256 && at + 6 + code < view.byteLength ? view.getUint8(at + 6 + code) : 0
    case 4: {
      const twice = u16(at + 6)
      const ends = at + 14
      const starts = ends + twice + 2
      return (code) => {
        for (let i = 0; i < twice; i += 2) {
          if (u16(ends + i) < code) continue
          const start = u16(starts + i)
          if (start > code) return 0
          const delta = u16(starts + twice + i)
          const rangeAt = starts + twice * 2 + i
          const range = u16(rangeAt)
          if (range === 0) return (code + delta) & 0xffff
          const glyph = u16(rangeAt + range + (code - start) * 2)
          return glyph === 0 ? 0 : (glyph + delta) & 0xffff
        }
        return 0
      }
    }
    case 6: {
      const first = u16(at + 6)
      const count = u16(at + 8)
      return (code) => code >= first && code < first + count ? u16(at + 10 + (code - first) * 2) : 0
    }
    case 12: {
      const groups = u32(at + 12)
      return (code) => {
        let low = 0
        let high = groups - 1
        while (low <= high) {
          const middle = (low + high) >> 1
          const group = at + 16 + middle * 12
          if (code < u32(group)) high = middle - 1
          else if (code > u32(group + 4)) low = middle + 1
          else return u32(group + 8) + code - u32(group)
        }
        return 0
      }
    }
    default:
      return undefined
  }
}

/** The characters of the last glyphs in the Macintosh order, from 226 on. */
const macintoshLast =
  "\u0141\u0142\u0160\u0161\u017d\u017e\u00a6\u00d0\u00f0\u00dd\u00fd\u00de\u00fe\u2212\u00d7\u00b9\u00b2\u00b3" +
  "\u00bd\u00bc\u00be\u20a3\u011e\u011f\u0130\u015e\u015f\u0106\u0107\u010c\u010d\u0111"

/** The character of a glyph in the standard Macintosh order of 258 glyphs. */
const macintoshChar = (index: number): string | undefined =>
  index < 3
    ? undefined
    : index < 98
    ? macRomanEncoding[index + 29]
    : index < 226
    ? macRomanEncoding[index + 30]
    : macintoshLast[index - 226]

/** The glyph names of a `post` table of format 2, except the 258 of the Macintosh order. */
const readPostNames = (bytes: Uint8Array, view: DataView, at: number, length: number): ReadonlyMap<string, number> => {
  const names = new Map<string, number>()
  if (length < 34 || view.getUint32(at) !== 0x00020000) return names
  const count = view.getUint16(at + 32)
  const end = Math.min(bytes.length, at + length)
  const texts: Array<string> = []
  let p = at + 34 + count * 2
  while (p < end) {
    const size = bytes[p]!
    texts.push(bytesToBinaryString(bytes.subarray(p + 1, p + 1 + size)))
    p += size + 1
  }
  for (let glyph = 0; glyph < count && at + 36 + glyph * 2 <= end; glyph++) {
    const name = texts[view.getUint16(at + 34 + glyph * 2) - 258]
    if (name !== undefined && !names.has(name)) names.set(name, glyph)
  }
  return names
}

/** The glyphs that a `post` table names by the Macintosh order, by their character. */
const readPostChars = (view: DataView, at: number, length: number): ReadonlyMap<string, number> => {
  const chars = new Map<string, number>()
  const format = length < 4 ? 0 : view.getUint32(at)
  const count = format === 0x00010000 ? 258 : format === 0x00020000 && length >= 34 ? view.getUint16(at + 32) : 0
  for (let glyph = 0; glyph < count; glyph++) {
    if (format === 0x00020000 && 36 + glyph * 2 > length) break
    const char = macintoshChar(format === 0x00010000 ? glyph : view.getUint16(at + 34 + glyph * 2))
    if (char !== undefined && !chars.has(char)) chars.set(char, glyph)
  }
  return chars
}

export const isSfnt = (bytes: Uint8Array): boolean => {
  if (bytes.length < 12) return false
  const tag = bytesToBinaryString(bytes.subarray(0, 4))
  return tag === "\u0000\u0001\u0000\u0000" || tag === "true" || tag === "OTTO" || tag === "ttcf"
}

export const readSfnt = (bytes: Uint8Array, start?: number): TrueTypeOutlines | undefined => {
  if (!isSfnt(bytes)) return undefined
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const collection = view.getUint32(0) === 0x74746366
  const directory = start ?? (collection ? view.getUint32(12) : 0)
  const tables = new Map<string, readonly [offset: number, length: number]>()
  const tableCount = view.getUint16(directory + 4)
  for (let i = 0; i < tableCount; i++) {
    const at = directory + 12 + i * 16
    if (at + 16 > bytes.length) break
    const offset = view.getUint32(at + 8)
    if (offset >= bytes.length) continue
    tables.set(bytesToBinaryString(bytes.subarray(at, at + 4)), [
      offset,
      Math.min(view.getUint32(at + 12), bytes.length - offset)
    ])
  }

  const maps: { -readonly [K in keyof CharacterMaps]: CharacterMaps[K] } = {
    unicode: undefined,
    symbol: undefined,
    mac: undefined
  }
  const cmap = tables.get("cmap")
  if (cmap !== undefined && cmap[1] >= 4) {
    const count = view.getUint16(cmap[0] + 2)
    let best = -1
    for (let i = 0; i < count && cmap[0] + 12 + i * 8 <= bytes.length; i++) {
      const at = cmap[0] + 4 + i * 8
      const platform = view.getUint16(at)
      const encoding = view.getUint16(at + 2)
      const start = cmap[0] + view.getUint32(at + 4)
      if (start + 6 > bytes.length) continue
      const map = readCharacterMap(view, start)
      if (map === undefined) continue
      if (platform === 3 && encoding === 0) maps.symbol = map
      else if (platform === 1) maps.mac = map
      else {
        const rank = platform === 3 && encoding === 10
          ? 3
          : platform === 3 && encoding === 1
          ? 2
          : platform === 0
          ? 1
          : -1
        if (rank > best) {
          best = rank
          maps.unicode = map
        }
      }
    }
  }

  const head = tables.get("head")
  // Without its magic number the table is not where the file says, so neither are the glyphs
  if (head !== undefined && head[1] >= 54 && view.getUint32(head[0] + 12) !== 0x5f0f3cf5) return undefined
  const unitsPerEm = head === undefined || head[1] < 54 ? 1000 : Math.max(1, view.getUint16(head[0] + 18))
  const scale = 1 / unitsPerEm
  const hhea = tables.get("hhea")
  const hmtx = tables.get("hmtx")
  const metricCount = hhea === undefined || hhea[1] < 36 ? 0 : view.getUint16(hhea[0] + 34)
  const advance = (glyph: number): number | undefined => {
    if (hmtx === undefined || metricCount === 0) return undefined
    const at = Math.min(glyph, metricCount - 1) * 4
    return at + 2 <= hmtx[1] ? view.getUint16(hmtx[0] + at) * scale : undefined
  }
  const nonzero = (glyph: number | undefined): number | undefined => glyph === 0 ? undefined : glyph
  const byUnicode = (text: string): number | undefined => {
    const code = Option.getOrUndefined(Str.codePointAt(0)(text))
    return code === undefined || text.length > (code > 0xffff ? 2 : 1) ? undefined : nonzero(maps.unicode?.(code))
  }

  const cffTable = tables.get("CFF ")
  if (cffTable !== undefined) {
    const cff = readCff(bytes.subarray(cffTable[0], cffTable[0] + cffTable[1]))
    if (cff === undefined) return undefined
    return {
      ...cff,
      width: (glyph) => advance(glyph) ?? cff.width(glyph),
      maps,
      byText: (t) => byUnicode(t) ?? cff.byText(t)
    }
  }

  const glyf = tables.get("glyf")
  const loca = tables.get("loca")
  if (glyf === undefined || loca === undefined || head === undefined || head[1] < 54) return undefined
  const long = view.getInt16(head[0] + 50) !== 0
  const maxp = tables.get("maxp")
  const located = Math.floor(loca[1] / (long ? 4 : 2)) - 1
  const glyphCount = maxp === undefined || maxp[1] < 6 ? located : Math.min(located, view.getUint16(maxp[0] + 4))
  const offsetOf = (glyph: number): number =>
    long ? view.getUint32(loca[0] + glyph * 4) : view.getUint16(loca[0] + glyph * 2) * 2

  const cache = new Map<number, Path>()
  const empty = new Path()
  let parts = 0
  const drawGlyph = (glyph: number, depth: number): Path => {
    const known = cache.get(glyph)
    if (known !== undefined) return known
    if (glyph < 0 || glyph >= glyphCount) return empty
    const start = glyf[0] + offsetOf(glyph)
    const next = offsetOf(glyph + 1)
    // Some subsets leave out where the next glyph starts
    const end = glyf[0] + (next < offsetOf(glyph) ? glyf[1] : Math.min(next, glyf[1]))
    if (end - start < 10) return empty
    const path = new Path()
    const contours = view.getInt16(start)
    let at = start + 10
    if (contours >= 0) drawSimple(path, contours, at, end)
    else if (depth < 8) {
      let more = true
      while (more && at + 4 <= end && parts < 10_000) {
        parts++
        const flags = view.getUint16(at)
        const part = view.getUint16(at + 2)
        at += 4
        let dx = 0
        let dy = 0
        const words = (flags & 1) !== 0
        if (at + (words ? 4 : 2) > end) break
        if ((flags & 2) !== 0) {
          dx = words ? view.getInt16(at) : view.getInt8(at)
          dy = words ? view.getInt16(at + 2) : view.getInt8(at + 1)
        }
        at += words ? 4 : 2
        let [a, b, c, d] = [1, 0, 0, 1]
        const fixed = (offset: number): number => offset + 2 <= end ? view.getInt16(offset) / 16_384 : 0
        if ((flags & 8) !== 0) {
          a = d = fixed(at)
          at += 2
        } else if ((flags & 0x40) !== 0) {
          a = fixed(at)
          d = fixed(at + 2)
          at += 4
        } else if ((flags & 0x80) !== 0) {
          a = fixed(at)
          b = fixed(at + 2)
          c = fixed(at + 4)
          d = fixed(at + 6)
          at += 8
        }
        path.add(drawGlyph(part, depth + 1), [a, b, c, d, dx, dy])
        more = (flags & 0x20) !== 0
      }
    }
    if (depth === 0) parts = 0
    cache.set(glyph, path)
    return path
  }
  const drawSimple = (path: Path, contours: number, from: number, end: number): void => {
    let at = from
    if (at + contours * 2 + 2 > end || contours === 0) return
    const ends: Array<number> = []
    for (let i = 0; i < contours; i++) {
      ends.push(view.getUint16(at))
      at += 2
    }
    const count = ends[ends.length - 1]! + 1
    at += 2 + view.getUint16(at)
    const flags: Array<number> = []
    while (flags.length < count && at < end) {
      const flag = bytes[at++]!
      flags.push(flag)
      if ((flag & 8) !== 0) {
        for (let repeat = bytes[at++] ?? 0; repeat > 0 && flags.length < count; repeat--) flags.push(flag)
      }
    }
    const coordinates = (short: number, same: number): ReadonlyArray<number> => {
      const out: Array<number> = []
      let value = 0
      for (const flag of flags) {
        if ((flag & short) !== 0) {
          const delta = bytes[at++] ?? 0
          value += (flag & same) !== 0 ? delta : -delta
        } else if ((flag & same) === 0) {
          value += at + 2 <= bytes.length ? view.getInt16(at) : 0
          at += 2
        }
        out.push(value)
      }
      return out
    }
    const xs = coordinates(2, 16)
    const ys = coordinates(4, 32)
    let first = 0
    for (const last of ends) {
      // Each contour begins where the one before it ended; a damaged font may say otherwise
      if (last < first) continue
      const size = last - first + 1
      if (size >= 2 && last < flags.length) {
        const on = (i: number) => (flags[first + (i % size)]! & 1) !== 0
        const px = (i: number) => xs[first + (i % size)]!
        const py = (i: number) => ys[first + (i % size)]!
        // Start on the curve: at a point on it, or between two that are not
        let begin = 0
        while (begin < size && !on(begin)) begin++
        const between = begin === size
        if (between) begin = 0
        const startX = between ? (px(size - 1) + px(0)) / 2 : px(begin)
        const startY = between ? (py(size - 1) + py(0)) / 2 : py(begin)
        path.move(startX, startY)
        for (let k = between ? 0 : 1; k < (between ? size : size + 1); k++) {
          const i = begin + k
          if (on(i)) path.line(px(i), py(i))
          else {
            const isLast = between ? k === size - 1 : k === size - 1
            const endX = isLast ? startX : on(i + 1) ? px(i + 1) : (px(i) + px(i + 1)) / 2
            const endY = isLast ? startY : on(i + 1) ? py(i + 1) : (py(i) + py(i + 1)) / 2
            path.quadratic(px(i), py(i), endX, endY)
            if (isLast) break
            if (on(i + 1)) k++
          }
        }
        path.close()
      }
      first = last + 1
    }
  }

  const post = tables.get("post")
  const names = post === undefined ? new Map<string, number>() : readPostNames(bytes, view, post[0], post[1])
  const byPostName = textIndex(names)
  const postChars = post === undefined ? new Map<string, number>() : readPostChars(view, post[0], post[1])
  const byPostText = (text: string): number | undefined => postChars.get(text) ?? byPostName(text)
  return {
    matrix: [scale, 0, 0, scale, 0, 0],
    glyphCount,
    outline: (glyph) => drawGlyph(glyph, 0),
    width: advance,
    byName: (name) => {
      const own = names.get(name)
      if (own !== undefined || postChars.size === 0) return own
      const char = glyphNameToText(name)
      return char === undefined || Str.includes(".")(name) ? undefined : postChars.get(char)
    },
    byText: (text) => byUnicode(text) ?? byPostText(text),
    byCode: (code) =>
      nonzero(maps.symbol?.(code)) ?? nonzero(maps.symbol?.(0xf000 + code)) ?? nonzero(maps.mac?.(code)) ??
        nonzero(maps.unicode?.(code)) ?? nonzero(maps.unicode?.(0xf000 + code)),
    byCid: undefined,
    maps
  }
}

/** Reads a font of any of these kinds by what its bytes say, since files often name the wrong one. */
export const readOutlines = (bytes: Uint8Array): Outlines | TrueTypeOutlines | undefined => {
  try {
    if (isSfnt(bytes)) return readSfnt(bytes)
    if (bytes[0] === 0x80 || (bytes[0] === 0x25 && bytes[1] === 0x21)) return readType1(bytes)
    return Num.between(bytes[0] ?? 0, { minimum: 0, maximum: 2 })
      ? readCff(bytes) ?? readType1(bytes)
      : readType1(bytes)
  } catch {
    // A font cut short reads past its end
    return undefined
  }
}
