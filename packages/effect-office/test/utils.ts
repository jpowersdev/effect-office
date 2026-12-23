import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as FileSystem from "effect/FileSystem"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { Buffer } from "node:buffer"
import * as Opc from "../src/Opc.ts"

export const fixture = Effect.fnUntraced(function*(name: string) {
  const fs = yield* FileSystem.FileSystem
  return yield* fs.readFile(`${import.meta.dirname}/fixtures/${name}`)
})

const decoder = new TextDecoder("latin1")

/** Lists the parts that were added, removed or written differently. */
export const changedParts = Effect.fnUntraced(function*(before: Uint8Array, after: Uint8Array) {
  const [a, b] = yield* Effect.all([Opc.decode(before), Opc.decode(after)], { concurrency: 1 })
  const content = (pkg: Opc.Package, path: string) => decoder.decode(pkg.parts.get(path)?.bytes)
  const paths = [...new Set([...a.parts.keys(), ...b.parts.keys()])].sort()
  return Arr.filter(paths, (path) => a.parts.has(path) !== b.parts.has(path) || content(a, path) !== content(b, path))
})

/**
 * Builds a minimal TrueType font: one 600-unit glyph per code point (glyph ids in code
 * point order, from 1), plus any extra tables such as `kern` or `GPOS`.
 */
export const buildMinimalTtf = (
  codePoints: ReadonlyArray<number>,
  extraTables: ReadonlyArray<readonly [string, Uint8Array]> = []
): Uint8Array => {
  const numGlyphs = codePoints.length + 1
  const pad4 = (n: number) => (n + 3) & ~3

  const head = new Uint8Array(54)
  const headV = new DataView(head.buffer)
  headV.setUint32(0, 0x00010000)
  headV.setUint32(12, 0x5f0f3cf5)
  headV.setUint16(18, 1000)
  headV.setInt16(36, 0)
  headV.setInt16(38, -200)
  headV.setInt16(40, 800)
  headV.setInt16(42, 800)
  headV.setInt16(50, 1)

  const hhea = new Uint8Array(36)
  const hheaV = new DataView(hhea.buffer)
  hheaV.setUint32(0, 0x00010000)
  hheaV.setInt16(4, 800)
  hheaV.setInt16(6, -200)
  hheaV.setUint16(34, numGlyphs)

  const maxp = new Uint8Array(32)
  const maxpV = new DataView(maxp.buffer)
  maxpV.setUint32(0, 0x00010000)
  maxpV.setUint16(4, numGlyphs)

  const hmtx = new Uint8Array(numGlyphs * 4)
  const hmtxV = new DataView(hmtx.buffer)
  for (let g = 0; g < numGlyphs; g++) hmtxV.setUint16(g * 4, 600)

  const glyphSize = 20
  const glyf = new Uint8Array(numGlyphs * glyphSize)
  const loca = new Uint8Array((numGlyphs + 1) * 4)
  const locaV = new DataView(loca.buffer)
  for (let g = 0; g < numGlyphs; g++) {
    locaV.setUint32(g * 4, g * glyphSize)
    const gv = new DataView(glyf.buffer, g * glyphSize, glyphSize)
    gv.setInt16(0, 1)
    gv.setInt16(6, 500)
    gv.setInt16(8, 700)
  }
  locaV.setUint32(numGlyphs * 4, numGlyphs * glyphSize)

  const psName = "TestSans"
  const name = new Uint8Array(6 + 12 + psName.length)
  const nameV = new DataView(name.buffer)
  nameV.setUint16(2, 1)
  nameV.setUint16(4, 18)
  nameV.setUint16(6, 1)
  nameV.setUint16(12, 6)
  nameV.setUint16(14, psName.length)
  nameV.setUint16(16, 0)
  for (let i = 0; i < psName.length; i++) name[18 + i] = Option.getOrElse(Str.charCodeAt(i)(psName), () => 0)

  const sortedCodePoints = Arr.sort(codePoints, Num.Order)
  const cmapLen = 12 + 16 + sortedCodePoints.length * 12
  const cmap = new Uint8Array(cmapLen)
  const cmapV = new DataView(cmap.buffer)
  cmapV.setUint16(2, 1)
  cmapV.setUint16(4, 3)
  cmapV.setUint16(6, 10)
  cmapV.setUint32(8, 12)
  cmapV.setUint16(12, 12)
  cmapV.setUint32(16, 16 + sortedCodePoints.length * 12)
  cmapV.setUint32(24, sortedCodePoints.length)
  for (let i = 0; i < sortedCodePoints.length; i++) {
    const cp = sortedCodePoints[i]!
    const off = 28 + i * 12
    cmapV.setUint32(off, cp)
    cmapV.setUint32(off + 4, cp)
    cmapV.setUint32(off + 8, i + 1)
  }

  const tables: ReadonlyArray<readonly [string, Uint8Array]> = [
    ["cmap", cmap],
    ["glyf", glyf],
    ["head", head],
    ["hhea", hhea],
    ["hmtx", hmtx],
    ["loca", loca],
    ["maxp", maxp],
    ["name", name],
    ...extraTables
  ]
  const headerSize = 12 + tables.length * 16
  let totalSize = headerSize
  for (const [, data] of tables) totalSize += pad4(data.length)
  const out = new Uint8Array(totalSize)
  const outV = new DataView(out.buffer)
  outV.setUint32(0, 0x00010000)
  outV.setUint16(4, tables.length)
  let off = headerSize
  for (let i = 0; i < tables.length; i++) {
    const [tag, data] = tables[i]!
    const rec = 12 + i * 16
    for (let c = 0; c < 4; c++) out[rec + c] = Option.getOrElse(Str.charCodeAt(c)(tag), () => 0x20)
    outV.setUint32(rec + 8, off)
    outV.setUint32(rec + 12, data.length)
    out.set(data, off)
    off += pad4(data.length)
  }
  return out
}

export type Part = string | Uint8Array

/** A PDF of numbered objects, the first of which is the catalog, with page tree 2 and page 3. */
export const pdfFile = (...objects: ReadonlyArray<ReadonlyArray<Part>>): Uint8Array => {
  let out = Buffer.from("%PDF-1.7\n")
  const offsets = objects.map((parts, i) => {
    const at = out.length
    out = Buffer.concat([
      out,
      Buffer.from(`${i + 1} 0 obj\n`),
      ...parts.map((part) => Buffer.from(part as string)),
      Buffer.from("\nendobj\n")
    ])
    return at
  })
  const rows = offsets.map((at) => `${String(at).padStart(10, "0")} 00000 n \n`).join("")
  const size = objects.length + 1
  return new Uint8Array(Buffer.concat([
    out,
    Buffer.from(
      `xref\n0 ${size}\n0000000000 65535 f \n${rows}trailer\n<< /Size ${size} /Root 1 0 R >>\nstartxref\n${out.length}\n%%EOF`
    )
  ]))
}

/** The text of a stream object. */
export const pdfStreamText = (dict: string, data: Part, length = data.length): ReadonlyArray<Part> => [
  `<< ${dict} /Length ${length} >>\nstream\n`,
  data,
  "\nendstream"
]
