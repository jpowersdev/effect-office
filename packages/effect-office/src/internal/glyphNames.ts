/**
 * What the names of glyphs say about the characters they stand for.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Predicate from "effect/Predicate"
import * as Str from "effect/String"
import { glyphNameChars, glyphNames } from "./pdfFontData.ts"

let glyphTable: ReadonlyMap<string, string> | undefined

const glyphTableOf = (): ReadonlyMap<string, string> => {
  if (glyphTable === undefined) {
    const names = Str.split(" ")(glyphNames)
    const chars = Array.from(glyphNameChars)
    glyphTable = new Map(Arr.map(names, (name, i) => [name, chars[i]!] as const))
  }
  return glyphTable
}

const hexRun = (hex: string, width: number): string | undefined => {
  if (hex.length === 0 || hex.length % width !== 0 || !/^[0-9A-Fa-f]+$/.test(hex)) return undefined
  let out = ""
  for (let i = 0; i < hex.length; i += width) {
    const code = Number.parseInt(Str.slice(i, i + width)(hex), 16)
    if (code > 0x10ffff || Num.between(code, { minimum: 0xd800, maximum: 0xdfff })) return undefined
    out += String.fromCodePoint(code)
  }
  return out
}

/** Maps a glyph name to text, following the Adobe Glyph List specification. */
export const glyphNameToText = (name: string): string | undefined => {
  const known = glyphTableOf().get(name)
  if (known !== undefined) return known
  const base = Arr.headNonEmpty(Str.split(".")(name))
  if (base.length === 0) return undefined
  if (Str.includes("_")(base)) {
    const parts = Arr.map(Str.split("_")(base), glyphNameToText)
    const texts = Arr.filter(parts, Predicate.isNotUndefined)
    return texts.length === parts.length ? Arr.join(texts, "") : undefined
  }
  if (base !== name) return glyphNameToText(base)
  if (/^uni[0-9A-Fa-f]+$/.test(base)) return hexRun(Str.slice(3)(base), 4)
  if (/^u[0-9A-Fa-f]{4,6}$/.test(base)) return hexRun(Str.slice(1)(base), base.length - 1)
  return undefined
}
