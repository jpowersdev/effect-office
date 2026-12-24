import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Option from "effect/Option"
import * as Record from "effect/Record"
import { readFileSync } from "node:fs"
import { brotliDecompressSync } from "node:zlib"
import {
  type BufferFlags,
  Digest,
  type Direction,
  Glyph,
  GlyphBuffer,
  glyphFlags,
  noFlags
} from "../src/internal/shaping/buffer.ts"
import { scriptDirection, scriptOf } from "../src/internal/shaping/characters.ts"
import { Face, fontTables, ShapingFont } from "../src/internal/shaping/font.ts"
import type { Lookup } from "../src/internal/shaping/lookupContext.ts"
import { LookupIndex } from "../src/internal/shaping/lookupIndex.ts"
import { shape } from "../src/internal/shaping/shape.ts"
import type { FeatureSetting } from "../src/internal/shaping/shaper.ts"

// HarfBuzz's own tests, with all of the result for each: see fixtures/producers/harfbuzz.mjs
interface Case {
  readonly id: string
  readonly font: string
  readonly face?: number
  readonly text: ReadonlyArray<number>
  readonly before?: ReadonlyArray<number>
  readonly after?: ReadonlyArray<number>
  readonly size?: ReadonlyArray<number>
  readonly pointSize?: number
  readonly axes?: ReadonlyArray<{ readonly tag: string; readonly value: number }>
  readonly features?: ReadonlyArray<FeatureSetting>
  readonly direction?: Direction
  readonly script?: string
  readonly language?: string
  readonly level?: number
  readonly selector?: number
  readonly flags: ReadonlyArray<keyof BufferFlags>
  readonly expected: string
}

const packed = (name: string): Uint8Array =>
  brotliDecompressSync(readFileSync(new URL(`./fixtures/harfbuzz/${name}`, import.meta.url)))

const { fonts, groups }: {
  readonly fonts: ReadonlyArray<readonly [name: string, length: number]>
  readonly groups: Readonly<Record<string, ReadonlyArray<Case>>>
} = JSON.parse(new TextDecoder().decode(packed("tests.json.br")))

const files = new Map<string, Uint8Array>()
const bytes = packed("fonts.br")
let start = 0
for (const [name, length] of fonts) files.set(name, bytes.subarray(start, start += length))

const faces = new Map<string, Face>()
const faceOf = ({ face = 0, font }: Case): Face => {
  const key = `${font} ${face}`
  const known = faces.get(key)
  if (known !== undefined) return known
  const read = new Face(fontTables(files.get(font)!, face))
  faces.set(key, read)
  return read
}

/** The glyphs as HarfBuzz's own tool writes them: `glyph=cluster@x,y+width,height#flags`. */
const written = (test: Case): string => {
  const { after = [], before = [], size, text } = test
  const font = new ShapingFont(faceOf(test), {
    axes: test.axes,
    size: size === undefined ? undefined : [size[0]!, size[1] ?? size[0]!]
  })
  const buffer = new GlyphBuffer()
  for (const [i, code] of text.entries()) buffer.push(code, i)
  const script = test.script ??
    Option.getOrUndefined(Arr.findFirst(text, (code) => Option.fromUndefinedOr(scriptOf(code))))
  buffer.direction = test.direction ?? scriptDirection(script) ?? "ltr"
  buffer.level = test.level ?? 0
  buffer.flags = { ...noFlags, ...Record.fromEntries(Arr.map(test.flags, (flag) => [flag, true] as const)) }
  buffer.before = Arr.take(Arr.reverse(before), 5)
  buffer.after = Arr.take(after, 5)
  buffer.notFoundSelector = test.selector
  const { features = [], language, pointSize } = test
  shape(font, buffer, { script, language, features, pointSize })
  const glyphs = Arr.map(Arr.take(buffer.info, buffer.length), (glyph) => {
    const { cluster, id, mask, xAdvance, xOffset, yAdvance, yOffset } = glyph
    const place = xOffset === 0 && yOffset === 0 ? "" : `@${xOffset},${yOffset}`
    const down = yAdvance === 0 ? "" : `,${yAdvance}`
    const flags = mask & glyphFlags.all
    return `${id}=${cluster}${place}+${xAdvance}${down}${flags === 0 ? "" : `#${flags.toString(16)}`}`
  })
  return glyphs.length === 0 ? "" : `[${Arr.join(glyphs, "|")}]`
}

describe("shaping as HarfBuzz does", () => {
  it.each(Record.toEntries(groups))("%s", (_, cases) => {
    const expected = Record.fromEntries(Arr.map(cases, (test) => [test.id, test.expected] as const))
    assert.deepStrictEqual(Record.fromEntries(Arr.map(cases, (test) => [test.id, written(test)] as const)), expected)
  })
})

describe("LookupIndex", () => {
  const startingAt = (own: number): Lookup => {
    const digest = new Digest()
    digest.fill()
    const start = { index: 0, subtable: { apply: () => false, wouldApply: () => false } }
    return { props: 0, reversed: false, digest, startsAt: (glyph) => glyph === own ? [start] : [] }
  }
  const lookups = Arr.makeBy(70, startingAt)

  it("finds the lookups that start in a run, and where", () => {
    const index = new LookupIndex(lookups, 100)
    const run = Arr.map([40, 3, 69, 40, 99], (id) => new Glyph(id, 0))
    index.startRun(run, run.length)
    const slots: Array<number> = []
    for (let slot = index.nextSlot(0, 70); slot < 70; slot = index.nextSlot(slot + 1, 70)) slots.push(slot)
    assert.deepStrictEqual(slots, [3, 40, 69])
    assert.strictEqual(index.nextSlot(4, 30), 30)
    assert.deepStrictEqual([index.next(40, 0), index.next(40, 1), index.next(40, 4)], [0, 3, 5])
  })

  it("follows a glyph that is replaced, by one the font does not have too", () => {
    const index = new LookupIndex(lookups, 10)
    const run = Arr.map([1, 2], (id) => new Glyph(id, 0))
    index.startRun(run, run.length)
    index.replace(1, 64)
    assert.deepStrictEqual([index.next(2, 0), index.next(64, 0), index.nextSlot(3, 70)], [2, 1, 64])
  })
})

it("leaves no holes among the glyphs when a font asks for too much work", () => {
  const buffer = new GlyphBuffer()
  buffer.push(1, 0)
  buffer.start()
  buffer.startWriting()
  for (let i = 0; i < 4; i++) buffer.outputGlyph(2)
  buffer.operations = 1
  assert.isFalse(buffer.moveTo(0))
  assert.deepStrictEqual(Arr.map(Arr.makeBy(buffer.length, (i) => buffer.info[i]), (glyph) => glyph?.id), [
    1,
    0,
    0,
    0,
    1
  ])
})
