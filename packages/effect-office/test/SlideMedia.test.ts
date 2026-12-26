import { assert, describe, it } from "@effect/vitest"
import { decodeMetafile } from "../src/internal/slides/metafile.ts"
import { pictureFile } from "../src/internal/slides/pictureFile.ts"
import { makeWarpMap } from "../src/internal/slides/textWarp.ts"

const enc = new TextEncoder()

const svgWidth = (svg: string): number => {
  const result = pictureFile(enc.encode(svg), "a.svg")
  assert.isDefined(result)
  return result.width
}

const buildWmf = (records: ReadonlyArray<readonly [number, ReadonlyArray<number>]>): Uint8Array => {
  const bodyWords = records.reduce((acc, [, params]) => acc + 3 + params.length, 3)
  const totalWords = 9 + bodyWords
  const buf = new ArrayBuffer(totalWords * 2)
  const view = new DataView(buf)
  let off = 0
  view.setUint16(off, 1, true)
  off += 2
  view.setUint16(off, 9, true)
  off += 2
  view.setUint16(off, 0x0300, true)
  off += 2
  view.setUint32(off, totalWords, true)
  off += 4
  view.setUint16(off, 4, true)
  off += 2
  view.setUint32(off, 16, true)
  off += 4
  view.setUint16(off, 0, true)
  off += 2
  for (const [fn, params] of records) {
    view.setUint32(off, 3 + params.length, true)
    off += 4
    view.setUint16(off, fn, true)
    off += 2
    for (const p of params) {
      view.setInt16(off, p, true)
      off += 2
    }
  }
  view.setUint32(off, 3, true)
  off += 4
  view.setUint16(off, 0, true)
  return new Uint8Array(buf)
}

const buildEmf = (width: number, height: number, records: ReadonlyArray<Uint8Array>): Uint8Array => {
  const hdrSize = 88
  const eofSize = 20
  const bodySize = records.reduce((acc, r) => acc + r.length, 0)
  const totalSize = hdrSize + bodySize + eofSize
  const buf = new ArrayBuffer(totalSize)
  const out = new Uint8Array(buf)
  const view = new DataView(buf)
  view.setUint32(0, 1, true)
  view.setUint32(4, hdrSize, true)
  view.setInt32(8, 0, true)
  view.setInt32(12, 0, true)
  view.setInt32(16, width, true)
  view.setInt32(20, height, true)
  view.setInt32(24, 0, true)
  view.setInt32(28, 0, true)
  view.setInt32(32, width * 100, true)
  view.setInt32(36, height * 100, true)
  view.setUint32(40, 0x464d4520, true)
  view.setUint32(44, 0x00010000, true)
  view.setUint32(48, totalSize, true)
  view.setUint32(52, records.length + 2, true)
  view.setUint16(56, 8, true)
  view.setInt32(72, width, true)
  view.setInt32(76, height, true)
  view.setInt32(80, width, true)
  view.setInt32(84, height, true)
  let off = hdrSize
  for (const r of records) {
    out.set(r, off)
    off += r.length
  }
  view.setUint32(off, 14, true)
  view.setUint32(off + 4, eofSize, true)
  view.setUint32(off + 16, eofSize, true)
  return out
}

const emfRec = (type: number, words: ReadonlyArray<number>): Uint8Array => {
  const size = 8 + words.length * 4
  const buf = new ArrayBuffer(size)
  const view = new DataView(buf)
  view.setUint32(0, type, true)
  view.setUint32(4, size, true)
  for (let i = 0; i < words.length; i++) {
    view.setInt32(8 + i * 4, words[i]!, true)
  }
  return new Uint8Array(buf)
}

describe("SlideMedia", () => {
  describe("pictureFile SVG CSS sizing", () => {
    it("respects @namespace default rules and ignores foreign namespace style elements", () => {
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" class="a" width="100" height="100">` +
              `<style>@namespace "urn:x"; .a { width: 200px }</style></svg>`
          ) - 75
        ),
        1e-6
      )
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" width="100" height="50">` +
              `<metadata><x:style xmlns:x="urn:other">svg{width:200px}</x:style></metadata></svg>`
          ) - 75
        ),
        1e-6
      )
    })

    it("handles CSS comments, escaped selectors, :empty, and :has() structural pseudo-classes", () => {
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" class="a,b" width="100" height="100">` +
              `<style>.a\\,b/*,*/{width:200px}</style></svg>`
          ) - 150
        ),
        1e-6
      )
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" width="100" height="50">` +
              `<style>svg:has(style:empty){width:200px}</style></svg>`
          ) - 75
        ),
        1e-6
      )
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" width="100" height="100">` +
              `<style>svg:not(:empty){width:200px}</style><g/></svg>`
          ) - 150
        ),
        1e-6
      )
    })

    it("evaluates XHTML :checked and Unicode :dir(rtl) inside foreignObject", () => {
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" width="100" height="100">` +
              `<style>svg:has(input:checked){width:200px}</style>` +
              `<foreignObject><input xmlns="http://www.w3.org/1999/xhtml" type="checkbox" checked=""/></foreignObject></svg>`
          ) - 150
        ),
        1e-6
      )
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" width="100" height="50">` +
              `<style>svg:has(:dir(rtl)){width:200px}</style>` +
              `<foreignObject><div xmlns="http://www.w3.org/1999/xhtml" dir="auto">\u05D0</div></foreignObject></svg>`
          ) - 150
        ),
        1e-6
      )
    })

    it("parses CSS font shorthand and resolves em/rem units accurately", () => {
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" font-size="12px" width="10em" style='font:20px "A!"'/>`
          ) - 150
        ),
        1e-6
      )
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" width="2em" height="10" style="font-size:10px;font:20px/**/serif"/>`
          ) - 30
        ),
        1e-6
      )
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" font-size="1cm" width="calc(10px + mod(1em, 1cm))" height="20px"/>`
          ) - 7.5
        ),
        1e-6
      )
    })

    it("evaluates CSS Values 4 math functions, exact rationals, and float64 mod", () => {
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10" style="width:calc(10px * 10px / 5px)"/>`
          ) - 15
        ),
        1e-6
      )
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" width="calc(10px + mod(sin(30deg) * 20px, 10px))" height="10"/>`
          ) - 7.5
        ),
        1e-6
      )
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" width="calc(1pt * (10 + mod(1e16, sqrt(2))))" height="10"/>`
          ) - 11.07571274690934
        ),
        1e-6
      )
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" width="calc(1pt + 100pt * mod(2 * sqrt(2), sqrt(2)))" height="10"/>`
          ) - 1
        ),
        1e-6
      )
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" width="calc((10 + sign(round(exp(-745), exp(-744)))) * 1pt)" height="20pt"/>`
          ) - 10
        ),
        1e-6
      )
      assert.isBelow(
        Math.abs(
          svgWidth(
            `<svg xmlns="http://www.w3.org/2000/svg" width="calc(10pt + 100pt * mod(15 * exp(1), exp(1)) / exp(1))" height="10"/>`
          ) - 10
        ),
        1e-6
      )
    })
  })

  describe("decodeMetafile EMF/WMF rendering", () => {
    it("computes exact XOR color for PATINVERT under nested clips in EMF", () => {
      const emf = buildEmf(100, 100, [
        emfRec(30, [10, 10, 90, 90]),
        emfRec(39, [1, 0, 0x00555555, 0]),
        emfRec(37, [1]),
        emfRec(76, [
          0,
          0,
          100,
          100,
          0,
          0,
          100,
          100,
          0x00f00021,
          0,
          0,
          0x3f800000,
          0,
          0,
          0x3f800000,
          0,
          0,
          0,
          0,
          0,
          0,
          0,
          0
        ]),
        emfRec(30, [20, 20, 80, 80]),
        emfRec(39, [2, 0, 0x00333333, 0]),
        emfRec(37, [2]),
        emfRec(76, [
          0,
          0,
          100,
          100,
          0,
          0,
          100,
          100,
          0x005a0049,
          0,
          0,
          0x3f800000,
          0,
          0,
          0x3f800000,
          0,
          0,
          0,
          0,
          0,
          0,
          0,
          0
        ])
      ])
      const decoded = decodeMetafile(emf, "test.emf")
      assert.isDefined(decoded)
      assert.include(decoded.svg, "#666666")
    })

    it("does not resurrect an empty WMF clip on OFFSETCLIPRGN", () => {
      const wmf = buildWmf([
        [0x020c, [100, 100]],
        [0x0416, [30, 30, 10, 10]],
        [0x0416, [80, 80, 60, 60]],
        [0x0220, [5, 10]],
        [0x041b, [100, 100, 0, 0]]
      ])
      const decoded = decodeMetafile(wmf, "empty-clip.wmf")
      assert.isDefined(decoded)
      assert.include(decoded.svg, `width="0" height="0"`)
    })

    it("keeps WMF SETPIXEL visible with viewport origin offset and scaling", () => {
      const wmf = buildWmf([
        [0x0103, [8]],
        [0x020c, [10, 10]],
        [0x020e, [40, 2560]],
        [0x020d, [20, 10]],
        [0x041f, [0x00ff, 0x0000, 2, 2]]
      ])
      const decoded = decodeMetafile(wmf, "pixel.wmf")
      assert.isDefined(decoded)
      assert.include(decoded.svg, "#ff0000")
      assert.notInclude(decoded.svg, `width="0"`)
    })
  })

  describe("textWarp", () => {
    it("applies horizontal adjustment adj2 to textDoubleWave1", () => {
      const source = { x: 0, y: 0, width: 100, height: 40 }
      const room = { x: 0, y: 0, width: 100, height: 40 }
      const mapA = makeWarpMap({ preset: "textDoubleWave1", adjustments: { adj1: 12500, adj2: 0 } }, source, room)
      const mapB = makeWarpMap({ preset: "textDoubleWave1", adjustments: { adj1: 12500, adj2: 20000 } }, source, room)
      const ptA = mapA(25, 0)
      const ptB = mapB(25, 0)
      assert.isAbove(Math.abs(ptA[0] - ptB[0]), 1)
    })
  })
})
