import { assert, describe, it } from "@effect/vitest"
import * as Effect from "effect/Effect"
import { pipe } from "effect/Function"
import * as Bitmap from "../src/Bitmap.ts"
import { decodePngForPdf } from "../src/internal/pdfObjects.ts"
import { decodeJpeg } from "../src/internal/render/jpeg.ts"

type Pixel = readonly [r: number, g: number, b: number, a: number]

const bitmap = (width: number, height: number, at: (x: number, y: number) => Pixel): Bitmap.Bitmap => {
  const data = new Uint8ClampedArray(width * height * 4)
  for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) data.set(at(x, y), (y * width + x) * 4)
  return { width, height, data }
}

/** The pixels of a PNG as this package reads them. */
const readBack = (png: Uint8Array) =>
  Effect.map(decodePngForPdf(png), ({ alpha, height, rgb, width }) =>
    bitmap(width, height, (x, y) => {
      const i = y * width + x
      return [rgb[i * 3]!, rgb[i * 3 + 1]!, rgb[i * 3 + 2]!, alpha === undefined ? 255 : alpha[i]!]
    }))

const colorType = (png: Uint8Array) => png[25]

describe("Bitmap.encodePng", () => {
  const cases: ReadonlyArray<readonly [name: string, type: number, at: (x: number, y: number) => Pixel]> = [
    ["colour", 2, (x, y) => [x * 9, y * 11, (x * y) & 255, 255]],
    ["colour with transparency", 6, (x, y) => [x * 9, y * 11, 40, (x * 10) & 255]],
    ["gray", 0, (x, y) => [x * y, x * y, x * y, 255]],
    ["gray with transparency", 4, (x, y) => [x + y, x + y, x + y, y * 5]]
  ]
  for (const [name, type, at] of cases) {
    it.effect(`keeps every pixel of a bitmap in ${name}`, () =>
      Effect.gen(function*() {
        const source = bitmap(23, 17, at)
        const png = yield* Bitmap.encodePng(source)
        assert.strictEqual(colorType(png), type)
        const kept = yield* readBack(png)
        assert.deepStrictEqual(kept, source)
      }))
  }

  it.effect("fails when the bytes do not match the size", () =>
    Effect.gen(function*() {
      const error = yield* Effect.flip(Bitmap.encodePng({ width: 2, height: 2, data: new Uint8ClampedArray(12) }))
      assert.strictEqual(error.reason._tag, "Unsupported")
    }))
})

describe("Bitmap.encodeJpeg", () => {
  const smooth = bitmap(37, 29, (x, y) => [x * 6, y * 8, 255 - x * 6, 255])
  const read = (jpeg: Uint8Array) => decodeJpeg(jpeg, 1e6)!
  const worst = (source: Bitmap.Bitmap, jpeg: Uint8Array) => {
    const { components, data } = read(jpeg)
    let most = 0
    for (let i = 0; i < source.width * source.height; i++) {
      for (let c = 0; c < 3; c++) {
        most = Math.max(most, Math.abs(data[i * components + (components === 1 ? 0 : c)]! - source.data[i * 4 + c]!))
      }
    }
    return most
  }

  it.effect("stays close to the pixels, at a size that need not fill whole blocks", () =>
    Effect.gen(function*() {
      const jpeg = yield* Bitmap.encodeJpeg(smooth, { quality: 100 })
      assert.deepStrictEqual([read(jpeg).width, read(jpeg).height, read(jpeg).components], [37, 29, 3])
      assert.isBelow(worst(smooth, jpeg), 6)
      const normal = yield* Bitmap.encodeJpeg(smooth)
      assert.isBelow(worst(smooth, normal), 30)
    }))

  it.effect("makes smaller files at lower quality", () =>
    Effect.gen(function*() {
      const noisy = bitmap(64, 64, (x, y) => [(x * 37 + y * 91) & 255, (x * 13) & 255, (y * 29) & 255, 255])
      const [low, high] = [
        yield* Bitmap.encodeJpeg(noisy, { quality: 20 }),
        yield* Bitmap.encodeJpeg(noisy, { quality: 90 })
      ]
      assert.isBelow(low.length, high.length / 2)
    }))

  it.effect("stores a bitmap without colour as one channel", () =>
    Effect.gen(function*() {
      const gray = bitmap(20, 20, (x, y) => [x * 6 + y * 6, x * 6 + y * 6, x * 6 + y * 6, 255])
      const jpeg = yield* Bitmap.encodeJpeg(gray, { quality: 95 })
      assert.strictEqual(read(jpeg).components, 1)
      assert.isBelow(worst(gray, jpeg), 5)
    }))

  it.effect("puts what is see-through over the background", () =>
    Effect.gen(function*() {
      const clear = bitmap(8, 8, () => [0, 0, 0, 0])
      const onWhite = yield* Bitmap.encodeJpeg(clear)
      assert.strictEqual(read(onWhite).data[0], 255)
      const onRed = yield* pipe(clear, Bitmap.encodeJpeg({ background: "#FF0000", quality: 100 }))
      const { data } = read(onRed)
      assert.closeTo(data[0]!, 255, 2)
      assert.closeTo(data[1]!, 0, 2)
    }))

  it.effect("fails for more pixels than the format allows", () =>
    Effect.gen(function*() {
      const wide = { width: 65_536, height: 1, data: new Uint8ClampedArray(65_536 * 4) }
      assert.strictEqual((yield* Effect.flip(Bitmap.encodeJpeg(wide))).reason._tag, "Unsupported")
    }))
})
