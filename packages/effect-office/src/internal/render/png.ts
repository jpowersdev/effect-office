/**
 * Writes PNG files.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Effect from "effect/Effect"
import type { OfficeError } from "../../OfficeError.ts"
import { deflateZlib } from "../pdfObjects.ts"
import { utf8Encode } from "../text.ts"

/** What the pixels need: whether any is see-through, and whether any has a colour. */
export const surveyPixels = (data: ArrayLike<number>): { readonly opaque: boolean; readonly gray: boolean } => {
  let opaque = true
  let gray = true
  for (let i = 0; i < data.length && (opaque || gray); i += 4) {
    if (data[i + 3] !== 255) opaque = false
    if (data[i] !== data[i + 1] || data[i] !== data[i + 2]) gray = false
  }
  return { opaque, gray }
}

let crcTable: Uint32Array | undefined

const crc32 = (bytes: Uint8Array): number => {
  crcTable ??= Uint32Array.from({ length: 256 }, (_, n) => {
    let c = n
    for (let k = 0; k < 8; k++) c = (c & 1) === 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    return c
  })
  let crc = 0xffffffff
  for (let i = 0; i < bytes.length; i++) crc = crcTable[(crc ^ bytes[i]!) & 255]! ^ (crc >>> 8)
  return (crc ^ 0xffffffff) >>> 0
}

const chunk = (type: string, data: Uint8Array): Uint8Array => {
  const out = new Uint8Array(data.length + 12)
  const view = new DataView(out.buffer)
  view.setUint32(0, data.length)
  out.set(utf8Encode(type), 4)
  out.set(data, 8)
  view.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)))
  return out
}

/** The way of the five to write each row that leaves the smallest numbers, which compress best. */
const filterRows = (rows: Uint8Array, rowBytes: number, pixelBytes: number): Uint8Array => {
  const height = rows.length / rowBytes
  const out = new Uint8Array(height * (rowBytes + 1))
  const tries = Arr.makeBy(5, () => new Uint8Array(rowBytes))
  const costs = new Float64Array(5)
  for (let y = 0; y < height; y++) {
    const at = y * rowBytes
    costs.fill(0)
    for (let x = 0; x < rowBytes; x++) {
      const value = rows[at + x]!
      const left = x < pixelBytes ? 0 : rows[at + x - pixelBytes]!
      const up = y === 0 ? 0 : rows[at + x - rowBytes]!
      const corner = x < pixelBytes || y === 0 ? 0 : rows[at + x - rowBytes - pixelBytes]!
      const toLeft = Math.abs(up - corner)
      const toUp = Math.abs(left - corner)
      const toCorner = Math.abs(left + up - 2 * corner)
      const nearest = toLeft <= toUp && toLeft <= toCorner ? left : toUp <= toCorner ? up : corner
      for (let k = 0; k < 5; k++) {
        const guess = k === 0 ? 0 : k === 1 ? left : k === 2 ? up : k === 3 ? (left + up) >> 1 : nearest
        const byte = (value - guess) & 255
        tries[k]![x] = byte
        costs[k]! += byte < 128 ? byte : 256 - byte
      }
    }
    let best = 0
    for (let k = 1; k < 5; k++) if (costs[k]! < costs[best]!) best = k
    out[y * (rowBytes + 1)] = best
    out.set(tries[best]!, y * (rowBytes + 1) + 1)
  }
  return out
}

/** Writes RGBA pixels as a PNG, without the channels they do not need. */
export const writePng = (
  width: number,
  height: number,
  data: ArrayLike<number>
): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.gen(function*() {
    const { gray, opaque } = surveyPixels(data)
    const channels = (gray ? 1 : 3) + (opaque ? 0 : 1)
    const rows = new Uint8Array(width * height * channels)
    for (let from = 0, to = 0; from < width * height * 4; from += 4) {
      rows[to++] = data[from]!
      if (!gray) {
        rows[to++] = data[from + 1]!
        rows[to++] = data[from + 2]!
      }
      if (!opaque) rows[to++] = data[from + 3]!
    }
    const header = new Uint8Array(13)
    const view = new DataView(header.buffer)
    view.setUint32(0, width)
    view.setUint32(4, height)
    header[8] = 8
    header[9] = (gray ? 0 : 2) + (opaque ? 0 : 4)
    const packed = yield* deflateZlib(filterRows(rows, width * channels, channels))
    return Bytes.concat([
      new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
      chunk("IHDR", header),
      chunk("IDAT", packed),
      chunk("IEND", new Uint8Array())
    ])
  })
