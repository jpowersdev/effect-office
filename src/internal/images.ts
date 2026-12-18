import * as Num from "effect/Number"
import { OfficeError, Unsupported } from "../OfficeError.ts"

export interface ImageInfo {
  readonly extension: "png" | "jpeg"
  readonly contentType: "image/png" | "image/jpeg"
  readonly width: number
  readonly height: number
}

const unsupported = (message: string) => OfficeError.make({ reason: Unsupported.make({ message }) })

const isPng = (bytes: Uint8Array): boolean =>
  bytes.length >= 24 &&
  bytes[0] === 0x89 &&
  bytes[1] === 0x50 &&
  bytes[2] === 0x4e &&
  bytes[3] === 0x47 &&
  bytes[4] === 0x0d &&
  bytes[5] === 0x0a &&
  bytes[6] === 0x1a &&
  bytes[7] === 0x0a

const isSofMarker = (marker: number): boolean =>
  Num.between(marker, { minimum: 0xc0, maximum: 0xcf }) &&
  marker !== 0xc4 &&
  marker !== 0xc8 &&
  marker !== 0xcc

const readUint16 = (bytes: Uint8Array, offset: number): number => (bytes[offset]! << 8) | bytes[offset + 1]!

const readUint32 = (bytes: Uint8Array, offset: number): number =>
  ((bytes[offset]! << 24) >>> 0) + (bytes[offset + 1]! << 16) + (bytes[offset + 2]! << 8) + bytes[offset + 3]!

/** Reads format and pixel dimensions from a PNG or JPEG header. */
export const inspectImage = (bytes: Uint8Array): ImageInfo => {
  if (isPng(bytes)) {
    const width = readUint32(bytes, 16)
    const height = readUint32(bytes, 20)
    if (width <= 0 || height <= 0) throw unsupported("PNG image has invalid dimensions")
    return { extension: "png", contentType: "image/png", width, height }
  }
  if (bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    let offset = 2
    while (offset + 4 <= bytes.length) {
      if (bytes[offset] !== 0xff) break
      while (offset < bytes.length && bytes[offset] === 0xff) offset++
      if (offset >= bytes.length) break
      const marker = bytes[offset++]!
      if (marker === 0xd9 || marker === 0xda) break
      if (marker === 0x01 || Num.between(marker, { minimum: 0xd0, maximum: 0xd8 })) continue
      if (offset + 2 > bytes.length) break
      const length = readUint16(bytes, offset)
      if (length < 2 || offset + length > bytes.length) break
      if (isSofMarker(marker) && length >= 7) {
        const height = readUint16(bytes, offset + 3)
        const width = readUint16(bytes, offset + 5)
        if (width <= 0 || height <= 0) throw unsupported("JPEG image has invalid dimensions")
        return { extension: "jpeg", contentType: "image/jpeg", width, height }
      }
      offset += length
    }
    throw unsupported("JPEG image is missing frame dimensions")
  }
  throw unsupported("Only PNG and JPEG images are supported")
}
