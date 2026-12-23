import * as Num from "effect/Number"
import * as Result from "effect/Result"
import { OfficeError, Unsupported } from "../OfficeError.ts"

export interface ImageInfo {
  readonly extension: "png" | "jpeg"
  readonly contentType: "image/png" | "image/jpeg"
  readonly width: number
  readonly height: number
  /** Colour channels of a JPEG: 1 for gray, 3 for colour, 4 for CMYK. */
  readonly channels?: number | undefined
  /** Whether a JPEG was written by Adobe software, which stores CMYK inverted. */
  readonly adobe?: boolean | undefined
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

const parseImage = (bytes: Uint8Array): Result.Result<ImageInfo, string> => {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (isPng(bytes)) {
    const width = view.getUint32(16, false)
    const height = view.getUint32(20, false)
    if (width <= 0 || height <= 0) return Result.fail("PNG image has invalid dimensions")
    return Result.succeed({ extension: "png", contentType: "image/png", width, height })
  }
  if (bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    let offset = 2
    let adobe = false
    while (offset + 4 <= bytes.length) {
      if (bytes[offset] !== 0xff) break
      while (offset < bytes.length && bytes[offset] === 0xff) offset++
      if (offset >= bytes.length) break
      const marker = bytes[offset++]!
      if (marker === 0xd9 || marker === 0xda) break
      if (marker === 0x01 || Num.between(marker, { minimum: 0xd0, maximum: 0xd8 })) continue
      if (offset + 2 > bytes.length) break
      const length = view.getUint16(offset, false)
      if (length < 2 || offset + length > bytes.length) break
      if (
        marker === 0xee && length >= 7 && String.fromCharCode(...bytes.subarray(offset + 2, offset + 7)) === "Adobe"
      ) {
        adobe = true
      }
      if (isSofMarker(marker) && length >= 7) {
        const height = view.getUint16(offset + 3, false)
        const width = view.getUint16(offset + 5, false)
        if (width <= 0 || height <= 0) return Result.fail("JPEG image has invalid dimensions")
        const channels = bytes[offset + 7]
        return Result.succeed({
          extension: "jpeg",
          contentType: "image/jpeg",
          width,
          height,
          ...(channels === undefined ? {} : { channels }),
          ...(adobe ? { adobe } : {})
        })
      }
      offset += length
    }
    return Result.fail("JPEG image is missing frame dimensions")
  }
  return Result.fail("Only PNG and JPEG images are supported")
}

/** Reads format and pixel dimensions from a PNG or JPEG header, returning `undefined` for unsupported bytes. */
export const tryInspectImage = (bytes: Uint8Array): ImageInfo | undefined => {
  const parsed = parseImage(bytes)
  return Result.isSuccess(parsed) ? parsed.success : undefined
}

/** Reads format and pixel dimensions from a PNG or JPEG header. */
export const inspectImage = (bytes: Uint8Array): ImageInfo => {
  const parsed = parseImage(bytes)
  if (Result.isFailure(parsed)) throw unsupported(parsed.failure)
  return parsed.success
}
