import * as Arr from "effect/Array"
import { pipe } from "effect/Function"
import * as Option from "effect/Option"
import * as Str from "effect/String"

const encoder = new TextEncoder()
const decoder = new TextDecoder()
const utf16leDecoder = new TextDecoder("utf-16le")
const utf16beDecoder = new TextDecoder("utf-16be")
const winAnsiDecoder = new TextDecoder("windows-1252")

export const utf8Encode = (text: string): Uint8Array => encoder.encode(text)

export const utf8Decode = (bytes: Uint8Array): string => decoder.decode(bytes)

export const hasUtf16Bom = (bytes: Uint8Array): boolean =>
  bytes.length >= 2 &&
  ((bytes[0] === 0xff && bytes[1] === 0xfe && !(bytes.length >= 4 && bytes[2] === 0 && bytes[3] === 0)) ||
    (bytes[0] === 0xfe && bytes[1] === 0xff))

export const decodeText = (bytes: Uint8Array): string => {
  if (bytes.length >= 2) {
    if (bytes[0] === 0xff && bytes[1] === 0xfe && !(bytes.length >= 4 && bytes[2] === 0 && bytes[3] === 0)) {
      return utf16leDecoder.decode(bytes.subarray(2))
    }
    if (bytes[0] === 0xfe && bytes[1] === 0xff) {
      return utf16beDecoder.decode(bytes.subarray(2))
    }
  }
  const text = decoder.decode(bytes)
  return Str.startsWith("\uFEFF")(text) ? Str.slice(1)(text) : text
}

/** Lossless 1:1 byte-to-code-unit decoding (U+0000..U+00FF), unlike WHATWG `TextDecoder("latin1")` which maps 0x80..0x9F via Windows-1252. */
export const bytesToBinaryString = (bytes: Uint8Array): string => {
  const parts: Array<string> = []
  const chunkSize = 8192
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const end = Math.min(i + chunkSize, bytes.length)
    let chunk = ""
    for (let j = i; j < end; j++) chunk += String.fromCharCode(bytes[j]!)
    parts.push(chunk)
  }
  return parts.length === 1 ? parts[0]! : Arr.join(parts, "")
}

/** Lossless 1:1 code-unit-to-byte encoding (low 8 bits of each code unit). */
export const binaryStringToBytes = (text: string): Uint8Array => {
  const out = new Uint8Array(text.length)
  for (let i = 0; i < text.length; i++) {
    out[i] = Option.getOrElse(Str.charCodeAt(i)(text), () => 0) & 0xff
  }
  return out
}

export const utf16beDecode = (bytes: Uint8Array): string => utf16beDecoder.decode(bytes)

export const winAnsiDecode = (bytes: Uint8Array): string => winAnsiDecoder.decode(bytes)

export const normalizeNewlines = (text: string): string =>
  pipe(text, Str.replaceAll("\r\n", "\n"), Str.replaceAll("\r", "\n"))
