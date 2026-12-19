import { pipe } from "effect/Function"
import * as Str from "effect/String"

const encoder = new TextEncoder()
const decoder = new TextDecoder()
const latin1Decoder = new TextDecoder("latin1")
const utf16beDecoder = new TextDecoder("utf-16be")
const winAnsiDecoder = new TextDecoder("windows-1252")

export const utf8Encode = (text: string): Uint8Array => encoder.encode(text)

export const utf8Decode = (bytes: Uint8Array): string => decoder.decode(bytes)

export const latin1Decode = (bytes: Uint8Array): string => latin1Decoder.decode(bytes)

export const utf16beDecode = (bytes: Uint8Array): string => utf16beDecoder.decode(bytes)

export const winAnsiDecode = (bytes: Uint8Array): string => winAnsiDecoder.decode(bytes)

export const normalizeNewlines = (text: string): string =>
  pipe(text, Str.replaceAll("\r\n", "\n"), Str.replaceAll("\r", "\n"))
