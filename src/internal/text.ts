import { pipe } from "effect/Function"
import * as Str from "effect/String"

const encoder = new TextEncoder()
const decoder = new TextDecoder()

export const utf8Encode = (text: string): Uint8Array => encoder.encode(text)

export const utf8Decode = (bytes: Uint8Array): string => decoder.decode(bytes)

export const normalizeNewlines = (text: string): string =>
  pipe(text, Str.replaceAll("\r\n", "\n"), Str.replaceAll("\r", "\n"))
