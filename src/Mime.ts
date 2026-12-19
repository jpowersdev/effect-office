/**
 * Parse and serialize MIME entities (RFC 5322, RFC 2045, RFC 2047, RFC 2231).
 *
 * Supports folded headers, RFC 2047 encoded-words, RFC 2231 extended
 * parameters and continuations, IANA charset decoding, `base64` and
 * `quoted-printable` transfer encodings, and recursive `multipart/*` trees.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Effect from "effect/Effect"
import * as Base64 from "effect/encoding/Base64"
import { pipe } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Result from "effect/Result"
import * as Str from "effect/String"
import { binaryStringToBytes, bytesToBinaryString, utf8Decode, utf8Encode } from "./internal/text.ts"
import { OfficeError, Unsupported } from "./OfficeError.ts"

/**
 * A single RFC 5322 header field.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Header {
  readonly name: string
  readonly value: string
}

/**
 * A parsed `Content-Type` or `Content-Disposition` value with parameters.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ParameterizedValue {
  readonly value: string
  readonly params: ReadonlyArray<readonly [string, string]>
}

/**
 * A leaf MIME entity carrying decoded bytes.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface LeafEntity {
  readonly _tag: "Leaf"
  readonly headers: ReadonlyArray<Header>
  readonly body: Uint8Array
}

/**
 * A `multipart/*` MIME entity containing child entities.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface MultipartEntity {
  readonly _tag: "Multipart"
  readonly headers: ReadonlyArray<Header>
  readonly boundary: string
  readonly parts: ReadonlyArray<Entity>
}

/**
 * A MIME entity tree: either a leaf payload or a multipart container.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Entity = LeafEntity | MultipartEntity

const syntaxError = (message: string) => OfficeError.make({ reason: Unsupported.make({ message }) })

/**
 * Finds the first header matching `name` (case-insensitive).
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const getHeader = (headers: ReadonlyArray<Header>, name: string): string | undefined => {
  const lower = Str.toLowerCase(name)
  return Arr.filter(headers, (header) => Str.toLowerCase(header.name) === lower)[0]?.value
}

/**
 * Replaces every header matching `name` (case-insensitive) with a single header,
 * or appends it when absent.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const setHeader = (headers: ReadonlyArray<Header>, name: string, value: string): ReadonlyArray<Header> => {
  const lower = Str.toLowerCase(name)
  const kept = Arr.filter(headers, (header) => Str.toLowerCase(header.name) !== lower)
  return [...kept, { name, value }]
}

/**
 * Decodes raw bytes using an IANA charset label (such as `"utf-8"`,
 * `"iso-8859-1"`, `"windows-1252"`, `"shift_jis"`, `"gbk"`, or `"koi8-r"`),
 * falling back to UTF-8 if the charset is unsupported.
 *
 * @stability experimental
 * @category decoding
 * @since 0.2.0
 */
export const decodeText = (bytes: Uint8Array, charset?: string): string => {
  if (charset === undefined || charset.length === 0) return utf8Decode(bytes)
  const label = Str.toLowerCase(Str.trim(charset))
  if (label === "utf-8" || label === "utf8" || label === "us-ascii" || label === "ascii") {
    return utf8Decode(bytes)
  }
  try {
    return new TextDecoder(label, { fatal: false }).decode(bytes)
  } catch {
    return utf8Decode(bytes)
  }
}

const decodePercentBytes = (encoded: string): Uint8Array => {
  const out: Array<number> = []
  for (let i = 0; i < encoded.length; i++) {
    if (encoded[i] === "%" && i + 2 < encoded.length) {
      const hex = Str.slice(i + 1, i + 3)(encoded)
      if (/^[0-9a-fA-F]{2}$/.test(hex)) {
        out.push(Number.parseInt(hex, 16))
        i += 2
        continue
      }
    }
    out.push(Option.getOrElse(Str.charCodeAt(i)(encoded), () => 0) & 0xff)
  }
  return new Uint8Array(out)
}

/**
 * Decodes an RFC 2231 extended parameter value (`charset'language'value`).
 *
 * @stability experimental
 * @category decoding
 * @since 0.2.0
 */
export const decodeRfc2231 = (raw: string): string => {
  const firstQuote = Option.getOrElse(Str.indexOf("'")(raw), () => -1)
  if (firstQuote < 0) return utf8Decode(decodePercentBytes(raw))
  const secondQuote = Option.getOrElse(Str.indexOf("'")(Str.slice(firstQuote + 1)(raw)), () => -1)
  if (secondQuote < 0) return utf8Decode(decodePercentBytes(raw))
  const charset = Str.slice(0, firstQuote)(raw)
  const encoded = Str.slice(firstQuote + 1 + secondQuote + 1)(raw)
  return decodeText(decodePercentBytes(encoded), charset || "utf-8")
}

/**
 * Encodes a string as an RFC 2231 UTF-8 extended parameter value
 * (`UTF-8''percent-encoded`).
 *
 * @stability experimental
 * @category encoding
 * @since 0.2.0
 */
export const encodeRfc2231 = (value: string): string => {
  const bytes = utf8Encode(value)
  let out = "UTF-8''"
  for (let i = 0; i < bytes.length; i++) {
    const b = bytes[i]!
    const isAttrChar = Num.between(b, { minimum: 0x30, maximum: 0x39 }) ||
      Num.between(b, { minimum: 0x41, maximum: 0x5a }) ||
      Num.between(b, { minimum: 0x61, maximum: 0x7a }) ||
      b === 0x2d || b === 0x2e || b === 0x5f || b === 0x7e
    out += isAttrChar
      ? String.fromCharCode(b)
      : `%${Str.toUpperCase(Str.padStart(2, "0")(b.toString(16)))}`
  }
  return out
}

/**
 * Parses a semicolon-delimited header value such as `text/plain; charset="utf-8"`,
 * including RFC 2231 extended (`param*=`) and continuation (`param*0=`) parameters.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const parseParams = (raw: string): ParameterizedValue => {
  const segments: Array<string> = []
  let start = 0
  let quoted = false
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i]
    if (ch === "\\" && quoted && i + 1 < raw.length) {
      i++
      continue
    }
    if (ch === "\"") quoted = !quoted
    else if (ch === ";" && !quoted) {
      segments.push(Str.trim(Str.slice(start, i)(raw)))
      start = i + 1
    }
  }
  segments.push(Str.trim(Str.slice(start)(raw)))
  const value = Str.toLowerCase(segments[0] ?? "")
  const params: Array<readonly [string, string]> = []
  const continuations = new Map<
    string,
    Array<{ readonly idx: number; readonly val: string; readonly encoded: boolean }>
  >()
  for (const segment of Arr.drop(segments, 1)) {
    const eq = Option.getOrElse(Str.indexOf("=")(segment), () => -1)
    if (eq <= 0) continue
    const key = Str.toLowerCase(Str.trim(Str.slice(0, eq)(segment)))
    let paramVal = Str.trim(Str.slice(eq + 1)(segment))
    if (paramVal.length >= 2 && Str.startsWith("\"")(paramVal) && Str.endsWith("\"")(paramVal)) {
      paramVal = pipe(Str.slice(1, -1)(paramVal), Str.replaceAll("\\\"", "\""), Str.replaceAll("\\\\", "\\"))
    }
    const contMatch = /^([^*]+)\*(\d+)(\*?)$/.exec(key)
    if (contMatch !== null) {
      const base = contMatch[1]!
      const idx = Number(contMatch[2]!)
      const encoded = contMatch[3] === "*"
      let list = continuations.get(base)
      if (list === undefined) {
        list = []
        continuations.set(base, list)
      }
      list.push({ idx, val: paramVal, encoded })
      continue
    }
    if (Str.endsWith("*")(key)) {
      params.push([key, decodeRfc2231(paramVal)])
    } else {
      params.push([key, paramVal])
    }
  }
  for (const [base, chunks] of continuations) {
    const sorted = Arr.sortWith(chunks, (c) => c.idx, Num.Order)
    const isEncoded = Arr.some(sorted, (c) => c.encoded)
    if (!isEncoded) {
      params.push([`${base}*`, Arr.join(Arr.map(sorted, (c) => c.val), "")])
      continue
    }
    // RFC 2231 §4.1: decode percent-escapes only on starred chunks, applying charset once per contiguous starred run
    let charset = "utf-8"
    let decoded = ""
    let starredParts: Array<Uint8Array> = []
    let starredLen = 0
    const flushStarred = () => {
      if (starredParts.length === 0) return
      const merged = new Uint8Array(starredLen)
      let offset = 0
      for (const part of starredParts) {
        merged.set(part, offset)
        offset += part.length
      }
      decoded += decodeText(merged, charset)
      starredParts = []
      starredLen = 0
    }
    for (let i = 0; i < sorted.length; i++) {
      const chunk = sorted[i]!
      if (!chunk.encoded) {
        flushStarred()
        decoded += chunk.val
        continue
      }
      let payload = chunk.val
      if (i === 0) {
        const firstQuote = Option.getOrElse(Str.indexOf("'")(payload), () => -1)
        if (firstQuote >= 0) {
          const secondQuote = Option.getOrElse(Str.indexOf("'")(Str.slice(firstQuote + 1)(payload)), () => -1)
          if (secondQuote >= 0) {
            charset = Str.slice(0, firstQuote)(payload) || "utf-8"
            payload = Str.slice(firstQuote + 1 + secondQuote + 1)(payload)
          }
        }
      }
      const chunkBytes = decodePercentBytes(payload)
      starredParts.push(chunkBytes)
      starredLen += chunkBytes.length
    }
    flushStarred()
    params.push([`${base}*`, decoded])
  }
  return { value, params }
}

/**
 * Looks up a parameter by name (case-insensitive) in a parsed header value,
 * preferring RFC 2231 extended parameters (`name*`) over plain `name` when both exist.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const getParam = (parsed: ParameterizedValue, name: string): string | undefined => {
  const lower = Str.toLowerCase(name)
  const ext = Str.endsWith("*")(lower) ? undefined : Arr.filter(parsed.params, ([key]) => key === `${lower}*`)[0]?.[1]
  return ext ?? Arr.filter(parsed.params, ([key]) => key === lower)[0]?.[1]
}

/**
 * Formats a header value with optional parameters, quoting values when needed.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const formatParams = (
  value: string,
  params: ReadonlyArray<readonly [string, string]>
): string => {
  const formatted = Arr.map(params, ([key, paramVal]) => {
    const needsQuotes = /[\s;,"()<>@:/\\[\]?=]/.test(paramVal)
    const encoded = needsQuotes
      ? `"${pipe(paramVal, Str.replaceAll("\\", "\\\\"), Str.replaceAll("\"", "\\\""))}"`
      : paramVal
    return `; ${key}=${encoded}`
  })
  return `${value}${Arr.join(formatted, "")}`
}

/**
 * Encodes a non-ASCII header value as an RFC 2047 UTF-8 Base64 encoded-word.
 * Pure printable ASCII values are returned unchanged.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encodeHeaderWord = (value: string): string => {
  if (/^[\x20-\x7e]*$/.test(value)) return value
  return `=?UTF-8?B?${Base64.encode(utf8Encode(value))}?=`
}

const byteOf = (char: string): number => Option.getOrElse(Str.charCodeAt(0)(char), () => 0) & 0xff

const decodeQpBytes = (input: string, underscoreAsSpace: boolean): Uint8Array => {
  const out: Array<number> = []
  for (let i = 0; i < input.length; i++) {
    const ch = input[i]!
    if (underscoreAsSpace && ch === "_") {
      out.push(0x20)
    } else if (ch === "=" && i + 2 < input.length) {
      const hex = Str.slice(i + 1, i + 3)(input)
      if (/^[0-9a-fA-F]{2}$/.test(hex)) {
        out.push(Number.parseInt(hex, 16))
        i += 2
        continue
      }
      out.push(0x3d)
    } else {
      out.push(byteOf(ch))
    }
  }
  return new Uint8Array(out)
}

/**
 * Decodes RFC 2047 encoded-words (`=?charset?B|Q?...?=`) inside a header value.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeHeaderWord = (value: string): string => {
  // Collapse whitespace between adjacent encoded-words (RFC 2047 §6.2)
  const collapsed = Str.replace(/\?=\s+=\?/g, "?==?")(value)
  const pattern = /=\?([^?]+)\?([bBqQ])\?([^?]*)\?=/g
  let out = ""
  let cursor = 0
  for (const match of Str.matchAll(pattern)(collapsed)) {
    const index = match.index ?? cursor
    out += Str.slice(cursor, index)(collapsed)
    const charset = match[1] ?? "utf-8"
    const encoding = match[2] ?? ""
    const data = match[3] ?? ""
    if (Str.toUpperCase(encoding) === "B") {
      const decoded = Base64.decode(data)
      out += Result.isSuccess(decoded) ? decodeText(decoded.success, charset) : data
    } else {
      out += decodeText(decodeQpBytes(data, true), charset)
    }
    cursor = index + match[0].length
  }
  return out + Str.slice(cursor)(collapsed)
}

/**
 * Encodes bytes as MIME `quoted-printable` (RFC 2045 §6.7) wrapped at 76 columns.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encodeQuotedPrintable = (bytes: Uint8Array): string => {
  const lines: Array<string> = []
  let current = ""
  const pushToken = (token: string) => {
    if (current.length + token.length > 75) {
      lines.push(`${current}=`)
      current = token
    } else {
      current += token
    }
  }
  for (let i = 0; i < bytes.length; i++) {
    const byte = bytes[i]!
    if (byte === 0x0d && bytes[i + 1] === 0x0a) {
      lines.push(current)
      current = ""
      i++
      continue
    }
    if (byte === 0x0a) {
      lines.push(current)
      current = ""
      continue
    }
    const atLineEnd = i + 1 === bytes.length || bytes[i + 1] === 0x0a ||
      (bytes[i + 1] === 0x0d && bytes[i + 2] === 0x0a)
    const printable = (Num.between(byte, { minimum: 33, maximum: 126 }) && byte !== 61) ||
      ((byte === 32 || byte === 9) && !atLineEnd)
    pushToken(printable ? String.fromCharCode(byte) : `=${Str.toUpperCase(Str.padStart(2, "0")(byte.toString(16)))}`)
  }
  lines.push(current)
  return Arr.join(lines, "\r\n")
}

/**
 * Decodes MIME `quoted-printable` text into raw bytes.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeQuotedPrintable = (text: string): Uint8Array =>
  decodeQpBytes(pipe(text, Str.replaceAll("=\r\n", ""), Str.replaceAll("=\n", "")), false)

const wrapBase64 = (encoded: string): string => {
  const lines: Array<string> = []
  for (let i = 0; i < encoded.length; i += 76) {
    lines.push(Str.slice(i, i + 76)(encoded))
  }
  return Arr.join(lines, "\r\n")
}

const parseHeadersBlock = (block: string): Result.Result<ReadonlyArray<Header>, OfficeError> => {
  if (block.length === 0) return Result.succeed([])
  const rawLines = Str.split(/\r\n|\n|\r/)(block)
  const unfolded: Array<string> = []
  for (const line of rawLines) {
    if ((Str.startsWith(" ")(line) || Str.startsWith("\t")(line)) && unfolded.length > 0) {
      unfolded[unfolded.length - 1] = `${unfolded[unfolded.length - 1]!} ${Str.trim(line)}`
    } else if (line.length > 0) {
      unfolded.push(line)
    }
  }
  const headers: Array<Header> = []
  for (const line of unfolded) {
    const colon = Option.getOrElse(Str.indexOf(":")(line), () => -1)
    if (colon <= 0) return Result.fail(syntaxError(`Invalid MIME header: "${line}"`))
    headers.push({
      name: Str.trim(Str.slice(0, colon)(line)),
      value: Str.trim(Str.slice(colon + 1)(line))
    })
  }
  return Result.succeed(headers)
}

const splitHeaderAndBody = (raw: string): readonly [string, string] => {
  const crlf = Option.getOrElse(Str.indexOf("\r\n\r\n")(raw), () => -1)
  if (crlf >= 0) return [Str.slice(0, crlf)(raw), Str.slice(crlf + 4)(raw)]
  const lf = Option.getOrElse(Str.indexOf("\n\n")(raw), () => -1)
  if (lf >= 0) return [Str.slice(0, lf)(raw), Str.slice(lf + 2)(raw)]
  return [raw, ""]
}

const splitMultipart = (body: string, boundary: string): ReadonlyArray<string> => {
  const delimiter = `--${boundary}`
  const closing = `--${boundary}--`
  const lines = Str.split(/\r\n|\n/)(body)
  const parts: Array<Array<string>> = []
  let current: Array<string> | undefined
  for (const line of lines) {
    const trimmed = Str.trimEnd(line)
    if (trimmed === closing) break
    if (trimmed === delimiter) {
      if (current !== undefined) parts.push(current)
      current = []
    } else if (current !== undefined) {
      current.push(line)
    }
  }
  if (current !== undefined) parts.push(current)
  return Arr.map(parts, (part) => Arr.join(part, "\r\n"))
}

const parseEntityResult = (raw: string, binaryMode = false): Result.Result<Entity, OfficeError> => {
  const [headerBlock, bodyText] = splitHeaderAndBody(raw)
  const decodedHeaderBlock = binaryMode ? utf8Decode(binaryStringToBytes(headerBlock)) : headerBlock
  const parsedHeaders = parseHeadersBlock(decodedHeaderBlock)
  if (Result.isFailure(parsedHeaders)) return Result.fail(parsedHeaders.failure)
  const headers = parsedHeaders.success
  const contentType = parseParams(getHeader(headers, "Content-Type") ?? "text/plain; charset=utf-8")
  if (Str.startsWith("multipart/")(contentType.value)) {
    const boundary = getParam(contentType, "boundary")
    if (boundary === undefined || boundary.length === 0) {
      return Result.fail(syntaxError(`Multipart entity "${contentType.value}" is missing a boundary parameter`))
    }
    const rawParts = splitMultipart(bodyText, boundary)
    const parts: Array<Entity> = []
    for (const rawPart of rawParts) {
      const child = parseEntityResult(rawPart, binaryMode)
      if (Result.isFailure(child)) return Result.fail(child.failure)
      parts.push(child.success)
    }
    return Result.succeed({ _tag: "Multipart", headers, boundary, parts })
  }
  const transfer = Str.toLowerCase(Str.trim(getHeader(headers, "Content-Transfer-Encoding") ?? "7bit"))
  let body: Uint8Array
  if (transfer === "base64") {
    const stripped = Str.replace(/\s+/g, "")(bodyText)
    const decoded = Base64.decodeLenient(stripped)
    if (Result.isFailure(decoded)) {
      return Result.fail(syntaxError(`Invalid base64 MIME body: ${decoded.failure.message}`))
    }
    body = decoded.success
  } else if (transfer === "quoted-printable") {
    body = decodeQuotedPrintable(bodyText)
  } else {
    body = binaryMode ? binaryStringToBytes(bodyText) : utf8Encode(bodyText)
  }
  return Result.succeed({ _tag: "Leaf", headers, body })
}

/**
 * Parses a MIME message or entity from text.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeString: (text: string) => Effect.Effect<Entity, OfficeError> = Effect.fn(
  "Mime.decodeString"
)(
  function*(text: string) {
    return yield* Effect.fromResult(parseEntityResult(text, false))
  }
)

/**
 * Parses a MIME message or entity from raw bytes, preserving 8-bit leaf
 * payloads for charset-aware decoding via `Mime.decodeText`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode: (bytes: Uint8Array) => Effect.Effect<Entity, OfficeError> = Effect.fn(
  "Mime.decode"
)(
  function*(bytes: Uint8Array) {
    return yield* Effect.fromResult(parseEntityResult(bytesToBinaryString(bytes), true))
  }
)

const formatHeaders = (headers: ReadonlyArray<Header>): string =>
  Arr.join(Arr.map(headers, (header) => `${header.name}: ${header.value}`), "\r\n")

/**
 * Serializes a MIME entity tree to RFC 5322 / RFC 2045 text with CRLF endings.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encodeString = (entity: Entity): string => {
  if (entity._tag === "Multipart") {
    const sections = Arr.map(entity.parts, (part) => `--${entity.boundary}\r\n${encodeString(part)}`)
    const body = `${Arr.join(sections, "\r\n")}\r\n--${entity.boundary}--\r\n`
    return `${formatHeaders(entity.headers)}\r\n\r\n${body}`
  }
  const transfer = Str.toLowerCase(Str.trim(getHeader(entity.headers, "Content-Transfer-Encoding") ?? "7bit"))
  const encodedBody = transfer === "base64"
    ? wrapBase64(Base64.encode(entity.body))
    : transfer === "quoted-printable"
    ? encodeQuotedPrintable(entity.body)
    : utf8Decode(entity.body)
  return `${formatHeaders(entity.headers)}\r\n\r\n${encodedBody}`
}

const encodeBytes = (entity: Entity): Uint8Array => {
  if (entity._tag === "Multipart") {
    const parts: Array<Uint8Array> = [utf8Encode(`${formatHeaders(entity.headers)}\r\n\r\n`)]
    for (let i = 0; i < entity.parts.length; i++) {
      if (i > 0) parts.push(utf8Encode("\r\n"))
      parts.push(utf8Encode(`--${entity.boundary}\r\n`))
      parts.push(encodeBytes(entity.parts[i]!))
    }
    parts.push(utf8Encode(`\r\n--${entity.boundary}--\r\n`))
    return Bytes.concat(parts)
  }
  const transfer = Str.toLowerCase(Str.trim(getHeader(entity.headers, "Content-Transfer-Encoding") ?? "7bit"))
  const encodedBody = transfer === "base64"
    ? utf8Encode(wrapBase64(Base64.encode(entity.body)))
    : transfer === "quoted-printable"
    ? utf8Encode(encodeQuotedPrintable(entity.body))
    : entity.body
  return Bytes.concat([utf8Encode(`${formatHeaders(entity.headers)}\r\n\r\n`), encodedBody])
}

/**
 * Serializes a MIME entity tree to raw bytes, preserving UTF-8 headers and
 * exact 8-bit leaf payloads.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (entity: Entity): Effect.Effect<Uint8Array> => Effect.sync(() => encodeBytes(entity))
