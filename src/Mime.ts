/**
 * Parse and serialize MIME entities (RFC 5322, RFC 2045, RFC 2047).
 *
 * Designed as a general-purpose encoding layer: headers with folding and
 * encoded-words, `base64` and `quoted-printable` transfer encodings, and
 * recursive `multipart/*` trees.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Base64 from "effect/encoding/Base64"
import { pipe } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Result from "effect/Result"
import * as Str from "effect/String"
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

const utf8Encode = new TextEncoder()
const utf8Decode = new TextDecoder()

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
 * Parses a semicolon-delimited header value such as `text/plain; charset="utf-8"`.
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
  for (const segment of Arr.drop(segments, 1)) {
    const eq = Option.getOrElse(Str.indexOf("=")(segment), () => -1)
    if (eq <= 0) continue
    const key = Str.toLowerCase(Str.trim(Str.slice(0, eq)(segment)))
    let paramVal = Str.trim(Str.slice(eq + 1)(segment))
    if (paramVal.length >= 2 && Str.startsWith("\"")(paramVal) && Str.endsWith("\"")(paramVal)) {
      paramVal = pipe(Str.slice(1, -1)(paramVal), Str.replaceAll("\\\"", "\""), Str.replaceAll("\\\\", "\\"))
    }
    params.push([key, paramVal])
  }
  return { value, params }
}

/**
 * Looks up a parameter by name (case-insensitive) in a parsed header value.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const getParam = (parsed: ParameterizedValue, name: string): string | undefined => {
  const lower = Str.toLowerCase(name)
  return Arr.filter(parsed.params, ([key]) => key === lower)[0]?.[1]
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
  return `=?UTF-8?B?${Base64.encode(utf8Encode.encode(value))}?=`
}

const byteOf = (char: string): number => Option.getOrElse(Str.charCodeAt(0)(char), () => 0) & 0xff

const decodeQBytes = (input: string): Uint8Array => {
  const out: Array<number> = []
  for (let i = 0; i < input.length; i++) {
    const ch = input[i]!
    if (ch === "_") {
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
    const encoding = match[2] ?? ""
    const data = match[3] ?? ""
    if (Str.toUpperCase(encoding) === "B") {
      const decoded = Base64.decode(data)
      out += Result.isSuccess(decoded) ? utf8Decode.decode(decoded.success) : data
    } else {
      out += utf8Decode.decode(decodeQBytes(data))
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
  if (current.length > 0 || lines.length === 0) lines.push(current)
  return Arr.join(lines, "\r\n")
}

/**
 * Decodes MIME `quoted-printable` text into raw bytes.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeQuotedPrintable = (text: string): Uint8Array => {
  const cleaned = pipe(text, Str.replaceAll("=\r\n", ""), Str.replaceAll("=\n", ""))
  const out: Array<number> = []
  for (let i = 0; i < cleaned.length; i++) {
    const ch = cleaned[i]!
    if (ch === "=" && i + 2 < cleaned.length) {
      const hex = Str.slice(i + 1, i + 3)(cleaned)
      if (/^[0-9a-fA-F]{2}$/.test(hex)) {
        out.push(Number.parseInt(hex, 16))
        i += 2
        continue
      }
    }
    out.push(byteOf(ch))
  }
  return new Uint8Array(out)
}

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

const parseEntityResult = (raw: string): Result.Result<Entity, OfficeError> => {
  const [headerBlock, bodyText] = splitHeaderAndBody(raw)
  const parsedHeaders = parseHeadersBlock(headerBlock)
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
      const child = parseEntityResult(rawPart)
      if (Result.isFailure(child)) return Result.fail(child.failure)
      parts.push(child.success)
    }
    return Result.succeed({ _tag: "Multipart", headers, boundary, parts })
  }
  const transfer = Str.toLowerCase(Str.trim(getHeader(headers, "Content-Transfer-Encoding") ?? "7bit"))
  let body: Uint8Array
  if (transfer === "base64") {
    const stripped = Str.replace(/\s+/g, "")(bodyText)
    const decoded = Base64.decode(stripped)
    if (Result.isFailure(decoded)) {
      return Result.fail(syntaxError(`Invalid base64 MIME body: ${decoded.failure.message}`))
    }
    body = decoded.success
  } else if (transfer === "quoted-printable") {
    body = decodeQuotedPrintable(bodyText)
  } else {
    body = utf8Encode.encode(bodyText)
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
export const decodeString: (text: string) => Effect.Effect<Entity, OfficeError> = Effect.fn("Mime.decodeString")(
  function*(text: string) {
    return yield* Effect.fromResult(parseEntityResult(text))
  }
)

/**
 * Parses a MIME message or entity from UTF-8 bytes.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode: (bytes: Uint8Array) => Effect.Effect<Entity, OfficeError> = (bytes) =>
  decodeString(utf8Decode.decode(bytes))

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
    : utf8Decode.decode(entity.body)
  return `${formatHeaders(entity.headers)}\r\n\r\n${encodedBody}`
}

/**
 * Serializes a MIME entity tree to UTF-8 bytes.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (entity: Entity): Effect.Effect<Uint8Array> =>
  Effect.sync(() => utf8Encode.encode(encodeString(entity)))
