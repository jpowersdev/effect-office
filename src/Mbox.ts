/**
 * Read, index, and write `.mbox` email archives (`mboxo`, `mboxrd`, `mboxcl`,
 * `mboxcl2`) as `Effect` streams and channels of `Eml.Email` messages.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Cause from "effect/Cause"
import * as Channel from "effect/Channel"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Pull from "effect/Pull"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import * as Eml from "./Eml.ts"
import { normalizeNewlines, utf8Decode, utf8Encode } from "./internal/text.ts"
import type { OfficeError } from "./OfficeError.ts"

/**
 * Mbox variant controlling `From ` escaping and `Content-Length` handling.
 *
 * **Details**
 *
 * - `"mboxrd"` (default): reversible `>*From ` escaping
 * - `"mboxo"`: escapes only unquoted `From ` lines
 * - `"mboxcl"`: `mboxo` escaping plus `Content-Length` header
 * - `"mboxcl2"`: no `From ` escaping; relies on `Content-Length` header
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type MboxMode = "mboxrd" | "mboxo" | "mboxcl" | "mboxcl2"

/**
 * Options for reading or writing `.mbox` archives.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface MboxOptions {
  readonly mode?: MboxMode | undefined
}

/**
 * Byte-offset index entry for random-access seeking into an `.mbox` archive.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface IndexEntry {
  readonly index: number
  readonly offset: number
  readonly length: number
  readonly fromLine: string
  readonly envelopeFrom: string
  readonly envelopeDate: string
}

/**
 * One message in an `.mbox` archive, pairing its `From ` envelope line with
 * the decoded `Eml.Email`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Entry {
  readonly _tag: "Entry"
  readonly envelopeFrom: string
  readonly envelopeDate: string
  readonly email: Eml.Email
}

const formatAsctime = (date: DateTime.Utc): string => {
  const [dayComma, dd, month, year, time] = Str.split(" ")(DateTime.toDateUtc(date).toUTCString())
  const day = Str.startsWith("0")(dd!) ? ` ${Str.slice(1)(dd!)}` : dd!
  return `${Str.slice(0, 3)(dayComma!)} ${month!} ${day} ${time!} ${year!}`
}

const extractEnvelopeSender = (email: Eml.Email): string => {
  const raw = Eml.from(email) ?? ""
  const angle = /<([^>\s]+)>/.exec(raw)
  if (angle !== null) return angle[1]!
  const trimmed = Str.trim(raw)
  return trimmed.length > 0 && !Str.includes(" ")(trimmed) ? trimmed : "MAILER-DAEMON"
}

const parseFromLine = (line: string): { readonly envelopeFrom: string; readonly envelopeDate: string } => {
  const rest = Str.slice(5)(line)
  const match = /^(\S+)\s+(.*)$/.exec(rest)
  return match === null
    ? { envelopeFrom: Str.trim(rest) || "MAILER-DAEMON", envelopeDate: "" }
    : { envelopeFrom: match[1]!, envelopeDate: Str.trim(match[2]!) }
}

const escapeMboxLine = (line: string, mode: MboxMode): string => {
  if (mode === "mboxcl2") return line
  if (mode === "mboxo" || mode === "mboxcl") return Str.startsWith("From ")(line) ? `>${line}` : line
  return /^>*From /.test(line) ? `>${line}` : line
}

const hasFromPrefixAt = (bytes: Uint8Array, pos: number): boolean =>
  pos + 5 <= bytes.length &&
  bytes[pos] === 0x46 && // F
  bytes[pos + 1] === 0x72 && // r
  bytes[pos + 2] === 0x6f && // o
  bytes[pos + 3] === 0x6d && // m
  bytes[pos + 4] === 0x20 // ' '

const unescapeMboxLineBytes = (line: Uint8Array, mode: MboxMode): Uint8Array => {
  if (mode === "mboxcl2") return line
  if (mode === "mboxo" || mode === "mboxcl") {
    return line.length >= 6 && line[0] === 0x3e && hasFromPrefixAt(line, 1) ? line.subarray(1) : line
  }
  let quotes = 0
  while (quotes < line.length && line[quotes] === 0x3e) quotes++
  return quotes > 0 && hasFromPrefixAt(line, quotes) ? line.subarray(1) : line
}

interface RawRecord {
  readonly envelopeFrom: string
  readonly envelopeDate: string
  readonly lines: ReadonlyArray<Uint8Array>
  readonly exactBody?: Uint8Array | undefined
}

const crlfBytes = new Uint8Array([0x0d, 0x0a])

const unescapeMboxBodyPreservingLineEndings = (bytes: Uint8Array): Uint8Array => {
  const chunks: Array<Uint8Array> = []
  let segmentStart = 0
  let pos = 0
  while (pos < bytes.length) {
    if (pos + 6 <= bytes.length && bytes[pos] === 0x3e && hasFromPrefixAt(bytes, pos + 1)) {
      if (pos > segmentStart) chunks.push(bytes.subarray(segmentStart, pos))
      segmentStart = pos + 1
    }
    while (pos < bytes.length && bytes[pos] !== 0x0a) pos++
    if (pos < bytes.length) pos++
  }
  if (segmentStart === 0) return bytes
  if (segmentStart < bytes.length) chunks.push(bytes.subarray(segmentStart))
  return Bytes.concat(chunks)
}

const escapeMboxBodyPreservingLineEndings = (bytes: Uint8Array): Uint8Array => {
  const chunks: Array<Uint8Array> = []
  let segmentStart = 0
  let pos = 0
  while (pos < bytes.length) {
    if (hasFromPrefixAt(bytes, pos)) {
      if (pos > segmentStart) chunks.push(bytes.subarray(segmentStart, pos))
      chunks.push(gtByte)
      segmentStart = pos
    }
    while (pos < bytes.length && bytes[pos] !== 0x0a) pos++
    if (pos < bytes.length) pos++
  }
  if (chunks.length === 0) return bytes
  if (segmentStart < bytes.length) chunks.push(bytes.subarray(segmentStart))
  return Bytes.concat(chunks)
}

const splitHeaderAndBodyBytes = (
  raw: Uint8Array
): { readonly headerBytes: Uint8Array; readonly bodyBytes: Uint8Array } | undefined => {
  let cursor = 0
  while (cursor < raw.length) {
    let le = cursor
    while (le < raw.length && raw[le] !== 0x0a) le++
    const trimmedEnd = le > cursor && raw[le - 1] === 0x0d ? le - 1 : le
    if (trimmedEnd === cursor) {
      return {
        headerBytes: raw.subarray(0, cursor),
        bodyBytes: le < raw.length ? raw.subarray(le + 1) : new Uint8Array(0)
      }
    }
    cursor = le < raw.length ? le + 1 : raw.length
  }
  return undefined
}

const decodeRecord = (record: RawRecord, mode: MboxMode): Effect.Effect<Entry, OfficeError> => {
  if (record.exactBody !== undefined) {
    const headerChunks: Array<Uint8Array> = []
    for (let i = 0; i < record.lines.length; i++) {
      if (i > 0) headerChunks.push(crlfBytes)
      headerChunks.push(unescapeMboxLineBytes(record.lines[i]!, mode))
    }
    const bodyBytes = mode === "mboxcl2"
      ? record.exactBody
      : unescapeMboxBodyPreservingLineEndings(record.exactBody)
    const rawMessage = Bytes.concat([...headerChunks, crlfBytes, crlfBytes, bodyBytes])
    return Eml.decode(rawMessage).pipe(
      Effect.map((email): Entry => ({
        _tag: "Entry",
        envelopeFrom: record.envelopeFrom,
        envelopeDate: record.envelopeDate,
        email
      }))
    )
  }
  let lines = record.lines
  while (lines.length > 0 && lines[lines.length - 1]!.length === 0) {
    lines = Arr.dropRight(lines, 1)
  }
  const chunks: Array<Uint8Array> = []
  for (let i = 0; i < lines.length; i++) {
    if (i > 0) chunks.push(crlfBytes)
    chunks.push(unescapeMboxLineBytes(lines[i]!, mode))
  }
  const rawMessage = Bytes.concat(chunks)
  return Eml.decode(rawMessage).pipe(
    Effect.map((email): Entry => ({
      _tag: "Entry",
      envelopeFrom: record.envelopeFrom,
      envelopeDate: record.envelopeDate,
      email
    }))
  )
}

const splitByteLines = (bytes: Uint8Array): ReadonlyArray<Uint8Array> => {
  const out: Array<Uint8Array> = []
  let start = 0
  for (let i = 0; i < bytes.length; i++) {
    if (bytes[i] === 0x0a) {
      const end = i > start && bytes[i - 1] === 0x0d ? i - 1 : i
      out.push(bytes.subarray(start, end))
      start = i + 1
    }
  }
  if (start <= bytes.length) {
    const end = bytes.length > start && bytes[bytes.length - 1] === 0x0d ? bytes.length - 1 : bytes.length
    out.push(bytes.subarray(start, end))
  }
  return out
}

const parseContentLengthHeader = (headerBlock: string): number | undefined => {
  const m = /^Content-Length:\s*(\d+)\s*$/im.exec(headerBlock)
  if (m === null) return undefined
  const parsed = Num.parse(m[1]!)
  return Option.isSome(parsed) && parsed.value >= 0 ? Math.trunc(parsed.value) : undefined
}

const splitRecordsFromBytes = (bytes: Uint8Array, mode: MboxMode): ReadonlyArray<RawRecord> => {
  if (mode === "mboxcl" || mode === "mboxcl2") {
    const entries = index(bytes, { mode })
    return Arr.map(entries, (entry): RawRecord => {
      const slice = bytes.subarray(entry.offset, entry.offset + entry.length)
      let firstNl = 0
      while (firstNl < slice.length && slice[firstNl] !== 0x0a) firstNl++
      const msgBytes = firstNl < slice.length ? slice.subarray(firstNl + 1) : new Uint8Array(0)
      // Scan headers until blank line to respect exact Content-Length bytes when declared
      let cursor = 0
      let headersEnd = -1
      let bodyStart = -1
      while (cursor < msgBytes.length) {
        let le = cursor
        while (le < msgBytes.length && msgBytes[le] !== 0x0a) le++
        const trimmedEnd = le > cursor && msgBytes[le - 1] === 0x0d ? le - 1 : le
        if (trimmedEnd === cursor) {
          headersEnd = cursor
          bodyStart = Math.min(msgBytes.length, le + 1)
          break
        }
        cursor = Math.min(msgBytes.length, le + 1)
      }
      if (headersEnd >= 0 && bodyStart >= 0) {
        const headerSlice = msgBytes.subarray(0, headersEnd)
        const cl = parseContentLengthHeader(utf8Decode(headerSlice))
        if (cl !== undefined) {
          let headerLines = splitByteLines(headerSlice)
          if (headerLines.length > 0 && headerLines[headerLines.length - 1]!.length === 0) {
            headerLines = Arr.dropRight(headerLines, 1)
          }
          const exactBody = msgBytes.subarray(bodyStart, Math.min(msgBytes.length, bodyStart + cl))
          return {
            envelopeFrom: entry.envelopeFrom,
            envelopeDate: entry.envelopeDate,
            lines: headerLines,
            exactBody
          }
        }
      }
      return {
        envelopeFrom: entry.envelopeFrom,
        envelopeDate: entry.envelopeDate,
        lines: splitByteLines(msgBytes)
      }
    })
  }
  const lines = splitByteLines(bytes)
  const records: Array<RawRecord> = []
  let current: { envelopeFrom: string; envelopeDate: string; lines: Array<Uint8Array> } | undefined

  for (const line of lines) {
    if (hasFromPrefixAt(line, 0)) {
      if (current !== undefined) records.push(current)
      const parsed = parseFromLine(utf8Decode(line))
      current = { envelopeFrom: parsed.envelopeFrom, envelopeDate: parsed.envelopeDate, lines: [] }
      continue
    }
    if (current !== undefined) {
      current.lines.push(line)
    }
  }
  if (current !== undefined) records.push(current)
  return records
}

const splitRecords = (text: string, mode: MboxMode): ReadonlyArray<RawRecord> =>
  splitRecordsFromBytes(utf8Encode(text), mode)

/**
 * Scans raw `.mbox` bytes and returns the byte offset and length of each
 * message (including its leading `From ` separator line) for O(1) random access.
 * Pass `bytes.subarray(entry.offset, entry.offset + entry.length)` to `Mbox.decode`.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const index = (bytes: Uint8Array, options?: MboxOptions): ReadonlyArray<IndexEntry> => {
  const mode: MboxMode = options?.mode ?? "mboxrd"
  const useContentLength = mode === "mboxcl" || mode === "mboxcl2"
  const out: Array<IndexEntry> = []
  const n = bytes.length
  const findLineEnd = (pos: number): number => {
    let p = pos
    while (p < n && bytes[p] !== 0x0a) p++
    return p
  }
  const startsWithFromAt = (pos: number): boolean =>
    pos + 5 <= n &&
    bytes[pos] === 0x46 && // F
    bytes[pos + 1] === 0x72 && // r
    bytes[pos + 2] === 0x6f && // o
    bytes[pos + 3] === 0x6d && // m
    bytes[pos + 4] === 0x20 // ' '

  let pos = 0
  // Find first From_ line
  while (pos < n && !startsWithFromAt(pos)) {
    pos = findLineEnd(pos) + 1
  }
  while (pos < n) {
    const start = pos
    const lineEnd = findLineEnd(pos)
    const rawFromEnd = lineEnd > start && bytes[lineEnd - 1] === 0x0d ? lineEnd - 1 : lineEnd
    const fromLine = utf8Decode(bytes.subarray(start, rawFromEnd))
    const parsed = parseFromLine(fromLine)
    let cursor = Math.min(n, lineEnd + 1)

    if (useContentLength) {
      // Scan headers until blank line
      const headersStart = cursor
      let headersEnd = cursor
      while (cursor < n) {
        const le = findLineEnd(cursor)
        const trimmedEnd = le > cursor && bytes[le - 1] === 0x0d ? le - 1 : le
        if (trimmedEnd === cursor) {
          headersEnd = cursor
          cursor = Math.min(n, le + 1)
          break
        }
        cursor = Math.min(n, le + 1)
      }
      const cl = parseContentLengthHeader(utf8Decode(bytes.subarray(headersStart, headersEnd)))
      if (cl !== undefined) {
        cursor = Math.min(n, cursor + cl)
        // Skip optional trailing newline(s) until next From_ line or EOF
        while (cursor < n && !startsWithFromAt(cursor)) {
          cursor = Math.min(n, findLineEnd(cursor) + 1)
        }
        out.push({
          index: out.length,
          offset: start,
          length: cursor - start,
          fromLine,
          envelopeFrom: parsed.envelopeFrom,
          envelopeDate: parsed.envelopeDate
        })
        pos = cursor
        continue
      }
    }

    // Standard scan until next From_ separator at line start
    while (cursor < n && !startsWithFromAt(cursor)) {
      cursor = Math.min(n, findLineEnd(cursor) + 1)
    }
    out.push({
      index: out.length,
      offset: start,
      length: cursor - start,
      fromLine,
      envelopeFrom: parsed.envelopeFrom,
      envelopeDate: parsed.envelopeDate
    })
    pos = cursor
  }
  return out
}

/**
 * Decodes an `.mbox` string into a stream of `Entry` records.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeString = (text: string, options?: MboxOptions): Stream.Stream<Entry, OfficeError> => {
  const mode: MboxMode = options?.mode ?? "mboxrd"
  return Stream.fromIterable(splitRecords(text, mode)).pipe(Stream.mapEffect((r) => decodeRecord(r, mode)))
}

/**
 * Decodes UTF-8 `.mbox` bytes into a stream of `Entry` records.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode = (bytes: Uint8Array, options?: MboxOptions): Stream.Stream<Entry, OfficeError> => {
  const mode: MboxMode = options?.mode ?? "mboxrd"
  return Stream.fromIterable(splitRecordsFromBytes(bytes, mode)).pipe(Stream.mapEffect((r) => decodeRecord(r, mode)))
}

interface RawByteLine {
  readonly bytes: Uint8Array
  readonly rawBytes: Uint8Array
  readonly byteLength: number
  readonly eof?: boolean | undefined
}

type StreamChunkEvent =
  | { readonly _tag: "Chunk"; readonly bytes: Uint8Array }
  | { readonly _tag: "End" }

const splitRawByteLines = <E, R>(
  chunks: Stream.Stream<Uint8Array, E, R>
): Stream.Stream<RawByteLine, E, R> =>
  chunks.pipe(
    Stream.map((bytes): StreamChunkEvent => ({ _tag: "Chunk", bytes })),
    Stream.concat(Stream.make({ _tag: "End" } as StreamChunkEvent)),
    Stream.mapAccum(
      (): Array<Uint8Array> => [],
      (pending, event): readonly [Array<Uint8Array>, ReadonlyArray<RawByteLine>] => {
        if (event._tag === "End") {
          const out: Array<RawByteLine> = []
          if (pending.length > 0) {
            const raw = pending.length === 1 ? pending[0]! : Bytes.concat(pending)
            const trimmedEnd = raw.length > 0 && raw[raw.length - 1] === 0x0d ? raw.length - 1 : raw.length
            out.push({ bytes: raw.subarray(0, trimmedEnd), rawBytes: raw, byteLength: raw.length })
          }
          out.push({ bytes: new Uint8Array(0), rawBytes: new Uint8Array(0), byteLength: 0, eof: true })
          return [[], out]
        }
        const chunk = event.bytes
        if (chunk.length === 0) return [pending, []]
        const out: Array<RawByteLine> = []
        let start = 0
        for (let i = 0; i < chunk.length; i++) {
          if (chunk[i] === 0x0a) {
            const endWithLf = i + 1
            const slice = chunk.subarray(start, endWithLf)
            const raw = pending.length === 0 ? slice : Bytes.concat([...pending, slice])
            if (pending.length > 0) pending.length = 0
            const lineEnd = raw.length - 1
            const trimmedEnd = lineEnd > 0 && raw[lineEnd - 1] === 0x0d ? lineEnd - 1 : lineEnd
            out.push({
              bytes: raw.subarray(0, trimmedEnd),
              rawBytes: raw,
              byteLength: raw.length
            })
            start = endWithLf
          }
        }
        if (start < chunk.length) {
          pending.push(chunk.subarray(start))
        }
        return [pending, out]
      }
    )
  )

/**
 * Incrementally decodes a byte stream into `.mbox` `Entry` records without
 * buffering the entire archive in memory.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeStream = <E, R>(
  chunks: Stream.Stream<Uint8Array, E, R>,
  options?: MboxOptions
): Stream.Stream<Entry, E | OfficeError, R> => {
  const mode: MboxMode = options?.mode ?? "mboxrd"
  const useContentLength = mode === "mboxcl" || mode === "mboxcl2"
  interface StreamState {
    readonly envelopeFrom: string
    readonly envelopeDate: string
    readonly lines: Array<Uint8Array>
    readonly bodyChunks: Array<Uint8Array>
    inHeaders: boolean
    contentLength: number | undefined
    remainingBytes: number
  }
  const finalize = (st: StreamState): RawRecord =>
    useContentLength && st.contentLength !== undefined && !st.inHeaders
      ? {
        envelopeFrom: st.envelopeFrom,
        envelopeDate: st.envelopeDate,
        lines: st.lines,
        exactBody: Bytes.concat(st.bodyChunks)
      }
      : {
        envelopeFrom: st.envelopeFrom,
        envelopeDate: st.envelopeDate,
        lines: st.lines
      }
  return splitRawByteLines(chunks).pipe(
    Stream.mapAccum(
      () => undefined as StreamState | undefined,
      (current, item): readonly [StreamState | undefined, ReadonlyArray<RawRecord>] => {
        if (item.eof === true) {
          return [undefined, current === undefined ? [] : [finalize(current)]]
        }
        const lineBytes = item.bytes
        const canSplit = current === undefined || !useContentLength || current.remainingBytes <= 0
        if (canSplit && hasFromPrefixAt(lineBytes, 0)) {
          const parsed = parseFromLine(utf8Decode(lineBytes))
          const next: StreamState = {
            envelopeFrom: parsed.envelopeFrom,
            envelopeDate: parsed.envelopeDate,
            lines: [],
            bodyChunks: [],
            inHeaders: true,
            contentLength: undefined,
            remainingBytes: 0
          }
          return [next, current === undefined ? [] : [finalize(current)]]
        }
        if (current !== undefined) {
          if (useContentLength) {
            if (current.inHeaders) {
              if (lineBytes.length === 0) {
                current.inHeaders = false
                current.remainingBytes = current.contentLength ?? 0
                if (current.contentLength === undefined) current.lines.push(lineBytes)
              } else {
                const cl = parseContentLengthHeader(utf8Decode(lineBytes))
                if (cl !== undefined) current.contentLength = cl
                current.lines.push(lineBytes)
              }
            } else if (current.contentLength !== undefined) {
              if (current.remainingBytes > 0) {
                const slice = item.rawBytes.length <= current.remainingBytes
                  ? item.rawBytes
                  : item.rawBytes.subarray(0, current.remainingBytes)
                current.bodyChunks.push(slice)
                current.remainingBytes -= item.byteLength
              }
            } else {
              current.lines.push(lineBytes)
            }
          } else {
            current.lines.push(lineBytes)
          }
        }
        return [current, []]
      }
    ),
    Stream.mapEffect((r) => decodeRecord(r, mode))
  )
}

const stripContentLengthHeader = (headers: string): string =>
  Arr.join(
    Arr.filter(Str.split("\n")(headers), (line) => !/^Content-Length:/i.test(line)),
    "\n"
  )

const encodeOne = (item: Eml.Email | Entry, mode: MboxMode): string => {
  const email = item._tag === "Entry" ? item.email : item
  const sender = item._tag === "Entry" ? item.envelopeFrom : extractEnvelopeSender(email)
  const dateStr = item._tag === "Entry" && item.envelopeDate.length > 0
    ? item.envelopeDate
    : formatAsctime(Eml.date(email) ?? DateTime.makeUnsafe(0))
  const raw = email.pipe(Eml.encodeString, normalizeNewlines)
  const escaped = Arr.join(Arr.map(Str.split("\n")(raw), (l) => escapeMboxLine(l, mode)), "\n")
  if (mode === "mboxcl" || mode === "mboxcl2") {
    const sepIdx = Option.getOrElse(Str.indexOf("\n\n")(escaped), () => -1)
    if (sepIdx >= 0) {
      const headers = stripContentLengthHeader(Str.slice(0, sepIdx)(escaped))
      const body = Str.slice(sepIdx + 2)(escaped)
      const byteLen = utf8Encode(body).length
      const finalHeaders = headers.length === 0
        ? `Content-Length: ${byteLen}`
        : `${headers}\nContent-Length: ${byteLen}`
      const separator = Str.endsWith("\n")(body) ? "\n" : "\n\n"
      return `From ${sender} ${dateStr}\n${finalHeaders}\n\n${body}${separator}`
    }
  }
  const trailing = Str.endsWith("\n")(escaped) ? escaped : `${escaped}\n`
  return `From ${sender} ${dateStr}\n${trailing}\n`
}

/**
 * Serializes a sequence of emails or entries into `.mbox` text (default `mboxrd`).
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encodeString = (entries: Iterable<Eml.Email | Entry>, options?: MboxOptions): string => {
  const mode: MboxMode = options?.mode ?? "mboxrd"
  return Arr.join(Arr.map(Arr.fromIterable(entries), (e) => encodeOne(e, mode)), "")
}

const lfByte = new Uint8Array([0x0a])
const gtByte = new Uint8Array([0x3e])

const escapeMboxLineBytes = (line: Uint8Array, mode: MboxMode): Uint8Array => {
  if (mode === "mboxcl2") return line
  if (mode === "mboxo" || mode === "mboxcl") {
    return hasFromPrefixAt(line, 0) ? Bytes.concat([gtByte, line]) : line
  }
  let quotes = 0
  while (quotes < line.length && line[quotes] === 0x3e) quotes++
  return hasFromPrefixAt(line, quotes) ? Bytes.concat([gtByte, line]) : line
}

const joinByteLinesLf = (lines: ReadonlyArray<Uint8Array>): Uint8Array => {
  const parts: Array<Uint8Array> = []
  for (let i = 0; i < lines.length; i++) {
    if (i > 0) parts.push(lfByte)
    parts.push(lines[i]!)
  }
  return Bytes.concat(parts)
}

const encodeOneBytes = (item: Eml.Email | Entry, mode: MboxMode): Effect.Effect<Uint8Array> => {
  const email = item._tag === "Entry" ? item.email : item
  return email.pipe(
    Eml.encode,
    Effect.map((raw) => {
      const sender = item._tag === "Entry" ? item.envelopeFrom : extractEnvelopeSender(email)
      const dateStr = item._tag === "Entry" && item.envelopeDate.length > 0
        ? item.envelopeDate
        : formatAsctime(Eml.date(email) ?? DateTime.makeUnsafe(0))
      const fromHeader = utf8Encode(`From ${sender} ${dateStr}\n`)
      if (mode === "mboxcl" || mode === "mboxcl2") {
        const split = splitHeaderAndBodyBytes(raw)
        if (split !== undefined) {
          let headerLines = splitByteLines(split.headerBytes)
          if (headerLines.length > 0 && headerLines[headerLines.length - 1]!.length === 0) {
            headerLines = Arr.dropRight(headerLines, 1)
          }
          const filteredHeaders = Arr.filter(
            Arr.map(headerLines, (l) => escapeMboxLineBytes(l, mode)),
            (l) => !/^Content-Length:/i.test(utf8Decode(l))
          )
          const bodyBytes = mode === "mboxcl2"
            ? split.bodyBytes
            : escapeMboxBodyPreservingLineEndings(split.bodyBytes)
          const clLine = utf8Encode(`Content-Length: ${bodyBytes.length}`)
          const finalHeaderBytes = joinByteLinesLf([...filteredHeaders, clLine])
          const endsWithLf = bodyBytes.length > 0 && bodyBytes[bodyBytes.length - 1] === 0x0a
          return endsWithLf
            ? Bytes.concat([fromHeader, finalHeaderBytes, lfByte, lfByte, bodyBytes, lfByte])
            : Bytes.concat([fromHeader, finalHeaderBytes, lfByte, lfByte, bodyBytes, lfByte, lfByte])
        }
      }
      const rawLines = splitByteLines(raw)
      const escapedLines = Arr.map(rawLines, (l) => escapeMboxLineBytes(l, mode))
      const bodyAll = joinByteLinesLf(escapedLines)
      const trailing = bodyAll.length > 0 && bodyAll[bodyAll.length - 1] === 0x0a
        ? bodyAll
        : Bytes.concat([bodyAll, lfByte])
      return Bytes.concat([fromHeader, trailing, lfByte])
    })
  )
}

/**
 * Serializes a sequence of emails or entries into `.mbox` bytes, preserving
 * raw 8-bit MIME leaf payloads.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (entries: Iterable<Eml.Email | Entry>, options?: MboxOptions): Effect.Effect<Uint8Array> => {
  const mode: MboxMode = options?.mode ?? "mboxrd"
  return Effect.forEach(Arr.fromIterable(entries), (e) => encodeOneBytes(e, mode), { concurrency: 1 }).pipe(
    Effect.map((chunks) => Bytes.concat(chunks))
  )
}

/**
 * Incrementally serializes a stream of emails or entries into `.mbox` byte
 * chunks, preserving raw 8-bit MIME leaf payloads.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encodeStream = <E, R>(
  entries: Stream.Stream<Eml.Email | Entry, E, R>,
  options?: MboxOptions
): Stream.Stream<Uint8Array, E, R> => {
  const mode: MboxMode = options?.mode ?? "mboxrd"
  return entries.pipe(Stream.mapEffect((entry) => encodeOneBytes(entry, mode)))
}

/**
 * Creates a `Channel` that incrementally decodes UTF-8 byte chunks into `.mbox`
 * `Entry` records for use with `Stream.pipeThroughChannel`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeChannel = <IE = never>(options?: MboxOptions): Channel.Channel<
  Arr.NonEmptyReadonlyArray<Entry>,
  IE | OfficeError,
  void,
  Arr.NonEmptyReadonlyArray<Uint8Array>,
  IE,
  unknown
> =>
  Channel.fromTransform((upstream, scope) =>
    upstream.pipe(
      Pull.catchDone(() => Cause.done()),
      Effect.succeed,
      Stream.fromPull,
      (s) => decodeStream(s, options),
      Stream.toChannel,
      (ch) => Channel.toPullScoped(ch, scope)
    )
  )

/**
 * Creates a `Channel` that incrementally encodes emails or `.mbox` entries into
 * UTF-8 byte chunks for use with `Stream.pipeThroughChannel`.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encodeChannel = <IE = never>(options?: MboxOptions): Channel.Channel<
  Arr.NonEmptyReadonlyArray<Uint8Array>,
  IE,
  void,
  Arr.NonEmptyReadonlyArray<Eml.Email | Entry>,
  IE,
  unknown
> =>
  Channel.fromTransform((upstream, scope) =>
    upstream.pipe(
      Pull.catchDone(() => Cause.done()),
      Effect.succeed,
      Stream.fromPull,
      (s) => encodeStream(s, options),
      Stream.toChannel,
      (ch) => Channel.toPullScoped(ch, scope)
    )
  )
