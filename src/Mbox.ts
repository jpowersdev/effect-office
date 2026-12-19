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

const isFromSeparator = (line: string): boolean => Str.startsWith("From ")(line)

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

const unescapeMboxLine = (line: string, mode: MboxMode): string => {
  if (mode === "mboxcl2") return line
  if (mode === "mboxo" || mode === "mboxcl") return Str.startsWith(">From ")(line) ? Str.slice(1)(line) : line
  return /^>+From /.test(line) ? Str.slice(1)(line) : line
}

interface RawRecord {
  readonly envelopeFrom: string
  readonly envelopeDate: string
  readonly lines: ReadonlyArray<string>
}

const decodeRecord = (record: RawRecord, mode: MboxMode): Effect.Effect<Entry, OfficeError> => {
  let lines = record.lines
  while (lines.length > 0 && lines[lines.length - 1] === "") {
    lines = Arr.dropRight(lines, 1)
  }
  const rawMessage = Arr.join(Arr.map(lines, (l) => unescapeMboxLine(l, mode)), "\r\n")
  return Eml.decodeString(rawMessage).pipe(
    Effect.map((email): Entry => ({
      _tag: "Entry",
      envelopeFrom: record.envelopeFrom,
      envelopeDate: record.envelopeDate,
      email
    }))
  )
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
      const bodyBytes = firstNl < slice.length ? slice.subarray(firstNl + 1) : new Uint8Array(0)
      const bodyText = normalizeNewlines(utf8Decode(bodyBytes))
      return {
        envelopeFrom: entry.envelopeFrom,
        envelopeDate: entry.envelopeDate,
        lines: Str.split("\n")(bodyText)
      }
    })
  }
  const normalized = normalizeNewlines(utf8Decode(bytes))
  const lines = Str.split("\n")(normalized)
  const records: Array<RawRecord> = []
  let current: { envelopeFrom: string; envelopeDate: string; lines: Array<string> } | undefined

  for (const line of lines) {
    if (isFromSeparator(line)) {
      if (current !== undefined) records.push(current)
      const parsed = parseFromLine(line)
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
  readonly line: string
  readonly byteLength: number
  readonly eof?: boolean | undefined
}

const splitRawByteLines = <E, R>(
  chunks: Stream.Stream<Uint8Array, E, R>
): Stream.Stream<RawByteLine, E, R> =>
  chunks.pipe(
    Stream.concat(Stream.make(new Uint8Array(0))),
    Stream.mapAccum(
      () => ({ buf: new Uint8Array(0), done: false }),
      (state, chunk): readonly [{ buf: Uint8Array; done: boolean }, ReadonlyArray<RawByteLine>] => {
        if (chunk.length === 0) {
          const out: Array<RawByteLine> = []
          if (state.buf.length > 0) {
            const raw = state.buf
            const trimmedEnd = raw.length > 0 && raw[raw.length - 1] === 0x0d ? raw.length - 1 : raw.length
            out.push({ line: utf8Decode(raw.subarray(0, trimmedEnd)), byteLength: raw.length })
          }
          out.push({ line: "", byteLength: 0, eof: true })
          return [{ buf: new Uint8Array(0), done: true }, out]
        }
        const combined = state.buf.length === 0 ? chunk : Bytes.concat([state.buf, chunk])
        const out: Array<RawByteLine> = []
        let start = 0
        for (let i = 0; i < combined.length; i++) {
          if (combined[i] === 0x0a) {
            const endWithLf = i + 1
            const trimmedEnd = i > start && combined[i - 1] === 0x0d ? i - 1 : i
            out.push({
              line: utf8Decode(combined.subarray(start, trimmedEnd)),
              byteLength: endWithLf - start
            })
            start = endWithLf
          }
        }
        return [{ buf: start < combined.length ? combined.subarray(start) : new Uint8Array(0), done: false }, out]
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
    readonly lines: Array<string>
    inHeaders: boolean
    contentLength: number | undefined
    remainingBytes: number
  }
  return splitRawByteLines(chunks).pipe(
    Stream.mapAccum(
      () => undefined as StreamState | undefined,
      (current, item): readonly [StreamState | undefined, ReadonlyArray<RawRecord>] => {
        if (item.eof === true) {
          return [undefined, current === undefined ? [] : [current]]
        }
        const line = item.line
        const canSplit = current === undefined || !useContentLength || current.remainingBytes <= 0
        if (canSplit && isFromSeparator(line)) {
          const parsed = parseFromLine(line)
          const next: StreamState = {
            envelopeFrom: parsed.envelopeFrom,
            envelopeDate: parsed.envelopeDate,
            lines: [],
            inHeaders: true,
            contentLength: undefined,
            remainingBytes: 0
          }
          return [next, current === undefined ? [] : [current]]
        }
        if (current !== undefined) {
          current.lines.push(line)
          if (useContentLength) {
            if (current.inHeaders) {
              if (line.length === 0) {
                current.inHeaders = false
                current.remainingBytes = current.contentLength ?? 0
              } else {
                const cl = parseContentLengthHeader(line)
                if (cl !== undefined) current.contentLength = cl
              }
            } else if (current.remainingBytes > 0) {
              current.remainingBytes -= item.byteLength
            }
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
      const trailingBody = Str.endsWith("\n")(body) ? body : `${body}\n`
      const byteLen = utf8Encode(trailingBody).length
      const finalHeaders = headers.length === 0
        ? `Content-Length: ${byteLen}`
        : `${headers}\nContent-Length: ${byteLen}`
      return `From ${sender} ${dateStr}\n${finalHeaders}\n\n${trailingBody}\n`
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

/**
 * Serializes a sequence of emails or entries into UTF-8 `.mbox` bytes.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (entries: Iterable<Eml.Email | Entry>, options?: MboxOptions): Effect.Effect<Uint8Array> =>
  Effect.sync(() => utf8Encode(encodeString(entries, options)))

/**
 * Incrementally serializes a stream of emails or entries into UTF-8 `.mbox`
 * byte chunks.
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
  return entries.pipe(Stream.map((entry) => utf8Encode(encodeOne(entry, mode))))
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
