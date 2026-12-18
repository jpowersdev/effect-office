/**
 * Read and write `.mbox` email archives (RFC 4155 / mboxrd) as `Effect`
 * streams of `Eml.Email` messages.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Cause from "effect/Cause"
import * as Channel from "effect/Channel"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import { pipe } from "effect/Function"
import * as Pull from "effect/Pull"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import * as Eml from "./Eml.ts"
import type { OfficeError } from "./OfficeError.ts"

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

const utf8Decode = new TextDecoder()
const utf8Encode = new TextEncoder()

const weekdays = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"] as const
const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"] as const
const pad2 = (n: number) => Str.padStart(2, "0")(String(n))
const padDay = (n: number) => Str.padStart(2, " ")(String(n))
const pad4 = (n: number) => Str.padStart(4, "0")(String(n))

const formatAsctime = (date: DateTime.Utc): string => {
  const parts = DateTime.toPartsUtc(date)
  const dayName = weekdays[parts.weekDay] ?? "Thu"
  const monthName = months[parts.month - 1] ?? "Jan"
  return `${dayName} ${monthName} ${padDay(parts.day)} ${pad2(parts.hour)}:${pad2(parts.minute)}:${
    pad2(parts.second)
  } ${pad4(parts.year)}`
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

// mboxrd reversible escaping: lines matching `>*From ` get one extra `>` prepended
const escapeMboxLine = (line: string): string => /^>*From /.test(line) ? `>${line}` : line

const unescapeMboxLine = (line: string): string => /^>+From /.test(line) ? Str.slice(1)(line) : line

interface RawRecord {
  readonly envelopeFrom: string
  readonly envelopeDate: string
  readonly lines: ReadonlyArray<string>
}

const decodeRecord = (record: RawRecord): Effect.Effect<Entry, OfficeError> => {
  let lines = record.lines
  while (lines.length > 0 && lines[lines.length - 1] === "") {
    lines = Arr.dropRight(lines, 1)
  }
  const rawMessage = Arr.join(Arr.map(lines, unescapeMboxLine), "\r\n")
  return Eml.decodeString(rawMessage).pipe(
    Effect.map((email): Entry => ({
      _tag: "Entry",
      envelopeFrom: record.envelopeFrom,
      envelopeDate: record.envelopeDate,
      email
    }))
  )
}

const splitRecords = (text: string): ReadonlyArray<RawRecord> => {
  const normalized = pipe(text, Str.replaceAll("\r\n", "\n"), Str.replaceAll("\r", "\n"))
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

/**
 * Decodes an `.mbox` string into a stream of `Entry` records.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeString = (text: string): Stream.Stream<Entry, OfficeError> =>
  Stream.fromIterable(splitRecords(text)).pipe(Stream.mapEffect(decodeRecord))

/**
 * Decodes UTF-8 `.mbox` bytes into a stream of `Entry` records.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode = (bytes: Uint8Array): Stream.Stream<Entry, OfficeError> => decodeString(utf8Decode.decode(bytes))

const eofSentinel = "\u0000MBOX_EOF\u0000"

/**
 * Incrementally decodes a byte stream into `.mbox` `Entry` records without
 * buffering the entire archive in memory.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeStream = <E, R>(
  chunks: Stream.Stream<Uint8Array, E, R>
): Stream.Stream<Entry, E | OfficeError, R> =>
  chunks.pipe(
    Stream.decodeText({ encoding: "utf-8" }),
    Stream.splitLines,
    Stream.concat(Stream.make(eofSentinel)),
    Stream.mapAccum(
      () => undefined as { envelopeFrom: string; envelopeDate: string; lines: Array<string> } | undefined,
      (current, rawLine): readonly [
        { envelopeFrom: string; envelopeDate: string; lines: Array<string> } | undefined,
        ReadonlyArray<RawRecord>
      ] => {
        if (rawLine === eofSentinel) {
          return [undefined, current === undefined ? [] : [current]]
        }
        const line = Str.endsWith("\r")(rawLine) ? Str.slice(0, -1)(rawLine) : rawLine
        if (isFromSeparator(line)) {
          const parsed = parseFromLine(line)
          const next = {
            envelopeFrom: parsed.envelopeFrom,
            envelopeDate: parsed.envelopeDate,
            lines: [] as Array<string>
          }
          return [next, current === undefined ? [] : [current]]
        }
        if (current !== undefined) current.lines.push(line)
        return [current, []]
      }
    ),
    Stream.mapEffect(decodeRecord)
  )

const encodeOne = (item: Eml.Email | Entry): string => {
  const email = item._tag === "Entry" ? item.email : item
  const sender = item._tag === "Entry" ? item.envelopeFrom : extractEnvelopeSender(email)
  const dateStr = item._tag === "Entry" && item.envelopeDate.length > 0
    ? item.envelopeDate
    : formatAsctime(Eml.date(email) ?? DateTime.makeUnsafe(0))
  const raw = pipe(Eml.encodeString(email), Str.replaceAll("\r\n", "\n"), Str.replaceAll("\r", "\n"))
  const escaped = Arr.join(Arr.map(Str.split("\n")(raw), escapeMboxLine), "\n")
  const trailing = Str.endsWith("\n")(escaped) ? escaped : `${escaped}\n`
  return `From ${sender} ${dateStr}\n${trailing}\n`
}

/**
 * Serializes a sequence of emails or entries into `.mbox` text (mboxrd
 * escaping).
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encodeString = (entries: Iterable<Eml.Email | Entry>): string =>
  Arr.join(Arr.map(Arr.fromIterable(entries), encodeOne), "")

/**
 * Serializes a sequence of emails or entries into UTF-8 `.mbox` bytes.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (entries: Iterable<Eml.Email | Entry>): Effect.Effect<Uint8Array> =>
  Effect.sync(() => utf8Encode.encode(encodeString(entries)))

/**
 * Incrementally serializes a stream of emails or entries into UTF-8 `.mbox`
 * byte chunks.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encodeStream = <E, R>(
  entries: Stream.Stream<Eml.Email | Entry, E, R>
): Stream.Stream<Uint8Array, E, R> => entries.pipe(Stream.map((entry) => utf8Encode.encode(encodeOne(entry))))

/**
 * Creates a `Channel` that incrementally decodes UTF-8 byte chunks into `.mbox`
 * `Entry` records for use with `Stream.pipeThroughChannel`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeChannel = <IE = never>(): Channel.Channel<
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
      decodeStream,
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
export const encodeChannel = <IE = never>(): Channel.Channel<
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
      encodeStream,
      Stream.toChannel,
      (ch) => Channel.toPullScoped(ch, scope)
    )
  )
