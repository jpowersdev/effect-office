/**
 * Document metadata: the `/Info` dictionary, with the catalog's XMP metadata stream
 * filling in what `/Info` leaves out, and PDF date strings.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import * as Rec from "effect/Record"
import * as Str from "effect/String"
import type { OfficeError } from "../OfficeError.ts"
import {
  decodePdfString,
  decodeStreamData,
  isDict,
  isName,
  isRef,
  isStream,
  isString,
  pdfTextString,
  type PdfValue
} from "./pdfObjects.ts"

export interface MetadataFields {
  readonly title?: string | undefined
  readonly author?: string | undefined
  readonly subject?: string | undefined
  readonly keywords?: string | undefined
  readonly creator?: string | undefined
  readonly producer?: string | undefined
  readonly creationDate?: DateTime.Utc | undefined
  readonly modificationDate?: DateTime.Utc | undefined
}

// -- Dates -------------------------------------------------------------------------

const toUtc = (
  [year, month, day, hour, minute, second]: ReadonlyArray<number>,
  offsetMinutes: number
): DateTime.Utc | undefined => {
  if (
    year === undefined || month === undefined || day === undefined || hour === undefined ||
    minute === undefined || second === undefined || month < 1 || month > 12 || day < 1 || day > 31 ||
    hour > 23 || minute > 59 || second > 60
  ) return undefined
  const millis = Date.UTC(year, month - 1, day, hour, minute, Math.min(second, 59)) - offsetMinutes * 60_000
  return Option.getOrUndefined(DateTime.make(millis))
}

/**
 * Parses a PDF date (`D:YYYYMMDDHHmmSSOHH'mm'`, where everything after the year is
 * optional and a missing offset means UTC).
 */
export const parsePdfDate = (text: string): DateTime.Utc | undefined => {
  const match = /^\s*(?:D:)?(\d{4})(\d{2})?(\d{2})?(\d{2})?(\d{2})?(\d{2})?\s*(?:([Zz+-])\s*(\d{2})?'?\s*(\d{2})?'?)?/
    .exec(text)
  if (match === null) return undefined
  const part = (i: number, fallback: number) => match[i] === undefined ? fallback : Number(match[i])
  const sign = match[7] === "-" ? -1 : 1
  const offset = match[7] === undefined || match[7] === "Z" || match[7] === "z"
    ? 0
    : sign * (part(8, 0) * 60 + part(9, 0))
  return toUtc([part(1, 0), part(2, 1), part(3, 1), part(4, 0), part(5, 0), part(6, 0)], offset)
}

/** Parses an XMP (ISO 8601) date, where everything after the year is optional. */
const parseXmpDate = (text: string): DateTime.Utc | undefined => {
  const match = /^\s*(\d{4})(?:-(\d{2})(?:-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?(Z|[+-]\d{2}:\d{2})?)?)?)?/
    .exec(text)
  if (match === null) return undefined
  const part = (i: number, fallback: number) => match[i] === undefined ? fallback : Number(match[i])
  const zone = match[7]
  const offset = zone === undefined || zone === "Z"
    ? 0
    : (zone[0] === "-" ? -1 : 1) * (Number(Str.slice(1, 3)(zone)) * 60 + Number(Str.slice(4, 6)(zone)))
  return toUtc([part(1, 0), part(2, 1), part(3, 1), part(4, 0), part(5, 0), part(6, 0)], offset)
}

const pad = (n: number, length = 2) => Str.padStart(length, "0")(String(n))

/** Formats a date as a PDF date in UTC. */
export const formatPdfDate = (date: DateTime.Utc): string => {
  const d = DateTime.toDateUtc(date)
  return `D:${pad(d.getUTCFullYear(), 4)}${pad(d.getUTCMonth() + 1)}${pad(d.getUTCDate())}${pad(d.getUTCHours())}${
    pad(d.getUTCMinutes())
  }${pad(d.getUTCSeconds())}Z`
}

// -- XMP ---------------------------------------------------------------------------

const entities: Readonly<Record<string, string>> = { amp: "&", lt: "<", gt: ">", quot: "\"", apos: "'" }

const entity = (whole: string, name: string): string => {
  if (name[0] !== "#") return entities[name] ?? whole
  const code = name[1] === "x" ? Number.parseInt(Str.slice(2)(name), 16) : Number(Str.slice(1)(name))
  return Number.isInteger(code) && code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : whole
}

const unescapeXml = (text: string): string => {
  let out = ""
  let at = 0
  for (const match of Str.matchAll(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g)(text)) {
    const index = match.index ?? at
    out += Str.slice(at, index)(text) + entity(match[0], match[1]!)
    at = index + match[0].length
  }
  return out + Str.slice(at)(text)
}

/**
 * The values of an XMP property, written as an element (simple, or an `rdf:Alt`, `rdf:Seq`
 * or `rdf:Bag` of `rdf:li` items) or as an attribute of `rdf:Description`.
 */
const xmpValues = (xml: string, name: string): ReadonlyArray<string> => {
  const element = new RegExp(`<${name}(?:\\s[^>]*)?>([\\s\\S]*?)</${name}>`).exec(xml)
  if (element !== null) {
    const body = element[1]!
    const items = Arr.map(Array.from(Str.matchAll(/<rdf:li(?:\s[^>]*)?>([\s\S]*?)<\/rdf:li>/g)(body)), (m) => m[1]!)
    const values = items.length > 0 ? items : [body]
    return Arr.filter(Arr.map(values, (v) => Str.trim(unescapeXml(Str.replace(/<[^>]*>/g, "")(v)))), Str.isNonEmpty)
  }
  const attribute = new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(xml)
  if (attribute === null) return []
  const value = Str.trim(unescapeXml(attribute[1] ?? attribute[2] ?? ""))
  return value.length > 0 ? [value] : []
}

const xmpFields = (xml: string): MetadataFields => {
  const first = (name: string) => xmpValues(xml, name)[0]
  const creators = xmpValues(xml, "dc:creator")
  const created = first("xmp:CreateDate")
  const modified = first("xmp:ModifyDate")
  return {
    title: first("dc:title"),
    author: creators.length > 0 ? Arr.join(creators, "; ") : undefined,
    subject: first("dc:description"),
    keywords: first("pdf:Keywords"),
    creator: first("xmp:CreatorTool"),
    producer: first("pdf:Producer"),
    creationDate: created === undefined ? undefined : parseXmpDate(created),
    modificationDate: modified === undefined ? undefined : parseXmpDate(modified)
  }
}

// -- Reading and writing -----------------------------------------------------------

const keys = ["title", "author", "subject", "keywords", "creator", "producer"] as const
const infoKeys = {
  title: "Title",
  author: "Author",
  subject: "Subject",
  keywords: "Keywords",
  creator: "Creator",
  producer: "Producer"
} as const

/** Reads a parsed PDF's metadata: `/Info` first, then the catalog's XMP stream for anything it lacks. */
export const readMetadata = (
  objects: ReadonlyMap<number, PdfValue>,
  infoId: number | undefined,
  rootId: number
): Effect.Effect<MetadataFields, OfficeError> =>
  Effect.gen(function*() {
    const resolve = (value: PdfValue | undefined): PdfValue | undefined => {
      let current = value
      for (let i = 0; i < 32 && isRef(current); i++) current = objects.get(current.id)
      return isRef(current) ? undefined : current
    }
    const info = infoId === undefined ? undefined : resolve(objects.get(infoId))
    const text = (key: string): string | undefined => {
      const value = isDict(info) ? resolve(info.entries.get(key)) : undefined
      if (isString(value)) {
        const decoded = Str.trim(decodePdfString(value))
        return decoded.length > 0 ? decoded : undefined
      }
      return isName(value) ? value.value : undefined
    }
    const date = (key: string) => {
      const value = text(key)
      return value === undefined ? undefined : parsePdfDate(value)
    }
    const fromInfo: MetadataFields = {
      ...Rec.fromEntries(Arr.map(keys, (key) => [key, text(infoKeys[key])] as const)),
      creationDate: date("CreationDate"),
      modificationDate: date("ModDate")
    }

    const root = resolve(objects.get(rootId))
    const stream = isDict(root) ? resolve(root.entries.get("Metadata")) : undefined
    // A broken XMP stream is not worth failing the document over
    const xml = isStream(stream)
      ? yield* decodeStreamData(stream).pipe(
        Effect.map((bytes) => new TextDecoder("utf-8").decode(bytes)),
        Effect.orElseSucceed(() => "")
      )
      : ""
    const fromXmp: MetadataFields = xml.length > 0 ? xmpFields(xml) : {}
    return {
      title: fromInfo.title ?? fromXmp.title,
      author: fromInfo.author ?? fromXmp.author,
      subject: fromInfo.subject ?? fromXmp.subject,
      keywords: fromInfo.keywords ?? fromXmp.keywords,
      creator: fromInfo.creator ?? fromXmp.creator,
      producer: fromInfo.producer ?? fromXmp.producer,
      creationDate: fromInfo.creationDate ?? fromXmp.creationDate,
      modificationDate: fromInfo.modificationDate ?? fromXmp.modificationDate
    }
  })

const dateEntry = (key: string, date: DateTime.Utc | undefined): ReadonlyArray<readonly [string, PdfValue]> =>
  date === undefined ? [] : [[key, date.pipe(formatPdfDate, pdfTextString)]]

/** The `/Info` entries for metadata. */
export const infoEntries = (fields: MetadataFields): ReadonlyArray<readonly [string, PdfValue]> => [
  ...Arr.flatMap(keys, (key) => {
    const value = fields[key]
    return value === undefined ? [] : [[infoKeys[key], pdfTextString(value)] as const]
  }),
  ...dateEntry("CreationDate", fields.creationDate),
  ...dateEntry("ModDate", fields.modificationDate)
]
