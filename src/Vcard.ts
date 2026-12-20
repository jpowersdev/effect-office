/**
 * Create and edit vCard (`.vcf`) contact files (RFC 6350).
 *
 * An `AddressBook` is an immutable value holding one or more `VCARD` entries.
 * Existing cards come back as `ContactNode` values that keep their original
 * properties (such as `PHOTO`, `ADR`, and `X-*` fields) untouched.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Cause from "effect/Cause"
import * as Channel from "effect/Channel"
import * as Effect from "effect/Effect"
import * as Base64 from "effect/encoding/Base64"
import { dual } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Pipeable from "effect/Pipeable"
import * as Pull from "effect/Pull"
import * as Result from "effect/Result"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import {
  type Component,
  type ContentLine,
  escapeText,
  formatComponents,
  getLine,
  getLines,
  getParam,
  line,
  parseComponents,
  unescapeText
} from "./internal/contentLines.ts"
import { utf8Decode, utf8Encode } from "./internal/text.ts"
import { OfficeError, Unsupported } from "./OfficeError.ts"

/**
 * A vCard file containing zero or more `VCARD` entries.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface AddressBook extends Pipeable.Pipeable {
  readonly _tag: "AddressBook"
  readonly cards: ReadonlyArray<Component>
}

/**
 * A typed email or phone entry on a contact.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ContactValue {
  readonly value: string
  readonly type?: string | undefined
}

/**
 * Structured components of a vCard `N` property.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface StructuredName {
  readonly family?: string | undefined
  readonly given?: string | undefined
  readonly additional?: string | undefined
  readonly prefix?: string | undefined
  readonly suffix?: string | undefined
}

/**
 * Structured postal address (`ADR`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Address {
  readonly poBox?: string | undefined
  readonly extended?: string | undefined
  readonly street?: string | undefined
  readonly city?: string | undefined
  readonly region?: string | undefined
  readonly postalCode?: string | undefined
  readonly country?: string | undefined
  readonly type?: string | undefined
}

/**
 * Contact photo (`PHOTO`), either inline binary data or an external URI.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export type Photo =
  | { readonly bytes: Uint8Array; readonly mediaType: string }
  | { readonly uri: string; readonly mediaType?: string | undefined }

/**
 * Geographic coordinates (`GEO`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface Geo {
  readonly latitude: number
  readonly longitude: number
}

/**
 * A social profile link (`X-SOCIALPROFILE`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface SocialProfile {
  readonly url: string
  readonly type?: string | undefined
}

/**
 * A new vCard 4.0 contact.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Contact {
  readonly _tag: "Contact"
  readonly fullName: string
  readonly givenName?: string | undefined
  readonly familyName?: string | undefined
  readonly name?: StructuredName | undefined
  readonly organization?: string | ReadonlyArray<string> | undefined
  readonly title?: string | undefined
  readonly emails?: ReadonlyArray<string | ContactValue> | undefined
  readonly phones?: ReadonlyArray<string | ContactValue> | undefined
  readonly addresses?: ReadonlyArray<Address> | undefined
  readonly photo?: Photo | undefined
  readonly birthday?: string | undefined
  readonly categories?: ReadonlyArray<string> | undefined
  readonly geo?: Geo | undefined
  readonly socialProfiles?: ReadonlyArray<SocialProfile> | undefined
  readonly url?: string | undefined
  readonly note?: string | undefined
  readonly uid?: string | undefined
  readonly rev?: string | undefined
}

/**
 * A contact already in an address book, preserving all raw properties when kept.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ContactNode {
  readonly _tag: "ContactNode"
  readonly version: string | undefined
  readonly fullName: string | undefined
  readonly name: StructuredName | undefined
  readonly organization: string | undefined
  readonly orgUnits: ReadonlyArray<string>
  readonly title: string | undefined
  readonly emails: ReadonlyArray<ContactValue>
  readonly phones: ReadonlyArray<ContactValue>
  readonly addresses: ReadonlyArray<Address>
  readonly photo: Photo | undefined
  readonly birthday: string | undefined
  readonly categories: ReadonlyArray<string>
  readonly geo: Geo | undefined
  readonly socialProfiles: ReadonlyArray<SocialProfile>
  readonly url: string | undefined
  readonly note: string | undefined
  readonly uid: string | undefined
  readonly rev: string | undefined
  readonly component: Component
}

const make = (cards: ReadonlyArray<Component>): AddressBook => ({
  _tag: "AddressBook",
  cards,
  pipe() {
    return Pipeable.pipeArguments(this, arguments)
  }
})

/**
 * Creates a new vCard contact.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const contact = (options: Omit<Contact, "_tag">): Contact => ({ _tag: "Contact", ...options })

/**
 * An empty address book.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: AddressBook = make([])

const splitUnescaped = (raw: string, delimiter: string): ReadonlyArray<string> => {
  const parts: Array<string> = []
  let current = ""
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i]!
    if (ch === "\\" && i + 1 < raw.length) {
      current += ch + raw[i + 1]!
      i++
    } else if (ch === delimiter) {
      parts.push(unescapeText(current))
      current = ""
    } else {
      current += ch
    }
  }
  parts.push(unescapeText(current))
  return parts
}

const isQuotedPrintableLine = (item: ContentLine): boolean => {
  const enc = Str.toUpperCase(getParam(item, "ENCODING")[0] ?? "")
  if (enc === "QUOTED-PRINTABLE") return true
  return Arr.some(item.params, ([k, vals]) => vals.length === 0 && Str.toUpperCase(k) === "QUOTED-PRINTABLE")
}

const decodeQuotedPrintableValue = (raw: string, charset?: string): string => {
  const cleaned = Str.replace(/=\r?\n/g, "")(raw)
  const label = charset !== undefined && Str.isNonEmpty(Str.trim(charset)) ? Str.trim(charset) : "utf-8"
  const decoder = (() => {
    try {
      return new TextDecoder(label)
    } catch {
      return new TextDecoder("utf-8")
    }
  })()
  let out = ""
  let bytes: Array<number> = []
  const flush = (): void => {
    if (bytes.length === 0) return
    out += decoder.decode(new Uint8Array(bytes))
    bytes = []
  }
  for (let i = 0; i < cleaned.length; i++) {
    if (cleaned[i] === "=" && i + 2 < cleaned.length) {
      const hex = Str.slice(i + 1, i + 3)(cleaned)
      if (/^[0-9A-Fa-f]{2}$/.test(hex)) {
        bytes.push(Number.parseInt(hex, 16))
        i += 2
        continue
      }
    }
    const code = Option.getOrElse(Str.charCodeAt(i)(cleaned), () => 0)
    if (code < 0x80) {
      bytes.push(code)
    } else {
      flush()
      out += cleaned[i]!
    }
  }
  flush()
  return out
}

const decodedRawValue = (item: ContentLine): string =>
  isQuotedPrintableLine(item)
    ? decodeQuotedPrintableValue(item.value, getParam(item, "CHARSET")[0])
    : item.value

const splitDecodedFields = (item: ContentLine, separator: string): ReadonlyArray<string> => {
  const parts = splitUnescaped(item.value, separator)
  if (!isQuotedPrintableLine(item)) return parts
  const charset = getParam(item, "CHARSET")[0]
  return Arr.map(parts, (part) => decodeQuotedPrintableValue(part, charset))
}

const decodedScalarText = (item: ContentLine): string =>
  isQuotedPrintableLine(item)
    ? decodeQuotedPrintableValue(item.value, getParam(item, "CHARSET")[0])
    : unescapeText(item.value)

const allParamValues = (item: ContentLine, name: string): ReadonlyArray<string> =>
  Arr.flatMap(item.params, ([key, vals]) => (Str.toUpperCase(key) === name ? vals : []))

const nonImagePhotoTypes = new Set([
  "work",
  "home",
  "pref",
  "voice",
  "cell",
  "fax",
  "msg",
  "pager",
  "bbs",
  "modem",
  "car",
  "isdn",
  "video",
  "pcs",
  "internet",
  "x400",
  "dom",
  "intl",
  "postal",
  "parcel",
  "text",
  "textphone",
  "main",
  "other",
  "base64",
  "b",
  "quoted-printable",
  "uri",
  "url"
])

const validMimeType = (raw: string): string | undefined => {
  const lower = Str.toLowerCase(Str.trim(raw))
  return /^[a-z0-9][a-z0-9!#$&^_.+-]*\/[a-z0-9][a-z0-9!#$&^_.+-]*$/.test(lower) ? lower : undefined
}

const isImageTypeValue = (v: string): boolean => {
  const lower = Str.toLowerCase(Str.trim(v))
  if (lower.length === 0 || nonImagePhotoTypes.has(lower)) return false
  if (Str.includes("/")(lower)) return validMimeType(lower) !== undefined
  if (Str.startsWith("x-")(lower)) return false
  return /^[a-z0-9][a-z0-9!#$&^_.+-]*$/.test(lower)
}

const canonicalImageMediaType = (raw: string): string | undefined => {
  const lower = Str.toLowerCase(Str.trim(raw))
  if (Str.includes("/")(lower)) return validMimeType(lower)
  if (lower === "jpg") return "image/jpeg"
  if (lower === "tif") return "image/tiff"
  if (lower === "svg") return "image/svg+xml"
  return validMimeType(`image/${lower}`)
}

const imageSubtypeOf = (mediaType: string): string => {
  const lower = Str.toLowerCase(Str.trim(mediaType))
  if (lower === "image/svg+xml") return "SVG"
  if (!Str.startsWith("image/")(lower)) return lower
  const sub = Str.slice(6)(lower)
  return Str.startsWith("x-")(sub) ? lower : Str.toUpperCase(sub)
}

const firstImageType = (item: ContentLine): string | undefined => {
  const fromType = Arr.findFirst(allParamValues(item, "TYPE"), isImageTypeValue)
  if (Option.isSome(fromType)) return Str.toLowerCase(fromType.value)
  return Arr.findFirst(
    item.params,
    ([key, vals]) => vals.length === 0 && isImageTypeValue(key)
  ).pipe(
    Option.map(([key]) => Str.toLowerCase(key)),
    Option.getOrUndefined
  )
}

const firstType = (item: ContentLine): string | undefined => {
  const type = Arr.findFirst(allParamValues(item, "TYPE"), (v) => Str.toLowerCase(v) !== "pref").pipe(
    Option.getOrUndefined
  ) ??
    Arr.findFirst(
      item.params,
      ([key, vals]) => vals.length === 0 && key !== "PREF" && key !== "BASE64" && key !== "QUOTED-PRINTABLE"
    ).pipe(
      Option.map(([key]) => key),
      Option.getOrUndefined
    )
  return type === undefined ? undefined : Str.toLowerCase(type)
}

const toContactValue = (item: ContentLine): ContactValue => {
  const type = firstType(item)
  return {
    value: decodedRawValue(item),
    ...(type === undefined ? {} : { type })
  }
}

const parseName = (item: ContentLine | undefined): StructuredName | undefined => {
  if (item === undefined) return undefined
  const parts = splitDecodedFields(item, ";")
  const nonEmpty = (v: string | undefined): string | undefined => (v !== undefined && v.length > 0 ? v : undefined)
  const family = nonEmpty(parts[0])
  const given = nonEmpty(parts[1])
  const additional = nonEmpty(parts[2])
  const prefix = nonEmpty(parts[3])
  const suffix = nonEmpty(parts[4])
  if (
    family === undefined && given === undefined && additional === undefined && prefix === undefined &&
    suffix === undefined
  ) {
    return undefined
  }
  return {
    ...(family !== undefined ? { family } : {}),
    ...(given !== undefined ? { given } : {}),
    ...(additional !== undefined ? { additional } : {}),
    ...(prefix !== undefined ? { prefix } : {}),
    ...(suffix !== undefined ? { suffix } : {})
  }
}

const parseAddress = (item: ContentLine): Address => {
  const parts = splitDecodedFields(item, ";")
  const nonEmpty = (v: string | undefined): string | undefined => (v !== undefined && v.length > 0 ? v : undefined)
  const poBox = nonEmpty(parts[0])
  const extended = nonEmpty(parts[1])
  const street = nonEmpty(parts[2])
  const city = nonEmpty(parts[3])
  const region = nonEmpty(parts[4])
  const postalCode = nonEmpty(parts[5])
  const country = nonEmpty(parts[6])
  const type = firstType(item)
  return {
    ...(poBox !== undefined ? { poBox } : {}),
    ...(extended !== undefined ? { extended } : {}),
    ...(street !== undefined ? { street } : {}),
    ...(city !== undefined ? { city } : {}),
    ...(region !== undefined ? { region } : {}),
    ...(postalCode !== undefined ? { postalCode } : {}),
    ...(country !== undefined ? { country } : {}),
    ...(type !== undefined ? { type } : {})
  }
}

const isVcard4 = (component: Component): boolean => Str.trim(getLine(component, "VERSION")?.value ?? "") === "4.0"

const parsePhoto = (item: ContentLine | undefined, allowLegacyType = true): Photo | undefined => {
  if (item === undefined) return undefined
  const val = Str.trim(decodedRawValue(item))
  const dataUri = /^data:([a-z0-9][a-z0-9!#$&^_.+-]*\/[a-z0-9][a-z0-9!#$&^_.+-]*);base64,(.+)$/i.exec(val)
  if (dataUri !== null) {
    const decoded = Base64.decodeLenient(Str.replace(/\s+/g, "")(dataUri[2]!))
    const mediaType = validMimeType(dataUri[1]!)
    if (Result.isSuccess(decoded) && mediaType !== undefined) {
      return { bytes: decoded.success, mediaType }
    }
  }
  const encoding = Str.toUpperCase(getParam(item, "ENCODING")[0] ?? "")
  const hasBareBase64 = Arr.some(item.params, ([k, vals]) => vals.length === 0 && k === "BASE64")
  if (encoding === "B" || encoding === "BASE64" || hasBareBase64) {
    const decoded = Base64.decodeLenient(Str.replace(/\s+/g, "")(val))
    if (Result.isSuccess(decoded)) {
      const rawType = getParam(item, "MEDIATYPE")[0] ?? firstImageType(item) ?? "jpeg"
      const mediaType = canonicalImageMediaType(rawType) ?? "image/jpeg"
      return { bytes: decoded.success, mediaType }
    }
  }
  const rawMedia = getParam(item, "MEDIATYPE")[0] ?? (allowLegacyType ? firstImageType(item) : undefined)
  const mediaType = rawMedia === undefined ? undefined : canonicalImageMediaType(rawMedia)
  return { uri: val, ...(mediaType !== undefined ? { mediaType } : {}) }
}

const parseGeo = (raw: string | undefined): Geo | undefined => {
  if (raw === undefined) return undefined
  const cleaned = Str.startsWith("geo:")(Str.toLowerCase(raw)) ? Str.slice(4)(raw) : raw
  const sep = Str.includes(",")(cleaned) ? "," : ";"
  const parts = Str.split(sep)(cleaned)
  if (parts.length < 2) return undefined
  const lat = Num.parse(Str.trim(parts[0]!))
  const lon = Num.parse(Str.trim(parts[1]!))
  if (Option.isNone(lat) || Option.isNone(lon)) return undefined
  return { latitude: lat.value, longitude: lon.value }
}

const readText = (component: Component, name: string): string | undefined => {
  const found = getLine(component, name)
  return found === undefined ? undefined : decodedScalarText(found)
}

const readRaw = (component: Component, name: string): string | undefined => {
  const found = getLine(component, name)
  return found === undefined ? undefined : decodedRawValue(found)
}

const toContactNode = (component: Component): ContactNode => {
  const orgLine = getLine(component, "ORG")
  const orgUnits = orgLine === undefined ? [] : Arr.filter(splitDecodedFields(orgLine, ";"), Str.isNonEmpty)
  const categories = Arr.flatMap(
    getLines(component, "CATEGORIES"),
    (item) => Arr.filter(Arr.map(splitDecodedFields(item, ","), Str.trim), Str.isNonEmpty)
  )
  const socialProfiles = Arr.map(getLines(component, "X-SOCIALPROFILE"), (item): SocialProfile => {
    const type = firstType(item)
    return { url: decodedRawValue(item), ...(type !== undefined ? { type } : {}) }
  })
  return {
    _tag: "ContactNode",
    version: getLine(component, "VERSION")?.value,
    fullName: readText(component, "FN"),
    name: parseName(getLine(component, "N")),
    organization: readText(component, "ORG"),
    orgUnits,
    title: readText(component, "TITLE"),
    emails: Arr.map(getLines(component, "EMAIL"), toContactValue),
    phones: Arr.map(getLines(component, "TEL"), toContactValue),
    addresses: Arr.map(getLines(component, "ADR"), parseAddress),
    photo: parsePhoto(getLine(component, "PHOTO"), !isVcard4(component)),
    birthday: readRaw(component, "BDAY"),
    categories,
    geo: parseGeo(readRaw(component, "GEO")),
    socialProfiles,
    url: readRaw(component, "URL"),
    note: readText(component, "NOTE"),
    uid: readRaw(component, "UID"),
    rev: readRaw(component, "REV"),
    component
  }
}

const renderContact = (input: Contact): Component => {
  const lines: Array<ContentLine> = [
    line("VERSION", "4.0"),
    line("FN", escapeText(input.fullName))
  ]
  const n: StructuredName | undefined = input.name ?? (
    input.givenName !== undefined || input.familyName !== undefined
      ? { family: input.familyName, given: input.givenName }
      : undefined
  )
  if (n !== undefined) {
    lines.push(
      line(
        "N",
        Arr.join(
          [
            escapeText(n.family ?? ""),
            escapeText(n.given ?? ""),
            escapeText(n.additional ?? ""),
            escapeText(n.prefix ?? ""),
            escapeText(n.suffix ?? "")
          ],
          ";"
        )
      )
    )
  }
  if (input.organization !== undefined) {
    const orgVal = typeof input.organization === "string"
      ? escapeText(input.organization)
      : Arr.join(Arr.map(input.organization, escapeText), ";")
    lines.push(line("ORG", orgVal))
  }
  if (input.title !== undefined) lines.push(line("TITLE", escapeText(input.title)))
  for (const item of input.emails ?? []) {
    const entry = typeof item === "string" ? { value: item } : item
    lines.push(line("EMAIL", entry.value, entry.type === undefined ? [] : [["TYPE", [entry.type]]]))
  }
  for (const item of input.phones ?? []) {
    const entry = typeof item === "string" ? { value: item } : item
    lines.push(line("TEL", entry.value, entry.type === undefined ? [] : [["TYPE", [entry.type]]]))
  }
  for (const addr of input.addresses ?? []) {
    const val = Arr.join(
      [
        escapeText(addr.poBox ?? ""),
        escapeText(addr.extended ?? ""),
        escapeText(addr.street ?? ""),
        escapeText(addr.city ?? ""),
        escapeText(addr.region ?? ""),
        escapeText(addr.postalCode ?? ""),
        escapeText(addr.country ?? "")
      ],
      ";"
    )
    lines.push(line("ADR", val, addr.type === undefined ? [] : [["TYPE", [addr.type]]]))
  }
  if (input.photo !== undefined) {
    if ("bytes" in input.photo) {
      lines.push(line("PHOTO", `data:${input.photo.mediaType};base64,${Base64.encode(input.photo.bytes)}`))
    } else {
      lines.push(
        line(
          "PHOTO",
          input.photo.uri,
          input.photo.mediaType === undefined ? [] : [["MEDIATYPE", [input.photo.mediaType]]]
        )
      )
    }
  }
  if (input.birthday !== undefined) lines.push(line("BDAY", input.birthday))
  if (input.categories !== undefined && input.categories.length > 0) {
    lines.push(line("CATEGORIES", Arr.join(Arr.map(input.categories, escapeText), ",")))
  }
  if (input.geo !== undefined) lines.push(line("GEO", `geo:${input.geo.latitude},${input.geo.longitude}`))
  for (const sp of input.socialProfiles ?? []) {
    lines.push(line("X-SOCIALPROFILE", sp.url, sp.type === undefined ? [] : [["TYPE", [sp.type]]]))
  }
  if (input.url !== undefined) lines.push(line("URL", input.url))
  if (input.note !== undefined) lines.push(line("NOTE", escapeText(input.note)))
  if (input.uid !== undefined) lines.push(line("UID", input.uid))
  if (input.rev !== undefined) lines.push(line("REV", input.rev))
  return { name: "VCARD", lines, children: [] }
}

const dedupeTypesCaseInsensitive = (types: ReadonlyArray<string>): ReadonlyArray<string> => {
  const seen = new Set<string>()
  const out: Array<string> = []
  for (const t of types) {
    const lower = Str.toLowerCase(t)
    if (seen.has(lower)) continue
    seen.add(lower)
    out.push(t)
  }
  return out
}

const normalizeLineParams = (
  params: ReadonlyArray<readonly [string, ReadonlyArray<string>]>,
  target: "3.0" | "4.0",
  options?: {
    readonly dropKeys?: ReadonlySet<string>
    readonly dropFirstType?: string | undefined
    readonly extraParams?: ReadonlyArray<readonly [string, ReadonlyArray<string>]>
    readonly prependTypes?: ReadonlyArray<string>
  }
): ReadonlyArray<readonly [string, ReadonlyArray<string>]> => {
  const dropKeys = options?.dropKeys
  let dropTarget = options?.dropFirstType === undefined ? undefined : Str.toLowerCase(options.dropFirstType)
  const bareTypes: Array<string> = [...(options?.prependTypes ?? [])]
  const keptParams: Array<readonly [string, ReadonlyArray<string>]> = [...(options?.extraParams ?? [])]
  let hasPrefFlag = false
  let explicitPrefValue: ReadonlyArray<string> | undefined = undefined
  for (const [k, vals] of params) {
    const key = Str.toUpperCase(k)
    if (dropKeys !== undefined && dropKeys.has(key)) continue
    if (vals.length === 0) {
      if (key === "PREF") {
        hasPrefFlag = true
      } else if (key !== "BASE64" && key !== "QUOTED-PRINTABLE") {
        const lower = Str.toLowerCase(key)
        if (dropTarget !== undefined && lower === dropTarget) {
          dropTarget = undefined
        } else {
          bareTypes.push(lower)
        }
      }
    } else if (key === "TYPE") {
      for (const v of vals) {
        const lower = Str.toLowerCase(v)
        if (lower === "pref") {
          hasPrefFlag = true
        } else if (dropTarget !== undefined && lower === dropTarget) {
          dropTarget = undefined
        } else {
          bareTypes.push(lower)
        }
      }
    } else if (key === "PREF") {
      explicitPrefValue = vals
    } else {
      keptParams.push([k, vals])
    }
  }
  if (target === "3.0") {
    if (hasPrefFlag || explicitPrefValue !== undefined) {
      bareTypes.push("pref")
    }
    if (bareTypes.length > 0) {
      keptParams.push(["TYPE", dedupeTypesCaseInsensitive(bareTypes)])
    }
  } else {
    if (bareTypes.length > 0) {
      keptParams.push(["TYPE", dedupeTypesCaseInsensitive(bareTypes)])
    }
    if (explicitPrefValue !== undefined) {
      keptParams.push(["PREF", explicitPrefValue])
    } else if (hasPrefFlag) {
      keptParams.push(["PREF", ["1"]])
    }
  }
  return keptParams
}

const sanitizeLineValue = (value: string): string => Str.replace(/\r\n|\r|\n/g, "\\n")(value)

const photoDroppedParamKeys = new Set(["ENCODING", "VALUE", "MEDIATYPE", "CHARSET"])
const qpDroppedParamKeys = new Set(["ENCODING", "CHARSET"])
const structuredSemicolonProps = new Set(["N", "ADR", "ORG"])
const textValuedProps = new Set(["FN", "TITLE", "NOTE", "NICKNAME", "ROLE", "LABEL", "X-ABLABEL"])

const normalizeCardVersion = (card: Component, target: "3.0" | "4.0"): Component => {
  const allowLegacyType = !isVcard4(card)
  const normalizedLines: Array<ContentLine> = [line("VERSION", target)]
  for (const item of card.lines) {
    if (item.name === "VERSION") continue
    const isQp = isQuotedPrintableLine(item)
    if (item.name === "PHOTO") {
      const hasExplicitMediaType = getParam(item, "MEDIATYPE").length > 0
      const parsed = parsePhoto(item, allowLegacyType)
      if (parsed !== undefined && "bytes" in parsed) {
        const isDataUri = /^data:/i.test(Str.trim(decodedRawValue(item)))
        const dropFirstType = !hasExplicitMediaType && !isDataUri ? firstImageType(item) : undefined
        if (target === "4.0") {
          normalizedLines.push({
            ...item,
            value: `data:${parsed.mediaType};base64,${Base64.encode(parsed.bytes)}`,
            params: normalizeLineParams(item.params, target, {
              dropKeys: photoDroppedParamKeys,
              dropFirstType
            })
          })
        } else {
          const subtype = imageSubtypeOf(parsed.mediaType)
          normalizedLines.push({
            ...item,
            value: Base64.encode(parsed.bytes),
            params: normalizeLineParams(item.params, target, {
              dropKeys: photoDroppedParamKeys,
              dropFirstType,
              extraParams: [["ENCODING", ["b"]]],
              prependTypes: [subtype]
            })
          })
        }
        continue
      }
      if (parsed !== undefined && "uri" in parsed) {
        const safeUri = sanitizeLineValue(parsed.uri)
        const dropFirstType = allowLegacyType && !hasExplicitMediaType ? firstImageType(item) : undefined
        if (target === "4.0") {
          normalizedLines.push({
            ...item,
            value: safeUri,
            params: normalizeLineParams(item.params, target, {
              dropKeys: photoDroppedParamKeys,
              dropFirstType,
              extraParams: parsed.mediaType === undefined ? [] : [["MEDIATYPE", [parsed.mediaType]]]
            })
          })
        } else {
          normalizedLines.push({
            ...item,
            value: safeUri,
            params: normalizeLineParams(item.params, target, {
              dropKeys: photoDroppedParamKeys,
              dropFirstType,
              extraParams: [["VALUE", ["URI"]]],
              prependTypes: parsed.mediaType === undefined ? [] : [imageSubtypeOf(parsed.mediaType)]
            })
          })
        }
        continue
      }
    }
    if (item.name === "GEO") {
      const geo = parseGeo(decodedRawValue(item))
      if (geo !== undefined) {
        normalizedLines.push({
          ...item,
          value: target === "4.0" ? `geo:${geo.latitude},${geo.longitude}` : `${geo.latitude};${geo.longitude}`,
          params: normalizeLineParams(item.params, target, isQp ? { dropKeys: qpDroppedParamKeys } : undefined)
        })
        continue
      }
    }
    if (isQp) {
      const nextValue = structuredSemicolonProps.has(item.name)
        ? Arr.join(Arr.map(splitDecodedFields(item, ";"), escapeText), ";")
        : item.name === "CATEGORIES"
        ? Arr.join(Arr.map(splitDecodedFields(item, ","), escapeText), ",")
        : textValuedProps.has(item.name)
        ? escapeText(decodedRawValue(item))
        : sanitizeLineValue(decodedRawValue(item))
      normalizedLines.push({
        ...item,
        value: nextValue,
        params: normalizeLineParams(item.params, target, { dropKeys: qpDroppedParamKeys })
      })
      continue
    }
    normalizedLines.push({
      ...item,
      params: normalizeLineParams(item.params, target)
    })
  }
  return { ...card, lines: normalizedLines }
}

/**
 * Normalizes every card in an address book to vCard `"3.0"` or `"4.0"` syntax
 * (converting `VERSION`, `PHOTO` data URIs / `ENCODING=b`, `GEO`, and bare vCard
 * 2.1 `TYPE` flags).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const normalizeVersion: {
  (version: "3.0" | "4.0"): (self: AddressBook) => AddressBook
  (self: AddressBook, version: "3.0" | "4.0"): AddressBook
} = dual(
  2,
  (self: AddressBook, version: "3.0" | "4.0"): AddressBook =>
    make(Arr.map(self.cards, (card) => normalizeCardVersion(card, version)))
)

/**
 * Lists the contacts in an address book, in order.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const contacts = (self: AddressBook): ReadonlyArray<ContactNode> => Arr.map(self.cards, toContactNode)

/**
 * Adds contacts at the end of an address book.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (items: ReadonlyArray<Contact | ContactNode>): (self: AddressBook) => AddressBook
  (self: AddressBook, items: ReadonlyArray<Contact | ContactNode>): AddressBook
} = dual(2, (self: AddressBook, items: ReadonlyArray<Contact | ContactNode>): AddressBook =>
  make([
    ...self.cards,
    ...Arr.map(items, (item) => item._tag === "ContactNode" ? item.component : renderContact(item))
  ]))

/**
 * Replaces each contact with the contacts returned by `f`.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const flatMap: {
  (f: (node: ContactNode) => ReadonlyArray<Contact | ContactNode>): (self: AddressBook) => AddressBook
  (self: AddressBook, f: (node: ContactNode) => ReadonlyArray<Contact | ContactNode>): AddressBook
} = dual(
  2,
  (self: AddressBook, f: (node: ContactNode) => ReadonlyArray<Contact | ContactNode>): AddressBook =>
    make(
      Arr.flatMap(
        self.cards,
        (card) =>
          Arr.map(f(toContactNode(card)), (item) => item._tag === "ContactNode" ? item.component : renderContact(item))
      )
    )
)

/**
 * Reads one or more vCards from text.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeString: (text: string) => Effect.Effect<AddressBook, OfficeError> = Effect.fn(
  "Vcard.decodeString"
)(
  function*(text: string) {
    const components = yield* Effect.fromResult(parseComponents(text))
    const cards = Arr.filter(components, (item) => item.name === "VCARD")
    if (cards.length === 0) {
      return yield* OfficeError.make({ reason: Unsupported.make({ message: "Input does not contain a VCARD" }) })
    }
    return make(cards)
  }
)

/**
 * Reads one or more vCards from UTF-8 bytes.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode: (bytes: Uint8Array) => Effect.Effect<AddressBook, OfficeError> = (bytes) =>
  decodeString(utf8Decode(bytes))

/**
 * Serializes an address book to RFC 6350 text with CRLF line endings and 75-octet folding.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encodeString = (self: AddressBook): string => self.cards.length === 0 ? "" : formatComponents(self.cards)

/**
 * Serializes an address book to UTF-8 bytes.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (self: AddressBook): Effect.Effect<Uint8Array> =>
  Effect.sync(() => self.pipe(encodeString, utf8Encode))

const decodeOneCardLines = (lines: ReadonlyArray<string>): Effect.Effect<ContactNode, OfficeError> =>
  Effect.fromResult(parseComponents(Arr.join(lines, "\r\n"))).pipe(
    Effect.flatMap((components) => {
      const card = Arr.filter(components, (item) => item.name === "VCARD")[0]
      return card === undefined
        ? Effect.fail(OfficeError.make({ reason: Unsupported.make({ message: "Input does not contain a VCARD" }) }))
        : Effect.succeed(toContactNode(card))
    })
  )

/**
 * Incrementally decodes a byte stream of concatenated `.vcf` cards into
 * `ContactNode` values with O(1) memory per contact.
 *
 * **Details**
 *
 * Streams UTF-8 chunks across arbitrary chunk boundaries, handles CRLF/LF line
 * endings, RFC 6350 folded continuations, and vCard 2.1 quoted-printable soft
 * line breaks, emitting each `ContactNode` as soon as its `END:VCARD` arrives.
 *
 * @stability experimental
 * @category decoding
 * @since 0.3.0
 */
export const decodeStream = <E = never, R = never>(
  bytes: Stream.Stream<Uint8Array, E, R>
): Stream.Stream<ContactNode, OfficeError | E, R> =>
  Stream.suspend(() => {
    let pending = ""
    let trailingCr = false
    let inCard = false
    let cardLines: Array<string> = []
    let qpContinues = false

    const isQpHeader = (l: string): boolean => {
      const colon = Str.indexOf(":")(l)
      if (Option.isNone(colon)) return false
      return /(?:^|;)(?:ENCODING=)?QUOTED-PRINTABLE(?:;|$)/i.test(Str.slice(0, colon.value)(l))
    }

    const pushLine = (rawLine: string, out: Array<ReadonlyArray<string>>): Effect.Effect<void, OfficeError> => {
      const isFolded = Str.startsWith(" ")(rawLine) || Str.startsWith("\t")(rawLine)
      if (!inCard) {
        if (Str.trim(rawLine).length === 0) return Effect.void
        if (!isFolded && Str.toUpperCase(Str.trim(rawLine)) === "BEGIN:VCARD") {
          inCard = true
          cardLines = [rawLine]
          qpContinues = false
          return Effect.void
        }
        return Effect.fail(
          OfficeError.make({ reason: Unsupported.make({ message: `Unexpected vCard line outside VCARD: ${rawLine}` }) })
        )
      }
      cardLines.push(rawLine)
      const wasQp = qpContinues
      if (wasQp) {
        qpContinues = Str.endsWith("=")(rawLine)
        return Effect.void
      }
      if (isFolded) return Effect.void
      if (isQpHeader(rawLine) && Str.endsWith("=")(rawLine)) {
        qpContinues = true
        return Effect.void
      }
      if (Str.toUpperCase(Str.trim(rawLine)) === "END:VCARD") {
        out.push(cardLines)
        cardLines = []
        inCard = false
        qpContinues = false
      }
      return Effect.void
    }

    const body = bytes.pipe(
      Stream.decodeText(),
      Stream.mapEffect((chunk): Effect.Effect<ReadonlyArray<ContactNode>, OfficeError> =>
        Effect.gen(function*() {
          let text = chunk
          if (trailingCr) {
            trailingCr = false
            if (Str.startsWith("\n")(text)) text = Str.slice(1)(text)
          }
          if (text.length === 0) return []
          if (Str.endsWith("\r")(text)) trailingCr = true
          const combined = `${pending}${text}`
          const lines = [...Str.split(/\r\n|\r|\n/)(combined)]
          pending = trailingCr ? "" : (lines.pop() ?? "")
          if (trailingCr && lines.length > 0 && lines[lines.length - 1] === "") lines.pop()
          const completed: Array<ReadonlyArray<string>> = []
          for (const l of lines) {
            yield* pushLine(l, completed)
          }
          return yield* Effect.forEach(completed, decodeOneCardLines, { concurrency: 1 })
        })
      ),
      Stream.flatMap((cards) => Stream.fromIterable(cards))
    )

    const tail = Stream.fromEffect(
      Effect.gen(function*() {
        const completed: Array<ReadonlyArray<string>> = []
        if (pending.length > 0) {
          yield* pushLine(pending, completed)
          pending = ""
        }
        if (inCard) {
          return yield* OfficeError.make({ reason: Unsupported.make({ message: "Unclosed VCARD in stream" }) })
        }
        return yield* Effect.forEach(completed, decodeOneCardLines, { concurrency: 1 })
      })
    ).pipe(Stream.flatMap((cards) => Stream.fromIterable(cards)))

    return Stream.concat(body, tail)
  })

/**
 * Incrementally serializes a stream of `Contact` or `ContactNode` values into
 * UTF-8 `.vcf` byte chunks with O(1) memory per contact.
 *
 * @stability experimental
 * @category encoding
 * @since 0.3.0
 */
export const encodeStream = <E = never, R = never>(
  contacts: Stream.Stream<Contact | ContactNode, E, R>
): Stream.Stream<Uint8Array, E, R> =>
  contacts.pipe(
    Stream.map((item) =>
      utf8Encode(formatComponents([item._tag === "ContactNode" ? item.component : renderContact(item)]))
    )
  )

/**
 * Creates a `Channel` that incrementally decodes UTF-8 `.vcf` byte chunks into
 * `ContactNode` values for use with `Stream.pipeThroughChannel`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.3.0
 */
export const decodeChannel = <IE = never>(): Channel.Channel<
  Arr.NonEmptyReadonlyArray<ContactNode>,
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
      (s) => decodeStream(s),
      Stream.toChannel,
      (ch) => Channel.toPullScoped(ch, scope)
    )
  )

/**
 * Creates a `Channel` that incrementally encodes `Contact` or `ContactNode`
 * values into UTF-8 `.vcf` byte chunks for use with `Stream.pipeThroughChannel`.
 *
 * @stability experimental
 * @category encoding
 * @since 0.3.0
 */
export const encodeChannel = <IE = never>(): Channel.Channel<
  Arr.NonEmptyReadonlyArray<Uint8Array>,
  IE,
  void,
  Arr.NonEmptyReadonlyArray<Contact | ContactNode>,
  IE,
  unknown
> =>
  Channel.fromTransform((upstream, scope) =>
    upstream.pipe(
      Pull.catchDone(() => Cause.done()),
      Effect.succeed,
      Stream.fromPull,
      (s) => encodeStream(s),
      Stream.toChannel,
      (ch) => Channel.toPullScoped(ch, scope)
    )
  )
