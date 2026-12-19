/**
 * Create and edit email (`.eml`) files built on `Mime`.
 *
 * An `Email` is an immutable value holding its underlying `Mime.Entity`, so
 * headers such as `Message-ID`, `Received`, and `X-*` survive edits untouched.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import { dual } from "effect/Function"
import * as Option from "effect/Option"
import * as Pipeable from "effect/Pipeable"
import * as Str from "effect/String"
import { utf8Encode } from "./internal/text.ts"
import * as Mime from "./Mime.ts"
import type { OfficeError } from "./OfficeError.ts"

/**
 * An email message (`.eml`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Email extends Pipeable.Pipeable {
  readonly _tag: "Email"
  readonly entity: Mime.Entity
}

/**
 * An email address with an optional display name.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Address {
  readonly email: string
  readonly name?: string | undefined
}

/**
 * A file attached to an email.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Attachment {
  readonly filename: string
  readonly contentType: string
  readonly bytes: Uint8Array
}

/**
 * An inline MIME resource referenced from HTML via `cid:<cid>` inside
 * `multipart/related`.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface InlineAsset {
  readonly cid: string
  readonly contentType: string
  readonly bytes: Uint8Array
  readonly filename?: string | undefined
}

/**
 * Fields for creating a new email message.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface EmailOptions {
  readonly from: string | Address
  readonly to: string | Address | ReadonlyArray<string | Address>
  readonly cc?: string | Address | ReadonlyArray<string | Address> | undefined
  readonly subject: string
  readonly date?: DateTime.Utc | undefined
  readonly messageId?: string | undefined
  readonly inReplyTo?: string | undefined
  readonly references?: ReadonlyArray<string> | undefined
  readonly text?: string | undefined
  readonly html?: string | undefined
  readonly inline?: ReadonlyArray<InlineAsset> | undefined
  readonly attachments?: ReadonlyArray<Attachment> | undefined
  readonly headers?: ReadonlyArray<Mime.Header> | undefined
}

const wrap = (entity: Mime.Entity): Email => ({
  _tag: "Email",
  entity,
  pipe() {
    return Pipeable.pipeArguments(this, arguments)
  }
})

const formatAddress = (address: string | Address): string => {
  if (typeof address === "string") return address
  if (address.name === undefined) return address.email
  const display = /^[\x20-\x7e]*$/.test(address.name)
    ? /[",;<>@\\]/.test(address.name)
      ? `"${Str.replaceAll("\"", "\\\"")(address.name)}"`
      : address.name
    : Mime.encodeHeaderWord(address.name)
  return `${display} <${address.email}>`
}

const formatAddresses = (input: string | Address | ReadonlyArray<string | Address>): string => {
  const list = typeof input === "string" || "email" in input ? [input] : input
  return Arr.join(Arr.map(list, formatAddress), ", ")
}

const formatRfc5322Date = (date: DateTime.Utc): string =>
  Str.replace(/GMT$/, "+0000")(DateTime.toDateUtc(date).toUTCString())

const textPart = (subtype: "plain" | "html", content: string): Mime.LeafEntity => ({
  _tag: "Leaf",
  headers: [
    { name: "Content-Type", value: `text/${subtype}; charset=utf-8` },
    { name: "Content-Transfer-Encoding", value: "quoted-printable" }
  ],
  body: utf8Encode(content)
})

const isAscii = (s: string): boolean => /^[\x20-\x7e]*$/.test(s)

const formatDisposition = (kind: "attachment" | "inline", filename?: string): string => {
  if (filename === undefined) return kind
  if (isAscii(filename)) return Mime.formatParams(kind, [["filename", filename]])
  return `${kind}; filename*=${Mime.encodeRfc2231(filename)}`
}

const formatContentTypeName = (contentType: string, filename: string): string =>
  isAscii(filename)
    ? Mime.formatParams(contentType, [["name", filename]])
    : `${contentType}; name*=${Mime.encodeRfc2231(filename)}`

const attachmentPart = (attachment: Attachment): Mime.LeafEntity => ({
  _tag: "Leaf",
  headers: [
    { name: "Content-Type", value: formatContentTypeName(attachment.contentType, attachment.filename) },
    { name: "Content-Disposition", value: formatDisposition("attachment", attachment.filename) },
    { name: "Content-Transfer-Encoding", value: "base64" }
  ],
  body: attachment.bytes
})

const inlinePart = (asset: InlineAsset): Mime.LeafEntity => {
  const cleanCid = Str.replace(/^<|>$/g, "")(Str.trim(asset.cid))
  return {
    _tag: "Leaf",
    headers: [
      {
        name: "Content-Type",
        value: asset.filename === undefined
          ? asset.contentType
          : formatContentTypeName(asset.contentType, asset.filename)
      },
      { name: "Content-Disposition", value: formatDisposition("inline", asset.filename) },
      { name: "Content-ID", value: `<${cleanCid}>` },
      { name: "Content-Transfer-Encoding", value: "base64" }
    ],
    body: asset.bytes
  }
}

const altBoundary = "effect-office-alt"
const relatedBoundary = "effect-office-related"
const mixedBoundary = "effect-office-mixed"

/**
 * Creates a new email message with optional plain text, HTML, inline `cid:`
 * assets, threading headers, and file attachments.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const make = (options: EmailOptions): Email => {
  const headers: Array<Mime.Header> = [
    { name: "MIME-Version", value: "1.0" },
    { name: "From", value: formatAddress(options.from) },
    { name: "To", value: formatAddresses(options.to) }
  ]
  if (options.cc !== undefined) headers.push({ name: "Cc", value: formatAddresses(options.cc) })
  headers.push({ name: "Subject", value: Mime.encodeHeaderWord(options.subject) })
  if (options.date !== undefined) headers.push({ name: "Date", value: formatRfc5322Date(options.date) })
  if (options.messageId !== undefined) headers.push({ name: "Message-ID", value: options.messageId })
  if (options.inReplyTo !== undefined) headers.push({ name: "In-Reply-To", value: options.inReplyTo })
  if (options.references !== undefined && options.references.length > 0) {
    headers.push({ name: "References", value: Arr.join(options.references, " ") })
  }
  for (const extra of options.headers ?? []) headers.push(extra)

  const inlineFiles = options.inline ?? []
  const htmlOrRelated = (htmlContent: string): Mime.Entity =>
    inlineFiles.length === 0
      ? textPart("html", htmlContent)
      : {
        _tag: "Multipart",
        headers: [{ name: "Content-Type", value: `multipart/related; boundary="${relatedBoundary}"` }],
        boundary: relatedBoundary,
        parts: [textPart("html", htmlContent), ...Arr.map(inlineFiles, inlinePart)]
      }

  let bodyEntity: Mime.Entity
  if (options.text !== undefined && options.html !== undefined) {
    bodyEntity = {
      _tag: "Multipart",
      headers: [{ name: "Content-Type", value: `multipart/alternative; boundary="${altBoundary}"` }],
      boundary: altBoundary,
      parts: [textPart("plain", options.text), htmlOrRelated(options.html)]
    }
  } else if (options.html !== undefined) {
    bodyEntity = htmlOrRelated(options.html)
  } else {
    const plain = textPart("plain", options.text ?? "")
    bodyEntity = inlineFiles.length === 0
      ? plain
      : {
        _tag: "Multipart",
        headers: [{ name: "Content-Type", value: `multipart/related; boundary="${relatedBoundary}"` }],
        boundary: relatedBoundary,
        parts: [plain, ...Arr.map(inlineFiles, inlinePart)]
      }
  }

  const files = options.attachments ?? []
  if (files.length === 0) {
    return wrap({
      ...bodyEntity,
      headers: [...headers, ...bodyEntity.headers]
    })
  }
  return wrap({
    _tag: "Multipart",
    headers: [...headers, { name: "Content-Type", value: `multipart/mixed; boundary="${mixedBoundary}"` }],
    boundary: mixedBoundary,
    parts: [bodyEntity, ...Arr.map(files, attachmentPart)]
  })
}

/**
 * Returns the decoded value of a top-level header (case-insensitive).
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const header: {
  (name: string): (self: Email) => string | undefined
  (self: Email, name: string): string | undefined
} = dual(2, (self: Email, name: string): string | undefined => {
  const raw = Mime.getHeader(self.entity.headers, name)
  return raw === undefined ? undefined : Mime.decodeHeaderWord(raw)
})

/**
 * Returns the `From` header.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const from = (self: Email): string | undefined => header(self, "From")

/**
 * Returns the `To` header.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const to = (self: Email): string | undefined => header(self, "To")

/**
 * Returns the decoded `Subject` header.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const subject = (self: Email): string | undefined => header(self, "Subject")

/**
 * Returns the parsed `Date` header as `DateTime.Utc`, if present and valid.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const date = (self: Email): DateTime.Utc | undefined => {
  const raw = Mime.getHeader(self.entity.headers, "Date")
  if (raw === undefined) return undefined
  const millis = Date.parse(raw)
  return Number.isNaN(millis) ? undefined : Option.getOrUndefined(DateTime.make(millis))
}

const isInlineCidLeaf = (leaf: Mime.LeafEntity): boolean => {
  const cid = Mime.getHeader(leaf.headers, "Content-ID")
  if (cid === undefined || Str.trim(cid).length === 0) return false
  const disp = Mime.parseParams(Mime.getHeader(leaf.headers, "Content-Disposition") ?? "")
  if (disp.value === "attachment") return false
  const ct = Mime.parseParams(Mime.getHeader(leaf.headers, "Content-Type") ?? "text/plain")
  if ((ct.value === "text/plain" || ct.value === "text/html") && Mime.getParam(disp, "filename") === undefined) {
    return false
  }
  return true
}

const isAttachmentLeaf = (leaf: Mime.LeafEntity): boolean => {
  if (isInlineCidLeaf(leaf)) return false
  const disp = Mime.parseParams(Mime.getHeader(leaf.headers, "Content-Disposition") ?? "")
  return disp.value === "attachment" || Mime.getParam(disp, "filename") !== undefined
}

const collectLeaves = (entity: Mime.Entity): ReadonlyArray<Mime.LeafEntity> =>
  entity._tag === "Leaf" ? [entity] : Arr.flatMap(entity.parts, collectLeaves)

const collectEntities = (entity: Mime.Entity): ReadonlyArray<Mime.Entity> =>
  entity._tag === "Leaf" ? [entity] : [entity, ...Arr.flatMap(entity.parts, collectEntities)]

const findBody = (self: Email, mimeType: "text/plain" | "text/html"): string | undefined => {
  const leaf = Arr.filter(collectLeaves(self.entity), (part) => {
    if (isAttachmentLeaf(part) || isInlineCidLeaf(part)) return false
    const ct = Mime.parseParams(Mime.getHeader(part.headers, "Content-Type") ?? "text/plain")
    return ct.value === mimeType
  })[0]
  if (leaf === undefined) return undefined
  const ct = Mime.parseParams(Mime.getHeader(leaf.headers, "Content-Type") ?? "text/plain")
  return Mime.decodeText(leaf.body, Mime.getParam(ct, "charset"))
}

/**
 * Returns the `Message-ID` header, if present.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const messageId = (self: Email): string | undefined => header(self, "Message-ID")

/**
 * Returns the `In-Reply-To` header, if present.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const inReplyTo = (self: Email): string | undefined => header(self, "In-Reply-To")

/**
 * Returns the list of message IDs in the `References` header.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const references = (self: Email): ReadonlyArray<string> => {
  const raw = Mime.getHeader(self.entity.headers, "References")
  if (raw === undefined) return []
  return Arr.filter(Str.split(/\s+/)(Str.trim(raw)), Str.isNonEmpty)
}

/**
 * Creates a threaded reply to an existing email, populating `In-Reply-To`,
 * `References`, a `Re:` subject prefix (if not already present), and defaulting
 * `to` to the original `Reply-To` or `From` header.
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const reply: {
  (
    options: Omit<EmailOptions, "to" | "subject"> & {
      readonly to?: string | Address | ReadonlyArray<string | Address> | undefined
      readonly subject?: string | undefined
    }
  ): (original: Email) => Email
  (
    original: Email,
    options: Omit<EmailOptions, "to" | "subject"> & {
      readonly to?: string | Address | ReadonlyArray<string | Address> | undefined
      readonly subject?: string | undefined
    }
  ): Email
} = dual(
  2,
  (
    original: Email,
    options: Omit<EmailOptions, "to" | "subject"> & {
      readonly to?: string | Address | ReadonlyArray<string | Address> | undefined
      readonly subject?: string | undefined
    }
  ): Email => {
    const origId = messageId(original)
    const origRefs = references(original)
    const nextRefs = origId === undefined
      ? origRefs
      : Arr.dedupe([...origRefs, origId])
    const origSubject = subject(original) ?? ""
    const replySubject = options.subject ??
      (/^re:/i.test(Str.trim(origSubject)) ? origSubject : `Re: ${origSubject}`)
    const replyTo = options.to ?? header(original, "Reply-To") ?? from(original) ?? ""
    return make({
      ...options,
      to: replyTo,
      subject: replySubject,
      ...(origId !== undefined && options.inReplyTo === undefined ? { inReplyTo: origId } : {}),
      ...(nextRefs.length > 0 && options.references === undefined ? { references: nextRefs } : {})
    })
  }
)

/**
 * Lists the inline `Content-ID` assets (`cid:` resources) embedded in an email.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const inlineAssets = (self: Email): ReadonlyArray<InlineAsset> =>
  Arr.flatMap(collectLeaves(self.entity), (part): ReadonlyArray<InlineAsset> => {
    if (!isInlineCidLeaf(part)) return []
    const rawCid = Mime.getHeader(part.headers, "Content-ID") ?? ""
    const cid = Str.replace(/^<|>$/g, "")(Str.trim(rawCid))
    const ct = Mime.parseParams(Mime.getHeader(part.headers, "Content-Type") ?? "application/octet-stream")
    const disp = Mime.parseParams(Mime.getHeader(part.headers, "Content-Disposition") ?? "")
    const filename = Mime.getParam(disp, "filename") ?? Mime.getParam(ct, "name")
    return [{
      cid,
      contentType: ct.value,
      bytes: part.body,
      ...(filename !== undefined ? { filename: Mime.decodeHeaderWord(filename) } : {})
    }]
  })

/**
 * Returns `true` if the email carries an S/MIME or PGP/MIME signature
 * (`multipart/signed`, `application/pkcs7-signature`, or signed `pkcs7-mime`).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const isSigned = (self: Email): boolean =>
  Arr.some(collectEntities(self.entity), (ent) => {
    const ct = Mime.parseParams(Mime.getHeader(ent.headers, "Content-Type") ?? "")
    if (ct.value === "multipart/signed") return true
    if (ct.value === "application/pkcs7-signature" || ct.value === "application/x-pkcs7-signature") return true
    if (ct.value === "application/pkcs7-mime" || ct.value === "application/x-pkcs7-mime") {
      return Str.toLowerCase(Mime.getParam(ct, "smime-type") ?? "") === "signed-data"
    }
    return false
  })

/**
 * Returns `true` if the email is S/MIME or PGP/MIME encrypted
 * (`multipart/encrypted` or enveloped `application/pkcs7-mime`).
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const isEncrypted = (self: Email): boolean =>
  Arr.some(collectEntities(self.entity), (ent) => {
    const ct = Mime.parseParams(Mime.getHeader(ent.headers, "Content-Type") ?? "")
    if (ct.value === "multipart/encrypted") return true
    if (ct.value === "application/pkcs7-mime" || ct.value === "application/x-pkcs7-mime") {
      return Str.toLowerCase(Mime.getParam(ct, "smime-type") ?? "enveloped-data") !== "signed-data"
    }
    return false
  })

/**
 * Returns the `text/plain` body of an email, if present.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const text = (self: Email): string | undefined => findBody(self, "text/plain")

/**
 * Returns the `text/html` body of an email, if present.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const html = (self: Email): string | undefined => findBody(self, "text/html")

/**
 * Lists the decoded file attachments of an email.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const attachments = (self: Email): ReadonlyArray<Attachment> =>
  Arr.flatMap(collectLeaves(self.entity), (part) => {
    if (!isAttachmentLeaf(part)) return []
    const ct = Mime.parseParams(Mime.getHeader(part.headers, "Content-Type") ?? "application/octet-stream")
    const disp = Mime.parseParams(Mime.getHeader(part.headers, "Content-Disposition") ?? "")
    const filename = Mime.getParam(disp, "filename") ?? Mime.getParam(ct, "name") ?? "attachment"
    return [{ filename: Mime.decodeHeaderWord(filename), contentType: ct.value, bytes: part.body }]
  })

/**
 * Sets or replaces a top-level header on an email.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const setHeader: {
  (name: string, value: string): (self: Email) => Email
  (self: Email, name: string, value: string): Email
} = dual(3, (self: Email, name: string, value: string): Email =>
  wrap({
    ...self.entity,
    headers: Mime.setHeader(self.entity.headers, name, Mime.encodeHeaderWord(value))
  }))

/**
 * Attaches a file to an email, upgrading the top-level entity to
 * `multipart/mixed` when needed.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const attach: {
  (attachment: Attachment): (self: Email) => Email
  (self: Email, attachment: Attachment): Email
} = dual(2, (self: Email, attachment: Attachment): Email => {
  const part = attachmentPart(attachment)
  const ct = Mime.parseParams(Mime.getHeader(self.entity.headers, "Content-Type") ?? "")
  if (self.entity._tag === "Multipart" && ct.value === "multipart/mixed") {
    return wrap({ ...self.entity, parts: [...self.entity.parts, part] })
  }
  const topHeaders = Arr.filter(
    self.entity.headers,
    (h) => {
      const lower = Str.toLowerCase(h.name)
      return lower !== "content-type" && lower !== "content-transfer-encoding" && lower !== "content-disposition"
    }
  )
  const innerHeaders = Arr.filter(
    self.entity.headers,
    (h) => {
      const lower = Str.toLowerCase(h.name)
      return lower === "content-type" || lower === "content-transfer-encoding" || lower === "content-disposition"
    }
  )
  const inner: Mime.Entity = { ...self.entity, headers: innerHeaders }
  return wrap({
    _tag: "Multipart",
    headers: [
      ...topHeaders,
      { name: "Content-Type", value: `multipart/mixed; boundary="${mixedBoundary}"` }
    ],
    boundary: mixedBoundary,
    parts: [inner, part]
  })
})

const replaceInEntity = (entity: Mime.Entity, search: string, replacement: string): Mime.Entity => {
  if (entity._tag === "Multipart") {
    return { ...entity, parts: Arr.map(entity.parts, (part) => replaceInEntity(part, search, replacement)) }
  }
  if (isAttachmentLeaf(entity) || isInlineCidLeaf(entity)) return entity
  const ct = Mime.parseParams(Mime.getHeader(entity.headers, "Content-Type") ?? "text/plain")
  if (ct.value !== "text/plain" && ct.value !== "text/html") return entity
  const charset = Mime.getParam(ct, "charset")
  const current = Mime.decodeText(entity.body, charset)
  const next = Str.replaceAll(search, replacement)(current)
  if (next === current) return entity
  const nextHeaders =
    charset !== undefined && Str.toLowerCase(charset) !== "utf-8" && Str.toLowerCase(charset) !== "utf8"
      ? Mime.setHeader(entity.headers, "Content-Type", `${ct.value}; charset=utf-8`)
      : entity.headers
  return { ...entity, headers: nextHeaders, body: utf8Encode(next) }
}

/**
 * Replaces text in the `Subject` header and in `text/plain` and `text/html`
 * body parts, leaving attachments untouched.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const replaceText: {
  (search: string, replacement: string): (self: Email) => Email
  (self: Email, search: string, replacement: string): Email
} = dual(3, (self: Email, search: string, replacement: string): Email => {
  const replaced = replaceInEntity(self.entity, search, replacement)
  const currentSubject = subject(self)
  const updatedHeaders = currentSubject === undefined
    ? replaced.headers
    : Mime.setHeader(
      replaced.headers,
      "Subject",
      Mime.encodeHeaderWord(Str.replaceAll(search, replacement)(currentSubject))
    )
  return wrap({ ...replaced, headers: updatedHeaders })
})

/**
 * Reads an email message from RFC 5322 / MIME text.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeString = (raw: string): Effect.Effect<Email, OfficeError> => Effect.map(Mime.decodeString(raw), wrap)

/**
 * Reads an email message from raw RFC 5322 / MIME bytes, decoding UTF-8
 * headers while preserving raw 8-bit leaf payloads for charset decoding.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode = (bytes: Uint8Array): Effect.Effect<Email, OfficeError> => Effect.map(Mime.decode(bytes), wrap)

/**
 * Serializes an email message to RFC 5322 / MIME text.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encodeString = (self: Email): string => Mime.encodeString(self.entity)

/**
 * Serializes an email message to raw RFC 5322 / MIME bytes.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (self: Email): Effect.Effect<Uint8Array> => Mime.encode(self.entity)
