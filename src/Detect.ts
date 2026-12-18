/**
 * Detect which office, document, calendar, contact, or email format raw bytes
 * represent by inspecting magic bytes, archive manifests, and text headers.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Zip from "effect/encoding/Zip"
import * as Option from "effect/Option"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"

/**
 * Identifier of a detected format supported by `effect-office`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type FormatId =
  | "docx"
  | "dotx"
  | "docm"
  | "xlsx"
  | "xltx"
  | "xlsm"
  | "pptx"
  | "potx"
  | "pptm"
  | "pdf"
  | "epub"
  | "odt"
  | "ods"
  | "odp"
  | "ics"
  | "vcf"
  | "mbox"
  | "eml"

/**
 * Detected file format metadata.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface DetectedFormat {
  readonly format: FormatId
  readonly mimeType: string
  readonly extension: string
}

const formats: Readonly<Record<FormatId, DetectedFormat>> = {
  docx: {
    format: "docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    extension: ".docx"
  },
  dotx: {
    format: "dotx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.template",
    extension: ".dotx"
  },
  docm: {
    format: "docm",
    mimeType: "application/vnd.ms-word.document.macroEnabled.12",
    extension: ".docm"
  },
  xlsx: {
    format: "xlsx",
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    extension: ".xlsx"
  },
  xltx: {
    format: "xltx",
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.template",
    extension: ".xltx"
  },
  xlsm: {
    format: "xlsm",
    mimeType: "application/vnd.ms-excel.sheet.macroEnabled.12",
    extension: ".xlsm"
  },
  pptx: {
    format: "pptx",
    mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    extension: ".pptx"
  },
  potx: {
    format: "potx",
    mimeType: "application/vnd.openxmlformats-officedocument.presentationml.template",
    extension: ".potx"
  },
  pptm: {
    format: "pptm",
    mimeType: "application/vnd.ms-powerpoint.presentation.macroEnabled.12",
    extension: ".pptm"
  },
  pdf: { format: "pdf", mimeType: "application/pdf", extension: ".pdf" },
  epub: { format: "epub", mimeType: "application/epub+zip", extension: ".epub" },
  odt: { format: "odt", mimeType: "application/vnd.oasis.opendocument.text", extension: ".odt" },
  ods: { format: "ods", mimeType: "application/vnd.oasis.opendocument.spreadsheet", extension: ".ods" },
  odp: { format: "odp", mimeType: "application/vnd.oasis.opendocument.presentation", extension: ".odp" },
  ics: { format: "ics", mimeType: "text/calendar", extension: ".ics" },
  vcf: { format: "vcf", mimeType: "text/vcard", extension: ".vcf" },
  mbox: { format: "mbox", mimeType: "application/mbox", extension: ".mbox" },
  eml: { format: "eml", mimeType: "message/rfc822", extension: ".eml" }
}

const utf8Decode = new TextDecoder()

const concatBytes = (chunks: ReadonlyArray<Uint8Array>): Uint8Array => {
  let total = 0
  for (const chunk of chunks) total += chunk.length
  const out = new Uint8Array(total)
  let offset = 0
  for (const chunk of chunks) {
    out.set(chunk, offset)
    offset += chunk.length
  }
  return out
}

const isZip = (bytes: Uint8Array): boolean =>
  bytes.length >= 4 &&
  bytes[0] === 0x50 &&
  bytes[1] === 0x4b &&
  (bytes[2] === 0x03 || bytes[2] === 0x05 || bytes[2] === 0x07) &&
  (bytes[3] === 0x04 || bytes[3] === 0x06 || bytes[3] === 0x08)

const isPdf = (bytes: Uint8Array): boolean =>
  bytes.length >= 5 &&
  bytes[0] === 0x25 &&
  bytes[1] === 0x50 &&
  bytes[2] === 0x44 &&
  bytes[3] === 0x46 &&
  bytes[4] === 0x2d

const classifyZip = (bytes: Uint8Array): Effect.Effect<Option.Option<DetectedFormat>> =>
  Stream.make(bytes).pipe(
    Stream.pipeThroughChannel(Zip.decode()),
    Stream.filter((entry) => entry.header.type === "File"),
    Stream.mapEffect((entry): Effect.Effect<readonly [string, string | undefined], Zip.ZipError> => {
      const p = entry.header.path
      if (p === "mimetype" || p === "[Content_Types].xml") {
        return entry.body.pipe(
          Stream.runCollect,
          Effect.map((chunks): readonly [string, string | undefined] => [p, utf8Decode.decode(concatBytes(chunks))])
        )
      }
      return Stream.runDrain(entry.body).pipe(Effect.as([p, undefined] as readonly [string, string | undefined]))
    }),
    Stream.runCollect,
    Effect.map((entries): Option.Option<DetectedFormat> => {
      const map = new Map(entries)
      const mime = map.get("mimetype")
      if (mime !== undefined) {
        const trimmed = Str.trim(mime)
        if (trimmed === "application/epub+zip") return Option.some(formats.epub)
        if (trimmed === "application/vnd.oasis.opendocument.text") return Option.some(formats.odt)
        if (trimmed === "application/vnd.oasis.opendocument.spreadsheet") return Option.some(formats.ods)
        if (trimmed === "application/vnd.oasis.opendocument.presentation") return Option.some(formats.odp)
      }
      const ct = map.get("[Content_Types].xml")
      if (ct !== undefined) {
        if (Str.includes("wordprocessingml.document.main+xml")(ct)) return Option.some(formats.docx)
        if (Str.includes("wordprocessingml.template.main+xml")(ct)) return Option.some(formats.dotx)
        if (Str.includes("word.document.macroEnabled.main+xml")(ct)) return Option.some(formats.docm)
        if (Str.includes("spreadsheetml.sheet.main+xml")(ct)) return Option.some(formats.xlsx)
        if (Str.includes("spreadsheetml.template.main+xml")(ct)) return Option.some(formats.xltx)
        if (Str.includes("excel.sheet.macroEnabled.main+xml")(ct)) return Option.some(formats.xlsm)
        if (Str.includes("presentationml.presentation.main+xml")(ct)) return Option.some(formats.pptx)
        if (Str.includes("presentationml.template.main+xml")(ct)) return Option.some(formats.potx)
        if (Str.includes("powerpoint.presentation.macroEnabled.main+xml")(ct)) return Option.some(formats.pptm)
      }
      if (map.has("META-INF/container.xml")) return Option.some(formats.epub)
      return Option.none()
    }),
    Effect.orElseSucceed(() => Option.none<DetectedFormat>())
  )

const classifyText = (bytes: Uint8Array): Option.Option<DetectedFormat> => {
  const sample = utf8Decode.decode(bytes.subarray(0, Math.min(bytes.length, 4096)))
  const trimmed = Str.trimStart(sample)
  if (Str.startsWith("BEGIN:VCALENDAR")(trimmed)) return Option.some(formats.ics)
  if (Str.startsWith("BEGIN:VCARD")(trimmed)) return Option.some(formats.vcf)
  if (Str.startsWith("From ")(trimmed)) {
    const rest = Str.split(/\r?\n/)(trimmed)
    if (Arr.some(Arr.drop(rest, 1), (line) => /^(?:From|To|Subject|Date|Message-ID|MIME-Version):/i.test(line))) {
      return Option.some(formats.mbox)
    }
  }
  const head = Str.split(/\r?\n\r?\n/)(trimmed)[0] ?? ""
  const headerLines = Str.split(/\r?\n/)(head)
  const emailHeaders = Arr.filter(
    headerLines,
    (line) => /^(?:From|To|Subject|Date|Message-ID|MIME-Version|Return-Path|Delivered-To):/i.test(line)
  )
  if (emailHeaders.length >= 2) return Option.some(formats.eml)
  return Option.none()
}

/**
 * Inspects raw bytes and returns the detected `effect-office` format, or
 * `Option.none()` when unrecognized.
 *
 * @stability experimental
 * @category detection
 * @since 0.1.0
 */
export const detect = (bytes: Uint8Array): Effect.Effect<Option.Option<DetectedFormat>> => {
  if (bytes.length === 0) return Effect.succeedNone
  if (isPdf(bytes)) return Effect.succeedSome(formats.pdf)
  if (isZip(bytes)) return classifyZip(bytes)
  return Effect.succeed(classifyText(bytes))
}
