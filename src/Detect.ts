/**
 * Detect which office, document, calendar, contact, or email format raw bytes
 * represent by inspecting magic bytes, archive manifests, and text headers.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { utf8Decode } from "./internal/text.ts"
import { readZipFilesFiltered } from "./internal/zip.ts"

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
  | "rtf"
  | "doc"
  | "xls"
  | "ppt"
  | "encrypted-ooxml"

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
  eml: { format: "eml", mimeType: "message/rfc822", extension: ".eml" },
  rtf: { format: "rtf", mimeType: "application/rtf", extension: ".rtf" },
  doc: { format: "doc", mimeType: "application/msword", extension: ".doc" },
  xls: { format: "xls", mimeType: "application/vnd.ms-excel", extension: ".xls" },
  ppt: { format: "ppt", mimeType: "application/vnd.ms-powerpoint", extension: ".ppt" },
  "encrypted-ooxml": {
    format: "encrypted-ooxml",
    mimeType: "application/x-ole-storage",
    extension: ".bin"
  }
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

const isOle2 = (bytes: Uint8Array): boolean =>
  bytes.length >= 8 &&
  bytes[0] === 0xd0 &&
  bytes[1] === 0xcf &&
  bytes[2] === 0x11 &&
  bytes[3] === 0xe0 &&
  bytes[4] === 0xa1 &&
  bytes[5] === 0xb1 &&
  bytes[6] === 0x1a &&
  bytes[7] === 0xe1

const containsUtf16LeInRange = (bytes: Uint8Array, start: number, end: number, asciiName: string): boolean => {
  const needleLen = asciiName.length * 2
  const hi = Math.min(bytes.length, end)
  if (hi - start < needleLen) return false
  const limit = hi - needleLen
  for (let i = start; i <= limit; i++) {
    let ok = true
    for (let j = 0; j < asciiName.length; j++) {
      const code = Option.getOrElse(Str.charCodeAt(j)(asciiName), () => 0)
      if (bytes[i + j * 2] !== code || bytes[i + j * 2 + 1] !== 0) {
        ok = false
        break
      }
    }
    if (ok) return true
  }
  return false
}

const classifyOle2Slice = (bytes: Uint8Array, start: number, end: number): Option.Option<DetectedFormat> => {
  if (containsUtf16LeInRange(bytes, start, end, "EncryptedPackage")) return Option.some(formats["encrypted-ooxml"])
  if (containsUtf16LeInRange(bytes, start, end, "WordDocument")) return Option.some(formats.doc)
  if (containsUtf16LeInRange(bytes, start, end, "Workbook") || containsUtf16LeInRange(bytes, start, end, "Book")) {
    return Option.some(formats.xls)
  }
  if (containsUtf16LeInRange(bytes, start, end, "PowerPoint Document")) return Option.some(formats.ppt)
  return Option.none()
}

const classifyOle2 = (bytes: Uint8Array): Option.Option<DetectedFormat> => {
  // Read OLE2 CFBF header to locate the actual directory sector (works even for large files where directory sits near EOF)
  if (bytes.length >= 512) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, 512)
    const sectorShift = view.getUint16(0x1e, true)
    const firstDirSector = view.getUint32(0x30, true)
    if ((sectorShift === 9 || sectorShift === 12) && firstDirSector < 0xfffffff0) {
      const sectorSize = 1 << sectorShift
      const dirStart = (firstDirSector + 1) * sectorSize
      if (dirStart < bytes.length) {
        const found = classifyOle2Slice(bytes, dirStart, dirStart + sectorSize * 16)
        if (Option.isSome(found)) return found
      }
    }
  }
  return classifyOle2Slice(bytes, 0, 65536)
}

const classifyZip = (bytes: Uint8Array): Effect.Effect<Option.Option<DetectedFormat>> =>
  readZipFilesFiltered(bytes, (p) => p === "mimetype" || p === "[Content_Types].xml").pipe(
    Effect.map((entries): Option.Option<DetectedFormat> => {
      const map = new Map(entries)
      const mimeBytes = map.get("mimetype")
      if (mimeBytes !== undefined) {
        const trimmed = Str.trim(utf8Decode(mimeBytes))
        if (trimmed === "application/epub+zip") return Option.some(formats.epub)
        if (trimmed === "application/vnd.oasis.opendocument.text") return Option.some(formats.odt)
        if (trimmed === "application/vnd.oasis.opendocument.spreadsheet") return Option.some(formats.ods)
        if (trimmed === "application/vnd.oasis.opendocument.presentation") return Option.some(formats.odp)
      }
      const ctBytes = map.get("[Content_Types].xml")
      if (ctBytes !== undefined) {
        const ct = utf8Decode(ctBytes)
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
  const sample = utf8Decode(bytes.subarray(0, Math.min(bytes.length, 4096)))
  const trimmed = Str.trimStart(sample)
  if (Str.startsWith("{\\rtf")(trimmed)) return Option.some(formats.rtf)
  if (Str.startsWith("BEGIN:VCALENDAR")(trimmed)) return Option.some(formats.ics)
  if (Str.startsWith("BEGIN:VCARD")(trimmed)) return Option.some(formats.vcf)
  if (Str.startsWith("From ")(trimmed)) {
    const rest = Str.split(/\r?\n/)(trimmed)
    if (
      Arr.some(
        Arr.drop(rest, 1),
        (line) =>
          /^(?:From|To|Subject|Date|Message-ID|MIME-Version|Content-Type|Content-Transfer-Encoding|Return-Path|Delivered-To|Received):/i
            .test(line)
      )
    ) {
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
  if (isOle2(bytes)) return Effect.succeed(classifyOle2(bytes))
  if (isZip(bytes)) return classifyZip(bytes)
  return Effect.succeed(classifyText(bytes))
}
