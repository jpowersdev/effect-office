/**
 * Detect which office, document, publishing, calendar, contact, email, or media
 * caption format raw bytes, filenames, or MIME types represent.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Effect from "effect/Effect"
import * as Zip from "effect/encoding/Zip"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Record from "effect/Record"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import { decodeText, hasUtf16Bom, utf8Decode } from "./internal/text.ts"

/**
 * Identifier of a detected format known to `effect-office`.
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
  | "odg"
  | "html"
  | "markdown"
  | "asciidoc"
  | "org"
  | "rst"
  | "latex"
  | "typst"
  | "fb2"
  | "rss"
  | "atom"
  | "opml"
  | "textpack"
  | "vtt"
  | "srt"
  | "ics"
  | "vcf"
  | "mbox"
  | "eml"
  | "msg"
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

/**
 * Optional hints for {@link detect} used only when raw byte signatures are
 * ambiguous (such as plain-text prose formats like Markdown, AsciiDoc, RST, or
 * Typst).
 *
 * @stability experimental
 * @category models
 * @since 0.4.0
 */
export interface DetectOptions {
  readonly filename?: string | undefined
  readonly mimeType?: string | undefined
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
  odg: { format: "odg", mimeType: "application/vnd.oasis.opendocument.graphics", extension: ".odg" },
  html: { format: "html", mimeType: "text/html", extension: ".html" },
  markdown: { format: "markdown", mimeType: "text/markdown", extension: ".md" },
  asciidoc: { format: "asciidoc", mimeType: "text/asciidoc", extension: ".adoc" },
  org: { format: "org", mimeType: "text/org", extension: ".org" },
  rst: { format: "rst", mimeType: "text/x-rst", extension: ".rst" },
  latex: { format: "latex", mimeType: "application/x-latex", extension: ".tex" },
  typst: { format: "typst", mimeType: "text/x-typst", extension: ".typ" },
  fb2: { format: "fb2", mimeType: "application/x-fictionbook+xml", extension: ".fb2" },
  rss: { format: "rss", mimeType: "application/rss+xml", extension: ".rss" },
  atom: { format: "atom", mimeType: "application/atom+xml", extension: ".atom" },
  opml: { format: "opml", mimeType: "text/x-opml", extension: ".opml" },
  textpack: { format: "textpack", mimeType: "application/vnd.textpack+zip", extension: ".textpack" },
  vtt: { format: "vtt", mimeType: "text/vtt", extension: ".vtt" },
  srt: { format: "srt", mimeType: "application/x-subrip", extension: ".srt" },
  ics: { format: "ics", mimeType: "text/calendar", extension: ".ics" },
  vcf: { format: "vcf", mimeType: "text/vcard", extension: ".vcf" },
  mbox: { format: "mbox", mimeType: "application/mbox", extension: ".mbox" },
  eml: { format: "eml", mimeType: "message/rfc822", extension: ".eml" },
  msg: { format: "msg", mimeType: "application/vnd.ms-outlook", extension: ".msg" },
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

const extensionMap: ReadonlyMap<string, FormatId> = new Map<string, FormatId>([
  ["docx", "docx"],
  ["dotx", "dotx"],
  ["docm", "docm"],
  ["xlsx", "xlsx"],
  ["xltx", "xltx"],
  ["xlsm", "xlsm"],
  ["pptx", "pptx"],
  ["potx", "potx"],
  ["pptm", "pptm"],
  ["pdf", "pdf"],
  ["epub", "epub"],
  ["odt", "odt"],
  ["ods", "ods"],
  ["odp", "odp"],
  ["odg", "odg"],
  ["html", "html"],
  ["htm", "html"],
  ["xhtml", "html"],
  ["md", "markdown"],
  ["markdown", "markdown"],
  ["mdown", "markdown"],
  ["mkd", "markdown"],
  ["adoc", "asciidoc"],
  ["asciidoc", "asciidoc"],
  ["asc", "asciidoc"],
  ["org", "org"],
  ["rst", "rst"],
  ["rest", "rst"],
  ["tex", "latex"],
  ["latex", "latex"],
  ["typ", "typst"],
  ["typst", "typst"],
  ["fb2", "fb2"],
  ["rss", "rss"],
  ["atom", "atom"],
  ["opml", "opml"],
  ["textpack", "textpack"],
  ["vtt", "vtt"],
  ["srt", "srt"],
  ["ics", "ics"],
  ["ical", "ics"],
  ["ifb", "ics"],
  ["vcf", "vcf"],
  ["vcard", "vcf"],
  ["mbox", "mbox"],
  ["mbx", "mbox"],
  ["eml", "eml"],
  ["msg", "msg"],
  ["rtf", "rtf"],
  ["doc", "doc"],
  ["xls", "xls"],
  ["ppt", "ppt"]
])

const mimeMap: ReadonlyMap<string, FormatId> = new Map<string, FormatId>([
  ...Arr.map(Record.values(formats), (f): readonly [string, FormatId] => [Str.toLowerCase(f.mimeType), f.format]),
  ["application/xhtml+xml", "html"],
  ["text/x-markdown", "markdown"],
  ["text/x-asciidoc", "asciidoc"],
  ["text/x-org", "org"],
  ["text/restructuredtext", "rst"],
  ["text/x-tex", "latex"],
  ["application/x-tex", "latex"],
  ["text/rtf", "rtf"],
  ["text/x-vcard", "vcf"],
  ["application/opml+xml", "opml"],
  ["text/srt", "srt"]
])

/**
 * Returns the canonical {@link DetectedFormat} metadata for a {@link FormatId}.
 *
 * @stability experimental
 * @category detection
 * @since 0.4.0
 */
export const info = (format: FormatId): DetectedFormat => formats[format]

/**
 * Looks up a format from a filename, path, or extension (with or without a
 * leading dot).
 *
 * @stability experimental
 * @category detection
 * @since 0.4.0
 */
export const fromExtension = (filenameOrExt: string): Option.Option<DetectedFormat> => {
  const trimmed = Str.trim(filenameOrExt)
  if (trimmed.length === 0) return Option.none()
  const slashIdx = Math.max(
    Option.getOrElse(Str.lastIndexOf("/")(trimmed), () => -1),
    Option.getOrElse(Str.lastIndexOf("\\")(trimmed), () => -1)
  )
  const base = slashIdx >= 0 ? Str.slice(slashIdx + 1)(trimmed) : trimmed
  const dotIdx = Option.getOrElse(Str.lastIndexOf(".")(base), () => -1)
  const ext = dotIdx >= 0 ? Str.slice(dotIdx + 1)(base) : (slashIdx >= 0 ? "" : base)
  if (ext.length === 0) return Option.none()
  const found = extensionMap.get(Str.toLowerCase(ext))
  return found === undefined ? Option.none() : Option.some(formats[found])
}

/**
 * Looks up a format from a MIME content type (ignoring optional parameters such
 * as `; charset=utf-8`).
 *
 * @stability experimental
 * @category detection
 * @since 0.4.0
 */
export const fromMimeType = (mimeType: string): Option.Option<DetectedFormat> => {
  const semi = Option.getOrElse(Str.indexOf(";")(mimeType), () => -1)
  const essence = Str.toLowerCase(Str.trim(semi >= 0 ? Str.slice(0, semi)(mimeType) : mimeType))
  if (essence.length === 0) return Option.none()
  const found = mimeMap.get(essence)
  return found === undefined ? Option.none() : Option.some(formats[found])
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
  if (containsUtf16LeInRange(bytes, start, end, "__substg1.0_")) return Option.some(formats.msg)
  return Option.none()
}

const classifyOle2Names = (names: ReadonlyArray<string>): Option.Option<DetectedFormat> => {
  let sawMsg = false
  for (const name of names) {
    if (name === "EncryptedPackage") return Option.some(formats["encrypted-ooxml"])
    if (name === "WordDocument") return Option.some(formats.doc)
    if (name === "Workbook" || name === "Book") return Option.some(formats.xls)
    if (name === "PowerPoint Document") return Option.some(formats.ppt)
    if (Str.startsWith("__substg1.0_")(name) || name === "__properties_version1.0") sawMsg = true
  }
  return sawMsg ? Option.some(formats.msg) : Option.none()
}

const readOle2RootChildren = (
  bytes: Uint8Array
): { readonly names: ReadonlyArray<string>; readonly complete: boolean } | undefined => {
  if (bytes.length < 512) return undefined
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const sectorShift = view.getUint16(0x1e, true)
  if (sectorShift !== 9 && sectorShift !== 12) return undefined
  const sectorSize = 1 << sectorShift
  const firstDirSector = view.getUint32(0x30, true)
  if (firstDirSector >= 0xfffffff0) return undefined

  const sectorOffset = (sec: number): number => (sec + 1) * sectorSize
  const entriesPerFat = sectorSize >>> 2
  const difatEntriesPerSector = entriesPerFat - 1
  const difatSectorOffsets: Array<number> = []
  const seenDifat = new Set<number>()
  let nextDifatSec = view.getUint32(0x44, true)

  const ensureDifatSector = (difatIdx: number): number | undefined => {
    while (difatSectorOffsets.length <= difatIdx) {
      if (nextDifatSec >= 0xfffffff0 || seenDifat.has(nextDifatSec) || difatSectorOffsets.length >= 512) {
        return undefined
      }
      const off = sectorOffset(nextDifatSec)
      if (off + sectorSize > bytes.length) return undefined
      seenDifat.add(nextDifatSec)
      difatSectorOffsets.push(off)
      nextDifatSec = view.getUint32(off + difatEntriesPerSector * 4, true)
    }
    return difatSectorOffsets[difatIdx]
  }

  const readFatNext = (sec: number): number | undefined => {
    const fatIdx = Math.floor(sec / entriesPerFat)
    let fatSec: number
    if (fatIdx < 109) {
      fatSec = view.getUint32(0x4c + fatIdx * 4, true)
    } else {
      const rel = fatIdx - 109
      const difatOff = ensureDifatSector(Math.floor(rel / difatEntriesPerSector))
      if (difatOff === undefined) return undefined
      fatSec = view.getUint32(difatOff + (rel % difatEntriesPerSector) * 4, true)
    }
    if (fatSec >= 0xfffffff0) return undefined
    const off = sectorOffset(fatSec) + (sec % entriesPerFat) * 4
    if (off + 4 > bytes.length) return undefined
    return view.getUint32(off, true)
  }

  const dirOffsets: Array<number> = []
  const seenSectors = new Set<number>()
  let curSec: number | undefined = firstDirSector
  let complete = true
  while (curSec !== undefined && curSec < 0xfffffff0 && !seenSectors.has(curSec)) {
    if (dirOffsets.length >= 64) {
      complete = false
      break
    }
    const off = sectorOffset(curSec)
    if (off + sectorSize > bytes.length) {
      complete = false
      break
    }
    seenSectors.add(curSec)
    dirOffsets.push(off)
    const next = readFatNext(curSec)
    if (next === 0xfffffffe) break
    if (next === undefined) {
      complete = false
      break
    }
    curSec = next
  }
  if (dirOffsets.length === 0) return undefined

  const entriesPerSector = sectorSize >>> 7
  const totalEntries = dirOffsets.length * entriesPerSector
  const entryOffset = (id: number): number | undefined => {
    if (id < 0 || id >= totalEntries) return undefined
    const secIdx = Math.floor(id / entriesPerSector)
    return dirOffsets[secIdx]! + (id % entriesPerSector) * 128
  }

  const rootOff = entryOffset(0)
  if (rootOff === undefined || bytes[rootOff + 66] !== 5) return undefined
  const rootChild = view.getUint32(rootOff + 76, true)
  if (rootChild === 0xffffffff) return { names: [], complete }
  if (rootChild >= totalEntries) return undefined

  const names: Array<string> = []
  const visited = new Set<number>()
  const stack: Array<number> = [rootChild]
  while (stack.length > 0 && visited.size < 4096) {
    const id = stack.pop()!
    if (visited.has(id)) continue
    const off = entryOffset(id)
    if (off === undefined) continue
    visited.add(id)
    const objType = bytes[off + 66]!
    if (objType === 1 || objType === 2) {
      const byteLen = Math.min(view.getUint16(off + 64, true), 64)
      const charCount = byteLen >= 2 ? (byteLen >>> 1) - 1 : 0
      let name = ""
      for (let j = 0; j < charCount; j++) {
        const code = view.getUint16(off + j * 2, true)
        if (code === 0) break
        name += String.fromCharCode(code)
      }
      if (name.length > 0) names.push(name)
    }
    const left = view.getUint32(off + 68, true)
    const right = view.getUint32(off + 72, true)
    if (left !== 0xffffffff) {
      if (left < totalEntries) {
        if (!visited.has(left)) stack.push(left)
      } else {
        complete = false
      }
    }
    if (right !== 0xffffffff) {
      if (right < totalEntries) {
        if (!visited.has(right)) stack.push(right)
      } else {
        complete = false
      }
    }
  }
  return names.length > 0 ? { names, complete } : undefined
}

const classifyOle2 = (bytes: Uint8Array): Option.Option<DetectedFormat> => {
  const root = readOle2RootChildren(bytes)
  if (root !== undefined) {
    const found = classifyOle2Names(root.names)
    if (Option.isSome(found) || root.complete) return found
  }
  // Fallback for truncated or minimal synthetic OLE2 headers without a full CFBF directory tree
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

const maxDetectZipEntries = 10_000
const maxDetectZipDecompressedBytes = 16 * 1024 * 1024
const maxDetectZipRetainedBytes = 256 * 1024
const maxDetectInfoJsonBytes = 65_536
const detectZipSliceSize = 65_536

const isTextPackInfoPath = (path: string): boolean => path === "info.json" || /^[^/]+\/info\.json$/.test(path)
const isTextPackMarkdownPath = (path: string): boolean =>
  path === "text.md" || path === "text.markdown" || /^[^/]+\/text\.(?:md|markdown)$/i.test(path)

const dirOfPath = (path: string): string => {
  const slash = Option.getOrElse(Str.lastIndexOf("/")(path), () => -1)
  return slash < 0 ? "" : Str.slice(0, slash + 1)(path)
}

const isTextPackInfoText = (text: string, hasSiblingMarkdown: boolean): boolean =>
  Str.includes("\"net.daringfireball.markdown\"")(text) ||
  Str.includes("\"org.textbundle.package\"")(text) ||
  (Str.includes("\"version\"")(text) && hasSiblingMarkdown)

const matchOoxmlContentType = (text: string): DetectedFormat | undefined => {
  if (Str.includes("wordprocessingml.document.main+xml")(text)) return formats.docx
  if (Str.includes("wordprocessingml.template.main+xml")(text)) return formats.dotx
  if (Str.includes("word.document.macroEnabled.main+xml")(text)) return formats.docm
  if (Str.includes("spreadsheetml.sheet.main+xml")(text)) return formats.xlsx
  if (Str.includes("spreadsheetml.template.main+xml")(text)) return formats.xltx
  if (Str.includes("excel.sheet.macroEnabled.main+xml")(text)) return formats.xlsm
  if (Str.includes("presentationml.presentation.main+xml")(text)) return formats.pptx
  if (Str.includes("presentationml.template.main+xml")(text)) return formats.potx
  if (Str.includes("powerpoint.presentation.macroEnabled.main+xml")(text)) return formats.pptm
  return undefined
}

const matchOdfOrEpubMime = (mime: string): DetectedFormat | undefined => {
  if (mime === "application/epub+zip") return formats.epub
  if (mime === "application/vnd.oasis.opendocument.text") return formats.odt
  if (mime === "application/vnd.oasis.opendocument.spreadsheet") return formats.ods
  if (mime === "application/vnd.oasis.opendocument.presentation") return formats.odp
  if (mime === "application/vnd.oasis.opendocument.graphics") return formats.odg
  return undefined
}

interface ZipCdEntry {
  readonly name: string
  readonly method: number
  readonly compSize: number
  readonly uncompSize: number
  readonly localOffset: number
}

interface ZipCdScan {
  readonly _tag: "Ok"
  readonly mimetypeEntry: ZipCdEntry | undefined
  readonly contentTypesEntry: ZipCdEntry | undefined
  readonly sawContainerXml: boolean
  readonly textPackMarkdownDirs: ReadonlySet<string>
  readonly infoJsonEntries: ReadonlyArray<ZipCdEntry>
}

const readUint64Safe = (view: DataView, off: number): number =>
  view.getUint32(off + 4, true) * 0x100000000 + view.getUint32(off, true)

const scanZipCentralDirectory = (
  bytes: Uint8Array
): ZipCdScan | { readonly _tag: "LimitExceeded" } | { readonly _tag: "Invalid" } => {
  if (bytes.length < 22) return { _tag: "Invalid" }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const minPos = Math.max(0, bytes.length - 22 - 65_535)
  let eocdPos = -1
  for (let pos = bytes.length - 22; pos >= minPos; pos--) {
    if (view.getUint32(pos, true) === 0x06054b50 && pos + 22 + view.getUint16(pos + 20, true) === bytes.length) {
      eocdPos = pos
      break
    }
  }
  if (eocdPos < 0) return { _tag: "Invalid" }

  let totalEntries = view.getUint16(eocdPos + 10, true)
  let cdSize = view.getUint32(eocdPos + 12, true)
  let cdOffset = view.getUint32(eocdPos + 16, true)

  if (totalEntries === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
    if (eocdPos < 20 || view.getUint32(eocdPos - 20, true) !== 0x07064b50) return { _tag: "Invalid" }
    const z64Off = readUint64Safe(view, eocdPos - 12)
    if (z64Off < 0 || z64Off + 56 > eocdPos - 20 || view.getUint32(z64Off, true) !== 0x06064b50) {
      return { _tag: "Invalid" }
    }
    totalEntries = readUint64Safe(view, z64Off + 32)
    cdSize = readUint64Safe(view, z64Off + 40)
    cdOffset = readUint64Safe(view, z64Off + 48)
  }

  if (cdOffset < 0 || cdSize < 0 || cdOffset + cdSize > eocdPos) return { _tag: "Invalid" }
  if (totalEntries > maxDetectZipEntries) return { _tag: "LimitExceeded" }

  let off = cdOffset
  const cdEnd = cdOffset + cdSize
  let entryCount = 0
  let dirPayloadBytes = 0
  let mimetypeEntry: ZipCdEntry | undefined = undefined
  let contentTypesEntry: ZipCdEntry | undefined = undefined
  let sawContainerXml = false
  const textPackMarkdownDirs = new Set<string>()
  const infoJsonEntries: Array<ZipCdEntry> = []

  while (off < cdEnd) {
    if (off + 46 > cdEnd || view.getUint32(off, true) !== 0x02014b50) return { _tag: "Invalid" }
    entryCount++
    if (entryCount > maxDetectZipEntries) return { _tag: "LimitExceeded" }

    const flags = view.getUint16(off + 8, true)
    const method = view.getUint16(off + 10, true)
    let compSize = view.getUint32(off + 20, true)
    let uncompSize = view.getUint32(off + 24, true)
    const nameLen = view.getUint16(off + 28, true)
    const extraLen = view.getUint16(off + 30, true)
    const commentLen = view.getUint16(off + 32, true)
    let localOffset = view.getUint32(off + 42, true)

    const nameStart = off + 46
    const extraStart = nameStart + nameLen
    const nextOff = extraStart + extraLen + commentLen
    if (nextOff > cdEnd) return { _tag: "Invalid" }

    if (uncompSize === 0xffffffff || compSize === 0xffffffff || localOffset === 0xffffffff) {
      let ex = extraStart
      const exEnd = extraStart + extraLen
      while (ex + 4 <= exEnd) {
        const headerId = view.getUint16(ex, true)
        const dataLen = view.getUint16(ex + 2, true)
        const fieldEnd = ex + 4 + dataLen
        if (fieldEnd > exEnd) break
        if (headerId === 0x0001) {
          let p = ex + 4
          if (uncompSize === 0xffffffff && p + 8 <= fieldEnd) {
            uncompSize = readUint64Safe(view, p)
            p += 8
          }
          if (compSize === 0xffffffff && p + 8 <= fieldEnd) {
            compSize = readUint64Safe(view, p)
            p += 8
          }
          if (localOffset === 0xffffffff && p + 8 <= fieldEnd) {
            localOffset = readUint64Safe(view, p)
          }
          break
        }
        ex = fieldEnd
      }
    }

    const name = utf8Decode(bytes.subarray(nameStart, extraStart))
    if (Str.endsWith("/")(name)) {
      dirPayloadBytes += uncompSize
      if (dirPayloadBytes > maxDetectZipDecompressedBytes) return { _tag: "LimitExceeded" }
    } else if ((flags & 0x01) === 0) {
      const entry: ZipCdEntry = { name, method, compSize, uncompSize, localOffset }
      if (name === "mimetype" && mimetypeEntry === undefined) {
        mimetypeEntry = entry
      } else if (name === "[Content_Types].xml" && contentTypesEntry === undefined) {
        contentTypesEntry = entry
      } else if (name === "META-INF/container.xml") {
        sawContainerXml = true
      } else if (isTextPackMarkdownPath(name)) {
        textPackMarkdownDirs.add(dirOfPath(name))
      } else if (isTextPackInfoPath(name)) {
        infoJsonEntries.push(entry)
      }
    }
    off = nextOff
  }

  return {
    _tag: "Ok",
    mimetypeEntry,
    contentTypesEntry,
    sawContainerXml,
    textPackMarkdownDirs,
    infoJsonEntries
  }
}

const streamZipEntrySlices = (
  bytes: Uint8Array,
  entry: ZipCdEntry,
  budget: { decompressedBytes: number },
  onSlice: (slice: Uint8Array) => boolean
): Effect.Effect<void> =>
  Effect.suspend(() => {
    if (entry.localOffset < 0 || entry.localOffset + 30 > bytes.length) return Effect.void
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
    if (view.getUint32(entry.localOffset, true) !== 0x04034b50) return Effect.void
    const localNameLen = view.getUint16(entry.localOffset + 26, true)
    const localExtraLen = view.getUint16(entry.localOffset + 28, true)
    const dataStart = entry.localOffset + 30 + localNameLen + localExtraLen
    const dataEnd = dataStart + entry.compSize
    if (entry.compSize < 0 || !Num.between({ minimum: 0, maximum: bytes.length })(dataEnd)) return Effect.void
    const compressed = bytes.subarray(dataStart, dataEnd)

    const emitBoundedSlice = (slice: Uint8Array): boolean => {
      const remaining = maxDetectZipDecompressedBytes - budget.decompressedBytes
      if (remaining <= 0) return false
      if (slice.length > remaining) {
        budget.decompressedBytes = maxDetectZipDecompressedBytes
        onSlice(slice.subarray(0, remaining))
        return false
      }
      budget.decompressedBytes += slice.length
      return onSlice(slice)
    }

    if (entry.method === 0) {
      return Effect.sync(() => {
        for (let pos = 0; pos < compressed.length; pos += detectZipSliceSize) {
          const slice = compressed.subarray(pos, Math.min(pos + detectZipSliceSize, compressed.length))
          if (!emitBoundedSlice(slice)) break
        }
      })
    }

    if (entry.method === 8) {
      return Effect.gen(function*() {
        let offset = 0
        const source = new ReadableStream<Uint8Array>({
          pull(controller) {
            if (offset >= compressed.length) {
              controller.close()
              return
            }
            const end = Math.min(offset + 4096, compressed.length)
            controller.enqueue(compressed.subarray(offset, end))
            offset = end
          }
        })
        const ds = new DecompressionStream("deflate-raw")
        const pipePromise = source.pipeTo(ds.writable as WritableStream<Uint8Array>).catch(() => {})
        const reader = ds.readable.getReader()
        const cleanup = Effect.promise(() => reader.cancel().catch(() => {})).pipe(
          Effect.andThen(
            Effect.sync(() => {
              reader.releaseLock()
            })
          ),
          Effect.andThen(Effect.promise(() => pipePromise))
        )

        return yield* Effect.gen(function*() {
          let stopped = false
          while (!stopped) {
            const step = yield* Effect.tryPromise({
              try: () => reader.read(),
              catch: () => undefined
            })
            if (step.done) break
            const value = step.value
            for (let i = 0; i < value.length; i += detectZipSliceSize) {
              const slice = value.subarray(i, Math.min(i + detectZipSliceSize, value.length))
              if (!emitBoundedSlice(slice)) {
                stopped = true
                break
              }
            }
          }
        }).pipe(Effect.ensuring(cleanup))
      }).pipe(Effect.ignore)
    }

    return Effect.void
  })

const readBoundedCdEntry = (
  bytes: Uint8Array,
  entry: ZipCdEntry,
  budget: { decompressedBytes: number; retainedBytes: number },
  entryCap: number
): Effect.Effect<Uint8Array> =>
  Effect.suspend(() => {
    const limit = Num.clamp(maxDetectZipRetainedBytes - budget.retainedBytes, { minimum: 0, maximum: entryCap })
    if (limit <= 0) return Effect.succeed(new Uint8Array(0))
    const chunks: Array<Uint8Array> = []
    let collected = 0
    return streamZipEntrySlices(bytes, entry, budget, (slice) => {
      const remaining = limit - collected
      if (remaining <= 0) return false
      if (slice.length <= remaining) {
        chunks.push(slice)
        collected += slice.length
        budget.retainedBytes += slice.length
      } else {
        chunks.push(slice.subarray(0, remaining))
        collected = limit
        budget.retainedBytes += remaining
        return false
      }
      return collected < limit
    }).pipe(Effect.map(() => Bytes.concat(chunks)))
  })

const scanCdContentTypes = (
  bytes: Uint8Array,
  entry: ZipCdEntry,
  budget: { decompressedBytes: number }
): Effect.Effect<DetectedFormat | undefined> =>
  Effect.suspend(() => {
    let tail = ""
    let matched: DetectedFormat | undefined = undefined
    const decoder = new TextDecoder()
    return streamZipEntrySlices(bytes, entry, budget, (slice) => {
      const part = decoder.decode(slice, { stream: true })
      const combined = `${tail}${part}`
      const hit = matchOoxmlContentType(combined)
      if (hit !== undefined) {
        matched = hit
        return false
      }
      tail = combined.length > 128 ? Str.slice(-128)(combined) : combined
      return true
    }).pipe(
      Effect.map(() => {
        if (matched !== undefined) return matched
        const finalPart = decoder.decode()
        if (finalPart.length > 0) {
          matched = matchOoxmlContentType(`${tail}${finalPart}`)
        }
        return matched
      })
    )
  })

const classifyZipFromCd = (
  bytes: Uint8Array,
  scan: ZipCdScan
): Effect.Effect<Option.Option<DetectedFormat>> =>
  Effect.gen(function*() {
    const budget = { decompressedBytes: 0, retainedBytes: 0 }

    if (scan.mimetypeEntry !== undefined) {
      const data = yield* readBoundedCdEntry(bytes, scan.mimetypeEntry, budget, 256)
      const matched = matchOdfOrEpubMime(Str.trim(utf8Decode(data)))
      if (matched !== undefined) return Option.some(matched)
    }

    if (scan.contentTypesEntry !== undefined) {
      const matched = yield* scanCdContentTypes(bytes, scan.contentTypesEntry, budget)
      if (matched !== undefined) return Option.some(matched)
    }

    if (scan.sawContainerXml) return Option.some(formats.epub)

    for (const infoEntry of scan.infoJsonEntries) {
      if (
        budget.retainedBytes >= maxDetectZipRetainedBytes || budget.decompressedBytes > maxDetectZipDecompressedBytes
      ) {
        break
      }
      const data = yield* readBoundedCdEntry(bytes, infoEntry, budget, maxDetectInfoJsonBytes)
      if (data.length === 0) continue
      const text = utf8Decode(data)
      if (isTextPackInfoText(text, scan.textPackMarkdownDirs.has(dirOfPath(infoEntry.name)))) {
        return Option.some(formats.textpack)
      }
    }

    return Option.none()
  })

class DetectStop {
  readonly _tag = "DetectStop"
}

const classifyZipStreaming = (bytes: Uint8Array): Effect.Effect<Option.Option<DetectedFormat>> =>
  Effect.suspend(() => {
    let entryCount = 0
    let decompressedBytes = 0
    let retainedBytes = 0
    let found: DetectedFormat | undefined = undefined
    let sawContainerXml = false
    const textPackMarkdownDirs = new Set<string>()
    const pendingInfoByDir = new Set<string>()

    const chargeDecompressed = (n: number): Effect.Effect<void, DetectStop> => {
      decompressedBytes += n
      return decompressedBytes > maxDetectZipDecompressedBytes ? Effect.fail(new DetectStop()) : Effect.void
    }

    const drainEntry = (
      body: Stream.Stream<Uint8Array, Zip.ZipError>
    ): Effect.Effect<void, Zip.ZipError | DetectStop> =>
      body.pipe(Stream.runForEach((chunk) => chargeDecompressed(chunk.length)))

    const readSmallEntry = (
      body: Stream.Stream<Uint8Array, Zip.ZipError>,
      entryCap: number
    ): Effect.Effect<Uint8Array, Zip.ZipError | DetectStop> =>
      Effect.suspend(() => {
        const chunks: Array<Uint8Array> = []
        let collected = 0
        const limit = Num.clamp(maxDetectZipRetainedBytes - retainedBytes, { minimum: 0, maximum: entryCap })
        return body.pipe(
          Stream.runForEach((chunk) =>
            Effect.flatMap(chargeDecompressed(chunk.length), () =>
              Effect.sync(() => {
                if (collected >= limit) return
                const remaining = limit - collected
                if (chunk.length <= remaining) {
                  chunks.push(chunk)
                  collected += chunk.length
                  retainedBytes += chunk.length
                } else {
                  chunks.push(chunk.subarray(0, remaining))
                  collected = limit
                  retainedBytes += remaining
                }
              }))
          ),
          Effect.map(() => Bytes.concat(chunks))
        )
      })

    const scanContentTypes = (
      body: Stream.Stream<Uint8Array, Zip.ZipError>
    ): Effect.Effect<void, Zip.ZipError | DetectStop> =>
      Effect.suspend(() => {
        let tail = ""
        const decoder = new TextDecoder()
        return body.pipe(
          Stream.runForEach((chunk) =>
            Effect.suspend((): Effect.Effect<void, DetectStop> => {
              for (let pos = 0; pos < chunk.length; pos += detectZipSliceSize) {
                const rawSlice = chunk.subarray(pos, Math.min(pos + detectZipSliceSize, chunk.length))
                const remaining = maxDetectZipDecompressedBytes - decompressedBytes
                if (remaining <= 0) return Effect.fail(new DetectStop())
                const hitCap = rawSlice.length > remaining
                const slice = hitCap ? rawSlice.subarray(0, remaining) : rawSlice
                decompressedBytes += slice.length
                const part = decoder.decode(slice, { stream: true })
                const combined = `${tail}${part}`
                const matched = matchOoxmlContentType(combined)
                if (matched !== undefined) {
                  found = matched
                  return Effect.fail(new DetectStop())
                }
                if (hitCap) return Effect.fail(new DetectStop())
                tail = combined.length > 128 ? Str.slice(-128)(combined) : combined
              }
              return Effect.void
            })
          ),
          Effect.flatMap(() => {
            const finalPart = decoder.decode()
            if (finalPart.length > 0) {
              const matched = matchOoxmlContentType(`${tail}${finalPart}`)
              if (matched !== undefined) {
                found = matched
                return Effect.fail(new DetectStop())
              }
            }
            return Effect.void
          })
        )
      })

    return Stream.make(bytes).pipe(
      Stream.pipeThroughChannel(Zip.decode()),
      Stream.runForEach((entry): Effect.Effect<void, Zip.ZipError | DetectStop> => {
        entryCount++
        if (entryCount > maxDetectZipEntries) return Effect.fail(new DetectStop())
        if (entry.header.type !== "File") return drainEntry(entry.body)
        const p = entry.header.path
        if (p === "mimetype") {
          return readSmallEntry(entry.body, 256).pipe(
            Effect.flatMap((data) => {
              const matched = matchOdfOrEpubMime(Str.trim(utf8Decode(data)))
              if (matched !== undefined) {
                found = matched
                return Effect.fail(new DetectStop())
              }
              return Effect.void
            })
          )
        }
        if (p === "[Content_Types].xml") {
          return scanContentTypes(entry.body)
        }
        if (p === "META-INF/container.xml") {
          sawContainerXml = true
          return drainEntry(entry.body)
        }
        if (isTextPackMarkdownPath(p)) {
          textPackMarkdownDirs.add(dirOfPath(p))
          return drainEntry(entry.body)
        }
        if (isTextPackInfoPath(p) && retainedBytes < maxDetectZipRetainedBytes) {
          return readSmallEntry(entry.body, maxDetectInfoJsonBytes).pipe(
            Effect.flatMap((data) => {
              const text = utf8Decode(data)
              const dir = dirOfPath(p)
              if (
                Str.includes("\"net.daringfireball.markdown\"")(text) ||
                Str.includes("\"org.textbundle.package\"")(text)
              ) {
                found = formats.textpack
                return Effect.fail(new DetectStop())
              }
              if (Str.includes("\"version\"")(text)) {
                pendingInfoByDir.add(dir)
              }
              return Effect.void
            })
          )
        }
        return drainEntry(entry.body)
      }),
      Effect.catchIf(
        (err): err is DetectStop => err instanceof DetectStop,
        () => Effect.void
      ),
      Effect.map((): Option.Option<DetectedFormat> => {
        if (found !== undefined) return Option.some(found)
        if (sawContainerXml) return Option.some(formats.epub)
        for (const dir of pendingInfoByDir) {
          if (textPackMarkdownDirs.has(dir)) return Option.some(formats.textpack)
        }
        return Option.none()
      }),
      Effect.orElseSucceed(() => Option.none<DetectedFormat>())
    )
  })

const classifyZip = (bytes: Uint8Array): Effect.Effect<Option.Option<DetectedFormat>> => {
  const cdScan = scanZipCentralDirectory(bytes)
  if (cdScan._tag === "LimitExceeded") return Effect.succeedNone
  if (cdScan._tag === "Ok") return classifyZipFromCd(bytes, cdScan)
  return classifyZipStreaming(bytes)
}

const stripXmlProlog = (text: string): string => {
  let rest = Str.trimStart(text)
  while (true) {
    if (Str.startsWith("<?")(rest)) {
      const end = Option.getOrElse(Str.indexOf("?>")(rest), () => -1)
      if (end < 0) break
      rest = Str.trimStart(Str.slice(end + 2)(rest))
      continue
    }
    if (Str.startsWith("<!--")(rest)) {
      const end = Option.getOrElse(Str.indexOf("-->")(rest), () => -1)
      if (end < 0) break
      rest = Str.trimStart(Str.slice(end + 3)(rest))
      continue
    }
    if (/^<!doctype\b/i.test(rest)) {
      if (/^<!doctype\s+html\b/i.test(rest)) return rest
      const end = Option.getOrElse(Str.indexOf(">")(rest), () => -1)
      if (end < 0) break
      rest = Str.trimStart(Str.slice(end + 1)(rest))
      continue
    }
    break
  }
  return rest
}

const zipFormats = new Set<FormatId>([
  "docx",
  "dotx",
  "docm",
  "xlsx",
  "xltx",
  "xlsm",
  "pptx",
  "potx",
  "pptm",
  "epub",
  "odt",
  "ods",
  "odp",
  "odg",
  "textpack"
])

const ole2Formats = new Set<FormatId>(["doc", "xls", "ppt", "msg", "encrypted-ooxml"])

const textFormats = new Set<FormatId>([
  "html",
  "markdown",
  "asciidoc",
  "org",
  "rst",
  "latex",
  "typst",
  "fb2",
  "rss",
  "atom",
  "opml",
  "vtt",
  "srt",
  "ics",
  "vcf",
  "mbox",
  "eml",
  "rtf"
])

const hasBinaryNulByte = (bytes: Uint8Array): boolean => {
  const limit = Math.min(bytes.length, 4096)
  if (hasUtf16Bom(bytes)) {
    for (let i = 2; i + 1 < limit; i += 2) {
      if (bytes[i] === 0 && bytes[i + 1] === 0) return true
    }
    return false
  }
  for (let i = 0; i < limit; i++) {
    if (bytes[i] === 0) return true
  }
  return false
}

const rfc5322HeaderRe = /^[\x21-\x39\x3B-\x7E]+:[ \t]*/
const rfc5322PartialNameRe = /^[\x21-\x39\x3B-\x7E]*$/

const classifyText = (bytes: Uint8Array, textHint?: DetectedFormat): Option.Option<DetectedFormat> => {
  const sampleLen = hasUtf16Bom(bytes) ? Math.min(bytes.length, 4096) & ~1 : Math.min(bytes.length, 4096)
  const noBom = decodeText(bytes.subarray(0, sampleLen))
  const trimmed = Str.trimStart(noBom)
  if (Str.startsWith("{\\rtf")(trimmed)) return Option.some(formats.rtf)
  if (/^BEGIN:VCALENDAR(?:\r|\n|$)/i.test(trimmed)) return Option.some(formats.ics)
  if (/^BEGIN:VCARD(?:\r|\n|$)/i.test(trimmed)) return Option.some(formats.vcf)
  if (/^WEBVTT(?:[ \t\r\n]|$)/.test(trimmed)) return Option.some(formats.vtt)
  if (/^\d+\r?\n\d{2}:\d{2}:\d{2},\d{3}[ \t]+-->[ \t]+\d{2}:\d{2}:\d{2},\d{3}/.test(trimmed)) {
    return Option.some(formats.srt)
  }
  if (/^\\documentclass(?:\[[^\]]*\])?\{/.test(trimmed)) return Option.some(formats.latex)
  if (/^#\+(?:TITLE|SUBTITLE|AUTHOR|DATE|OPTIONS):/i.test(trimmed)) return Option.some(formats.org)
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
  if (Str.startsWith("<")(trimmed)) {
    const root = stripXmlProlog(trimmed)
    if (/^<!doctype\s+html\b/i.test(root) || /^<html(?:\s|>)/i.test(root)) return Option.some(formats.html)
    if (/^<FictionBook(?:\s|>)/.test(root)) return Option.some(formats.fb2)
    if (/^<rss(?:\s|>)/i.test(root) || (/^<rdf:RDF(?:\s|>)/i.test(root) && Str.includes("purl.org/rss")(root))) {
      return Option.some(formats.rss)
    }
    if (/^<feed(?:\s|>)/i.test(root) && Str.includes("http://www.w3.org/2005/Atom")(root)) {
      return Option.some(formats.atom)
    }
    if (/^<opml(?:\s|>)/i.test(root)) return Option.some(formats.opml)
  }
  // Strict RFC 5322 header block check: line 0 (without stripping leading blank lines) must be a header,
  // every line before the first blank line must be a valid ftext header or folded continuation, and at
  // least 2 known email headers must appear. Drop a potentially truncated trailing line when the 4 KiB
  // sample cuts before the header/body blank line.
  const blankSep = /\r?\n\r?\n/.exec(noBom)
  const head = blankSep === null ? noBom : Str.slice(0, blankSep.index)(noBom)
  const rawHeaderLines = Str.split(/\r?\n/)(head)
  const lastLine = rawHeaderLines[rawHeaderLines.length - 1]
  const dropTrailingLine = blankSep === null &&
    rawHeaderLines.length > 0 &&
    (lastLine === "" ||
      (bytes.length > sampleLen &&
        lastLine !== undefined &&
        !rfc5322HeaderRe.test(lastLine) &&
        !Str.startsWith(" ")(lastLine) &&
        !Str.startsWith("\t")(lastLine) &&
        rfc5322PartialNameRe.test(Str.endsWith("\r")(lastLine) ? Str.slice(0, -1)(lastLine) : lastLine)))
  const headerLines = dropTrailingLine ? Arr.dropRight(rawHeaderLines, 1) : rawHeaderLines
  if (headerLines.length >= 2 && rfc5322HeaderRe.test(headerLines[0]!)) {
    let allValidHeaders = true
    let knownEmailHeaders = 0
    let hasStrongEmailHeader = false
    for (let i = 0; i < headerLines.length; i++) {
      const line = headerLines[i]!
      if (i > 0 && (Str.startsWith(" ")(line) || Str.startsWith("\t")(line))) continue
      if (!rfc5322HeaderRe.test(line)) {
        allValidHeaders = false
        break
      }
      if (/^(?:From|To|Subject|Date|Message-ID|MIME-Version|Return-Path|Delivered-To|Received):/i.test(line)) {
        knownEmailHeaders++
        if (
          /^(?:Message-ID|MIME-Version|Return-Path|Delivered-To|Received):/i.test(line) ||
          (/^(?:From|To):/i.test(line) && Str.includes("@")(line))
        ) {
          hasStrongEmailHeader = true
        }
      }
    }
    if (allValidHeaders && knownEmailHeaders >= 2) {
      if (hasStrongEmailHeader || textHint === undefined || textHint.format === "eml") {
        return Option.some(formats.eml)
      }
    }
  }
  return Option.none()
}

const compatibleHint = (
  options: DetectOptions | undefined,
  allowed?: ReadonlySet<FormatId>
): Option.Option<DetectedFormat> => {
  if (options === undefined) return Option.none()
  if (options.mimeType !== undefined) {
    const byMime = fromMimeType(options.mimeType)
    if (Option.isSome(byMime) && (allowed === undefined || allowed.has(byMime.value.format))) {
      return byMime
    }
  }
  if (options.filename !== undefined) {
    const byExt = fromExtension(options.filename)
    if (Option.isSome(byExt) && (allowed === undefined || allowed.has(byExt.value.format))) {
      return byExt
    }
  }
  return Option.none()
}

/**
 * Inspects raw bytes and returns the detected `effect-office` format, or
 * `Option.none()` when unrecognized.
 *
 * **Details**
 *
 * Binary magic bytes, ZIP manifests, OLE2 directory streams, and unambiguous
 * text/XML headers always take precedence over `options`. When raw bytes alone
 * are ambiguous (such as Markdown, AsciiDoc, reStructuredText, or Typst), the
 * optional `mimeType` and `filename` hints are consulted only when they are
 * compatible with the byte family (ZIP, OLE2, or plain text).
 *
 * @stability experimental
 * @category detection
 * @since 0.1.0
 */
export const detect = (
  bytes: Uint8Array,
  options?: DetectOptions
): Effect.Effect<Option.Option<DetectedFormat>> => {
  if (bytes.length === 0) return Effect.succeed(compatibleHint(options))
  if (isPdf(bytes)) return Effect.succeedSome(formats.pdf)
  if (isOle2(bytes)) {
    const ole = classifyOle2(bytes)
    return Effect.succeed(Option.isSome(ole) ? ole : compatibleHint(options, ole2Formats))
  }
  if (isZip(bytes)) {
    return classifyZip(bytes).pipe(
      Effect.map((found) => Option.isSome(found) ? found : compatibleHint(options, zipFormats))
    )
  }
  if (hasBinaryNulByte(bytes)) return Effect.succeedNone
  const textHint = compatibleHint(options, textFormats)
  const text = classifyText(bytes, Option.getOrUndefined(textHint))
  return Effect.succeed(Option.isSome(text) ? text : textHint)
}
