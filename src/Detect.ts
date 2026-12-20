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
import { utf8Decode } from "./internal/text.ts"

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

const maxDetectZipEntries = 10_000
const maxDetectZipDecompressedBytes = 16 * 1024 * 1024
const maxDetectZipRetainedBytes = 256 * 1024
const maxDetectInfoJsonBytes = 65_536

const isTextPackInfoPath = (path: string): boolean => path === "info.json" || /^[^/]+\/info\.json$/.test(path)
const isTextPackMarkdownPath = (path: string): boolean =>
  path === "text.md" || path === "text.markdown" || /^[^/]+\/text\.(?:md|markdown)$/i.test(path)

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

class DetectStop {
  readonly _tag = "DetectStop"
}

const classifyZip = (bytes: Uint8Array): Effect.Effect<Option.Option<DetectedFormat>> =>
  Effect.suspend(() => {
    let entryCount = 0
    let decompressedBytes = 0
    let retainedBytes = 0
    let found: DetectedFormat | undefined = undefined
    let sawContainerXml = false
    let sawTextPackMarkdown = false
    let firstInfoJson: Uint8Array | undefined = undefined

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
            Effect.flatMap(chargeDecompressed(chunk.length), () => {
              const part = decoder.decode(chunk, { stream: true })
              const combined = `${tail}${part}`
              const matched = matchOoxmlContentType(combined)
              if (matched !== undefined) {
                found = matched
                return Effect.fail(new DetectStop())
              }
              tail = combined.length > 128 ? Str.slice(-128)(combined) : combined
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
      Stream.filter((entry) => entry.header.type === "File"),
      Stream.runForEach((entry): Effect.Effect<void, Zip.ZipError | DetectStop> => {
        entryCount++
        if (entryCount > maxDetectZipEntries) return Effect.fail(new DetectStop())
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
          sawTextPackMarkdown = true
          return drainEntry(entry.body)
        }
        if (isTextPackInfoPath(p) && firstInfoJson === undefined) {
          return readSmallEntry(entry.body, maxDetectInfoJsonBytes).pipe(
            Effect.tap((data) =>
              Effect.sync(() => {
                firstInfoJson = data
              })
            ),
            Effect.asVoid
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
        if (firstInfoJson !== undefined) {
          const text = utf8Decode(firstInfoJson)
          if (
            Str.includes("\"net.daringfireball.markdown\"")(text) ||
            Str.includes("\"org.textbundle.package\"")(text) ||
            (Str.includes("\"version\"")(text) && sawTextPackMarkdown)
          ) {
            return Option.some(formats.textpack)
          }
        }
        return Option.none()
      }),
      Effect.orElseSucceed(() => Option.none<DetectedFormat>())
    )
  })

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
  for (let i = 0; i < limit; i++) {
    if (bytes[i] === 0) return true
  }
  return false
}

const classifyText = (bytes: Uint8Array, textHint?: DetectedFormat): Option.Option<DetectedFormat> => {
  const sample = utf8Decode(bytes.subarray(0, Math.min(bytes.length, 4096)))
  const noBom = Str.startsWith("\uFEFF")(sample) ? Str.slice(1)(sample) : sample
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
  // Strict RFC 5322 header block check: line 0 must be a header, every line before the first blank
  // line must be a header or folded continuation, and at least 2 known email headers must appear.
  const head = Str.split(/\r?\n\r?\n/)(trimmed)[0] ?? ""
  const headerLines = Str.split(/\r?\n/)(head)
  if (headerLines.length >= 2 && /^[A-Za-z0-9-]+:[ \t]*/.test(headerLines[0]!)) {
    let allValidHeaders = true
    let knownEmailHeaders = 0
    let hasStrongEmailHeader = false
    for (let i = 0; i < headerLines.length; i++) {
      const line = headerLines[i]!
      if (i > 0 && (Str.startsWith(" ")(line) || Str.startsWith("\t")(line))) continue
      if (!/^[A-Za-z0-9-]+:[ \t]*/.test(line)) {
        allValidHeaders = false
        break
      }
      if (/^(?:From|To|Subject|Date|Message-ID|MIME-Version|Return-Path|Delivered-To|Received):/i.test(line)) {
        knownEmailHeaders++
        if (/^(?:From|To|Message-ID|MIME-Version|Return-Path|Delivered-To|Received):/i.test(line)) {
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

const hintFromOptions = (options?: DetectOptions): Option.Option<DetectedFormat> => {
  if (options === undefined) return Option.none()
  if (options.mimeType !== undefined) {
    const byMime = fromMimeType(options.mimeType)
    if (Option.isSome(byMime)) return byMime
  }
  if (options.filename !== undefined) {
    return fromExtension(options.filename)
  }
  return Option.none()
}

const filterHint = (
  hint: Option.Option<DetectedFormat>,
  allowed: ReadonlySet<FormatId>
): Option.Option<DetectedFormat> => Option.filter(hint, (f) => allowed.has(f.format))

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
  const hint = hintFromOptions(options)
  if (bytes.length === 0) return Effect.succeed(hint)
  if (isPdf(bytes)) return Effect.succeedSome(formats.pdf)
  if (isOle2(bytes)) {
    const ole = classifyOle2(bytes)
    return Effect.succeed(Option.isSome(ole) ? ole : filterHint(hint, ole2Formats))
  }
  if (isZip(bytes)) {
    return classifyZip(bytes).pipe(
      Effect.map((found) => Option.isSome(found) ? found : filterHint(hint, zipFormats))
    )
  }
  if (hasBinaryNulByte(bytes)) return Effect.succeedNone
  const textHint = Option.getOrUndefined(filterHint(hint, textFormats))
  const text = classifyText(bytes, textHint)
  return Effect.succeed(Option.isSome(text) ? text : filterHint(hint, textFormats))
}
