import {
  Convert,
  Detect,
  Document,
  Docx,
  Eml,
  Epub,
  Ical,
  Markdown,
  Mbox,
  Odp,
  Ods,
  Odt,
  type OfficeError,
  Pdf,
  Pptx,
  Vcard,
  Xlsx
} from "@jpowersdev/effect-office"
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import * as Option from "effect/Option"
import * as Record from "effect/Record"
import * as Schema from "effect/Schema"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import { type CliOpError, failOp } from "./errors.ts"

export interface InspectOptions {
  readonly filename?: string | undefined
  readonly password?: string | undefined
}

export interface InspectionSummary {
  readonly format: Detect.FormatId
  readonly mimeType: string
  readonly extension: string
  readonly bytes: number
  readonly details: Readonly<Record<string, unknown>>
}

const decodeUtf8 = (bytes: Uint8Array): string => new TextDecoder("utf-8").decode(bytes)

const trySync = <A>(thunk: () => A): Effect.Effect<A, CliOpError> =>
  Effect.try({
    try: thunk,
    catch: (cause) => failOp(cause instanceof Error ? cause.message : String(cause))
  })

export const inspectBytes = (
  bytes: Uint8Array,
  options?: InspectOptions
): Effect.Effect<InspectionSummary, CliOpError | OfficeError.OfficeError> =>
  Effect.gen(function*() {
    const detectedOpt = yield* Detect.detect(bytes, { filename: options?.filename })
    if (Option.isNone(detectedOpt)) {
      return yield* failOp(
        `Could not detect file format${options?.filename === undefined ? "" : ` for "${options.filename}"`}`
      )
    }
    const detected = detectedOpt.value
    const base = {
      format: detected.format,
      mimeType: detected.mimeType,
      extension: detected.extension,
      bytes: bytes.byteLength
    }

    switch (detected.format) {
      case "docx":
      case "dotx":
      case "docm": {
        const doc = yield* Docx.decode(bytes)
        const details = yield* trySync(() => {
          const ir = Convert.docxToDocument(doc)
          const nodes = Docx.nodes(doc)
          return {
            metadata: Docx.metadata(doc),
            nodes: nodes.length,
            headings: Document.headings(ir),
            tables: Arr.filter(nodes, (n) => n.kind === "Table").length,
            comments: Docx.comments(doc).length,
            footnotes: Docx.footnotes(doc).length,
            trackedChanges: Docx.trackedChanges(doc).length
          }
        })
        return { ...base, details }
      }
      case "xlsx":
      case "xltx":
      case "xlsm": {
        const wb = yield* Xlsx.decode(bytes)
        const details = yield* trySync(() => {
          const sheets = wb.pipe(
            Xlsx.sheetNames,
            Arr.map((name) => {
              const rows = Xlsx.rows(wb, name)
              const colCount = Arr.reduce(rows, 0, (max, r) => Math.max(max, r.length))
              const headers = rows[0] === undefined
                ? []
                : Arr.map(rows[0], (v) =>
                  v === null || v === undefined
                    ? ""
                    : typeof v === "object" && "code" in v
                    ? v.code
                    : DateTime.isDateTime(v)
                    ? DateTime.formatIso(v)
                    : String(v))
              return {
                name,
                rows: rows.length,
                columns: colCount,
                headers,
                mergedCells: Xlsx.mergedCells(wb, name).length,
                comments: Xlsx.comments(wb, name).length,
                hyperlinks: Xlsx.hyperlinks(wb, name).length
              }
            })
          )
          return { metadata: Xlsx.metadata(wb), sheets }
        })
        return { ...base, details }
      }
      case "pptx":
      case "potx":
      case "pptm": {
        const deck = yield* Pptx.decode(bytes)
        const details = yield* trySync(() => {
          const slideNodes = Pptx.nodes(deck)
          return {
            metadata: Pptx.metadata(deck),
            slides: Arr.map(slideNodes, (node, index) => ({
              index: index + 1,
              layout: node.layout,
              title: node.title,
              placeholders: Pptx.placeholders(deck, node),
              hasNotes: Pptx.notes(deck, node) !== undefined,
              animations: Pptx.animations(deck, node).length
            })),
            layouts: Pptx.layoutInfo(deck)
          }
        })
        return { ...base, details }
      }
      case "pdf": {
        const doc = yield* Pdf.decode(
          bytes,
          options?.password === undefined ? undefined : { password: options.password }
        )
        const images = yield* Pdf.extractImages(doc)
        const details = yield* trySync(() => ({
          metadata: Pdf.metadata(doc),
          pages: Pdf.pages(doc).length,
          formFields: Pdf.formFields(doc),
          outline: Pdf.outline(doc),
          images: images.length
        }))
        return { ...base, details }
      }
      case "odt": {
        const doc = yield* Odt.decode(bytes)
        const details = yield* trySync(() => {
          const ir = Convert.odtToDocument(doc)
          return {
            metadata: Odt.metadata(doc),
            nodes: Odt.nodes(doc).length,
            headings: Document.headings(ir),
            footnotes: Odt.footnotes(doc).length
          }
        })
        return { ...base, details }
      }
      case "ods": {
        const wb = yield* Ods.decode(bytes)
        const details = yield* trySync(() => {
          const sheets = wb.pipe(
            Ods.sheetNames,
            Arr.map((name) => {
              const rows = Ods.rows(wb, name)
              const colCount = Arr.reduce(rows, 0, (max, r) => Math.max(max, r.length))
              return { name, rows: rows.length, columns: colCount }
            })
          )
          return {
            metadata: Ods.metadata(wb),
            sheets,
            namedRanges: Ods.namedRanges(wb)
          }
        })
        return { ...base, details }
      }
      case "odp": {
        const deck = yield* Odp.decode(bytes)
        const details = yield* trySync(() => {
          const slideNodes = Odp.nodes(deck)
          return {
            metadata: Odp.metadata(deck),
            slides: Arr.map(slideNodes, (node, index) => ({
              index: index + 1,
              title: node.title,
              hasNotes: Odp.notes(deck, node) !== undefined
            }))
          }
        })
        return { ...base, details }
      }
      case "epub": {
        const book = yield* Epub.decode(bytes)
        const details = yield* trySync(() => {
          const ir = Convert.epubToDocument(book)
          return {
            metadata: Epub.metadata(book),
            chapters: book.chapters.length,
            hasCover: Epub.cover(book) !== undefined,
            headings: Document.headings(ir)
          }
        })
        return { ...base, details }
      }
      case "markdown": {
        const details = yield* trySync(() => {
          const doc = Markdown.decodeString(decodeUtf8(bytes))
          const ir = Convert.markdownToDocument(doc)
          return {
            blocks: doc.blocks.length,
            hasFrontmatter: doc.frontmatter !== undefined,
            headings: Document.headings(ir),
            links: Document.links(ir).length
          }
        })
        return { ...base, details }
      }
      case "html": {
        const details = yield* trySync(() => {
          const ir = Convert.htmlToDocument(decodeUtf8(bytes))
          return {
            blocks: ir.blocks.length,
            headings: Document.headings(ir),
            links: Document.links(ir).length,
            images: Document.images(ir).length
          }
        })
        return { ...base, details }
      }
      case "eml": {
        const email = yield* Eml.decode(bytes)
        return {
          ...base,
          details: {
            from: Eml.from(email),
            to: Eml.to(email),
            subject: Eml.subject(email),
            date: Eml.date(email)?.toString(),
            hasText: Eml.text(email) !== undefined,
            hasHtml: Eml.html(email) !== undefined,
            attachments: email.pipe(
              Eml.attachments,
              Arr.map((a) => ({
                filename: a.filename,
                contentType: a.contentType,
                bytes: a.bytes.byteLength
              }))
            ),
            isSigned: Eml.isSigned(email),
            isEncrypted: Eml.isEncrypted(email)
          }
        }
      }
      case "mbox": {
        const entries = yield* Mbox.decode(bytes).pipe(Stream.runCollect)
        return {
          ...base,
          details: {
            messages: entries.length,
            subjects: Arr.map(Arr.take(entries, 20), (e) => Eml.subject(e.email) ?? "(no subject)")
          }
        }
      }
      case "ics": {
        const cal = yield* Ical.decode(bytes)
        return {
          ...base,
          details: {
            events: Ical.events(cal).length,
            todos: Ical.todos(cal).length,
            journals: Ical.journals(cal).length
          }
        }
      }
      case "vcf": {
        const book = yield* Vcard.decode(bytes)
        const contacts = Vcard.contacts(book)
        return {
          ...base,
          details: {
            contacts: contacts.length,
            names: Arr.map(Arr.take(contacts, 20), (c) => c.fullName)
          }
        }
      }
      default:
        return {
          ...base,
          details: { detectOnly: true }
        }
    }
  })

/** Replaces binary `Uint8Array` buffers (such as embedded images) with compact metadata for JSON output. */
export const sanitizeForJson = (value: unknown): unknown => {
  if (value instanceof Uint8Array) {
    return { _type: "Uint8Array", bytes: value.byteLength }
  }
  if (Arr.isArray(value)) {
    return Arr.map(value, sanitizeForJson)
  }
  if (value !== null && typeof value === "object") {
    if (DateTime.isDateTime(value)) {
      return DateTime.formatIso(value)
    }
    const out: Record<string, unknown> = {}
    for (const [k, v] of Record.toEntries(value as Readonly<Record<string, unknown>>)) {
      if (v === undefined || typeof v === "function") continue
      out[k] = sanitizeForJson(v)
    }
    return out
  }
  return value
}

const encodeCompactJsonOption = Schema.encodeOption(Schema.fromJsonString(Schema.Unknown))
const encodePrettyJsonOption = Schema.encodeOption(Schema.fromJsonString(Schema.Unknown, { space: 2 }))
const encodeCompactJson = (value: unknown): string =>
  Option.getOrElse(encodeCompactJsonOption(sanitizeForJson(value)), () => "null")
const encodePrettyJson = (value: unknown): string =>
  Option.getOrElse(encodePrettyJsonOption(sanitizeForJson(value)), () => "null")

export const formatInspection = (summary: InspectionSummary): string => {
  const lines: Array<string> = [
    `Format: ${summary.format} (${summary.mimeType}, ${summary.extension})`,
    `Size: ${summary.bytes} bytes`
  ]
  for (const [k, v] of Record.toEntries(summary.details)) {
    if (v === undefined) continue
    if (typeof v === "string" || typeof v === "number" || typeof v === "boolean") {
      lines.push(`${k}: ${String(v)}`)
    } else if (Arr.isArray(v)) {
      lines.push(`${k}: ${v.length} item${v.length === 1 ? "" : "s"}`)
      for (const item of Arr.take(v as ReadonlyArray<unknown>, 15)) {
        if (typeof item === "string" || typeof item === "number") {
          lines.push(`  - ${String(item)}`)
        } else if (item !== null && typeof item === "object") {
          const rec = item as Readonly<Record<string, unknown>>
          if ("slots" in rec && Arr.isArray(rec.slots)) {
            const slotSummary = Arr.join(", ")(
              Arr.map(
                rec.slots as ReadonlyArray<Pptx.PlaceholderInfo>,
                (s) => `${s.name || s.type}[${s.type}${s.idx === undefined ? "" : `#${s.idx}`}]`
              )
            )
            lines.push(`  - ${String(rec.name)}: ${slotSummary || "(no placeholders)"}`)
          } else {
            lines.push(`  - ${encodeCompactJson(item)}`)
          }
        }
      }
      if (v.length > 15) lines.push(`  ... (${v.length - 15} more)`)
    } else if (v !== null && typeof v === "object") {
      const entries = Arr.filter(
        Record.toEntries(v as Readonly<Record<string, unknown>>),
        ([, val]) => val !== undefined
      )
      if (entries.length > 0) {
        lines.push(`${k}: ${Arr.join(", ")(Arr.map(entries, ([ek, ev]) => `${ek}=${encodeCompactJson(ev)}`))}`)
      }
    }
  }
  return Arr.join("\n")(lines)
}

export const formatJson = (value: unknown): string => `${encodePrettyJson(value)}\n`

export const formatDetect = (found: Detect.DetectedFormat, json: boolean): string =>
  json
    ? formatJson(found)
    : `${found.format}\t${found.mimeType}\t${found.extension}\n`

export const stripSingleTrailingNewline = (text: string): string => Str.replace(/\r?\n$/, "")(text)
