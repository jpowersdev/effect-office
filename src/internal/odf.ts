import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import * as Zip from "effect/encoding/Zip"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import { InvalidArchive, MissingPart, OfficeError, Unsupported } from "../OfficeError.ts"
import { child, el, elements, mapChildren, ownText, parse, print, withChildren } from "./xml.ts"

export const odfNamespaces: Readonly<Record<string, string>> = {
  "xmlns:office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
  "xmlns:text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
  "xmlns:table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
  "xmlns:draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
  "xmlns:presentation": "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0",
  "xmlns:style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
  "xmlns:fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
  "xmlns:svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
  "xmlns:xlink": "http://www.w3.org/1999/xlink",
  "office:version": "1.2"
}

export interface OdfPart {
  readonly bytes?: Uint8Array | undefined
  readonly xml?: Xml.Element | undefined
  readonly source?: Xml.Element | undefined
}

export interface OdfPackage {
  readonly mimeType: string
  readonly parts: ReadonlyMap<string, OdfPart>
}

const utf8Encode = new TextEncoder()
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

const invalidArchive = (cause: Zip.ZipError): OfficeError =>
  OfficeError.make({ reason: InvalidArchive.make({ message: cause.message, cause }) })

export const makeOdfPackage = (
  mimeType: string,
  bodyTag: "office:text" | "office:spreadsheet" | "office:presentation"
): OdfPackage => {
  const contentXml = el("office:document-content", odfNamespaces, [
    el("office:automatic-styles"),
    el("office:body", {}, [el(bodyTag)])
  ])
  const stylesXml = el("office:document-styles", odfNamespaces, [el("office:styles")])
  const manifestXml = el(
    "manifest:manifest",
    {
      "xmlns:manifest": "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
      "manifest:version": "1.2"
    },
    [
      el("manifest:file-entry", { "manifest:full-path": "/", "manifest:media-type": mimeType }),
      el("manifest:file-entry", { "manifest:full-path": "content.xml", "manifest:media-type": "text/xml" }),
      el("manifest:file-entry", { "manifest:full-path": "styles.xml", "manifest:media-type": "text/xml" })
    ]
  )
  return {
    mimeType,
    parts: new Map<string, OdfPart>([
      ["mimetype", { bytes: utf8Encode.encode(mimeType) }],
      ["content.xml", { xml: contentXml }],
      ["styles.xml", { xml: stylesXml }],
      ["META-INF/manifest.xml", { xml: manifestXml }]
    ])
  }
}

export const getContentXml = (pkg: OdfPackage): Xml.Element => pkg.parts.get("content.xml")!.xml!

export const setContentXml = (pkg: OdfPackage, xml: Xml.Element): OdfPackage => {
  const prev = pkg.parts.get("content.xml")
  if (prev?.xml === xml) return pkg
  const next = new Map(pkg.parts)
  next.set("content.xml", { ...prev, xml })
  return { mimeType: pkg.mimeType, parts: next }
}

export const getBody = (
  pkg: OdfPackage,
  bodyTag: "office:text" | "office:spreadsheet" | "office:presentation"
): Xml.Element => child(child(getContentXml(pkg), "office:body"), bodyTag)!

export const mapBody = (
  pkg: OdfPackage,
  bodyTag: "office:text" | "office:spreadsheet" | "office:presentation",
  f: (body: Xml.Element) => Xml.Element
): OdfPackage => {
  const content = getContentXml(pkg)
  const updated = mapChildren(content, (node) =>
    node.name === "office:body"
      ? mapChildren(node, (inner) => inner.name === bodyTag ? f(inner) : inner)
      : node)
  return setContentXml(pkg, updated)
}

export const collectOdfText = (element: Xml.Element): string => {
  const parts: Array<string> = []
  for (const node of element.children) {
    if (typeof node === "string") {
      parts.push(node)
    } else if (node.name === "text:s") {
      const count = Number(node.attributes["text:c"] ?? "1")
      parts.push(Str.repeat(Number.isFinite(count) && count > 0 ? count : 1)(" "))
    } else if (node.name === "text:tab") {
      parts.push("\t")
    } else if (node.name === "text:line-break") {
      parts.push("\n")
    } else {
      parts.push(collectOdfText(node))
    }
  }
  return Arr.join(parts, "")
}

export const replaceOdfText = (element: Xml.Element, search: string, replacement: string): Xml.Element => {
  if (search.length === 0) return element
  let changed = false
  const nextChildren = Arr.map(element.children, (node) => {
    if (typeof node === "string") {
      const next = Str.replaceAll(search, replacement)(node)
      if (next !== node) changed = true
      return next
    }
    const next = replaceOdfText(node, search, replacement)
    if (next !== node) changed = true
    return next
  })
  return changed ? withChildren(element, nextChildren) : element
}

export const decodeOdf = (
  bytes: Uint8Array,
  expectedMime: string,
  bodyTag: "office:text" | "office:spreadsheet" | "office:presentation"
): Effect.Effect<OdfPackage, OfficeError> =>
  Effect.gen(function*() {
    const entries = yield* Stream.make(bytes).pipe(
      Stream.pipeThroughChannel(Zip.decode()),
      Stream.filter((entry) => entry.header.type === "File"),
      Stream.mapEffect((entry) =>
        entry.body.pipe(
          Stream.runCollect,
          Effect.map((chunks): readonly [string, OdfPart] => [entry.header.path, { bytes: concatBytes(chunks) }])
        )
      ),
      Stream.runCollect,
      Effect.mapError(invalidArchive)
    )
    const parts = new Map<string, OdfPart>(entries)
    const mimeBytes = parts.get("mimetype")?.bytes
    if (mimeBytes !== undefined) {
      const actual = Str.trim(utf8Decode.decode(mimeBytes))
      if (actual !== expectedMime) {
        return yield* OfficeError.make({
          reason: Unsupported.make({ message: `Expected OpenDocument type ${expectedMime}, got ${actual}` })
        })
      }
    }
    const contentPart = parts.get("content.xml")
    if (contentPart?.bytes === undefined) {
      return yield* OfficeError.make({
        reason: MissingPart.make({ path: "content.xml", message: "OpenDocument archive is missing content.xml" })
      })
    }
    const contentXml = yield* parse("content.xml", contentPart.bytes)
    const body = child(child(contentXml, "office:body"), bodyTag)
    if (body === undefined) {
      return yield* OfficeError.make({
        reason: Unsupported.make({ message: `content.xml is missing <${bodyTag}>` })
      })
    }
    parts.set("content.xml", { bytes: contentPart.bytes, xml: contentXml, source: contentXml })
    return { mimeType: expectedMime, parts }
  })

export const encodeOdf = (pkg: OdfPackage): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.gen(function*() {
    const entries: Array<Zip.ContentEntry> = [
      Zip.file("mimetype", utf8Encode.encode(pkg.mimeType), { method: "Store" })
    ]
    for (const [path, part] of pkg.parts) {
      if (path === "mimetype") continue
      let content: Uint8Array
      if (part.xml === undefined || part.xml === part.source) {
        content = part.bytes ?? new Uint8Array()
      } else {
        const printed = yield* print(path, part.xml)
        content = utf8Encode.encode(printed)
      }
      entries.push(Zip.file(path, content))
    }
    return yield* Stream.fromIterable(entries).pipe(
      Stream.pipeThroughChannel(Zip.encode()),
      Stream.runCollect,
      Effect.mapBoth({ onFailure: invalidArchive, onSuccess: concatBytes })
    )
  })

export const odfTextParagraphs = (container: Xml.Element): ReadonlyArray<string> =>
  Arr.filter(
    Arr.map(
      elements(container),
      (node) => node.name === "text:p" || node.name === "text:h" ? collectOdfText(node) : ownText(node)
    ),
    Str.isNonEmpty
  )
