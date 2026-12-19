import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import * as Zip from "effect/encoding/Zip"
import * as Rec from "effect/Record"
import * as Str from "effect/String"
import { MissingPart, OfficeError, Unsupported } from "../OfficeError.ts"
import { utf8Decode, utf8Encode } from "./text.ts"
import { child, childrenNamed, el, elements, mapChildren, ownText, parse, print, withChildren } from "./xml.ts"
import { readZipFiles, writeZipFiles } from "./zip.ts"

const odfNamespaces: Readonly<Record<string, string>> = {
  "xmlns:office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
  "xmlns:text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
  "xmlns:table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
  "xmlns:draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
  "xmlns:presentation": "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0",
  "xmlns:style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
  "xmlns:fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
  "xmlns:svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
  "xmlns:xlink": "http://www.w3.org/1999/xlink",
  "xmlns:of": "urn:oasis:names:tc:opendocument:xmlns:of:1.2",
  "xmlns:dc": "http://purl.org/dc/elements/1.1/",
  "xmlns:meta": "urn:oasis:names:tc:opendocument:xmlns:meta:1.0",
  "office:version": "1.2"
}

export interface OdfMetadata {
  readonly title?: string | undefined
  readonly subject?: string | undefined
  readonly description?: string | undefined
  readonly author?: string | undefined
  readonly keywords?: string | undefined
  readonly language?: string | undefined
  readonly created?: string | undefined
  readonly modified?: string | undefined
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
      ["mimetype", { bytes: utf8Encode(mimeType) }],
      ["content.xml", { xml: contentXml }],
      ["styles.xml", { xml: stylesXml }],
      ["META-INF/manifest.xml", { xml: manifestXml }]
    ])
  }
}

const getContentXml = (pkg: OdfPackage): Xml.Element => pkg.parts.get("content.xml")!.xml!

const setContentXml = (pkg: OdfPackage, xml: Xml.Element): OdfPackage => {
  const prev = pkg.parts.get("content.xml")
  if (prev?.xml === xml) return pkg
  const next = new Map(pkg.parts)
  next.set("content.xml", { ...prev, xml })
  return { mimeType: pkg.mimeType, parts: next }
}

export const getStylesXml = (pkg: OdfPackage): Xml.Element =>
  pkg.parts.get("styles.xml")?.xml ?? el("office:document-styles", odfNamespaces, [el("office:styles")])

export const setStylesXml = (pkg: OdfPackage, xml: Xml.Element): OdfPackage => {
  const next = new Map(pkg.parts)
  const prev = pkg.parts.get("styles.xml")
  next.set("styles.xml", { ...prev, xml })
  return ensureManifestEntry({ mimeType: pkg.mimeType, parts: next }, "styles.xml", "text/xml")
}

const ensureManifestEntry = (pkg: OdfPackage, fullPath: string, mediaType: string): OdfPackage => {
  const manifestPart = pkg.parts.get("META-INF/manifest.xml")
  const manifest = manifestPart?.xml ?? el(
    "manifest:manifest",
    {
      "xmlns:manifest": "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
      "manifest:version": "1.2"
    },
    [el("manifest:file-entry", { "manifest:full-path": "/", "manifest:media-type": pkg.mimeType })]
  )
  const exists = Arr.some(
    childrenNamed(manifest, "manifest:file-entry"),
    (entry) => entry.attributes["manifest:full-path"] === fullPath
  )
  if (exists) return pkg
  const updated = withChildren(manifest, [
    ...manifest.children,
    el("manifest:file-entry", { "manifest:full-path": fullPath, "manifest:media-type": mediaType })
  ])
  const next = new Map(pkg.parts)
  next.set("META-INF/manifest.xml", { ...manifestPart, xml: updated })
  return { mimeType: pkg.mimeType, parts: next }
}

export const automaticStyleNames = (pkg: OdfPackage): ReadonlySet<string> => {
  const auto = child(getContentXml(pkg), "office:automatic-styles")
  const names = new Set<string>()
  if (auto !== undefined) {
    for (const e of elements(auto)) {
      const styleName = e.attributes["style:name"]
      if (styleName !== undefined) names.add(styleName)
    }
  }
  return names
}

export const addAutomaticStyle = (pkg: OdfPackage, style: Xml.Element): OdfPackage => {
  const content = getContentXml(pkg)
  const name = style.attributes["style:name"]
  const auto = child(content, "office:automatic-styles")
  if (auto !== undefined) {
    const existing = Arr.some(elements(auto), (e) => e.attributes["style:name"] === name)
    if (existing) return pkg
    const updated = mapChildren(content, (node) =>
      node.name === "office:automatic-styles"
        ? withChildren(node, [...node.children, style])
        : node)
    return setContentXml(pkg, updated)
  }
  return setContentXml(pkg, withChildren(content, [el("office:automatic-styles", {}, [style]), ...content.children]))
}

const attributesEqual = (
  a: { readonly [name: string]: string },
  b: { readonly [name: string]: string }
): boolean => {
  const keysA = Rec.keys(a)
  const keysB = Rec.keys(b)
  if (keysA.length !== keysB.length) return false
  for (const k of keysA) {
    if (a[k] !== b[k]) return false
  }
  return true
}

const xmlNodesEqual = (a: string | Xml.Element, b: string | Xml.Element): boolean => {
  if (typeof a === "string" || typeof b === "string") return a === b
  if (a.name !== b.name || a.children.length !== b.children.length) return false
  if (!attributesEqual(a.attributes, b.attributes)) return false
  for (let i = 0; i < a.children.length; i++) {
    if (!xmlNodesEqual(a.children[i]!, b.children[i]!)) return false
  }
  return true
}

const styleMatches = (
  existing: Xml.Element,
  family: string,
  children: ReadonlyArray<Xml.Element>
): boolean => {
  if (existing.name !== "style:style") return false
  const restAttrs = Rec.filter(existing.attributes, (_v, k) => k !== "style:name")
  if (!attributesEqual(restAttrs, { "style:family": family })) return false
  if (Arr.some(existing.children, (c) => typeof c === "string" && Str.trim(c).length > 0)) return false
  const existingKids = elements(existing)
  if (existingKids.length !== children.length) return false
  for (let i = 0; i < children.length; i++) {
    if (!xmlNodesEqual(existingKids[i]!, children[i]!)) return false
  }
  return true
}

export const ensureAutomaticStyle = (
  pkg: OdfPackage,
  preferredName: string,
  family: string,
  children: ReadonlyArray<Xml.Element>
): readonly [OdfPackage, string] => {
  const content = getContentXml(pkg)
  const auto = child(content, "office:automatic-styles")
  const existingByName = new Map<string, Xml.Element>()
  if (auto !== undefined) {
    for (const e of elements(auto)) {
      const styleName = e.attributes["style:name"]
      if (styleName !== undefined) existingByName.set(styleName, e)
    }
  }
  let candidate = preferredName
  let suffix = 1
  while (existingByName.has(candidate)) {
    const existing = existingByName.get(candidate)!
    if (styleMatches(existing, family, children)) return [pkg, candidate] as const
    candidate = `${preferredName}_${suffix++}`
  }
  const style = el("style:style", { "style:name": candidate, "style:family": family }, children)
  if (auto !== undefined) {
    const updated = mapChildren(content, (node) =>
      node.name === "office:automatic-styles"
        ? withChildren(node, [...node.children, style])
        : node)
    return [setContentXml(pkg, updated), candidate] as const
  }
  return [
    setContentXml(pkg, withChildren(content, [el("office:automatic-styles", {}, [style]), ...content.children])),
    candidate
  ] as const
}

const rowContainerTags = new Set(["table:table-header-rows", "table:table-rows", "table:table-row-group"])

export const tableRowElements = (table: Xml.Element): ReadonlyArray<Xml.Element> => {
  const out: Array<Xml.Element> = []
  const kids = elements(table)
  const stack: Array<Xml.Element> = []
  for (let i = kids.length - 1; i >= 0; i--) stack.push(kids[i]!)
  while (stack.length > 0) {
    const cur = stack.pop()!
    if (cur.name === "table:table-row") {
      out.push(cur)
    } else if (rowContainerTags.has(cur.name)) {
      const inner = elements(cur)
      for (let i = inner.length - 1; i >= 0; i--) stack.push(inner[i]!)
    }
  }
  return out
}

export const addOdfMedia = (
  pkg: OdfPackage,
  bytes: Uint8Array,
  extension: string,
  mediaType: string
): readonly [OdfPackage, string] => {
  for (const [path, part] of pkg.parts) {
    if (Str.startsWith("Pictures/")(path) && part.bytes !== undefined && Bytes.Equivalence(part.bytes, bytes)) {
      return [pkg, path] as const
    }
  }
  let idx = 1
  while (pkg.parts.has(`Pictures/image${idx}.${extension}`)) idx++
  const path = `Pictures/image${idx}.${extension}`
  const next = new Map(pkg.parts)
  next.set(path, { bytes })
  return [ensureManifestEntry({ mimeType: pkg.mimeType, parts: next }, path, mediaType), path] as const
}

export const readOdfMetadata = (pkg: OdfPackage): OdfMetadata => {
  const metaXml = pkg.parts.get("meta.xml")?.xml
  const meta = child(metaXml, "office:meta")
  if (meta === undefined) return {}
  const text = (name: string): string | undefined => {
    const elNode = child(meta, name)
    if (elNode === undefined) return undefined
    const v = Str.trim(ownText(elNode))
    return v.length === 0 ? undefined : v
  }
  const kwElements = childrenNamed(meta, "meta:keyword")
  const keywords = kwElements.length > 0
    ? Arr.join(Arr.map(kwElements, (k) => Str.trim(ownText(k))), ", ")
    : undefined
  return {
    ...(text("dc:title") !== undefined ? { title: text("dc:title") } : {}),
    ...(text("dc:subject") !== undefined ? { subject: text("dc:subject") } : {}),
    ...(text("dc:description") !== undefined ? { description: text("dc:description") } : {}),
    ...(text("dc:creator") !== undefined
      ? { author: text("dc:creator") }
      : text("meta:initial-creator") !== undefined
      ? { author: text("meta:initial-creator") }
      : {}),
    ...(keywords !== undefined && keywords.length > 0 ? { keywords } : {}),
    ...(text("dc:language") !== undefined ? { language: text("dc:language") } : {}),
    ...(text("meta:creation-date") !== undefined ? { created: text("meta:creation-date") } : {}),
    ...(text("dc:date") !== undefined ? { modified: text("dc:date") } : {})
  }
}

export const writeOdfMetadata = (pkg: OdfPackage, metadata: OdfMetadata): OdfPackage => {
  const merged: OdfMetadata = { ...readOdfMetadata(pkg), ...metadata }
  const children: Array<Xml.Element> = []
  if (merged.title !== undefined) children.push(el("dc:title", {}, [merged.title]))
  if (merged.subject !== undefined) children.push(el("dc:subject", {}, [merged.subject]))
  if (merged.description !== undefined) children.push(el("dc:description", {}, [merged.description]))
  if (merged.author !== undefined) {
    children.push(el("meta:initial-creator", {}, [merged.author]))
    children.push(el("dc:creator", {}, [merged.author]))
  }
  if (merged.keywords !== undefined) {
    for (const kw of Str.split(",")(merged.keywords)) {
      const trimmed = Str.trim(kw)
      if (trimmed.length > 0) children.push(el("meta:keyword", {}, [trimmed]))
    }
  }
  if (merged.language !== undefined) children.push(el("dc:language", {}, [merged.language]))
  if (merged.created !== undefined) children.push(el("meta:creation-date", {}, [merged.created]))
  if (merged.modified !== undefined) children.push(el("dc:date", {}, [merged.modified]))
  const xml = el("office:document-meta", odfNamespaces, [el("office:meta", {}, children)])
  const next = new Map(pkg.parts)
  const prev = pkg.parts.get("meta.xml")
  next.set("meta.xml", { ...prev, xml })
  return ensureManifestEntry({ mimeType: pkg.mimeType, parts: next }, "meta.xml", "text/xml")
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
    const entries = yield* readZipFiles(bytes)
    const parts = new Map<string, OdfPart>(Arr.map(entries, ([path, data]) => [path, { bytes: data }] as const))
    const mimeBytes = parts.get("mimetype")?.bytes
    if (mimeBytes !== undefined) {
      const actual = Str.trim(utf8Decode(mimeBytes))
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
    for (const extraPath of ["styles.xml", "meta.xml", "META-INF/manifest.xml"] as const) {
      const extraPart = parts.get(extraPath)
      if (extraPart?.bytes !== undefined) {
        const parsed = yield* parse(extraPath, extraPart.bytes)
        parts.set(extraPath, { bytes: extraPart.bytes, xml: parsed, source: parsed })
      }
    }
    return { mimeType: expectedMime, parts }
  })

export const encodeOdf = (pkg: OdfPackage): Effect.Effect<Uint8Array, OfficeError> =>
  Effect.gen(function*() {
    const entries: Array<Zip.ContentEntry> = [
      Zip.file("mimetype", utf8Encode(pkg.mimeType), { method: "Store" })
    ]
    for (const [path, part] of pkg.parts) {
      if (path === "mimetype") continue
      let content: Uint8Array
      if (part.xml === undefined || part.xml === part.source) {
        content = part.bytes ?? new Uint8Array()
      } else {
        const printed = yield* print(path, part.xml)
        content = utf8Encode(printed)
      }
      entries.push(Zip.file(path, content))
    }
    return yield* writeZipFiles(entries)
  })
