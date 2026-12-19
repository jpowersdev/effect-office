/**
 * Shared OOXML `docProps/core.xml` metadata reader/writer for Docx, Xlsx, and Pptx.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Str from "effect/String"
import * as Opc from "../Opc.ts"
import { child, el, elements, ownText, withChildren } from "./xml.ts"

export interface CoreMetadata {
  readonly title?: string | undefined
  readonly subject?: string | undefined
  readonly author?: string | undefined
  readonly keywords?: string | undefined
  readonly description?: string | undefined
  readonly lastModifiedBy?: string | undefined
  readonly created?: string | undefined
  readonly modified?: string | undefined
}

const CORE_REL = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
const CORE_CT = "application/vnd.openxmlformats-package.core-properties+xml"
const CORE_NS = {
  "xmlns:cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
  "xmlns:dc": "http://purl.org/dc/elements/1.1/",
  "xmlns:dcterms": "http://purl.org/dc/terms/",
  "xmlns:dcmitype": "http://purl.org/dc/dcmitype/",
  "xmlns:xsi": "http://www.w3.org/2001/XMLSchema-instance"
}

export const corePropsPath = (pkg: Opc.Package): string | undefined =>
  Opc.related(pkg, "", "core-properties")[0] ??
    (pkg.parts.has("docProps/core.xml") ? "docProps/core.xml" : undefined)

const textChild = (root: Xml.Element, name: string): string | undefined => {
  const node = child(root, name)
  if (node === undefined) return undefined
  const value = ownText(node)
  return Str.isNonEmpty(value) ? value : undefined
}

export const readCoreMetadata = (pkg: Opc.Package): CoreMetadata => {
  const path = corePropsPath(pkg)
  const xml = path === undefined ? undefined : Opc.getXml(pkg, path)
  if (xml === undefined) return {}
  return {
    ...(textChild(xml, "dc:title") === undefined ? {} : { title: textChild(xml, "dc:title") }),
    ...(textChild(xml, "dc:subject") === undefined ? {} : { subject: textChild(xml, "dc:subject") }),
    ...(textChild(xml, "dc:creator") === undefined ? {} : { author: textChild(xml, "dc:creator") }),
    ...(textChild(xml, "cp:keywords") === undefined ? {} : { keywords: textChild(xml, "cp:keywords") }),
    ...(textChild(xml, "dc:description") === undefined ? {} : { description: textChild(xml, "dc:description") }),
    ...(textChild(xml, "cp:lastModifiedBy") === undefined
      ? {}
      : { lastModifiedBy: textChild(xml, "cp:lastModifiedBy") }),
    ...(textChild(xml, "dcterms:created") === undefined ? {} : { created: textChild(xml, "dcterms:created") }),
    ...(textChild(xml, "dcterms:modified") === undefined ? {} : { modified: textChild(xml, "dcterms:modified") })
  }
}

const fieldSpecs: ReadonlyArray<readonly [keyof CoreMetadata, string, boolean]> = [
  ["title", "dc:title", false],
  ["subject", "dc:subject", false],
  ["author", "dc:creator", false],
  ["keywords", "cp:keywords", false],
  ["description", "dc:description", false],
  ["lastModifiedBy", "cp:lastModifiedBy", false],
  ["created", "dcterms:created", true],
  ["modified", "dcterms:modified", true]
]

export const writeCoreMetadata = (pkg: Opc.Package, patch: CoreMetadata): Opc.Package => {
  const existingPath = corePropsPath(pkg)
  const path = existingPath ?? "docProps/core.xml"
  const current = (existingPath === undefined ? undefined : Opc.getXml(pkg, existingPath)) ??
    el("cp:coreProperties", CORE_NS, [])

  const managed = new Set(Arr.map(fieldSpecs, ([, tag]) => tag))
  const merged: CoreMetadata = { ...readCoreMetadata(pkg), ...patch }
  const preserved = Arr.filter(elements(current), (node) => !managed.has(node.name))
  const updated: Array<Xml.Element> = []
  for (const [key, tag, isDate] of fieldSpecs) {
    const value = merged[key]
    if (value !== undefined && Str.isNonEmpty(value)) {
      updated.push(el(tag, isDate ? { "xsi:type": "dcterms:W3CDTF" } : {}, [value]))
    }
  }
  const nextXml = withChildren(
    { ...current, attributes: { ...CORE_NS, ...current.attributes } },
    [...preserved, ...updated]
  )
  if (existingPath !== undefined) {
    return Opc.setXml(pkg, existingPath, nextXml)
  }
  return Opc.addPart(pkg, "", {
    path,
    type: CORE_REL,
    contentType: CORE_CT,
    xml: nextXml
  })
}
