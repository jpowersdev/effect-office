import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Rec from "effect/Record"
import * as Result from "effect/Result"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import { InvalidXml, OfficeError } from "../OfficeError.ts"

export type Node = Xml.Element | string

export const el = (
  name: string,
  attributes: Readonly<Record<string, string>> = {},
  children: ReadonlyArray<Node> = []
): Xml.Element => ({ name, attributes, children })

const isElement = (node: Node): node is Xml.Element => typeof node !== "string"

export const elements = (element: Xml.Element): ReadonlyArray<Xml.Element> => Arr.filter(element.children, isElement)

export const childrenNamed = (element: Xml.Element, name: string): ReadonlyArray<Xml.Element> =>
  Arr.filter(elements(element), (node) => node.name === name)

export const child = (element: Xml.Element | undefined, name: string): Xml.Element | undefined =>
  element === undefined ? undefined : childrenNamed(element, name)[0]

/** Follows a path of child names. */
export const descend = (element: Xml.Element | undefined, ...path: ReadonlyArray<string>): Xml.Element | undefined =>
  Arr.reduce(path, element, child)

/** Collects every descendant with a name, in document order. */
export const descendants = (element: Xml.Element, name: string): ReadonlyArray<Xml.Element> =>
  Arr.flatMap(elements(element), (node) => [...(node.name === name ? [node] : []), ...descendants(node, name)])

export const withChildren = (element: Xml.Element, children: ReadonlyArray<Node>): Xml.Element => ({
  ...element,
  children
})

export const withAttributes = (
  element: Xml.Element,
  attributes: Readonly<Record<string, string>>
): Xml.Element => ({ ...element, attributes: { ...element.attributes, ...attributes } })

/** Maps child elements, returning the same object when none of them changed. */
export const mapChildren = (element: Xml.Element, f: (child: Xml.Element) => Xml.Element): Xml.Element => {
  let changed = false
  const children = Arr.map(element.children, (node) => {
    if (!isElement(node)) return node
    const next = f(node)
    if (next !== node) changed = true
    return next
  })
  return changed ? withChildren(element, children) : element
}

/** Replaces the first child with a name, or inserts one before the first of `before`. */
export const updateChild = (
  element: Xml.Element,
  name: string,
  before: ReadonlyArray<string>,
  f: (child: Xml.Element | undefined) => Xml.Element
): Xml.Element => {
  const found = child(element, name)
  if (found !== undefined) return mapChildren(element, (node) => node === found ? f(node) : node)
  const children = elements(element)
  const at = Option.getOrElse(
    Arr.findFirstIndex(children, (node) => Arr.contains(before, node.name)),
    () => children.length
  )
  return withChildren(element, [...Arr.take(children, at), f(undefined), ...Arr.drop(children, at)])
}

/** The string content directly inside an element. */
export const ownText = (element: Xml.Element | undefined): string =>
  element === undefined ? "" : Arr.join(Arr.filter(element.children, (node) => typeof node === "string"), "")

const invalid = (path: string) => (cause: Xml.XmlError) =>
  OfficeError.make({ reason: InvalidXml.make({ path, message: `${path}: ${cause.message}`, cause }) })

// Bounds what a small archive can expand to, with room for a sheet of a few million cells
const maxElementSize = 256 * 1024 * 1024

/** Strips characters forbidden in XML 1.0 (C0 controls except TAB/LF/CR, U+FFFE/U+FFFF, and lone surrogates). */
export const sanitizeXml10 = (text: string): string => {
  let out = ""
  for (let i = 0; i < text.length; i++) {
    const code = Option.getOrElse(Str.charCodeAt(i)(text), () => 0)
    if (
      (code < 0x20 && code !== 0x09 && code !== 0x0a && code !== 0x0d) ||
      code === 0xfffe ||
      code === 0xffff
    ) {
      continue
    }
    if (Num.between(code, { minimum: 0xd800, maximum: 0xdbff })) {
      const next = i + 1 < text.length ? Option.getOrElse(Str.charCodeAt(i + 1)(text), () => 0) : 0
      if (Num.between(next, { minimum: 0xdc00, maximum: 0xdfff })) {
        out += text[i]! + text[i + 1]!
        i++
      }
      continue
    }
    if (Num.between(code, { minimum: 0xdc00, maximum: 0xdfff })) continue
    out += text[i]!
  }
  return out
}

// The prefix each Office Open XML namespace is read with. A producer may bind any prefix
// it likes (the Open XML SDK writes <x:worksheet>); parsed parts use these instead.
const canonicalPrefixes: ReadonlyMap<string, string> = new Map([
  ["http://schemas.openxmlformats.org/package/2006/content-types", ""],
  ["http://schemas.openxmlformats.org/package/2006/relationships", ""],
  ["http://schemas.openxmlformats.org/spreadsheetml/2006/main", ""],
  ["http://schemas.openxmlformats.org/officeDocument/2006/relationships", "r"],
  ["http://schemas.openxmlformats.org/wordprocessingml/2006/main", "w"],
  ["http://schemas.openxmlformats.org/presentationml/2006/main", "p"],
  ["http://schemas.openxmlformats.org/drawingml/2006/main", "a"],
  ["http://schemas.openxmlformats.org/drawingml/2006/chart", "c"],
  ["http://schemas.openxmlformats.org/drawingml/2006/picture", "pic"],
  ["http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", "xdr"],
  ["http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing", "wp"],
  ["http://schemas.openxmlformats.org/package/2006/metadata/core-properties", "cp"],
  ["http://schemas.openxmlformats.org/officeDocument/2006/extended-properties", ""],
  ["http://schemas.openxmlformats.org/officeDocument/2006/math", "m"],
  ["http://purl.org/dc/elements/1.1/", "dc"],
  ["http://purl.org/dc/terms/", "dcterms"],
  ["http://schemas.openxmlformats.org/markup-compatibility/2006", "mc"]
])

const declaredPrefix = (attribute: string): string | undefined =>
  attribute === "xmlns" ? "" : Str.startsWith("xmlns:")(attribute) ? Str.slice(6)(attribute) : undefined

const declarationFor = (prefix: string): string => prefix === "" ? "xmlns" : `xmlns:${prefix}`

/**
 * Renames elements and attributes in the Office Open XML namespaces to the prefixes in
 * `canonicalPrefixes`, declaring them where the producer declared its own. Returns the same
 * element when nothing needed renaming.
 */
export const canonicalizePrefixes = (root: Xml.Element): Xml.Element => {
  const visit = (element: Xml.Element, outer: ReadonlyMap<string, string>): Xml.Element => {
    const entries = Rec.toEntries(element.attributes)
    const declared = Arr.filterMap(entries, ([attribute, uri]) => {
      const prefix = declaredPrefix(attribute)
      return prefix === undefined ? Result.failVoid : Result.succeed([prefix, uri] as const)
    })
    // A canonical prefix the producer already bound to another namespace keeps its meaning
    const added = Arr.filterMap(declared, ([prefix, uri]) => {
      const canonical = canonicalPrefixes.get(uri)
      if (canonical === undefined || canonical === prefix) return Result.failVoid
      const existing = element.attributes[declarationFor(canonical)]
      return existing !== undefined && existing !== uri ? Result.failVoid : Result.succeed([canonical, uri] as const)
    })
    const scope = declared.length === 0 ? outer : new Map([...outer, ...declared, ...added])
    const rename = (name: string, isAttribute: boolean): string => {
      const colon = Str.indexOf(":")(name)
      if (Option.isNone(colon) && isAttribute) return name
      const prefix = Option.match(colon, { onNone: () => "", onSome: (index) => Str.slice(0, index)(name) })
      if (prefix === "xmlns" || prefix === "xml") return name
      const uri = scope.get(prefix)
      const canonical = uri === undefined ? undefined : canonicalPrefixes.get(uri)
      if (canonical === undefined || canonical === prefix || scope.get(canonical) !== uri) return name
      const local = Option.match(colon, { onNone: () => name, onSome: (index) => Str.slice(index + 1)(name) })
      return canonical === "" ? local : `${canonical}:${local}`
    }
    const name = rename(element.name, false)
    const attributes = added.length === 0 && Arr.every(entries, ([attribute]) => rename(attribute, true) === attribute)
      ? element.attributes
      : Rec.fromEntries([
        ...Arr.map(entries, ([attribute, value]) => [rename(attribute, true), value] as const),
        ...Arr.map(added, ([prefix, uri]) => [declarationFor(prefix), uri] as const)
      ])
    const children = mapChildren(element, (node) => visit(node, scope))
    return name === element.name && attributes === element.attributes && children === element
      ? element
      : { ...children, name, attributes }
  }
  return visit(root, new Map())
}

/**
 * How deep elements can be nested. The trees are walked with recursive functions, which use up the
 * stack of a new process at about twice this depth.
 */
const maxDepth = 256

export const parse = (path: string, bytes: Uint8Array): Effect.Effect<Xml.Element, OfficeError> =>
  Stream.make(bytes).pipe(
    Stream.pipeThroughChannel(Xml.decode({ maxDepth })),
    Stream.pipeThroughChannel(Xml.elements(["*"], { maxElementSize })),
    Stream.runHead,
    // A document without a root element has already failed to decode
    Effect.mapBoth({
      onFailure: invalid(path),
      onSuccess: (root) => root.pipe(Option.getOrThrow, canonicalizePrefixes)
    })
  )

export const print = (path: string, root: Xml.Element): Effect.Effect<string, OfficeError> =>
  Stream.fromIterable<Xml.Event>([
    { _tag: "Declaration", version: "1.0", encoding: "UTF-8", standalone: true },
    ...Xml.toEvents(root)
  ]).pipe(
    Stream.pipeThroughChannel(Xml.encodeString()),
    Stream.mkString,
    Effect.mapError(invalid(path))
  )
