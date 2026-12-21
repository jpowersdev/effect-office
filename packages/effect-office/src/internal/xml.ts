import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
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

export const parse = (path: string, bytes: Uint8Array): Effect.Effect<Xml.Element, OfficeError> =>
  Stream.make(bytes).pipe(
    Stream.pipeThroughChannel(Xml.decode()),
    Stream.pipeThroughChannel(Xml.elements(["*"], { maxElementSize })),
    Stream.runHead,
    // A document without a root element has already failed to decode
    Effect.mapBoth({ onFailure: invalid(path), onSuccess: Option.getOrThrow })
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
