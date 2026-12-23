/**
 * The package that Word, Excel and PowerPoint files share: a zip archive of parts
 * joined by relationships.
 *
 * A package is an immutable value. Parts the library edits are held as XML trees
 * and the others as bytes. A tree that is still the one that was decoded is
 * written as its original bytes, so a part nobody edits is never reserialized.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Bytes from "effect/Bytes"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import * as Zip from "effect/encoding/Zip"
import { pipe } from "effect/Function"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { toTransitional } from "./internal/strict.ts"
import { childrenNamed, el, parse, print, withAttributes, withChildren } from "./internal/xml.ts"
import { readZipFiles, writeZipFiles } from "./internal/zip.ts"
import { MissingPart, OfficeError } from "./OfficeError.ts"

/**
 * One file of a package.
 *
 * **Details**
 *
 * `source` is the tree that `bytes` decoded to. The part was edited when `xml`
 * is another object. `package` is a whole package kept inside this one, such as
 * the workbook behind a chart, and is zipped when the outer package is written.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Part {
  readonly bytes?: Uint8Array | undefined
  readonly xml?: Xml.Element | undefined
  readonly source?: Xml.Element | undefined
  readonly package?: Package | undefined
}

/**
 * The parts of an Office file, by their path in the archive.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Package {
  readonly parts: ReadonlyMap<string, Part>
}

/**
 * Typed link from a part, or from the package, to another part.
 *
 * **Details**
 *
 * `type` is the last segment of the relationship's type URI, such as `"styles"`.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Relationship {
  readonly id: string
  readonly type: string
  readonly path: string
}

const officeRels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const packageRels = "http://schemas.openxmlformats.org/package/2006/relationships"
const contentTypes = "[Content_Types].xml"

/**
 * A package without parts.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: Package = {
  parts: new Map([[contentTypes, {
    xml: el("Types", { xmlns: "http://schemas.openxmlformats.org/package/2006/content-types" }, [
      el("Default", { Extension: "rels", ContentType: "application/vnd.openxmlformats-package.relationships+xml" }),
      el("Default", { Extension: "xml", ContentType: "application/xml" })
    ])
  }]])
}

const setPart = (pkg: Package, path: string, part: Part): Package => ({ parts: new Map(pkg.parts).set(path, part) })

/**
 * Returns the tree of a part, or `undefined` when the part is absent or was not parsed.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const getXml = (pkg: Package, path: string): Xml.Element | undefined => pkg.parts.get(path)?.xml

/**
 * Replaces the tree of a part.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const setXml = (pkg: Package, path: string, xml: Xml.Element): Package =>
  getXml(pkg, path) === xml ? pkg : setPart(pkg, path, { ...pkg.parts.get(path), xml })

const relsPath = (owner: string): string => {
  const segments = Str.split("/")(owner)
  return Arr.join([...Arr.initNonEmpty(segments), "_rels", `${Arr.lastNonEmpty(segments)}.rels`], "/")
}

const resolve = (owner: string, target: string): string =>
  decodeURIComponent(Str.slice(1)(new URL(target, `file:///${owner}`).pathname))

const toRelationship = (owner: string) => (rel: Xml.Element): Relationship => ({
  id: rel.attributes.Id ?? "",
  type: Arr.lastNonEmpty(Str.split("/")(rel.attributes.Type ?? "")),
  path: resolve(owner, rel.attributes.Target ?? "")
})

/**
 * Lists the parts that a part links to, or the package itself when `owner` is `""`.
 * Links to outside the package are left out.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const relationships = (pkg: Package, owner: string): ReadonlyArray<Relationship> => {
  const root = getXml(pkg, relsPath(owner))
  return root === undefined ? [] : pipe(
    childrenNamed(root, "Relationship"),
    Arr.filter((rel) => rel.attributes.TargetMode !== "External"),
    Arr.map(toRelationship(owner))
  )
}

/**
 * Lists the external relationships (such as hyperlinks) that a part links to.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const externalRelationships = (pkg: Package, owner: string): ReadonlyArray<Relationship> => {
  const root = getXml(pkg, relsPath(owner))
  return root === undefined ? [] : pipe(
    childrenNamed(root, "Relationship"),
    Arr.filter((rel) => rel.attributes.TargetMode === "External"),
    Arr.map((rel): Relationship => ({
      id: rel.attributes.Id ?? "",
      type: Arr.lastNonEmpty(Str.split("/")(rel.attributes.Type ?? "")),
      path: rel.attributes.Target ?? ""
    }))
  )
}

/**
 * Lists the paths that a part links to with one relationship type.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const related = (pkg: Package, owner: string, type: string): ReadonlyArray<string> =>
  pipe(
    relationships(pkg, owner),
    Arr.filter((rel) => rel.type === type),
    Arr.map((rel) => rel.path)
  )

const addRelationship = (
  pkg: Package,
  owner: string,
  attributes: Readonly<Record<string, string>>
): readonly [Package, string] => {
  const rels = getXml(pkg, relsPath(owner)) ?? el("Relationships", { xmlns: packageRels })
  const ids = new Set(Arr.map(childrenNamed(rels, "Relationship"), (rel) => rel.attributes.Id))
  let n = ids.size + 1
  while (ids.has(`rId${n}`)) n++
  const id = `rId${n}`
  const added = el("Relationship", { Id: id, ...attributes })
  return [setXml(pkg, relsPath(owner), withChildren(rels, [...rels.children, added])), id]
}

const relativeTarget = (owner: string, target: string): string => {
  const fromDir = owner === "" ? [] : Arr.initNonEmpty(Str.split("/")(owner))
  const toParts = Str.split("/")(target)
  let shared = 0
  while (shared < fromDir.length && shared < toParts.length - 1 && fromDir[shared] === toParts[shared]) {
    shared++
  }
  const upCount = fromDir.length - shared
  const ups = upCount > 0 ? Arr.makeBy(upCount, () => "..") : []
  const rest = Arr.drop(toParts, shared)
  return Arr.join([...ups, ...Arr.map(rest, (segment) => encodeURIComponent(segment))], "/")
}

const relType = (type: string): string => Str.includes("://")(type) ? type : `${officeRels}/${type}`

/**
 * Links one part to another that is already in the package.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const relate = (pkg: Package, owner: string, type: string, path: string): Package =>
  addRelationship(pkg, owner, { Type: relType(type), Target: relativeTarget(owner, path) })[0]

/**
 * Links a part to a URL outside the package, and returns the id of the link.
 *
 * **Details**
 *
 * A part that already links to the URL keeps its one link.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const relateExternal = (
  pkg: Package,
  owner: string,
  type: string,
  url: string
): readonly [Package, string] => {
  const rels = getXml(pkg, relsPath(owner))
  const attributes = {
    Type: relType(type),
    // Office reports a file as damaged when a target has a space
    Target: Str.replaceAll(" ", "%20")(url),
    TargetMode: "External"
  }
  const found = Arr.filter(
    rels === undefined ? [] : childrenNamed(rels, "Relationship"),
    (rel) =>
      rel.attributes.TargetMode === "External" && rel.attributes.Type === attributes.Type &&
      rel.attributes.Target === attributes.Target
  )[0]
  return found?.attributes.Id === undefined ? addRelationship(pkg, owner, attributes) : [pkg, found.attributes.Id]
}

/**
 * Gives a part the relationships of another, under the same ids, except for some types.
 *
 * **Details**
 *
 * The parts linked to by a type in `copy` are copied rather than shared, with
 * copies of the parts they link to in turn, such as a chart and the workbook its
 * data is kept in.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const copyRelationships = (
  pkg: Package,
  from: string,
  to: string,
  except: ReadonlyArray<string>,
  options?: { readonly copy?: ReadonlyArray<string> | undefined }
): Package => {
  const rels = getXml(pkg, relsPath(from))
  if (rels === undefined) return pkg
  let next = pkg
  const kept = pipe(
    childrenNamed(rels, "Relationship"),
    Arr.filter((rel) => !Arr.contains(except, toRelationship(from)(rel).type)),
    // Targets can be relative to the part they came from
    Arr.map((rel) => {
      if (rel.attributes.TargetMode === "External") return rel
      const { type, path } = toRelationship(from)(rel)
      if (!Arr.contains(options?.copy ?? [], type) || !next.parts.has(path)) {
        return withAttributes(rel, { Target: relativeTarget(to, path) })
      }
      const [copied, copyPath] = copyPart(next, path)
      next = copied
      return withAttributes(rel, { Target: relativeTarget(to, copyPath) })
    })
  )
  return setXml(next, relsPath(to), withChildren(rels, kept))
}

/** Copies a part to a free path beside it, with its content type and copies of every part it links to. */
const copyPart = (pkg: Package, path: string): readonly [Package, string] => {
  const match = /^(.*?)\d*\.([^./]+)$/.exec(path)
  const copyPath = match === null ? freePath(pkg, `${path}_copy`) : freePath(pkg, match[1]!, match[2]!)
  const types = getXml(pkg, contentTypes)!
  const override = Arr.filter(childrenNamed(types, "Override"), (node) => node.attributes.PartName === `/${path}`)[0]
  const typed = override?.attributes.ContentType === undefined
    ? pkg
    : setContentType(pkg, copyPath, override.attributes.ContentType)
  const withPart = setPart(typed, copyPath, pkg.parts.get(path)!)
  return [copyRelationships(withPart, path, copyPath, [], { copy: allTypes(pkg, path) }), copyPath]
}

const allTypes = (pkg: Package, owner: string): ReadonlyArray<string> =>
  Arr.map(relationships(pkg, owner), (rel) => rel.type)

/**
 * Updates the content type override of an existing part.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const setContentType = (pkg: Package, path: string, contentType: string): Package => {
  const types = getXml(pkg, contentTypes)!
  const partName = `/${path}`
  const hasOverride = Arr.some(
    childrenNamed(types, "Override"),
    (node) => node.attributes.PartName === partName
  )
  const children = hasOverride
    ? Arr.map(
      types.children,
      (node) =>
        typeof node !== "string" && node.name === "Override" && node.attributes.PartName === partName
          ? withAttributes(node, { ContentType: contentType })
          : node
    )
    : [...types.children, el("Override", { PartName: partName, ContentType: contentType })]
  return setXml(pkg, contentTypes, withChildren(types, children))
}

/**
 * Adds a part with its content type, and links `owner` to it.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const addPart = (pkg: Package, owner: string, options: {
  readonly path: string
  readonly type: string
  readonly contentType: string
  readonly xml: Xml.Element
}): Package => {
  const types = getXml(pkg, contentTypes)!
  const override = el("Override", { PartName: `/${options.path}`, ContentType: options.contentType })
  return pipe(
    setXml(pkg, contentTypes, withChildren(types, [...types.children, override])),
    (pkg) => setXml(pkg, options.path, options.xml),
    (pkg) => relate(pkg, owner, options.type, options.path)
  )
}

/**
 * Edits the part that `owner` links to with a relationship type, adding it first
 * when there is none.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const updateRelated = (pkg: Package, owner: string, options: {
  readonly path: string
  readonly type: string
  readonly contentType: string
  readonly initial: Xml.Element
  readonly update: (xml: Xml.Element) => Xml.Element
}): Package => {
  const path = related(pkg, owner, options.type)[0]
  const xml = path === undefined ? undefined : getXml(pkg, path)
  return path === undefined || xml === undefined
    ? addPart(pkg, owner, { ...options, xml: options.update(options.initial) })
    : setXml(pkg, path, options.update(xml))
}

const ensureDefaultType = (pkg: Package, extension: string, contentType: string): Package => {
  const types = getXml(pkg, contentTypes)!
  const lower = Str.toLowerCase(extension)
  const exists = Arr.some(
    childrenNamed(types, "Default"),
    (node) => Str.toLowerCase(node.attributes.Extension ?? "") === lower
  )
  if (exists) return pkg
  const defaults = Arr.filter(types.children, (node) => typeof node !== "string" && node.name === "Default")
  const rest = Arr.filter(types.children, (node) => typeof node === "string" || node.name !== "Default")
  const added = el("Default", { Extension: lower, ContentType: contentType })
  return setXml(pkg, contentTypes, withChildren(types, [...defaults, added, ...rest]))
}

/**
 * Adds a binary part (such as an image), reusing an existing identical part under
 * the same directory prefix, and links `owner` to it, returning the relationship id.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const addBinary = (pkg: Package, owner: string, options: {
  readonly prefix: string
  readonly extension: string
  readonly type: string
  readonly contentType: string
  readonly bytes: Uint8Array
}): readonly [Package, string] => {
  const existingPath = Arr.findFirst(
    Arr.fromIterable(pkg.parts.entries()),
    ([path, part]) =>
      Str.startsWith(options.prefix)(path) && part.bytes !== undefined && Bytes.Equivalence(part.bytes, options.bytes)
  )
  const path = existingPath._tag === "Some"
    ? existingPath.value[0]
    : freePath(pkg, options.prefix, options.extension)
  const withPart = existingPath._tag === "Some"
    ? pkg
    : pipe(
      ensureDefaultType(pkg, options.extension, options.contentType),
      (next) => setPart(next, path, { bytes: options.bytes })
    )
  const found = Arr.filter(
    relationships(withPart, owner),
    (rel) => rel.type === options.type && rel.path === path
  )[0]
  return found !== undefined
    ? [withPart, found.id]
    : addRelationship(withPart, owner, { Type: `${officeRels}/${options.type}`, Target: relativeTarget(owner, path) })
}

/**
 * Adds a package as a part of another (such as the workbook a chart's data is
 * kept in), and links `owner` to it, returning the relationship id. It is zipped
 * when the outer package is written.
 *
 * @stability experimental
 * @category editing
 * @since 0.6.0
 */
export const addPackage = (pkg: Package, owner: string, options: {
  readonly prefix: string
  readonly extension: string
  readonly type: string
  readonly contentType: string
  readonly package: Package
}): readonly [Package, string] => {
  const path = freePath(pkg, options.prefix, options.extension)
  const withPart = setPart(ensureDefaultType(pkg, options.extension, options.contentType), path, {
    package: options.package
  })
  return addRelationship(withPart, owner, {
    Type: `${officeRels}/${options.type}`,
    Target: relativeTarget(owner, path)
  })
}

/**
 * Returns the first path of the form `<prefix><n>.<extension>` that is not taken.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const freePath = (pkg: Package, prefix: string, extension = "xml"): string => {
  let n = 1
  while (pkg.parts.has(`${prefix}${n}.${extension}`)) n++
  return `${prefix}${n}.${extension}`
}

const reachable = (pkg: Package): ReadonlySet<string> => {
  const seen = new Set<string>()
  const visit = (owner: string): void => {
    for (const { path } of relationships(pkg, owner)) {
      if (seen.has(path)) continue
      seen.add(path)
      visit(path)
    }
  }
  visit("")
  return seen
}

/**
 * Unlinks parts from `owner`, and removes every part that nothing links to any more.
 *
 * **Details**
 *
 * Parts that were already unreachable are kept, as the library did not orphan them.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const unlink = (pkg: Package, owner: string, paths: ReadonlyArray<string>): Package => {
  const rels = getXml(pkg, relsPath(owner))
  if (rels === undefined || paths.length === 0) return pkg
  const unlinked = setXml(
    pkg,
    relsPath(owner),
    withChildren(
      rels,
      Arr.filter(
        childrenNamed(rels, "Relationship"),
        (rel) => rel.attributes.TargetMode === "External" || !Arr.contains(paths, toRelationship(owner)(rel).path)
      )
    )
  )
  const after = reachable(unlinked)
  const removed = Arr.filter(Arr.fromIterable(reachable(pkg)), (path) => !after.has(path))
  const parts = new Map(unlinked.parts)
  for (const path of removed) {
    parts.delete(path)
    parts.delete(relsPath(path))
  }
  const types = getXml(pkg, contentTypes)!
  return setXml(
    { parts },
    contentTypes,
    withChildren(
      types,
      Arr.filter(
        types.children,
        (node) => typeof node === "string" || !Arr.contains(removed, Str.slice(1)(node.attributes.PartName ?? ""))
      )
    )
  )
}

const parsePart = (path: string, bytes: Uint8Array): Effect.Effect<Xml.Element, OfficeError> =>
  Effect.map(parse(path, bytes), toTransitional)

/**
 * Parses parts, so that the pure functions can read and edit them.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const parseParts = Effect.fnUntraced(function*(pkg: Package, paths: ReadonlyArray<string>) {
  const parts = new Map(pkg.parts)
  for (const path of paths) {
    const part = parts.get(path)
    if (part?.bytes === undefined) {
      return yield* OfficeError.make({
        reason: MissingPart.make({ path, message: `${path} is not in the archive` })
      })
    }
    if (part.xml !== undefined) continue
    const xml = yield* parsePart(path, part.bytes)
    parts.set(path, { bytes: part.bytes, xml, source: xml })
  }
  const parsed: Package = { parts }
  return parsed
})

const strictMarker = new TextEncoder().encode("purl.oclc.org/ooxml/")

const mentionsStrict = (bytes: Uint8Array): boolean => {
  const first = strictMarker[0]!
  for (let at = bytes.indexOf(first); at !== -1; at = bytes.indexOf(first, at + 1)) {
    let matched = 1
    while (matched < strictMarker.length && bytes[at + matched] === strictMarker[matched]) matched++
    if (matched === strictMarker.length) return true
  }
  return false
}

/** Parses every strict part, so that they are all written in the transitional form that edits are made in. */
const convertStrict = Effect.fnUntraced(function*(pkg: Package) {
  const parts = new Map(pkg.parts)
  for (const [path, { bytes }] of pkg.parts) {
    if (bytes === undefined || !/\.(xml|rels)$/i.test(path) || !mentionsStrict(bytes)) continue
    const converted = yield* Effect.option(parsePart(path, bytes))
    // A part that cannot be read only fails the files that need it
    if (Option.isSome(converted)) parts.set(path, { bytes, xml: converted.value })
  }
  const converted: Package = { parts }
  return converted
})

/**
 * Reads a package, and parses its content types and relationships.
 *
 * **Details**
 *
 * A package in the "Strict Open XML" form is converted to the transitional form that
 * Office saves by default, and is written in that form.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode = Effect.fnUntraced(function*(bytes: Uint8Array) {
  const entries = yield* readZipFiles(bytes)
  const parts: ReadonlyArray<readonly [string, Part]> = Arr.map(entries, ([path, data]) => [path, { bytes: data }])
  const pkg: Package = { parts: new Map(parts) }
  const rels = Arr.filter(Arr.fromIterable(pkg.parts.keys()), Str.endsWith(".rels"))
  const main = pkg.parts.get(relsPath(""))?.bytes
  const isStrict = main !== undefined && mentionsStrict(main)
  return yield* parseParts(isStrict ? yield* convertStrict(pkg) : pkg, [contentTypes, ...rels])
})

/**
 * Writes a package as a zip archive.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode: (pkg: Package) => Effect.Effect<Uint8Array, OfficeError> = Effect.fnUntraced(
  function*(pkg: Package) {
    // Some readers recognize the format by its first entry
    const [types, others] = [
      pkg.parts.get(contentTypes)!,
      Arr.filter([...pkg.parts], ([path]) => path !== contentTypes)
    ]
    const entries: Array<Zip.ContentEntry> = []
    for (const [path, part] of [[contentTypes, types] as const, ...others]) {
      const content = part.package !== undefined
        ? yield* encode(part.package)
        : part.xml === undefined || part.xml === part.source
        ? part.bytes ?? new Uint8Array()
        : yield* print(path, part.xml)
      entries.push(Zip.file(path, content))
    }
    return yield* writeZipFiles(entries)
  }
)
