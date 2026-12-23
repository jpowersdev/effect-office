/**
 * Create, read, and edit EPUB 3 (`.epub`) e-books.
 *
 * A `Book` is an immutable value holding metadata, ordered XHTML chapters, and
 * media/style assets. Edit chapters with `append` and `flatMap`, and serialize
 * into a compliant EPUB 3 zip archive (with an uncompressed leading `mimetype`
 * entry, `META-INF/container.xml`, `OEBPS/content.opf`, and `OEBPS/nav.xhtml`).
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Zip from "effect/encoding/Zip"
import { dual, pipe } from "effect/Function"
import * as Option from "effect/Option"
import * as Pipeable from "effect/Pipeable"
import * as Predicate from "effect/Predicate"
import * as Str from "effect/String"
import { escapeHtml } from "./internal/html.ts"
import { inspectImage } from "./internal/images.ts"
import { utf8Decode, utf8Encode } from "./internal/text.ts"
import { child, childrenNamed, descendants, el, ownText, parse, print } from "./internal/xml.ts"
import { readZipFiles, writeZipFiles } from "./internal/zip.ts"
import { MissingPart, OfficeError } from "./OfficeError.ts"

/**
 * Bibliographic metadata stored in the OPF `<metadata>` element.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Metadata {
  readonly title: string
  readonly author?: string | undefined
  readonly language: string
  readonly identifier: string
  readonly publisher?: string | undefined
  readonly description?: string | undefined
  readonly subjects?: ReadonlyArray<string> | undefined
  readonly rights?: string | undefined
  readonly date?: string | undefined
}

/**
 * One XHTML chapter in an EPUB spine, optionally containing nested child
 * chapters for a hierarchical table of contents.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Chapter {
  readonly _tag: "Chapter"
  readonly id?: string | undefined
  readonly title: string
  readonly html: string
  readonly path?: string | undefined
  readonly children?: ReadonlyArray<Chapter> | undefined
}

/**
 * A binary or text asset bundled inside the EPUB (images, stylesheets, fonts).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Asset {
  readonly path: string
  readonly mediaType: string
  readonly bytes: Uint8Array
  readonly properties?: string | undefined
}

/**
 * An immutable EPUB 3 book.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Book extends Pipeable.Pipeable {
  readonly _tag: "Book"
  readonly metadata: Metadata
  readonly chapters: ReadonlyArray<Chapter>
  readonly assets: ReadonlyArray<Asset>
}

const make = (
  metadata: Metadata,
  chapters: ReadonlyArray<Chapter>,
  assets: ReadonlyArray<Asset>
): Book => ({
  _tag: "Book",
  metadata,
  chapters,
  assets,
  pipe() {
    return Pipeable.pipeArguments(this, arguments)
  }
})

/**
 * An empty EPUB book with default metadata.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: Book = make(
  { title: "Untitled", language: "en", identifier: "urn:uuid:effect-office-book" },
  [],
  []
)

/**
 * Creates a chapter from a title, HTML body fragment, optional id, and optional
 * nested sub-chapters.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const chapter = (
  title: string,
  html: string,
  id?: string,
  children?: ReadonlyArray<Chapter>
): Chapter => ({
  _tag: "Chapter",
  ...(id === undefined ? {} : { id }),
  title,
  html,
  ...(children !== undefined && children.length > 0 ? { children } : {})
})

/**
 * Reads metadata from an EPUB book.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const metadata = (self: Book): Metadata => self.metadata

/**
 * Updates metadata on an EPUB book.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const setMetadata: {
  (metadata: Partial<Metadata>): (self: Book) => Book
  (self: Book, metadata: Partial<Metadata>): Book
} = dual(
  2,
  (self: Book, metadata: Partial<Metadata>): Book => make({ ...self.metadata, ...metadata }, self.chapters, self.assets)
)

/**
 * Appends chapters to the end of an EPUB book.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (chapters: ReadonlyArray<Chapter>): (self: Book) => Book
  (self: Book, chapters: ReadonlyArray<Chapter>): Book
} = dual(
  2,
  (self: Book, chapters: ReadonlyArray<Chapter>): Book =>
    make(self.metadata, [...self.chapters, ...chapters], self.assets)
)

/**
 * Replaces each chapter with the chapters returned by `f`.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const flatMap: {
  (f: (chapter: Chapter) => ReadonlyArray<Chapter>): (self: Book) => Book
  (self: Book, f: (chapter: Chapter) => ReadonlyArray<Chapter>): Book
} = dual(
  2,
  (self: Book, f: (chapter: Chapter) => ReadonlyArray<Chapter>): Book =>
    make(self.metadata, Arr.flatMap(self.chapters, f), self.assets)
)

/**
 * Adds or replaces an asset (such as an image or stylesheet) by its relative
 * path inside `OEBPS/`.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const addAsset: {
  (asset: Asset): (self: Book) => Book
  (self: Book, asset: Asset): Book
} = dual(2, (self: Book, asset: Asset): Book =>
  make(
    self.metadata,
    self.chapters,
    [...Arr.filter(self.assets, (a) => a.path !== asset.path), asset]
  ))

/**
 * Sets the EPUB cover image (`properties="cover-image"` and EPUB 2 `<meta name="cover">`).
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const setCover: {
  (bytes: Uint8Array, mediaType?: string): (self: Book) => Book
  (self: Book, bytes: Uint8Array, mediaType?: string): Book
} = dual(
  (args) => Predicate.isTagged(args[0], "Book"),
  (self: Book, bytes: Uint8Array, mediaType?: string): Book => {
    let resolvedType = mediaType
    let ext = "png"
    if (resolvedType === undefined) {
      try {
        const info = inspectImage(bytes)
        resolvedType = info.contentType
        ext = info.extension
      } catch {
        resolvedType = "image/png"
      }
    } else if (Str.includes("jpeg")(resolvedType) || Str.includes("jpg")(resolvedType)) {
      ext = "jpg"
    }
    const withoutOldCover = Arr.filter(
      self.assets,
      (a) => a.properties !== "cover-image" && a.path !== `images/cover.${ext}`
    )
    return make(self.metadata, self.chapters, [
      ...withoutOldCover,
      { path: `images/cover.${ext}`, mediaType: resolvedType, bytes, properties: "cover-image" }
    ])
  }
)

/**
 * Reads the EPUB cover image asset, if present.
 *
 * @stability experimental
 * @category accessors
 * @since 0.2.0
 */
export const cover = (self: Book): Asset | undefined =>
  Arr.filter(self.assets, (a) => a.properties !== undefined && Str.includes("cover-image")(a.properties))[0]

/**
 * Adds a CSS stylesheet asset that is automatically linked in every chapter XHTML `<head>`.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const addStylesheet: {
  (css: string, path?: string): (self: Book) => Book
  (self: Book, css: string, path?: string): Book
} = dual(
  (args) => typeof args[0] !== "string",
  (self: Book, css: string, path?: string): Book =>
    addAsset(self, { path: path ?? "styles/book.css", mediaType: "text/css", bytes: utf8Encode(css) })
)

const inferFontMediaType = (filename: string): string => {
  const lower = Str.toLowerCase(filename)
  if (Str.endsWith(".woff2")(lower)) return "font/woff2"
  if (Str.endsWith(".woff")(lower)) return "font/woff"
  if (Str.endsWith(".otf")(lower)) return "font/otf"
  return "font/ttf"
}

/**
 * Embeds a font asset (`woff2`, `woff`, `ttf`, or `otf`) inside the EPUB.
 *
 * @stability experimental
 * @category editing
 * @since 0.2.0
 */
export const addFont: {
  (bytes: Uint8Array, filename: string, mediaType?: string): (self: Book) => Book
  (self: Book, bytes: Uint8Array, filename: string, mediaType?: string): Book
} = dual(
  (args) => Predicate.isTagged(args[0], "Book"),
  (self: Book, bytes: Uint8Array, filename: string, mediaType?: string): Book =>
    addAsset(self, {
      path: Str.includes("/")(filename) ? filename : `fonts/${filename}`,
      mediaType: mediaType ?? inferFontMediaType(filename),
      bytes
    })
)

// -- Helpers ----------------------------------------------------------------

// Make common HTML void tags XHTML-well-formed (`<br>` -> `<br/>`, `<hr>` -> `<hr/>`, `<img ...>` -> `<img .../>`)
const toXhtmlBody = (html: string): string =>
  pipe(
    html,
    Str.replace(/<(br|hr)(\s[^>]*)?(?<!\/)>/gi, "<$1$2/>"),
    Str.replace(/<img(\s[^>]*?)(?<!\/)>/gi, "<img$1/>")
  )

const resolveRelative = (baseFile: string, href: string): string => {
  const cleanHref = Str.split("#")(href)[0]!
  return decodeURIComponent(Str.slice(1)(new URL(cleanHref, `file:///${baseFile}`).pathname))
}

const stripPrefix = (path: string, prefix: string): string =>
  prefix.length > 0 && Str.startsWith(prefix)(path) ? Str.slice(prefix.length)(path) : path

const extractBodyHtml = (xhtml: string): { readonly title: string | undefined; readonly body: string } => {
  const titleMatch = /<title[^>]*>([\s\S]*?)<\/title>/i.exec(xhtml)
  const title = titleMatch === null ? undefined : Str.trim(titleMatch[1]!)
  const bodyMatch = /<body[^>]*>([\s\S]*?)<\/body>/i.exec(xhtml)
  const body = Str.trim(bodyMatch === null ? xhtml : bodyMatch[1]!)
  return { title: title !== undefined && title.length > 0 ? title : undefined, body }
}

// -- Decode -----------------------------------------------------------------

/**
 * Reads an EPUB archive into an immutable `Book`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode: (bytes: Uint8Array) => Effect.Effect<Book, OfficeError> = Effect.fn("Epub.decode")(
  function*(bytes: Uint8Array) {
    const entries = yield* readZipFiles(bytes)
    const files = new Map(entries)

    const containerBytes = files.get("META-INF/container.xml")
    if (containerBytes === undefined) {
      return yield* OfficeError.make({
        reason: MissingPart.make({ path: "META-INF/container.xml", message: "EPUB is missing META-INF/container.xml" })
      })
    }
    const containerXml = yield* parse("META-INF/container.xml", containerBytes)
    const rootfile = descendants(containerXml, "rootfile")[0]
    const opfPath = rootfile?.attributes["full-path"]
    if (opfPath === undefined) {
      return yield* OfficeError.make({
        reason: MissingPart.make({ path: "content.opf", message: "EPUB container.xml has no rootfile full-path" })
      })
    }

    const opfBytes = files.get(opfPath)
    if (opfBytes === undefined) {
      return yield* OfficeError.make({
        reason: MissingPart.make({ path: opfPath, message: `${opfPath} is missing from EPUB archive` })
      })
    }
    const opfXml = yield* parse(opfPath, opfBytes)
    const opfDir = Str.includes("/")(opfPath)
      ? `${Arr.join(Arr.dropRight(Str.split("/")(opfPath), 1), "/")}/`
      : ""

    const metaEl = child(opfXml, "metadata")
    const metaText = (local: string): string | undefined => {
      if (metaEl === undefined) return undefined
      const found = descendants(metaEl, `dc:${local}`)[0] ?? descendants(metaEl, local)[0]
      const value = Str.trim(ownText(found))
      return value.length > 0 ? value : undefined
    }
    const subjects = metaEl === undefined
      ? []
      : Arr.filter(
        Arr.map(
          [...descendants(metaEl, "dc:subject"), ...descendants(metaEl, "subject")],
          (s) => Str.trim(ownText(s))
        ),
        Str.isNonEmpty
      )
    const author = metaText("creator")
    const publisher = metaText("publisher")
    const description = metaText("description")
    const rights = metaText("rights")
    const date = metaText("date")
    const metadata: Metadata = {
      title: metaText("title") ?? "Untitled",
      ...(author === undefined ? {} : { author }),
      language: metaText("language") ?? "en",
      identifier: metaText("identifier") ?? "urn:uuid:effect-office-book",
      ...(publisher === undefined ? {} : { publisher }),
      ...(description === undefined ? {} : { description }),
      ...(subjects.length === 0 ? {} : { subjects: Arr.dedupe(subjects) }),
      ...(rights === undefined ? {} : { rights }),
      ...(date === undefined ? {} : { date })
    }

    const coverMetaId = metaEl === undefined
      ? undefined
      : Arr.filter(descendants(metaEl, "meta"), (m) => m.attributes.name === "cover")[0]?.attributes.content

    const manifestEl = child(opfXml, "manifest")
    const manifest = new Map<
      string,
      { readonly href: string; readonly mediaType: string; readonly properties: string }
    >()
    let navPath: string | undefined
    if (manifestEl !== undefined) {
      for (const item of childrenNamed(manifestEl, "item")) {
        const id = item.attributes.id
        const href = item.attributes.href
        if (id !== undefined && href !== undefined) {
          const properties = item.attributes.properties ?? ""
          manifest.set(id, {
            href,
            mediaType: item.attributes["media-type"] ?? "application/octet-stream",
            properties
          })
          if (Str.includes("nav")(properties)) navPath = resolveRelative(opfPath, href)
        }
      }
    }

    const spineEl = child(opfXml, "spine")
    const spineIds = new Set<string>()
    const byFullPath = new Map<string, Chapter>()
    const flatChapters: Array<Chapter> = []
    if (spineEl !== undefined) {
      let idx = 1
      for (const ref of childrenNamed(spineEl, "itemref")) {
        const idref = ref.attributes.idref
        if (idref === undefined) continue
        spineIds.add(idref)
        const item = manifest.get(idref)
        if (item === undefined) continue
        const fullPath = resolveRelative(opfPath, item.href)
        const raw = files.get(fullPath)
        if (raw === undefined) continue
        const parsed = extractBodyHtml(utf8Decode(raw))
        const ch: Chapter = {
          ...chapter(parsed.title ?? `Chapter ${idx}`, parsed.body, idref),
          path: stripPrefix(fullPath, opfDir)
        }
        flatChapters.push(ch)
        byFullPath.set(fullPath, ch)
        idx++
      }
    }

    // Reconstruct hierarchical chapter tree from nav.xhtml if nested <ol> exists
    let chapters: ReadonlyArray<Chapter> = flatChapters
    if (navPath !== undefined) {
      const navBytes = files.get(navPath)
      if (navBytes !== undefined) {
        const navXml = yield* Effect.option(parse(navPath, navBytes))
        if (Option.isSome(navXml)) {
          const tocNav = Arr.filter(
            descendants(navXml.value, "nav"),
            (n) => n.attributes["epub:type"] === "toc" || n.attributes.id === "toc"
          )[0]
          const topOl = tocNav === undefined ? undefined : child(tocNav, "ol")
          const hasNested = topOl !== undefined && descendants(topOl, "ol").length > 0
          if (topOl !== undefined && hasNested) {
            const seen = new Set<string>()
            const walkOl = (olEl: typeof topOl): ReadonlyArray<Chapter> =>
              Arr.flatMap(childrenNamed(olEl, "li"), (li): ReadonlyArray<Chapter> => {
                const a = child(li, "a")
                const href = a?.attributes.href
                if (href === undefined) return []
                const resolved = resolveRelative(navPath, href)
                const base = byFullPath.get(resolved)
                if (base === undefined || seen.has(resolved)) return []
                seen.add(resolved)
                const subOl = child(li, "ol")
                const kids = subOl === undefined ? [] : walkOl(subOl)
                return [kids.length > 0 ? { ...base, children: kids } : base]
              })
            const tree = walkOl(topOl)
            if (tree.length > 0 && seen.size === flatChapters.length) {
              chapters = tree
            }
          }
        }
      }
    }

    const assets: Array<Asset> = []
    for (const [id, item] of manifest) {
      if (
        spineIds.has(id) ||
        Str.includes("nav")(item.properties) ||
        item.mediaType === "application/x-dtbncx+xml"
      ) {
        continue
      }
      const fullPath = resolveRelative(opfPath, item.href)
      const raw = files.get(fullPath)
      if (raw !== undefined) {
        const isCover = Str.includes("cover-image")(item.properties) || id === coverMetaId
        const properties = isCover ? "cover-image" : item.properties.length > 0 ? item.properties : undefined
        assets.push({
          path: stripPrefix(fullPath, opfDir),
          mediaType: item.mediaType,
          bytes: raw,
          ...(properties === undefined ? {} : { properties })
        })
      }
    }

    return make(metadata, chapters, assets)
  }
)

// -- Encode -----------------------------------------------------------------

interface ChapterSpec {
  readonly id: string
  readonly href: string
  readonly chapter: Chapter
  readonly children: ReadonlyArray<ChapterSpec>
}

const buildChapterSpecs = (chapters: ReadonlyArray<Chapter>): {
  readonly tree: ReadonlyArray<ChapterSpec>
  readonly flat: ReadonlyArray<ChapterSpec>
} => {
  const flat: Array<ChapterSpec> = []
  const visit = (list: ReadonlyArray<Chapter>): ReadonlyArray<ChapterSpec> =>
    Arr.map(list, (ch): ChapterSpec => {
      const idx = flat.length + 1
      const id = ch.id ?? `chapter-${idx}`
      const href = `chapter-${idx}.xhtml`
      const placeholder: ChapterSpec = { id, href, chapter: ch, children: [] }
      flat.push(placeholder)
      const kids = ch.children !== undefined && ch.children.length > 0 ? visit(ch.children) : []
      return { id, href, chapter: ch, children: kids }
    })
  const tree = visit(chapters)
  return { tree, flat }
}

const renderNavList = (specs: ReadonlyArray<ChapterSpec>): string =>
  Arr.join(
    Arr.map(specs, (spec) => {
      const inner = spec.children.length > 0 ? `\n<ol>\n${renderNavList(spec.children)}\n</ol>` : ""
      return `<li><a href="${escapeHtml(spec.href)}">${escapeHtml(spec.chapter.title)}</a>${inner}</li>`
    }),
    "\n"
  )

const maxChapterDepth = (specs: ReadonlyArray<ChapterSpec>): number =>
  Arr.reduce(
    specs,
    0,
    (max, spec) => Math.max(max, 1 + (spec.children.length > 0 ? maxChapterDepth(spec.children) : 0))
  )

const renderNcxNavPoints = (specs: ReadonlyArray<ChapterSpec>, counter: { next: number }): string =>
  Arr.join(
    Arr.map(specs, (spec) => {
      const order = counter.next++
      const kids = spec.children.length > 0 ? `\n${renderNcxNavPoints(spec.children, counter)}` : ""
      return `<navPoint id="navPoint-${order}" playOrder="${order}"><navLabel><text>${
        escapeHtml(spec.chapter.title)
      }</text></navLabel><content src="${escapeHtml(spec.href)}"/>${kids}</navPoint>`
    }),
    "\n"
  )

/**
 * Serializes an EPUB 3 `Book` (with EPUB 2 `toc.ncx` fallback) into a zip archive.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode: (self: Book) => Effect.Effect<Uint8Array, OfficeError> = Effect.fn("Epub.encode")(
  function*(self: Book) {
    const opfPath = "OEBPS/content.opf"
    const { flat: chapterSpecs, tree: chapterTree } = buildChapterSpecs(self.chapters)

    const containerXml = el("container", {
      version: "1.0",
      xmlns: "urn:oasis:names:tc:opendocument:xmlns:container"
    }, [
      el("rootfiles", {}, [
        el("rootfile", { "full-path": opfPath, "media-type": "application/oebps-package+xml" })
      ])
    ])

    let coverId: string | undefined
    const assetItems = Arr.map(self.assets, (asset, idx) => {
      const isCover = asset.properties !== undefined && Str.includes("cover-image")(asset.properties)
      const id = isCover ? "cover-image" : `asset-${idx + 1}`
      if (isCover) coverId = id
      return el("item", {
        id,
        href: asset.path,
        "media-type": asset.mediaType,
        ...(asset.properties !== undefined ? { properties: asset.properties } : {})
      })
    })

    const manifestItems = [
      el("item", { id: "nav", href: "nav.xhtml", "media-type": "application/xhtml+xml", properties: "nav" }),
      el("item", { id: "ncx", href: "toc.ncx", "media-type": "application/x-dtbncx+xml" }),
      ...Arr.map(chapterSpecs, ({ chapter, href, id }) =>
        el("item", {
          id,
          href,
          "media-type": "application/xhtml+xml",
          ...(/<math[\s>]/.test(chapter.html) ? { properties: "mathml" } : {})
        })),
      ...assetItems
    ]

    const metadataChildren = [
      el("dc:identifier", { id: "book-id" }, [self.metadata.identifier]),
      el("dc:title", {}, [self.metadata.title]),
      el("dc:language", {}, [self.metadata.language]),
      ...(self.metadata.author === undefined ? [] : [el("dc:creator", {}, [self.metadata.author])]),
      ...(self.metadata.publisher === undefined ? [] : [el("dc:publisher", {}, [self.metadata.publisher])]),
      ...(self.metadata.description === undefined ? [] : [el("dc:description", {}, [self.metadata.description])]),
      ...Arr.map(self.metadata.subjects ?? [], (subj) => el("dc:subject", {}, [subj])),
      ...(self.metadata.rights === undefined ? [] : [el("dc:rights", {}, [self.metadata.rights])]),
      ...(self.metadata.date === undefined ? [] : [el("dc:date", {}, [self.metadata.date])]),
      ...(coverId === undefined ? [] : [el("meta", { name: "cover", content: coverId })]),
      el("meta", { property: "dcterms:modified" }, ["2026-01-01T00:00:00Z"])
    ]

    const opfXml = el("package", {
      xmlns: "http://www.idpf.org/2007/opf",
      "xmlns:dc": "http://purl.org/dc/elements/1.1/",
      version: "3.0",
      "unique-identifier": "book-id"
    }, [
      el("metadata", {}, metadataChildren),
      el("manifest", {}, manifestItems),
      el("spine", { toc: "ncx" }, Arr.map(chapterSpecs, ({ id }) => el("itemref", { idref: id })))
    ])

    const navItems = renderNavList(chapterTree)
    const navXhtml = `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" xml:lang="${
  escapeHtml(self.metadata.language)
}">
<head>
<meta charset="utf-8"/>
<title>${escapeHtml(self.metadata.title)}</title>
</head>
<body>
<nav epub:type="toc" id="toc">
<h1>${escapeHtml(self.metadata.title)}</h1>
<ol>
${navItems}
</ol>
</nav>
</body>
</html>
`

    const tocNcx = `<?xml version="1.0" encoding="UTF-8"?>
<ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1">
<head>
<meta name="dtb:uid" content="${escapeHtml(self.metadata.identifier)}"/>
<meta name="dtb:depth" content="${Math.max(1, maxChapterDepth(chapterTree))}"/>
<meta name="dtb:totalPageCount" content="0"/>
<meta name="dtb:maxPageNumber" content="0"/>
</head>
<docTitle><text>${escapeHtml(self.metadata.title)}</text></docTitle>
<navMap>
${renderNcxNavPoints(chapterTree, { next: 1 })}
</navMap>
</ncx>
`

    const stylesheetLinks = Arr.join(
      Arr.map(
        Arr.filter(self.assets, (a) => a.mediaType === "text/css"),
        (css) => `<link rel="stylesheet" type="text/css" href="${escapeHtml(css.path)}"/>`
      ),
      "\n"
    )

    const containerStr = yield* print("META-INF/container.xml", containerXml)
    const opfStr = yield* print(opfPath, opfXml)

    const zipEntries: Array<Zip.ContentEntry> = [
      // EPUB 3 requires `mimetype` as the first entry, stored uncompressed
      Zip.file("mimetype", utf8Encode("application/epub+zip"), { method: "Store" }),
      Zip.file("META-INF/container.xml", utf8Encode(containerStr)),
      Zip.file(opfPath, utf8Encode(opfStr)),
      Zip.file("OEBPS/nav.xhtml", utf8Encode(navXhtml)),
      Zip.file("OEBPS/toc.ncx", utf8Encode(tocNcx))
    ]

    for (const { chapter: ch, href } of chapterSpecs) {
      const xhtml = `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" xml:lang="${escapeHtml(self.metadata.language)}">
<head>
<meta charset="utf-8"/>
<title>${escapeHtml(ch.title)}</title>
${stylesheetLinks}
</head>
<body>
${toXhtmlBody(ch.html)}
</body>
</html>
`
      zipEntries.push(Zip.file(`OEBPS/${href}`, utf8Encode(xhtml)))
    }

    for (const asset of self.assets) {
      zipEntries.push(Zip.file(`OEBPS/${asset.path}`, asset.bytes))
    }

    return yield* writeZipFiles(zipEntries)
  }
)
