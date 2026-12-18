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
import * as Pipeable from "effect/Pipeable"
import * as Stream from "effect/Stream"
import * as Str from "effect/String"
import { child, childrenNamed, descendants, el, ownText, parse, print } from "./internal/xml.ts"
import { InvalidArchive, MissingPart, OfficeError } from "./OfficeError.ts"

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
}

/**
 * One XHTML chapter in an EPUB spine.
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
 * Creates a chapter from a title and HTML body fragment.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const chapter = (title: string, html: string, id?: string): Chapter => ({
  _tag: "Chapter",
  ...(id === undefined ? {} : { id }),
  title,
  html
})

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

// -- Helpers ----------------------------------------------------------------

const utf8Decode = new TextDecoder()
const utf8Encode = new TextEncoder()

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

const escapeXml = (text: string): string =>
  pipe(
    text,
    Str.replaceAll("&", "&amp;"),
    Str.replaceAll("<", "&lt;"),
    Str.replaceAll(">", "&gt;"),
    Str.replaceAll("\"", "&quot;")
  )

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
    const entries = yield* Stream.make(bytes).pipe(
      Stream.pipeThroughChannel(Zip.decode()),
      Stream.filter((entry) => entry.header.type === "File"),
      Stream.mapEffect((entry) =>
        entry.body.pipe(
          Stream.runCollect,
          Effect.map((chunks): readonly [string, Uint8Array] => [entry.header.path, concatBytes(chunks)])
        )
      ),
      Stream.runCollect,
      Effect.mapError(invalidArchive)
    )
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
      const found = Arr.filter(
        descendants(metaEl, `dc:${local}`).length > 0 ? descendants(metaEl, `dc:${local}`) : descendants(metaEl, local),
        () => true
      )[0]
      const value = Str.trim(ownText(found))
      return value.length > 0 ? value : undefined
    }
    const author = metaText("creator")
    const metadata: Metadata = {
      title: metaText("title") ?? "Untitled",
      ...(author === undefined ? {} : { author }),
      language: metaText("language") ?? "en",
      identifier: metaText("identifier") ?? "urn:uuid:effect-office-book"
    }

    const manifestEl = child(opfXml, "manifest")
    const manifest = new Map<
      string,
      { readonly href: string; readonly mediaType: string; readonly properties: string }
    >()
    if (manifestEl !== undefined) {
      for (const item of childrenNamed(manifestEl, "item")) {
        const id = item.attributes.id
        const href = item.attributes.href
        if (id !== undefined && href !== undefined) {
          manifest.set(id, {
            href,
            mediaType: item.attributes["media-type"] ?? "application/octet-stream",
            properties: item.attributes.properties ?? ""
          })
        }
      }
    }

    const spineEl = child(opfXml, "spine")
    const spineIds = new Set<string>()
    const chapters: Array<Chapter> = []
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
        const parsed = extractBodyHtml(utf8Decode.decode(raw))
        chapters.push(chapter(parsed.title ?? `Chapter ${idx}`, parsed.body, idref))
        idx++
      }
    }

    const assets: Array<Asset> = []
    for (const [id, item] of manifest) {
      if (spineIds.has(id) || Str.includes("nav")(item.properties)) continue
      const fullPath = resolveRelative(opfPath, item.href)
      const raw = files.get(fullPath)
      if (raw !== undefined) {
        assets.push({
          path: stripPrefix(fullPath, opfDir),
          mediaType: item.mediaType,
          bytes: raw
        })
      }
    }

    return make(metadata, chapters, assets)
  }
)

// -- Encode -----------------------------------------------------------------

/**
 * Serializes an EPUB 3 `Book` into a zip archive.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode: (self: Book) => Effect.Effect<Uint8Array, OfficeError> = Effect.fn("Epub.encode")(
  function*(self: Book) {
    const opfPath = "OEBPS/content.opf"
    const chapterSpecs = Arr.map(self.chapters, (ch, idx) => {
      const id = ch.id ?? `chapter-${idx + 1}`
      const href = `chapter-${idx + 1}.xhtml`
      return { id, href, chapter: ch }
    })

    const containerXml = el("container", {
      version: "1.0",
      xmlns: "urn:oasis:names:tc:opendocument:xmlns:container"
    }, [
      el("rootfiles", {}, [
        el("rootfile", { "full-path": opfPath, "media-type": "application/oebps-package+xml" })
      ])
    ])

    const manifestItems = [
      el("item", { id: "nav", href: "nav.xhtml", "media-type": "application/xhtml+xml", properties: "nav" }),
      ...Arr.map(chapterSpecs, ({ href, id }) => el("item", { id, href, "media-type": "application/xhtml+xml" })),
      ...Arr.map(
        self.assets,
        (asset, idx) => el("item", { id: `asset-${idx + 1}`, href: asset.path, "media-type": asset.mediaType })
      )
    ]

    const metadataChildren = [
      el("dc:identifier", { id: "book-id" }, [self.metadata.identifier]),
      el("dc:title", {}, [self.metadata.title]),
      el("dc:language", {}, [self.metadata.language]),
      ...(self.metadata.author === undefined ? [] : [el("dc:creator", {}, [self.metadata.author])]),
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
      el("spine", {}, Arr.map(chapterSpecs, ({ id }) => el("itemref", { idref: id })))
    ])

    const navItems = Arr.join(
      Arr.map(
        chapterSpecs,
        ({ chapter: ch, href }) => `<li><a href="${escapeXml(href)}">${escapeXml(ch.title)}</a></li>`
      ),
      "\n"
    )
    const navXhtml = `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" xml:lang="${
  escapeXml(self.metadata.language)
}">
<head>
<meta charset="utf-8"/>
<title>${escapeXml(self.metadata.title)}</title>
</head>
<body>
<nav epub:type="toc" id="toc">
<h1>${escapeXml(self.metadata.title)}</h1>
<ol>
${navItems}
</ol>
</nav>
</body>
</html>
`

    const containerStr = yield* print("META-INF/container.xml", containerXml)
    const opfStr = yield* print(opfPath, opfXml)

    const zipEntries: Array<Zip.ContentEntry> = [
      // EPUB 3 requires `mimetype` as the first entry, stored uncompressed
      Zip.file("mimetype", utf8Encode.encode("application/epub+zip"), { method: "Store" }),
      Zip.file("META-INF/container.xml", utf8Encode.encode(containerStr)),
      Zip.file(opfPath, utf8Encode.encode(opfStr)),
      Zip.file("OEBPS/nav.xhtml", utf8Encode.encode(navXhtml))
    ]

    for (const { chapter: ch, href } of chapterSpecs) {
      const xhtml = `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" xml:lang="${escapeXml(self.metadata.language)}">
<head>
<meta charset="utf-8"/>
<title>${escapeXml(ch.title)}</title>
</head>
<body>
${toXhtmlBody(ch.html)}
</body>
</html>
`
      zipEntries.push(Zip.file(`OEBPS/${href}`, utf8Encode.encode(xhtml)))
    }

    for (const asset of self.assets) {
      zipEntries.push(Zip.file(`OEBPS/${asset.path}`, asset.bytes))
    }

    return yield* Stream.fromIterable(zipEntries).pipe(
      Stream.pipeThroughChannel(Zip.encode()),
      Stream.runCollect,
      Effect.mapBoth({ onFailure: invalidArchive, onSuccess: concatBytes })
    )
  }
)
