import * as Arr from "effect/Array"
import * as Str from "effect/String"
import * as Document from "../Document.ts"
import * as Epub from "../Epub.ts"
import { type IrBlock, type IrDocument, type IrInline, makeDocument, plainText } from "./document.ts"
import { readHtml, writeHtml } from "./html.ts"
import { tryInspectImage } from "./images.ts"

export interface EpubOptions {
  readonly title?: string | undefined
  readonly author?: string | undefined
  readonly language?: string | undefined
}

const bytesEqual = (a: Uint8Array, b: Uint8Array): boolean => {
  if (a.length !== b.length) return false
  for (let i = 0; i < a.length; i++) {
    if (a[i] !== b[i]) return false
  }
  return true
}

const rewriteImageAssets = (
  inlines: ReadonlyArray<IrInline>,
  assets: Array<Epub.Asset>,
  seenBySize: Map<string, Array<{ readonly bytes: Uint8Array; readonly path: string }>>
): ReadonlyArray<IrInline> =>
  Arr.map(inlines, (node): IrInline => {
    switch (node._tag) {
      case "Image": {
        if (node.bytes === undefined) return node
        const info = tryInspectImage(node.bytes)
        if (info === undefined) return node
        const bucketKey = `${info.extension}:${node.bytes.length}`
        let bucket = seenBySize.get(bucketKey)
        if (bucket === undefined) {
          bucket = []
          seenBySize.set(bucketKey, bucket)
        }
        let target: string | undefined = undefined
        for (const entry of bucket) {
          if (bytesEqual(entry.bytes, node.bytes)) {
            target = entry.path
            break
          }
        }
        if (target === undefined) {
          target = `images/image-${assets.length + 1}.${info.extension}`
          bucket.push({ bytes: node.bytes, path: target })
          assets.push({ path: target, mediaType: info.contentType, bytes: node.bytes })
        }
        return { ...node, url: target }
      }
      case "Strong":
      case "Emphasis":
      case "Underline":
      case "Strike":
      case "Superscript":
      case "Subscript":
        return { _tag: node._tag, children: rewriteImageAssets(node.children, assets, seenBySize) }
      case "Link":
      case "Footnote":
        return { ...node, children: rewriteImageAssets(node.children, assets, seenBySize) }
      default:
        return node
    }
  })

const rewriteBlockAssets = (
  blocks: ReadonlyArray<IrBlock>,
  assets: Array<Epub.Asset>,
  seenBySize: Map<string, Array<{ readonly bytes: Uint8Array; readonly path: string }>>
): ReadonlyArray<IrBlock> =>
  Arr.map(blocks, (block): IrBlock => {
    switch (block._tag) {
      case "Heading":
        return { ...block, children: rewriteImageAssets(block.children, assets, seenBySize) }
      case "Paragraph":
        return { ...block, children: rewriteImageAssets(block.children, assets, seenBySize) }
      case "Blockquote":
        return { ...block, blocks: rewriteBlockAssets(block.blocks, assets, seenBySize) }
      case "List":
        return { ...block, items: Arr.map(block.items, (item) => rewriteBlockAssets(item, assets, seenBySize)) }
      case "Table":
        return {
          ...block,
          headers: Arr.map(block.headers, (c) => rewriteBlockAssets(c, assets, seenBySize)),
          rows: Arr.map(block.rows, (r) => Arr.map(r, (c) => rewriteBlockAssets(c, assets, seenBySize)))
        }
      default:
        return block
    }
  })

export const writeEpub = (ir: IrDocument, options?: EpubOptions): Epub.Book => {
  const assets: Array<Epub.Asset> = []
  const blocks = rewriteBlockAssets(ir.blocks, assets, new Map())
  const firstHeading = Arr.filter(blocks, (b) => b._tag === "Heading")[0]
  const bookTitle = options?.title ??
    ir.metadata?.title ??
    (firstHeading?._tag === "Heading" ? plainText(firstHeading.children) : "Untitled")

  // Split into chapters at H1/H2 boundaries when more than one heading exists
  const headingCount = Arr.filter(blocks, (b) => b._tag === "Heading" && b.level <= 2).length
  const chapters: Array<Epub.Chapter> = []

  if (headingCount <= 1) {
    chapters.push(Epub.chapter(bookTitle, writeHtml(makeDocument(blocks))))
  } else {
    let curTitle = bookTitle
    let curBlocks: Array<IrBlock> = []
    for (const block of blocks) {
      if (block._tag === "Heading" && block.level <= 2 && curBlocks.length > 0) {
        chapters.push(Epub.chapter(curTitle, writeHtml(makeDocument(curBlocks))))
        curTitle = plainText(block.children) || bookTitle
        curBlocks = [block]
      } else {
        if (curBlocks.length === 0 && block._tag === "Heading") {
          curTitle = plainText(block.children) || bookTitle
        }
        curBlocks.push(block)
      }
    }
    if (curBlocks.length > 0) {
      chapters.push(Epub.chapter(curTitle, writeHtml(makeDocument(curBlocks))))
    }
  }

  const bookAuthor = options?.author ?? ir.metadata?.author
  const bookLanguage = options?.language ?? ir.metadata?.language
  let book = Epub.empty.pipe(
    Epub.setMetadata({
      title: bookTitle,
      ...(bookAuthor === undefined ? {} : { author: bookAuthor }),
      ...(bookLanguage === undefined ? {} : { language: bookLanguage }),
      ...(ir.metadata?.description === undefined ? {} : { description: ir.metadata.description }),
      ...(ir.metadata?.keywords === undefined ? {} : { subjects: ir.metadata.keywords })
    }),
    Epub.append(chapters)
  )
  for (const asset of assets) book = Epub.addAsset(book, asset)
  return book
}

const normalizeArchivePath = (raw: string): string => {
  const parts: Array<string> = []
  for (const seg of Str.split("/")(Str.replaceAll("\\", "/")(raw))) {
    if (seg.length === 0 || seg === ".") continue
    if (seg === "..") {
      if (parts.length > 0) parts.pop()
    } else {
      parts.push(seg)
    }
  }
  return Arr.join(parts, "/")
}

const resolveAssetUrl = (raw: string, baseFile?: string): string => {
  const noQuery = Str.split(/[?#]/)(raw)[0] ?? raw
  let decoded = noQuery
  try {
    decoded = decodeURIComponent(noQuery)
  } catch {
    decoded = noQuery
  }
  const normalizedRaw = Str.replaceAll("\\", "/")(decoded)
  if (
    baseFile !== undefined &&
    baseFile.length > 0 &&
    !Str.startsWith("/")(normalizedRaw) &&
    !/^[a-z][a-z0-9+.-]*:/i.test(normalizedRaw)
  ) {
    const baseDir = Arr.join(Arr.dropRight(Str.split("/")(Str.replaceAll("\\", "/")(baseFile)), 1), "/")
    return normalizeArchivePath(baseDir.length > 0 ? `${baseDir}/${normalizedRaw}` : normalizedRaw)
  }
  return normalizeArchivePath(normalizedRaw)
}

export const readEpub = (book: Epub.Book): IrDocument => {
  const assetByPath = new Map<string, Epub.Asset>()
  for (const asset of book.assets) {
    const norm = normalizeArchivePath(asset.path)
    assetByPath.set(norm, asset)
    const lower = Str.toLowerCase(norm)
    if (!assetByPath.has(lower)) assetByPath.set(lower, asset)
  }

  const lookupAsset = (path: string): Epub.Asset | undefined =>
    assetByPath.get(path) ?? assetByPath.get(Str.toLowerCase(path))

  const resolveChapterAssets = (doc: IrDocument, chapterPath?: string): IrDocument =>
    assetByPath.size === 0
      ? doc
      : Document.mapInlines(doc, (node) => {
        if (node._tag !== "Image" || node.bytes !== undefined) return node
        const asset = (chapterPath === undefined ? undefined : lookupAsset(resolveAssetUrl(node.url, chapterPath))) ??
          lookupAsset(resolveAssetUrl(node.url))
        return asset === undefined ? node : { ...node, bytes: asset.bytes, mimeType: asset.mediaType }
      })

  const blocks: Array<IrBlock> = []
  const visit = (chapters: ReadonlyArray<Epub.Chapter>): void => {
    for (const ch of chapters) {
      const parsed = resolveChapterAssets(readHtml(ch.html), ch.path)
      if (parsed.blocks.length > 0) {
        if (blocks.length > 0) blocks.push({ _tag: "Rule" })
        for (const b of parsed.blocks) blocks.push(b)
      }
      if (ch.children !== undefined && ch.children.length > 0) {
        visit(ch.children)
      }
    }
  }
  visit(book.chapters)
  return makeDocument(blocks, {
    title: book.metadata.title,
    ...(book.metadata.author === undefined ? {} : { author: book.metadata.author }),
    ...(book.metadata.language.length > 0 ? { language: book.metadata.language } : {}),
    ...(book.metadata.description === undefined ? {} : { description: book.metadata.description }),
    ...(book.metadata.subjects === undefined || book.metadata.subjects.length === 0
      ? {}
      : { keywords: book.metadata.subjects })
  })
}
