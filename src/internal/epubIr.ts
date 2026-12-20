import * as Arr from "effect/Array"
import * as Epub from "../Epub.ts"
import { type IrBlock, type IrDocument, type IrInline, makeDocument, plainText } from "./document.ts"
import { readHtml, writeHtml } from "./html.ts"
import { tryInspectImage } from "./images.ts"

export interface EpubOptions {
  readonly title?: string | undefined
  readonly author?: string | undefined
  readonly language?: string | undefined
}

const rewriteImageAssets = (
  inlines: ReadonlyArray<IrInline>,
  assets: Array<Epub.Asset>,
  seen: Map<string, string>
): ReadonlyArray<IrInline> =>
  Arr.map(inlines, (node): IrInline => {
    switch (node._tag) {
      case "Image": {
        if (node.bytes === undefined) return node
        const info = tryInspectImage(node.bytes)
        if (info === undefined) return node
        let target = seen.get(node.url)
        if (target === undefined) {
          target = `images/image-${assets.length + 1}.${info.extension}`
          seen.set(node.url, target)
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
        return { _tag: node._tag, children: rewriteImageAssets(node.children, assets, seen) }
      case "Link":
        return { ...node, children: rewriteImageAssets(node.children, assets, seen) }
      default:
        return node
    }
  })

const rewriteBlockAssets = (
  blocks: ReadonlyArray<IrBlock>,
  assets: Array<Epub.Asset>,
  seen: Map<string, string>
): ReadonlyArray<IrBlock> =>
  Arr.map(blocks, (block): IrBlock => {
    switch (block._tag) {
      case "Heading":
        return { ...block, children: rewriteImageAssets(block.children, assets, seen) }
      case "Paragraph":
        return { ...block, children: rewriteImageAssets(block.children, assets, seen) }
      case "Blockquote":
        return { ...block, blocks: rewriteBlockAssets(block.blocks, assets, seen) }
      case "List":
        return { ...block, items: Arr.map(block.items, (item) => rewriteBlockAssets(item, assets, seen)) }
      case "Table":
        return {
          ...block,
          headers: Arr.map(block.headers, (c) => rewriteImageAssets(c, assets, seen)),
          rows: Arr.map(block.rows, (r) => Arr.map(r, (c) => rewriteImageAssets(c, assets, seen)))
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
  let book = Epub.empty.pipe(
    Epub.setMetadata({
      title: bookTitle,
      ...(bookAuthor === undefined ? {} : { author: bookAuthor }),
      ...(options?.language === undefined ? {} : { language: options.language })
    }),
    Epub.append(chapters)
  )
  for (const asset of assets) book = Epub.addAsset(book, asset)
  return book
}

export const readEpub = (book: Epub.Book): IrDocument => {
  const blocks: Array<IrBlock> = []
  const visit = (chapters: ReadonlyArray<Epub.Chapter>): void => {
    for (const ch of chapters) {
      const parsed = readHtml(ch.html)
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
    ...(book.metadata.author === undefined ? {} : { author: book.metadata.author })
  })
}
