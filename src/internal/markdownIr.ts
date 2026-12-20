import * as Arr from "effect/Array"
import * as Markdown from "../Markdown.ts"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import {
  flattenListItems,
  type IrBlock,
  type IrDocument,
  type IrInline,
  makeDocument,
  normalizeInlines
} from "./document.ts"

const fromMarkdownInlines = (inlines: ReadonlyArray<Markdown.Inline>): ReadonlyArray<IrInline> =>
  Arr.map(inlines, (node): IrInline => {
    switch (node._tag) {
      case "Text":
        return { _tag: "Text", text: node.text }
      case "Strong":
        return { _tag: "Strong", children: fromMarkdownInlines(node.children) }
      case "Emphasis":
        return { _tag: "Emphasis", children: fromMarkdownInlines(node.children) }
      case "Strike":
        return { _tag: "Strike", children: fromMarkdownInlines(node.children) }
      case "Code":
        return { _tag: "Code", code: node.code }
      case "Link":
        return { _tag: "Link", url: node.url, children: fromMarkdownInlines(node.children) }
      case "Image":
        return { _tag: "Image", url: node.url, alt: node.alt }
      case "Math":
        return { _tag: "Code", code: node.tex }
      case "FootnoteRef":
        return { _tag: "Text", text: `[${node.id}]` }
    }
  })

const fromMarkdownBlocks = (blocks: ReadonlyArray<Markdown.Block>): ReadonlyArray<IrBlock> =>
  Arr.map(blocks, (block): IrBlock => {
    switch (block._tag) {
      case "Heading":
        return { _tag: "Heading", level: block.level, children: fromMarkdownInlines(block.children) }
      case "Paragraph":
        return { _tag: "Paragraph", children: fromMarkdownInlines(block.children) }
      case "CodeBlock":
        return {
          _tag: "CodeBlock",
          ...(block.language === undefined ? {} : { language: block.language }),
          code: block.code
        }
      case "Blockquote":
        return { _tag: "Blockquote", blocks: fromMarkdownBlocks(block.blocks) }
      case "List":
        return {
          _tag: "List",
          ordered: block.ordered,
          items: Arr.map(block.items, (item): ReadonlyArray<IrBlock> => [
            { _tag: "Paragraph", children: fromMarkdownInlines(item) }
          ]),
          ...(block.checked === undefined ? {} : { checked: block.checked })
        }
      case "Table":
        return {
          _tag: "Table",
          headers: Arr.map(block.headers, fromMarkdownInlines),
          align: block.align,
          rows: Arr.map(block.rows, (row) => Arr.map(row, fromMarkdownInlines))
        }
      case "Rule":
        return { _tag: "Rule" }
      case "MathBlock":
        return { _tag: "CodeBlock", language: "math", code: block.tex }
      case "FootnoteDef":
        return {
          _tag: "Paragraph",
          children: [{ _tag: "Text", text: `[${block.id}] ` }, ...fromMarkdownInlines(block.children)]
        }
      case "DefinitionList":
        return {
          _tag: "List",
          ordered: false,
          items: Arr.map(block.items, (item): ReadonlyArray<IrBlock> => [
            {
              _tag: "Paragraph",
              children: [
                { _tag: "Strong", children: fromMarkdownInlines(item.term) },
                { _tag: "Text", text: ": " },
                ...Arr.flatMap(item.definitions, (d, idx) =>
                  idx === 0
                    ? fromMarkdownInlines(d)
                    : [{ _tag: "Text", text: "; " } as IrInline, ...fromMarkdownInlines(d)])
              ]
            }
          ])
        }
    }
  })

export const readMarkdown = (doc: Markdown.Document): IrDocument => {
  const fm = doc.frontmatter
  const title = typeof fm?.title === "string" && fm.title.length > 0 ? fm.title : undefined
  const author = typeof fm?.author === "string" && fm.author.length > 0 ? fm.author : undefined
  const subject = typeof fm?.subject === "string" && fm.subject.length > 0 ? fm.subject : undefined
  const description = typeof fm?.description === "string" && fm.description.length > 0 ? fm.description : undefined
  const language = typeof fm?.language === "string" && fm.language.length > 0 ? fm.language : undefined
  const keywords = Arr.isArray(fm?.keywords)
    ? Arr.filter(fm.keywords as ReadonlyArray<unknown>, (k): k is string => typeof k === "string" && k.length > 0)
    : undefined
  const metadata = title !== undefined || author !== undefined || subject !== undefined || description !== undefined ||
      language !== undefined || (keywords !== undefined && keywords.length > 0)
    ? {
      ...(title === undefined ? {} : { title }),
      ...(author === undefined ? {} : { author }),
      ...(subject === undefined ? {} : { subject }),
      ...(description === undefined ? {} : { description }),
      ...(language === undefined ? {} : { language }),
      ...(keywords === undefined || keywords.length === 0 ? {} : { keywords })
    }
    : undefined
  return makeDocument(fromMarkdownBlocks(doc.blocks), metadata)
}

const unwrapUnsupportedForMarkdown = (inlines: ReadonlyArray<IrInline>): ReadonlyArray<IrInline> =>
  Arr.flatMap(inlines, (node): ReadonlyArray<IrInline> => {
    switch (node._tag) {
      case "Underline":
      case "Superscript":
      case "Subscript":
        return unwrapUnsupportedForMarkdown(node.children)
      case "Strong":
      case "Emphasis":
      case "Strike":
        return [{ _tag: node._tag, children: unwrapUnsupportedForMarkdown(node.children) }]
      case "Link":
        return [{ ...node, children: unwrapUnsupportedForMarkdown(node.children) }]
      default:
        return [node]
    }
  })

const toMarkdownInlines = (
  inlines: ReadonlyArray<IrInline>,
  inlineOnly = false
): ReadonlyArray<Markdown.Inline> =>
  Arr.flatMap(normalizeInlines(unwrapUnsupportedForMarkdown(inlines)), (node): ReadonlyArray<Markdown.Inline> => {
    switch (node._tag) {
      case "Text":
        return [{ _tag: "Text", text: node.text }]
      case "Strong":
        return [{ _tag: "Strong", children: toMarkdownInlines(node.children, inlineOnly) }]
      case "Emphasis":
        return [{ _tag: "Emphasis", children: toMarkdownInlines(node.children, inlineOnly) }]
      case "Strike":
        return [{ _tag: "Strike", children: toMarkdownInlines(node.children, inlineOnly) }]
      case "Underline":
      case "Superscript":
      case "Subscript":
        return toMarkdownInlines(node.children, inlineOnly)
      case "Code":
        return [{ _tag: "Code", code: node.code }]
      case "Link":
        return [{ _tag: "Link", url: node.url, children: toMarkdownInlines(node.children, inlineOnly) }]
      case "Image":
        return [{ _tag: "Image", url: node.url, alt: node.alt }]
      case "HardBreak":
        return [{ _tag: "Text", text: inlineOnly ? " " : "  \n" }]
    }
  })

const maxMarkdownTablePaddingCells = 500_000

const toMarkdownBlocks = (
  blocks: ReadonlyArray<IrBlock>,
  paddingBudget: { remaining: number }
): ReadonlyArray<Markdown.Block> =>
  Arr.map(blocks, (block): Markdown.Block => {
    switch (block._tag) {
      case "Heading":
        return { _tag: "Heading", level: block.level, children: toMarkdownInlines(block.children, true) }
      case "Paragraph":
        return { _tag: "Paragraph", children: toMarkdownInlines(block.children) }
      case "CodeBlock":
        return {
          _tag: "CodeBlock",
          ...(block.language === undefined ? {} : { language: block.language }),
          code: block.code
        }
      case "Blockquote":
        return { _tag: "Blockquote", blocks: toMarkdownBlocks(block.blocks, paddingBudget) }
      case "List":
        return {
          _tag: "List",
          ordered: block.ordered,
          items: Arr.map(flattenListItems(block.items), (item) => toMarkdownInlines(item, true)),
          ...(block.checked === undefined ? {} : { checked: block.checked })
        }
      case "Table": {
        const cols = Arr.reduce(block.rows, block.headers.length, (max, row) => Math.max(max, row.length))
        if (cols === 0) return { _tag: "Table", headers: [], align: [], rows: [] }
        const totalRows = 1 + block.rows.length
        const authoredCells = Arr.reduce(block.rows, block.headers.length, (sum, row) => sum + row.length)
        if (cols > Math.floor((authoredCells + paddingBudget.remaining) / totalRows)) {
          throw OfficeError.make({
            reason: Unsupported.make({
              message:
                `Markdown table (${totalRows} rows x ${cols} columns) exceeds the maximum implicit padding limit (${maxMarkdownTablePaddingCells} cells)`
            })
          })
        }
        const addedPadding = cols * totalRows - authoredCells
        if (addedPadding > 0) paddingBudget.remaining -= addedPadding
        return {
          _tag: "Table",
          headers: Arr.makeBy(cols, (c) => toMarkdownInlines(block.headers[c] ?? [], true)),
          align: Arr.makeBy(cols, (c) => block.align[c]),
          rows: Arr.map(block.rows, (row) => Arr.makeBy(cols, (c) => toMarkdownInlines(row[c] ?? [], true)))
        }
      }
      case "Rule":
        return { _tag: "Rule" }
    }
  })

export const writeMarkdown = (ir: IrDocument): Markdown.Document =>
  Markdown.append(Markdown.empty, toMarkdownBlocks(ir.blocks, { remaining: maxMarkdownTablePaddingCells }))
