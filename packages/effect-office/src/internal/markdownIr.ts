import * as Arr from "effect/Array"
import * as Str from "effect/String"
import * as Markdown from "../Markdown.ts"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import {
  blocksInlines,
  flattenListItems,
  type IrBlock,
  type IrDocument,
  type IrFootnote,
  type IrInline,
  lineCell,
  makeDocument,
  normalizeInlines
} from "./document.ts"
import { parseTex, toTex } from "./math.ts"

/** Finds the note that a reference is to, or what to show for a reference to no note. */
type NoteLookup = (id: string) => IrInline

const fromMarkdownInlines = (inlines: ReadonlyArray<Markdown.Inline>, note: NoteLookup): ReadonlyArray<IrInline> =>
  Arr.map(inlines, (node): IrInline => {
    switch (node._tag) {
      case "Text":
        return { _tag: "Text", text: node.text }
      case "Strong":
        return { _tag: "Strong", children: fromMarkdownInlines(node.children, note) }
      case "Emphasis":
        return { _tag: "Emphasis", children: fromMarkdownInlines(node.children, note) }
      case "Strike":
        return { _tag: "Strike", children: fromMarkdownInlines(node.children, note) }
      case "Code":
        return { _tag: "Code", code: node.code }
      case "Link":
        return { _tag: "Link", url: node.url, children: fromMarkdownInlines(node.children, note) }
      case "Image":
        return { _tag: "Image", url: node.url, alt: node.alt }
      case "Math":
        return { _tag: "Math", tex: node.tex }
      case "FootnoteRef":
        return note(node.id)
    }
  })

const fromMarkdownBlocks = (blocks: ReadonlyArray<Markdown.Block>, note: NoteLookup): ReadonlyArray<IrBlock> => {
  const readInlines = (inlines: ReadonlyArray<Markdown.Inline>) => fromMarkdownInlines(inlines, note)
  // `readMarkdown` puts notes where the text refers to them
  const shown = Arr.filter(blocks, (block) => block._tag !== "FootnoteDef")
  return Arr.map(shown, (block): IrBlock => {
    switch (block._tag) {
      case "Heading":
        return { _tag: "Heading", level: block.level, children: readInlines(block.children) }
      case "Paragraph":
        return { _tag: "Paragraph", children: readInlines(block.children) }
      case "CodeBlock":
        return {
          _tag: "CodeBlock",
          ...(block.language === undefined ? {} : { language: block.language }),
          code: block.code
        }
      case "Blockquote":
        return { _tag: "Blockquote", blocks: fromMarkdownBlocks(block.blocks, note) }
      case "List":
        return {
          _tag: "List",
          ordered: block.ordered,
          items: Arr.map(block.items, (item): ReadonlyArray<IrBlock> => [
            { _tag: "Paragraph", children: readInlines(item) }
          ]),
          ...(block.checked === undefined ? {} : { checked: block.checked })
        }
      case "Table":
        return {
          _tag: "Table",
          headers: Arr.map(block.headers, (cell) => lineCell(readInlines(cell))),
          align: block.align,
          rows: Arr.map(block.rows, (row) => Arr.map(row, (cell) => lineCell(readInlines(cell))))
        }
      case "Rule":
        return { _tag: "Rule" }
      case "MathBlock":
        return { _tag: "MathBlock", tex: block.tex }
      case "DefinitionList":
        return {
          _tag: "List",
          ordered: false,
          items: Arr.map(block.items, (item): ReadonlyArray<IrBlock> => [
            {
              _tag: "Paragraph",
              children: [
                { _tag: "Strong", children: readInlines(item.term) },
                { _tag: "Text", text: ": " },
                ...Arr.flatMap(item.definitions, (d, idx) =>
                  idx === 0
                    ? readInlines(d)
                    : [{ _tag: "Text", text: "; " } as IrInline, ...readInlines(d)])
              ]
            }
          ])
        }
    }
  })
}

const footnoteDefs = (blocks: ReadonlyArray<Markdown.Block>): ReadonlyArray<Markdown.FootnoteDefBlock> =>
  Arr.flatMap(
    blocks,
    (block) => block._tag === "FootnoteDef" ? [block] : block._tag === "Blockquote" ? footnoteDefs(block.blocks) : []
  )

/** Reads blocks with each note where the text refers to it. Notes that nothing refers to are at the end. */
const readBlocks = (blocks: ReadonlyArray<Markdown.Block>): ReadonlyArray<IrBlock> => {
  const defs = new Map(Arr.map(footnoteDefs(blocks), (def) => [def.id, def]))
  const missing: NoteLookup = (id) => ({ _tag: "Text", text: `[${id}]` })
  const used = new Map<string, IrInline>()
  const body = fromMarkdownBlocks(blocks, (id) => {
    const existing = used.get(id)
    if (existing !== undefined) return existing
    const def = defs.get(id)
    if (def === undefined) return missing(id)
    // A note in a note stays a reference, as notes can refer to each other
    const note: IrInline = { _tag: "Footnote", children: fromMarkdownInlines(def.children, missing) }
    used.set(id, note)
    return note
  })
  const unused = Arr.filter(Arr.fromIterable(defs.values()), (def) => !used.has(def.id))
  return [
    ...body,
    ...Arr.map(unused, (def): IrBlock => ({
      _tag: "Paragraph",
      children: [{ _tag: "Text", text: `[${def.id}] ` }, ...fromMarkdownInlines(def.children, missing)]
    }))
  ]
}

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
  return makeDocument(readBlocks(doc.blocks), metadata)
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
  notes: Map<IrFootnote, string>,
  inlineOnly = false
): ReadonlyArray<Markdown.Inline> => {
  // Table cells, headings and list items end at a newline
  const line = (text: string) => inlineOnly ? Str.replace(/\s*\n\s*/g, " ")(text) : text
  return Arr.flatMap(
    normalizeInlines(unwrapUnsupportedForMarkdown(inlines)),
    (node): ReadonlyArray<Markdown.Inline> => {
      switch (node._tag) {
        case "Text":
          return [{ _tag: "Text", text: line(node.text) }]
        case "Strong":
          return [{ _tag: "Strong", children: toMarkdownInlines(node.children, notes, inlineOnly) }]
        case "Emphasis":
          return [{ _tag: "Emphasis", children: toMarkdownInlines(node.children, notes, inlineOnly) }]
        case "Strike":
          return [{ _tag: "Strike", children: toMarkdownInlines(node.children, notes, inlineOnly) }]
        case "Underline":
        case "Superscript":
        case "Subscript":
          return toMarkdownInlines(node.children, notes, inlineOnly)
        case "Code":
          return [{ _tag: "Code", code: line(node.code) }]
        case "Link":
          return [{ _tag: "Link", url: node.url, children: toMarkdownInlines(node.children, notes, inlineOnly) }]
        case "Image":
          return [{ _tag: "Image", url: node.url, alt: node.alt }]
        case "Math": {
          const tex = lineTex(node.tex)
          return tex === "" ? [] : [{ _tag: "Math", tex }]
        }
        case "HardBreak":
          return [{ _tag: "Text", text: inlineOnly ? " " : "  \n" }]
        case "Footnote": {
          const id = notes.get(node) ?? `${notes.size + 1}`
          notes.set(node, id)
          return [{ _tag: "FootnoteRef", id }]
        }
      }
    }
  )
}

/** TeX for between `$` signs, which has to be on one line and have no such sign of its own. */
const lineTex = (tex: string): string => /\n|(?<!\\)\$|\\\s*$/.test(tex) ? toTex(parseTex(tex)) : Str.trim(tex)

const withoutBlankLines = (tex: string): string => Str.replace(/\n\s*(?=\n)/g, "")(Str.trim(tex))

const maxMarkdownTablePaddingCells = 500_000

const toMarkdownBlocks = (
  blocks: ReadonlyArray<IrBlock>,
  paddingBudget: { remaining: number },
  notes: Map<IrFootnote, string>
): ReadonlyArray<Markdown.Block> =>
  Arr.map(blocks, (block): Markdown.Block => {
    switch (block._tag) {
      case "Heading":
        return { _tag: "Heading", level: block.level, children: toMarkdownInlines(block.children, notes, true) }
      case "Paragraph":
        return { _tag: "Paragraph", children: toMarkdownInlines(block.children, notes) }
      case "CodeBlock":
        return {
          _tag: "CodeBlock",
          ...(block.language === undefined ? {} : { language: block.language }),
          code: block.code
        }
      case "Blockquote":
        return { _tag: "Blockquote", blocks: toMarkdownBlocks(block.blocks, paddingBudget, notes) }
      case "List":
        return {
          _tag: "List",
          ordered: block.ordered,
          items: Arr.map(flattenListItems(block.items), (item) => toMarkdownInlines(item, notes, true)),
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
          headers: Arr.makeBy(cols, (c) => toMarkdownInlines(blocksInlines(block.headers[c] ?? []), notes, true)),
          align: Arr.makeBy(cols, (c) => block.align[c]),
          rows: Arr.map(
            block.rows,
            (row) => Arr.makeBy(cols, (c) => toMarkdownInlines(blocksInlines(row[c] ?? []), notes, true))
          )
        }
      }
      case "Rule":
        return { _tag: "Rule" }
      case "MathBlock":
        return {
          _tag: "MathBlock",
          tex: Str.includes("$$")(block.tex) ? lineTex(block.tex) : withoutBlankLines(block.tex)
        }
    }
  })

export const writeMarkdown = (ir: IrDocument): Markdown.Document => {
  const notes = new Map<IrFootnote, string>()
  const blocks = toMarkdownBlocks(ir.blocks, { remaining: maxMarkdownTablePaddingCells }, notes)
  const defs: Array<Markdown.Block> = []
  // Reading a note can add those it refers to, which the loop then reaches
  for (const [note, id] of notes) {
    defs.push({ _tag: "FootnoteDef", id, children: toMarkdownInlines(note.children, notes, true) })
  }
  return Markdown.append(Markdown.empty, [...blocks, ...defs])
}
