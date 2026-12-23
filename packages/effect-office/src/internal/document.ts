import * as Arr from "effect/Array"
import * as Str from "effect/String"
import {
  type Align as IrAlign,
  type Block as IrBlock,
  type Blockquote as IrBlockquote,
  type Code as IrCode,
  type CodeBlock as IrCodeBlock,
  type Document as IrDocument,
  type Emphasis as IrEmphasis,
  type Footnote as IrFootnote,
  type HardBreak as IrHardBreak,
  type Heading as IrHeading,
  type Image as IrImage,
  type Inline as IrInline,
  inlinesText as plainText,
  type Link as IrLink,
  type List as IrList,
  make as makeDocument,
  type MathBlock as IrMathBlock,
  type Metadata as IrMetadata,
  normalizeInlines,
  type Paragraph as IrParagraph,
  type Rule as IrRule,
  type Strike as IrStrike,
  type Strong as IrStrong,
  type Subscript as IrSubscript,
  type Superscript as IrSuperscript,
  type Table as IrTable,
  type Text as IrText,
  type Underline as IrUnderline
} from "../Document.ts"

export {
  type IrAlign,
  type IrBlock,
  type IrBlockquote,
  type IrCode,
  type IrCodeBlock,
  type IrDocument,
  type IrEmphasis,
  type IrFootnote,
  type IrHardBreak,
  type IrHeading,
  type IrImage,
  type IrInline,
  type IrLink,
  type IrList,
  type IrMetadata,
  type IrParagraph,
  type IrRule,
  type IrStrike,
  type IrStrong,
  type IrSubscript,
  type IrSuperscript,
  type IrTable,
  type IrText,
  type IrUnderline,
  makeDocument,
  normalizeInlines,
  plainText
}

/** Trims leading and trailing ASCII whitespace from an inline sequence. */
export const trimInlines = (inlines: ReadonlyArray<IrInline>): ReadonlyArray<IrInline> => {
  const normalized = [...normalizeInlines(inlines)]
  while (normalized.length > 0) {
    const first = normalized[0]!
    if (first._tag === "Text") {
      const trimmed = Str.trimStart(first.text)
      if (trimmed.length === 0) {
        normalized.shift()
        continue
      }
      normalized[0] = { _tag: "Text", text: trimmed }
    }
    break
  }
  while (normalized.length > 0) {
    const last = normalized[normalized.length - 1]!
    if (last._tag === "Text") {
      const trimmed = Str.trimEnd(last.text)
      if (trimmed.length === 0) {
        normalized.pop()
        continue
      }
      normalized[normalized.length - 1] = { _tag: "Text", text: trimmed }
    }
    break
  }
  return normalized
}

const mathOf = (block: IrMathBlock): IrInline => ({ _tag: "Math", tex: block.tex })

const displayed = new WeakSet<IrInline>()

/** An equation that a reader found in a line of text, though it shows on a line of its own. */
export const displayMath = (tex: string): IrInline => {
  const node: IrInline = { _tag: "Math", tex }
  displayed.add(node)
  return node
}

/** The content of a paragraph, with the equations that show on lines of their own as blocks. */
export const paragraphBlocks = (children: ReadonlyArray<IrInline>): ReadonlyArray<IrBlock> => {
  const blocks: Array<IrBlock> = []
  let line: Array<IrInline> = []
  const flush = () => {
    const trimmed = trimInlines(line)
    const isBlank = Arr.every(trimmed, (node) => node._tag === "HardBreak")
    if (!isBlank) blocks.push({ _tag: "Paragraph", children: trimmed })
    line = []
  }
  for (const node of children) {
    if (node._tag === "Math" && displayed.has(node)) {
      flush()
      blocks.push({ _tag: "MathBlock", tex: node.tex })
    } else {
      line.push(node)
    }
  }
  if (blocks.length === 0) return children.length === 0 ? [] : [{ _tag: "Paragraph", children }]
  flush()
  return blocks
}

/** A table cell with one line of content. */
export const lineCell = (children: ReadonlyArray<IrInline>): ReadonlyArray<IrBlock> =>
  children.length === 0 ? [] : [{ _tag: "Paragraph", children }]

/** The content of a table cell that is one line of text or empty, or `undefined` for one with more in it. */
export const cellLine = (blocks: ReadonlyArray<IrBlock>): ReadonlyArray<IrInline> | undefined =>
  blocks.length === 0 ? [] : blocks.length === 1 && blocks[0]!._tag === "Paragraph" ? blocks[0]!.children : undefined

/** The rows of a table as lines, for places that cannot hold a table. */
const tableLines = (table: IrTable): ReadonlyArray<ReadonlyArray<IrInline>> =>
  Arr.map([table.headers, ...table.rows], (row) => {
    const cells = Arr.filter(Arr.map(row, blocksInlines), (cell) => cell.length > 0)
    return Arr.flatMap(cells, (cell, index) => index === 0 ? cell : [{ _tag: "Text", text: " " } as const, ...cell])
  })

/** Flattens a list item's nested blocks into inline entries for targets with flat lists. */
export const flattenListItems = (
  items: ReadonlyArray<ReadonlyArray<IrBlock>>,
  prefix = ""
): ReadonlyArray<ReadonlyArray<IrInline>> =>
  Arr.flatMap(items, (blocks): ReadonlyArray<ReadonlyArray<IrInline>> => {
    const lines: Array<ReadonlyArray<IrInline>> = []
    for (const block of blocks) {
      switch (block._tag) {
        case "Paragraph":
        case "Heading":
          lines.push(prefix.length > 0 ? [{ _tag: "Text", text: prefix }, ...block.children] : block.children)
          break
        case "CodeBlock":
          lines.push(
            prefix.length > 0
              ? [{ _tag: "Text", text: prefix }, { _tag: "Code", code: block.code }]
              : [{ _tag: "Code", code: block.code }]
          )
          break
        case "Blockquote":
          for (const nested of flattenListItems([block.blocks], prefix)) lines.push(nested)
          break
        case "List":
          for (const nested of flattenListItems(block.items, `${prefix}  `)) lines.push(nested)
          break
        case "Table":
          for (const row of tableLines(block)) {
            if (row.length > 0) lines.push(prefix.length > 0 ? [{ _tag: "Text", text: prefix }, ...row] : row)
          }
          break
        case "MathBlock":
          lines.push([...(prefix.length > 0 ? [{ _tag: "Text", text: prefix } as const] : []), mathOf(block)])
          break
        case "Rule":
          break
      }
    }
    return lines
  })

/** The content of nested blocks (such as a blockquote) as one sequence, with a line for each. */
export const blocksInlines = (blocks: ReadonlyArray<IrBlock>): ReadonlyArray<IrInline> => {
  const lines = Arr.flatMap(blocks, (block): ReadonlyArray<ReadonlyArray<IrInline>> => {
    switch (block._tag) {
      case "Paragraph":
      case "Heading":
        return [block.children]
      case "CodeBlock":
        return [[{ _tag: "Text", text: block.code }]]
      case "Blockquote":
        return [blocksInlines(block.blocks)]
      case "List":
        return flattenListItems(block.items)
      case "Table":
        return tableLines(block)
      case "MathBlock":
        return [[mathOf(block)]]
      case "Rule":
        return []
    }
  })
  return joinLines(lines)
}

/** Joins lines of inline content with line breaks, leaving out empty ones. */
const joinLines = (lines: ReadonlyArray<ReadonlyArray<IrInline>>): ReadonlyArray<IrInline> => {
  const out: Array<IrInline> = []
  for (const line of lines) {
    if (line.length === 0) continue
    if (out.length > 0) out.push({ _tag: "HardBreak" })
    for (const node of line) out.push(node)
  }
  return out
}

const mapNotes = (
  inlines: ReadonlyArray<IrInline>,
  f: (note: IrFootnote) => ReadonlyArray<IrInline>
): ReadonlyArray<IrInline> =>
  Arr.flatMap(inlines, (node): ReadonlyArray<IrInline> => {
    switch (node._tag) {
      case "Footnote":
        return f(node)
      case "Strong":
      case "Emphasis":
      case "Underline":
      case "Strike":
      case "Superscript":
      case "Subscript":
      case "Link":
        return [{ ...node, children: mapNotes(node.children, f) }]
      default:
        return [node]
    }
  })

/** Puts notes in brackets where they are referred to, for places that cannot have a note, such as another note. */
export const withoutNotes = (inlines: ReadonlyArray<IrInline>): ReadonlyArray<IrInline> =>
  mapNotes(inlines, (note) => [
    { _tag: "Text", text: " (" },
    ...withoutNotes(note.children),
    { _tag: "Text", text: ")" }
  ])

/** Replaces notes with raised numbers, and puts their text after a rule at the end. */
export const notesAtEnd = (doc: IrDocument): IrDocument => {
  const notes = new Map<IrFootnote, { readonly mark: IrInline; readonly text: IrBlock }>()
  const number = (inlines: ReadonlyArray<IrInline>): ReadonlyArray<IrInline> =>
    mapNotes(inlines, (note) => {
      const existing = notes.get(note)
      if (existing !== undefined) return [existing.mark]
      const mark: IrInline = { _tag: "Superscript", children: [{ _tag: "Text", text: `${notes.size + 1}` }] }
      notes.set(note, {
        mark,
        text: { _tag: "Paragraph", children: [mark, { _tag: "Text", text: " " }, ...withoutNotes(note.children)] }
      })
      return [mark]
    })
  const visit = (block: IrBlock): IrBlock => {
    switch (block._tag) {
      case "Heading":
      case "Paragraph":
        return { ...block, children: number(block.children) }
      case "Blockquote":
        return { ...block, blocks: Arr.map(block.blocks, visit) }
      case "List":
        return { ...block, items: Arr.map(block.items, (item) => Arr.map(item, visit)) }
      case "Table":
        return {
          ...block,
          headers: Arr.map(block.headers, Arr.map(visit)),
          rows: Arr.map(block.rows, Arr.map(Arr.map(visit)))
        }
      case "CodeBlock":
      case "Rule":
      case "MathBlock":
        return block
    }
  }
  const blocks = Arr.map(doc.blocks, visit)
  return notes.size === 0
    ? doc
    : makeDocument(
      [...blocks, { _tag: "Rule" }, ...Arr.map(Arr.fromIterable(notes.values()), (note) => note.text)],
      doc.metadata
    )
}

/** Peels pure formatting wrappers around a single inline child (for standalone image/link detection). */
export const unwrapFormattingInline = (node: IrInline): IrInline => {
  let cur = node
  while (
    (cur._tag === "Strong" || cur._tag === "Emphasis" || cur._tag === "Underline" || cur._tag === "Strike" ||
      cur._tag === "Superscript" || cur._tag === "Subscript") &&
    cur.children.length === 1
  ) {
    cur = cur.children[0]!
  }
  return cur
}

/** Returns true if a font family name refers to a common monospace font. */
export const isMonospaceFont = (font: string | undefined): boolean => {
  if (font === undefined) return false
  const lower = Str.toLowerCase(font)
  return (
    Str.includes("courier")(lower) ||
    Str.includes("consolas")(lower) ||
    Str.includes("mono")(lower) ||
    Str.includes("menlo")(lower) ||
    Str.includes("monaco")(lower) ||
    Str.includes("fira code")(lower)
  )
}
