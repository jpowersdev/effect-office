/**
 * Parse, edit, serialize, and convert Markdown documents.
 *
 * A `Document` is an immutable AST of blocks and inlines. Edit it with `flatMap`
 * and `append`, serialize back to Markdown, or convert directly to `Docx`,
 * `Pdf`, and HTML.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import { dual, pipe } from "effect/Function"
import * as Option from "effect/Option"
import * as Pipeable from "effect/Pipeable"
import * as Str from "effect/String"
import * as Docx from "./Docx.ts"
import * as Pdf from "./Pdf.ts"

// -- models -----------------------------------------------------------------

/**
 * Plain inline text.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface TextInline {
  readonly _tag: "Text"
  readonly text: string
}

/**
 * Bold (`**...**`) inline span.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface StrongInline {
  readonly _tag: "Strong"
  readonly children: ReadonlyArray<Inline>
}

/**
 * Italic (`*...*`) inline span.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface EmphasisInline {
  readonly _tag: "Emphasis"
  readonly children: ReadonlyArray<Inline>
}

/**
 * Inline code span (`` `...` ``).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface CodeInline {
  readonly _tag: "Code"
  readonly code: string
}

/**
 * Inline hyperlink (`[label](url)`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface LinkInline {
  readonly _tag: "Link"
  readonly url: string
  readonly children: ReadonlyArray<Inline>
}

/**
 * Inline image reference (`![alt](url)`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ImageInline {
  readonly _tag: "Image"
  readonly url: string
  readonly alt: string
}

/**
 * An inline Markdown node.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Inline = TextInline | StrongInline | EmphasisInline | CodeInline | LinkInline | ImageInline

/**
 * An ATX heading (`#` through `######`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface HeadingBlock {
  readonly _tag: "Heading"
  readonly level: 1 | 2 | 3 | 4 | 5 | 6
  readonly children: ReadonlyArray<Inline>
}

/**
 * A text paragraph.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ParagraphBlock {
  readonly _tag: "Paragraph"
  readonly children: ReadonlyArray<Inline>
}

/**
 * A fenced code block.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface CodeBlock {
  readonly _tag: "CodeBlock"
  readonly language?: string | undefined
  readonly code: string
}

/**
 * A blockquote containing nested blocks.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface BlockquoteBlock {
  readonly _tag: "Blockquote"
  readonly blocks: ReadonlyArray<Block>
}

/**
 * A bulleted or numbered list.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface ListBlock {
  readonly _tag: "List"
  readonly ordered: boolean
  readonly items: ReadonlyArray<ReadonlyArray<Inline>>
}

/**
 * A GFM pipe table.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface TableBlock {
  readonly _tag: "Table"
  readonly headers: ReadonlyArray<ReadonlyArray<Inline>>
  readonly align: ReadonlyArray<"left" | "center" | "right" | undefined>
  readonly rows: ReadonlyArray<ReadonlyArray<ReadonlyArray<Inline>>>
}

/**
 * A horizontal rule (`---`).
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface RuleBlock {
  readonly _tag: "Rule"
}

/**
 * A top-level Markdown block.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Block = HeadingBlock | ParagraphBlock | CodeBlock | BlockquoteBlock | ListBlock | TableBlock | RuleBlock

/**
 * A parsed Markdown document.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface Document extends Pipeable.Pipeable {
  readonly _tag: "Markdown"
  readonly blocks: ReadonlyArray<Block>
}

const make = (blocks: ReadonlyArray<Block>): Document => ({
  _tag: "Markdown",
  blocks,
  pipe() {
    return Pipeable.pipeArguments(this, arguments)
  }
})

/**
 * An empty Markdown document.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const empty: Document = make([])

/**
 * Creates a heading block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const heading = (level: 1 | 2 | 3 | 4 | 5 | 6, text: string | ReadonlyArray<Inline>): HeadingBlock => ({
  _tag: "Heading",
  level,
  children: typeof text === "string" ? parseInlines(text) : text
})

/**
 * Creates a paragraph block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const paragraph = (text: string | ReadonlyArray<Inline>): ParagraphBlock => ({
  _tag: "Paragraph",
  children: typeof text === "string" ? parseInlines(text) : text
})

/**
 * Creates a fenced code block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const codeBlock = (code: string, language?: string): CodeBlock => ({
  _tag: "CodeBlock",
  ...(language === undefined ? {} : { language }),
  code
})

/**
 * Creates a blockquote block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const blockquote = (blocks: ReadonlyArray<Block>): BlockquoteBlock => ({ _tag: "Blockquote", blocks })

/**
 * Creates a horizontal rule block.
 *
 * @stability experimental
 * @category constructors
 * @since 0.1.0
 */
export const rule: RuleBlock = { _tag: "Rule" }

// -- Inline parser ----------------------------------------------------------

const findClosing = (text: string, marker: string, from: number): number => {
  const idx = Str.indexOf(marker)(Str.slice(from)(text))
  return Option.isSome(idx) ? from + idx.value : -1
}

/**
 * Parses Markdown inline syntax (bold, italic, code, links, images, escapes).
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const parseInlines = (input: string): ReadonlyArray<Inline> => {
  const out: Array<Inline> = []
  let buffer = ""
  const flush = () => {
    if (buffer.length > 0) {
      out.push({ _tag: "Text", text: buffer })
      buffer = ""
    }
  }
  let i = 0
  while (i < input.length) {
    const ch = input[i]!
    if (ch === "\\" && i + 1 < input.length && /[\\`*_{}[\]()#+\-.!|]/.test(input[i + 1]!)) {
      buffer += input[i + 1]!
      i += 2
      continue
    }
    if (ch === "`") {
      let ticks = 0
      while (i + ticks < input.length && input[i + ticks] === "`") ticks++
      const delimiter = Str.repeat(ticks)("`")
      const close = findClosing(input, delimiter, i + ticks)
      if (close > i + ticks) {
        flush()
        const raw = Str.slice(i + ticks, close)(input)
        const trimmed =
          raw.length >= 2 && Str.startsWith(" ")(raw) && Str.endsWith(" ")(raw) && Str.trim(raw).length > 0
            ? Str.slice(1, -1)(raw)
            : raw
        out.push({ _tag: "Code", code: trimmed })
        i = close + ticks
        continue
      }
    }
    if (ch === "!" && input[i + 1] === "[") {
      const closeBracket = findClosing(input, "]", i + 2)
      if (closeBracket > i + 1 && input[closeBracket + 1] === "(") {
        const closeParen = findClosing(input, ")", closeBracket + 2)
        if (closeParen > closeBracket + 1) {
          flush()
          out.push({
            _tag: "Image",
            alt: Str.slice(i + 2, closeBracket)(input),
            url: Str.trim(Str.slice(closeBracket + 2, closeParen)(input))
          })
          i = closeParen + 1
          continue
        }
      }
    }
    if (ch === "[") {
      const closeBracket = findClosing(input, "]", i + 1)
      if (closeBracket > i && input[closeBracket + 1] === "(") {
        const closeParen = findClosing(input, ")", closeBracket + 2)
        if (closeParen > closeBracket + 1) {
          flush()
          out.push({
            _tag: "Link",
            url: Str.trim(Str.slice(closeBracket + 2, closeParen)(input)),
            children: parseInlines(Str.slice(i + 1, closeBracket)(input))
          })
          i = closeParen + 1
          continue
        }
      }
    }
    if ((ch === "*" && input[i + 1] === "*") || (ch === "_" && input[i + 1] === "_")) {
      const marker = `${ch}${ch}`
      const close = findClosing(input, marker, i + 2)
      if (close > i + 2) {
        flush()
        out.push({ _tag: "Strong", children: parseInlines(Str.slice(i + 2, close)(input)) })
        i = close + 2
        continue
      }
    }
    if (ch === "*" || ch === "_") {
      const close = findClosing(input, ch, i + 1)
      if (close > i + 1 && input[i + 1] !== " ") {
        flush()
        out.push({ _tag: "Emphasis", children: parseInlines(Str.slice(i + 1, close)(input)) })
        i = close + 1
        continue
      }
    }
    buffer += ch
    i++
  }
  flush()
  return out
}

// -- Block parser -----------------------------------------------------------

const splitTableRow = (line: string): ReadonlyArray<string> => {
  let trimmed = Str.trim(line)
  if (Str.startsWith("|")(trimmed)) trimmed = Str.slice(1)(trimmed)
  if (Str.endsWith("|")(trimmed)) trimmed = Str.slice(0, -1)(trimmed)
  return Arr.map(Str.split("|")(trimmed), Str.trim)
}

const parseTableSeparator = (line: string): ReadonlyArray<"left" | "center" | "right" | undefined> | undefined => {
  const cells = splitTableRow(line)
  if (cells.length === 0) return undefined
  const aligns: Array<"left" | "center" | "right" | undefined> = []
  for (const cell of cells) {
    if (!/^:?-{3,}:?$/.test(cell)) return undefined
    const left = Str.startsWith(":")(cell)
    const right = Str.endsWith(":")(cell)
    aligns.push(left && right ? "center" : right ? "right" : left ? "left" : undefined)
  }
  return aligns
}

const isRuleLine = (line: string): boolean => /^(?:\s*[-*_]\s*){3,}$/.test(line)
const isFenceLine = (line: string): RegExpExecArray | null => /^(`{3,}|~{3,})\s*([^\s`]*)\s*$/.exec(Str.trimStart(line))
const isHeadingLine = (line: string): RegExpExecArray | null => /^(#{1,6})\s+(.*)$/.exec(Str.trimStart(line))
const isBulletLine = (line: string): RegExpExecArray | null => /^\s*[-*+]\s+(.*)$/.exec(line)
const isOrderedLine = (line: string): RegExpExecArray | null => /^\s*\d+\.\s+(.*)$/.exec(line)
const isQuoteLine = (line: string): boolean => /^\s*>\s?/.test(line)

const parseBlocks = (lines: ReadonlyArray<string>): ReadonlyArray<Block> => {
  const blocks: Array<Block> = []
  let i = 0
  while (i < lines.length) {
    const raw = lines[i]!
    if (Str.trim(raw).length === 0) {
      i++
      continue
    }
    const fence = isFenceLine(raw)
    if (fence !== null) {
      const marker = fence[1]!
      const lang = fence[2] ?? ""
      const codeLines: Array<string> = []
      i++
      while (i < lines.length && !Str.startsWith(marker)(Str.trimStart(lines[i]!))) {
        codeLines.push(lines[i]!)
        i++
      }
      if (i < lines.length) i++
      blocks.push(codeBlock(Arr.join(codeLines, "\n"), lang.length > 0 ? lang : undefined))
      continue
    }
    const headingMatch = isHeadingLine(raw)
    if (headingMatch !== null) {
      const level = headingMatch[1]!.length as 1 | 2 | 3 | 4 | 5 | 6
      const text = Str.replace(/\s+#+\s*$/, "")(headingMatch[2]!)
      blocks.push({ _tag: "Heading", level, children: parseInlines(text) })
      i++
      continue
    }
    if (isRuleLine(raw)) {
      blocks.push(rule)
      i++
      continue
    }
    if (isQuoteLine(raw)) {
      const inner: Array<string> = []
      while (i < lines.length && isQuoteLine(lines[i]!)) {
        inner.push(Str.replace(/^\s*>\s?/, "")(lines[i]!))
        i++
      }
      blocks.push(blockquote(parseBlocks(inner)))
      continue
    }
    if (Str.includes("|")(raw) && i + 1 < lines.length) {
      const align = parseTableSeparator(lines[i + 1]!)
      if (align !== undefined) {
        const headers = Arr.map(splitTableRow(raw), parseInlines)
        const rows: Array<ReadonlyArray<ReadonlyArray<Inline>>> = []
        i += 2
        while (i < lines.length && Str.trim(lines[i]!).length > 0 && Str.includes("|")(lines[i]!)) {
          rows.push(Arr.map(splitTableRow(lines[i]!), parseInlines))
          i++
        }
        blocks.push({ _tag: "Table", headers, align, rows })
        continue
      }
    }
    if (isBulletLine(raw) !== null) {
      const items: Array<ReadonlyArray<Inline>> = []
      while (i < lines.length) {
        const m = isBulletLine(lines[i]!)
        if (m === null) break
        items.push(parseInlines(m[1]!))
        i++
      }
      blocks.push({ _tag: "List", ordered: false, items })
      continue
    }
    if (isOrderedLine(raw) !== null) {
      const items: Array<ReadonlyArray<Inline>> = []
      while (i < lines.length) {
        const m = isOrderedLine(lines[i]!)
        if (m === null) break
        items.push(parseInlines(m[1]!))
        i++
      }
      blocks.push({ _tag: "List", ordered: true, items })
      continue
    }
    const paraLines: Array<string> = []
    while (
      i < lines.length &&
      Str.trim(lines[i]!).length > 0 &&
      isFenceLine(lines[i]!) === null &&
      isHeadingLine(lines[i]!) === null &&
      !isRuleLine(lines[i]!) &&
      !isQuoteLine(lines[i]!) &&
      isBulletLine(lines[i]!) === null &&
      isOrderedLine(lines[i]!) === null
    ) {
      paraLines.push(Str.trim(lines[i]!))
      i++
    }
    blocks.push({ _tag: "Paragraph", children: parseInlines(Arr.join(paraLines, " ")) })
  }
  return blocks
}

/**
 * Parses Markdown text into an immutable `Document`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeString = (text: string): Document => {
  const normalized = pipe(text, Str.replaceAll("\r\n", "\n"), Str.replaceAll("\r", "\n"))
  return make(parseBlocks(Str.split("\n")(normalized)))
}

const utf8Decode = new TextDecoder()
const utf8Encode = new TextEncoder()

/**
 * Decodes UTF-8 bytes into a Markdown `Document`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode = (bytes: Uint8Array): Effect.Effect<Document> =>
  Effect.sync(() => decodeString(utf8Decode.decode(bytes)))

// -- Editing & Accessors ----------------------------------------------------

/**
 * Extracts plain text from an array of inline nodes.
 *
 * @stability experimental
 * @category accessors
 * @since 0.1.0
 */
export const plainText = (inlines: ReadonlyArray<Inline>): string =>
  Arr.join(
    Arr.map(inlines, (node): string => {
      switch (node._tag) {
        case "Text":
          return node.text
        case "Code":
          return node.code
        case "Image":
          return node.alt
        case "Strong":
        case "Emphasis":
        case "Link":
          return plainText(node.children)
      }
    }),
    ""
  )

/**
 * Appends blocks to a Markdown document.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const append: {
  (blocks: ReadonlyArray<Block>): (self: Document) => Document
  (self: Document, blocks: ReadonlyArray<Block>): Document
} = dual(2, (self: Document, blocks: ReadonlyArray<Block>): Document => make([...self.blocks, ...blocks]))

/**
 * Replaces each top-level block with the blocks returned by `f`.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const flatMap: {
  (f: (block: Block) => ReadonlyArray<Block>): (self: Document) => Document
  (self: Document, f: (block: Block) => ReadonlyArray<Block>): Document
} = dual(2, (self: Document, f: (block: Block) => ReadonlyArray<Block>): Document => make(Arr.flatMap(self.blocks, f)))

// -- Serializer -------------------------------------------------------------

const serializeInlines = (inlines: ReadonlyArray<Inline>): string =>
  Arr.join(
    Arr.map(inlines, (node): string => {
      switch (node._tag) {
        case "Text":
          return node.text
        case "Strong":
          return `**${serializeInlines(node.children)}**`
        case "Emphasis":
          return `*${serializeInlines(node.children)}*`
        case "Code":
          return Str.includes("`")(node.code) ? `\`\` ${node.code} \`\`` : `\`${node.code}\``
        case "Link":
          return `[${serializeInlines(node.children)}](${node.url})`
        case "Image":
          return `![${node.alt}](${node.url})`
      }
    }),
    ""
  )

const serializeBlock = (block: Block): string => {
  switch (block._tag) {
    case "Heading":
      return `${Str.repeat(block.level)("#")} ${serializeInlines(block.children)}`
    case "Paragraph":
      return serializeInlines(block.children)
    case "CodeBlock":
      return `\`\`\`${block.language ?? ""}\n${block.code}\n\`\`\``
    case "Blockquote":
      return Arr.join(
        Arr.map(
          Str.split("\n")(Arr.join(Arr.map(block.blocks, serializeBlock), "\n\n")),
          (l) => l.length === 0 ? ">" : `> ${l}`
        ),
        "\n"
      )
    case "List":
      return Arr.join(
        Arr.map(block.items, (item, index) => `${block.ordered ? `${index + 1}.` : "-"} ${serializeInlines(item)}`),
        "\n"
      )
    case "Table": {
      const headerCells = Arr.map(block.headers, serializeInlines)
      const bodyCells = Arr.map(block.rows, (row) => Arr.map(row, serializeInlines))
      const widths = Arr.map(
        headerCells,
        (cell, idx) => Math.max(3, cell.length, ...Arr.map(bodyCells, (row) => (row[idx] ?? "").length))
      )
      const formatRow = (cells: ReadonlyArray<string>) =>
        `| ${Arr.join(Arr.map(widths, (w, idx) => Str.padEnd(w, " ")(cells[idx] ?? "")), " | ")} |`
      const sepRow = `| ${
        Arr.join(
          Arr.map(widths, (w, idx) => {
            const a = block.align[idx]
            if (a === "center") return `:${Str.repeat(Math.max(1, w - 2))("-")}:`
            if (a === "right") return `${Str.repeat(Math.max(1, w - 1))("-")}:`
            if (a === "left") return `:${Str.repeat(Math.max(1, w - 1))("-")}`
            return Str.repeat(w)("-")
          }),
          " | "
        )
      } |`
      return Arr.join([formatRow(headerCells), sepRow, ...Arr.map(bodyCells, formatRow)], "\n")
    }
    case "Rule":
      return "---"
  }
}

/**
 * Serializes a Markdown `Document` back to canonical Markdown text.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encodeString = (self: Document): string =>
  self.blocks.length === 0 ? "" : `${Arr.join(Arr.map(self.blocks, serializeBlock), "\n\n")}\n`

/**
 * Serializes a Markdown `Document` to UTF-8 bytes.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (self: Document): Effect.Effect<Uint8Array> =>
  Effect.sync(() => utf8Encode.encode(encodeString(self)))

// -- Cross-format bridges ---------------------------------------------------

const toDocxInlines = (
  inlines: ReadonlyArray<Inline>,
  style: { readonly bold?: boolean | undefined; readonly italic?: boolean | undefined } = {}
): ReadonlyArray<string | Docx.Text | Docx.Link> =>
  Arr.flatMap(inlines, (node): ReadonlyArray<string | Docx.Text | Docx.Link> => {
    switch (node._tag) {
      case "Text":
        return style.bold === true || style.italic === true ? [Docx.text(node.text, style)] : [node.text]
      case "Strong":
        return toDocxInlines(node.children, { ...style, bold: true })
      case "Emphasis":
        return toDocxInlines(node.children, { ...style, italic: true })
      case "Code":
        return [Docx.text(node.code, { ...style, style: "Code" })]
      case "Link": {
        const inner = Arr.flatMap(
          toDocxInlines(node.children, style),
          (part) => typeof part === "string" || part._tag === "Text" ? [part] : []
        )
        return [Docx.link(inner.length === 0 ? node.url : inner, node.url)]
      }
      case "Image":
        return [Docx.text(node.alt.length > 0 ? node.alt : node.url, { italic: true, color: "64748B" })]
    }
  })

/**
 * Converts a Markdown `Document` into a styled Word (`Docx.Document`).
 *
 * @stability experimental
 * @category conversion
 * @since 0.1.0
 */
export const toDocx = (self: Document): Docx.Document => {
  let usedTitle = false
  const renderBlocks = (blocks: ReadonlyArray<Block>): ReadonlyArray<Docx.Block> =>
    Arr.flatMap(blocks, (block): ReadonlyArray<Docx.Block> => {
      switch (block._tag) {
        case "Heading": {
          const content = toDocxInlines(block.children)
          if (block.level === 1 && !usedTitle) {
            usedTitle = true
            return [Docx.title(content)]
          }
          const level: 1 | 2 | 3 = block.level <= 2 ? 1 : block.level === 3 ? 2 : 3
          return [Docx.heading(level, content)]
        }
        case "Paragraph":
          return [Docx.paragraph(toDocxInlines(block.children))]
        case "CodeBlock":
          return [Docx.paragraph(block.code, { style: "Code Block" })]
        case "Blockquote":
          return [
            Docx.paragraph(
              Arr.join(
                Arr.map(
                  block.blocks,
                  (inner) => inner._tag === "Paragraph" ? plainText(inner.children) : serializeBlock(inner)
                ),
                "\n"
              ),
              { style: "Callout" }
            )
          ]
        case "List":
          return [
            block.ordered
              ? Docx.numbered(Arr.map(block.items, (item) => toDocxInlines(item)))
              : Docx.bullets(Arr.map(block.items, (item) => toDocxInlines(item)))
          ]
        case "Table": {
          const cols = Math.max(1, block.headers.length)
          const widths = Arr.makeBy(cols, () => Math.floor(468 / cols))
          return [
            Docx.table(
              [
                Arr.map(block.headers, (cell) => toDocxInlines(cell)),
                ...Arr.map(block.rows, (row) => Arr.map(row, (cell) => toDocxInlines(cell)))
              ],
              {
                header: true,
                headerFill: "0F172A",
                headerColor: "FFFFFF",
                stripeFill: "F8FAFC",
                widths,
                border: { color: "CBD5E1", width: 0.5 },
                padding: { top: 4, bottom: 4, left: 6, right: 6 },
                cell: { style: "Table Text" }
              }
            )
          ]
        }
        case "Rule":
          return [Docx.paragraph("", { bottomBorder: { color: "CBD5E1", width: 0.75, space: 6 }, spaceAfter: 8 })]
      }
    })

  return Docx.empty.pipe(
    Docx.setStyle("Normal", { font: "Arial", size: 10, color: "1E293B", spaceAfter: 7, lineHeight: 1.3 }),
    Docx.setStyle("Title", { basedOn: "Normal", size: 22, bold: true, color: "0F172A", spaceAfter: 6 }),
    Docx.setStyle("heading 1", {
      basedOn: "Normal",
      next: "Normal",
      size: 14,
      bold: true,
      color: "0F172A",
      spaceBefore: 14,
      spaceAfter: 5,
      keepWithNext: true,
      outlineLevel: 0
    }),
    Docx.setStyle("heading 2", {
      basedOn: "Normal",
      next: "Normal",
      size: 12,
      bold: true,
      color: "0F172A",
      spaceBefore: 11,
      spaceAfter: 4,
      keepWithNext: true,
      outlineLevel: 1
    }),
    Docx.setStyle("Callout", {
      basedOn: "Normal",
      italic: true,
      color: "334155",
      fill: "F8FAFC",
      indent: { left: 10, right: 10 },
      leftBorder: { color: "0F766E", width: 2.5, space: 8 },
      spaceBefore: 5,
      spaceAfter: 8
    }),
    Docx.setStyle("Code Block", {
      basedOn: "Normal",
      font: "Courier New",
      size: 9,
      color: "0F172A",
      fill: "F8FAFC",
      indent: { left: 10, right: 10 },
      leftBorder: { color: "0F766E", width: 2, space: 8 },
      spaceBefore: 4,
      spaceAfter: 8,
      lineHeight: 1.35
    }),
    Docx.setStyle("Table Text", { basedOn: "Normal", size: 9.5, spaceBefore: 3, spaceAfter: 3 }),
    Docx.setStyle("Code", { type: "character", font: "Courier New", size: 9.2, color: "0F766E" }),
    Docx.append(renderBlocks(self.blocks))
  )
}

/**
 * Converts a Markdown `Document` into a single-page `Pdf.Document`.
 *
 * @stability experimental
 * @category conversion
 * @since 0.1.0
 */
export const toPdf = (self: Document): Pdf.Document => {
  let titleText: string | undefined
  let usedTitle = false
  const pdfBlocks = Arr.flatMap(self.blocks, (block): ReadonlyArray<Pdf.Block> => {
    switch (block._tag) {
      case "Heading": {
        const text = plainText(block.children)
        if (block.level === 1 && !usedTitle) {
          usedTitle = true
          titleText = text
          return [Pdf.title(text)]
        }
        return [Pdf.heading(block.level <= 2 ? 1 : 2, text)]
      }
      case "Paragraph":
        return [Pdf.paragraph(plainText(block.children))]
      case "CodeBlock":
        return [
          Pdf.paragraph(block.code, { font: "mono", size: 9, fill: "F8FAFC", leftBorder: "0F766E", spaceAfter: 10 })
        ]
      case "Blockquote":
        return [
          Pdf.paragraph(
            Arr.join(
              Arr.map(
                block.blocks,
                (inner) => inner._tag === "Paragraph" ? plainText(inner.children) : serializeBlock(inner)
              ),
              "\n"
            ),
            { italic: true, color: "334155", fill: "F8FAFC", leftBorder: "0F766E", spaceAfter: 10 }
          )
        ]
      case "List":
        return [
          block.ordered
            ? Pdf.numbered(Arr.map(block.items, plainText))
            : Pdf.bullets(Arr.map(block.items, plainText))
        ]
      case "Table":
        return [
          Pdf.table(
            [
              Arr.map(block.headers, plainText),
              ...Arr.map(block.rows, (row) => Arr.map(row, plainText))
            ],
            { header: true, headerFill: "0F172A", headerColor: "FFFFFF", stripeFill: "F8FAFC" }
          )
        ]
      case "Rule":
        return [Pdf.rule()]
    }
  })

  const doc = Pdf.empty.pipe(Pdf.append([Pdf.page(pdfBlocks)]))
  return titleText === undefined ? doc : Pdf.setMetadata(doc, { title: titleText })
}

const escapeHtml = (text: string): string =>
  pipe(
    text,
    Str.replaceAll("&", "&amp;"),
    Str.replaceAll("<", "&lt;"),
    Str.replaceAll(">", "&gt;"),
    Str.replaceAll("\"", "&quot;"),
    Str.replaceAll("'", "&#39;")
  )

const renderHtmlInlines = (inlines: ReadonlyArray<Inline>): string =>
  Arr.join(
    Arr.map(inlines, (node): string => {
      switch (node._tag) {
        case "Text":
          return escapeHtml(node.text)
        case "Strong":
          return `<strong>${renderHtmlInlines(node.children)}</strong>`
        case "Emphasis":
          return `<em>${renderHtmlInlines(node.children)}</em>`
        case "Code":
          return `<code>${escapeHtml(node.code)}</code>`
        case "Link":
          return `<a href="${escapeHtml(node.url)}">${renderHtmlInlines(node.children)}</a>`
        case "Image":
          return `<img src="${escapeHtml(node.url)}" alt="${escapeHtml(node.alt)}">`
      }
    }),
    ""
  )

const renderHtmlBlock = (block: Block): string => {
  switch (block._tag) {
    case "Heading":
      return `<h${block.level}>${renderHtmlInlines(block.children)}</h${block.level}>`
    case "Paragraph":
      return `<p>${renderHtmlInlines(block.children)}</p>`
    case "CodeBlock": {
      const cls = block.language === undefined ? "" : ` class="language-${escapeHtml(block.language)}"`
      return `<pre><code${cls}>${escapeHtml(block.code)}</code></pre>`
    }
    case "Blockquote":
      return block.blocks.length === 0
        ? "<blockquote></blockquote>"
        : `<blockquote>\n${Arr.join(Arr.map(block.blocks, renderHtmlBlock), "\n")}\n</blockquote>`
    case "List": {
      const tag = block.ordered ? "ol" : "ul"
      if (block.items.length === 0) return `<${tag}></${tag}>`
      const items = Arr.join(Arr.map(block.items, (item) => `<li>${renderHtmlInlines(item)}</li>`), "\n")
      return `<${tag}>\n${items}\n</${tag}>`
    }
    case "Table": {
      const alignAttr = (idx: number): string => {
        const align = block.align[idx]
        return align === undefined ? "" : ` style="text-align:${align}"`
      }
      const headCells = Arr.join(
        Arr.map(block.headers, (cell, idx) => `<th${alignAttr(idx)}>${renderHtmlInlines(cell)}</th>`),
        ""
      )
      const body = block.rows.length === 0
        ? ""
        : `\n<tbody>\n${
          Arr.join(
            Arr.map(
              block.rows,
              (row) =>
                `<tr>${
                  Arr.join(
                    Arr.map(row, (cell, idx) => `<td${alignAttr(idx)}>${renderHtmlInlines(cell)}</td>`),
                    ""
                  )
                }</tr>`
            ),
            "\n"
          )
        }\n</tbody>`
      return `<table>\n<thead>\n<tr>${headCells}</tr>\n</thead>${body}\n</table>`
    }
    case "Rule":
      return "<hr>"
  }
}

/**
 * Converts a Markdown `Document` into an HTML fragment with escaped text and
 * attributes.
 *
 * @stability experimental
 * @category conversion
 * @since 0.1.0
 */
export const toHtml = (self: Document): string => Arr.join(Arr.map(self.blocks, renderHtmlBlock), "\n")
