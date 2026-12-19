/**
 * Parse, edit, and serialize Markdown documents.
 *
 * A `Document` is an immutable AST of blocks and inlines. Edit it with `flatMap`
 * and `append`, or serialize back to canonical Markdown. For cross-format
 * conversion to Word, PDF, or HTML, use the `Convert` module.
 *
 * @stability experimental
 * @since 0.1.0
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import * as Toml from "effect/encoding/Toml"
import * as Yaml from "effect/encoding/Yaml"
import { dual } from "effect/Function"
import * as Option from "effect/Option"
import * as Pipeable from "effect/Pipeable"
import * as Record from "effect/Record"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import * as Str from "effect/String"
import { normalizeNewlines, utf8Decode, utf8Encode } from "./internal/text.ts"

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
 * Strikethrough (`~~...~~`) inline span.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export interface StrikeInline {
  readonly _tag: "Strike"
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
export type Inline =
  | TextInline
  | StrongInline
  | EmphasisInline
  | StrikeInline
  | CodeInline
  | LinkInline
  | ImageInline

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
  readonly checked?: ReadonlyArray<boolean | undefined> | undefined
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
  readonly frontmatter?: Readonly<Record<string, unknown>> | undefined
  readonly blocks: ReadonlyArray<Block>
}

const make = (
  blocks: ReadonlyArray<Block>,
  frontmatter?: Readonly<Record<string, unknown>>
): Document => ({
  _tag: "Markdown",
  ...(frontmatter === undefined ? {} : { frontmatter }),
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
export const empty: Document = /*#__PURE__*/ make([])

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
    if (ch === "~" && input[i + 1] === "~") {
      const close = findClosing(input, "~~", i + 2)
      if (close > i + 2) {
        flush()
        out.push({ _tag: "Strike", children: parseInlines(Str.slice(i + 2, close)(input)) })
        i = close + 2
        continue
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
  if (Str.endsWith("|")(trimmed) && !Str.endsWith("\\|")(trimmed)) trimmed = Str.slice(0, -1)(trimmed)
  const cells: Array<string> = []
  let current = ""
  let inCode = false
  for (let i = 0; i < trimmed.length; i++) {
    const ch = trimmed[i]!
    if (ch === "\\" && trimmed[i + 1] === "|") {
      current += "|"
      i++
      continue
    }
    if (ch === "`") {
      inCode = !inCode
      current += ch
      continue
    }
    if (ch === "|" && !inCode) {
      cells.push(Str.trim(current))
      current = ""
      continue
    }
    current += ch
  }
  cells.push(Str.trim(current))
  return cells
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
      const checked: Array<boolean | undefined> = []
      let hasTask = false
      while (i < lines.length) {
        const m = isBulletLine(lines[i]!)
        if (m === null) break
        const taskMatch = /^\[([ xX])\]\s+(.*)$/.exec(m[1]!)
        if (taskMatch !== null) {
          hasTask = true
          checked.push(taskMatch[1] !== " ")
          items.push(parseInlines(taskMatch[2]!))
        } else {
          checked.push(undefined)
          items.push(parseInlines(m[1]!))
        }
        i++
      }
      blocks.push({ _tag: "List", ordered: false, items, ...(hasTask ? { checked } : {}) })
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

const extractFrontmatter = (
  lines: ReadonlyArray<string>
): {
  readonly frontmatter: Readonly<Record<string, unknown>> | undefined
  readonly body: ReadonlyArray<string>
} => {
  if (lines.length < 2) return { frontmatter: undefined, body: lines }
  const first = Str.trim(lines[0]!)
  const kind = first === "---" ? "yaml" : first === "+++" ? "toml" : undefined
  if (kind === undefined) return { frontmatter: undefined, body: lines }
  let endIndex = -1
  for (let i = 1; i < lines.length; i++) {
    const trimmed = Str.trim(lines[i]!)
    if ((kind === "yaml" && (trimmed === "---" || trimmed === "...")) || (kind === "toml" && trimmed === "+++")) {
      endIndex = i
      break
    }
  }
  if (endIndex < 1) return { frontmatter: undefined, body: lines }
  const source = Arr.join(Arr.take(Arr.drop(lines, 1), endIndex - 1), "\n")
  const parsed = kind === "yaml" ? Yaml.parse(source) : Toml.parse(source)
  if (Result.isFailure(parsed)) return { frontmatter: undefined, body: lines }
  const value = parsed.success
  if (typeof value !== "object" || value === null || Arr.isArray(value)) {
    return { frontmatter: undefined, body: lines }
  }
  return {
    frontmatter: value as Readonly<Record<string, unknown>>,
    body: Arr.drop(lines, endIndex + 1)
  }
}

/**
 * Parses Markdown text (including optional YAML `---` or TOML `+++`
 * frontmatter via `effect/encoding/Yaml` and `effect/encoding/Toml`) into an
 * immutable `Document`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeString = (text: string): Document => {
  const { body, frontmatter } = extractFrontmatter(Str.split("\n")(normalizeNewlines(text)))
  return make(parseBlocks(body), frontmatter)
}

/**
 * Decodes UTF-8 bytes into a Markdown `Document`.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decode = (bytes: Uint8Array): Effect.Effect<Document> => Effect.sync(() => decodeString(utf8Decode(bytes)))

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
        case "Strike":
        case "Link":
          return plainText(node.children)
      }
    }),
    ""
  )

/**
 * Decodes a Markdown document's YAML/TOML frontmatter through an Effect
 * `Schema`, returning `SchemaError` when missing required fields or invalid.
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const decodeFrontmatter: {
  <S extends Schema.Top>(
    schema: S
  ): (self: Document) => Effect.Effect<S["Type"], Schema.SchemaError, S["DecodingServices"]>
  <S extends Schema.Top>(
    self: Document,
    schema: S
  ): Effect.Effect<S["Type"], Schema.SchemaError, S["DecodingServices"]>
} = /*#__PURE__*/ dual(
  2,
  <S extends Schema.Top>(
    self: Document,
    schema: S
  ): Effect.Effect<S["Type"], Schema.SchemaError, S["DecodingServices"]> => {
    const raw: unknown = self.frontmatter ?? {}
    return Schema.decodeUnknownEffect(schema, { errors: "all" })(raw)
  }
)

/**
 * Sets or removes YAML frontmatter metadata on a Markdown document.
 *
 * @stability experimental
 * @category editing
 * @since 0.1.0
 */
export const setFrontmatter: {
  (frontmatter: Readonly<Record<string, unknown>> | undefined): (self: Document) => Document
  (self: Document, frontmatter: Readonly<Record<string, unknown>> | undefined): Document
} = /*#__PURE__*/ dual(
  2,
  (self: Document, frontmatter: Readonly<Record<string, unknown>> | undefined): Document =>
    make(self.blocks, frontmatter)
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
} = /*#__PURE__*/ dual(
  2,
  (self: Document, blocks: ReadonlyArray<Block>): Document => make([...self.blocks, ...blocks], self.frontmatter)
)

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
} = /*#__PURE__*/ dual(
  2,
  (self: Document, f: (block: Block) => ReadonlyArray<Block>): Document =>
    make(Arr.flatMap(self.blocks, f), self.frontmatter)
)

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
        case "Strike":
          return `~~${serializeInlines(node.children)}~~`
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
        Arr.map(block.items, (item, index) => {
          const check = block.checked?.[index]
          const taskPrefix = check === undefined ? "" : check ? "[x] " : "[ ] "
          return `${block.ordered ? `${index + 1}.` : "-"} ${taskPrefix}${serializeInlines(item)}`
        }),
        "\n"
      )
    case "Table": {
      const serializeCell = (inlines: ReadonlyArray<Inline>): string =>
        Str.replaceAll("|", "\\|")(serializeInlines(inlines))
      const headerCells = Arr.map(block.headers, serializeCell)
      const bodyCells = Arr.map(block.rows, (row) => Arr.map(row, serializeCell))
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
export const encodeString = (self: Document): string => {
  let header = ""
  if (self.frontmatter !== undefined && Record.keys(self.frontmatter).length > 0) {
    const serialized = Yaml.stringify(self.frontmatter)
    if (Result.isSuccess(serialized)) {
      header = `---\n${serialized.success}---\n`
    }
  }
  const body = self.blocks.length === 0 ? "" : `${Arr.join(Arr.map(self.blocks, serializeBlock), "\n\n")}\n`
  if (header.length === 0) return body
  return body.length === 0 ? header : `${header}\n${body}`
}

/**
 * Serializes a Markdown `Document` to UTF-8 bytes.
 *
 * @stability experimental
 * @category encoding
 * @since 0.1.0
 */
export const encode = (self: Document): Effect.Effect<Uint8Array> =>
  Effect.sync(() => self.pipe(encodeString, utf8Encode))
