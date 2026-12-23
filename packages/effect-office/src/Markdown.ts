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
import * as Predicate from "effect/Predicate"
import * as Record from "effect/Record"
import * as Result from "effect/Result"
import * as Schema from "effect/Schema"
import * as Str from "effect/String"
import { decodeHtmlEntityAt } from "./internal/html.ts"
import { depthExceededDocs } from "./internal/markdownState.ts"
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
 * Inline TeX math expression (`$...$`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface MathInline {
  readonly _tag: "Math"
  readonly tex: string
}

/**
 * Inline footnote reference (`[^id]`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface FootnoteRefInline {
  readonly _tag: "FootnoteRef"
  readonly id: string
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
  | MathInline
  | FootnoteRefInline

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
 * A display math block (`$$...$$`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface MathBlock {
  readonly _tag: "MathBlock"
  readonly tex: string
}

/**
 * A definition list item (`Term\n: Definition`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface DefinitionItem {
  readonly term: ReadonlyArray<Inline>
  readonly definitions: ReadonlyArray<ReadonlyArray<Inline>>
}

/**
 * A definition list block.
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface DefinitionListBlock {
  readonly _tag: "DefinitionList"
  readonly items: ReadonlyArray<DefinitionItem>
}

/**
 * A footnote definition block (`[^id]: content`).
 *
 * @stability experimental
 * @category models
 * @since 0.2.0
 */
export interface FootnoteDefBlock {
  readonly _tag: "FootnoteDef"
  readonly id: string
  readonly children: ReadonlyArray<Inline>
}

/**
 * A top-level Markdown block.
 *
 * @stability experimental
 * @category models
 * @since 0.1.0
 */
export type Block =
  | HeadingBlock
  | ParagraphBlock
  | CodeBlock
  | BlockquoteBlock
  | ListBlock
  | TableBlock
  | RuleBlock
  | MathBlock
  | DefinitionListBlock
  | FootnoteDefBlock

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

/**
 * Creates a display math block (`$$...$$`).
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const mathBlock = (tex: string): MathBlock => ({ _tag: "MathBlock", tex })

/**
 * Creates a footnote definition block (`[^id]: ...`).
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const footnoteDef = (id: string, text: string | ReadonlyArray<Inline>): FootnoteDefBlock => ({
  _tag: "FootnoteDef",
  id,
  children: typeof text === "string" ? parseInlines(text) : text
})

/**
 * Creates a definition list block (`Term\n: Definition`).
 *
 * @stability experimental
 * @category constructors
 * @since 0.2.0
 */
export const definitionList = (
  items: ReadonlyArray<
    {
      readonly term: string | ReadonlyArray<Inline>
      readonly definitions: ReadonlyArray<string | ReadonlyArray<Inline>>
    }
  >
): DefinitionListBlock => ({
  _tag: "DefinitionList",
  items: Arr.map(items, (item) => ({
    term: typeof item.term === "string" ? parseInlines(item.term) : item.term,
    definitions: Arr.map(item.definitions, (d) => typeof d === "string" ? parseInlines(d) : d)
  }))
})

// -- Inline parser ----------------------------------------------------------

const findClosing = (text: string, marker: string, from: number): number => {
  const idx = Str.indexOf(marker)(Str.slice(from)(text))
  return Option.isSome(idx) ? from + idx.value : -1
}

/** The next `$` that is not `\\$`, which is a dollar sign inside an equation. */
const findDollar = (text: string, from: number): number => {
  for (let at = findClosing(text, "$", from); at >= 0; at = findClosing(text, "$", at + 1)) {
    if (text[at - 1] !== "\\") return at
  }
  return -1
}

const maxMarkdownInlineDepth = 64
const maxMarkdownBlockDepth = 128

const parseInlinesWithRefs = (
  input: string,
  refs?: ReadonlyMap<string, string>,
  inLink = false,
  depth = 0
): ReadonlyArray<Inline> => {
  if (depth >= maxMarkdownInlineDepth) {
    return input.length === 0 ? [] : [{ _tag: "Text", text: input }]
  }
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
    if (ch === "\\" && i + 1 < input.length && /[\\`*_{}[\]()#+\-.!|$~]/.test(input[i + 1]!)) {
      buffer += input[i + 1]!
      i += 2
      continue
    }
    if (ch === "&") {
      const entity = decodeHtmlEntityAt(input, i)
      if (entity !== undefined) {
        buffer += entity[0]
        i += entity[1]
        continue
      }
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
    // Inline TeX math ($...$, Pandoc rule: no space after opening $, no space before closing $, closing $ not followed by digit)
    if (ch === "$" && input[i + 1] !== "$" && input[i + 1] !== " " && i + 1 < input.length) {
      const close = findDollar(input, i + 1)
      if (
        close > i + 1 &&
        input[close - 1] !== " " &&
        input[close + 1] !== "$" &&
        !/\d/.test(input[close + 1] ?? "")
      ) {
        const tex = Str.slice(i + 1, close)(input)
        if (!Str.includes("\n")(tex)) {
          flush()
          out.push({ _tag: "Math", tex })
          i = close + 1
          continue
        }
      }
    }
    // Angle-bracket autolinks: <https://...> or <mailto:...>
    if (!inLink && ch === "<") {
      const auto = /^<(https?:\/\/[^\s<>]+|mailto:[^\s<>]+)>/.exec(Str.slice(i)(input))
      if (auto !== null) {
        flush()
        const url = auto[1]!
        const label = Str.startsWith("mailto:")(url) ? Str.slice(7)(url) : url
        out.push({ _tag: "Link", url, children: [{ _tag: "Text", text: label }] })
        i += auto[0].length
        continue
      }
    }
    // GFM bare autolinks (https://... or http://...)
    if (!inLink && (ch === "h" || ch === "H") && (i === 0 || /[\s([>]/.test(input[i - 1]!))) {
      const bare = /^(https?:\/\/[^\s<>()]+(?:\([^\s<>()]*\)[^\s<>()]*)*)/.exec(Str.slice(i)(input))
      if (bare !== null) {
        let url = bare[1]!
        while (url.length > 0 && /[.,;:!?]$/.test(url)) {
          url = Str.slice(0, -1)(url)
        }
        flush()
        out.push({ _tag: "Link", url, children: [{ _tag: "Text", text: url }] })
        i += url.length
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
    // Footnote reference: [^id]
    if (ch === "[" && input[i + 1] === "^") {
      const closeBracket = findClosing(input, "]", i + 2)
      if (closeBracket > i + 2) {
        const id = Str.slice(i + 2, closeBracket)(input)
        if (/^[^\s\]]+$/.test(id)) {
          flush()
          out.push({ _tag: "FootnoteRef", id })
          i = closeBracket + 1
          continue
        }
      }
    }
    if (!inLink && ch === "[") {
      const closeBracket = findClosing(input, "]", i + 1)
      if (closeBracket > i && input[closeBracket + 1] === "(") {
        const closeParen = findClosing(input, ")", closeBracket + 2)
        if (closeParen > closeBracket + 1) {
          flush()
          out.push({
            _tag: "Link",
            url: Str.trim(Str.slice(closeBracket + 2, closeParen)(input)),
            children: parseInlinesWithRefs(Str.slice(i + 1, closeBracket)(input), refs, true, depth + 1)
          })
          i = closeParen + 1
          continue
        }
      }
      // Reference-style links: [text][id], [text][], or shortcut [id]
      if (closeBracket > i && refs !== undefined && refs.size > 0) {
        const label = Str.slice(i + 1, closeBracket)(input)
        if (input[closeBracket + 1] === "[") {
          const closeRef = findClosing(input, "]", closeBracket + 2)
          if (closeRef > closeBracket + 1) {
            const refKey = Str.toLowerCase(Str.trim(Str.slice(closeBracket + 2, closeRef)(input)) || label)
            const resolved = refs.get(refKey)
            if (resolved !== undefined) {
              flush()
              out.push({
                _tag: "Link",
                url: resolved,
                children: parseInlinesWithRefs(label, refs, true, depth + 1)
              })
              i = closeRef + 1
              continue
            }
          }
        } else {
          const resolved = refs.get(Str.toLowerCase(Str.trim(label)))
          if (resolved !== undefined) {
            flush()
            out.push({
              _tag: "Link",
              url: resolved,
              children: parseInlinesWithRefs(label, refs, true, depth + 1)
            })
            i = closeBracket + 1
            continue
          }
        }
      }
    }
    if (ch === "~" && input[i + 1] === "~") {
      const close = findClosing(input, "~~", i + 2)
      if (close > i + 2) {
        flush()
        out.push({
          _tag: "Strike",
          children: parseInlinesWithRefs(Str.slice(i + 2, close)(input), refs, inLink, depth + 1)
        })
        i = close + 2
        continue
      }
    }
    if ((ch === "*" && input[i + 1] === "*") || (ch === "_" && input[i + 1] === "_")) {
      const isIntraword = ch === "_" && i > 0 && /[a-zA-Z0-9_]/.test(input[i - 1]!)
      if (!isIntraword) {
        const marker = `${ch}${ch}`
        let close = findClosing(input, marker, i + 2)
        while (ch === "_" && close > i + 2 && /[a-zA-Z0-9_]/.test(input[close + 2] ?? "")) {
          close = findClosing(input, marker, close + 2)
        }
        if (close > i + 2) {
          flush()
          out.push({
            _tag: "Strong",
            children: parseInlinesWithRefs(Str.slice(i + 2, close)(input), refs, inLink, depth + 1)
          })
          i = close + 2
          continue
        }
      }
    }
    if (ch === "*" || ch === "_") {
      const isIntraword = ch === "_" && i > 0 && /[a-zA-Z0-9_]/.test(input[i - 1]!)
      if (!isIntraword) {
        let close = findClosing(input, ch, i + 1)
        while (ch === "_" && close > i + 1 && /[a-zA-Z0-9_]/.test(input[close + 1] ?? "")) {
          close = findClosing(input, ch, close + 1)
        }
        if (close > i + 1 && input[i + 1] !== " ") {
          flush()
          out.push({
            _tag: "Emphasis",
            children: parseInlinesWithRefs(Str.slice(i + 1, close)(input), refs, inLink, depth + 1)
          })
          i = close + 1
          continue
        }
      }
    }
    buffer += ch
    i++
  }
  flush()
  return out
}

/**
 * Parses Markdown inline syntax (bold, italic, code, math, footnotes, links,
 * autolinks, images, HTML entities, and escapes).
 *
 * @stability experimental
 * @category decoding
 * @since 0.1.0
 */
export const parseInlines = (input: string): ReadonlyArray<Inline> => parseInlinesWithRefs(input)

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
const isFootnoteDefLine = (line: string): RegExpExecArray | null =>
  /^\[\^([^\s\]]+)\]:\s*(.*)$/.exec(Str.trimStart(line))
const isLinkDefLine = (line: string): RegExpExecArray | null =>
  /^\[([^\]^][^\]]*)\]:\s*<?([^\s>]+)>?(?:\s+["'(].*["')])?\s*$/.exec(Str.trim(line))
const isDefLine = (line: string): RegExpExecArray | null => /^:\s+(.*)$/.exec(line)

const collectLinkDefs = (lines: ReadonlyArray<string>): {
  readonly refs: ReadonlyMap<string, string>
  readonly bodyLines: ReadonlyArray<string>
} => {
  const refs = new Map<string, string>()
  const bodyLines: Array<string> = []
  let inFence: string | undefined
  for (const raw of lines) {
    if (inFence !== undefined) {
      if (Str.startsWith(inFence)(Str.trimStart(raw))) inFence = undefined
      bodyLines.push(raw)
      continue
    }
    const fence = isFenceLine(raw)
    if (fence !== null) {
      inFence = fence[1]!
      bodyLines.push(raw)
      continue
    }
    const linkDef = isLinkDefLine(raw)
    if (linkDef !== null) {
      refs.set(Str.toLowerCase(Str.trim(linkDef[1]!)), linkDef[2]!)
      continue
    }
    bodyLines.push(raw)
  }
  return { refs, bodyLines }
}

const parseBlocks = (
  lines: ReadonlyArray<string>,
  refs?: ReadonlyMap<string, string>,
  depth = 0,
  state?: { depthExceeded: boolean }
): ReadonlyArray<Block> => {
  const blocks: Array<Block> = []
  const parseInl = (s: string) => parseInlinesWithRefs(s, refs)
  let i = 0
  while (i < lines.length) {
    const raw = lines[i]!
    const trimmed = Str.trim(raw)
    if (trimmed.length === 0) {
      i++
      continue
    }
    // Display math block: $$...$$ on one line or across multiple lines
    if (Str.startsWith("$$")(trimmed)) {
      if (trimmed.length > 4 && Str.endsWith("$$")(trimmed)) {
        blocks.push(mathBlock(Str.trim(Str.slice(2, -2)(trimmed))))
        i++
        continue
      }
      const mathLines: Array<string> = []
      const firstRest = Str.trim(Str.slice(2)(trimmed))
      if (firstRest.length > 0) mathLines.push(firstRest)
      i++
      while (i < lines.length && Str.trim(lines[i]!) !== "$$") {
        mathLines.push(lines[i]!)
        i++
      }
      if (i < lines.length) i++
      blocks.push(mathBlock(Arr.join(mathLines, "\n")))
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
    const fnDef = isFootnoteDefLine(raw)
    if (fnDef !== null) {
      const id = fnDef[1]!
      const parts = [fnDef[2]!]
      i++
      while (i < lines.length && (Str.startsWith("  ")(lines[i]!) || Str.startsWith("\t")(lines[i]!))) {
        parts.push(Str.trim(lines[i]!))
        i++
      }
      blocks.push({ _tag: "FootnoteDef", id, children: parseInl(Str.trim(Arr.join(parts, " "))) })
      continue
    }
    const headingMatch = isHeadingLine(raw)
    if (headingMatch !== null) {
      const level = headingMatch[1]!.length as 1 | 2 | 3 | 4 | 5 | 6
      const text = Str.replace(/\s+#+\s*$/, "")(headingMatch[2]!)
      blocks.push({ _tag: "Heading", level, children: parseInl(text) })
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
      if (depth >= maxMarkdownBlockDepth) {
        if (state !== undefined) state.depthExceeded = true
        blocks.push({ _tag: "Paragraph", children: parseInl(Arr.join(inner, "\n")) })
      } else {
        blocks.push(blockquote(parseBlocks(inner, refs, depth + 1, state)))
      }
      continue
    }
    if (Str.includes("|")(raw) && i + 1 < lines.length) {
      const align = parseTableSeparator(lines[i + 1]!)
      if (align !== undefined) {
        const headers = Arr.map(splitTableRow(raw), parseInl)
        const rows: Array<ReadonlyArray<ReadonlyArray<Inline>>> = []
        i += 2
        while (i < lines.length && Str.trim(lines[i]!).length > 0 && Str.includes("|")(lines[i]!)) {
          rows.push(Arr.map(splitTableRow(lines[i]!), parseInl))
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
          items.push(parseInl(taskMatch[2]!))
        } else {
          checked.push(undefined)
          items.push(parseInl(m[1]!))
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
        items.push(parseInl(m[1]!))
        i++
      }
      blocks.push({ _tag: "List", ordered: true, items })
      continue
    }
    // Definition list: Term line followed immediately by `: definition`
    if (i + 1 < lines.length && isDefLine(lines[i + 1]!) !== null) {
      const dlItems: Array<DefinitionItem> = []
      while (
        i < lines.length && Str.trim(lines[i]!).length > 0 && i + 1 < lines.length && isDefLine(lines[i + 1]!) !== null
      ) {
        const term = parseInl(Str.trim(lines[i]!))
        i++
        const defs: Array<ReadonlyArray<Inline>> = []
        while (i < lines.length) {
          const dm = isDefLine(lines[i]!)
          if (dm === null) break
          defs.push(parseInl(Str.trim(dm[1]!)))
          i++
        }
        dlItems.push({ term, definitions: defs })
        if (
          i < lines.length && Str.trim(lines[i]!).length === 0 && i + 2 < lines.length &&
          isDefLine(lines[i + 2]!) !== null
        ) {
          i++
        }
      }
      blocks.push({ _tag: "DefinitionList", items: dlItems })
      continue
    }
    const paraLines: Array<string> = []
    while (
      i < lines.length &&
      Str.trim(lines[i]!).length > 0 &&
      !Str.startsWith("$$")(Str.trim(lines[i]!)) &&
      isFenceLine(lines[i]!) === null &&
      isFootnoteDefLine(lines[i]!) === null &&
      isHeadingLine(lines[i]!) === null &&
      !isRuleLine(lines[i]!) &&
      !isQuoteLine(lines[i]!) &&
      isBulletLine(lines[i]!) === null &&
      isOrderedLine(lines[i]!) === null &&
      !(i + 1 < lines.length && isDefLine(lines[i + 1]!) !== null)
    ) {
      paraLines.push(Str.trim(lines[i]!))
      i++
    }
    blocks.push({ _tag: "Paragraph", children: parseInl(Arr.join(paraLines, " ")) })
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
  if (!Predicate.isObject(value) || Arr.isArray(value)) {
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
  const { bodyLines, refs } = collectLinkDefs(body)
  const state = { depthExceeded: false }
  const doc = make(parseBlocks(bodyLines, refs, 0, state), frontmatter)
  if (state.depthExceeded) depthExceededDocs.add(doc)
  return doc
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
        case "Math":
          return node.tex
        case "FootnoteRef":
          return `[${node.id}]`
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
} = dual(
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
} = dual(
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
} = dual(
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
} = dual(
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
        case "Math":
          return `$${node.tex}$`
        case "FootnoteRef":
          return `[^${node.id}]`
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
      const widths = Arr.map(headerCells, (cell) => Math.max(3, cell.length))
      let totalCellChars = 0
      for (const c of headerCells) totalCellChars += c.length
      let totalBodyCells = 0
      for (const row of bodyCells) {
        const len = Math.min(row.length, widths.length)
        totalBodyCells += len
        for (let idx = 0; idx < len; idx++) {
          const cellLen = row[idx]!.length
          totalCellChars += cellLen
          if (cellLen > widths[idx]!) widths[idx] = cellLen
        }
      }
      const totalRows = 1 + bodyCells.length
      let rowWidthSum = 0
      for (const w of widths) rowWidthSum += w
      const compact = rowWidthSum > Math.floor((totalCellChars + 250_000) / totalRows) ||
        (bodyCells.length > 0 && widths.length > Math.floor((totalBodyCells + 250_000) / bodyCells.length))
      if (compact) {
        const formatCompact = (cells: ReadonlyArray<string>) => `| ${Arr.join(cells.slice(0, widths.length), " | ")} |`
        const sepRow = `| ${
          Arr.join(
            Arr.map(widths, (_w, idx) => {
              const a = block.align[idx]
              if (a === "center") return ":---:"
              if (a === "right") return "---:"
              if (a === "left") return ":---"
              return "---"
            }),
            " | "
          )
        } |`
        return Arr.join([formatCompact(headerCells), sepRow, ...Arr.map(bodyCells, formatCompact)], "\n")
      }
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
    case "MathBlock":
      return `$$\n${block.tex}\n$$`
    case "FootnoteDef":
      return `[^${block.id}]: ${serializeInlines(block.children)}`
    case "DefinitionList":
      return Arr.join(
        Arr.map(
          block.items,
          (item) =>
            `${serializeInlines(item.term)}\n${
              Arr.join(Arr.map(item.definitions, (d) => `: ${serializeInlines(d)}`), "\n")
            }`
        ),
        "\n\n"
      )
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
