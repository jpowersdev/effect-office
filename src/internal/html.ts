import * as Arr from "effect/Array"
import { pipe } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import {
  type IrAlign,
  type IrBlock,
  type IrDocument,
  type IrInline,
  normalizeInlines,
  trimInlines
} from "./document.ts"

// -- HTML writer ------------------------------------------------------------

const escapeHtml = (text: string): string =>
  pipe(
    text,
    Str.replaceAll("&", "&amp;"),
    Str.replaceAll("<", "&lt;"),
    Str.replaceAll(">", "&gt;"),
    Str.replaceAll("\"", "&quot;"),
    Str.replaceAll("'", "&#39;")
  )

const renderInlines = (inlines: ReadonlyArray<IrInline>): string =>
  Arr.join(
    Arr.map(inlines, (node): string => {
      switch (node._tag) {
        case "Text":
          return escapeHtml(node.text)
        case "Strong":
          return `<strong>${renderInlines(node.children)}</strong>`
        case "Emphasis":
          return `<em>${renderInlines(node.children)}</em>`
        case "Strike":
          return `<del>${renderInlines(node.children)}</del>`
        case "Code":
          return `<code>${escapeHtml(node.code)}</code>`
        case "Link":
          return `<a href="${escapeHtml(node.url)}">${renderInlines(node.children)}</a>`
        case "Image":
          return `<img src="${escapeHtml(node.url)}" alt="${escapeHtml(node.alt)}">`
        case "HardBreak":
          return "<br>"
      }
    }),
    ""
  )

const renderListItem = (blocks: ReadonlyArray<IrBlock>): string => {
  if (blocks.length === 1 && blocks[0]!._tag === "Paragraph") {
    return `<li>${renderInlines(blocks[0]!.children)}</li>`
  }
  return `<li>\n${Arr.join(Arr.map(blocks, renderBlock), "\n")}\n</li>`
}

const renderBlock = (block: IrBlock): string => {
  switch (block._tag) {
    case "Heading":
      return `<h${block.level}>${renderInlines(block.children)}</h${block.level}>`
    case "Paragraph":
      return `<p>${renderInlines(block.children)}</p>`
    case "CodeBlock": {
      const cls = block.language === undefined ? "" : ` class="language-${escapeHtml(block.language)}"`
      return `<pre><code${cls}>${escapeHtml(block.code)}</code></pre>`
    }
    case "Blockquote":
      return block.blocks.length === 0
        ? "<blockquote></blockquote>"
        : `<blockquote>\n${Arr.join(Arr.map(block.blocks, renderBlock), "\n")}\n</blockquote>`
    case "List": {
      const tag = block.ordered ? "ol" : "ul"
      if (block.items.length === 0) return `<${tag}></${tag}>`
      return `<${tag}>\n${Arr.join(Arr.map(block.items, renderListItem), "\n")}\n</${tag}>`
    }
    case "Table": {
      const alignAttr = (idx: number): string => {
        const align = block.align[idx]
        return align === undefined ? "" : ` style="text-align:${align}"`
      }
      const headCells = Arr.join(
        Arr.map(block.headers, (cell, idx) => `<th${alignAttr(idx)}>${renderInlines(cell)}</th>`),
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
                    Arr.map(row, (cell, idx) => `<td${alignAttr(idx)}>${renderInlines(cell)}</td>`),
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

export const writeHtml = (doc: IrDocument): string => Arr.join(Arr.map(doc.blocks, renderBlock), "\n")

// -- HTML reader ------------------------------------------------------------

interface HtmlElement {
  readonly _tag: "Element"
  readonly name: string
  readonly attrs: Readonly<Record<string, string>>
  readonly children: Array<HtmlNode>
}

interface HtmlText {
  readonly _tag: "Text"
  readonly text: string
}

type HtmlNode = HtmlElement | HtmlText

const namedEntities: Readonly<Record<string, string>> = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: "\"",
  apos: "'",
  nbsp: " ",
  mdash: "\u2014",
  ndash: "\u2013",
  hellip: "\u2026",
  lsquo: "\u2018",
  rsquo: "\u2019",
  ldquo: "\u201C",
  rdquo: "\u201D",
  copy: "\u00A9",
  reg: "\u00AE",
  trade: "\u2122"
}

const decodeEntities = (input: string): string => {
  const parts: Array<string> = []
  let last = 0
  for (const match of Str.matchAll(/&(?:#x([0-9a-fA-F]+)|#(\d+)|([a-zA-Z]+));/g)(input)) {
    const index = match.index ?? 0
    if (index > last) parts.push(Str.slice(last, index)(input))
    const raw = match[0]
    const hex = match[1]
    const dec = match[2]
    const name = match[3]
    let decoded = raw
    if (hex !== undefined) {
      const code = Number.parseInt(hex, 16)
      if (Number.isFinite(code) && code >= 0 && code <= 0x10ffff) decoded = String.fromCodePoint(code)
    } else if (dec !== undefined) {
      const code = Option.getOrElse(Num.parse(dec), () => Number.NaN)
      if (Number.isFinite(code) && code >= 0 && code <= 0x10ffff) decoded = String.fromCodePoint(code)
    } else if (name !== undefined) {
      decoded = namedEntities[Str.toLowerCase(name)] ?? raw
    }
    parts.push(decoded)
    last = index + raw.length
  }
  if (last === 0) return input
  if (last < input.length) parts.push(Str.slice(last)(input))
  return Arr.join(parts, "")
}

const voidTags = new Set([
  "area",
  "base",
  "br",
  "col",
  "embed",
  "hr",
  "img",
  "input",
  "link",
  "meta",
  "param",
  "source",
  "track",
  "wbr"
])

const rawTextTags = new Set(["script", "style", "noscript", "template"])
const skippedTags = new Set(["script", "style", "noscript", "template", "svg"])

const autoCloseParent = (stack: Array<HtmlElement>, nextTag: string): void => {
  const top = stack[stack.length - 1]
  if (top === undefined) return
  if (
    top.name === "p" &&
    (nextTag === "p" ||
      nextTag === "div" ||
      nextTag === "blockquote" ||
      nextTag === "pre" ||
      nextTag === "ul" ||
      nextTag === "ol" ||
      nextTag === "table" ||
      nextTag === "hr" ||
      /^h[1-6]$/.test(nextTag))
  ) {
    stack.pop()
    return
  }
  if (top.name === "li" && nextTag === "li") {
    stack.pop()
    return
  }
  if ((top.name === "td" || top.name === "th") && (nextTag === "td" || nextTag === "th" || nextTag === "tr")) {
    stack.pop()
    return
  }
  if (top.name === "tr" && nextTag === "tr") {
    stack.pop()
  }
}

const parseAttributes = (raw: string): Readonly<Record<string, string>> => {
  const attrs: Record<string, string> = {}
  const pattern = /([^\s=/>"']+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+)))?/g
  for (const match of Str.matchAll(pattern)(raw)) {
    const key = Str.toLowerCase(match[1] ?? "")
    if (key.length === 0) continue
    const value = match[2] ?? match[3] ?? match[4] ?? ""
    attrs[key] = decodeEntities(value)
  }
  return attrs
}

const parseHtmlTree = (html: string): HtmlElement => {
  const root: HtmlElement = { _tag: "Element", name: "#root", attrs: {}, children: [] }
  const stack: Array<HtmlElement> = [root]
  let i = 0

  while (i < html.length) {
    const ltOpt = Str.indexOf("<")(Str.slice(i)(html))
    if (Option.isNone(ltOpt)) {
      stack[stack.length - 1]!.children.push({ _tag: "Text", text: decodeEntities(Str.slice(i)(html)) })
      break
    }
    const lt = i + ltOpt.value
    if (lt > i) {
      stack[stack.length - 1]!.children.push({ _tag: "Text", text: decodeEntities(Str.slice(i, lt)(html)) })
    }

    // Comment
    if (Str.startsWith("<!--")(Str.slice(lt)(html))) {
      const endOpt = Str.indexOf("-->")(Str.slice(lt + 4)(html))
      i = Option.isSome(endOpt) ? lt + 4 + endOpt.value + 3 : html.length
      continue
    }

    // Doctype or processing instruction
    if (html[lt + 1] === "!" || html[lt + 1] === "?") {
      const gtOpt = Str.indexOf(">")(Str.slice(lt + 2)(html))
      i = Option.isSome(gtOpt) ? lt + 2 + gtOpt.value + 1 : html.length
      continue
    }

    // Closing tag
    if (html[lt + 1] === "/") {
      const gtOpt = Str.indexOf(">")(Str.slice(lt + 2)(html))
      if (Option.isNone(gtOpt)) break
      const closeName = Str.toLowerCase(Str.trim(Str.slice(lt + 2, lt + 2 + gtOpt.value)(html)))
      for (let k = stack.length - 1; k >= 1; k--) {
        if (stack[k]!.name === closeName) {
          stack.length = k
          break
        }
      }
      i = lt + 2 + gtOpt.value + 1
      continue
    }

    // Opening tag (scan respecting quotes)
    let j = lt + 1
    let quote: string | undefined
    while (j < html.length) {
      const ch = html[j]!
      if (quote !== undefined) {
        if (ch === quote) quote = undefined
      } else if (ch === "\"" || ch === "'") {
        quote = ch
      } else if (ch === ">") {
        break
      }
      j++
    }
    if (j >= html.length) {
      stack[stack.length - 1]!.children.push({ _tag: "Text", text: decodeEntities(Str.slice(lt)(html)) })
      break
    }

    const inside = Str.slice(lt + 1, j)(html)
    const selfClosing = Str.endsWith("/")(Str.trimEnd(inside))
    const cleaned = selfClosing ? Str.trimEnd(Str.slice(0, -1)(Str.trimEnd(inside))) : inside
    const nameMatch = /^([a-zA-Z][a-zA-Z0-9:-]*)/.exec(cleaned)
    if (nameMatch === null) {
      stack[stack.length - 1]!.children.push({ _tag: "Text", text: "<" })
      i = lt + 1
      continue
    }

    const tagName = Str.toLowerCase(nameMatch[1]!)
    const attrStr = Str.slice(nameMatch[1]!.length)(cleaned)
    const attrs = parseAttributes(attrStr)

    autoCloseParent(stack, tagName)

    const elem: HtmlElement = { _tag: "Element", name: tagName, attrs, children: [] }
    stack[stack.length - 1]!.children.push(elem)
    i = j + 1

    if (rawTextTags.has(tagName) && !selfClosing) {
      const closePattern = new RegExp(`</${tagName}\\s*>`, "i")
      const rest = Str.slice(i)(html)
      const closeMatch = closePattern.exec(rest)
      if (closeMatch !== null) {
        i += closeMatch.index + closeMatch[0].length
      } else {
        i = html.length
      }
      continue
    }

    if (!selfClosing && !voidTags.has(tagName)) {
      stack.push(elem)
    }
  }

  return root
}

const collapseWhitespace = (text: string): string => Str.replace(/\s+/g, " ")(text)

const collectRawText = (nodes: ReadonlyArray<HtmlNode>): string =>
  Arr.join(
    Arr.map(nodes, (node): string => {
      if (node._tag === "Text") return node.text
      if (node.name === "br") return "\n"
      return collectRawText(node.children)
    }),
    ""
  )

const decodeDataUrlImage = (url: string): Uint8Array | undefined => {
  const match = /^data:image\/(?:png|jpeg|jpg);base64,([A-Za-z0-9+/=\s]+)$/i.exec(url)
  if (match === null) return undefined
  try {
    const clean = Str.replace(/\s+/g, "")(match[1]!)
    const binary = atob(clean)
    const bytes = new Uint8Array(binary.length)
    for (let i = 0; i < binary.length; i++) bytes[i] = Option.getOrElse(Str.charCodeAt(i)(binary), () => 0)
    return bytes
  } catch {
    return undefined
  }
}

const isBlockElement = (name: string): boolean =>
  name === "h1" ||
  name === "h2" ||
  name === "h3" ||
  name === "h4" ||
  name === "h5" ||
  name === "h6" ||
  name === "p" ||
  name === "pre" ||
  name === "blockquote" ||
  name === "ul" ||
  name === "ol" ||
  name === "table" ||
  name === "hr" ||
  name === "div" ||
  name === "section" ||
  name === "article" ||
  name === "main" ||
  name === "header" ||
  name === "footer" ||
  name === "nav" ||
  name === "aside" ||
  name === "figure" ||
  name === "figcaption" ||
  name === "details" ||
  name === "summary" ||
  name === "html" ||
  name === "body" ||
  name === "head"

const extractInlines = (nodes: ReadonlyArray<HtmlNode>): ReadonlyArray<IrInline> =>
  normalizeInlines(
    Arr.flatMap(nodes, (node): ReadonlyArray<IrInline> => {
      if (node._tag === "Text") {
        const text = collapseWhitespace(node.text)
        return text.length === 0 ? [] : [{ _tag: "Text", text }]
      }
      if (skippedTags.has(node.name)) return []
      switch (node.name) {
        case "strong":
        case "b":
          return [{ _tag: "Strong", children: extractInlines(node.children) }]
        case "em":
        case "i":
          return [{ _tag: "Emphasis", children: extractInlines(node.children) }]
        case "del":
        case "s":
        case "strike":
          return [{ _tag: "Strike", children: extractInlines(node.children) }]
        case "code":
        case "kbd":
        case "samp":
        case "tt":
          return [{ _tag: "Code", code: collectRawText(node.children) }]
        case "a": {
          const href = node.attrs.href
          const children = extractInlines(node.children)
          return href === undefined ? children : [{ _tag: "Link", url: href, children }]
        }
        case "img": {
          const src = node.attrs.src ?? ""
          const alt = node.attrs.alt ?? ""
          const bytes = decodeDataUrlImage(src)
          return [{ _tag: "Image", url: src, alt, ...(bytes === undefined ? {} : { bytes }) }]
        }
        case "br":
          return [{ _tag: "HardBreak" }]
        default:
          return extractInlines(node.children)
      }
    })
  )

const parseCellAlign = (elem: HtmlElement): IrAlign => {
  const style = elem.attrs.style ?? ""
  const match = /text-align\s*:\s*(left|center|right)/i.exec(style)
  const raw = Str.toLowerCase(match?.[1] ?? elem.attrs.align ?? "")
  if (raw === "left") return "left"
  if (raw === "center") return "center"
  if (raw === "right") return "right"
  return undefined
}

const collectRows = (table: HtmlElement): ReadonlyArray<HtmlElement> => {
  const rows: Array<HtmlElement> = []
  const visit = (nodes: ReadonlyArray<HtmlNode>) => {
    for (const node of nodes) {
      if (node._tag !== "Element") continue
      if (node.name === "tr") rows.push(node)
      else if (node.name === "thead" || node.name === "tbody" || node.name === "tfoot") visit(node.children)
    }
  }
  visit(table.children)
  return rows
}

const extractTable = (table: HtmlElement): ReadonlyArray<IrBlock> => {
  const trs = collectRows(table)
  if (trs.length === 0) return []
  const rowCells = Arr.map(
    trs,
    (tr) =>
      Arr.filter(tr.children, (n): n is HtmlElement => n._tag === "Element" && (n.name === "th" || n.name === "td"))
  )
  const nonEmpty = Arr.filter(rowCells, (cells) => cells.length > 0)
  if (nonEmpty.length === 0) return []
  const first = nonEmpty[0]!
  const headers = Arr.map(first, (cell) => trimInlines(extractInlines(cell.children)))
  const align = Arr.map(first, parseCellAlign)
  const rows = Arr.map(
    Arr.drop(nonEmpty, 1),
    (cells) => Arr.map(cells, (cell) => trimInlines(extractInlines(cell.children)))
  )
  return [{ _tag: "Table", headers, align, rows }]
}

const extractCodeBlock = (pre: HtmlElement): IrBlock => {
  const codeElem = Arr.filter(
    pre.children,
    (n): n is HtmlElement => n._tag === "Element" && n.name === "code"
  )[0]
  const rawClass = codeElem?.attrs.class ?? pre.attrs.class ?? ""
  const langMatch = /(?:^|\s)language-([^\s]+)/.exec(rawClass)
  const language = langMatch?.[1]
  const raw = collectRawText(codeElem !== undefined ? codeElem.children : pre.children)
  const normalized = pipe(raw, Str.replaceAll("\r\n", "\n"), Str.replaceAll("\r", "\n"))
  const code = Str.endsWith("\n")(normalized) ? Str.slice(0, -1)(normalized) : normalized
  return { _tag: "CodeBlock", ...(language === undefined ? {} : { language }), code }
}

const extractBlocks = (
  nodes: ReadonlyArray<HtmlNode>,
  meta: { title?: string | undefined }
): ReadonlyArray<IrBlock> => {
  const blocks: Array<IrBlock> = []
  let inlineBuf: Array<HtmlNode> = []

  const flushInline = () => {
    if (inlineBuf.length === 0) return
    const inlines = trimInlines(extractInlines(inlineBuf))
    inlineBuf = []
    if (inlines.length > 0) blocks.push({ _tag: "Paragraph", children: inlines })
  }

  for (const node of nodes) {
    if (node._tag === "Text") {
      inlineBuf.push(node)
      continue
    }
    if (skippedTags.has(node.name)) continue
    if (node.name === "head") {
      const titleEl = Arr.filter(
        node.children,
        (n): n is HtmlElement => n._tag === "Element" && n.name === "title"
      )[0]
      if (titleEl !== undefined) {
        const title = Str.trim(collapseWhitespace(collectRawText(titleEl.children)))
        if (title.length > 0) meta.title = title
      }
      continue
    }
    if (!isBlockElement(node.name)) {
      inlineBuf.push(node)
      continue
    }

    flushInline()

    switch (node.name) {
      case "h1":
      case "h2":
      case "h3":
      case "h4":
      case "h5":
      case "h6": {
        const level = Number.parseInt(Str.slice(1)(node.name), 10) as 1 | 2 | 3 | 4 | 5 | 6
        const children = trimInlines(extractInlines(node.children))
        if (children.length > 0) blocks.push({ _tag: "Heading", level, children })
        break
      }
      case "p": {
        const children = trimInlines(extractInlines(node.children))
        if (children.length > 0) blocks.push({ _tag: "Paragraph", children })
        break
      }
      case "pre":
        blocks.push(extractCodeBlock(node))
        break
      case "blockquote": {
        const inner = extractBlocks(node.children, meta)
        if (inner.length > 0) blocks.push({ _tag: "Blockquote", blocks: inner })
        break
      }
      case "ul":
      case "ol": {
        const liNodes = Arr.filter(
          node.children,
          (n): n is HtmlElement => n._tag === "Element" && n.name === "li"
        )
        const items = Arr.filter(
          Arr.map(liNodes, (li) => extractBlocks(li.children, meta)),
          (item) => item.length > 0
        )
        if (items.length > 0) blocks.push({ _tag: "List", ordered: node.name === "ol", items })
        break
      }
      case "table":
        for (const tbl of extractTable(node)) blocks.push(tbl)
        break
      case "hr":
        blocks.push({ _tag: "Rule" })
        break
      default:
        for (const childBlock of extractBlocks(node.children, meta)) blocks.push(childBlock)
        break
    }
  }

  flushInline()
  return blocks
}

export const readHtml = (html: string): IrDocument => {
  const root = parseHtmlTree(html)
  const meta: { title?: string | undefined } = {}
  const blocks = extractBlocks(root.children, meta)
  return {
    ...(meta.title === undefined ? {} : { metadata: { title: meta.title } }),
    blocks
  }
}
