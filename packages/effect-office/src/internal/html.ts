import * as Arr from "effect/Array"
import * as Base64 from "effect/encoding/Base64"
import { pipe } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Record from "effect/Record"
import * as Result from "effect/Result"
import * as Str from "effect/String"
import {
  blocksInlines,
  cellLine,
  displayMath,
  type IrAlign,
  type IrBlock,
  type IrDocument,
  type IrFootnote,
  type IrInline,
  makeDocument,
  normalizeInlines,
  paragraphBlocks,
  trimInlines
} from "./document.ts"
import { tryInspectImage } from "./images.ts"
import { maxDepth } from "./math.ts"
import { isDisplayMath, type MathmlElement, mathmlToTex, texToMathml } from "./mathml.ts"
import { type Grid, placeCells, spanCells } from "./spans.ts"
import { normalizeNewlines } from "./text.ts"
import type { Node } from "./xml.ts"

// -- HTML writer ------------------------------------------------------------

export interface HtmlTheme {
  readonly fontFamily?: string | undefined
  readonly monoFontFamily?: string | undefined
  readonly textColor?: string | undefined
  readonly headingColor?: string | undefined
  readonly accentColor?: string | undefined
  readonly backgroundColor?: string | undefined
  readonly surfaceColor?: string | undefined
  readonly borderColor?: string | undefined
  readonly headerBackground?: string | undefined
  readonly headerColor?: string | undefined
}

export interface HtmlOptions {
  readonly standalone?: boolean | undefined
  readonly styled?: boolean | undefined
  readonly title?: string | undefined
  readonly theme?: HtmlTheme | undefined
}

export const escapeHtml = (text: string): string =>
  pipe(
    text,
    Str.replaceAll("&", "&amp;"),
    Str.replaceAll("<", "&lt;"),
    Str.replaceAll(">", "&gt;"),
    Str.replaceAll("\"", "&quot;"),
    Str.replaceAll("'", "&#39;")
  )

interface ResolvedStyles {
  readonly body: string
  readonly h: (level: number) => string
  readonly p: string
  readonly code: string
  readonly pre: string
  readonly blockquote: string
  readonly list: string
  readonly li: string
  readonly table: string
  readonly th: string
  readonly td: string
  readonly a: string
  readonly hr: string
  readonly img: string
}

/** The styles of the page being written, and its notes with their numbers, in the order they appear. */
interface Rendering extends ResolvedStyles {
  readonly notes: Map<IrFootnote, number>
}

const makeEmailStyles = (theme?: HtmlTheme): ResolvedStyles => {
  const font = theme?.fontFamily ?? "-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif"
  const mono = theme?.monoFontFamily ?? "ui-monospace,SFMono-Regular,Menlo,Monaco,Consolas,monospace"
  const text = theme?.textColor ?? "#1e293b"
  const heading = theme?.headingColor ?? "#0f172a"
  const accent = theme?.accentColor ?? "#0f766e"
  const surface = theme?.surfaceColor ?? "#f8fafc"
  const border = theme?.borderColor ?? "#cbd5e1"
  const headerBg = theme?.headerBackground ?? "#0f172a"
  const headerFg = theme?.headerColor ?? "#ffffff"
  const bgCss = theme?.backgroundColor === undefined ? "" : `background:${theme.backgroundColor};`
  return {
    body: `margin:0;padding:24px;font-family:${font};font-size:15px;line-height:1.6;color:${text};${bgCss}`,
    h: (level: number) =>
      `margin:${level <= 2 ? "20px 0 8px" : "16px 0 6px"};font-weight:700;color:${heading};line-height:1.25;font-size:${
        level === 1 ? "24px" : level === 2 ? "19px" : level === 3 ? "16px" : "15px"
      };`,
    p: "margin:0 0 12px;",
    code: `font-family:${mono};font-size:0.9em;background:#f1f5f9;color:${accent};padding:1px 5px;border-radius:4px;`,
    pre:
      `margin:0 0 14px;padding:12px 14px;background:${surface};border-left:3px solid ${accent};border-radius:4px;overflow-x:auto;font-family:${mono};font-size:13px;line-height:1.5;color:${heading};`,
    blockquote:
      `margin:0 0 14px;padding:10px 14px;background:${surface};border-left:3px solid ${accent};color:#334155;font-style:italic;`,
    list: "margin:0 0 12px;padding-left:22px;",
    li: "margin:0 0 4px;",
    table: "border-collapse:collapse;width:100%;margin:0 0 14px;font-size:14px;",
    th:
      `background:${headerBg};color:${headerFg};font-weight:600;padding:8px 10px;border:1px solid ${border};text-align:left;`,
    td: `padding:7px 10px;border:1px solid ${border};`,
    a: `color:${accent};text-decoration:underline;`,
    hr: `border:0;border-top:1px solid ${border};margin:18px 0;`,
    img: "max-width:100%;height:auto;"
  }
}

const styleAttr = (styled: boolean, css: string): string => styled ? ` style="${escapeHtml(css)}"` : ""

const safeLinkSchemes = new Set(["http", "https", "mailto", "tel"])

const sanitizeHtmlUrl = (url: string, allowDataImage: boolean): string | undefined => {
  // Strip ASCII control characters and whitespace when inspecting the scheme
  // eslint-disable-next-line no-control-regex
  const cleaned = Str.trim(Str.replace(/[\x00-\x1f\x7f]+/g, "")(url))
  if (cleaned.length === 0) return ""
  const schemeMatch = /^([a-z][a-z0-9+.-]*):/i.exec(cleaned)
  if (schemeMatch === null) {
    // Reject protocol-relative? No, relative paths/fragments/protocol-relative have no scheme
    // Check if there's a colon before the first '/', '?', or '#' with non-standard chars
    const firstSep = Option.getOrElse(Str.search(/[/?#]/)(cleaned), () => -1)
    const beforeSep = firstSep < 0 ? cleaned : Str.slice(0, firstSep)(cleaned)
    return Str.includes(":")(beforeSep) ? undefined : url
  }
  const scheme = Str.toLowerCase(schemeMatch[1]!)
  if (safeLinkSchemes.has(scheme)) return url
  if (allowDataImage && scheme === "cid") return url
  if (allowDataImage && scheme === "data" && /^data:image\/(png|jpe?g|gif|webp|avif|bmp|x-icon);/i.test(cleaned)) {
    return url
  }
  return undefined
}

const elementHtml = (node: Node): string =>
  typeof node === "string"
    ? escapeHtml(node)
    : `<${node.name}${
      Arr.join(Arr.map(Record.toEntries(node.attributes), ([name, value]) => ` ${name}="${escapeHtml(value)}"`), "")
    }>${Arr.join(Arr.map(node.children, elementHtml), "")}</${node.name}>`

const renderInlines = (inlines: ReadonlyArray<IrInline>, styled: boolean, styles: Rendering): string =>
  Arr.join(
    Arr.map(inlines, (node): string => {
      switch (node._tag) {
        case "Text":
          return escapeHtml(node.text)
        case "Strong":
          return `<strong>${renderInlines(node.children, styled, styles)}</strong>`
        case "Emphasis":
          return `<em>${renderInlines(node.children, styled, styles)}</em>`
        case "Underline":
          return `<u>${renderInlines(node.children, styled, styles)}</u>`
        case "Strike":
          return `<del>${renderInlines(node.children, styled, styles)}</del>`
        case "Superscript":
          return `<sup>${renderInlines(node.children, styled, styles)}</sup>`
        case "Subscript":
          return `<sub>${renderInlines(node.children, styled, styles)}</sub>`
        case "Code":
          return `<code${styleAttr(styled, styles.code)}>${escapeHtml(node.code)}</code>`
        case "Link": {
          const safeHref = sanitizeHtmlUrl(node.url, false)
          const hrefAttr = safeHref === undefined ? "" : ` href="${escapeHtml(safeHref)}"`
          return `<a${hrefAttr}${styleAttr(styled, styles.a)}>${renderInlines(node.children, styled, styles)}</a>`
        }
        case "Image": {
          let effectiveUrl = node.url
          if (/^cid:/i.test(node.url) && node.bytes !== undefined) {
            const inspected = tryInspectImage(node.bytes)
            if (inspected !== undefined) {
              effectiveUrl = `data:${inspected.contentType};base64,${Base64.encode(node.bytes)}`
            }
          }
          const safeSrc = sanitizeHtmlUrl(effectiveUrl, true)
          const srcAttr = safeSrc === undefined ? "" : ` src="${escapeHtml(safeSrc)}"`
          return `<img${srcAttr} alt="${escapeHtml(node.alt)}"${styleAttr(styled, styles.img)}>`
        }
        case "HardBreak":
          return "<br>"
        case "Math":
          return elementHtml(texToMathml(node.tex, false))
        case "Footnote": {
          const existing = styles.notes.get(node)
          const number = existing ?? styles.notes.size + 1
          styles.notes.set(node, number)
          const id = existing === undefined ? ` id="footnote-ref-${number}"` : ""
          return `<sup><a href="#footnote-${number}"${id} role="doc-noteref"${
            styleAttr(styled, styles.a)
          }>${number}</a></sup>`
        }
      }
    }),
    ""
  )

const renderListItem = (
  blocks: ReadonlyArray<IrBlock>,
  styled: boolean,
  styles: Rendering,
  checked: boolean | undefined
): string => {
  const checkbox = checked === undefined
    ? ""
    : `<input type="checkbox"${checked ? " checked" : ""} disabled> `
  if (blocks.length === 1 && blocks[0]!._tag === "Paragraph") {
    return `<li${styleAttr(styled, styles.li)}>${checkbox}${renderInlines(blocks[0]!.children, styled, styles)}</li>`
  }
  return `<li${styleAttr(styled, styles.li)}>\n${checkbox}${
    Arr.join(Arr.map(blocks, (b) => renderBlock(b, styled, styles)), "\n")
  }\n</li>`
}

const renderCell = (blocks: ReadonlyArray<IrBlock>, styled: boolean, styles: Rendering): string => {
  const line = cellLine(blocks)
  return line !== undefined
    ? renderInlines(line, styled, styles)
    : `\n${Arr.join(Arr.map(blocks, (b) => renderBlock(b, styled, styles)), "\n")}\n`
}

const validCallouts = new Set(["note", "tip", "important", "warning", "caution"])

const renderBlock = (block: IrBlock, styled: boolean, styles: Rendering): string => {
  switch (block._tag) {
    case "Heading": {
      const level: 1 | 2 | 3 | 4 | 5 | 6 =
        Number.isInteger(block.level) && Num.between(block.level, { minimum: 1, maximum: 6 })
          ? block.level
          : 6
      return `<h${level}${styleAttr(styled, styles.h(level))}>${
        renderInlines(block.children, styled, styles)
      }</h${level}>`
    }
    case "Paragraph":
      return `<p${styleAttr(styled, styles.p)}>${renderInlines(block.children, styled, styles)}</p>`
    case "CodeBlock": {
      const cls = block.language === undefined ? "" : ` class="language-${escapeHtml(block.language)}"`
      return `<pre${styleAttr(styled, styles.pre)}><code${cls}>${escapeHtml(block.code)}</code></pre>`
    }
    case "Blockquote": {
      const calloutAttr = block.callout !== undefined && validCallouts.has(block.callout)
        ? ` data-callout="${block.callout}"`
        : ""
      return block.blocks.length === 0
        ? `<blockquote${calloutAttr}${styleAttr(styled, styles.blockquote)}></blockquote>`
        : `<blockquote${calloutAttr}${styleAttr(styled, styles.blockquote)}>\n${
          Arr.join(Arr.map(block.blocks, (b) => renderBlock(b, styled, styles)), "\n")
        }\n</blockquote>`
    }
    case "List": {
      const tag = block.ordered ? "ol" : "ul"
      const startAttr =
        block.ordered && block.start !== undefined && Number.isInteger(block.start) && block.start >= 0 &&
          block.start <= 2_147_483_647 && block.start !== 1
          ? ` start="${block.start}"`
          : ""
      if (block.items.length === 0) return `<${tag}${startAttr}${styleAttr(styled, styles.list)}></${tag}>`
      return `<${tag}${startAttr}${styleAttr(styled, styles.list)}>\n${
        Arr.join(Arr.map(block.items, (item, idx) => renderListItem(item, styled, styles, block.checked?.[idx])), "\n")
      }\n</${tag}>`
    }
    case "Table": {
      const cellStyle = (base: string, idx: number): string => {
        const align = block.align[idx]
        if (!styled) return align === undefined ? "" : styleAttr(true, `text-align:${align}`)
        const alignCss = align === undefined ? "" : `text-align:${align};`
        return styleAttr(true, `${base}${alignCss}`)
      }
      const rows = spanCells({ rows: [block.headers, ...block.rows], merged: block.merged }, [])
      // A cell cannot reach out of the table head, so rows that a header cell reaches into are in it
      let headRows = 1
      for (let row = 0; row < headRows; row++) {
        for (const cell of rows[row] ?? []) headRows = Math.max(headRows, row + cell.rowSpan)
      }
      const renderRow = (tag: "th" | "td") => (row: typeof rows[number]): string =>
        `<tr>${
          Arr.join(
            Arr.map(row, ({ colSpan, column, rowSpan, value }) => {
              const spans = `${colSpan > 1 ? ` colspan="${colSpan}"` : ""}${rowSpan > 1 ? ` rowspan="${rowSpan}"` : ""}`
              return `<${tag}${spans}${cellStyle(styles[tag], column)}>${renderCell(value, styled, styles)}</${tag}>`
            }),
            ""
          )
        }</tr>`
      const lines = (tag: "th" | "td", part: typeof rows): string => Arr.join(Arr.map(part, renderRow(tag)), "\n")
      const bodyRows = Arr.drop(rows, headRows)
      const body = bodyRows.length === 0 ? "" : `\n<tbody>\n${lines("td", bodyRows)}\n</tbody>`
      return `<table${styleAttr(styled, styles.table)}>\n<thead>\n${
        lines("th", Arr.take(rows, headRows))
      }\n</thead>${body}\n</table>`
    }
    case "Rule":
      return `<hr${styleAttr(styled, styles.hr)}>`
    case "MathBlock":
      return elementHtml(texToMathml(block.tex, true))
  }
}

const renderNotes = (styled: boolean, styles: Rendering): string => {
  const items: Array<string> = []
  // Writing a note can add those it refers to, which the loop then reaches
  for (const [note, number] of styles.notes) {
    items.push(
      `<li id="footnote-${number}"${styleAttr(styled, styles.li)}>${
        renderInlines(note.children, styled, styles)
      } <a href="#footnote-ref-${number}" role="doc-backlink"${styleAttr(styled, styles.a)}>↩</a></li>`
    )
  }
  return items.length === 0
    ? ""
    : `\n<section role="doc-endnotes">\n<ol${styleAttr(styled, styles.list)}>\n${
      Arr.join(items, "\n")
    }\n</ol>\n</section>`
}

export const writeHtml = (doc: IrDocument, options?: HtmlOptions): string => {
  const styled = options?.styled === true || options?.theme !== undefined
  const styles: Rendering = { ...makeEmailStyles(options?.theme), notes: new Map() }
  const body = Arr.join(Arr.map(doc.blocks, (b) => renderBlock(b, styled, styles)), "\n")
  const fragment = `${body}${renderNotes(styled, styles)}`
  if (options?.standalone !== true) {
    return styled ? `<div${styleAttr(true, styles.body)}>\n${fragment}\n</div>` : fragment
  }
  const title = options.title ?? doc.metadata?.title
  const titleTag = title === undefined ? "" : `\n<title>${escapeHtml(title)}</title>`
  return `<!doctype html>\n<html>\n<head>\n<meta charset="utf-8">${titleTag}\n</head>\n<body${
    styleAttr(styled, styles.body)
  }>\n${fragment}\n</body>\n</html>`
}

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
  trade: "\u2122",
  times: "\u00d7",
  divide: "\u00f7",
  plusmn: "\u00b1",
  bull: "\u2022",
  middot: "\u00b7",
  laquo: "\u00ab",
  raquo: "\u00bb"
}

export const decodeHtmlEntityAt = (input: string, pos: number): readonly [string, number] | undefined => {
  const rest = Str.slice(pos)(input)
  const hex = /^&#[xX]([0-9a-fA-F]{1,6});/.exec(rest)
  if (hex !== null) {
    const cp = Number.parseInt(hex[1]!, 16)
    if (cp > 0 && cp <= 0x10ffff) return [String.fromCodePoint(cp), hex[0].length] as const
  }
  const dec = /^&#(\d{1,7});/.exec(rest)
  if (dec !== null) {
    const cp = Number.parseInt(dec[1]!, 10)
    if (cp > 0 && cp <= 0x10ffff) return [String.fromCodePoint(cp), dec[0].length] as const
  }
  const named = /^&([a-zA-Z]+);/.exec(rest)
  if (named !== null) {
    const mapped = Record.get(namedEntities, Str.toLowerCase(named[1]!))
    if (Option.isSome(mapped)) return [mapped.value, named[0].length] as const
  }
  return undefined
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
      decoded = Option.getOrElse(Record.get(namedEntities, Str.toLowerCase(name)), () => raw)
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

/** How deep elements can be nested. The tree is walked with recursive functions. */
const maxOpenElements = 256

/** Elements whose own text is not shown, so nesting cannot stop at one of them. */
const tableParts = new Set(["table", "thead", "tbody", "tfoot", "tr"])

const parseHtmlTree = (html: string): HtmlElement => {
  const root: HtmlElement = { _tag: "Element", name: "#root", attrs: {}, children: [] }
  const stack: Array<HtmlElement> = [root]
  // How many elements of each name are open but too deep to nest. What is in them goes into the last one that is not.
  const tooDeep = new Map<string, number>()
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
      i = lt + 2 + gtOpt.value + 1
      const skipped = tooDeep.get(closeName)
      if (skipped !== undefined) {
        if (skipped === 1) tooDeep.delete(closeName)
        else tooDeep.set(closeName, skipped - 1)
        continue
      }
      for (let k = stack.length - 1; k >= 1; k--) {
        if (stack[k]!.name === closeName) {
          stack.length = k
          tooDeep.clear()
          break
        }
      }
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

    if (tooDeep.size === 0) autoCloseParent(stack, tagName)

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
      const isTooDeep = tooDeep.size > 0 ||
        (stack.length > maxOpenElements && !tableParts.has(stack[stack.length - 1]!.name))
      if (isTooDeep) tooDeep.set(tagName, (tooDeep.get(tagName) ?? 0) + 1)
      else stack.push(elem)
    }
  }

  return root
}

// -- HTML notes -------------------------------------------------------------

/** The name given to a reference to a note once the note is found, which no parsed element can have. */
const noteName = "#note"

const hasToken = (value: string | undefined, token: string): boolean =>
  value !== undefined && Arr.contains(Str.split(/\s+/)(Str.toLowerCase(value)), token)

const isNoteReference = (node: HtmlElement): boolean =>
  node.name === "a" &&
  (hasToken(node.attrs.role, "doc-noteref") || hasToken(node.attrs["epub:type"], "noteref") ||
    "data-footnote-ref" in node.attrs)

const isNoteSection = (node: HtmlElement): boolean =>
  hasToken(node.attrs.role, "doc-endnotes") || hasToken(node.attrs["epub:type"], "footnotes") ||
  hasToken(node.attrs["epub:type"], "endnotes") || "data-footnotes" in node.attrs

const isBacklink = (node: HtmlElement): boolean =>
  node.name === "a" &&
  (hasToken(node.attrs.role, "doc-backlink") || hasToken(node.attrs["epub:type"], "backlink") ||
    "data-footnote-backref" in node.attrs)

/** Copies a tree with elements replaced, or left out for `undefined`. */
const rewriteTree = (
  nodes: ReadonlyArray<HtmlNode>,
  f: (node: HtmlElement) => HtmlElement | undefined
): Array<HtmlNode> =>
  Arr.flatMap(nodes, (node): ReadonlyArray<HtmlNode> => {
    if (node._tag === "Text") return [node]
    const next = f(node)
    if (next === undefined) return []
    return [next === node ? { ...node, children: rewriteTree(node.children, f) } : next]
  })

/** Puts each marked note where the text refers to it, and takes it out of the list it is in. */
const placeNotes = (root: ReadonlyArray<HtmlNode>): ReadonlyArray<HtmlNode> => {
  const byId = new Map<string, HtmlElement>()
  const references: Array<HtmlElement> = []
  const scan = (nodes: ReadonlyArray<HtmlNode>): void => {
    for (const node of nodes) {
      if (node._tag === "Text") continue
      if (node.attrs.id !== undefined && !byId.has(node.attrs.id)) byId.set(node.attrs.id, node)
      if (isNoteReference(node)) references.push(node)
      scan(node.children)
    }
  }
  scan(root)
  if (references.length === 0) return root

  const targetOf = (reference: HtmlElement): HtmlElement | undefined => {
    const href = reference.attrs.href ?? ""
    return Str.startsWith("#")(href) ? byId.get(Str.slice(1)(href)) : undefined
  }
  // A reference inside a note stays a link, as notes can refer to each other
  const inNotes = new Set<HtmlElement>()
  const markInside = (node: HtmlElement): void => {
    for (const inner of node.children) {
      if (inner._tag === "Text" || inNotes.has(inner)) continue
      inNotes.add(inner)
      markInside(inner)
    }
  }
  for (const reference of references) {
    const target = targetOf(reference)
    if (target !== undefined) markInside(target)
  }
  const notes = new Map<HtmlElement, HtmlElement>()
  for (const reference of references) {
    const target = targetOf(reference)
    if (target === undefined || inNotes.has(reference) || notes.has(target)) continue
    notes.set(target, {
      _tag: "Element",
      name: noteName,
      attrs: {},
      children: rewriteTree(target.children, (node) => isBacklink(node) ? undefined : node)
    })
  }

  const placed = (node: HtmlElement): HtmlElement | undefined => {
    const target = isNoteReference(node) && !inNotes.has(node) ? targetOf(node) : undefined
    return target === undefined ? undefined : notes.get(target)
  }
  const hasOtherNotes = (nodes: ReadonlyArray<HtmlNode>): boolean =>
    Arr.some(nodes, (node) =>
      node._tag === "Element" && !notes.has(node) &&
      (node.name === "li" || node.name === "aside" || hasOtherNotes(node.children)))
  return rewriteTree(root, (node) => {
    if (notes.has(node) || (isNoteSection(node) && !hasOtherNotes(node.children))) return undefined
    const note = placed(node)
    if (note !== undefined) return note
    // The raised number is not part of the text
    const only = node.name === "sup" && node.children.length === 1 ? node.children[0] : undefined
    return (only?._tag === "Element" ? placed(only) : undefined) ?? node
  })
}

const noteContents = new WeakMap<HtmlElement, IrInline>()

/** Reads a note once, so that references to the same note share it. */
const readNote = (node: HtmlElement): IrInline => {
  const existing = noteContents.get(node)
  if (existing !== undefined) return existing
  const note: IrInline = { _tag: "Footnote", children: blocksInlines(extractBlocks(node.children, {})) }
  noteContents.set(node, note)
  return note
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
  const decoded = Base64.decodeLenient(Str.replace(/\s+/g, "")(match[1]!))
  return Result.isSuccess(decoded) ? decoded.success : undefined
}

const toMathml = (node: HtmlElement, depth = 0): MathmlElement => ({
  name: node.name,
  attributes: node.attrs,
  children: depth > maxDepth
    ? []
    : Arr.map(node.children, (child) => child._tag === "Text" ? child.text : toMathml(child, depth + 1))
})

/** KaTeX draws an equation a second time next to its MathML. */
const isDrawnMath = (node: HtmlElement): boolean => /(?:^|\s)katex-html(?:\s|$)/.test(node.attrs.class ?? "")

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
      if (skippedTags.has(node.name) || isDrawnMath(node)) return []
      // XHTML can have a prefix
      if (/^(?:[a-z0-9]+:)?math$/.test(node.name)) {
        const math = toMathml(node)
        const tex = mathmlToTex(math)
        return tex === "" ? [] : [isDisplayMath(math) ? displayMath(tex) : { _tag: "Math", tex }]
      }
      switch (node.name) {
        case "strong":
        case "b":
          return [{ _tag: "Strong", children: extractInlines(node.children) }]
        case "em":
        case "i":
          return [{ _tag: "Emphasis", children: extractInlines(node.children) }]
        case "u":
          return [{ _tag: "Underline", children: extractInlines(node.children) }]
        case "del":
        case "s":
        case "strike":
          return [{ _tag: "Strike", children: extractInlines(node.children) }]
        case "sup":
          return [{ _tag: "Superscript", children: extractInlines(node.children) }]
        case "sub":
          return [{ _tag: "Subscript", children: extractInlines(node.children) }]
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
        case noteName:
          return [readNote(node)]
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

/** The rows of each section of a table. */
const collectSections = (table: HtmlElement): ReadonlyArray<ReadonlyArray<HtmlElement>> => {
  const sections: Array<Array<HtmlElement>> = [[]]
  const visit = (nodes: ReadonlyArray<HtmlNode>) => {
    for (const node of nodes) {
      if (node._tag !== "Element") continue
      if (node.name === "tr") sections[sections.length - 1]!.push(node)
      else if (node.name === "thead" || node.name === "tbody" || node.name === "tfoot") {
        sections.push([])
        visit(node.children)
        sections.push([])
      }
    }
  }
  visit(table.children)
  return sections
}

/** Reads a span with the limits that browsers have. A `rowspan` of 0 reaches to the end of the section. */
const parseSpan = (raw: string | undefined, max: number, zero: number): number => {
  const digits = /^\s*\+?(\d+)/.exec(raw ?? "")?.[1]
  if (digits === undefined) return 1
  const span = Number(digits)
  return span === 0 ? zero : Math.min(span, max)
}

const extractTable = (table: HtmlElement): ReadonlyArray<IrBlock> => {
  const rowCells = Arr.flatMap(collectSections(table), (section) =>
    Arr.map(section, (tr, index) =>
      pipe(
        tr.children,
        Arr.filter((n): n is HtmlElement => n._tag === "Element" && (n.name === "th" || n.name === "td")),
        Arr.map((cell) => {
          const left = section.length - index
          return {
            value: { blocks: extractBlocks(cell.children, {}), align: parseCellAlign(cell) },
            colSpan: parseSpan(cell.attrs.colspan, 1000, 1),
            rowSpan: Math.min(parseSpan(cell.attrs.rowspan, 65_534, left), left)
          }
        })
      )))
  const placed = placeCells<{ readonly blocks: ReadonlyArray<IrBlock>; readonly align: IrAlign } | undefined>(
    rowCells,
    undefined
  )
  const grid = withoutEmptyRows(placed)
  const first = grid.rows[0]
  if (first === undefined) return []
  const wide = new Set(
    Arr.map(Arr.filter(grid.merged, (area) => area.colSpan > 1), (area) => `${area.row},${area.column}`)
  )
  const isSpanned = (row: number, column: number): boolean => wide.has(`${row},${column}`)
  // Where a header is over several columns, each has the alignment of its own cells
  const align = Arr.map(first, (cell, column): IrAlign => {
    if (cell !== undefined && !isSpanned(0, column)) return cell.align
    const row = Arr.findFirstIndex(grid.rows, (row, index) => row[column] !== undefined && !isSpanned(index, column))
    return Option.match(row, { onNone: () => cell?.align, onSome: (index) => grid.rows[index]![column]?.align })
  })
  const rows = Arr.map(grid.rows, Arr.map((cell) => cell?.blocks ?? []))
  return [{
    _tag: "Table",
    headers: rows[0]!,
    align,
    rows: Arr.drop(rows, 1),
    ...(grid.merged.length === 0 ? {} : { merged: grid.merged })
  }]
}

/** Removes rows without cells, unless a cell above reaches into them. */
const withoutEmptyRows = <A>(grid: Grid<A>): Grid<A> => {
  const places: Array<number> = [0]
  for (const row of grid.rows) places.push(places[places.length - 1]! + (row.length > 0 ? 1 : 0))
  return places[places.length - 1] === grid.rows.length ? grid : {
    rows: Arr.filter(grid.rows, (row) => row.length > 0),
    merged: Arr.map(grid.merged, (area) => ({ ...area, row: places[area.row]! }))
  }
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
  const normalized = normalizeNewlines(raw)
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
    for (const block of paragraphBlocks(inlines)) blocks.push(block)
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
        for (const block of paragraphBlocks(children)) blocks.push(block)
        break
      }
      case "pre":
        blocks.push(extractCodeBlock(node))
        break
      case "blockquote": {
        const inner = extractBlocks(node.children, meta)
        const rawCallout: string | undefined = node.attrs["data-callout"] === undefined
          ? undefined
          : Str.toLowerCase(Str.trim(node.attrs["data-callout"]))
        const callout: "note" | "tip" | "important" | "warning" | "caution" | undefined = rawCallout === "note" ||
            rawCallout === "tip" || rawCallout === "important" || rawCallout === "warning" || rawCallout === "caution"
          ? rawCallout
          : undefined
        if (inner.length > 0) {
          blocks.push({
            _tag: "Blockquote",
            ...(callout === undefined ? {} : { callout }),
            blocks: inner
          })
        }
        break
      }
      case "ul":
      case "ol": {
        const liNodes = Arr.filter(
          node.children,
          (n): n is HtmlElement => n._tag === "Element" && n.name === "li"
        )
        const items: Array<ReadonlyArray<IrBlock>> = []
        const checked: Array<boolean | undefined> = []
        let hasTask = false
        for (const li of liNodes) {
          const checkbox = Arr.filter(
            li.children,
            (n): n is HtmlElement =>
              n._tag === "Element" && n.name === "input" && Str.toLowerCase(n.attrs.type ?? "") === "checkbox"
          )[0]
          const blocksOfItem = extractBlocks(
            checkbox === undefined ? li.children : Arr.filter(li.children, (n) => n !== checkbox),
            meta
          )
          items.push(blocksOfItem.length > 0 ? blocksOfItem : [{ _tag: "Paragraph", children: [] }])
          if (checkbox !== undefined) {
            hasTask = true
            checked.push("checked" in checkbox.attrs)
          } else {
            checked.push(undefined)
          }
        }
        if (items.length > 0) {
          let start: number | undefined = undefined
          if (node.name === "ol" && node.attrs.start !== undefined) {
            const parsed = Option.getOrUndefined(Num.parse(Str.trim(node.attrs.start)))
            if (
              parsed !== undefined && Number.isInteger(parsed) && parsed >= 0 && parsed <= 2_147_483_647 && parsed !== 1
            ) {
              start = parsed
            }
          }
          blocks.push({
            _tag: "List",
            ordered: node.name === "ol",
            ...(start === undefined ? {} : { start }),
            items,
            ...(hasTask ? { checked } : {})
          })
        }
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
  const blocks = extractBlocks(placeNotes(root.children), meta)
  return makeDocument(blocks, meta.title === undefined ? undefined : { title: meta.title })
}
