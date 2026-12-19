import * as Arr from "effect/Array"
import * as Str from "effect/String"

export interface IrText {
  readonly _tag: "Text"
  readonly text: string
}

export interface IrStrong {
  readonly _tag: "Strong"
  readonly children: ReadonlyArray<IrInline>
}

export interface IrEmphasis {
  readonly _tag: "Emphasis"
  readonly children: ReadonlyArray<IrInline>
}

export interface IrStrike {
  readonly _tag: "Strike"
  readonly children: ReadonlyArray<IrInline>
}

export interface IrCode {
  readonly _tag: "Code"
  readonly code: string
}

export interface IrLink {
  readonly _tag: "Link"
  readonly url: string
  readonly children: ReadonlyArray<IrInline>
}

export interface IrImage {
  readonly _tag: "Image"
  readonly url: string
  readonly alt: string
  readonly bytes?: Uint8Array | undefined
}

export interface IrHardBreak {
  readonly _tag: "HardBreak"
}

export type IrInline =
  | IrText
  | IrStrong
  | IrEmphasis
  | IrStrike
  | IrCode
  | IrLink
  | IrImage
  | IrHardBreak

export interface IrHeading {
  readonly _tag: "Heading"
  readonly level: 1 | 2 | 3 | 4 | 5 | 6
  readonly children: ReadonlyArray<IrInline>
}

export interface IrParagraph {
  readonly _tag: "Paragraph"
  readonly children: ReadonlyArray<IrInline>
}

export interface IrCodeBlock {
  readonly _tag: "CodeBlock"
  readonly language?: string | undefined
  readonly code: string
}

export interface IrBlockquote {
  readonly _tag: "Blockquote"
  readonly blocks: ReadonlyArray<IrBlock>
}

export interface IrList {
  readonly _tag: "List"
  readonly ordered: boolean
  readonly start?: number | undefined
  readonly items: ReadonlyArray<ReadonlyArray<IrBlock>>
  readonly checked?: ReadonlyArray<boolean | undefined> | undefined
}

export type IrAlign = "left" | "center" | "right" | undefined

export interface IrTable {
  readonly _tag: "Table"
  readonly headers: ReadonlyArray<ReadonlyArray<IrInline>>
  readonly align: ReadonlyArray<IrAlign>
  readonly rows: ReadonlyArray<ReadonlyArray<ReadonlyArray<IrInline>>>
}

export interface IrRule {
  readonly _tag: "Rule"
}

export type IrBlock =
  | IrHeading
  | IrParagraph
  | IrCodeBlock
  | IrBlockquote
  | IrList
  | IrTable
  | IrRule

export interface IrMetadata {
  readonly title?: string | undefined
  readonly author?: string | undefined
}

export interface IrDocument {
  readonly metadata?: IrMetadata | undefined
  readonly blocks: ReadonlyArray<IrBlock>
}

export const plainText = (inlines: ReadonlyArray<IrInline>): string =>
  Arr.join(
    Arr.map(inlines, (node): string => {
      switch (node._tag) {
        case "Text":
          return node.text
        case "Code":
          return node.code
        case "Image":
          return node.alt
        case "HardBreak":
          return "\n"
        case "Strong":
        case "Emphasis":
        case "Strike":
        case "Link":
          return plainText(node.children)
      }
    }),
    ""
  )

/** Merges adjacent text/formatting runs of the same kind and drops empty nodes. */
export const normalizeInlines = (inlines: ReadonlyArray<IrInline>): ReadonlyArray<IrInline> => {
  const out: Array<IrInline> = []
  for (const node of inlines) {
    if (node._tag === "Text") {
      if (node.text.length === 0) continue
      const prev = out[out.length - 1]
      if (prev !== undefined && prev._tag === "Text") {
        out[out.length - 1] = { _tag: "Text", text: `${prev.text}${node.text}` }
      } else {
        out.push(node)
      }
      continue
    }
    if (node._tag === "Strong" || node._tag === "Emphasis" || node._tag === "Strike") {
      const children = normalizeInlines(node.children)
      if (children.length === 0) continue
      const prev = out[out.length - 1]
      if (prev !== undefined && prev._tag === node._tag) {
        out[out.length - 1] = { _tag: node._tag, children: normalizeInlines([...prev.children, ...children]) }
      } else {
        out.push({ _tag: node._tag, children })
      }
      continue
    }
    if (node._tag === "Link") {
      const children = normalizeInlines(node.children)
      if (children.length === 0) continue
      const prev = out[out.length - 1]
      if (prev !== undefined && prev._tag === "Link" && prev.url === node.url) {
        out[out.length - 1] = {
          _tag: "Link",
          url: node.url,
          children: normalizeInlines([...prev.children, ...children])
        }
      } else {
        out.push({ _tag: "Link", url: node.url, children })
      }
      continue
    }
    if (node._tag === "Code") {
      if (node.code.length === 0) continue
      const prev = out[out.length - 1]
      if (prev !== undefined && prev._tag === "Code") {
        out[out.length - 1] = { _tag: "Code", code: `${prev.code}${node.code}` }
      } else {
        out.push(node)
      }
      continue
    }
    out.push(node)
  }
  return out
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
        case "Rule":
          break
      }
    }
    return lines
  })

/** Extracts plain text lines from nested blocks (such as a blockquote). */
export const plainBlocksText = (blocks: ReadonlyArray<IrBlock>): string =>
  Arr.join(
    Arr.filter(
      Arr.map(blocks, (inner): string => {
        switch (inner._tag) {
          case "Paragraph":
          case "Heading":
            return plainText(inner.children)
          case "CodeBlock":
            return inner.code
          case "Blockquote":
            return plainBlocksText(inner.blocks)
          case "List":
            return Arr.join(Arr.map(flattenListItems(inner.items), plainText), "\n")
          case "Table":
          case "Rule":
            return ""
        }
      }),
      Str.isNonEmpty
    ),
    "\n"
  )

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
