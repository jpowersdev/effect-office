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
  type HardBreak as IrHardBreak,
  type Heading as IrHeading,
  type Image as IrImage,
  type Inline as IrInline,
  inlinesText as plainText,
  type Link as IrLink,
  type List as IrList,
  make as makeDocument,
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
