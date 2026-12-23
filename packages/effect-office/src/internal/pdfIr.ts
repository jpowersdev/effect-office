import * as Arr from "effect/Array"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import type { Hyphenator } from "../Hyphenation.ts"
import * as Pdf from "../Pdf.ts"
import {
  blocksInlines,
  cellLine,
  flattenListItems,
  type IrBlock,
  type IrDocument,
  type IrInline,
  type IrTable,
  notesAtEnd,
  plainText,
  unwrapFormattingInline
} from "./document.ts"
import { tryInspectImage } from "./images.ts"
import { characterTex, mathParts } from "./math.ts"
import { standardFace } from "./pdfFonts.ts"
import { type MergedArea, spanCells } from "./spans.ts"

/**
 * The cells of a table, and how many rows are headers. When cells of the first row span
 * columns, the rows its other cells reach into hold the headings of those columns, so they
 * are headers too. Otherwise a header cell that spans rows is cut at the end of the first.
 */
const tableRows = (table: IrTable) => {
  const rows = [table.headers, ...table.rows]
  const merged = table.merged ?? []
  const first = spanCells({ rows, merged }, [])[0]!
  const reach = Arr.reduce(first, 1, (max, { rowSpan }) => Math.max(max, rowSpan))
  const headers = reach < rows.length && Arr.some(first, ({ colSpan }) => colSpan > 1) ? reach : 1
  const cut = Arr.flatMap(
    merged,
    (area): ReadonlyArray<MergedArea> =>
      headers === 1 && area.row === 0 && area.rowSpan > 1
        ? [{ ...area, rowSpan: 1 }, { ...area, row: 1, rowSpan: area.rowSpan - 1 }]
        : [area]
  )
  return { headers, rows: spanCells({ rows, merged: cut }, []) }
}

const isShown = (font: "Helvetica" | "Symbol", character: string): boolean =>
  standardFace(font).glyphs(character)[0]?.char === character

/** Signs that neither standard font has, as others that say the same. */
const signs: Readonly<Record<string, string>> = {
  "⟨": "\u2329",
  "⟩": "\u232a",
  "⟹": "⇒",
  "⟸": "⇐",
  "⟺": "⇔",
  "⟶": "→",
  "⟵": "←",
  "⟷": "↔",
  "⋯": "…",
  "∘": "°",
  "∙": "•",
  "∖": "\\",
  "∣": "|",
  "∥": "||",
  "‖": "||",
  "≪": "<<",
  "≫": ">>",
  "≔": ":=",
  "∬": "∫∫",
  "∭": "∫∫∫",
  "ϵ": "ε",
  "⩽": "≤",
  "⩾": "≥"
}

/**
 * The characters that show one of an equation in the standard fonts: itself, one that says the
 * same, the plain letter for one such as `ℝ`, or else its name in TeX.
 */
const shownCharacters = (character: string): string => {
  const isKnown = (text: string) =>
    Arr.every(Arr.fromIterable(text), (c) => isShown("Helvetica", c) || isShown("Symbol", c))
  const plain = Str.replace(/\p{M}/gu, "")(Str.normalize("NFKD")(character))
  return Option.getOrElse(
    Arr.findFirst([character, signs[character] ?? character, plain], isKnown),
    () => ` ${characterTex(character)} `
  )
}

/** An equation on one line. The standard fonts leave Greek letters and most signs to the Symbol font. */
const equationSpans = (
  tex: string,
  style: Pdf.TextStyle & { readonly link?: string | undefined }
): ReadonlyArray<Pdf.Span> =>
  Arr.flatMap(mathParts(tex), ({ script, text }) => {
    const parts: Array<{ text: string; readonly isSymbol: boolean }> = []
    for (const character of Arr.join(Arr.map(Arr.fromIterable(text), shownCharacters), "")) {
      const isInSymbol = !isShown("Helvetica", character)
      const last = parts[parts.length - 1]
      if (last !== undefined && last.isSymbol === isInSymbol) last.text += character
      else parts.push({ text: character, isSymbol: isInSymbol })
    }
    return Arr.map(parts, (part) =>
      Pdf.span(part.text, {
        ...style,
        hyphenate: false,
        ...(part.isSymbol ? { font: "symbol" as const } : {}),
        ...(script === undefined ? {} : { vertAlign: script })
      }))
  })

/** Inline content as PDF spans, keeping bold, italics, underlines, strikes, scripts, code and links. */
const spansOf = (
  inlines: ReadonlyArray<IrInline>,
  style: Pdf.TextStyle & { readonly link?: string | undefined } = {}
): ReadonlyArray<Pdf.Span> =>
  Arr.flatMap(inlines, (node): ReadonlyArray<Pdf.Span> => {
    switch (node._tag) {
      case "Text":
        return [Pdf.span(node.text, style)]
      case "Code":
        return [Pdf.span(node.code, { ...style, font: "mono", hyphenate: false })]
      case "Image":
        return node.alt.length === 0 ? [] : [Pdf.span(node.alt, style)]
      case "HardBreak":
        return [Pdf.span("\n", style)]
      case "Strong":
        return spansOf(node.children, { ...style, bold: true })
      case "Emphasis":
        return spansOf(node.children, { ...style, italic: true })
      case "Underline":
        return spansOf(node.children, { ...style, underline: true })
      case "Strike":
        return spansOf(node.children, { ...style, strike: true })
      case "Superscript":
        return spansOf(node.children, { ...style, vertAlign: "superscript" })
      case "Subscript":
        return spansOf(node.children, { ...style, vertAlign: "subscript" })
      case "Link":
        return spansOf(node.children, { ...style, link: node.url, color: style.color ?? "1D4ED8", underline: true })
      case "Math":
        return equationSpans(node.tex, style)
      case "Footnote":
        // `notesAtEnd` has replaced these with numbers
        return []
    }
  })

/** A heading of a table's header cell as text, which shows in the color of the header. */
const headingToText = (block: IrBlock): IrBlock =>
  block._tag === "Heading" ? { _tag: "Paragraph", children: block.children } : block

const isPicture = (inlines: ReadonlyArray<IrInline>): boolean => pictureBytes(inlines) !== undefined

/** The bytes of a picture that is all there is in a paragraph. */
const pictureBytes = (inlines: ReadonlyArray<IrInline>): Uint8Array | undefined => {
  if (inlines.length !== 1) return undefined
  const single = unwrapFormattingInline(inlines[0]!)
  return single._tag === "Image" && single.bytes !== undefined && tryInspectImage(single.bytes) !== undefined
    ? single.bytes
    : undefined
}

const renderBlocks = (blocks: ReadonlyArray<IrBlock>): ReadonlyArray<Pdf.Block> =>
  Arr.flatMap(blocks, (block): ReadonlyArray<Pdf.Block> => {
    switch (block._tag) {
      case "Heading": {
        return [Pdf.heading(block.level <= 2 ? 1 : 2, spansOf(block.children))]
      }
      case "Paragraph": {
        const picture = pictureBytes(block.children)
        if (picture !== undefined) return [Pdf.image(picture, { width: 160 })]
        return [Pdf.paragraph(spansOf(block.children))]
      }
      case "CodeBlock":
        return [
          Pdf.paragraph(block.code, {
            font: "mono",
            size: 9,
            fill: "F8FAFC",
            leftBorder: "0F766E",
            spaceAfter: 10,
            hyphenate: false
          })
        ]
      case "Blockquote": {
        const content = spansOf(blocksInlines(block.blocks))
        return content.length === 0
          ? []
          : [
            Pdf.paragraph(content, {
              italic: true,
              color: "334155",
              fill: "F8FAFC",
              leftBorder: "0F766E",
              spaceAfter: 10
            })
          ]
      }
      case "List": {
        const items = Arr.map(flattenListItems(block.items), (item) => spansOf(item))
        return items.length === 0 ? [] : [block.ordered ? Pdf.numbered(items) : Pdf.bullets(items)]
      }
      case "Table": {
        const { headers, rows } = tableRows(block)
        return [
          Pdf.table(
            Arr.map(rows, (row, index) =>
              Arr.map(row, ({ colSpan, rowSpan, value }) => {
                const line = cellLine(value)
                const isHeader = index < headers
                const content = line === undefined || isPicture(line)
                  ? renderBlocks(isHeader ? Arr.map(value, headingToText) : value)
                  // Header text, links included, shows in the header color on its dark fill
                  : isHeader
                  ? spansOf(line, { color: "FFFFFF" })
                  : spansOf(line)
                return Pdf.cell(content, { colSpan, rowSpan })
              })),
            { header: headers, headerFill: "0F172A", headerColor: "FFFFFF", stripeFill: "F8FAFC" }
          )
        ]
      }
      case "Rule":
        return [Pdf.rule()]
      case "MathBlock":
        return [Pdf.paragraph(equationSpans(block.tex, {}), { align: "center" })]
    }
  })

export const writePdf = (
  ir: IrDocument,
  options?: { readonly hyphenate?: Hyphenator | undefined }
): Pdf.Document => {
  // Without the numbers of its notes
  const isTitle = (block: IrBlock) => block._tag === "Heading" && block.level === 1
  const heading = Arr.filter(ir.blocks, isTitle)[0]
  const titleText = ir.metadata?.title ?? (heading?._tag === "Heading" ? plainText(heading.children) : undefined)

  const { blocks } = notesAtEnd(ir)
  const title = Arr.filter(blocks, isTitle)[0]
  const pdfBlocks = Arr.flatMap(
    blocks,
    (block) =>
      block === title && block._tag === "Heading" ? [Pdf.title(spansOf(block.children))] : renderBlocks([block])
  )

  const doc = Pdf.empty.pipe(Pdf.append(Pdf.flow(pdfBlocks, options)))
  const author = ir.metadata?.author
  const subject = ir.metadata?.subject
  if (titleText === undefined && author === undefined && subject === undefined) return doc
  return Pdf.setMetadata(doc, {
    ...(titleText === undefined ? {} : { title: titleText }),
    ...(author === undefined ? {} : { author }),
    ...(subject === undefined ? {} : { subject })
  })
}
