import * as Arr from "effect/Array"
import { pipe } from "effect/Function"
import type { Hyphenator } from "../Hyphenation.ts"
import * as Pdf from "../Pdf.ts"
import {
  blocksInlines,
  flattenListItems,
  type IrDocument,
  type IrInline,
  type IrTable,
  notesAtEnd,
  plainText,
  unwrapFormattingInline
} from "./document.ts"
import { tryInspectImage } from "./images.ts"
import { type MergedArea, type SpanCell, spanCells } from "./spans.ts"

/** The cells of a table. A PDF table has no cells over several rows, so those are empty below their first row. */
const tableRows = (table: IrTable): ReadonlyArray<ReadonlyArray<SpanCell<ReadonlyArray<IrInline>>>> => {
  const rows = [table.headers, ...table.rows]
  const merged = Arr.flatMap(table.merged ?? [], (area): ReadonlyArray<MergedArea> =>
    pipe(
      rows,
      Arr.map((_, row) => ({ ...area, row, rowSpan: 1 })),
      Arr.filter(({ row }) => row >= area.row && row < area.row + area.rowSpan)
    ))
  return spanCells({ rows, merged }, [])
}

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
      case "Footnote":
        // `notesAtEnd` has replaced these with numbers
        return []
    }
  })

export const writePdf = (
  ir: IrDocument,
  options?: { readonly hyphenate?: Hyphenator | undefined }
): Pdf.Document => {
  let titleText = ir.metadata?.title
  let usedTitle = false

  const pdfBlocks = Arr.flatMap(notesAtEnd(ir).blocks, (block, index): ReadonlyArray<Pdf.Block> => {
    switch (block._tag) {
      case "Heading": {
        if (block.level === 1 && !usedTitle) {
          usedTitle = true
          // Without the numbers of its notes
          const original = ir.blocks[index]
          titleText ??= original?._tag === "Heading" ? plainText(original.children) : undefined
          return [Pdf.title(spansOf(block.children))]
        }
        return [Pdf.heading(block.level <= 2 ? 1 : 2, spansOf(block.children))]
      }
      case "Paragraph": {
        if (block.children.length === 1) {
          const single = unwrapFormattingInline(block.children[0]!)
          if (single._tag === "Image" && single.bytes !== undefined && tryInspectImage(single.bytes) !== undefined) {
            return [Pdf.image(single.bytes, { width: 160 })]
          }
        }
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
      case "Table":
        return [
          Pdf.table(
            Arr.map(tableRows(block), (row, index) =>
              Arr.map(row, ({ colSpan, value }) => {
                // Header text, links included, shows in the header color on its dark fill
                const text = index === 0 ? spansOf(value, { color: "FFFFFF" }) : spansOf(value)
                return colSpan === 1 ? text : Pdf.cell(text, { colSpan })
              })),
            { header: true, headerFill: "0F172A", headerColor: "FFFFFF", stripeFill: "F8FAFC" }
          )
        ]
      case "Rule":
        return [Pdf.rule()]
    }
  })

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
