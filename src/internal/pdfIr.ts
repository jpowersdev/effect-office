import * as Arr from "effect/Array"
import * as Pdf from "../Pdf.ts"
import { flattenListItems, type IrDocument, plainBlocksText, plainText } from "./document.ts"
import { tryInspectImage } from "./images.ts"

export const writePdf = (ir: IrDocument): Pdf.Document => {
  let titleText = ir.metadata?.title
  let usedTitle = false

  const pdfBlocks = Arr.flatMap(ir.blocks, (block): ReadonlyArray<Pdf.Block> => {
    switch (block._tag) {
      case "Heading": {
        const text = plainText(block.children)
        if (block.level === 1 && !usedTitle) {
          usedTitle = true
          titleText ??= text
          return [Pdf.title(text)]
        }
        return [Pdf.heading(block.level <= 2 ? 1 : 2, text)]
      }
      case "Paragraph": {
        if (
          block.children.length === 1 &&
          block.children[0]!._tag === "Image" &&
          block.children[0]!.bytes !== undefined &&
          tryInspectImage(block.children[0]!.bytes) !== undefined
        ) {
          return [Pdf.image(block.children[0]!.bytes, { width: 160 })]
        }
        if (block.children.length === 1 && block.children[0]!._tag === "Link") {
          const link = block.children[0]!
          return [Pdf.paragraph(plainText(link.children), { link: link.url })]
        }
        return [Pdf.paragraph(plainText(block.children))]
      }
      case "CodeBlock":
        return [
          Pdf.paragraph(block.code, { font: "mono", size: 9, fill: "F8FAFC", leftBorder: "0F766E", spaceAfter: 10 })
        ]
      case "Blockquote": {
        const text = plainBlocksText(block.blocks)
        return text.length === 0
          ? []
          : [
            Pdf.paragraph(text, { italic: true, color: "334155", fill: "F8FAFC", leftBorder: "0F766E", spaceAfter: 10 })
          ]
      }
      case "List": {
        const items = Arr.map(flattenListItems(block.items), plainText)
        return items.length === 0 ? [] : [block.ordered ? Pdf.numbered(items) : Pdf.bullets(items)]
      }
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

  const doc = Pdf.empty.pipe(Pdf.append(Pdf.flow(pdfBlocks)))
  const author = ir.metadata?.author
  if (titleText === undefined && author === undefined) return doc
  return Pdf.setMetadata(doc, {
    ...(titleText === undefined ? {} : { title: titleText }),
    ...(author === undefined ? {} : { author })
  })
}
