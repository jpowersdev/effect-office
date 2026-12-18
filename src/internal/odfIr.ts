import * as Arr from "effect/Array"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import * as Odt from "../Odt.ts"
import { flattenListItems, type IrBlock, type IrDocument, plainText } from "./document.ts"
import { collectOdfText } from "./odf.ts"
import { childrenNamed } from "./xml.ts"

export const readOdt = (doc: Odt.Document): IrDocument => {
  const blocks: Array<IrBlock> = []
  for (const node of Odt.nodes(doc)) {
    switch (node.kind) {
      case "Heading": {
        const level = Num.clamp(node.level ?? 1, { minimum: 1, maximum: 6 }) as 1 | 2 | 3 | 4 | 5 | 6
        if (node.text.length > 0) {
          blocks.push({ _tag: "Heading", level, children: [{ _tag: "Text", text: node.text }] })
        }
        break
      }
      case "Paragraph": {
        if (node.text.length > 0) {
          blocks.push({ _tag: "Paragraph", children: [{ _tag: "Text", text: node.text }] })
        }
        break
      }
      case "List": {
        const style = Str.toLowerCase(node.element.attributes["text:style-name"] ?? "")
        const ordered = Str.includes("number")(style)
        const items = Arr.filter(
          Arr.map(childrenNamed(node.element, "text:list-item"), (li): ReadonlyArray<IrBlock> => {
            const text = Str.trim(collectOdfText(li))
            return text.length === 0 ? [] : [{ _tag: "Paragraph", children: [{ _tag: "Text", text }] }]
          }),
          (item) => item.length > 0
        )
        if (items.length > 0) blocks.push({ _tag: "List", ordered, items })
        break
      }
      case "Table": {
        const rows = Arr.map(
          childrenNamed(node.element, "table:table-row"),
          (tr) =>
            Arr.map(childrenNamed(tr, "table:table-cell"), (tc) => {
              const text = Str.trim(collectOdfText(tc))
              return text.length === 0 ? [] : [{ _tag: "Text" as const, text }]
            })
        )
        const first = rows[0]
        if (first !== undefined && first.length > 0) {
          blocks.push({
            _tag: "Table",
            headers: first,
            align: Arr.makeBy(first.length, () => undefined),
            rows: Arr.drop(rows, 1)
          })
        }
        break
      }
      case "Other":
        break
    }
  }
  return { blocks }
}

export const writeOdt = (ir: IrDocument): Odt.Document => {
  const odtBlocks = Arr.flatMap(ir.blocks, (block): ReadonlyArray<Odt.Block> => {
    switch (block._tag) {
      case "Heading":
        return [Odt.heading(block.level, plainText(block.children))]
      case "Paragraph":
        return [Odt.paragraph(plainText(block.children))]
      case "CodeBlock":
        return [Odt.paragraph(block.code)]
      case "Blockquote": {
        const text = Arr.join(
          Arr.filter(
            Arr.map(block.blocks, (b) =>
              b._tag === "Paragraph" || b._tag === "Heading"
                ? plainText(b.children)
                : b._tag === "CodeBlock"
                ? b.code
                : ""),
            Str.isNonEmpty
          ),
          "\n"
        )
        return text.length === 0 ? [] : [Odt.paragraph(text)]
      }
      case "List": {
        const items = Arr.map(flattenListItems(block.items), plainText)
        return items.length === 0 ? [] : [block.ordered ? Odt.numbered(items) : Odt.bullets(items)]
      }
      case "Table":
        return [
          Odt.table([
            Arr.map(block.headers, plainText),
            ...Arr.map(block.rows, (r) => Arr.map(r, plainText))
          ])
        ]
      case "Rule":
        return []
    }
  })
  return Odt.append(Odt.empty, odtBlocks)
}
