import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import * as Odp from "../Odp.ts"
import * as Odt from "../Odt.ts"
import { type IrBlock, type IrDocument, plainBlocksText, plainText } from "./document.ts"
import { collectOdfText } from "./odf.ts"
import { childrenNamed, descendants, elements } from "./xml.ts"

const readOdtList = (listEl: Xml.Element): IrBlock | undefined => {
  const style = Str.toLowerCase(listEl.attributes["text:style-name"] ?? "")
  const ordered = Str.includes("number")(style)
  const items = Arr.filter(
    Arr.map(childrenNamed(listEl, "text:list-item"), (li): ReadonlyArray<IrBlock> => {
      const itemBlocks: Array<IrBlock> = []
      for (const childEl of elements(li)) {
        if (childEl.name === "text:list") {
          const nested = readOdtList(childEl)
          if (nested !== undefined) itemBlocks.push(nested)
        } else {
          const text = Str.trim(collectOdfText(childEl))
          if (text.length > 0) itemBlocks.push({ _tag: "Paragraph", children: [{ _tag: "Text", text }] })
        }
      }
      return itemBlocks
    }),
    (item) => item.length > 0
  )
  return items.length > 0 ? { _tag: "List", ordered, items } : undefined
}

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
        const listBlock = readOdtList(node.element)
        if (listBlock !== undefined) blocks.push(listBlock)
        break
      }
      case "Table": {
        const tbl = readOdfTable(node.element)
        if (tbl !== undefined) blocks.push(tbl)
        break
      }
      case "Other":
        break
    }
  }
  const meta = Odt.metadata(doc)
  const metadata = meta.title !== undefined || meta.author !== undefined
    ? {
      ...(meta.title === undefined ? {} : { title: meta.title }),
      ...(meta.author === undefined ? {} : { author: meta.author })
    }
    : undefined
  return { ...(metadata === undefined ? {} : { metadata }), blocks }
}

const toOdtListItems = (entries: ReadonlyArray<ReadonlyArray<IrBlock>>): ReadonlyArray<Odt.ListItem> =>
  Arr.map(entries, (itemBlocks): Odt.ListItem => {
    const first = itemBlocks[0]
    const text = first?._tag === "Paragraph"
      ? plainText(first.children)
      : plainBlocksText(Arr.filter(itemBlocks, (b) => b._tag !== "List"))
    const nestedLists = Arr.filter(
      itemBlocks,
      (b): b is Extract<IrBlock, { readonly _tag: "List" }> => b._tag === "List"
    )
    if (nestedLists.length === 0) return text
    const items = Arr.flatMap(nestedLists, (l) => toOdtListItems(l.items))
    return { text, items, ordered: nestedLists[0]!.ordered }
  })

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
        const text = plainBlocksText(block.blocks)
        return text.length === 0 ? [] : [Odt.paragraph(text)]
      }
      case "List": {
        const items = toOdtListItems(block.items)
        return items.length === 0 ? [] : [block.ordered ? Odt.numbered(items) : Odt.bullets(items)]
      }
      case "Table":
        return [
          Odt.table(
            [
              Arr.map(block.headers, plainText),
              ...Arr.map(block.rows, (r) => Arr.map(r, plainText))
            ],
            { header: true }
          )
        ]
      case "Rule":
        return []
    }
  })
  const base = ir.metadata === undefined
    ? Odt.empty
    : Odt.setMetadata(Odt.empty, {
      ...(ir.metadata.title === undefined ? {} : { title: ir.metadata.title }),
      ...(ir.metadata.author === undefined ? {} : { author: ir.metadata.author })
    })
  return Odt.append(base, odtBlocks)
}

const readOdfTable = (tbl: Xml.Element): IrBlock | undefined => {
  const rowEls = [
    ...Arr.flatMap(childrenNamed(tbl, "table:table-header-rows"), (h) => childrenNamed(h, "table:table-row")),
    ...childrenNamed(tbl, "table:table-row")
  ]
  const rows = Arr.map(rowEls, (row) => {
    const rowCells: Array<ReadonlyArray<{ readonly _tag: "Text"; readonly text: string }>> = []
    for (const c of elements(row)) {
      const rep = Number(c.attributes["table:number-columns-repeated"] ?? "1")
      const count = Number.isInteger(rep) && rep > 0 ? Math.min(rep, 64) : 1
      if (c.name === "table:covered-table-cell") {
        for (let k = 0; k < count; k++) rowCells.push([])
      } else if (c.name === "table:table-cell") {
        const text = Str.trim(collectOdfText(c))
        const cellVal = text.length > 0 ? [{ _tag: "Text" as const, text }] : []
        for (let k = 0; k < count; k++) rowCells.push(cellVal)
      }
    }
    return rowCells
  })
  const first = rows[0]
  if (first === undefined || first.length === 0) return undefined
  return {
    _tag: "Table",
    headers: first,
    align: Arr.makeBy(first.length, () => undefined),
    rows: Arr.drop(rows, 1)
  }
}

const collectSlideFrames = (container: Xml.Element): ReadonlyArray<Xml.Element> => {
  const out: Array<Xml.Element> = []
  for (const child of elements(container)) {
    if (child.name === "presentation:notes") continue
    if (child.name === "draw:frame") {
      out.push(child)
    } else if (child.name === "draw:g") {
      for (const nested of collectSlideFrames(child)) out.push(nested)
    }
  }
  return out
}

export const readOdp = (deck: Odp.Presentation): IrDocument => {
  const slides = Odp.nodes(deck)
  const blocks: Array<IrBlock> = []
  for (let i = 0; i < slides.length; i++) {
    const s = slides[i]!
    if (i > 0) blocks.push({ _tag: "Rule" })
    if (s.title !== undefined && s.title.length > 0) {
      blocks.push({ _tag: "Heading", level: 2, children: [{ _tag: "Text", text: s.title }] })
    }
    const bodyLines: Array<string> = []
    const slideTables: Array<IrBlock> = []
    for (const frame of collectSlideFrames(s.element)) {
      if (frame.attributes["presentation:class"] === "title") continue
      const tbls = childrenNamed(frame, "table:table")
      if (tbls.length > 0) {
        for (const tbl of tbls) {
          const parsed = readOdfTable(tbl)
          if (parsed !== undefined) slideTables.push(parsed)
        }
        continue
      }
      for (const box of childrenNamed(frame, "draw:text-box")) {
        for (const p of descendants(box, "text:p")) {
          const line = collectOdfText(p)
          if (line.length > 0) bodyLines.push(line)
        }
      }
    }
    if (bodyLines.length > 0) {
      blocks.push({
        _tag: "List",
        ordered: false,
        items: Arr.map(bodyLines, (line): ReadonlyArray<IrBlock> => [
          { _tag: "Paragraph", children: [{ _tag: "Text", text: line }] }
        ])
      })
    }
    for (const tbl of slideTables) blocks.push(tbl)
    const speakerNotes = Odp.notes(deck, s)
    if (speakerNotes !== undefined && Str.trim(speakerNotes).length > 0) {
      blocks.push({
        _tag: "Blockquote",
        blocks: [{ _tag: "Paragraph", children: [{ _tag: "Text", text: Str.trim(speakerNotes) }] }]
      })
    }
  }
  const meta = Odp.metadata(deck)
  const metadata = meta.title !== undefined || meta.author !== undefined
    ? {
      ...(meta.title === undefined ? {} : { title: meta.title }),
      ...(meta.author === undefined ? {} : { author: meta.author })
    }
    : undefined
  return { ...(metadata === undefined ? {} : { metadata }), blocks }
}
