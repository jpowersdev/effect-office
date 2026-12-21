import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import * as Odp from "../Odp.ts"
import * as Odt from "../Odt.ts"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import { type IrBlock, type IrDocument, makeDocument, plainBlocksText, plainText } from "./document.ts"
import { collectOdfText, makeOdfBudget, type OdfExpansionBudget, readOdfTableGrid } from "./odf.ts"
import { childrenNamed, descendants, elements } from "./xml.ts"

const readOdtList = (listEl: Xml.Element, budget: OdfExpansionBudget): IrBlock | undefined => {
  const style = Str.toLowerCase(listEl.attributes["text:style-name"] ?? "")
  const ordered = Str.includes("number")(style)
  const items = Arr.map(childrenNamed(listEl, "text:list-item"), (li): ReadonlyArray<IrBlock> => {
    const itemBlocks: Array<IrBlock> = []
    for (const childEl of elements(li)) {
      if (childEl.name === "text:list") {
        const nested = readOdtList(childEl, budget)
        if (nested !== undefined) itemBlocks.push(nested)
      } else {
        const text = Str.trim(collectOdfText(childEl, budget))
        if (text.length > 0) itemBlocks.push({ _tag: "Paragraph", children: [{ _tag: "Text", text }] })
      }
    }
    return itemBlocks.length > 0 ? itemBlocks : [{ _tag: "Paragraph", children: [] }]
  })
  return items.length > 0 ? { _tag: "List", ordered, items } : undefined
}

export const readOdt = (doc: Odt.Document): IrDocument => {
  const budget = makeOdfBudget()
  const rectBudget = { remaining: 500_000 }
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
        const listBlock = readOdtList(node.element, budget)
        if (listBlock !== undefined) blocks.push(listBlock)
        break
      }
      case "Table": {
        const tbl = readOdfTable(node.element, budget, rectBudget)
        if (tbl !== undefined) blocks.push(tbl)
        break
      }
      case "Other":
        break
    }
  }
  const meta = Odt.metadata(doc)
  const metadata = meta.title !== undefined || meta.author !== undefined || meta.subject !== undefined ||
      meta.description !== undefined
    ? {
      ...(meta.title === undefined ? {} : { title: meta.title }),
      ...(meta.author === undefined ? {} : { author: meta.author }),
      ...(meta.subject === undefined ? {} : { subject: meta.subject }),
      ...(meta.description === undefined ? {} : { description: meta.description })
    }
    : undefined
  return makeDocument(blocks, metadata)
}

const isInlineableOdtFirst = (b: IrBlock): boolean =>
  b._tag === "Paragraph" || b._tag === "Heading" || b._tag === "CodeBlock" || b._tag === "Blockquote"

const isSimpleOdtListEntry = (itemBlocks: ReadonlyArray<IrBlock>): boolean => {
  if (itemBlocks.length === 0 || !isInlineableOdtFirst(itemBlocks[0]!)) return false
  for (let i = 1; i < itemBlocks.length; i++) {
    const sub = itemBlocks[i]!
    if (sub._tag !== "List" || !Arr.every(sub.items, isSimpleOdtListEntry)) return false
  }
  return true
}

const toSimpleOdtListItem = (itemBlocks: ReadonlyArray<IrBlock>): Odt.ListItem => {
  const first = itemBlocks[0]!
  const text = first._tag === "Paragraph" ? plainText(first.children) : plainBlocksText([first])
  const nestedLists = Arr.filter(
    Arr.drop(itemBlocks, 1),
    (b): b is Extract<IrBlock, { readonly _tag: "List" }> => b._tag === "List"
  )
  if (nestedLists.length === 0) return text
  const items = Arr.flatMap(nestedLists, (l) => Arr.map(l.items, toSimpleOdtListItem))
  return { text, items, ordered: nestedLists[0]!.ordered }
}

const renderOdtBlocks = (blocks: ReadonlyArray<IrBlock>): ReadonlyArray<Odt.Block> =>
  Arr.flatMap(blocks, (block): ReadonlyArray<Odt.Block> => {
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
        const out: Array<Odt.Block> = []
        let pending: Array<Odt.ListItem> = []
        const flushPending = (): void => {
          if (pending.length === 0) return
          out.push(block.ordered ? Odt.numbered(pending) : Odt.bullets(pending))
          pending = []
        }
        for (const itemBlocks of block.items) {
          if (itemBlocks.length === 0) continue
          if (isSimpleOdtListEntry(itemBlocks)) {
            pending.push(toSimpleOdtListItem(itemBlocks))
            continue
          }
          let idx = 0
          if (isInlineableOdtFirst(itemBlocks[0]!)) {
            const first = itemBlocks[0]!
            const text = first._tag === "Paragraph" ? plainText(first.children) : plainBlocksText([first])
            idx = 1
            const nestedLists: Array<Extract<IrBlock, { readonly _tag: "List" }>> = []
            while (idx < itemBlocks.length) {
              const cur = itemBlocks[idx]!
              if (cur._tag === "List" && Arr.every(cur.items, isSimpleOdtListEntry)) {
                nestedLists.push(cur)
                idx++
              } else {
                break
              }
            }
            pending.push(
              nestedLists.length > 0
                ? {
                  text,
                  items: Arr.flatMap(nestedLists, (l) => Arr.map(l.items, toSimpleOdtListItem)),
                  ordered: nestedLists[0]!.ordered
                }
                : text
            )
          }
          flushPending()
          for (; idx < itemBlocks.length; idx++) {
            for (const extra of renderOdtBlocks([itemBlocks[idx]!])) out.push(extra)
          }
        }
        flushPending()
        return out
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

export const writeOdt = (ir: IrDocument): Odt.Document => {
  const odtBlocks = renderOdtBlocks(ir.blocks)
  const base = ir.metadata === undefined
    ? Odt.empty
    : Odt.setMetadata(Odt.empty, {
      ...(ir.metadata.title === undefined ? {} : { title: ir.metadata.title }),
      ...(ir.metadata.author === undefined ? {} : { author: ir.metadata.author }),
      ...(ir.metadata.subject === undefined ? {} : { subject: ir.metadata.subject }),
      ...(ir.metadata.description === undefined ? {} : { description: ir.metadata.description })
    })
  return Odt.append(base, odtBlocks)
}

const readOdfTable = (
  tbl: Xml.Element,
  budget: OdfExpansionBudget,
  rectBudget: { remaining: number }
): IrBlock | undefined => {
  const grid = readOdfTableGrid(tbl, budget)
  const first = grid[0]
  if (first === undefined || first.length === 0) return undefined
  const cols = Arr.reduce(grid, 0, (max, r) => Math.max(max, r.length))
  if (cols > Math.floor(rectBudget.remaining / grid.length)) {
    throw OfficeError.make({
      reason: Unsupported.make({
        message: "ODF tables exceed the maximum conversion size (500000 cells)"
      })
    })
  }
  rectBudget.remaining -= grid.length * cols
  const toCell = (raw: string): ReadonlyArray<{ readonly _tag: "Text"; readonly text: string }> => {
    const text = Str.trim(raw)
    return text.length > 0 ? [{ _tag: "Text" as const, text }] : []
  }
  return {
    _tag: "Table",
    headers: Arr.makeBy(cols, (c) => toCell(first[c] ?? "")),
    align: Arr.makeBy(cols, () => undefined),
    rows: Arr.map(Arr.drop(grid, 1), (row) => Arr.makeBy(cols, (c) => toCell(row[c] ?? "")))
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
  const budget = makeOdfBudget()
  const rectBudget = { remaining: 500_000 }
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
          const parsed = readOdfTable(tbl, budget, rectBudget)
          if (parsed !== undefined) slideTables.push(parsed)
        }
        continue
      }
      for (const box of childrenNamed(frame, "draw:text-box")) {
        for (const p of descendants(box, "text:p")) {
          const line = collectOdfText(p, budget)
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
  const metadata = meta.title !== undefined || meta.author !== undefined || meta.subject !== undefined ||
      meta.description !== undefined
    ? {
      ...(meta.title === undefined ? {} : { title: meta.title }),
      ...(meta.author === undefined ? {} : { author: meta.author }),
      ...(meta.subject === undefined ? {} : { subject: meta.subject }),
      ...(meta.description === undefined ? {} : { description: meta.description })
    }
    : undefined
  return makeDocument(blocks, metadata)
}
