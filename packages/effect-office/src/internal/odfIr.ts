import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import * as Odp from "../Odp.ts"
import * as Odt from "../Odt.ts"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import {
  blocksInlines,
  cellLine,
  displayMath,
  type IrBlock,
  type IrDocument,
  type IrInline,
  lineCell,
  makeDocument,
  paragraphBlocks,
  plainText,
  withoutNotes
} from "./document.ts"
import { isDisplayMath, mathmlToTex } from "./mathml.ts"
import {
  collectOdfText,
  formulasAsText,
  makeOdfBudget,
  type OdfExpansionBudget,
  odfFormula,
  type OdfPackage,
  readOdfTableGrid
} from "./odf.ts"
import { type MergedArea, spanCells } from "./spans.ts"
import { child, childrenNamed, descendants, el, elements, mapChildren } from "./xml.ts"

type NoteSplitter = (text: string) => ReadonlyArray<IrInline>

const plainInlines: NoteSplitter = (text) => text.length === 0 ? [] : [{ _tag: "Text", text }]

/**
 * Takes the notes and formulas out of an element, leaving marks that survive reading it as plain text, and
 * gives a function that puts them back.
 */
const markNotes = (
  element: Xml.Element,
  pkg: OdfPackage,
  budget: OdfExpansionBudget
): readonly [Xml.Element, NoteSplitter] => {
  const notes: Array<IrInline> = []
  // XML cannot contain U+FFFF, so the text cannot have one of its own
  const mark = () => el("text:span", {}, [`\uffff${notes.length - 1}\uffff`])
  const visit = (parent: Xml.Element): Xml.Element =>
    mapChildren(parent, (node) => {
      const formula = node.name === "draw:frame" ? odfFormula(pkg, node) : undefined
      if (formula !== undefined) {
        const tex = mathmlToTex(formula)
        if (tex.length === 0) return node
        notes.push(isDisplayMath(formula) ? displayMath(tex) : { _tag: "Math", tex })
        return mark()
      }
      if (node.name !== "text:note") return visit(node)
      const lines = Arr.map(
        elements(formulasAsText(pkg, child(node, "text:note-body") ?? node)),
        (line) => Str.trim(collectOdfText(line, budget))
      )
      notes.push({ _tag: "Footnote", children: plainInlines(Arr.join(Arr.filter(lines, Str.isNonEmpty), "\n")) })
      return mark()
    })
  const marked = visit(element)
  return notes.length === 0 ? [element, plainInlines] : [
    marked,
    (text) =>
      Arr.flatMap(Str.split("\uffff")(text), (part, index): ReadonlyArray<IrInline> => {
        const note = index % 2 === 0 ? undefined : notes[Number(part)]
        return note === undefined ? plainInlines(part) : [note]
      })
  ]
}

/**
 * A paragraph, or the equation that is all there is in it. LibreOffice says that every formula
 * shows on a line of its own, also those with text around them.
 */
const toParagraph = (children: ReadonlyArray<IrInline>): ReadonlyArray<IrBlock> =>
  children.length === 1 ? paragraphBlocks(children) : lineCell(children)

const readOdtList = (
  listEl: Xml.Element,
  budget: OdfExpansionBudget,
  toInlines: NoteSplitter
): IrBlock | undefined => {
  const style = Str.toLowerCase(listEl.attributes["text:style-name"] ?? "")
  const ordered = Str.includes("number")(style)
  const items = Arr.map(childrenNamed(listEl, "text:list-item"), (li): ReadonlyArray<IrBlock> => {
    const itemBlocks: Array<IrBlock> = []
    for (const childEl of elements(li)) {
      if (childEl.name === "text:list") {
        const nested = readOdtList(childEl, budget, toInlines)
        if (nested !== undefined) itemBlocks.push(nested)
      } else {
        const text = Str.trim(collectOdfText(childEl, budget))
        for (const block of toParagraph(toInlines(text))) itemBlocks.push(block)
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
    const [element, toInlines] = markNotes(node.element, doc.pkg, budget)
    const text = element === node.element ? node.text : collectOdfText(element, budget)
    switch (node.kind) {
      case "Heading": {
        const level = Num.clamp(node.level ?? 1, { minimum: 1, maximum: 6 }) as 1 | 2 | 3 | 4 | 5 | 6
        if (text.length > 0) {
          blocks.push({ _tag: "Heading", level, children: toInlines(text) })
        }
        break
      }
      case "Paragraph": {
        for (const block of toParagraph(toInlines(text))) blocks.push(block)
        break
      }
      case "List": {
        const listBlock = readOdtList(element, budget, toInlines)
        if (listBlock !== undefined) blocks.push(listBlock)
        break
      }
      case "Table": {
        const tbl = readOdfTable(element, budget, rectBudget, toInlines)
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

/** The text of inline content, with its notes and equations apart when `Odt` can write them. */
const odtParagraph = (inlines: ReadonlyArray<IrInline>, notes: { next: number }): Odt.Paragraph => {
  const segments: Array<Odt.Inline> = []
  let isPlain = true
  const visit = (nodes: ReadonlyArray<IrInline>): void => {
    for (const node of nodes) {
      if (node._tag === "Footnote") {
        isPlain = false
        segments.push(Odt.footnote(`${notes.next++}`, plainText(withoutNotes(node.children))))
      } else if (node._tag === "Math") {
        isPlain = false
        segments.push(Odt.equation(node.tex))
      } else if ("children" in node) visit(node.children)
      else segments.push(plainText([node]))
    }
  }
  visit(inlines)
  return Odt.paragraph(isPlain ? plainText(inlines) : segments)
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
  const text = first._tag === "Paragraph"
    ? plainText(withoutNotes(first.children))
    : plainText(withoutNotes(blocksInlines([first])))
  const nestedLists = Arr.filter(
    Arr.drop(itemBlocks, 1),
    (b): b is Extract<IrBlock, { readonly _tag: "List" }> => b._tag === "List"
  )
  if (nestedLists.length === 0) return text
  const items = Arr.flatMap(nestedLists, (l) => Arr.map(l.items, toSimpleOdtListItem))
  return { text, items, ordered: nestedLists[0]!.ordered }
}

const renderOdtBlocks = (blocks: ReadonlyArray<IrBlock>, notes: { next: number }): ReadonlyArray<Odt.Block> =>
  Arr.flatMap(blocks, (block): ReadonlyArray<Odt.Block> => {
    switch (block._tag) {
      case "Heading":
        return [Odt.heading(block.level, plainText(withoutNotes(block.children)))]
      case "Paragraph":
        return [odtParagraph(block.children, notes)]
      case "CodeBlock":
        return [Odt.paragraph(block.code)]
      case "MathBlock":
        return [Odt.paragraph([Odt.equation(block.tex, { display: true })])]
      case "Blockquote": {
        const content = blocksInlines(block.blocks)
        return content.length === 0 ? [] : [odtParagraph(content, notes)]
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
            const text = first._tag === "Paragraph"
              ? plainText(withoutNotes(first.children))
              : plainText(withoutNotes(blocksInlines([first])))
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
            for (const extra of renderOdtBlocks([itemBlocks[idx]!], notes)) out.push(extra)
          }
        }
        flushPending()
        return out
      }
      case "Table":
        return [
          Odt.table(
            Arr.map(
              spanCells({ rows: [block.headers, ...block.rows], merged: block.merged }, []),
              (row) =>
                Arr.map(row, ({ colSpan, rowSpan, value }) => {
                  const line = cellLine(value)
                  const isPlain = line !== undefined &&
                    !Arr.some(line, (node) => node._tag === "Footnote" || node._tag === "Math")
                  const content = !isPlain
                    ? renderOdtBlocks(value, notes)
                    : plainText(withoutNotes(line))
                  return Odt.cell(content, { colSpan, rowSpan })
                })
            ),
            { header: true }
          )
        ]
      case "Rule":
        return []
    }
  })

export const writeOdt = (ir: IrDocument): Odt.Document => {
  const odtBlocks = renderOdtBlocks(ir.blocks, { next: 1 })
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
  rectBudget: { remaining: number },
  toInlines: NoteSplitter = plainInlines
): IrBlock | undefined => {
  const merged: Array<MergedArea> = []
  const sources: Array<ReadonlyArray<Xml.Element>> = []
  const grid = readOdfTableGrid(tbl, budget, merged, sources)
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
  // Repeated rows and cells share an element, which is read once
  const known = new Map<Xml.Element, ReadonlyArray<IrBlock>>()
  const toCell = (row: number, column: number): ReadonlyArray<IrBlock> => {
    const text = grid[row]![column]
    const source = sources[row]![column]
    if (text === undefined || source === undefined || source.name === "table:covered-table-cell") return []
    const existing = known.get(source)
    if (existing !== undefined) return existing
    const parts = elements(source)
    const blocks = parts.length > 1 || (parts.length === 1 && parts[0]!.name !== "text:p")
      ? readCellBlocks(source, budget, rectBudget, toInlines)
      : toParagraph(toInlines(Str.trim(text)))
    known.set(source, blocks)
    return blocks
  }
  return {
    _tag: "Table",
    headers: Arr.makeBy(cols, (c) => toCell(0, c)),
    align: Arr.makeBy(cols, () => undefined),
    rows: Arr.map(Arr.drop(grid, 1), (_, row) => Arr.makeBy(cols, (c) => toCell(row + 1, c))),
    ...(merged.length === 0 ? {} : { merged })
  }
}

/** The blocks of a table cell. */
const readCellBlocks = (
  cell: Xml.Element,
  budget: OdfExpansionBudget,
  rectBudget: { remaining: number },
  toInlines: NoteSplitter
): ReadonlyArray<IrBlock> =>
  Arr.flatMap(elements(cell), (node): ReadonlyArray<IrBlock> => {
    switch (node.name) {
      case "table:table": {
        const table = readOdfTable(node, budget, rectBudget, toInlines)
        return table === undefined ? [] : [table]
      }
      case "text:list": {
        const list = readOdtList(node, budget, toInlines)
        return list === undefined ? [] : [list]
      }
      case "text:section":
        return readCellBlocks(node, budget, rectBudget, toInlines)
      case "text:h": {
        const children = toInlines(Str.trim(collectOdfText(node, budget)))
        const level = Num.clamp(Number(node.attributes["text:outline-level"] ?? 1) || 1, { minimum: 1, maximum: 6 })
        return children.length === 0
          ? []
          : [{ _tag: "Heading", level: Math.trunc(level) as 1 | 2 | 3 | 4 | 5 | 6, children }]
      }
      case "office:annotation":
        return []
      default:
        return toParagraph(toInlines(Str.trim(collectOdfText(node, budget))))
    }
  })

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
    const equations: Array<IrBlock> = []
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
      const formula = odfFormula(deck.pkg, frame)
      const tex = formula === undefined ? "" : mathmlToTex(formula)
      if (tex.length > 0) equations.push({ _tag: "MathBlock", tex })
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
    for (const block of [...equations, ...slideTables]) blocks.push(block)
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
