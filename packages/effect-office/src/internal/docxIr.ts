import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import { pipe } from "effect/Function"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import * as Docx from "../Docx.ts"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import * as Opc from "../Opc.ts"
import {
  blocksInlines,
  cellLine,
  displayMath,
  type IrAlign,
  type IrBlock,
  type IrDocument,
  type IrInline,
  isMonospaceFont,
  makeDocument,
  normalizeInlines,
  paragraphBlocks,
  plainText,
  trimInlines,
  unwrapFormattingInline,
  withoutNotes
} from "./document.ts"
import {
  blockElements,
  hyperlinkInstruction,
  isWrapper,
  noteElements,
  resolveAlternates,
  rowCellElements,
  runElementText,
  tableRowElements,
  textBoxes
} from "./docxText.ts"
import { tryInspectImage } from "./images.ts"
import { mathText } from "./math.ts"
import { ommlToTex } from "./omml.ts"
import { dropUnusedColumns, spanCells } from "./spans.ts"
import { child, childrenNamed, descendants, elements, ownText } from "./xml.ts"

// -- Docx reader ------------------------------------------------------------

interface StyleInfo {
  readonly id: string
  readonly type: string
  readonly name: string
  readonly basedOn?: string | undefined
  readonly outlineLevel?: number | undefined
  readonly font?: string | undefined
  readonly numId?: string | undefined
}

const isToggleOn = (elem: Xml.Element | undefined): boolean => {
  if (elem === undefined) return false
  const val = elem.attributes["w:val"]
  return val === undefined || (val !== "0" && Str.toLowerCase(val) !== "false")
}

const readStyleMap = (doc: Docx.Document): ReadonlyMap<string, StyleInfo> => {
  const map = new Map<string, StyleInfo>()
  const stylesPath = Opc.related(doc.package, doc.main, "styles")[0]
  const xml = stylesPath === undefined ? undefined : Opc.getXml(doc.package, stylesPath)
  if (xml === undefined) return map
  for (const style of childrenNamed(xml, "w:style")) {
    const id = style.attributes["w:styleId"]
    if (id === undefined) continue
    const pPr = child(style, "w:pPr")
    const rPr = child(style, "w:rPr")
    const outlineRaw = child(pPr, "w:outlineLvl")?.attributes["w:val"]
    const outlineLevel = outlineRaw === undefined ? undefined : Option.getOrUndefined(Num.parse(outlineRaw))
    const font = child(rPr, "w:rFonts")?.attributes["w:ascii"] ?? child(rPr, "w:rFonts")?.attributes["w:hAnsi"]
    const numId = child(child(pPr, "w:numPr"), "w:numId")?.attributes["w:val"]
    const basedOn = child(style, "w:basedOn")?.attributes["w:val"]
    map.set(id, {
      id,
      type: style.attributes["w:type"] ?? "paragraph",
      name: child(style, "w:name")?.attributes["w:val"] ?? id,
      ...(basedOn === undefined ? {} : { basedOn }),
      ...(outlineLevel === undefined ? {} : { outlineLevel }),
      ...(font === undefined ? {} : { font }),
      ...(numId === undefined ? {} : { numId })
    })
  }
  return map
}

interface NumberingLevelInfo {
  readonly ordered: boolean
  readonly start?: number | undefined
}

const maxListStart = 2_147_483_647

const parseNonNegativeInt = (raw: string | undefined): number | undefined => {
  if (raw === undefined) return undefined
  const parsed = Option.getOrUndefined(Num.parse(raw))
  return parsed !== undefined && Number.isInteger(parsed) && parsed >= 0 && parsed <= maxListStart
    ? parsed
    : undefined
}

const readNumberingMap = (doc: Docx.Document): ReadonlyMap<string, ReadonlyMap<number, NumberingLevelInfo>> => {
  const numPath = Opc.related(doc.package, doc.main, "numbering")[0]
  const xml = numPath === undefined ? undefined : Opc.getXml(doc.package, numPath)
  const result = new Map<string, ReadonlyMap<number, NumberingLevelInfo>>()
  if (xml === undefined) return result

  const abstracts = new Map<string, ReadonlyMap<number, NumberingLevelInfo>>()
  for (const abs of childrenNamed(xml, "w:abstractNum")) {
    const absId = abs.attributes["w:abstractNumId"]
    if (absId === undefined) continue
    const levels = new Map<number, NumberingLevelInfo>()
    for (const lvl of childrenNamed(abs, "w:lvl")) {
      const ilvl = Option.getOrElse(Num.parse(lvl.attributes["w:ilvl"] ?? "0"), () => 0)
      const fmt = child(lvl, "w:numFmt")?.attributes["w:val"] ?? "bullet"
      const ordered = fmt !== "bullet" && fmt !== "none"
      const start = parseNonNegativeInt(child(lvl, "w:start")?.attributes["w:val"])
      levels.set(ilvl, { ordered, ...(start === undefined ? {} : { start }) })
    }
    abstracts.set(absId, levels)
  }

  for (const num of childrenNamed(xml, "w:num")) {
    const numId = num.attributes["w:numId"]
    const absId = child(num, "w:abstractNumId")?.attributes["w:val"]
    if (numId !== undefined && absId !== undefined) {
      const baseLevels = abstracts.get(absId)
      const levels = new Map<number, NumberingLevelInfo>(baseLevels ?? [])
      for (const ov of childrenNamed(num, "w:lvlOverride")) {
        const ilvl = Option.getOrElse(Num.parse(ov.attributes["w:ilvl"] ?? "0"), () => 0)
        const base = levels.get(ilvl)
        let ordered = base?.ordered ?? false
        let start = base?.start
        const lvlEl = child(ov, "w:lvl")
        if (lvlEl !== undefined) {
          const fmt = child(lvlEl, "w:numFmt")?.attributes["w:val"] ?? "bullet"
          ordered = fmt !== "bullet" && fmt !== "none"
          const lvlStart = parseNonNegativeInt(child(lvlEl, "w:start")?.attributes["w:val"])
          if (lvlStart !== undefined) start = lvlStart
        }
        const startOv = parseNonNegativeInt(child(ov, "w:startOverride")?.attributes["w:val"])
        if (startOv !== undefined) start = startOv
        levels.set(ilvl, { ordered, ...(start === undefined ? {} : { start }) })
      }
      if (baseLevels !== undefined || levels.size > 0) result.set(numId, levels)
    }
  }
  return result
}

const walkStyleChain = (
  styles: ReadonlyMap<string, StyleInfo>,
  styleId: string | undefined
): ReadonlyArray<StyleInfo> => {
  const chain: Array<StyleInfo> = []
  const seen = new Set<string>()
  let cur = styleId
  while (cur !== undefined && !seen.has(cur)) {
    seen.add(cur)
    const info = styles.get(cur)
    if (info === undefined) break
    chain.push(info)
    cur = info.basedOn
  }
  return chain
}

type ParagraphKind =
  | { readonly _tag: "Heading"; readonly level: 1 | 2 | 3 | 4 | 5 | 6 }
  | { readonly _tag: "CodeBlock" }
  | { readonly _tag: "Blockquote" }
  | {
    readonly _tag: "List"
    readonly ordered: boolean
    readonly level: number
    readonly numId?: string | undefined
    readonly start?: number | undefined
  }
  | { readonly _tag: "Paragraph" }

const classifyParagraph = (
  pPr: Xml.Element | undefined,
  styles: ReadonlyMap<string, StyleInfo>,
  numbering: ReadonlyMap<string, ReadonlyMap<number, NumberingLevelInfo>>
): ParagraphKind => {
  const styleId = child(pPr, "w:pStyle")?.attributes["w:val"]
  const chain = walkStyleChain(styles, styleId)

  const numPr = child(pPr, "w:numPr")
  const directNumId = child(numPr, "w:numId")?.attributes["w:val"]
  const inheritedNumId = Arr.filter(chain, (s) => s.numId !== undefined)[0]?.numId
  const numId = directNumId ?? inheritedNumId
  if (numId !== undefined && numId !== "0") {
    const ilvl = Option.getOrElse(Num.parse(child(numPr, "w:ilvl")?.attributes["w:val"] ?? "0"), () => 0)
    const info = numbering.get(numId)?.get(ilvl)
    const ordered = info?.ordered ?? false
    return {
      _tag: "List",
      ordered,
      level: ilvl,
      numId,
      ...(ordered && info?.start !== undefined ? { start: info.start } : {})
    }
  }

  for (const info of chain) {
    const lower = Str.toLowerCase(info.name)
    if (lower === "title") return { _tag: "Heading", level: 1 }
    const headingMatch = /^heading\s*([1-6])$/.exec(lower)
    if (headingMatch !== null) {
      return { _tag: "Heading", level: Number.parseInt(headingMatch[1]!, 10) as 1 | 2 | 3 | 4 | 5 | 6 }
    }
    if (lower === "code block" || lower === "codeblock" || lower === "source code") {
      return { _tag: "CodeBlock" }
    }
    if (lower === "callout" || lower === "quote" || lower === "intense quote") {
      return { _tag: "Blockquote" }
    }
    if (lower === "list bullet") return { _tag: "List", ordered: false, level: 0 }
    if (lower === "list number") return { _tag: "List", ordered: true, level: 0 }
  }

  const directOutline = child(pPr, "w:outlineLvl")?.attributes["w:val"]
  if (directOutline !== undefined) {
    const level = Option.getOrUndefined(Num.parse(directOutline))
    if (level !== undefined && level >= 0 && level <= 5) {
      return { _tag: "Heading", level: (level + 1) as 1 | 2 | 3 | 4 | 5 | 6 }
    }
  }
  for (const info of chain) {
    if (info.outlineLevel !== undefined && info.outlineLevel >= 0 && info.outlineLevel <= 5) {
      return { _tag: "Heading", level: (info.outlineLevel + 1) as 1 | 2 | 3 | 4 | 5 | 6 }
    }
    if (info.id !== "Normal" && isMonospaceFont(info.font)) {
      return { _tag: "CodeBlock" }
    }
  }

  return { _tag: "Paragraph" }
}

const isCodeRun = (rPr: Xml.Element | undefined, styles: ReadonlyMap<string, StyleInfo>): boolean => {
  if (rPr === undefined) return false
  const rStyleId = child(rPr, "w:rStyle")?.attributes["w:val"]
  for (const info of walkStyleChain(styles, rStyleId)) {
    const lower = Str.toLowerCase(info.name)
    if (lower === "code" || lower === "inline code" || isMonospaceFont(info.font)) return true
  }
  const font = child(rPr, "w:rFonts")?.attributes["w:ascii"] ?? child(rPr, "w:rFonts")?.attributes["w:hAnsi"]
  return isMonospaceFont(font)
}

/** What reading the inline content of a part needs. Links and pictures belong to the part they are in. */
interface PartReader {
  readonly doc: Docx.Document
  readonly styles: ReadonlyMap<string, StyleInfo>
  readonly externalRels: ReadonlyMap<string, string>
  readonly internalRels: ReadonlyMap<string, string>
  /** The note a reference is to, or `undefined` inside a note, which cannot have notes. */
  readonly note: ((reference: Xml.Element) => IrInline | undefined) | undefined
}

const partReader = (
  doc: Docx.Document,
  styles: ReadonlyMap<string, StyleInfo>,
  part: string,
  note: PartReader["note"]
): PartReader => ({
  doc,
  styles,
  externalRels: new Map(Arr.map(Opc.externalRelationships(doc.package, part), (rel) => [rel.id, rel.path])),
  internalRels: new Map(Arr.map(Opc.relationships(doc.package, part), (rel) => [rel.id, rel.path])),
  note
})

/** The elements with a name in a drawing, without those in its text boxes, which are read as text. */
const drawn = (element: Xml.Element, name: string): ReadonlyArray<Xml.Element> =>
  Arr.flatMap(
    elements(element),
    (node) => node.name === "w:txbxContent" ? [] : node.name === name ? [node] : drawn(node, name)
  )

const extractImages = (drawing: Xml.Element, reader: PartReader): ReadonlyArray<IrInline> => {
  const image = (id: string | undefined, alt: string): ReadonlyArray<IrInline> => {
    const path = id === undefined ? undefined : reader.internalRels.get(id)
    if (path === undefined) return []
    const bytes = reader.doc.package.parts.get(path)?.bytes
    return [{ _tag: "Image", url: path, alt, ...(bytes === undefined ? {} : { bytes }) }]
  }
  if (drawing.name === "w:drawing") {
    const properties = drawn(drawing, "wp:docPr")[0]?.attributes
    const alt = properties?.descr ?? properties?.name ?? ""
    return Arr.flatMap(drawn(drawing, "a:blip"), (blip) => image(blip.attributes["r:embed"], alt))
  }
  return Arr.flatMap(
    drawn(drawing, "v:imagedata"),
    (picture) => image(picture.attributes["r:id"], picture.attributes["o:title"] ?? "")
  )
}

const extractRunInlines = (run: Xml.Element, reader: PartReader, rawCode: boolean): ReadonlyArray<IrInline> => {
  const rPr = child(run, "w:rPr")
  const code = !rawCode && isCodeRun(rPr, reader.styles)
  const isFormatted = (name: string) => !rawCode && !code && isToggleOn(child(rPr, name))
  const underline = child(rPr, "w:u")?.attributes["w:val"]
  const vertAlign = !rawCode && !code ? child(rPr, "w:vertAlign")?.attributes["w:val"] : undefined

  const parts: Array<IrInline> = []
  const notes: Array<IrInline> = []
  for (const node of elements(run)) {
    const text = runElementText(node)
    if (text === "\n" && node.name !== "w:t") {
      if (node.attributes["w:type"] !== "page") {
        parts.push(rawCode ? { _tag: "Text", text: "\n" } : { _tag: "HardBreak" })
      }
    } else if (text !== undefined) {
      if (code) parts.push({ _tag: "Code", code: text })
      else parts.push({ _tag: "Text", text: text === "\t" && !rawCode ? " " : text })
    } else if (node.name === "w:drawing" || node.name === "w:pict" || node.name === "w:object") {
      for (const image of extractImages(node, reader)) parts.push(image)
    } else if (node.name === "w:footnoteReference" || node.name === "w:endnoteReference") {
      const note = reader.note?.(node)
      if (note !== undefined) notes.push(note)
    }
  }

  let wrapped: ReadonlyArray<IrInline> = normalizeInlines(parts)
  if (wrapped.length === 0) return notes
  if (vertAlign === "superscript") wrapped = [{ _tag: "Superscript", children: wrapped }]
  else if (vertAlign === "subscript") wrapped = [{ _tag: "Subscript", children: wrapped }]
  if (isFormatted("w:strike") || isFormatted("w:dstrike")) wrapped = [{ _tag: "Strike", children: wrapped }]
  if (!rawCode && !code && underline !== undefined && underline !== "none") {
    wrapped = [{ _tag: "Underline", children: wrapped }]
  }
  if (isFormatted("w:i")) wrapped = [{ _tag: "Emphasis", children: wrapped }]
  if (isFormatted("w:b")) wrapped = [{ _tag: "Strong", children: wrapped }]
  return [...wrapped, ...notes]
}

/** The text of a link without its underline, which every link has. */
const withoutUnderline = (inlines: ReadonlyArray<IrInline>): ReadonlyArray<IrInline> =>
  Arr.flatMap(inlines, (node): ReadonlyArray<IrInline> => {
    switch (node._tag) {
      case "Underline":
        return withoutUnderline(node.children)
      case "Strong":
      case "Emphasis":
      case "Strike":
        return [{ _tag: node._tag, children: withoutUnderline(node.children) }]
      default:
        return [node]
    }
  })

const extractParagraphInlines = (
  paragraph: Xml.Element,
  reader: PartReader,
  rawCode = false
): ReadonlyArray<IrInline> => {
  // Fields that have begun: a link can be written as a field, whose result is the runs between
  // its "separate" and "end" marks
  const fields: Array<{ instruction: string; out: Array<IrInline> | undefined; start: number }> = []

  const readFieldMarks = (run: Xml.Element, out: Array<IrInline>): void => {
    for (const node of elements(run)) {
      const field = fields[fields.length - 1]
      if (node.name === "w:instrText") {
        if (field !== undefined) field.instruction += ownText(node)
        continue
      }
      if (node.name !== "w:fldChar") continue
      switch (node.attributes["w:fldCharType"]) {
        case "begin":
          fields.push({ instruction: "", out: undefined, start: 0 })
          break
        case "separate":
          if (field !== undefined) {
            field.out = out
            field.start = out.length
          }
          break
        case "end": {
          fields.pop()
          const url = field === undefined || rawCode ? undefined : hyperlinkInstruction(field.instruction)
          if (field === undefined || url === undefined || field.out !== out || out.length <= field.start) break
          const inner = out.splice(field.start)
          out.push({ _tag: "Link", url, children: normalizeInlines(withoutUnderline(inner)) })
          break
        }
      }
    }
  }

  const visit = (nodes: ReadonlyArray<Xml.Element>, out: Array<IrInline>): Array<IrInline> => {
    for (const node of nodes) {
      if (node.name === "w:r") {
        readFieldMarks(node, out)
        for (const inline of extractRunInlines(node, reader, rawCode)) out.push(inline)
      } else if (node.name === "w:hyperlink") {
        const rid = node.attributes["r:id"]
        const anchor = node.attributes["w:anchor"]
        const target = rid === undefined ? undefined : reader.externalRels.get(rid)
        const url = target ?? (anchor === undefined ? undefined : `#${anchor}`)
        const inner = visit(elements(node), [])
        if (inner.length === 0) continue
        if (url !== undefined && !rawCode) {
          out.push({ _tag: "Link", url, children: normalizeInlines(withoutUnderline(inner)) })
        } else {
          for (const item of inner) out.push(item)
        }
      } else if (node.name === "m:oMath" || node.name === "m:oMathPara") {
        const isDisplay = node.name === "m:oMathPara"
        for (const math of isDisplay ? descendants(node, "m:oMath") : [node]) {
          const tex = ommlToTex(math)
          if (tex.length === 0) continue
          out.push(rawCode ? { _tag: "Text", text: tex } : isDisplay ? displayMath(tex) : { _tag: "Math", tex })
        }
      } else if (isWrapper(node)) {
        visit(elements(node), out)
      }
    }
    return out
  }
  return normalizeInlines(visit(elements(paragraph), []))
}

/** The paragraphs and tables of a container, with those of a text box after the paragraph it is anchored in. */
const shownBlocks = (container: Xml.Element): ReadonlyArray<Xml.Element> =>
  Arr.flatMap(
    blockElements(container),
    (block) => block.name === "w:p" ? [block, ...Arr.flatMap(textBoxes(block), shownBlocks)] : [block]
  )

/** The content of a note as lines, with a line for each row of a table inside it. */
const inlineLines = (container: Xml.Element, reader: PartReader): ReadonlyArray<ReadonlyArray<IrInline>> =>
  Arr.filter(
    Arr.flatMap(shownBlocks(container), (block): ReadonlyArray<ReadonlyArray<IrInline>> =>
      block.name === "w:p"
        ? [trimInlines(extractParagraphInlines(block, reader))]
        : Arr.map(shownRows(block), (row) =>
          joinInlines(
            Arr.filter(
              Arr.map(rowCellElements(row), (cell) => joinInlines(inlineLines(cell, reader), { _tag: "HardBreak" })),
              (cell) => cell.length > 0
            ),
            { _tag: "Text", text: " " }
          ))),
    (line) => line.length > 0
  )

const joinInlines = (lines: ReadonlyArray<ReadonlyArray<IrInline>>, separator: IrInline): ReadonlyArray<IrInline> =>
  normalizeInlines(Arr.flatMap(lines, (line, index) => index === 0 ? line : [separator, ...line]))

/** The rows of a table without those that are tracked as deleted. */
const shownRows = (table: Xml.Element): ReadonlyArray<Xml.Element> =>
  Arr.filter(tableRowElements(table), (row) => child(child(row, "w:trPr"), "w:del") === undefined)

/** Finds the note that a reference is to, reading each note once. */
const makeNoteReader = (doc: Docx.Document, styles: ReadonlyMap<string, StyleInfo>): PartReader["note"] => {
  const load = (kind: "footnote" | "endnote") => {
    const path = Opc.related(doc.package, doc.main, `${kind}s`)[0]
    const xml = path === undefined ? undefined : Opc.getXml(doc.package, path)
    if (path === undefined || xml === undefined) return () => undefined
    const notes = noteElements(xml, `w:${kind}`)
    const reader = partReader(doc, styles, path, undefined)
    const read = new Map<string, IrInline>()
    return (id: string): IrInline | undefined => {
      const existing = read.get(id)
      const note = notes.get(id)
      if (existing !== undefined || note === undefined) return existing
      const children = joinInlines(inlineLines(resolveAlternates(note), reader), { _tag: "HardBreak" })
      const next: IrInline = { _tag: "Footnote", children }
      read.set(id, next)
      return next
    }
  }
  const footnote = load("footnote")
  const endnote = load("endnote")
  return (reference) => {
    const id = reference.attributes["w:id"]
    if (id === undefined) return undefined
    return reference.name === "w:footnoteReference" ? footnote(id) : endnote(id)
  }
}

interface RawListItem {
  readonly ordered: boolean
  readonly level: number
  readonly numId?: string | undefined
  readonly start?: number | undefined
  readonly inlines: ReadonlyArray<IrInline>
}

const buildNestedLists = (items: ReadonlyArray<RawListItem>): ReadonlyArray<IrBlock> => {
  if (items.length === 0) return []
  const lists: Array<IrBlock> = []
  let i = 0
  while (i < items.length) {
    const first = items[i]!
    const ordered = first.ordered
    const baseLevel = first.level
    const numId = first.numId
    const start = first.start
    const listItems: Array<ReadonlyArray<IrBlock>> = []
    while (i < items.length) {
      const item = items[i]!
      if (item.level < baseLevel) break
      if (item.level === baseLevel && (item.ordered !== ordered || item.numId !== numId)) break
      const blocks: Array<IrBlock> = []
      if (item.inlines.length > 0) blocks.push({ _tag: "Paragraph", children: item.inlines })
      i++
      const nested: Array<RawListItem> = []
      while (i < items.length && items[i]!.level > baseLevel) {
        nested.push(items[i]!)
        i++
      }
      if (nested.length > 0) {
        for (const sub of buildNestedLists(nested)) blocks.push(sub)
      }
      if (blocks.length === 0) blocks.push({ _tag: "Paragraph", children: [] })
      listItems.push(blocks)
    }
    lists.push({
      _tag: "List",
      ordered,
      ...(ordered && start !== undefined && start !== 1 ? { start } : {}),
      items: listItems
    })
  }
  return lists
}

const readCellAlign = (cell: Xml.Element): IrAlign => {
  const firstP = child(cell, "w:p")
  const jc = child(child(firstP, "w:pPr"), "w:jc")?.attributes["w:val"]
  return jc === "left" || jc === "center" || jc === "right" ? jc : undefined
}

const parseDocxGridSpan = (raw: string | undefined, fallback: number): number => {
  if (raw === undefined) return fallback
  const parsed = Option.getOrElse(Num.parse(raw), () => fallback)
  if (!Number.isFinite(parsed) || parsed > 1024) {
    throw OfficeError.make({
      reason: Unsupported.make({ message: `DOCX table grid span exceeds maximum supported width (1024): ${raw}` })
    })
  }
  return Math.max(fallback, Math.trunc(parsed))
}

const tooManyCells = () =>
  OfficeError.make({
    reason: Unsupported.make({ message: "DOCX tables exceed the maximum conversion size (500000 cells)" })
  })

/** Whether a cell starts a merged area (`"restart"`), or is part of the one above or before it. */
const readMerge = (cellProperties: Xml.Element | undefined, name: "w:vMerge" | "w:hMerge") => {
  const merge = child(cellProperties, name)
  return merge === undefined ? undefined : merge.attributes["w:val"] === "restart" ? "restart" : "continue"
}

const extractTable = (
  tbl: Xml.Element,
  body: BodyReader
): ReadonlyArray<IrBlock> => {
  const { rectBudget } = body
  const trs = shownRows(tbl)
  if (trs.length === 0) return []
  const rows: Array<Array<ReadonlyArray<IrBlock>>> = []
  const areas: Array<{ readonly row: number; readonly column: number; rowSpan: number; colSpan: number }> = []
  const used = new Set<number>()
  const aligns = new Map<number, IrAlign>()
  const spannedAligns = new Map<number, IrAlign>()
  // The areas that the row above is part of, by their first column
  let above = new Map<number, { readonly area: typeof areas[number]; readonly width: number }>()
  let expandedCells = 0
  const expand = (count: number) => {
    if (count > rectBudget.remaining - expandedCells) throw tooManyCells()
    expandedCells += count
  }
  for (const [row, tr] of trs.entries()) {
    const gridBefore = parseDocxGridSpan(child(child(tr, "w:trPr"), "w:gridBefore")?.attributes["w:val"], 0)
    expand(gridBefore)
    const cells: Array<ReadonlyArray<IrBlock>> = []
    for (let g = 0; g < gridBefore; g++) cells.push([])
    const current: typeof above = new Map()
    let previous: typeof areas[number] | undefined
    for (const tc of rowCellElements(tr)) {
      const tcPr = child(tc, "w:tcPr")
      const colSpan = parseDocxGridSpan(child(tcPr, "w:gridSpan")?.attributes["w:val"], 1)
      expand(colSpan)
      const column = cells.length
      const vertical = readMerge(tcPr, "w:vMerge")
      const started = vertical === "continue" ? above.get(column) : undefined
      if (previous !== undefined && readMerge(tcPr, "w:hMerge") === "continue") {
        if (previous.row === row) previous.colSpan += colSpan
        for (let s = 0; s < colSpan; s++) cells.push([])
        continue
      }
      // Word shows a cell that continues an area of another width as a cell of its own
      if (started !== undefined && started.width === colSpan) {
        started.area.rowSpan++
        current.set(column, started)
        previous = started.area
        for (let s = 0; s < colSpan; s++) cells.push([])
        continue
      }
      const area = { row, column, rowSpan: 1, colSpan }
      areas.push(area)
      previous = area
      if (vertical !== undefined) current.set(column, { area, width: colSpan })
      used.add(column)
      const align = readCellAlign(tc)
      if (colSpan === 1 && !aligns.has(column)) aligns.set(column, align)
      cells.push(readBlocks(tc, body))
      for (let s = 0; s < colSpan; s++) {
        if (s > 0) cells.push([])
        if (row === 0) spannedAligns.set(column + s, align)
      }
    }
    above = current
    rows.push(cells)
  }
  const maxCols = Arr.reduce(rows, 0, (max, cells) => Math.max(max, cells.length))
  if (maxCols === 0) return []
  if (maxCols > Math.floor(rectBudget.remaining / rows.length)) throw tooManyCells()
  rectBudget.remaining -= rows.length * maxCols
  const grid = dropUnusedColumns({
    rows: [Arr.makeBy(maxCols, (c) => rows[0]![c] ?? []), ...Arr.drop(rows, 1)],
    merged: Arr.filter(areas, (area) => area.rowSpan > 1 || area.colSpan > 1)
  }, used)
  // The text of a header is bold in every format, so that is not kept as formatting
  const unwrapHeader = (blocks: ReadonlyArray<IrBlock>): ReadonlyArray<IrBlock> =>
    Arr.map(blocks, (block) =>
      block._tag === "List"
        ? { ...block, items: Arr.map(block.items, unwrapHeader) }
        : block._tag === "Paragraph" && block.children.length === 1 && block.children[0]!._tag === "Strong"
        ? { _tag: "Paragraph", children: block.children[0]!.children }
        : block)
  return [{
    _tag: "Table",
    headers: Arr.map(grid.rows[0] ?? [], unwrapHeader),
    align: pipe(
      Arr.range(0, maxCols - 1),
      Arr.filter((column) => used.has(column)),
      Arr.map((column) => aligns.has(column) ? aligns.get(column) : spannedAligns.get(column))
    ),
    rows: Arr.drop(grid.rows, 1),
    ...(grid.merged.length === 0 ? {} : { merged: grid.merged })
  }]
}

/** What reading a body and the cells of its tables share. */
interface BodyReader {
  readonly reader: PartReader
  readonly styles: ReadonlyMap<string, StyleInfo>
  readonly numbering: ReadonlyMap<string, ReadonlyMap<number, NumberingLevelInfo>>
  readonly rectBudget: { remaining: number }
  /** The next number of each list by level, which goes on from one cell or place to another. */
  readonly numCounters: Map<string, Map<number, number>>
}

/** The blocks of a body or table cell. */
const readBlocks = (container: Xml.Element, body: BodyReader): ReadonlyArray<IrBlock> => {
  const { numCounters, numbering, reader, styles } = body
  const blocks: Array<IrBlock> = []
  let listBuf: Array<RawListItem> = []
  let codeBuf: Array<string> = []
  let quoteBuf: Array<IrBlock> = []

  const flushList = () => {
    if (listBuf.length === 0) return
    for (const list of buildNestedLists(listBuf)) blocks.push(list)
    listBuf = []
  }
  const flushCode = () => {
    if (codeBuf.length === 0) return
    blocks.push({ _tag: "CodeBlock", code: Arr.join(codeBuf, "\n") })
    codeBuf = []
  }
  const flushQuote = () => {
    if (quoteBuf.length === 0) return
    blocks.push({ _tag: "Blockquote", blocks: quoteBuf })
    quoteBuf = []
  }
  const flushAll = () => {
    flushList()
    flushCode()
    flushQuote()
  }

  for (const node of shownBlocks(container)) {
    if (node.name === "w:tbl") {
      flushAll()
      for (const table of extractTable(node, body)) blocks.push(table)
      continue
    }

    const pPr = child(node, "w:pPr")
    const kind = classifyParagraph(pPr, styles, numbering)

    if (kind._tag === "CodeBlock") {
      flushList()
      flushQuote()
      const rawInlines = extractParagraphInlines(node, reader, true)
      codeBuf.push(plainText(rawInlines))
      continue
    }

    const inlines = extractParagraphInlines(node, reader)
    const hasBottomBorder = child(child(pPr, "w:pBdr"), "w:bottom") !== undefined
    const hasContent = inlines.length > 0

    if (kind._tag === "List") {
      flushCode()
      flushQuote()
      const trimmed = trimInlines(inlines)
      if (
        listBuf.length > 0 &&
        kind.level === 0 &&
        (listBuf[0]!.ordered !== kind.ordered || listBuf[0]!.numId !== kind.numId)
      ) {
        flushList()
      }
      let itemStart = kind.start
      if (kind.numId !== undefined) {
        let perLevel = numCounters.get(kind.numId)
        if (perLevel !== undefined) {
          for (const deeper of perLevel.keys()) {
            if (deeper > kind.level) perLevel.delete(deeper)
          }
        }
        if (kind.ordered) {
          if (perLevel === undefined) {
            perLevel = new Map<number, number>()
            numCounters.set(kind.numId, perLevel)
          }
          const current = perLevel.get(kind.level) ?? (kind.start ?? 1)
          itemStart = current
          perLevel.set(kind.level, current < maxListStart ? current + 1 : maxListStart)
        }
      }
      listBuf.push({
        ordered: kind.ordered,
        level: kind.level,
        ...(kind.numId === undefined ? {} : { numId: kind.numId }),
        ...(itemStart === undefined ? {} : { start: itemStart }),
        inlines: trimmed
      })
      continue
    }

    if (!hasContent) {
      flushAll()
      if (hasBottomBorder) blocks.push({ _tag: "Rule" })
      continue
    }

    if (kind._tag === "Blockquote") {
      flushList()
      flushCode()
      const trimmed = trimInlines(inlines)
      for (const block of paragraphBlocks(trimmed)) quoteBuf.push(block)
      continue
    }

    flushAll()
    const trimmed = trimInlines(inlines)
    if (trimmed.length === 0) continue

    if (kind._tag === "Heading") {
      blocks.push({ _tag: "Heading", level: kind.level, children: trimmed })
    } else {
      for (const block of paragraphBlocks(trimmed)) blocks.push(block)
    }
  }

  flushAll()
  return blocks
}

export const readDocx = (doc: Docx.Document): IrDocument => {
  const root = Opc.getXml(doc.package, doc.main)
  const body = child(root, "w:body")
  if (body === undefined) return makeDocument([])

  const styles = readStyleMap(doc)
  const blocks = readBlocks(resolveAlternates(body), {
    reader: partReader(doc, styles, doc.main, makeNoteReader(doc, styles)),
    styles,
    numbering: readNumberingMap(doc),
    rectBudget: { remaining: 500_000 },
    numCounters: new Map()
  })

  const coreMeta = Docx.metadata(doc)
  const firstHeading = blocks[0]?._tag === "Heading" && blocks[0]!.level === 1
    ? plainText(blocks[0]!.children)
    : undefined
  const title = coreMeta.title ?? firstHeading
  const author = coreMeta.author
  const subject = coreMeta.subject
  const description = coreMeta.description
  const metadata = title !== undefined || author !== undefined || subject !== undefined || description !== undefined
    ? {
      ...(title === undefined ? {} : { title }),
      ...(author === undefined ? {} : { author }),
      ...(subject === undefined ? {} : { subject }),
      ...(description === undefined ? {} : { description })
    }
    : undefined
  return makeDocument(blocks, metadata)
}

// -- Docx writer ------------------------------------------------------------

type DocxInline = string | Docx.Text | Docx.Link | Docx.Image | Docx.Footnote | Docx.Equation

const toDocxInlines = (
  inlines: ReadonlyArray<IrInline>,
  style: {
    readonly bold?: boolean | undefined
    readonly italic?: boolean | undefined
    readonly underline?: boolean | undefined
    readonly strike?: boolean | undefined
    readonly vertAlign?: "superscript" | "subscript" | undefined
  } = {}
): ReadonlyArray<DocxInline> =>
  Arr.flatMap(inlines, (node): ReadonlyArray<DocxInline> => {
    switch (node._tag) {
      case "Text":
        return style.bold === true || style.italic === true || style.underline === true || style.strike === true ||
            style.vertAlign !== undefined
          ? [Docx.text(node.text, style)]
          : [node.text]
      case "Strong":
        return toDocxInlines(node.children, { ...style, bold: true })
      case "Emphasis":
        return toDocxInlines(node.children, { ...style, italic: true })
      case "Underline":
        return toDocxInlines(node.children, { ...style, underline: true })
      case "Strike":
        return toDocxInlines(node.children, { ...style, strike: true })
      case "Superscript":
        return toDocxInlines(node.children, { ...style, vertAlign: "superscript" })
      case "Subscript":
        return toDocxInlines(node.children, { ...style, vertAlign: "subscript" })
      case "Code":
        return [Docx.text(node.code, { ...style, style: "Code" })]
      case "Link": {
        const parts = toDocxInlines(node.children, style)
        const inner = Arr.flatMap(
          parts,
          (part): ReadonlyArray<string | Docx.Text> =>
            typeof part === "string" || part._tag === "Text"
              ? [part]
              // Links hold only text
              : part._tag === "Equation"
              ? [Docx.text(mathText(part.tex), style)]
              : []
        )
        const notes = Arr.filter(parts, (part) => typeof part !== "string" && part._tag === "Footnote")
        return [Docx.link(inner.length === 0 ? node.url : inner, node.url), ...notes]
      }
      case "Image": {
        if (node.bytes !== undefined && tryInspectImage(node.bytes) !== undefined) {
          return [Docx.image(node.bytes, { width: 140, ...(node.alt.length > 0 ? { alt: node.alt } : {}) })]
        }
        return [Docx.text(node.alt.length > 0 ? node.alt : node.url, { italic: true, color: "64748B" })]
      }
      case "HardBreak":
        return ["\n"]
      case "Math":
        return [Docx.equation(node.tex)]
      case "Footnote":
        return [Docx.footnote(toDocxInlines(withoutNotes(node.children)))]
    }
  })

type DocxBlock = Exclude<Docx.Block, Docx.SectionBreak>

const renderDocxBlocks = (
  blocks: ReadonlyArray<IrBlock>,
  state: { usedTitle: boolean },
  /** The width there is, in points: of the page, or of the table cell the blocks are in. */
  pageWidth = 468,
  listLevel = 0
): ReadonlyArray<DocxBlock> =>
  Arr.flatMap(blocks, (block): ReadonlyArray<DocxBlock> => {
    switch (block._tag) {
      case "Heading": {
        const content = toDocxInlines(block.children)
        if (block.level === 1 && !state.usedTitle) {
          state.usedTitle = true
          return [Docx.title(content)]
        }
        const level: 1 | 2 | 3 = block.level <= 2 ? 1 : block.level === 3 ? 2 : 3
        return [Docx.heading(level, content)]
      }
      case "Paragraph": {
        if (block.children.length === 1) {
          const single = unwrapFormattingInline(block.children[0]!)
          if (single._tag === "Image" && single.bytes !== undefined && tryInspectImage(single.bytes) !== undefined) {
            return [
              Docx.image(single.bytes, {
                width: Math.min(220, pageWidth),
                ...(single.alt.length > 0 ? { alt: single.alt } : {})
              })
            ]
          }
        }
        return [Docx.paragraph(toDocxInlines(block.children))]
      }
      case "CodeBlock":
        return [Docx.paragraph(block.code, { style: "Code Block" })]
      case "MathBlock":
        return [Docx.paragraph(Docx.equation(block.tex, { display: true }))]
      case "Blockquote": {
        const content = toDocxInlines(blocksInlines(block.blocks))
        return content.length === 0 ? [] : [Docx.paragraph(content, { style: "Callout" })]
      }
      case "List": {
        const isStandaloneImage = (b: IrBlock): boolean =>
          b._tag === "Paragraph" &&
          b.children.length === 1 &&
          b.children[0]!._tag === "Image" &&
          b.children[0]!.bytes !== undefined &&
          tryInspectImage(b.children[0]!.bytes) !== undefined
        const isInlineableFirst = (b: IrBlock): boolean =>
          (b._tag === "Paragraph" && !isStandaloneImage(b)) ||
          b._tag === "Heading" ||
          b._tag === "CodeBlock" ||
          b._tag === "Blockquote"
        const inlineContentOf = (b: IrBlock): Docx.Content =>
          b._tag === "Paragraph" ? toDocxInlines(b.children) : toDocxInlines(blocksInlines([b]))
        const isSimpleEntry = (itemBlocks: ReadonlyArray<IrBlock>): boolean => {
          if (itemBlocks.length === 0) return false
          const startIdx = isInlineableFirst(itemBlocks[0]!) ? 1 : itemBlocks[0]!._tag === "List" ? 0 : -1
          if (startIdx < 0) return false
          for (let i = startIdx; i < itemBlocks.length; i++) {
            const sub = itemBlocks[i]!
            if (sub._tag !== "List" || !Arr.every(sub.items, isSimpleEntry)) return false
          }
          return true
        }
        const toNestedList = (sub: Extract<IrBlock, { readonly _tag: "List" }>): Docx.List =>
          sub.ordered
            ? Docx.numbered(
              Arr.map(sub.items, toSimpleListItem),
              sub.start === undefined || sub.start === 1 ? undefined : { start: sub.start }
            )
            : Docx.bullets(Arr.map(sub.items, toSimpleListItem))
        const toSimpleListItem = (itemBlocks: ReadonlyArray<IrBlock>): Docx.ListItem => {
          const hasHead = isInlineableFirst(itemBlocks[0]!)
          const content: Docx.Content = hasHead ? inlineContentOf(itemBlocks[0]!) : []
          const nested = Arr.flatMap(
            hasHead ? Arr.drop(itemBlocks, 1) : itemBlocks,
            (b): ReadonlyArray<Docx.List> => b._tag === "List" ? [toNestedList(b)] : []
          )
          return nested.length > 0 ? { content, items: nested } : content
        }
        const out: Array<DocxBlock> = []
        let pending: Array<Docx.ListItem> = []
        const initialStart =
          block.ordered && block.start !== undefined && Number.isInteger(block.start) && block.start >= 0 &&
            block.start <= maxListStart
            ? block.start
            : 1
        let nextStart = initialStart
        let chunkStart = initialStart
        const levelOpt = listLevel === 0 ? {} : { level: listLevel }
        const flushPending = (): void => {
          if (pending.length === 0) return
          out.push(
            block.ordered
              ? Docx.numbered(pending, {
                ...(chunkStart === 1 ? {} : { start: chunkStart }),
                ...levelOpt
              })
              : Docx.bullets(pending, listLevel === 0 ? undefined : levelOpt)
          )
          pending = []
          chunkStart = nextStart
        }
        const bumpStart = (): void => {
          if (nextStart < maxListStart) nextStart++
        }
        for (const itemBlocks of block.items) {
          if (itemBlocks.length === 0) continue
          if (isSimpleEntry(itemBlocks)) {
            pending.push(toSimpleListItem(itemBlocks))
            bumpStart()
            continue
          }
          let idx = 0
          const hasHead = isInlineableFirst(itemBlocks[0]!)
          const content: Docx.Content = hasHead ? inlineContentOf(itemBlocks[0]!) : []
          if (hasHead) idx = 1
          const nested: Array<Docx.List> = []
          while (idx < itemBlocks.length) {
            const cur = itemBlocks[idx]!
            if (cur._tag === "List" && Arr.every(cur.items, isSimpleEntry)) {
              nested.push(toNestedList(cur))
              idx++
            } else {
              break
            }
          }
          pending.push(nested.length > 0 ? { content, items: nested } : content)
          bumpStart()
          flushPending()
          const childLevel = Math.min(8, listLevel + 1)
          for (; idx < itemBlocks.length; idx++) {
            for (const extra of renderDocxBlocks([itemBlocks[idx]!], state, pageWidth, childLevel)) out.push(extra)
          }
        }
        flushPending()
        return out
      }
      case "Table": {
        const cols = Math.max(1, block.headers.length)
        const columnWidth = Math.max(1, Math.floor(pageWidth / cols))
        const widths = Arr.makeBy(cols, () => columnWidth)
        const toCell = (blocks: ReadonlyArray<IrBlock>, colSpan: number): Docx.CellContent => {
          const line = cellLine(blocks)
          return line !== undefined
            ? toDocxInlines(line)
            // Headings keep their style, but none in a cell is the title
            : renderDocxBlocks(blocks, { usedTitle: true }, Math.max(1, columnWidth * colSpan - 12))
        }
        return [
          Docx.table(
            Arr.map(
              spanCells({ rows: [block.headers, ...block.rows], merged: block.merged }, []),
              (row) =>
                Arr.map(row, ({ colSpan, rowSpan, value }) => Docx.cell(toCell(value, colSpan), { colSpan, rowSpan }))
            ),
            {
              header: true,
              headerFill: "0F172A",
              headerColor: "FFFFFF",
              stripeFill: "F8FAFC",
              widths,
              border: { color: "CBD5E1", width: 0.5 },
              padding: { top: 4, bottom: 4, left: 6, right: 6 },
              cell: { style: "Table Text" }
            }
          )
        ]
      }
      case "Rule":
        return [Docx.paragraph("", { bottomBorder: { color: "CBD5E1", width: 0.75, space: 6 }, spaceAfter: 8 })]
    }
  })

const hasStyle = (doc: Docx.Document, type: "paragraph" | "character", name: string): boolean => {
  const lower = Str.toLowerCase(name)
  for (const info of readStyleMap(doc).values()) {
    if (info.type === type && Str.toLowerCase(info.name) === lower) return true
  }
  return false
}

/** Appends converted blocks onto an existing Word document/template, preserving its existing styles. */
export const appendDocx = (doc: Docx.Document, ir: IrDocument): Docx.Document => {
  let target = doc
  if (!hasStyle(target, "paragraph", "Callout")) {
    target = Docx.setStyle(target, "Callout", {
      basedOn: "Normal",
      italic: true,
      color: "334155",
      fill: "F8FAFC",
      indent: { left: 10, right: 10 },
      leftBorder: { color: "0F766E", width: 2.5, space: 8 },
      spaceBefore: 5,
      spaceAfter: 8
    })
  }
  if (!hasStyle(target, "paragraph", "Code Block")) {
    target = Docx.setStyle(target, "Code Block", {
      basedOn: "Normal",
      font: "Courier New",
      size: 9,
      color: "0F172A",
      fill: "F8FAFC",
      indent: { left: 10, right: 10 },
      leftBorder: { color: "0F766E", width: 2, space: 8 },
      spaceBefore: 4,
      spaceAfter: 8,
      lineHeight: 1.35
    })
  }
  if (!hasStyle(target, "paragraph", "Table Text")) {
    target = Docx.setStyle(target, "Table Text", { basedOn: "Normal", size: 9.5, spaceBefore: 3, spaceAfter: 3 })
  }
  if (!hasStyle(target, "character", "Code")) {
    target = Docx.setStyle(target, "Code", { type: "character", font: "Courier New", size: 9.2, color: "0F766E" })
  }
  return Docx.append(target, renderDocxBlocks(ir.blocks, { usedTitle: false }))
}

export const writeDocx = (ir: IrDocument): Docx.Document =>
  Docx.empty.pipe(
    Docx.setStyle("Normal", { font: "Arial", size: 10, color: "1E293B", spaceAfter: 7, lineHeight: 1.3 }),
    Docx.setStyle("Title", { basedOn: "Normal", size: 22, bold: true, color: "0F172A", spaceAfter: 6 }),
    Docx.setStyle("heading 1", {
      basedOn: "Normal",
      next: "Normal",
      size: 14,
      bold: true,
      color: "0F172A",
      spaceBefore: 14,
      spaceAfter: 5,
      keepWithNext: true,
      outlineLevel: 0
    }),
    Docx.setStyle("heading 2", {
      basedOn: "Normal",
      next: "Normal",
      size: 12,
      bold: true,
      color: "0F172A",
      spaceBefore: 11,
      spaceAfter: 4,
      keepWithNext: true,
      outlineLevel: 1
    }),
    (doc) =>
      ir.metadata === undefined
        ? doc
        : Docx.setMetadata(doc, {
          ...(ir.metadata.title === undefined ? {} : { title: ir.metadata.title }),
          ...(ir.metadata.author === undefined ? {} : { author: ir.metadata.author }),
          ...(ir.metadata.subject === undefined ? {} : { subject: ir.metadata.subject }),
          ...(ir.metadata.description === undefined ? {} : { description: ir.metadata.description })
        }),
    (doc) => appendDocx(doc, ir)
  )
