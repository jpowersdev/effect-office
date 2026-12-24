import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Opc from "../Opc.ts"
import * as Pptx from "../Pptx.ts"
import {
  displayMath,
  type IrBlock,
  type IrDocument,
  type IrInline,
  isMonospaceFont,
  lineCell,
  makeDocument,
  normalizeInlines,
  paragraphBlocks,
  trimInlines
} from "./document.ts"
import { resolveAlternates } from "./docxText.ts"
import { ommlToTex } from "./omml.ts"
import type { MergedArea } from "./spans.ts"
import { child, childrenNamed, descend, descendants, elements, ownText } from "./xml.ts"

/** `fields` says whether to read slide numbers and dates, which are left out where they only decorate the slide. */
const readParagraphInlines = (p: Xml.Element, fields = true): ReadonlyArray<IrInline> => {
  const out: Array<IrInline> = []
  for (const node of elements(p)) {
    if (node.name === "a:br") {
      out.push({ _tag: "HardBreak" })
      continue
    }
    if (node.name !== "a:r" && !(fields && node.name === "a:fld")) {
      for (const math of descendants(node, "m:oMath")) {
        const tex = ommlToTex(math)
        if (tex.length > 0) {
          out.push(descendants(node, "m:oMathPara").length > 0 ? displayMath(tex) : { _tag: "Math", tex })
        }
      }
      continue
    }
    const text = ownText(child(node, "a:t"))
    if (text.length === 0) continue
    const rPr = child(node, "a:rPr")
    const font = child(rPr, "a:latin")?.attributes.typeface
    if (isMonospaceFont(font)) {
      out.push({ _tag: "Code", code: text })
      continue
    }
    let part: IrInline = { _tag: "Text", text }
    if (rPr?.attributes.strike === "sngStrike" || rPr?.attributes.strike === "dblStrike") {
      part = { _tag: "Strike", children: [part] }
    }
    if (rPr?.attributes.i === "1") part = { _tag: "Emphasis", children: [part] }
    if (rPr?.attributes.b === "1") part = { _tag: "Strong", children: [part] }
    out.push(part)
  }
  return trimInlines(normalizeInlines(out))
}

const isOn = (value: string | undefined): boolean => value === "1" || value === "true"

const readSpan = (raw: string | undefined): number => {
  const span = Option.getOrElse(Num.parse(raw ?? "1"), () => 1)
  return Number.isFinite(span) ? Math.max(1, Math.trunc(span)) : 1
}

const extractTableBlock = (tbl: Xml.Element): ReadonlyArray<IrBlock> => {
  const merged: Array<MergedArea> = []
  const rows = Arr.map(childrenNamed(tbl, "a:tr"), (tr, row) =>
    Arr.map(childrenNamed(tr, "a:tc"), (tc, column) => {
      // PowerPoint does not show the content of a cell that another covers
      if (isOn(tc.attributes.hMerge) || isOn(tc.attributes.vMerge)) return []
      const area = { row, column, rowSpan: readSpan(tc.attributes.rowSpan), colSpan: readSpan(tc.attributes.gridSpan) }
      if (area.rowSpan > 1 || area.colSpan > 1) merged.push(area)
      return Arr.flatMap(descendants(tc, "a:p"), (p) => lineCell(readParagraphInlines(p)))
    }))
  const first = rows[0]
  if (first === undefined || first.length === 0) return []
  return [{
    _tag: "Table",
    headers: first,
    align: Arr.makeBy(first.length, () => undefined),
    rows: Arr.drop(rows, 1),
    ...(merged.length === 0 ? {} : { merged })
  }]
}

const placeholderType = (shape: Xml.Element): string | undefined =>
  descend(shape, "p:nvSpPr", "p:nvPr", "p:ph")?.attributes.type

const hasPlaceholder = (shape: Xml.Element): boolean => descend(shape, "p:nvSpPr", "p:nvPr", "p:ph") !== undefined

export const readPptx = (presentation: Pptx.Presentation): IrDocument => {
  const slides = Pptx.nodes(presentation)
  const blocks: Array<IrBlock> = []
  let titleText: string | undefined

  for (let i = 0; i < slides.length; i++) {
    const slide = slides[i]!
    const xml = Opc.getXml(presentation.package, slide.path)
    if (xml === undefined) continue
    const tree = descend(xml, "p:cSld", "p:spTree")
    if (tree === undefined) continue
    // PowerPoint writes a shape with an equation in two versions
    const spTree = resolveAlternates(tree)

    const slideBlocks: Array<IrBlock> = []
    for (const elem of elements(spTree)) {
      if (elem.name === "p:graphicFrame") {
        for (const tbl of descendants(elem, "a:tbl")) {
          for (const block of extractTableBlock(tbl)) slideBlocks.push(block)
        }
        continue
      }
      if (elem.name !== "p:sp") continue

      const ph = placeholderType(elem)
      const isTitle = ph === "title" || ph === "ctrTitle"
      const isBody = hasPlaceholder(elem) && (ph === undefined || ph === "body" || ph === "subTitle" || ph === "obj")
      const paragraphs = Arr.filter(
        Arr.map(descendants(elem, "a:p"), (p) => readParagraphInlines(p, ph !== "sldNum" && ph !== "dt")),
        (inlines) => inlines.length > 0
      )
      if (paragraphs.length === 0) continue

      if (isTitle) {
        const level: 1 | 2 = i === 0 ? 1 : 2
        if (i === 0 && titleText === undefined) titleText = slide.title
        slideBlocks.push({ _tag: "Heading", level, children: paragraphs[0]! })
        for (const extra of Arr.drop(paragraphs, 1)) {
          slideBlocks.push({ _tag: "Paragraph", children: extra })
        }
      } else if (isBody && paragraphs.length > 1) {
        slideBlocks.push({
          _tag: "List",
          ordered: false,
          items: Arr.map(paragraphs, (children): ReadonlyArray<IrBlock> => [{ _tag: "Paragraph", children }])
        })
      } else {
        for (const children of paragraphs) {
          for (const block of paragraphBlocks(children)) slideBlocks.push(block)
        }
      }
    }

    const notesPath = Opc.related(presentation.package, slide.path, "notesSlide")[0]
    const notesXml = notesPath === undefined ? undefined : Opc.getXml(presentation.package, notesPath)
    if (notesXml !== undefined) {
      const notesSpTree = descend(notesXml, "p:cSld", "p:spTree")
      const notesBody = notesSpTree === undefined
        ? undefined
        : Arr.filter(childrenNamed(notesSpTree, "p:sp"), (sp) => placeholderType(sp) === "body")[0]
      const noteParagraphs = Arr.filter(
        Arr.map(descendants(notesBody ?? notesXml, "a:p"), (p) => readParagraphInlines(p, false)),
        (inlines) => inlines.length > 0
      )
      if (noteParagraphs.length > 0) {
        slideBlocks.push({
          _tag: "Blockquote",
          blocks: Arr.map(noteParagraphs, (children): IrBlock => ({ _tag: "Paragraph", children }))
        })
      }
    }

    if (slideBlocks.length > 0) {
      if (blocks.length > 0) blocks.push({ _tag: "Rule" })
      for (const b of slideBlocks) blocks.push(b)
    }
  }

  const coreMeta = Pptx.metadata(presentation)
  const title = coreMeta.title ?? titleText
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
