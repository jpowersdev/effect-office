import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import { mathText } from "./math.ts"
import { ommlToTex } from "./omml.ts"
import { child, childrenNamed, descendants, elements, ownText } from "./xml.ts"

// What a Word document shows: which elements hold content, which only wrap it, and which hold
// text that is no longer there. Everything that reads a document uses this module, so that
// plain text and conversions agree.

/** Elements that only group content: content controls, tracked insertions, smart tags and simple fields. */
const wrappers = new Set([
  "w:sdt",
  "w:sdtContent",
  "w:customXml",
  "w:smartTag",
  "w:ins",
  "w:moveTo",
  "w:fldSimple",
  "w:dir",
  "w:bdo"
])

/** Whether an element only wraps content that shows, so that a reader should look inside it. */
export const isWrapper = (element: Xml.Element): boolean => wrappers.has(element.name)

const hasPicture = (elements: ReadonlyArray<Xml.Element>): boolean =>
  Arr.some(elements, (node) => descendants(node, "a:blip").length > 0 || descendants(node, "v:imagedata").length > 0)

/**
 * The contents of the version of an `mc:AlternateContent` that shows. Word writes a drawing once for
 * itself and again for older readers, so reading both would repeat it.
 */
const shownVersion = (alternate: Xml.Element): ReadonlyArray<Xml.Element> => {
  const choice = child(alternate, "mc:Choice")
  const fallback = child(alternate, "mc:Fallback")
  const chosen = choice === undefined ? [] : elements(choice)
  if (fallback === undefined) return chosen
  const old = elements(fallback)
  if (choice === undefined) return old
  // Ink and the like, which only the version for older readers has as a picture
  const isReadable = hasPicture(chosen) || Arr.some(
    chosen,
    (node) => Arr.some(["w:t", "a:t", "m:t"], (text) => descendants(node, text).length > 0)
  )
  return !isReadable && hasPicture(old) ? old : chosen
}

/** Replaces each `mc:AlternateContent` with the contents of the version that shows. */
export const resolveAlternates = (element: Xml.Element): Xml.Element => {
  let changed = false
  const children: Array<Xml.Element | string> = []
  for (const node of element.children) {
    if (typeof node === "string") {
      children.push(node)
    } else if (node.name === "mc:AlternateContent") {
      changed = true
      for (const shown of shownVersion(node)) children.push(resolveAlternates(shown))
    } else {
      const next = resolveAlternates(node)
      if (next !== node) changed = true
      children.push(next)
    }
  }
  return changed ? { ...element, children } : element
}

/** The paragraphs and tables of a body, cell, note or text box, looking inside what wraps them. */
export const blockElements = (container: Xml.Element): ReadonlyArray<Xml.Element> =>
  Arr.flatMap(elements(container), (node) =>
    node.name === "w:p" || node.name === "w:tbl"
      ? [node]
      : node.name === "mc:AlternateContent"
      ? Arr.flatMap(shownVersion(node), (shown) => blockElements({ name: "", attributes: {}, children: [shown] }))
      : isWrapper(node)
      ? blockElements(node)
      : [])

/** The text boxes anchored in an element, without those inside another text box. */
export const textBoxes = (element: Xml.Element): ReadonlyArray<Xml.Element> =>
  Arr.flatMap(
    element.name === "mc:AlternateContent" ? shownVersion(element) : elements(element),
    (node) => node.name === "w:txbxContent" ? [node] : textBoxes(node)
  )

/** The rows of a table, without those of tables inside it. */
export const tableRowElements = (table: Xml.Element): ReadonlyArray<Xml.Element> =>
  Arr.flatMap(elements(table), (node) =>
    node.name === "w:tr"
      ? [node]
      : node.name === "w:tbl" || node.name === "w:tc" || node.name === "w:del"
      ? []
      : tableRowElements(node))

/** The cells of a table row, without those of tables inside it. */
export const rowCellElements = (row: Xml.Element): ReadonlyArray<Xml.Element> =>
  Arr.flatMap(elements(row), (node) =>
    node.name === "w:tc"
      ? [node]
      : node.name === "w:tbl" || node.name === "w:tr" || node.name === "w:del"
      ? []
      : rowCellElements(node))

// -- Characters that are elements -------------------------------------------

const alphabet = (start: number, characters: string): ReadonlyArray<readonly [number, string]> =>
  Arr.map(Arr.fromIterable(characters), (character, index) => [start + index, character] as const)

const symbolFonts: ReadonlyMap<string, ReadonlyMap<number, string>> = new Map([
  [
    "symbol",
    new Map([
      [0x22, "∀"],
      [0x24, "∃"],
      [0x27, "∋"],
      [0x2a, "∗"],
      [0x2d, "−"],
      [0x40, "≅"],
      ...alphabet(0x41, "ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ"),
      [0x5c, "∴"],
      [0x5e, "⊥"],
      ...alphabet(0x61, "αβχδεφγηιϕκλμνοπθρστυϖωξψζ"),
      [0x7e, "∼"],
      ...alphabet(0xa1, "ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…"),
      ...alphabet(0xc0, "ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓"),
      [0xe5, "∑"],
      [0xf2, "∫"]
    ])
  ],
  [
    "wingdings",
    new Map([
      [0x22, "✂"],
      [0x28, "☎"],
      [0x2a, "✉"],
      [0x46, "☞"],
      [0x4c, "☹"],
      [0x6c, "●"],
      [0x6e, "■"],
      [0x6f, "□"],
      [0x75, "◆"],
      [0x76, "❖"],
      [0x9f, "•"],
      [0xa7, "▪"],
      [0xa8, "◻"],
      [0xd8, "➢"],
      [0xdf, "←"],
      [0xe0, "→"],
      [0xe1, "↑"],
      [0xe2, "↓"],
      [0xfb, "✗"],
      [0xfc, "✓"],
      [0xfd, "☒"],
      [0xfe, "☑"]
    ])
  ],
  ["wingdings 2", new Map([[0x4f, "✗"], [0x50, "✓"], [0x52, "☑"], [0x53, "☒"], [0x54, "☒"], [0xa3, "☐"]])]
])

/** The character a `w:sym` shows, or U+FFFD for one of a symbol font that has no known equivalent. */
const symbolText = (symbol: Xml.Element): string => {
  const code = Option.getOrUndefined(Num.parse(`0x${symbol.attributes["w:char"] ?? ""}`))
  if (code === undefined) return ""
  const isPrivate = Num.between(code, { minimum: 0xf000, maximum: 0xf0ff })
  const position = isPrivate ? code - 0xf000 : code
  const known = symbolFonts.get(Str.toLowerCase(symbol.attributes["w:font"] ?? ""))?.get(position)
  if (known !== undefined) return known
  if (isPrivate) return "\ufffd"
  return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : ""
}

const isOn = (element: Xml.Element | undefined): boolean => {
  if (element === undefined) return false
  const value = element.attributes["w:val"]
  return value === undefined || value === "1" || value === "true" || value === "on"
}

/**
 * The text that one element of a run shows, or `undefined` for an element that is not text. A line
 * break is `"\n"` and a tab is `"\t"`.
 */
export const runElementText = (element: Xml.Element): string | undefined => {
  switch (element.name) {
    case "w:t":
      return ownText(element)
    case "w:tab":
    case "w:ptab":
      return "\t"
    case "w:br":
    case "w:cr":
      return "\n"
    case "w:noBreakHyphen":
      return "\u2011"
    case "w:softHyphen":
      return "\u00ad"
    case "w:sym":
      return symbolText(element)
    case "w:fldChar": {
      const box = child(child(element, "w:ffData"), "w:checkBox")
      return box === undefined ? undefined : isOn(child(box, "w:checked") ?? child(box, "w:default")) ? "☒" : "☐"
    }
    default:
      return undefined
  }
}

// -- Plain text -------------------------------------------------------------

const hidden = new Set([
  "w:del",
  "w:moveFrom",
  "w:delText",
  "w:pPr",
  "w:rPr",
  "w:tblPr",
  "w:tcPr",
  "w:sdtPr",
  "w:txbxContent"
])

const joinLines = (lines: ReadonlyArray<string>): string => Arr.join(Arr.filter(lines, Str.isNonEmpty), "\n")

const inlineText = (element: Xml.Element): string => {
  if (hidden.has(element.name)) return ""
  if (element.name === "mc:AlternateContent") return Arr.join(Arr.map(shownVersion(element), inlineText), "")
  if (element.name === "m:oMath") return mathText(ommlToTex(element))
  if (element.name === "m:oMathPara") return Arr.join(Arr.map(descendants(element, "m:oMath"), inlineText), "\n")
  return runElementText(element) ?? Arr.join(Arr.map(elements(element), inlineText), "")
}

/** The text of each paragraph and table in a body, cell, note or text box. */
const blockTexts = (container: Xml.Element): ReadonlyArray<string> => Arr.map(blockElements(container), textOf)

/**
 * The text that an element shows. Paragraphs are on lines of their own, with the text of the text
 * boxes anchored in a paragraph after it, and a table has tabs between cells.
 */
export const textOf = (element: Xml.Element): string => {
  switch (element.name) {
    case "w:p":
      return joinLines([inlineText(element), ...Arr.flatMap(textBoxes(element), blockTexts)])
    case "w:tbl":
      return Arr.join(Arr.map(tableRowElements(element), textOf), "\n")
    case "w:tr":
      return Arr.join(Arr.map(rowCellElements(element), textOf), "\t")
    default: {
      const blocks = hidden.has(element.name) ? [] : blockTexts(element)
      return blocks.length === 0 ? inlineText(element) : joinLines(blocks)
    }
  }
}

// -- Fields -----------------------------------------------------------------

/** The address of a `HYPERLINK` field instruction, or `undefined` for another field. */
export const hyperlinkInstruction = (instruction: string): string | undefined => {
  if (!/^\s*HYPERLINK\s/i.test(instruction)) return undefined
  const anchor = /\\l\s+"([^"]*)"/i.exec(instruction)?.[1]
  const address = /^\s*HYPERLINK\s+(?:"([^"]*)"|([^\s"\\]+))/i.exec(instruction)
  const url = `${address?.[1] ?? address?.[2] ?? ""}${anchor === undefined ? "" : `#${anchor}`}`
  return url.length === 0 ? undefined : url
}

/** The notes of a footnotes or endnotes part by id, without the lines Word draws above them. */
export const noteElements = (part: Xml.Element, name: "w:footnote" | "w:endnote"): ReadonlyMap<string, Xml.Element> =>
  new Map(
    Arr.flatMap(childrenNamed(part, name), (note) => {
      const id = note.attributes["w:id"]
      const type = note.attributes["w:type"]
      return id === undefined || (type !== undefined && type !== "normal") ? [] : [[id, note] as const]
    })
  )
