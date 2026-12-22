/**
 * Writes DrawingML paragraphs and runs: list levels, bullets and numbering, indents,
 * spacing, and run formatting, on top of what the text body inherits.
 */
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import { pipe } from "effect/Function"
import * as Num from "effect/Number"
import * as Rec from "effect/Record"
import * as Str from "effect/String"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import * as RichText from "../RichText.ts"
import type { LevelStyle, TextContext } from "./pptxStyle.ts"
import { el } from "./xml.ts"

const unsupported = (message: string) => OfficeError.make({ reason: Unsupported.make({ message }) })

/** The numbering styles, as they show the first item, and their DrawingML schemes. */
export const numberingSchemes = {
  "1.": "arabicPeriod",
  "1)": "arabicParenR",
  "(1)": "arabicParenBoth",
  "a.": "alphaLcPeriod",
  "a)": "alphaLcParenR",
  "(a)": "alphaLcParenBoth",
  "A.": "alphaUcPeriod",
  "A)": "alphaUcParenR",
  "(A)": "alphaUcParenBoth",
  "i.": "romanLcPeriod",
  "i)": "romanLcParenR",
  "(i)": "romanLcParenBoth",
  "I.": "romanUcPeriod",
  "I)": "romanUcParenR",
  "(I)": "romanUcParenBoth"
} as const

export type NumberingStyle = keyof typeof numberingSchemes

export interface BulletInput {
  readonly char?: string | undefined
  readonly font?: string | undefined
  readonly numbered?: NumberingStyle | undefined
  readonly start?: number | undefined
  readonly color?: string | undefined
  readonly size?: number | undefined
}

export interface ParagraphInput {
  readonly content: RichText.Content
  readonly level?: number | undefined
  readonly bullet?: boolean | BulletInput | undefined
  readonly align?: "left" | "center" | "right" | "justify" | undefined
  readonly indent?: {
    readonly left?: number | undefined
    readonly hanging?: number | undefined
    readonly firstLine?: number | undefined
  } | undefined
  readonly spaceBefore?: number | undefined
  readonly spaceAfter?: number | undefined
  readonly lineSpacing?: number | undefined
}

export type ParagraphItem = RichText.Content | (ParagraphInput & { readonly _tag: "Paragraph" })

/** Run formatting beyond `RichText.TextStyle`. */
export interface RunInput extends RichText.Text {
  readonly characterSpacing?: number | undefined
  readonly vertAlign?: "superscript" | "subscript" | undefined
}

const isParagraph = (item: ParagraphItem): item is ParagraphInput & { readonly _tag: "Paragraph" } =>
  typeof item === "object" && "_tag" in item && item._tag === "Paragraph"

/** A paragraph item as a paragraph. */
export const toParagraph = (item: ParagraphItem): ParagraphInput => isParagraph(item) ? item : { content: item }

/** The text of a paragraph item, for checking whether it shows anything. */
export const paragraphText = (item: ParagraphItem): string =>
  Arr.join(Arr.map(RichText.toTexts(toParagraph(item).content), (run) => run.text), "")

/** Defaults a text box sets for all of its paragraphs. */
export interface ParagraphDefaults {
  readonly align?: "left" | "center" | "right" | "justify" | undefined
  readonly lineSpacing?: number | undefined
  readonly spaceAfter?: number | undefined
}

const emuPerPoint = 12_700
const bulletHang = 228_600
const numberHang = 342_900
const levelStep = 457_200

const hasBullet = (level: LevelStyle): boolean =>
  level.bullet === "char" || level.bullet === "number" || level.bullet === "picture"

const checkPoints = (name: string, value: number | undefined, minimum: number) => {
  if (value !== undefined && (!Number.isFinite(value) || value < minimum || value > 1584)) {
    throw unsupported(`Paragraph ${name} must be a number of points from ${minimum} to 1584, got ${value}`)
  }
}

const validate = (paragraph: ParagraphInput): number => {
  const level = paragraph.level ?? 0
  if (!Number.isInteger(level) || level < 0 || level > 8) {
    throw unsupported(`Paragraph level must be an integer from 0 to 8, got ${level}`)
  }
  checkPoints("indent", paragraph.indent?.left, 0)
  checkPoints("hanging indent", paragraph.indent?.hanging, 0)
  checkPoints("first line indent", paragraph.indent?.firstLine, 0)
  if (paragraph.indent?.hanging !== undefined && paragraph.indent.firstLine !== undefined) {
    throw unsupported("A paragraph has a hanging indent or a first line indent, not both")
  }
  checkPoints("space before", paragraph.spaceBefore, 0)
  checkPoints("space after", paragraph.spaceAfter, 0)
  if (paragraph.lineSpacing !== undefined && !(paragraph.lineSpacing > 0 && paragraph.lineSpacing <= 96)) {
    throw unsupported(`Paragraph line spacing must be a multiple above 0 and up to 96, got ${paragraph.lineSpacing}`)
  }
  const bullet = paragraph.bullet
  if (typeof bullet === "object") {
    if (bullet.char !== undefined && bullet.numbered !== undefined) {
      throw unsupported("A bullet is a character or a numbering style, not both")
    }
    if (bullet.char !== undefined && Array.from(bullet.char).length !== 1) {
      throw unsupported(`A bullet character must be one character, got "${bullet.char}"`)
    }
    if (bullet.numbered !== undefined && !(bullet.numbered in numberingSchemes)) {
      throw unsupported(`Unknown numbering style "${String(bullet.numbered)}"`)
    }
    if (
      bullet.start !== undefined && !(Number.isInteger(bullet.start) && bullet.start >= 1 && bullet.start <= 32_767)
    ) {
      throw unsupported(`Numbering must start at an integer from 1 to 32767, got ${bullet.start}`)
    }
    if (bullet.start !== undefined && bullet.numbered === undefined) {
      throw unsupported("Only numbered bullets have a start")
    }
    if (bullet.size !== undefined && !Num.between(bullet.size, { minimum: 0.25, maximum: 4 })) {
      throw unsupported(`A bullet's size is a multiple of its text's from 0.25 to 4, got ${bullet.size}`)
    }
  }
  return level
}

const defaultChar = (level: number): string => level % 2 === 0 ? "\u2022" : "\u2013"

const spacingElement = (name: string, points: number) =>
  el(name, {}, [el("a:spcPts", { val: String(Math.round(points * 100)) })])

/** The `a:pPr` of a paragraph, or nothing when it inherits everything. */
const paragraphProperties = (
  paragraph: ParagraphInput,
  level: number,
  inherited: LevelStyle,
  defaults: ParagraphDefaults
): ReadonlyArray<Xml.Element> => {
  const attributes: Record<string, string> = {}
  const bulletChildren: Array<Xml.Element> = []
  if (level > 0) attributes.lvl = String(level)
  const align = paragraph.align ?? defaults.align
  if (align !== undefined) {
    attributes.algn = align === "left" ? "l" : align === "center" ? "ctr" : align === "right" ? "r" : "just"
  }
  const bullet = paragraph.bullet
  const options: BulletInput = typeof bullet === "object" ? bullet : {}
  const numbered = options.numbered !== undefined
  const wantsBullet = bullet === true || typeof bullet === "object"
  // Where the text starts and the first line's offset from it, when this paragraph sets them
  let indent: readonly [number, number] | undefined
  const base = inherited.marginLeft ?? levelStep * level
  if (bullet === false) {
    bulletChildren.push(el("a:buNone"))
    if ((inherited.indent ?? 0) < 0) indent = [Math.max(0, base + (inherited.indent ?? 0)), 0]
  } else if (wantsBullet) {
    const keepsInherited = hasBullet(inherited) && (inherited.bullet === "number") === numbered &&
      options.char === undefined
    if (options.color !== undefined) bulletChildren.push(el("a:buClr", {}, [el("a:srgbClr", { val: options.color })]))
    if (options.size !== undefined) {
      bulletChildren.push(el("a:buSzPct", { val: String(Math.round(options.size * 100_000)) }))
    }
    if (numbered) {
      bulletChildren.push(el("a:buAutoNum", {
        type: numberingSchemes[options.numbered!],
        ...(options.start === undefined || options.start === 1 ? {} : { startAt: String(options.start) })
      }))
    } else if (!keepsInherited) {
      const char = options.char ?? defaultChar(level)
      bulletChildren.push(el("a:buFont", { typeface: options.font ?? "Arial" }), el("a:buChar", { char }))
    } else if (options.font !== undefined) {
      bulletChildren.push(el("a:buFont", { typeface: options.font }), el("a:buChar", { char: inherited.bulletChar! }))
    }
    if ((inherited.indent ?? 0) >= 0 || (numbered && inherited.bullet !== "number")) {
      const hang = numbered ? numberHang : bulletHang
      indent = [base + (inherited.indent ?? 0) + hang, -hang]
    }
  } else if (level > 0 && inherited.marginLeft === undefined) {
    indent = [base, 0]
  }
  const explicit = paragraph.indent
  if (explicit !== undefined) {
    const left = explicit.left === undefined ? indent?.[0] : Math.round(explicit.left * emuPerPoint)
    const first = explicit.hanging !== undefined
      ? -Math.round(explicit.hanging * emuPerPoint)
      : explicit.firstLine !== undefined
      ? Math.round(explicit.firstLine * emuPerPoint)
      : indent?.[1]
    indent = [left ?? inherited.marginLeft ?? 0, first ?? inherited.indent ?? 0]
  }
  if (indent !== undefined) {
    attributes.marL = String(indent[0])
    attributes.indent = String(indent[1])
  }
  const lineSpacing = paragraph.lineSpacing ?? defaults.lineSpacing
  const spaceAfter = paragraph.spaceAfter ?? defaults.spaceAfter
  const children = [
    ...(lineSpacing === undefined
      ? []
      : [el("a:lnSpc", {}, [el("a:spcPct", { val: String(Math.round(lineSpacing * 100_000)) })])]),
    ...(paragraph.spaceBefore === undefined ? [] : [spacingElement("a:spcBef", paragraph.spaceBefore)]),
    ...(spaceAfter === undefined ? [] : [spacingElement("a:spcAft", spaceAfter)]),
    ...bulletChildren
  ]
  return Rec.isEmptyRecord(attributes) && children.length === 0 ? [] : [el("a:pPr", attributes, children)]
}

const checkRun = (run: RunInput) => {
  if (run.characterSpacing !== undefined && !(Math.abs(run.characterSpacing) <= 4000)) {
    throw unsupported(`Character spacing must be from -4000 to 4000 points, got ${run.characterSpacing}`)
  }
  if (run.size !== undefined && !Num.between(run.size, { minimum: 1, maximum: 4000 })) {
    throw unsupported(`Text size must be from 1 to 4000 points, got ${run.size}`)
  }
}

/** The `a:rPr` of a run. */
export const runProperties = (run: RunInput, name = "a:rPr"): Xml.Element => {
  checkRun(run)
  return el(name, {
    lang: "en-US",
    ...(run.size === undefined ? {} : { sz: String(Math.round(run.size * 100)) }),
    ...(run.bold === true ? { b: "1" } : {}),
    ...(run.italic === true ? { i: "1" } : {}),
    ...(run.underline === true ? { u: "sng" } : {}),
    ...(run.strike === true ? { strike: "sngStrike" } : {}),
    ...(run.characterSpacing === undefined ? {} : { spc: String(Math.round(run.characterSpacing * 100)) }),
    ...(run.vertAlign === "superscript"
      ? { baseline: "30000" }
      : run.vertAlign === "subscript"
      ? { baseline: "-25000" }
      : {})
  }, [
    ...(run.color === undefined ? [] : [el("a:solidFill", {}, [el("a:srgbClr", { val: run.color })])]),
    ...(run.highlight === undefined ? [] : [el("a:highlight", {}, [el("a:srgbClr", { val: run.highlight })])]),
    ...(run.font === undefined ? [] : [el("a:latin", { typeface: run.font })])
  ])
}

/** The runs of some content, with line breaks for newlines. */
export const runElements = (content: RichText.Content): ReadonlyArray<Xml.Element> =>
  Arr.flatMap(RichText.toTexts(content), (run) => {
    const properties = runProperties(run)
    return pipe(
      Str.split("\n")(run.text),
      Arr.map((line) => el("a:r", {}, [properties, el("a:t", {}, [line])])),
      Arr.intersperse(el("a:br", {}, [properties]))
    )
  })

/** A paragraph, given what its text body inherits. */
export const paragraphElement = (
  item: ParagraphItem,
  context: TextContext | undefined,
  defaults: ParagraphDefaults = {}
): Xml.Element => {
  const paragraph = toParagraph(item)
  const level = validate(paragraph)
  const inherited = context?.levels[level] ?? {}
  return el("a:p", {}, [
    ...paragraphProperties(paragraph, level, inherited, defaults),
    ...runElements(paragraph.content)
  ])
}
