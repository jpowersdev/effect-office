/**
 * What a slide's text inherits: the paragraph and text body formatting of each list
 * level, resolved through the presentation's default text style, the master's text
 * styles, and the master and layout placeholders, as PowerPoint applies them.
 */
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Option from "effect/Option"
import * as Rec from "effect/Record"
import * as Opc from "../Opc.ts"
import { child, descend, elements } from "./xml.ts"

/** Line or paragraph spacing: a multiple of single spacing, or points. */
export type Spacing = { readonly _tag: "Percent"; readonly value: number } | {
  readonly _tag: "Points"
  readonly value: number
}

/** The formatting of one list level. Lengths are in EMUs, sizes in points. */
export interface LevelStyle {
  readonly marginLeft?: number | undefined
  readonly indent?: number | undefined
  readonly align?: string | undefined
  readonly bullet?: "none" | "char" | "number" | "picture" | undefined
  readonly bulletChar?: string | undefined
  readonly bulletFont?: string | undefined
  /** The bullet's size as a multiple of the text's. */
  readonly bulletScale?: number | undefined
  readonly bulletPoints?: number | undefined
  readonly size?: number | undefined
  readonly typeface?: string | undefined
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
  readonly characterSpacing?: number | undefined
  readonly lineSpacing?: Spacing | undefined
  readonly spaceBefore?: Spacing | undefined
  readonly spaceAfter?: Spacing | undefined
}

/** How a text body fits its shape. Insets are in EMUs. */
export interface BodyStyle {
  readonly insetLeft?: number | undefined
  readonly insetTop?: number | undefined
  readonly insetRight?: number | undefined
  readonly insetBottom?: number | undefined
  readonly wrap?: boolean | undefined
  readonly anchor?: string | undefined
  readonly autofit?: "none" | "shrink" | "resize" | undefined
}

/** Everything a text body inherits. `levels` always has nine entries. */
export interface TextContext {
  readonly levels: ReadonlyArray<LevelStyle>
  readonly body: BodyStyle
  readonly majorFont: string | undefined
  readonly minorFont: string | undefined
}

const numberOr = (value: string | undefined): number | undefined => {
  if (value === undefined) return undefined
  const n = Number(value)
  return Number.isFinite(n) ? n : undefined
}

const flag = (value: string | undefined): boolean | undefined =>
  value === undefined ? undefined : value === "1" || value === "true"

const spacing = (element: Xml.Element | undefined): Spacing | undefined => {
  const percent = numberOr(child(element, "a:spcPct")?.attributes.val)
  if (percent !== undefined) return { _tag: "Percent", value: percent / 100_000 }
  const points = numberOr(child(element, "a:spcPts")?.attributes.val)
  return points === undefined ? undefined : { _tag: "Points", value: points / 100 }
}

const definedOnly = <A extends object>(value: A): A =>
  Rec.filter(value as Record<string, unknown>, (field) => field !== undefined) as A

/** Reads one `a:lvlNpPr` (or `a:pPr`). */
export const levelStyleOf = (pPr: Xml.Element | undefined): LevelStyle => {
  if (pPr === undefined) return {}
  const kids = elements(pPr)
  const named = (name: string) => Option.getOrUndefined(Arr.findFirst(kids, (k) => k.name === name))
  const bullet = named("a:buNone") !== undefined
    ? "none"
    : named("a:buChar") !== undefined
    ? "char"
    : named("a:buAutoNum") !== undefined
    ? "number"
    : named("a:buBlip") !== undefined
    ? "picture"
    : undefined
  const defRPr = named("a:defRPr")
  const size = numberOr(defRPr?.attributes.sz)
  const spc = numberOr(defRPr?.attributes.spc)
  const bulletPercent = numberOr(named("a:buSzPct")?.attributes.val)
  const bulletPoints = numberOr(named("a:buSzPts")?.attributes.val)
  return definedOnly({
    marginLeft: numberOr(pPr.attributes.marL),
    indent: numberOr(pPr.attributes.indent),
    align: pPr.attributes.algn,
    bullet,
    bulletChar: named("a:buChar")?.attributes.char,
    bulletFont: named("a:buFont")?.attributes.typeface,
    bulletScale: bulletPercent === undefined ? undefined : bulletPercent / 100_000,
    bulletPoints: bulletPoints === undefined ? undefined : bulletPoints / 100,
    size: size === undefined ? undefined : size / 100,
    typeface: child(defRPr, "a:latin")?.attributes.typeface,
    bold: flag(defRPr?.attributes.b),
    italic: flag(defRPr?.attributes.i),
    characterSpacing: spc === undefined ? undefined : spc / 100,
    lineSpacing: spacing(named("a:lnSpc")),
    spaceBefore: spacing(named("a:spcBef")),
    spaceAfter: spacing(named("a:spcAft"))
  })
}

/** Reads the nine levels of a list style (`a:lstStyle`, `p:bodyStyle`, `p:defaultTextStyle`). */
const levelsOf = (list: Xml.Element | undefined): ReadonlyArray<LevelStyle> =>
  Arr.makeBy(9, (level) => levelStyleOf(child(list, `a:lvl${level + 1}pPr`)))

const mergeLevel = (base: LevelStyle, over: LevelStyle): LevelStyle => {
  const merged: LevelStyle = { ...base, ...over }
  // A bullet of another kind drops the inherited bullet's character
  return over.bullet !== undefined && over.bullet !== "char" && over.bulletChar === undefined
    ? { ...merged, bulletChar: undefined }
    : merged
}

const mergeLevels = (
  base: ReadonlyArray<LevelStyle>,
  over: ReadonlyArray<LevelStyle>
): ReadonlyArray<LevelStyle> => Arr.map(base, (level, i) => mergeLevel(level, over[i] ?? {}))

/** Reads a text body's `a:bodyPr`. */
export const bodyStyleOf = (bodyPr: Xml.Element | undefined): BodyStyle => {
  if (bodyPr === undefined) return {}
  const autofit = child(bodyPr, "a:normAutofit") !== undefined
    ? "shrink"
    : child(bodyPr, "a:spAutoFit") !== undefined
    ? "resize"
    : child(bodyPr, "a:noAutofit") !== undefined
    ? "none"
    : undefined
  return definedOnly({
    insetLeft: numberOr(bodyPr.attributes.lIns),
    insetTop: numberOr(bodyPr.attributes.tIns),
    insetRight: numberOr(bodyPr.attributes.rIns),
    insetBottom: numberOr(bodyPr.attributes.bIns),
    wrap: bodyPr.attributes.wrap === undefined ? undefined : bodyPr.attributes.wrap !== "none",
    anchor: bodyPr.attributes.anchor,
    autofit
  })
}

const titleTypes: ReadonlyArray<string> = ["title", "ctrTitle"]
const chromeTypes: ReadonlyArray<string> = ["dt", "ftr", "sldNum", "hdr"]

/** The placeholder element (`p:ph`) of a shape, if it has one. */
const placeholderOf = (shape: Xml.Element): Xml.Element | undefined => {
  const nv = Option.getOrUndefined(
    Arr.findFirst(
      elements(shape),
      (k) => k.name === "p:nvSpPr" || k.name === "p:nvPicPr" || k.name === "p:nvGraphicFramePr"
    )
  )
  return descend(nv, "p:nvPr", "p:ph")
}

/** The master placeholder a layout placeholder of a type inherits from. */
const masterPlaceholder = (master: Xml.Element | undefined, type: string): Xml.Element | undefined => {
  const tree = descend(master, "p:cSld", "p:spTree")
  if (tree === undefined) return undefined
  const wanted = titleTypes.includes(type) ? titleTypes : chromeTypes.includes(type) ? [type] : ["body"]
  return Option.getOrUndefined(Arr.findFirst(elements(tree), (shape) => {
    const ph = placeholderOf(shape)
    return ph !== undefined && wanted.includes(ph.attributes.type ?? "obj")
  }))
}

const themeFonts = (pkg: Opc.Package, masterPath: string): readonly [string | undefined, string | undefined] => {
  const themePath = Opc.related(pkg, masterPath, "theme")[0]
  const scheme = descend(
    themePath === undefined ? undefined : Opc.getXml(pkg, themePath),
    "a:themeElements",
    "a:fontScheme"
  )
  return [
    descend(scheme, "a:majorFont", "a:latin")?.attributes.typeface,
    descend(scheme, "a:minorFont", "a:latin")?.attributes.typeface
  ]
}

const defaultLevels = (pkg: Opc.Package, main: string): ReadonlyArray<LevelStyle> =>
  levelsOf(child(Opc.getXml(pkg, main), "p:defaultTextStyle"))

/**
 * What a placeholder's text inherits, given the layout placeholder it fills.
 */
export const placeholderContext = (
  pkg: Opc.Package,
  main: string,
  masterPath: string,
  layoutShape: Xml.Element
): TextContext => {
  const master = Opc.getXml(pkg, masterPath)
  const type = placeholderOf(layoutShape)?.attributes.type ?? "obj"
  const styles = descend(master, "p:txStyles")
  const masterStyle = titleTypes.includes(type)
    ? child(styles, "p:titleStyle")
    : chromeTypes.includes(type)
    ? child(styles, "p:otherStyle")
    : child(styles, "p:bodyStyle")
  const masterShape = masterPlaceholder(master, type)
  const [majorFont, minorFont] = themeFonts(pkg, masterPath)
  const levels = Arr.reduce(
    [
      levelsOf(masterStyle),
      levelsOf(descend(masterShape, "p:txBody", "a:lstStyle")),
      levelsOf(descend(layoutShape, "p:txBody", "a:lstStyle"))
    ],
    defaultLevels(pkg, main),
    mergeLevels
  )
  const body = {
    ...bodyStyleOf(descend(masterShape, "p:txBody", "a:bodyPr")),
    ...bodyStyleOf(descend(layoutShape, "p:txBody", "a:bodyPr"))
  }
  return { levels, body, majorFont, minorFont }
}

/** What the text of a slide's placeholder inherits, with the formatting its own shape adds. */
export const shapeContext = (context: TextContext, shape: Xml.Element): TextContext => ({
  ...context,
  levels: mergeLevels(context.levels, levelsOf(descend(shape, "p:txBody", "a:lstStyle"))),
  body: { ...context.body, ...bodyStyleOf(descend(shape, "p:txBody", "a:bodyPr")) }
})

/** A context whose levels take the formatting of `a:pPr` elements on top of their own. */
export const withLevels = (context: TextContext, over: ReadonlyMap<number, Xml.Element>): TextContext => ({
  ...context,
  levels: Arr.map(context.levels, (level, i) => mergeLevel(level, levelStyleOf(over.get(i))))
})

/** What a text box's text inherits: only the presentation's default text style. */
export const textBoxContext = (pkg: Opc.Package, main: string, masterPath: string): TextContext => {
  const [majorFont, minorFont] = themeFonts(pkg, masterPath)
  return { levels: defaultLevels(pkg, main), body: {}, majorFont, minorFont }
}

/** Resolves a theme font reference (`+mj-lt`, `+mn-lt`) to the typeface it names. */
export const resolveTypeface = (context: TextContext, typeface: string | undefined): string | undefined =>
  typeface === "+mj-lt"
    ? context.majorFont
    : typeface === "+mn-lt" || typeface === undefined
    ? context.minorFont
    : typeface
