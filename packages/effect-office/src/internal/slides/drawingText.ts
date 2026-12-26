/**
 * Reads the text of DrawingML shapes, with all that it inherits, for laying out and drawing.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import type { OfficeError } from "../../OfficeError.ts"
import type { Color } from "../colorGlyphs/paint.ts"
import { child, childrenNamed, descend, descendants, elements, ownText } from "../xml.ts"
import { black, colorIn, share } from "./drawingColor.ts"
import {
  type DrawingContext,
  fillIn,
  isOn,
  linkOf,
  points,
  readEffects,
  readLine,
  readPicture
} from "./drawingStyle.ts"
import { type Fill, solid } from "./fill.ts"
import type {
  Bullet,
  Space,
  TabStop,
  TextBody,
  TextDirection,
  TextLook,
  TextParagraph,
  TextPiece,
  UnderlineStyle
} from "./textBody.ts"
import type { TextFont, TextFonts } from "./textFont.ts"
import { readTextWarp } from "./textWarp.ts"

export interface TextContext {
  readonly drawing: DrawingContext
  readonly fonts: TextFonts
  /** The typeface that a name such as `+mn-lt` stands for in the theme. */
  readonly themeFont: (name: string) => string | undefined
  /** What fields show, by their type; what the file has for them when left out. */
  readonly field: (type: string) => string | undefined
  /** Where a link leads outside the file. */
  readonly link: (id: string) => string | undefined
}

/** What a text inherits, the nearest first. */
export interface Inherited {
  /** Lists of formatting by level: `a:lstStyle`, `p:bodyStyle` and the like. */
  readonly lists: ReadonlyArray<Xml.Element | undefined>
  /** The `a:bodyPr` elements. */
  readonly bodies: ReadonlyArray<Xml.Element | undefined>
}

/** Formatting for all levels, as a list like those in files. */
export const forAllLevels = (runProperties: Xml.Element): Xml.Element => ({
  ...runProperties,
  name: "a:lstStyle",
  attributes: {},
  children: Arr.makeBy(9, (level) => ({
    ...runProperties,
    name: `a:lvl${level + 1}pPr`,
    attributes: {},
    children: [{ ...runProperties, name: "a:defRPr" }]
  }))
})

/** The formatting that a reference such as `a:fontRef` gives text: a font of the theme and a color. */
export const fromFontReference = (reference: Xml.Element | undefined): Xml.Element | undefined => {
  if (reference === undefined) return undefined
  const { idx } = reference.attributes
  const typeface = idx === "major" ? "+mj-lt" : idx === "minor" ? "+mn-lt" : undefined
  const colors = elements(reference)
  return forAllLevels({
    ...reference,
    attributes: {},
    children: [
      ...(colors.length === 0 ? [] : [{ ...reference, name: "a:solidFill", attributes: {}, children: colors }]),
      ...(typeface === undefined ? [] : [{ ...reference, name: "a:latin", attributes: { typeface }, children: [] }])
    ]
  })
}

const underlines: Readonly<Record<string, UnderlineStyle>> = {
  sng: "single",
  words: "single",
  dbl: "double",
  heavy: "heavy",
  dotted: "dotted",
  dottedHeavy: "dotted",
  dash: "dashed",
  dashHeavy: "dashed",
  dashLong: "dashed",
  dashLongHeavy: "dashed",
  dotDash: "dashed",
  dotDashHeavy: "dashed",
  dotDotDash: "dashed",
  dotDotDashHeavy: "dashed",
  wavy: "wavy",
  wavyHeavy: "wavy",
  wavyDbl: "wavy"
}

const number = (value: string | undefined): number | undefined => {
  const read = value === undefined ? undefined : Number(value)
  return read !== undefined && Number.isFinite(read) ? read : undefined
}

const roman = (value: number): string => {
  const parts = [
    [1000, "M"],
    [900, "CM"],
    [500, "D"],
    [400, "CD"],
    [100, "C"],
    [90, "XC"],
    [50, "L"],
    [40, "XL"],
    [10, "X"],
    [9, "IX"],
    [5, "V"],
    [4, "IV"],
    [1, "I"]
  ] as const
  let [rest, out] = [Math.min(value, 3999), ""]
  for (const [size, sign] of parts) {
    while (rest >= size) {
      out += sign
      rest -= size
    }
  }
  return out
}

const alphabetic = (value: number): string =>
  Str.repeat(Math.floor((value - 1) / 26) + 1)(String.fromCharCode(65 + (value - 1) % 26))

/** A number as a list shows it, such as `iv.` for the scheme `romanLcPeriod`. */
export const listNumber = (scheme: string, value: number): string => {
  if (Str.startsWith("circleNum")(scheme)) {
    return Num.between({ minimum: 1, maximum: 20 })(value) ? String.fromCodePoint(0x245f + value) : String(value)
  }
  const [, kind = "arabic", letters = "", around = "Period"] =
    /^(alpha|roman|arabic)?(Lc|Uc)?(Period|ParenR|ParenBoth|Plain)?/.exec(scheme) ?? []
  const digits = kind === "alpha" ? alphabetic(value) : kind === "roman" ? roman(value) : String(value)
  const shown = letters === "Lc" ? Str.toLowerCase(digits) : digits
  return around === "ParenR"
    ? `${shown})`
    : around === "ParenBoth"
    ? `(${shown})`
    : around === "Plain"
    ? shown
    : `${shown}.`
}

const directions: Readonly<Record<string, TextDirection>> = {
  vert: "right",
  vert270: "left",
  eaVert: "down",
  mongolianVert: "downFromLeft",
  wordArtVert: "stacked",
  wordArtVertRtl: "stackedFromRight"
}

/** Letters that the East Asian font of a text is for. */
const eastAsian =
  /[\u1100-\u11ff\u2e80-\u9fff\ua960-\ua97f\uac00-\ud7ff\uf900-\ufaff\ufe30-\ufe4f\uff00-\uffef\u{20000}-\u{3ffff}]+/u

const isSymbol = /[\uf000-\uf0ff]/

/** Divides text where it changes between what a pattern has and what it does not. */
const divided = (text: string, pattern: RegExp): ReadonlyArray<readonly [text: string, matches: boolean]> => {
  const out: Array<readonly [string, boolean]> = []
  let rest = text
  while (rest !== "") {
    const found = pattern.exec(rest)
    if (found === null) {
      out.push([rest, false])
      break
    }
    if (found.index > 0) out.push([Str.slice(0, found.index)(rest), false])
    out.push([found[0], true])
    rest = Str.slice(found.index + found[0].length)(rest)
  }
  return out
}

const pages = /^(https?|mailto):/i

/** Where the link of a shape or text leads, if that is a page or an address to write to. */
export const linkFrom = (
  link: Xml.Element | undefined,
  addressOf: (id: string) => string | undefined
): string | undefined => {
  const id = linkOf(link, "id")
  const address = id === undefined || id === "" ? undefined : addressOf(id)
  return address !== undefined && pages.test(address) ? address : undefined
}

/** Reads the text of a shape or a table cell. */
export const readText = (
  body: Xml.Element,
  inherited: Inherited,
  context: TextContext
): Effect.Effect<TextBody, OfficeError> =>
  Effect.gen(function*() {
    const { drawing, fonts, themeFont } = context
    const { canvas, scheme } = drawing
    const bodies = Arr.flatMap(
      [child(body, "a:bodyPr"), ...inherited.bodies],
      (element) => element === undefined ? [] : [element]
    )
    const lists = [child(body, "a:lstStyle"), ...inherited.lists]

    const readRun = (sources: ReadonlyArray<Xml.Element>) => {
      const attribute = (name: string): string | undefined =>
        Arr.flatMap(sources, ({ attributes }) => attributes[name] === undefined ? [] : [attributes[name]])[0]
      const childOf = (name: string): Xml.Element | undefined =>
        Arr.flatMap(sources, (source) => {
          const found = child(source, name)
          return found === undefined ? [] : [found]
        })[0]
      const typeface = (name: string): string | undefined => {
        for (const source of sources) {
          const given = child(source, name)?.attributes.typeface
          const resolved = given === undefined ? undefined : Str.startsWith("+")(given) ? themeFont(given) : given
          if (resolved !== undefined && resolved !== "") return resolved
        }
        return undefined
      }
      const link = childOf("a:hlinkClick")
      const linkId = linkOf(link, "id")
      const keepsColor = link !== undefined &&
        Arr.some(descendants(link, "ahyp:hlinkClr"), ({ attributes }) => attributes.val === "tx")
      const linkColor = link === undefined || keepsColor || linkId === undefined ? undefined : scheme("hlink")
      const fill = linkColor !== undefined ? solid(linkColor) : Arr.reduce(
        sources,
        undefined as Fill | undefined,
        (found, source) => found ?? fillIn(source, drawing)
      ) ?? solid(scheme("tx1") ?? black)
      const size = (number(attribute("sz")) ?? 1800) / 100
      const raise = share(attribute("baseline")) ?? 0
      const kern = number(attribute("kern")) ?? 0
      const underline = attribute("u")
      const strike = attribute("strike")
      const highlight = colorIn(childOf("a:highlight"), scheme)
      const outline = childOf("a:ln")
      const look: TextLook = {
        fill,
        line: outline === undefined ? undefined : readLine([{ element: outline, context: drawing }]),
        highlight: highlight === undefined ? undefined : solid(highlight),
        underline: underlines[underline ?? "none"] ?? (linkColor === undefined ? undefined : "single"),
        underlineFill: fillIn(childOf("a:uFill"), drawing) ??
          readLine([{ element: childOf("a:uLn"), context: drawing }])?.fill,
        strike: strike === "sngStrike" ? "single" : strike === "dblStrike" ? "double" : undefined,
        effects: readEffects(childOf("a:effectLst"), context.drawing),
        link: linkFrom(link, context.link)
      }
      return {
        latin: typeface("a:latin") ?? themeFont("+mn-lt") ?? "Arial",
        eastAsian: typeface("a:ea"),
        complex: typeface("a:cs"),
        symbol: typeface("a:sym"),
        bold: isOn(attribute("b")) ?? false,
        italic: isOn(attribute("i")) ?? false,
        size,
        shownSize: raise === 0 ? size : size * 2 / 3,
        raised: raise * size,
        spacing: (number(attribute("spc")) ?? 0) / 100,
        kerned: kern > 0 && size >= kern / 100,
        cap: attribute("cap") ?? "none",
        look
      }
    }
    type RunFormat = ReturnType<typeof readRun>

    const cache = new Map<string, Arr.NonEmptyReadonlyArray<TextFont>>()
    /** The fonts for a text, with more than the first only when it lacks some letters. */
    const fontsFor = Effect.fnUntraced(function*(typeface: string, format: RunFormat, text: string) {
      const { bold, italic } = format
      const first = yield* fonts.find(typeface, bold, italic)
      if (first.has(text)) return [first] satisfies Arr.NonEmptyReadonlyArray<TextFont>
      const key = `${typeface}/${bold}/${italic}/${format.eastAsian}/${format.complex}`
      const known = cache.get(key)
      if (known !== undefined) return known
      const others: Array<TextFont> = []
      for (const name of [format.latin, format.eastAsian, format.complex]) {
        if (name === undefined || name === typeface) continue
        const found = yield* fonts.findFile(name, bold, italic)
        if (found !== undefined) others.push(found)
      }
      const last = yield* fonts.find("Arial", bold, italic)
      const all: Arr.NonEmptyReadonlyArray<TextFont> = [
        first,
        ...others,
        ...fonts.fallbacks(bold, italic),
        last,
        fonts.builtIn(bold, italic)
      ]
      cache.set(key, all)
      return all
    })

    const pieceOf = (text: string, format: RunFormat, pieceFonts: Arr.NonEmptyReadonlyArray<TextFont>): TextPiece => ({
      text,
      fonts: pieceFonts,
      size: format.shownSize,
      lineSize: format.size,
      raised: format.raised,
      spacing: format.spacing,
      kerned: format.kerned,
      look: format.look
    })

    const symbolPiece = Effect.fnUntraced(function*(text: string, typeface: string, format: RunFormat) {
      const own = yield* fontsFor(typeface, format, text)
      const [first] = own
      // Symbol fonts have their signs in a private range, which files often leave out
      const shown = Arr.map(Array.from(text), (char) => {
        const code = Option.getOrElse(Str.codePointAt(0)(char), () => 0)
        const moved = code < 0x100 ? String.fromCodePoint(0xf000 + code) : char
        return !first.has(char) && first.has(moved) ? moved : char
      })
      return pieceOf(Arr.join(shown, ""), format, own)
    })

    const piecesOf = Effect.fnUntraced(function*(text: string, format: RunFormat) {
      const out: Array<TextPiece> = []
      const add = Effect.fnUntraced(function*(part: string, own: RunFormat) {
        if (own.symbol !== undefined && isSymbol.test(part)) {
          const piece = yield* symbolPiece(part, own.symbol, own)
          out.push(piece)
          return
        }
        for (
          const [segment, isEast] of own.eastAsian === undefined
            ? [[part, false] as const]
            : divided(part, eastAsian)
        ) {
          const found = isEast && own.eastAsian !== undefined
            ? yield* fonts.findFile(own.eastAsian, own.bold, own.italic)
            : undefined
          const list = found === undefined
            ? yield* fontsFor(own.latin, own, segment)
            : [found, ...(yield* fontsFor(own.latin, own, segment))] as const
          out.push(pieceOf(segment, own, list))
        }
      })
      if (format.cap === "all") yield* add(Str.toUpperCase(text), format)
      else if (format.cap === "small") {
        for (const [part, isSmall] of divided(text, /\p{Ll}+/u)) {
          yield* add(Str.toUpperCase(part), isSmall ? { ...format, shownSize: format.shownSize * 0.8 } : format)
        }
      } else yield* add(text, format)
      return out
    })

    const counters: Array<{ readonly scheme: string; readonly start: number; value: number } | undefined> = []
    const paragraphs: Array<TextParagraph> = []
    for (const paragraph of childrenNamed(body, "a:p")) {
      const own = child(paragraph, "a:pPr")
      const level = Num.clamp(number(own?.attributes.lvl) ?? 0, { minimum: 0, maximum: 8 })
      const sources = Arr.flatMap(
        [own, ...Arr.map(lists, (list) => child(list, `a:lvl${level + 1}pPr`))],
        (source) => source === undefined ? [] : [source]
      )
      const defaults = Arr.flatMap(sources, (source) => {
        const run = source === own ? undefined : child(source, "a:defRPr")
        return run === undefined ? [] : [run]
      })
      const attribute = (name: string): string | undefined =>
        Arr.flatMap(sources, ({ attributes }) => attributes[name] === undefined ? [] : [attributes[name]])[0]
      const oneOf = (...names: ReadonlyArray<string>): Xml.Element | undefined =>
        Arr.flatMap(sources, (source) => Arr.filter(elements(source), ({ name }) => names.includes(name)))[0]
      const spaceOf = (name: string, normal: number): Space => {
        const given = oneOf(name)
        const percent = share(child(given, "a:spcPct")?.attributes.val)
        if (percent !== undefined) return { _tag: "Percent", value: percent }
        const fixed = number(child(given, "a:spcPts")?.attributes.val)
        return fixed === undefined ? { _tag: "Percent", value: normal } : { _tag: "Points", value: fixed / 100 }
      }

      const pieces: Array<TextPiece> = []
      let first: RunFormat | undefined
      for (const node of elements(paragraph)) {
        if (node.name === "a14:m" || node.name === "m:oMath" || node.name === "m:oMathPara") {
          canvas.problem("an equation")
          continue
        }
        if (node.name !== "a:r" && node.name !== "a:br" && node.name !== "a:fld") continue
        const properties = child(node, "a:rPr")
        const format = readRun(properties === undefined ? defaults : [properties, ...defaults])
        const text = node.name === "a:br"
          ? "\n"
          : (node.name === "a:fld" ? context.field(node.attributes.type ?? "") : undefined) ??
            Str.replaceAll("\v", "\n")(ownText(child(node, "a:t")))
        if (text === "") continue
        if (node.name !== "a:br") first ??= format
        const made = yield* piecesOf(text, format)
        pieces.push(...made)
      }
      const end = child(paragraph, "a:endParaRPr")
      const endFormat = readRun(end === undefined ? defaults : [end, ...defaults])

      const mark = oneOf("a:buNone", "a:buChar", "a:buAutoNum", "a:buBlip")
      const isEmpty = first === undefined
      let bullet: Bullet | undefined
      counters.length = Math.min(counters.length, level + 1)
      if (mark?.name === "a:buAutoNum" && !isEmpty) {
        const { startAt, type = "arabicPeriod" } = mark.attributes
        const start = Math.max(1, number(startAt) ?? 1)
        const counter = counters[level]
        if (counter !== undefined && counter.scheme === type && counter.start === start) counter.value++
        else counters[level] = { scheme: type, start, value: start }
      } else if (!isEmpty) counters[level] = undefined
      if (first !== undefined && mark !== undefined && mark.name !== "a:buNone") {
        const sizing = oneOf("a:buSzTx", "a:buSzPct", "a:buSzPts")
        const size = sizing?.name === "a:buSzPct"
          ? first.size * (share(sizing.attributes.val) ?? 1)
          : sizing?.name === "a:buSzPts"
          ? (number(sizing.attributes.val) ?? first.size * 100) / 100
          : first.size
        if (mark.name === "a:buBlip") {
          const picture = readPicture(mark, drawing)
          if (picture !== undefined) bullet = { _tag: "Picture", picture, width: size, height: size }
        } else {
          const coloring = oneOf("a:buClrTx", "a:buClr")
          const color: Color | undefined = coloring?.name === "a:buClr" ? colorIn(coloring, scheme) : undefined
          const fonting = oneOf("a:buFontTx", "a:buFont")
          const named = fonting?.name === "a:buFont" ? fonting.attributes.typeface : undefined
          const typeface = named === undefined ? first.latin : Str.startsWith("+")(named) ? themeFont(named) : named
          const text = mark.name === "a:buChar"
            // PowerPoint shows only the first character
            ? Arr.fromIterable(mark.attributes.char ?? "\u2022")[0] ?? "\u2022"
            : listNumber(mark.attributes.type ?? "arabicPeriod", counters[level]?.value ?? 1)
          const format: RunFormat = {
            ...first,
            shownSize: size,
            size,
            raised: 0,
            spacing: 0,
            look: { fill: color === undefined ? first.look.fill : solid(color) }
          }
          const piece = yield* symbolPiece(text, typeface ?? first.latin, format)
          bullet = { _tag: "Text", piece }
        }
      }

      const tabs = oneOf("a:tabLst")
      const align = attribute("algn") ?? "l"
      const rightToLeft = isOn(attribute("rtl")) ?? false
      paragraphs.push({
        pieces,
        // Nothing is drawn of it, and lines are as tall in every font
        empty: pieceOf("", endFormat, [fonts.builtIn(false, false)]),
        marginLeft: points(attribute("marL")) ?? 0,
        marginRight: points(attribute("marR")) ?? 0,
        indent: points(attribute("indent")) ?? 0,
        align: align === "ctr"
          ? "center"
          : align === "r"
          ? "right"
          : align === "just" || align === "justLow"
          ? "justify"
          : align === "dist" || align === "thaiDist"
          ? "all"
          : "left",
        rightToLeft,
        lineSpacing: spaceOf("a:lnSpc", 1),
        before: spaceOf("a:spcBef", 0),
        after: spaceOf("a:spcAft", 0),
        tabs: tabs === undefined ? [] : Arr.map(
          childrenNamed(tabs, "a:tab"),
          ({ attributes: { algn, pos } }): TabStop => ({
            at: points(pos) ?? 0,
            align: algn === "ctr" ? "center" : algn === "r" ? "right" : algn === "dec" ? "decimal" : "left"
          })
        ),
        defaultTab: points(attribute("defTabSz")) ?? 72,
        bullet
      })
    }

    const attribute = (name: string): string | undefined =>
      Arr.flatMap(bodies, ({ attributes }) => attributes[name] === undefined ? [] : [attributes[name]])[0]
    const firstWarp = Arr.flatMap(bodies, (one) => {
      const found = child(one, "a:prstTxWarp")
      return found === undefined ? [] : [found]
    })[0]
    const warp = readTextWarp(firstWarp)
    const shrunk = descend(body, "a:bodyPr", "a:normAutofit")?.attributes
    const anchor = attribute("anchor")
    return {
      paragraphs,
      insets: {
        left: points(attribute("lIns")) ?? 7.2,
        top: points(attribute("tIns")) ?? 3.6,
        right: points(attribute("rIns")) ?? 7.2,
        bottom: points(attribute("bIns")) ?? 3.6
      },
      anchor: anchor === "ctr" ? "middle" : anchor === "b" ? "bottom" : "top",
      centered: isOn(attribute("anchorCtr")) ?? false,
      wrap: attribute("wrap") !== "none",
      columns: number(attribute("numCol")) ?? 1,
      gap: points(attribute("spcCol")) ?? 0,
      direction: directions[attribute("vert") ?? "horz"] ?? "across",
      scale: share(shrunk?.fontScale) ?? 1,
      spacingCut: share(shrunk?.lnSpcReduction) ?? 0,
      warp
    }
  })
