/**
 * Draws an OpenDocument Presentation (`.odp`) slide (`draw:page`) as an SVG document, reusing the
 * slide text, font, fill, line, and picture engines.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Str from "effect/String"
import type { OfficeError } from "../OfficeError.ts"
import type { Color } from "./colorGlyphs/paint.ts"
import type { OdfPackage } from "./odf.ts"
import type { FindFont } from "./render/glyphs.ts"
import { black, fromHex } from "./slides/drawingColor.ts"
import { type Fill, none, paintWith, solid } from "./slides/fill.ts"
import { pictureFile, pictureKind } from "./slides/pictureFile.ts"
import { type Canvas, escaped, makeCanvas, type Rect, rectAttributes, shown } from "./slides/svgCanvas.ts"
import { drawText, type TextBody, type TextLook, type TextParagraph, type TextPiece } from "./slides/textBody.ts"
import { makeTextFonts, type RegisteredFace, type TextFont, type TextFonts } from "./slides/textFont.ts"
import { child, childrenNamed, elements } from "./xml.ts"

export interface OdpSlideDrawing {
  readonly svg: string
  /** In points. */
  readonly width: number
  readonly height: number
  readonly problems: ReadonlyArray<string>
}

/** Converts an ODF length (`2.5cm`, `10pt`, `1in`, `12mm`, `96px`) to points. */
const toPt = (value: string | undefined): number | undefined => {
  if (value === undefined) return undefined
  const trimmed = Str.trim(value)
  if (trimmed === "" || trimmed.length > 64) return undefined
  const match = /^(-?(?:\d+\.?\d*|\.\d+))\s*(cm|mm|in|pt|pc|px)?$/i.exec(trimmed)
  if (match === null) return undefined
  const n = Number(match[1])
  if (!Number.isFinite(n)) return undefined
  switch (Str.toLowerCase(match[2] ?? "pt")) {
    case "cm":
      return n * 72 / 2.54
    case "mm":
      return n * 72 / 25.4
    case "in":
      return n * 72
    case "pc":
      return n * 12
    case "px":
      return n * 0.75
    default:
      return n
  }
}

const percentVal = (value: string | undefined): number | undefined => {
  if (value === undefined) return undefined
  const match = /^\s*(-?[\d.]+)%?\s*$/.exec(value)
  if (match === null) return undefined
  const n = Number(match[1])
  return Number.isFinite(n) ? n / 100 : undefined
}

const parseColor = (value: string | undefined, opacity = 1): Color | undefined => {
  if (value === undefined || value === "none" || value === "transparent") return undefined
  const hex = Str.startsWith("#")(value) ? Str.slice(1)(value) : value
  const parsed = fromHex(hex)
  return parsed === undefined ? undefined : { ...parsed, alpha: Num.clamp(opacity, { minimum: 0, maximum: 1 }) }
}

interface StyleProps {
  readonly graphic: Record<string, string>
  readonly paragraph: Record<string, string>
  readonly text: Record<string, string>
  readonly drawingPage: Record<string, string>
  readonly tableCell: Record<string, string>
  readonly tableColumn: Record<string, string>
  readonly tableRow: Record<string, string>
}

const emptyProps = (): StyleProps => ({
  graphic: {},
  paragraph: {},
  text: {},
  drawingPage: {},
  tableCell: {},
  tableColumn: {},
  tableRow: {}
})

const mergeProps = (base: StyleProps, own: StyleProps): StyleProps => ({
  graphic: { ...base.graphic, ...own.graphic },
  paragraph: { ...base.paragraph, ...own.paragraph },
  text: { ...base.text, ...own.text },
  drawingPage: { ...base.drawingPage, ...own.drawingPage },
  tableCell: { ...base.tableCell, ...own.tableCell },
  tableColumn: { ...base.tableColumn, ...own.tableColumn },
  tableRow: { ...base.tableRow, ...own.tableRow }
})

const readStyleProps = (el: Xml.Element): StyleProps => {
  const props = emptyProps()
  for (const ch of elements(el)) {
    switch (ch.name) {
      case "style:graphic-properties":
        Object.assign(props.graphic, ch.attributes)
        break
      case "style:paragraph-properties":
        Object.assign(props.paragraph, ch.attributes)
        break
      case "style:text-properties":
        Object.assign(props.text, ch.attributes)
        break
      case "style:drawing-page-properties":
        Object.assign(props.drawingPage, ch.attributes)
        break
      case "style:table-cell-properties":
        Object.assign(props.tableCell, ch.attributes)
        break
      case "style:table-column-properties":
        Object.assign(props.tableColumn, ch.attributes)
        break
      case "style:table-row-properties":
        Object.assign(props.tableRow, ch.attributes)
        break
    }
  }
  return props
}

type StyleScope = "master" | "content"

interface StyleEntry {
  readonly parent?: string | undefined
  readonly family?: string | undefined
  readonly props: StyleProps
}

interface GradientEntry {
  readonly fill: Fill
  readonly nonLinear: boolean
}

interface StyleSheet {
  readonly resolve: (name: string | undefined, family?: string, scope?: StyleScope) => StyleProps
  readonly gradient: (name: string | undefined) => GradientEntry | undefined
  readonly fillImage: (name: string | undefined) => string | undefined
}

const parseOdfAngle = (raw: string | undefined): number => {
  if (raw === undefined) return 0
  const trimmed = Str.trim(raw)
  if (Str.endsWith("deg")(Str.toLowerCase(trimmed))) {
    const n = Number(Str.slice(0, -3)(trimmed))
    return Number.isFinite(n) ? n : 0
  }
  if (Str.endsWith("rad")(Str.toLowerCase(trimmed))) {
    const n = Number(Str.slice(0, -3)(trimmed))
    return Number.isFinite(n) ? n * 180 / Math.PI : 0
  }
  const n = Number(trimmed)
  return Number.isFinite(n) ? n / 10 : 0
}

const buildStyleSheet = (pkg: OdfPackage): StyleSheet => {
  const stylesXml = pkg.parts.get("styles.xml")?.xml
  const contentXml = pkg.parts.get("content.xml")?.xml

  const commonStyles = new Map<string, StyleEntry>()
  const masterAutoStyles = new Map<string, StyleEntry>()
  const contentAutoStyles = new Map<string, StyleEntry>()
  const defaults = new Map<string, StyleProps>()
  const gradients = new Map<string, GradientEntry>()
  const fillImages = new Map<string, string>()

  const styleKey = (family: string | undefined, name: string): string => `${family ?? ""}:${name}`

  const collectContainer = (container: Xml.Element | undefined, target: Map<string, StyleEntry>) => {
    if (container === undefined) return
    for (const el of elements(container)) {
      if (el.name === "style:style") {
        const name = el.attributes["style:name"]
        const family = el.attributes["style:family"]
        if (name !== undefined) {
          const entry: StyleEntry = {
            parent: el.attributes["style:parent-style-name"],
            family,
            props: readStyleProps(el)
          }
          target.set(styleKey(family, name), entry)
          // Fallback by bare name when family is omitted at lookup
          if (!target.has(styleKey(undefined, name))) target.set(styleKey(undefined, name), entry)
        }
      } else if (el.name === "style:default-style") {
        const family = el.attributes["style:family"]
        if (family !== undefined) defaults.set(family, readStyleProps(el))
      } else if (el.name === "draw:gradient") {
        const name = el.attributes["draw:name"]
        const start = parseColor(el.attributes["draw:start-color"])
        const end = parseColor(el.attributes["draw:end-color"])
        if (name !== undefined && start !== undefined && end !== undefined) {
          const deg = parseOdfAngle(el.attributes["draw:angle"])
          const angle = (90 + deg + 360) % 360
          const gradStyle = el.attributes["draw:style"] ?? "linear"
          gradients.set(name, {
            fill: {
              _tag: "Linear",
              stops: [{ offset: 0, color: start }, { offset: 1, color: end }],
              angle,
              scaled: true,
              turnsWithShape: false
            },
            nonLinear: gradStyle !== "linear"
          })
        }
      } else if (el.name === "draw:fill-image") {
        const name = el.attributes["draw:name"]
        const href = el.attributes["xlink:href"]
        if (name !== undefined && href !== undefined) fillImages.set(name, href)
      }
    }
  }

  collectContainer(child(stylesXml, "office:styles"), commonStyles)
  collectContainer(child(stylesXml, "office:automatic-styles"), masterAutoStyles)
  collectContainer(child(contentXml, "office:automatic-styles"), contentAutoStyles)

  const lookup = (name: string, family: string | undefined, scope: StyleScope): StyleEntry | undefined => {
    const auto = scope === "master" ? masterAutoStyles : contentAutoStyles
    return auto.get(styleKey(family, name)) ??
      commonStyles.get(styleKey(family, name)) ??
      auto.get(styleKey(undefined, name)) ??
      commonStyles.get(styleKey(undefined, name))
  }

  const resolved = new Map<string, StyleProps>()
  const resolveOne = (
    name: string | undefined,
    family: string | undefined,
    scope: StyleScope,
    depth: number
  ): StyleProps => {
    if (depth > 20) return emptyProps()
    const key = `${scope}:${family ?? ""}:${name ?? ""}`
    const cached = resolved.get(key)
    if (cached !== undefined) return cached
    const base = family !== undefined ? (defaults.get(family) ?? emptyProps()) : emptyProps()
    if (name === undefined) return base
    const entry = lookup(name, family, scope)
    if (entry === undefined) return base
    const parentProps = entry.parent !== undefined
      ? resolveOne(entry.parent, entry.family ?? family, scope, depth + 1)
      : entry.family !== undefined
      ? (defaults.get(entry.family) ?? emptyProps())
      : base
    const out = mergeProps(parentProps, entry.props)
    resolved.set(key, out)
    return out
  }

  return {
    resolve: (name, family, scope = "content") => resolveOne(name, family, scope, 0),
    gradient: (name) => name === undefined ? undefined : gradients.get(name),
    fillImage: (name) => name === undefined ? undefined : fillImages.get(name)
  }
}

const finiteNum = (raw: string | undefined, fallback: number): number => {
  if (raw === undefined) return fallback
  const n = Number(raw)
  return Number.isFinite(n) ? n : fallback
}

/** Parses ODF `draw:transform` (applied left-to-right in ODF -> reversed for SVG right-to-left). */
const parseDrawTransform = (raw: string | undefined): string => {
  if (raw === undefined) return ""
  const trimmed = Str.trim(raw)
  if (trimmed === "" || trimmed.length > 4096) return ""
  const ops: Array<string> = []
  const re = /(translate|rotate|scale|skewX|skewY|matrix)\s*\(([^()]{1,256})\)/gi
  let match = re.exec(trimmed)
  while (match !== null) {
    const fn = Str.toLowerCase(match[1]!)
    const parts = Arr.filter(Str.split(/[\s,]+/)(Str.trim(match[2]!)), Str.isNonEmpty)
    if (fn === "translate" && parts.length >= 1) {
      const tx = toPt(parts[0]) ?? 0
      const ty = toPt(parts[1]) ?? 0
      ops.push(`translate(${shown(tx)} ${shown(ty)})`)
    } else if (fn === "rotate" && parts.length >= 1) {
      const deg = -Number(parts[0]) * 180 / Math.PI
      if (Number.isFinite(deg)) ops.push(`rotate(${shown(deg)})`)
    } else if (fn === "scale" && parts.length >= 1) {
      const sx = finiteNum(parts[0], 1) || 1
      const sy = parts[1] !== undefined ? (finiteNum(parts[1], 1) || 1) : sx
      ops.push(`scale(${shown(sx, 6)} ${shown(sy, 6)})`)
    } else if ((fn === "skewx" || fn === "skewy") && parts.length >= 1) {
      const deg = Number(parts[0]) * 180 / Math.PI
      if (Number.isFinite(deg)) {
        ops.push(`${fn === "skewx" ? "skewX" : "skewY"}(${shown(deg)})`)
      }
    } else if (fn === "matrix" && parts.length >= 6) {
      const nums = [
        finiteNum(parts[0], 0),
        finiteNum(parts[1], 0),
        finiteNum(parts[2], 0),
        finiteNum(parts[3], 0),
        toPt(parts[4]) ?? 0,
        toPt(parts[5]) ?? 0
      ]
      ops.push(`matrix(${Arr.join(Arr.map(nums, (n) => shown(n, 6)), " ")})`)
    }
    match = re.exec(trimmed)
  }
  return Arr.join(Arr.reverse(ops), " ")
}

const fillFromGraphic = (
  props: Readonly<Record<string, string>>,
  styles: StyleSheet,
  pkg: OdfPackage,
  canvas: Canvas
): Fill | undefined => {
  const kind = props["draw:fill"]
  if (kind === "none") return none
  if (kind === "gradient") {
    const entry = styles.gradient(props["draw:fill-gradient-name"])
    if (entry === undefined) {
      canvas.problem("a gradient fill that could not be resolved")
      return undefined
    }
    if (entry.nonLinear) canvas.problem("a non-linear gradient fill")
    return entry.fill
  }
  if (kind === "bitmap") {
    const href = styles.fillImage(props["draw:fill-image-name"])
    const pic = resolveImageHref(pkg, href, canvas)
    if (pic === undefined) return undefined
    return {
      _tag: "Picture",
      href: pic.href,
      crop: { left: 0, top: 0, right: 0, bottom: 0 },
      inside: { left: 0, top: 0, right: 0, bottom: 0 },
      opacity: percentVal(props["draw:opacity"]) ?? 1,
      turnsWithShape: false
    }
  }
  if (kind === "hatch") {
    canvas.problem("a hatch fill")
    return undefined
  }
  if (kind === "solid" || (kind === undefined && props["draw:fill-color"] !== undefined)) {
    const opacity = percentVal(props["draw:opacity"]) ?? 1
    const color = parseColor(props["draw:fill-color"], opacity)
    return color === undefined ? undefined : solid(color)
  }
  return undefined
}

const strokeFromGraphic = (
  props: Readonly<Record<string, string>>
): { readonly color: Color; readonly width: number; readonly dash: boolean } | undefined => {
  const kind = props["draw:stroke"]
  if (kind === "none") return undefined
  const color = parseColor(props["svg:stroke-color"], percentVal(props["svg:stroke-opacity"]) ?? 1)
  if (color === undefined && kind !== "solid" && kind !== "dash") return undefined
  const width = toPt(props["svg:stroke-width"]) ?? 0.75
  return { color: color ?? black, width: Math.max(0.25, width), dash: kind === "dash" }
}

const resolveImageHref = (
  pkg: OdfPackage,
  href: string | undefined,
  canvas: Canvas
): { readonly href: string; readonly width: number; readonly height: number } | undefined => {
  if (href === undefined) {
    canvas.problem("a picture that cannot be drawn")
    return undefined
  }
  const normalized = Str.startsWith("./")(href) ? Str.slice(2)(href) : href
  const bytes = pkg.parts.get(normalized)?.bytes
  if (bytes === undefined) {
    canvas.problem("a picture that is missing from the file")
    return undefined
  }
  const pic = pictureFile(bytes, normalized)
  if (pic === undefined) {
    canvas.problem(`a picture of the kind ${pictureKind(normalized)}, which browsers do not draw`)
    return undefined
  }
  return pic
}

const fontForText = Effect.fnUntraced(function*(
  fonts: TextFonts,
  props: Readonly<Record<string, string>>
) {
  const rawName = props["fo:font-family"] ?? props["style:font-name"] ?? "Liberation Sans"
  const name = Str.replace(/^['"]|['"]$/g, "")(Str.split(",")(rawName)[0])
  const bold = props["fo:font-weight"] === "bold" || Number(props["fo:font-weight"]) >= 600
  const italic = props["fo:font-style"] === "italic" || props["fo:font-style"] === "oblique"
  const font: TextFont = yield* fonts.find(name, bold, italic)
  const size = toPt(props["fo:font-size"]) ?? 18
  const color = parseColor(props["fo:color"]) ?? black
  const look: TextLook = {
    fill: solid(color),
    underline: props["style:text-underline-style"] !== undefined && props["style:text-underline-style"] !== "none"
      ? "single"
      : undefined,
    strike: props["style:text-line-through-style"] !== undefined && props["style:text-line-through-style"] !== "none"
      ? "single"
      : undefined
  }
  return { font, bold, italic, size, look } as const
})

interface SlideBudget {
  cells: number
  spaces: number
  chars: number
}

const buildOdfTextBody = Effect.fnUntraced(function*(
  container: Xml.Element,
  baseTextProps: Readonly<Record<string, string>>,
  baseParaProps: Readonly<Record<string, string>>,
  baseGraphicProps: Readonly<Record<string, string>>,
  styles: StyleSheet,
  fonts: TextFonts,
  scope: StyleScope,
  budget: SlideBudget,
  canvas: Canvas
) {
  const paragraphs: Array<TextParagraph> = []

  const collectParagraphs = (
    el: Xml.Element,
    listLevel: number,
    bulleted: boolean
  ): ReadonlyArray<{ readonly p: Xml.Element; readonly level: number; readonly bulleted: boolean }> => {
    const out: Array<{ readonly p: Xml.Element; readonly level: number; readonly bulleted: boolean }> = []
    for (const ch of elements(el)) {
      if (ch.name === "text:p" || ch.name === "text:h") {
        out.push({ p: ch, level: listLevel, bulleted })
      } else if (ch.name === "text:list") {
        for (const item of elements(ch)) {
          if (item.name === "text:list-item") {
            for (const sub of collectParagraphs(item, listLevel + 1, true)) out.push(sub)
          } else if (item.name === "text:list-header") {
            for (const sub of collectParagraphs(item, listLevel + 1, false)) out.push(sub)
          }
        }
      }
    }
    return out
  }

  const items = collectParagraphs(container, 0, false)
  for (const { bulleted, level, p } of items) {
    if (budget.chars <= 0) {
      canvas.problem("a slide with too much text")
      break
    }
    budget.chars--
    const pStyle = styles.resolve(p.attributes["text:style-name"], "paragraph", scope)
    const paraProps = { ...baseParaProps, ...pStyle.paragraph }
    const pTextProps = { ...baseTextProps, ...pStyle.text }
    const pieces: Array<TextPiece> = []
    let atStart = true

    const walkInline = (
      node: Xml.Element,
      inheritedText: Readonly<Record<string, string>>,
      link?: string
    ): Effect.Effect<void, OfficeError> =>
      Effect.gen(function*() {
        for (const ch of node.children) {
          if (typeof ch === "string") {
            const collapsed = Str.replace(/[\t\r\n ]+/g, " ")(ch)
            const rawText = atStart ? Str.trimStart(collapsed) : collapsed
            if (rawText === "") continue
            if (budget.chars <= 0) {
              canvas.problem("a slide with too much text")
              return
            }
            const text = rawText.length > budget.chars ? Str.slice(0, budget.chars)(rawText) : rawText
            budget.chars -= text.length
            if (text.length < rawText.length) canvas.problem("a slide with too much text")
            atStart = false
            const resolved = yield* fontForText(fonts, inheritedText)
            pieces.push({
              text,
              fonts: [resolved.font, ...fonts.fallbacks(resolved.bold, resolved.italic)],
              size: resolved.size,
              raised: 0,
              spacing: 0,
              kerned: true,
              look: link === undefined ? resolved.look : { ...resolved.look, link }
            })
          } else if (ch.name === "text:span") {
            const spanStyle = styles.resolve(ch.attributes["text:style-name"], "text", scope)
            yield* walkInline(ch, { ...inheritedText, ...spanStyle.text }, link)
          } else if (ch.name === "text:a") {
            const href = ch.attributes["xlink:href"]
            const safeHref = href !== undefined && /^(https?:|mailto:)/i.test(href) ? href : undefined
            yield* walkInline(ch, inheritedText, safeHref ?? link)
          } else if (ch.name === "text:s") {
            const rawCnt = Math.max(1, Math.floor(Number(ch.attributes["text:c"] ?? "1") || 1))
            const cnt = Math.min(rawCnt, budget.spaces)
            budget.spaces -= cnt
            if (cnt < rawCnt) canvas.problem("a slide with too many repeated spaces")
            if (cnt <= 0) continue
            atStart = false
            const resolved = yield* fontForText(fonts, inheritedText)
            pieces.push({
              text: Str.repeat(cnt)(" "),
              fonts: [resolved.font, ...fonts.fallbacks(resolved.bold, resolved.italic)],
              size: resolved.size,
              raised: 0,
              spacing: 0,
              kerned: true,
              look: resolved.look
            })
          } else if (ch.name === "text:tab") {
            if (budget.chars <= 0) {
              canvas.problem("a slide with too much text")
              return
            }
            budget.chars -= 4
            atStart = false
            const resolved = yield* fontForText(fonts, inheritedText)
            pieces.push({
              text: "\t",
              fonts: [resolved.font, ...fonts.fallbacks(resolved.bold, resolved.italic)],
              size: resolved.size,
              raised: 0,
              spacing: 0,
              kerned: true,
              look: resolved.look
            })
          } else if (ch.name === "text:line-break") {
            if (budget.chars <= 0) {
              canvas.problem("a slide with too much text")
              return
            }
            budget.chars--
            atStart = true
            const resolved = yield* fontForText(fonts, inheritedText)
            pieces.push({
              text: "\n",
              fonts: [resolved.font, ...fonts.fallbacks(resolved.bold, resolved.italic)],
              size: resolved.size,
              raised: 0,
              spacing: 0,
              kerned: true,
              look: resolved.look
            })
          } else {
            yield* walkInline(ch, inheritedText, link)
          }
        }
      })

    yield* walkInline(p, pTextProps)
    const emptyResolved = yield* fontForText(fonts, pTextProps)
    const emptyPiece: TextPiece = {
      text: "",
      fonts: [emptyResolved.font],
      size: emptyResolved.size,
      raised: 0,
      spacing: 0,
      kerned: false,
      look: emptyResolved.look
    }

    const alignAttr = paraProps["fo:text-align"]
    const align: TextParagraph["align"] = alignAttr === "center"
      ? "center"
      : alignAttr === "end" || alignAttr === "right"
      ? "right"
      : alignAttr === "justify"
      ? "justify"
      : "left"
    const marginLeft = (toPt(paraProps["fo:margin-left"]) ?? 0) + (level > 0 ? level * 14 : 0)
    const marginRight = toPt(paraProps["fo:margin-right"]) ?? 0
    const indent = toPt(paraProps["fo:text-indent"]) ?? (level > 0 ? -10 : 0)
    const bullet = level > 0 && bulleted
      ? {
        _tag: "Text" as const,
        piece: {
          ...emptyPiece,
          text: "• ",
          fonts: [emptyResolved.font, ...fonts.fallbacks(emptyResolved.bold, emptyResolved.italic)] as const
        }
      }
      : undefined

    paragraphs.push({
      pieces,
      empty: emptyPiece,
      marginLeft,
      marginRight,
      indent,
      align,
      rightToLeft: paraProps["style:writing-mode"] === "rl-tb",
      lineSpacing: { _tag: "Percent", value: 1.15 },
      before: { _tag: "Points", value: toPt(paraProps["fo:margin-top"]) ?? 0 },
      after: { _tag: "Points", value: toPt(paraProps["fo:margin-bottom"]) ?? 4 },
      tabs: [],
      defaultTab: 36,
      bullet
    })
  }

  const vAlign = baseGraphicProps["draw:textarea-vertical-align"]
  const body: TextBody = {
    paragraphs,
    insets: {
      left: toPt(baseGraphicProps["fo:padding-left"] ?? baseGraphicProps["fo:padding"]) ?? 5,
      top: toPt(baseGraphicProps["fo:padding-top"] ?? baseGraphicProps["fo:padding"]) ?? 3,
      right: toPt(baseGraphicProps["fo:padding-right"] ?? baseGraphicProps["fo:padding"]) ?? 5,
      bottom: toPt(baseGraphicProps["fo:padding-bottom"] ?? baseGraphicProps["fo:padding"]) ?? 3
    },
    anchor: vAlign === "middle" ? "middle" : vAlign === "bottom" ? "bottom" : "top",
    centered: false,
    wrap: true,
    columns: 1,
    gap: 0,
    direction: "across",
    scale: 1,
    spacingCut: 0
  }
  return body
})

export const drawOdpSlide = (
  pkg: OdfPackage,
  page: Xml.Element,
  options: {
    readonly registered: ReadonlyArray<RegisteredFace>
    readonly findFont: FindFont | undefined
    readonly fallbacks: ReadonlyArray<Uint8Array | object>
  }
): Effect.Effect<OdpSlideDrawing, OfficeError> =>
  Effect.gen(function*() {
    const canvas = makeCanvas()
    const fonts = yield* makeTextFonts({ ...options, problem: canvas.problem })
    const styles = buildStyleSheet(pkg)
    const stylesXml = pkg.parts.get("styles.xml")?.xml

    // Resolve master page & page layout dimensions
    const masterStyles = child(stylesXml, "office:master-styles")
    const masterPages = masterStyles === undefined ? [] : childrenNamed(masterStyles, "style:master-page")
    const masterName = page.attributes["draw:master-page-name"]
    const master = (masterName === undefined
      ? undefined
      : Arr.findFirst(masterPages, (m) => m.attributes["style:name"] === masterName).pipe(Option.getOrUndefined)) ??
      masterPages[0]
    const layoutName = master?.attributes["style:page-layout-name"]
    const autoStyles = child(stylesXml, "office:automatic-styles")
    const pageLayouts = autoStyles === undefined ? [] : childrenNamed(autoStyles, "style:page-layout")
    const pageLayout = (layoutName === undefined
      ? undefined
      : Arr.findFirst(pageLayouts, (l) => l.attributes["style:name"] === layoutName).pipe(Option.getOrUndefined)) ??
      pageLayouts[0]
    const layoutProps = child(pageLayout, "style:page-layout-properties")?.attributes

    // Default Impress 4:3 page size (28cm x 21cm) if styles.xml does not specify a positive one
    const rawW = toPt(layoutProps?.["fo:page-width"])
    const rawH = toPt(layoutProps?.["fo:page-height"])
    const width = rawW !== undefined && rawW > 0 ? rawW : (28 * 72 / 2.54)
    const height = rawH !== undefined && rawH > 0 ? rawH : (21 * 72 / 2.54)
    const pageRect: Rect = { x: 0, y: 0, width, height }
    const budget: SlideBudget = { cells: 10_000, spaces: 50_000, chars: 15_000 }

    // Background from slide drawing-page style or master page style
    const slideStyle = styles.resolve(page.attributes["draw:style-name"], "drawing-page", "content")
    const masterStyle = styles.resolve(master?.attributes["draw:style-name"], "drawing-page", "master")
    const showBg = slideStyle.drawingPage["presentation:background-visible"] !== "false"
    const showMasterObjects = slideStyle.drawingPage["presentation:background-objects-visible"] !== "false"
    const bgProps = showBg ? { ...masterStyle.drawingPage, ...slideStyle.drawingPage } : {}
    const bgFill = showBg ? fillFromGraphic(bgProps, styles, pkg, canvas) : none

    const drawShape = (
      el: Xml.Element,
      isMaster: boolean
    ): Effect.Effect<string, OfficeError> =>
      Effect.gen(function*() {
        if (
          isMaster &&
          (el.attributes["presentation:placeholder"] === "true" || el.attributes["presentation:class"] !== undefined)
        ) {
          return ""
        }
        if (el.name === "presentation:notes") return ""

        if (el.name === "draw:g") {
          const parts: Array<string> = []
          for (const ch of elements(el)) {
            const drawn = yield* drawShape(ch, isMaster)
            parts.push(drawn)
          }
          const inner = Arr.join(parts, "")
          if (inner === "") return ""
          const tf = parseDrawTransform(el.attributes["draw:transform"])
          return tf === "" ? inner : `<g transform="${tf}">${inner}</g>`
        }

        const scope: StyleScope = isMaster ? "master" : "content"
        const presStyle = styles.resolve(el.attributes["presentation:style-name"], "presentation", scope)
        const drawStyle = styles.resolve(el.attributes["draw:style-name"], "graphic", scope)
        const textStyle = styles.resolve(el.attributes["draw:text-style-name"], "paragraph", scope)
        const merged = mergeProps(mergeProps(presStyle, drawStyle), textStyle)
        const presClass = el.attributes["presentation:class"]
        const defaultSize = presClass === "title" || presClass === "subtitle" ? "32pt" : "18pt"
        const textProps = { "fo:font-size": defaultSize, ...merged.text }
        const fill = fillFromGraphic(merged.graphic, styles, pkg, canvas)
        const stroke = strokeFromGraphic(merged.graphic)
        const tf = parseDrawTransform(el.attributes["draw:transform"])
        const wrapTf = (markup: string) => markup === "" || tf === "" ? markup : `<g transform="${tf}">${markup}</g>`

        const x = toPt(el.attributes["svg:x"]) ?? 0
        const y = toPt(el.attributes["svg:y"]) ?? 0
        const w = toPt(el.attributes["svg:width"]) ?? 0
        const h = toPt(el.attributes["svg:height"]) ?? 0
        const box: Rect = { x, y, width: Math.max(0, w), height: Math.max(0, h) }

        const fillAttr = fill !== undefined && fill._tag !== "None"
          ? paintWith(canvas, "fill", fill, box)
          : ` fill="none"`
        const strokeAttr = stroke === undefined
          ? ""
          : `${paintWith(canvas, "stroke", solid(stroke.color), box)} stroke-width="${shown(stroke.width)}"${
            stroke.dash ? ` stroke-dasharray="${shown(stroke.width * 4)} ${shown(stroke.width * 2)}"` : ""
          }`

        if (el.name === "draw:frame") {
          const out: Array<string> = []
          if ((fill !== undefined && fill._tag !== "None") || stroke !== undefined) {
            out.push(`<rect${fillAttr}${strokeAttr}${rectAttributes(box)}/>`)
          }
          const img = child(el, "draw:image")
          const hasObject = child(el, "draw:object") !== undefined || child(el, "draw:plugin") !== undefined
          let drewReplacement = false
          if (img !== undefined) {
            const href = img.attributes["xlink:href"]
            const normalized = href === undefined ? undefined : Str.startsWith("./")(href) ? Str.slice(2)(href) : href
            if (hasObject && (normalized === undefined || pkg.parts.get(normalized)?.bytes === undefined)) {
              // Missing ObjectReplacement preview for an embedded object; reported below
            } else {
              const pic = resolveImageHref(pkg, href, canvas)
              if (pic !== undefined) {
                out.push(`<image href="${pic.href}"${rectAttributes(box)} preserveAspectRatio="none"/>`)
                drewReplacement = true
              }
            }
          }
          const textBox = child(el, "draw:text-box")
          if (textBox !== undefined) {
            const body = yield* buildOdfTextBody(
              textBox,
              textProps,
              merged.paragraph,
              merged.graphic,
              styles,
              fonts,
              scope,
              budget,
              canvas
            )
            const drawn = yield* drawText(canvas, body, box, 0)
            out.push(drawn)
          }
          const table = child(el, "table:table")
          if (table !== undefined) {
            const drawnTable = yield* drawOdpTable(pkg, table, box, textProps, styles, fonts, scope, budget, canvas)
            out.push(drawnTable)
          }
          if (hasObject && !drewReplacement) {
            canvas.problem("an embedded object that cannot be drawn")
          }
          return wrapTf(Arr.join(out, ""))
        }

        if (el.name === "draw:rect" || el.name === "draw:custom-shape") {
          const out: Array<string> = []
          const geom = el.name === "draw:custom-shape" ? child(el, "draw:enhanced-geometry") : undefined
          const geomType = geom?.attributes["draw:type"]
          const isFontwork = geom?.attributes["draw:text-path"] === "true"
          if (isFontwork) {
            canvas.problem("text that is bent to a shape")
          } else if (
            el.name === "draw:custom-shape" &&
            geomType !== undefined &&
            geomType !== "rectangle" &&
            geomType !== "round-rectangle" &&
            geomType !== "ooxml-rect" &&
            geomType !== "mso-spt202"
          ) {
            canvas.problem("a custom shape drawn as a rectangle")
          }
          if (!isFontwork) {
            const rx = toPt(el.attributes["draw:corner-radius"]) ?? 0
            const round = rx > 0 ? ` rx="${shown(rx)}" ry="${shown(rx)}"` : ""
            out.push(`<rect${fillAttr}${strokeAttr}${rectAttributes(box)}${round}/>`)
          }
          const shapeTextProps = isFontwork && merged.graphic["draw:fill-color"] !== undefined
            ? { ...textProps, "fo:color": merged.graphic["draw:fill-color"] }
            : textProps
          const body = yield* buildOdfTextBody(
            el,
            shapeTextProps,
            merged.paragraph,
            merged.graphic,
            styles,
            fonts,
            scope,
            budget,
            canvas
          )
          if (body.paragraphs.length > 0) {
            const drawn = yield* drawText(canvas, body, box, 0)
            out.push(drawn)
          }
          return wrapTf(Arr.join(out, ""))
        }

        if (el.name === "draw:ellipse" || el.name === "draw:circle") {
          const kind = el.attributes["draw:kind"]
          if (kind !== undefined && kind !== "full") {
            canvas.problem("a circle arc drawn as a full ellipse")
          }
          const cx = box.x + box.width / 2
          const cy = box.y + box.height / 2
          const out = [
            `<ellipse cx="${shown(cx)}" cy="${shown(cy)}" rx="${shown(box.width / 2)}" ry="${
              shown(box.height / 2)
            }"${fillAttr}${strokeAttr}/>`
          ]
          const body = yield* buildOdfTextBody(
            el,
            textProps,
            merged.paragraph,
            merged.graphic,
            styles,
            fonts,
            scope,
            budget,
            canvas
          )
          if (body.paragraphs.length > 0) {
            const drawn = yield* drawText(canvas, body, box, 0)
            out.push(drawn)
          }
          return wrapTf(Arr.join(out, ""))
        }

        if (
          el.name === "draw:line" ||
          (el.name === "draw:connector" &&
            (el.attributes["svg:d"] === undefined || el.attributes["svg:viewBox"] === undefined))
        ) {
          const x1 = toPt(el.attributes["svg:x1"]) ?? x
          const y1 = toPt(el.attributes["svg:y1"]) ?? y
          const x2 = toPt(el.attributes["svg:x2"]) ?? (x + w)
          const y2 = toPt(el.attributes["svg:y2"]) ?? (y + h)
          const lnStroke = strokeAttr === "" ? ` stroke="#000000" stroke-width="0.75"` : strokeAttr
          return wrapTf(`<line x1="${shown(x1)}" y1="${shown(y1)}" x2="${shown(x2)}" y2="${shown(y2)}"${lnStroke}/>`)
        }

        if (
          el.name === "draw:polyline" ||
          el.name === "draw:polygon" ||
          el.name === "draw:path" ||
          el.name === "draw:connector"
        ) {
          const targetBox: Rect = el.name === "draw:connector" && box.width === 0 && box.height === 0
            ? (() => {
              const x1 = toPt(el.attributes["svg:x1"]) ?? x
              const y1 = toPt(el.attributes["svg:y1"]) ?? y
              const x2 = toPt(el.attributes["svg:x2"]) ?? x1
              const y2 = toPt(el.attributes["svg:y2"]) ?? y1
              return {
                x: Math.min(x1, x2),
                y: Math.min(y1, y2),
                width: Math.abs(x2 - x1),
                height: Math.abs(y2 - y1)
              }
            })()
            : box
          const vb = el.attributes["svg:viewBox"]
          const rawVb = vb === undefined ? undefined : Arr.map(Str.split(/[\s,]+/)(Str.trim(vb)), Number)
          const vbParts = rawVb !== undefined && rawVb.length === 4 && Arr.every(rawVb, Number.isFinite)
            ? rawVb
            : undefined
          const rawSx = vbParts !== undefined && vbParts[2]! > 0 && targetBox.width > 0
            ? Option.getOrElse(Num.divide(targetBox.width, vbParts[2]!), () => 0)
            : 0
          const rawSy = vbParts !== undefined && vbParts[3]! > 0 && targetBox.height > 0
            ? Option.getOrElse(Num.divide(targetBox.height, vbParts[3]!), () => 0)
            : 0
          const validSx = Number.isFinite(rawSx) && rawSx > 0 ? rawSx : 0
          const validSy = Number.isFinite(rawSy) && rawSy > 0 ? rawSy : 0
          const fallbackScale = vbParts !== undefined ? 72 / 2540 : 1
          const sx = validSx > 0 ? validSx : (validSy > 0 ? validSy : fallbackScale)
          const sy = validSy > 0 ? validSy : (validSx > 0 ? validSx : fallbackScale)
          const vx = vbParts?.[0] ?? 0
          const vy = vbParts?.[1] ?? 0
          const fillBox: Rect = vbParts !== undefined
            ? { x: vx, y: vy, width: Math.max(1, vbParts[2]!), height: Math.max(1, vbParts[3]!) }
            : targetBox
          const scaledFillAttr = fill !== undefined && fill._tag !== "None"
            ? paintWith(canvas, "fill", fill, fillBox)
            : ` fill="none"`
          const scaledStroke = stroke === undefined
            ? (el.name === "draw:connector"
              ? ` stroke="#000000" stroke-width="0.75" vector-effect="non-scaling-stroke"`
              : "")
            : `${paintWith(canvas, "stroke", solid(stroke.color), fillBox)} stroke-width="${
              shown(stroke.width)
            }" vector-effect="non-scaling-stroke"${
              stroke.dash ? ` stroke-dasharray="${shown(stroke.width * 4)} ${shown(stroke.width * 2)}"` : ""
            }`
          const connectorStart = el.name === "draw:connector" && el.attributes["svg:d"] !== undefined
            ? /^\s*M\s*(-?\d+(?:\.\d+)?)[,\s]+(-?\d+(?:\.\d+)?)/i.exec(el.attributes["svg:d"])
            : null
          const connectorX1 = toPt(el.attributes["svg:x1"]) ?? targetBox.x
          const connectorY1 = toPt(el.attributes["svg:y1"]) ?? targetBox.y
          const isAbsoluteConnector = connectorStart !== null && (() => {
            const mx = Number(connectorStart[1]) * sx
            const my = Number(connectorStart[2]) * sy
            return Number.isFinite(mx) && Number.isFinite(my) &&
              Math.hypot(mx - connectorX1, my - connectorY1) <
                Math.hypot(mx + targetBox.x - connectorX1, my + targetBox.y - connectorY1)
          })()
          const scaleTf = isAbsoluteConnector
            ? `scale(${shown(sx, 6)} ${shown(sy, 6)})`
            : `translate(${shown(targetBox.x)} ${shown(targetBox.y)}) scale(${shown(sx, 6)} ${
              shown(sy, 6)
            }) translate(${shown(-vx)} ${shown(-vy)})`
          if ((el.name === "draw:path" || el.name === "draw:connector") && el.attributes["svg:d"] !== undefined) {
            const f = el.name === "draw:connector" ? ` fill="none"` : scaledFillAttr
            return wrapTf(
              `<g transform="${scaleTf}"><path${f}${scaledStroke} d="${escaped(el.attributes["svg:d"])}"/></g>`
            )
          }
          const pts = el.attributes["draw:points"]
          if (pts !== undefined) {
            const tag = el.name === "draw:polygon" ? "polygon" : "polyline"
            const f = el.name === "draw:polyline" ? ` fill="none"` : scaledFillAttr
            return wrapTf(`<g transform="${scaleTf}"><${tag}${f}${scaledStroke} points="${escaped(pts)}"/></g>`)
          }
        }

        if (Str.startsWith("draw:")(el.name) || Str.startsWith("dr3d:")(el.name)) {
          canvas.problem(`a shape of kind ${el.name} that cannot be drawn`)
        }
        return ""
      })

    const parts: Array<string> = []
    if (master !== undefined && showMasterObjects) {
      for (const ch of elements(master)) {
        const drawn = yield* drawShape(ch, true)
        parts.push(drawn)
      }
    }
    for (const ch of elements(page)) {
      const drawn = yield* drawShape(ch, false)
      parts.push(drawn)
    }

    const behind = bgFill === undefined || bgFill._tag === "None"
      ? `<rect fill="#ffffff"${rectAttributes(pageRect)}/>`
      : `<rect${paintWith(canvas, "fill", bgFill, pageRect)}${rectAttributes(pageRect)}/>`

    return {
      svg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${shown(width)} ${shown(height)}" width="${
        shown(width * 4 / 3)
      }" height="${shown(height * 4 / 3)}">${canvas.definitions()}${behind}${Arr.join(parts, "")}</svg>`,
      width,
      height,
      problems: canvas.problems()
    }
  })

const drawOdpTable = Effect.fnUntraced(function*(
  pkg: OdfPackage,
  table: Xml.Element,
  box: Rect,
  baseTextProps: Readonly<Record<string, string>>,
  styles: StyleSheet,
  fonts: TextFonts,
  scope: StyleScope,
  budget: SlideBudget,
  canvas: Canvas
) {
  const colWidths: Array<number | undefined> = []
  for (const col of childrenNamed(table, "table:table-column")) {
    const rep = Math.max(1, Number(col.attributes["table:number-columns-repeated"] ?? "1") || 1)
    const st = styles.resolve(col.attributes["table:style-name"], "table-column", scope)
    const cw = toPt(st.tableColumn["style:column-width"])
    for (let i = 0; i < rep && colWidths.length < 200; i++) colWidths.push(cw)
  }

  const rows: Array<{ readonly el: Xml.Element; readonly h: number | undefined }> = []
  for (const row of childrenNamed(table, "table:table-row")) {
    const rep = Math.max(1, Number(row.attributes["table:number-rows-repeated"] ?? "1") || 1)
    const st = styles.resolve(row.attributes["table:style-name"], "table-row", scope)
    const rh = toPt(st.tableRow["style:row-height"])
    for (let i = 0; i < rep && rows.length < 500; i++) rows.push({ el: row, h: rh })
  }
  if (rows.length === 0) return ""

  const colCount = Math.max(
    colWidths.length,
    Arr.reduce(rows, 1, (m, r) => Math.max(m, childrenNamed(r.el, "table:table-cell").length))
  )
  const resolvedCols = Arr.makeBy(colCount, (i) => colWidths[i] ?? box.width / colCount)
  const totalColW = Num.sumAll(resolvedCols)
  const colScale = Option.getOrElse(Num.divide(box.width, totalColW), () => 1)
  const finalCols = Arr.map(resolvedCols, (w) => w * colScale)

  const defaultRowH = box.height / rows.length
  const finalRows = Arr.map(rows, (r) => r.h ?? defaultRowH)

  const out: Array<string> = []
  let cy = box.y
  let hitLimit = false
  for (let r = 0; r < rows.length && !hitLimit; r++) {
    const rowEl = rows[r]!.el
    const rh = finalRows[r]!
    let cx = box.x
    let cIdx = 0
    for (const cell of elements(rowEl)) {
      if (hitLimit) break
      if (cell.name === "table:covered-table-cell") {
        const rep = Math.max(1, Number(cell.attributes["table:number-columns-repeated"] ?? "1") || 1)
        for (let k = 0; k < rep && cIdx < finalCols.length; k++) cx += finalCols[cIdx++]!
        continue
      }
      if (cell.name !== "table:table-cell") continue
      const rep = Math.max(1, Number(cell.attributes["table:number-columns-repeated"] ?? "1") || 1)
      const colSpan = Math.max(1, Number(cell.attributes["table:number-columns-spanned"] ?? "1") || 1)
      const rowSpan = Math.max(1, Number(cell.attributes["table:number-rows-spanned"] ?? "1") || 1)
      const cellStyle = styles.resolve(cell.attributes["table:style-name"], "table-cell", scope)
      const cellBgColor = parseColor(cellStyle.tableCell["fo:background-color"])
      const cellFill = cellBgColor !== undefined
        ? solid(cellBgColor)
        : fillFromGraphic(cellStyle.graphic, styles, pkg, canvas)
      for (let k = 0; k < rep && cIdx < finalCols.length; k++) {
        if (budget.cells <= 0) {
          hitLimit = true
          canvas.problem("a slide with too many table cells")
          break
        }
        budget.cells--
        let cw = 0
        for (let s = 0; s < colSpan && cIdx + s < finalCols.length; s++) cw += finalCols[cIdx + s]!
        let ch = 0
        for (let s = 0; s < rowSpan && r + s < finalRows.length; s++) ch += finalRows[r + s]!
        const cellRect: Rect = { x: cx, y: cy, width: cw, height: ch }
        const fillAttr = cellFill === undefined || cellFill._tag === "None"
          ? ` fill="none"`
          : paintWith(canvas, "fill", cellFill, cellRect)
        out.push(`<rect${fillAttr} stroke="#cccccc" stroke-width="0.5"${rectAttributes(cellRect)}/>`)
        const body = yield* buildOdfTextBody(
          cell,
          { "fo:font-size": "12pt", ...baseTextProps, ...cellStyle.text },
          cellStyle.paragraph,
          cellStyle.graphic,
          styles,
          fonts,
          scope,
          budget,
          canvas
        )
        if (body.paragraphs.length > 0) {
          const drawn = yield* drawText(canvas, body, cellRect, 0)
          out.push(drawn)
        }
        cx += finalCols[cIdx++]!
      }
    }
    cy += rh
  }

  return Arr.join(out, "")
})
