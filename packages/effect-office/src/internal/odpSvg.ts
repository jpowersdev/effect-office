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
import { child, childrenNamed, elements, ownText } from "./xml.ts"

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
  const match = /^\s*(-?[\d.]+)\s*(cm|mm|in|pt|pc|px)?\s*$/i.exec(value)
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

interface StyleSheet {
  readonly resolve: (name: string | undefined, family?: string) => StyleProps
  readonly gradient: (name: string | undefined) => Fill | undefined
  readonly fillImage: (name: string | undefined) => string | undefined
}

const buildStyleSheet = (pkg: OdfPackage): StyleSheet => {
  const stylesXml = pkg.parts.get("styles.xml")?.xml
  const contentXml = pkg.parts.get("content.xml")?.xml

  const rawStyles = new Map<
    string,
    { readonly parent?: string | undefined; readonly family?: string | undefined; readonly props: StyleProps }
  >()
  const defaults = new Map<string, StyleProps>()
  const gradients = new Map<string, Fill>()
  const fillImages = new Map<string, string>()

  const collectContainer = (container: Xml.Element | undefined) => {
    if (container === undefined) return
    for (const el of elements(container)) {
      if (el.name === "style:style") {
        const name = el.attributes["style:name"]
        if (name !== undefined) {
          rawStyles.set(name, {
            parent: el.attributes["style:parent-style-name"],
            family: el.attributes["style:family"],
            props: readStyleProps(el)
          })
        }
      } else if (el.name === "style:default-style") {
        const family = el.attributes["style:family"]
        if (family !== undefined) defaults.set(family, readStyleProps(el))
      } else if (el.name === "draw:gradient") {
        const name = el.attributes["draw:name"]
        const start = parseColor(el.attributes["draw:start-color"])
        const end = parseColor(el.attributes["draw:end-color"])
        if (name !== undefined && start !== undefined && end !== undefined) {
          const rawAngle = Number(el.attributes["draw:angle"] ?? "0")
          const angle = Number.isFinite(rawAngle) ? (90 + rawAngle / 10 + 360) % 360 : 90
          gradients.set(name, {
            _tag: "Linear",
            stops: [{ offset: 0, color: start }, { offset: 1, color: end }],
            angle,
            scaled: true,
            turnsWithShape: false
          })
        }
      } else if (el.name === "draw:fill-image") {
        const name = el.attributes["draw:name"]
        const href = el.attributes["xlink:href"]
        if (name !== undefined && href !== undefined) fillImages.set(name, href)
      }
    }
  }

  collectContainer(child(stylesXml, "office:styles"))
  collectContainer(child(stylesXml, "office:automatic-styles"))
  collectContainer(child(contentXml, "office:automatic-styles"))

  const resolved = new Map<string, StyleProps>()
  const resolveOne = (name: string | undefined, family: string | undefined, depth: number): StyleProps => {
    if (depth > 20) return emptyProps()
    const key = `${family ?? ""}:${name ?? ""}`
    const cached = resolved.get(key)
    if (cached !== undefined) return cached
    const base = family !== undefined ? (defaults.get(family) ?? emptyProps()) : emptyProps()
    if (name === undefined) return base
    const entry = rawStyles.get(name)
    if (entry === undefined) return base
    const parentProps = entry.parent !== undefined
      ? resolveOne(entry.parent, entry.family ?? family, depth + 1)
      : entry.family !== undefined
      ? (defaults.get(entry.family) ?? emptyProps())
      : base
    const out = mergeProps(parentProps, entry.props)
    resolved.set(key, out)
    return out
  }

  return {
    resolve: (name, family) => resolveOne(name, family, 0),
    gradient: (name) => name === undefined ? undefined : gradients.get(name),
    fillImage: (name) => name === undefined ? undefined : fillImages.get(name)
  }
}

/** Parses ODF `draw:transform` (e.g., `rotate (0.5) translate (1cm 2cm)`) into SVG transform string. */
const parseDrawTransform = (raw: string | undefined): string => {
  if (raw === undefined || Str.trim(raw) === "") return ""
  const ops: Array<string> = []
  const re = /(translate|rotate|scale|skewX|skewY|matrix)\s*\(([^)]+)\)/gi
  let match = re.exec(raw)
  while (match !== null) {
    const fn = Str.toLowerCase(match[1]!)
    const parts = Arr.filter(Str.split(/[\s,]+/)(Str.trim(match[2]!)), Str.isNonEmpty)
    if (fn === "translate" && parts.length >= 1) {
      const tx = toPt(parts[0]) ?? 0
      const ty = toPt(parts[1]) ?? 0
      ops.push(`translate(${shown(tx)} ${shown(ty)})`)
    } else if (fn === "rotate" && parts.length >= 1) {
      const rad = Number(parts[0])
      if (Number.isFinite(rad)) ops.push(`rotate(${shown(-rad * 180 / Math.PI)})`)
    } else if (fn === "scale" && parts.length >= 1) {
      const sx = Number(parts[0]) || 1
      const sy = parts[1] !== undefined ? (Number(parts[1]) || 1) : sx
      ops.push(`scale(${shown(sx)} ${shown(sy)})`)
    } else if ((fn === "skewx" || fn === "skewy") && parts.length >= 1) {
      const rad = Number(parts[0])
      if (Number.isFinite(rad)) {
        ops.push(`${fn === "skewx" ? "skewX" : "skewY"}(${shown(rad * 180 / Math.PI)})`)
      }
    } else if (fn === "matrix" && parts.length >= 6) {
      const nums = Arr.map(parts.slice(0, 6), (p) => Number(p) || 0)
      ops.push(`matrix(${Arr.join(Arr.map(nums, (n) => shown(n)), " ")})`)
    }
    match = re.exec(raw)
  }
  return Arr.join(ops, " ")
}

const fillFromGraphic = (props: Readonly<Record<string, string>>, styles: StyleSheet): Fill | undefined => {
  const kind = props["draw:fill"]
  if (kind === "none") return none
  if (kind === "gradient") return styles.gradient(props["draw:fill-gradient-name"])
  if (kind === "solid" || props["draw:fill-color"] !== undefined) {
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
  if (href === undefined) return undefined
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

const buildOdfTextBody = Effect.fnUntraced(function*(
  container: Xml.Element,
  baseTextProps: Readonly<Record<string, string>>,
  baseParaProps: Readonly<Record<string, string>>,
  baseGraphicProps: Readonly<Record<string, string>>,
  styles: StyleSheet,
  fonts: TextFonts
) {
  const paragraphs: Array<TextParagraph> = []

  const collectParagraphs = (
    el: Xml.Element,
    listLevel: number
  ): ReadonlyArray<{ readonly p: Xml.Element; readonly level: number }> => {
    const out: Array<{ readonly p: Xml.Element; readonly level: number }> = []
    for (const ch of elements(el)) {
      if (ch.name === "text:p" || ch.name === "text:h") {
        out.push({ p: ch, level: listLevel })
      } else if (ch.name === "text:list") {
        for (const item of childrenNamed(ch, "text:list-item")) {
          for (const sub of collectParagraphs(item, listLevel + 1)) out.push(sub)
        }
      }
    }
    return out
  }

  const items = collectParagraphs(container, 0)
  for (const { level, p } of items) {
    const pStyle = styles.resolve(p.attributes["text:style-name"], "paragraph")
    const paraProps = { ...baseParaProps, ...pStyle.paragraph }
    const pTextProps = { ...baseTextProps, ...pStyle.text }
    const pieces: Array<TextPiece> = []

    const walkInline = (
      node: Xml.Element,
      inheritedText: Readonly<Record<string, string>>,
      link?: string
    ): Effect.Effect<void, OfficeError> =>
      Effect.gen(function*() {
        for (const ch of node.children) {
          if (typeof ch === "string") {
            if (ch === "") continue
            const resolved = yield* fontForText(fonts, inheritedText)
            pieces.push({
              text: ch,
              fonts: [resolved.font, ...fonts.fallbacks(resolved.bold, resolved.italic)],
              size: resolved.size,
              raised: 0,
              spacing: 0,
              kerned: true,
              look: link === undefined ? resolved.look : { ...resolved.look, link }
            })
          } else if (ch.name === "text:span") {
            const spanStyle = styles.resolve(ch.attributes["text:style-name"], "text")
            yield* walkInline(ch, { ...inheritedText, ...spanStyle.text }, link)
          } else if (ch.name === "text:a") {
            const href = ch.attributes["xlink:href"]
            const safeHref = href !== undefined && /^(https?:|mailto:)/i.test(href) ? href : undefined
            yield* walkInline(ch, inheritedText, safeHref ?? link)
          } else if (ch.name === "text:s") {
            const cnt = Math.max(1, Number(ch.attributes["text:c"] ?? "1") || 1)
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
            const fallback = ownText(ch)
            if (fallback !== "") {
              const resolved = yield* fontForText(fonts, inheritedText)
              pieces.push({
                text: fallback,
                fonts: [resolved.font, ...fonts.fallbacks(resolved.bold, resolved.italic)],
                size: resolved.size,
                raised: 0,
                spacing: 0,
                kerned: true,
                look: resolved.look
              })
            }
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
    const bullet = level > 0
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

    // Default Impress 4:3 page size (28cm x 21cm) if styles.xml does not specify one
    const width = toPt(layoutProps?.["fo:page-width"]) ?? (28 * 72 / 2.54)
    const height = toPt(layoutProps?.["fo:page-height"]) ?? (21 * 72 / 2.54)
    const pageRect: Rect = { x: 0, y: 0, width, height }

    // Background from slide drawing-page style or master page style
    const slideStyle = styles.resolve(page.attributes["draw:style-name"], "drawing-page")
    const masterStyle = styles.resolve(master?.attributes["draw:style-name"], "drawing-page")
    const bgProps = { ...masterStyle.drawingPage, ...slideStyle.drawingPage }
    const bgFill = fillFromGraphic(bgProps, styles)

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

        const presStyle = styles.resolve(el.attributes["presentation:style-name"], "presentation")
        const drawStyle = styles.resolve(el.attributes["draw:style-name"], "graphic")
        const textStyle = styles.resolve(el.attributes["draw:text-style-name"], "paragraph")
        const merged = mergeProps(mergeProps(presStyle, drawStyle), textStyle)
        const presClass = el.attributes["presentation:class"]
        const defaultSize = presClass === "title" || presClass === "subtitle" ? "32pt" : "18pt"
        const textProps = { "fo:font-size": defaultSize, ...merged.text }
        const fill = fillFromGraphic(merged.graphic, styles)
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
            const body = yield* buildOdfTextBody(textBox, textProps, merged.paragraph, merged.graphic, styles, fonts)
            const drawn = yield* drawText(canvas, body, box, 0)
            out.push(drawn)
          }
          const table = child(el, "table:table")
          if (table !== undefined) {
            const drawnTable = yield* drawOdpTable(table, box, textProps, styles, fonts, canvas)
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
          const isFontwork = geom?.attributes["draw:text-path"] === "true"
          if (!isFontwork) {
            const rx = toPt(el.attributes["draw:corner-radius"]) ?? 0
            const round = rx > 0 ? ` rx="${shown(rx)}" ry="${shown(rx)}"` : ""
            out.push(`<rect${fillAttr}${strokeAttr}${rectAttributes(box)}${round}/>`)
          }
          const shapeTextProps = isFontwork && merged.graphic["draw:fill-color"] !== undefined
            ? { ...textProps, "fo:color": merged.graphic["draw:fill-color"] }
            : textProps
          const body = yield* buildOdfTextBody(el, shapeTextProps, merged.paragraph, merged.graphic, styles, fonts)
          if (body.paragraphs.length > 0) {
            const drawn = yield* drawText(canvas, body, box, 0)
            out.push(drawn)
          }
          return wrapTf(Arr.join(out, ""))
        }

        if (el.name === "draw:ellipse" || el.name === "draw:circle") {
          const cx = x + w / 2
          const cy = y + h / 2
          const out = [
            `<ellipse cx="${shown(cx)}" cy="${shown(cy)}" rx="${shown(w / 2)}" ry="${
              shown(h / 2)
            }"${fillAttr}${strokeAttr}/>`
          ]
          const body = yield* buildOdfTextBody(el, textProps, merged.paragraph, merged.graphic, styles, fonts)
          if (body.paragraphs.length > 0) {
            const drawn = yield* drawText(canvas, body, box, 0)
            out.push(drawn)
          }
          return wrapTf(Arr.join(out, ""))
        }

        if (el.name === "draw:line" || el.name === "draw:connector") {
          const x1 = toPt(el.attributes["svg:x1"]) ?? x
          const y1 = toPt(el.attributes["svg:y1"]) ?? y
          const x2 = toPt(el.attributes["svg:x2"]) ?? (x + w)
          const y2 = toPt(el.attributes["svg:y2"]) ?? (y + h)
          const lnStroke = strokeAttr === "" ? ` stroke="#000000" stroke-width="0.75"` : strokeAttr
          return wrapTf(`<line x1="${shown(x1)}" y1="${shown(y1)}" x2="${shown(x2)}" y2="${shown(y2)}"${lnStroke}/>`)
        }

        if (el.name === "draw:polyline" || el.name === "draw:polygon" || el.name === "draw:path") {
          const vb = el.attributes["svg:viewBox"]
          const vbParts = vb === undefined ? undefined : Arr.map(Str.split(/[\s,]+/)(Str.trim(vb)), Number)
          const sx = vbParts !== undefined && vbParts.length === 4 && vbParts[2]! > 0
            ? Option.getOrElse(Num.divide(w, vbParts[2]!), () => 1)
            : 1
          const sy = vbParts !== undefined && vbParts.length === 4 && vbParts[3]! > 0
            ? Option.getOrElse(Num.divide(h, vbParts[3]!), () => 1)
            : 1
          const vx = vbParts?.[0] ?? 0
          const vy = vbParts?.[1] ?? 0
          const scaleTf = `translate(${shown(x)} ${shown(y)}) scale(${shown(sx)} ${shown(sy)}) translate(${
            shown(-vx)
          } ${shown(-vy)})`
          if (el.name === "draw:path" && el.attributes["svg:d"] !== undefined) {
            return wrapTf(
              `<g transform="${scaleTf}"><path${fillAttr}${strokeAttr} d="${escaped(el.attributes["svg:d"])}"/></g>`
            )
          }
          const pts = el.attributes["draw:points"]
          if (pts !== undefined) {
            const tag = el.name === "draw:polygon" ? "polygon" : "polyline"
            const f = el.name === "draw:polyline" ? ` fill="none"` : fillAttr
            return wrapTf(`<g transform="${scaleTf}"><${tag}${f}${strokeAttr} points="${escaped(pts)}"/></g>`)
          }
        }

        return ""
      })

    const parts: Array<string> = []
    if (master !== undefined) {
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
  table: Xml.Element,
  box: Rect,
  baseTextProps: Readonly<Record<string, string>>,
  styles: StyleSheet,
  fonts: TextFonts,
  canvas: Canvas
) {
  const colWidths: Array<number | undefined> = []
  for (const col of childrenNamed(table, "table:table-column")) {
    const rep = Math.max(1, Number(col.attributes["table:number-columns-repeated"] ?? "1") || 1)
    const st = styles.resolve(col.attributes["table:style-name"], "table-column")
    const cw = toPt(st.tableColumn["style:column-width"])
    for (let i = 0; i < rep && colWidths.length < 200; i++) colWidths.push(cw)
  }

  const rows: Array<{ readonly el: Xml.Element; readonly h: number | undefined }> = []
  for (const row of childrenNamed(table, "table:table-row")) {
    const rep = Math.max(1, Number(row.attributes["table:number-rows-repeated"] ?? "1") || 1)
    const st = styles.resolve(row.attributes["table:style-name"], "table-row")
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
  for (let r = 0; r < rows.length; r++) {
    const rowEl = rows[r]!.el
    const rh = finalRows[r]!
    let cx = box.x
    let cIdx = 0
    for (const cell of elements(rowEl)) {
      if (cell.name === "table:covered-table-cell") {
        const rep = Math.max(1, Number(cell.attributes["table:number-columns-repeated"] ?? "1") || 1)
        for (let k = 0; k < rep && cIdx < finalCols.length; k++) cx += finalCols[cIdx++]!
        continue
      }
      if (cell.name !== "table:table-cell") continue
      const rep = Math.max(1, Number(cell.attributes["table:number-columns-repeated"] ?? "1") || 1)
      const colSpan = Math.max(1, Number(cell.attributes["table:number-columns-spanned"] ?? "1") || 1)
      const rowSpan = Math.max(1, Number(cell.attributes["table:number-rows-spanned"] ?? "1") || 1)
      const cellStyle = styles.resolve(cell.attributes["table:style-name"], "table-cell")
      const cellFill = parseColor(cellStyle.tableCell["fo:background-color"])
      for (let k = 0; k < rep && cIdx < finalCols.length; k++) {
        let cw = 0
        for (let s = 0; s < colSpan && cIdx + s < finalCols.length; s++) cw += finalCols[cIdx + s]!
        let ch = 0
        for (let s = 0; s < rowSpan && r + s < finalRows.length; s++) ch += finalRows[r + s]!
        const cellRect: Rect = { x: cx, y: cy, width: cw, height: ch }
        const fillAttr = cellFill === undefined ? ` fill="none"` : paintWith(canvas, "fill", solid(cellFill), cellRect)
        out.push(`<rect${fillAttr} stroke="#cccccc" stroke-width="0.5"${rectAttributes(cellRect)}/>`)
        const body = yield* buildOdfTextBody(
          cell,
          { "fo:font-size": "12pt", ...baseTextProps, ...cellStyle.text },
          cellStyle.paragraph,
          cellStyle.graphic,
          styles,
          fonts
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
