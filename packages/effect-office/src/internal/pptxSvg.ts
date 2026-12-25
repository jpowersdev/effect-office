/**
 * Draws a slide as SVG: its background, what its master and layout put on it, and its own shapes.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import * as Str from "effect/String"
import type { OfficeError } from "../OfficeError.ts"
import * as Opc from "../Opc.ts"
import type { Color } from "./colorGlyphs/paint.ts"
import { resolveAlternates } from "./docxText.ts"
import type { FindFont } from "./render/glyphs.ts"
import { builtInTableStyle } from "./slides/builtInTableStyles.ts"
import { drawChart } from "./slides/chart.ts"
import { colorIn, type Scheme } from "./slides/drawingColor.ts"
import {
  type DrawingContext,
  fillIn,
  isOn,
  linkOf,
  pictureFrom,
  readEffects,
  readLine,
  readPicture,
  referredEffects,
  referredFill,
  referredLine,
  shapeFill
} from "./slides/drawingStyle.ts"
import { fromFontReference, linkFrom, readText, type TextContext } from "./slides/drawingText.ts"
import { withEffects } from "./slides/effect.ts"
import { type Fill, paintWith, type PictureFill, pictureMarkup } from "./slides/fill.ts"
import {
  bodyPropertiesOf,
  drawOutline,
  drawShapeText,
  outlineOf,
  type Outward,
  placed,
  placementOf,
  withinGroup
} from "./slides/shape.ts"
import { escaped, makeCanvas, rectAttributes, shown } from "./slides/svgCanvas.ts"
import { drawTable } from "./slides/table.ts"
import { makeTextFonts, type RegisteredFace } from "./slides/textFont.ts"
import { isKnownWarp } from "./slides/textWarp.ts"
import { child, childrenNamed, descend, descendants, elements, ownText } from "./xml.ts"

export interface SlideDrawing {
  readonly svg: string
  /** In points. */
  readonly width: number
  readonly height: number
  readonly problems: ReadonlyArray<string>
}

/** A slide, layout or master, with the files it links to. */
interface Sheet {
  readonly path: string
  readonly xml: Xml.Element
  readonly shapes: ReadonlyArray<Xml.Element>
  readonly file: DrawingContext["file"]
  readonly link: (id: string) => string | undefined
}

const nonVisual: Readonly<Record<string, string>> = {
  "p:sp": "p:nvSpPr",
  "p:pic": "p:nvPicPr",
  "p:cxnSp": "p:nvCxnSpPr",
  "p:graphicFrame": "p:nvGraphicFramePr",
  "p:grpSp": "p:nvGrpSpPr"
}

const placeholderOf = (shape: Xml.Element): Xml.Element | undefined =>
  descend(shape, nonVisual[shape.name] ?? "", "p:nvPr", "p:ph")

const isHidden = (shape: Xml.Element): boolean =>
  isOn(descend(shape, nonVisual[shape.name] ?? "", "p:cNvPr")?.attributes.hidden) ?? false

const treeOf = (xml: Xml.Element): ReadonlyArray<Xml.Element> => {
  const tree = descend(xml, "p:cSld", "p:spTree")
  return tree === undefined ? [] : elements(tree)
}

const titles: ReadonlyArray<string> = ["title", "ctrTitle"]
const chrome: ReadonlyArray<string> = ["dt", "ftr", "sldNum", "hdr"]

const kindOf = (placeholder: Xml.Element): string => {
  const type = placeholder.attributes.type ?? "obj"
  return titles.includes(type) ? "title" : chrome.includes(type) ? type : "body"
}

/** The placeholder of a layout that a shape on a slide fills. */
const inLayout = (shapes: ReadonlyArray<Xml.Element>, placeholder: Xml.Element): Xml.Element | undefined => {
  const all = Arr.flatMap(shapes, (shape) => {
    const own = placeholderOf(shape)
    return own === undefined ? [] : [{ shape, own }]
  })
  const kind = kindOf(placeholder)
  const same = Arr.filter(all, ({ own }) => kindOf(own) === kind)
  const { idx, type } = placeholder.attributes
  const found = kind !== "body"
    ? same[0]
    : Arr.filter(same, ({ own }) => (own.attributes.idx ?? "0") === (idx ?? "0"))[0] ??
      Arr.filter(same, ({ own }) => (own.attributes.type ?? "obj") === (type ?? "obj"))[0]
  return found?.shape
}

/** The placeholder of a master that one of a layout goes by. */
const inMaster = (shapes: ReadonlyArray<Xml.Element>, placeholder: Xml.Element): Xml.Element | undefined =>
  Arr.filter(shapes, (shape) => {
    const own = placeholderOf(shape)
    return own !== undefined && kindOf(own) === kindOf(placeholder)
  })[0]

/** The parts to read that a presentation does not need for anything else. */
const readOthers = Effect.fnUntraced(function*(pkg: Opc.Package, main: string, sheets: ReadonlyArray<string>) {
  let out = pkg
  const paths = [
    ...Opc.related(pkg, main, "tableStyles"),
    ...Arr.flatMap(sheets, (sheet) => [
      ...Opc.related(pkg, sheet, "chart"),
      ...Opc.related(pkg, sheet, "diagramDrawing"),
      ...Opc.related(pkg, sheet, "diagramData"),
      ...Opc.related(pkg, sheet, "diagramColors"),
      ...Opc.related(pkg, sheet, "themeOverride"),
      ...Opc.related(pkg, sheet, "vmlDrawing")
    ])
  ]
  for (const path of paths) {
    const before = out
    if (!out.parts.has(path)) continue
    out = yield* Opc.parseParts(out, [path]).pipe(Effect.orElseSucceed(() => before))
  }
  return out
})

const renamed = (element: Xml.Element): Xml.Element => ({
  ...element,
  name: Str.startsWith("dsp:")(element.name) ? `p:${Str.slice(4)(element.name)}` : element.name,
  children: Arr.map(element.children, (node) => typeof node === "string" ? node : renamed(node))
})

/** An element with one of its children changed. */
const replaced = (element: Xml.Element, name: string, change: (one: Xml.Element) => Xml.Element): Xml.Element => ({
  ...element,
  children: Arr.map(element.children, (node) => typeof node !== "string" && node.name === name ? change(node) : node)
})

export const drawSlide = (
  source: Opc.Package,
  main: string,
  path: string,
  options: {
    readonly registered: ReadonlyArray<RegisteredFace>
    readonly findFont: FindFont | undefined
    readonly fallbacks: ReadonlyArray<Uint8Array | object>
  }
): Effect.Effect<SlideDrawing, OfficeError> =>
  Effect.gen(function*() {
    const layoutPath = Opc.related(source, path, "slideLayout")[0]
    const masterPath = layoutPath === undefined
      ? Opc.related(source, main, "slideMaster")[0]
      : Opc.related(source, layoutPath, "slideMaster")[0]
    const pkg = yield* readOthers(
      source,
      main,
      Arr.flatMap([path, layoutPath, masterPath], (one) => one === undefined ? [] : [one])
    )
    const canvas = makeCanvas()
    const fonts = yield* makeTextFonts({ ...options, problem: canvas.problem })
    const fileOf = (owner: string): DrawingContext["file"] => {
      const paths = new Map(Arr.map(Opc.relationships(pkg, owner), (link) => [link.id, link.path] as const))
      return (id) => {
        const target = paths.get(id)
        return target === undefined ? undefined : { path: target, bytes: pkg.parts.get(target)?.bytes }
      }
    }
    const sheetOf = (sheetPath: string | undefined): Sheet | undefined => {
      const xml = sheetPath === undefined ? undefined : Opc.getXml(pkg, sheetPath)
      if (sheetPath === undefined || xml === undefined) return undefined
      const links = new Map(
        Arr.map(Opc.externalRelationships(pkg, sheetPath), (link) => [link.id, link.path] as const)
      )
      const shownXml = resolveAlternates(xml)
      return {
        path: sheetPath,
        xml: shownXml,
        shapes: treeOf(shownXml),
        file: fileOf(sheetPath),
        link: (id) => links.get(id)
      }
    }
    const [slide, layout, master] = [sheetOf(path), sheetOf(layoutPath), sheetOf(masterPath)]
    const presentation = Opc.getXml(pkg, main)
    const size = child(presentation, "p:sldSz")?.attributes
    const width = (Number(size?.cx) > 0 ? Number(size?.cx) : 12_192_000) / 12_700
    const height = (Number(size?.cy) > 0 ? Number(size?.cy) : 6_858_000) / 12_700

    const themePath = masterPath === undefined ? undefined : Opc.related(pkg, masterPath, "theme")[0]
    const theme = themePath === undefined ? undefined : child(Opc.getXml(pkg, themePath), "a:themeElements")
    const overridden = Arr.flatMap(
      [path, layoutPath],
      (owner) =>
        owner === undefined ? [] : Arr.flatMap(Opc.related(pkg, owner, "themeOverride"), (override) => {
          const xml = Opc.getXml(pkg, override)
          return xml === undefined ? [] : [xml]
        })
    )[0]
    const themed = (name: string): Xml.Element | undefined => child(overridden, name) ?? child(theme, name)

    const colors = themed("a:clrScheme")
    const mapping = Arr.flatMap([slide, layout], (sheet) => {
      const map = descend(sheet?.xml, "p:clrMapOvr", "a:overrideClrMapping")
      return map === undefined ? [] : [map]
    })[0] ?? child(master?.xml, "p:clrMap")
    const known = new Map<string, Color | undefined>()
    const scheme: Scheme = (name) => {
      if (known.has(name)) return known.get(name)
      const own = mapping?.attributes[name] ??
        ({ tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" } as Record<string, string>)[name] ?? name
      const color = colorIn(child(colors, `a:${own}`), () => undefined)
      known.set(name, color)
      return color
    }

    const fontScheme = themed("a:fontScheme")
    const themeFont = (name: string): string | undefined => {
      const [, weight, script] = /^\+(mj|mn)-(lt|ea|cs)$/.exec(name) ?? []
      const found = descend(
        fontScheme,
        weight === "mj" ? "a:majorFont" : "a:minorFont",
        script === "ea" ? "a:ea" : script === "cs" ? "a:cs" : "a:latin"
      )?.attributes.typeface
      return found === undefined || found === "" ? undefined : found
    }

    const slideNumber = (() => {
      const paths = new Map(Arr.map(Opc.relationships(pkg, main), (link) => [link.id, link.path] as const))
      const list = child(presentation, "p:sldIdLst")
      const all = Arr.map(list === undefined ? [] : elements(list), (one) => paths.get(linkOf(one, "id") ?? ""))
      return all.indexOf(path) + (Number(presentation?.attributes.firstSlideNum ?? 1) || 0)
    })()

    const drawingFor = (sheet: Pick<Sheet, "file">): DrawingContext => ({
      canvas,
      scheme,
      formats: themed("a:fmtScheme"),
      file: sheet.file,
      themeFile: themePath === undefined ? () => undefined : fileOf(themePath),
      groupFill: undefined
    })
    const textFor = (sheet: Pick<Sheet, "link">, drawing: DrawingContext): TextContext => ({
      drawing,
      fonts,
      themeFont,
      link: sheet.link,
      field: (type) => type === "slidenum" ? String(slideNumber) : undefined
    })

    const page = { x: 0, y: 0, width, height }
    const backgroundIn = (sheet: Sheet | undefined): Fill | undefined => {
      const background = descend(sheet?.xml, "p:cSld", "p:bg")
      if (sheet === undefined || background === undefined) return undefined
      const drawing = drawingFor(sheet)
      return fillIn(child(background, "p:bgPr"), drawing) ?? referredFill(child(background, "p:bgRef"), drawing)
    }
    const background = backgroundIn(slide) ?? backgroundIn(layout) ?? backgroundIn(master)

    const defaults = child(presentation, "p:defaultTextStyle")
    const styles = child(master?.xml, "p:txStyles")
    const tableStyles = Arr.flatMap(Opc.related(pkg, main, "tableStyles"), (one) => {
      const xml = Opc.getXml(pkg, one)
      return xml === undefined ? [] : childrenNamed(xml, "a:tblStyle")
    })

    /** Draws the text of a shape; `effects` are those of the shape when the text is all there is of it. */
    const drawShape = Effect.fnUntraced(function*(
      shape: Xml.Element,
      sheet: Sheet,
      context: DrawingContext,
      outward: Outward,
      textPlace: Xml.Element | undefined
    ) {
      const placeholder = placeholderOf(shape)
      const fromLayout = placeholder === undefined || sheet !== slide || layout === undefined
        ? undefined
        : inLayout(layout.shapes, placeholder)
      const fromMaster = placeholder === undefined || master === undefined || sheet === master
        ? undefined
        : inMaster(master.shapes, (fromLayout === undefined ? undefined : placeholderOf(fromLayout)) ?? placeholder)
      const chain = Arr.flatMap(
        [
          { from: shape, context },
          { from: fromLayout, context: layout === undefined ? context : { ...context, file: layout.file } },
          { from: fromMaster, context: master === undefined ? context : { ...context, file: master.file } }
        ],
        ({ context: own, from }) => {
          const properties = child(from, "p:spPr")
          return from === undefined ? [] : [{ from, properties, context: own }]
        }
      )
      const first = <A>(read: (one: (typeof chain)[number]) => A | undefined): A | undefined => {
        for (const one of chain) {
          const value = read(one)
          if (value !== undefined) return value
        }
        return undefined
      }
      const own = first(({ properties }) => placementOf(child(properties, "a:xfrm")))
      if (own === undefined) return ""
      const at = outward(own)
      const geometry = outlineOf(
        first(({ properties }) =>
          child(properties, "a:prstGeom") !== undefined || child(properties, "a:custGeom") !== undefined
            ? properties
            : undefined
        ),
        at
      )
      const styleOf = (from: Xml.Element) => child(from, "p:style")
      const takesBackground = isOn(shape.attributes.useBgFill) === true && background !== undefined
      const fill = takesBackground
        ? background
        // The style of a shape goes before anything its placeholder hands down
        : first(({ context: own, from, properties }) => shapeFill(properties, child(styleOf(from), "a:fillRef"), own))
      const line = readLine(
        Arr.flatMap(chain, ({ context: own, from, properties }) => [
          { element: child(properties, "a:ln"), context: own },
          referredLine(child(styleOf(from), "a:lnRef"), own)
        ])
      )
      const effects = first(({ context: own, from, properties }) =>
        readEffects(child(properties, "a:effectLst"), own) ??
          referredEffects(child(styleOf(from), "a:effectRef"), own)
      )
      // The background shows as it is on the page, and the fill of a group is spread over all of it
      const spread = takesBackground
        ? page
        : child(child(shape, "p:spPr"), "a:grpFill") !== undefined
        ? context.groupBox
        : undefined
      const within = spread === undefined ? undefined : { ...spread, x: spread.x - at.x, y: spread.y - at.y }
      const bevel = first(({ properties }) => child(properties, "a:sp3d"))
      if (bevel !== undefined && Arr.some(elements(bevel), ({ name }) => name === "a:bevelT" || name === "a:bevelB")) {
        canvas.problem("the 3-D look of a shape")
      }
      const isEmpty = (fill === undefined || fill._tag === "None") && line === undefined
      const outline = drawOutline(canvas, geometry, { fill, line, effects, within }, at)
      const picture = child(shape, "p:blipFill")
      const drawnPicture = picture === undefined ? undefined : readPicture(picture, context)
      const image = drawnPicture === undefined ? "" : drawOutline(
        canvas,
        geometry,
        {
          fill: { ...drawnPicture, turnsWithShape: true },
          line,
          effects: isEmpty || line !== undefined ? effects : undefined
        },
        at
      )
      const body = child(shape, "p:txBody")
      let text = ""
      if (body !== undefined && Arr.some(childrenNamed(body, "a:p"), (one) => elements(one).length > 0)) {
        const bodies = Arr.map(chain, ({ from }) => descend(from, "p:txBody", "a:bodyPr"))
        const kind = placeholder === undefined ? undefined : kindOf(placeholder)
        const styled = kind === undefined ? undefined : child(
          styles,
          kind === "title" ? "p:titleStyle" : kind === "body" ? "p:bodyStyle" : "p:otherStyle"
        )
        const read = yield* readText(body, {
          lists: [
            fromFontReference(child(styleOf(shape), "a:fontRef")),
            ...Arr.map(Arr.drop(chain, 1), ({ from }) => descend(from, "p:txBody", "a:lstStyle")),
            styled,
            defaults,
            child(styles, "p:otherStyle")
          ],
          bodies: Arr.drop(bodies, 1)
        }, textFor(sheet, context))
        const warp = Arr.flatMap(bodies, (one) => {
          const found = child(one, "a:prstTxWarp")
          return found === undefined ? [] : [found.attributes.prst ?? "textNoShape"]
        })[0]
        if (warp !== undefined && !isKnownWarp(warp)) canvas.problem("text that is bent to a shape")
        const own = placementOf(textPlace)
        // It is as the text ends up, once the shape is turned and then the text within it
        const room = own === undefined ? undefined : { ...outward({ ...own, turned: 0 }), turned: at.turned }
        text = yield* drawShapeText(
          canvas,
          read,
          bodyPropertiesOf(body),
          room === undefined
            ? geometry
            : { paths: [], text: { x: 0, y: 0, width: room.width, height: room.height } },
          room ?? at,
          isEmpty && picture === undefined ? effects : undefined,
          own?.turned ?? 0
        )
      }
      const link = linkFrom(descend(shape, nonVisual[shape.name] ?? "", "p:cNvPr", "a:hlinkClick"), sheet.link)
      // Text with links of its own keeps them
      return Arr.join(
        Arr.map(
          [placed(`${picture === undefined ? outline : ""}${image}`, at), text],
          (part) =>
            link === undefined || part === "" || Str.includes("<a href=")(part)
              ? part
              : `<a href="${escaped(link)}">${part}</a>`
        ),
        ""
      )
    })

    const drawFrame = Effect.fnUntraced(function*(
      frame: Xml.Element,
      sheet: Sheet,
      context: DrawingContext,
      outward: Outward
    ) {
      const data = descend(frame, "a:graphic", "a:graphicData")
      const placeholder = placeholderOf(frame)
      const own = placementOf(child(frame, "p:xfrm")) ??
        (placeholder === undefined || layout === undefined
          ? undefined
          : placementOf(descend(inLayout(layout.shapes, placeholder), "p:spPr", "a:xfrm")))
      if (data === undefined || own === undefined) return ""
      const at = outward(own)
      const table = child(data, "a:tbl")
      if (table !== undefined) {
        const id = Str.trim(ownText(descend(table, "a:tblPr", "a:tableStyleId")))
        const style = Arr.filter(tableStyles, ({ attributes }) => attributes.styleId === id)[0] ??
          child(child(table, "a:tblPr"), "a:tableStyle") ?? (id === "" ? undefined : builtInTableStyle(id))
        const drawn = yield* drawTable(table, style, [defaults, child(styles, "p:otherStyle")], textFor(sheet, context))
        return placed(drawn.markup, { ...at, turned: 0, flipX: false, flipY: false })
      }
      const diagram = child(data, "dgm:relIds")
      if (diagram !== undefined) {
        const drawing = diagramOf(diagram, sheet)
        // Some programs write a drawing without anything in it
        if (drawing !== undefined && descendants(drawing.xml, "dsp:sp").length > 0) {
          const shapes: Sheet = { ...sheet, file: fileOf(drawing.path), shapes: [] }
          const drawn = yield* drawAll(
            treeInDiagram(drawing.xml, textColorsOf(drawing.data, diagram, sheet)),
            shapes,
            { ...context, file: shapes.file },
            (inner) => outward(withinGroup(own, { x: 0, y: 0, width: own.width, height: own.height })(inner))
          )
          const behind = drawOutline(canvas, outlineOf(undefined, at), {
            fill: fillIn(child(drawing.data, "dgm:bg"), context),
            line: readLine([{ element: child(child(drawing.data, "dgm:whole"), "a:ln"), context }]),
            effects: undefined
          }, at)
          return `${placed(behind, at)}${drawn}`
        }
        canvas.problem("a diagram that the file has no drawing of")
        return ""
      }
      const chartRef = child(data, "c:chart")
      if (chartRef !== undefined) {
        const chartPart = sheet.file(linkOf(chartRef, "id") ?? "")
        const chartXml = chartPart === undefined ? undefined : Opc.getXml(pkg, chartPart.path)
        if (chartXml !== undefined) {
          const chartContext: DrawingContext = { ...context, file: fileOf(chartPart!.path) }
          const drawn = yield* drawChart(
            chartXml,
            { x: 0, y: 0, width: at.width, height: at.height },
            textFor(sheet, chartContext)
          )
          return drawn === "" ? "" : placed(drawn, { ...at, turned: 0, flipX: false, flipY: false })
        }
        canvas.problem("a chart that the file is missing")
        return ""
      }
      if (child(data, "cx:chart") !== undefined) {
        canvas.problem("a chart of a kind that cannot be drawn")
        return ""
      }
      const embedded = descendants(data, "p:pic")[0]
      if (embedded !== undefined) return yield* drawShape(embedded, sheet, context, outward, undefined)
      const older = olderPicture(descendants(data, "p:oleObj")[0]?.attributes.spid, sheet, context)
      if (older === null) return ""
      if (older !== undefined) {
        return placed(pictureMarkup(canvas, older, { x: 0, y: 0, width: at.width, height: at.height }), at)
      }
      canvas.problem("something embedded that the file has no picture of")
      return ""
    })

    /** The shapes of a diagram's drawing, with the colors of their text where the drawing leaves them out. */
    const treeInDiagram = (
      xml: Xml.Element,
      textColors: ReadonlyMap<string, Xml.Element>
    ): ReadonlyArray<Xml.Element> => {
      const tree = child(renamed(resolveAlternates(xml)), "p:spTree")
      return Arr.map(tree === undefined ? [] : elements(tree), (shape) => {
        const color = textColors.get(shape.attributes.modelId ?? "")
        return color === undefined
          ? shape
          : replaced(
            shape,
            "p:style",
            (style) => replaced(style, "a:fontRef", (font) => ({ ...font, children: [color] }))
          )
      })
    }

    /** The colors that the color scheme of a diagram gives the text of each of its shapes. */
    const textColorsOf = (
      data: Xml.Element,
      reference: Xml.Element,
      sheet: Sheet
    ): ReadonlyMap<string, Xml.Element> => {
      const colorsPart = sheet.file(linkOf(reference, "cs") ?? "")
      const list = colorsPart === undefined ? undefined : Opc.getXml(pkg, colorsPart.path)
      const labels = new Map(
        Arr.flatMap(list === undefined ? [] : childrenNamed(list, "dgm:styleLbl"), (label) => {
          const list = child(label, "dgm:txFillClrLst")
          const all = list === undefined ? [] : elements(list)
          return all.length === 0 ? [] : [[label.attributes.name ?? "", all] as const]
        })
      )
      const nodes = child(data, "dgm:ptLst")
      return new Map(
        Arr.flatMap(nodes === undefined ? [] : childrenNamed(nodes, "dgm:pt"), (node) => {
          const { presStyleIdx, presStyleLbl } = child(node, "dgm:prSet")?.attributes ?? {}
          const all = labels.get(presStyleLbl ?? "")
          const color = all?.[(Number(presStyleIdx) || 0) % all.length]
          return color === undefined ? [] : [[node.attributes.modelId ?? "", color] as const]
        })
      )
    }

    /** The picture of something embedded, `null` when it cannot be drawn, which files from PowerPoint 2007 keep in a drawing of an older kind. */
    const olderPicture = (
      id: string | undefined,
      sheet: Sheet,
      context: DrawingContext
    ): PictureFill | null | undefined => {
      if (id === undefined) return undefined
      const name = Str.startsWith("_")(id) ? id : `_x0000_s${id}`
      for (const path of Opc.related(pkg, sheet.path, "vmlDrawing")) {
        const xml = Opc.getXml(pkg, path)
        const shape = xml === undefined
          ? undefined
          : Arr.filter(
            descendants(xml, "v:shape"),
            ({ attributes }) => attributes.id === name || attributes["o:spid"] === name
          )[0]
        const link = shape === undefined ? undefined : descendants(shape, "v:imagedata")[0]?.attributes["o:relid"]
        if (link !== undefined) return pictureFrom(link, { ...context, file: fileOf(path) }) ?? null
      }
      return undefined
    }

    /** The shapes that PowerPoint last laid a diagram out as. */
    const diagramOf = (reference: Xml.Element, sheet: Sheet) => {
      const data = sheet.file(linkOf(reference, "dm") ?? "")
      const xml = data === undefined ? undefined : Opc.getXml(pkg, data.path)
      const link = xml === undefined ? undefined : descendants(xml, "dsp:dataModelExt")[0]?.attributes.relId
      const drawing = link === undefined ? undefined : sheet.file(link)
      const drawingXml = drawing === undefined ? undefined : Opc.getXml(pkg, drawing.path)
      return xml === undefined || drawing === undefined || drawingXml === undefined
        ? undefined
        : { path: drawing.path, xml: drawingXml, data: xml }
    }

    const drawAll = (
      shapes: ReadonlyArray<Xml.Element>,
      sheet: Sheet,
      context: DrawingContext,
      outward: Outward
    ): Effect.Effect<string, OfficeError> =>
      Effect.gen(function*() {
        const out: Array<string> = []
        for (const shape of shapes) {
          if (isHidden(shape) || (sheet !== slide && placeholderOf(shape) !== undefined && sheet.shapes.length > 0)) {
            continue
          }
          switch (shape.name) {
            case "p:sp":
            case "p:pic":
            case "p:cxnSp": {
              const drawn = yield* drawShape(shape, sheet, context, outward, child(shape, "p:txXfrm"))
              out.push(drawn)
              break
            }
            case "p:grpSp": {
              const properties = child(shape, "p:grpSpPr")
              const transform = child(properties, "a:xfrm")
              const groupFill = fillIn(properties, context)
              const own = placementOf(transform)
              const [offset, extent] = [child(transform, "a:chOff"), child(transform, "a:chExt")]
              const inner = offset === undefined || extent === undefined ? undefined : placementOf({
                ...offset,
                attributes: {},
                children: [{ ...offset, name: "a:off" }, { ...extent, name: "a:ext" }]
              })
              const drawn = yield* drawAll(
                elements(shape),
                sheet,
                groupFill === undefined || own === undefined || child(properties, "a:grpFill") !== undefined
                  ? context
                  : { ...context, groupFill, groupBox: outward(own) },
                own === undefined ? outward : (one) => outward(withinGroup(own, inner ?? own)(one))
              )
              const effects = readEffects(child(properties, "a:effectLst"), context)
              out.push(own === undefined ? drawn : withEffects(canvas, drawn, effects, outward(own), 0))
              break
            }
            case "p:graphicFrame": {
              const drawn = yield* drawFrame(shape, sheet, context, outward)
              out.push(drawn)
              break
            }
          }
        }
        return Arr.join(out, "")
      })

    const showsMaster = (sheet: Sheet | undefined): boolean => isOn(sheet?.xml.attributes.showMasterSp) ?? true
    const parts: Array<string> = []
    for (
      const [sheet, isShown] of [
        [master, showsMaster(slide) && showsMaster(layout)],
        [layout, showsMaster(slide)],
        [slide, true]
      ] as const
    ) {
      if (sheet === undefined || !isShown) continue
      const context = drawingFor(sheet)
      const drawn = yield* drawAll(sheet.shapes, sheet, context, (own) => own)
      parts.push(drawn)
      // Buttons, boxes to type in and the like, which the file keeps a picture of
      const controls = descend(sheet.xml, "p:cSld", "p:controls")
      for (const control of controls === undefined ? [] : elements(controls)) {
        const picture = child(control, "p:pic")
        if (picture === undefined) {
          canvas.problem("a control that the file has no picture of")
          continue
        }
        const shownControl = yield* drawShape(picture, sheet, context, (own) => own, undefined)
        parts.push(shownControl)
      }
    }
    const behind = background === undefined || background._tag === "None"
      ? `<rect fill="#ffffff"${rectAttributes(page)}/>`
      : background._tag === "Picture" && background.tile === undefined
      ? `<rect fill="#ffffff"${rectAttributes(page)}/>${pictureMarkup(canvas, background, page)}`
      : `<rect${paintWith(canvas, "fill", background, page)}${rectAttributes(page)}/>`
    const content = Arr.join(parts, "")
    return {
      svg: `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${shown(width)} ${shown(height)}" width="${
        shown(width * 4 / 3)
      }" height="${shown(height * 4 / 3)}">${canvas.definitions()}${behind}${content}</svg>`,
      width,
      height,
      problems: canvas.problems()
    }
  })
