/**
 * Reads a DrawingML `c:chartSpace` XML tree into a rendering-ready model, keeping raw `spPr` and
 * `txPr` elements so the renderer can reuse the slide DrawingML style and text engines directly.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Order from "effect/Order"
import * as Str from "effect/String"
import { elements, ownText } from "../xml.ts"

/** Strips any XML namespace prefix (`c:barChart` -> `barChart`). */
const local = (name: string): string =>
  Str.indexOf(":")(name).pipe(
    Option.match({
      onNone: () => name,
      onSome: (colon) => Str.slice(colon + 1)(name)
    })
  )

/** First direct child with the given local name. */
export const tag = (element: Xml.Element | undefined, name: string): Xml.Element | undefined => {
  if (element === undefined) return undefined
  for (const node of element.children) {
    if (typeof node !== "string" && local(node.name) === name) return node
  }
  return undefined
}

/** All direct children with the given local name. */
export const tags = (element: Xml.Element | undefined, name: string): ReadonlyArray<Xml.Element> => {
  if (element === undefined) return []
  const out: Array<Xml.Element> = []
  for (const node of element.children) {
    if (typeof node !== "string" && local(node.name) === name) out.push(node)
  }
  return out
}

/** Walks a chain of local names from `element`. */
export const walk = (element: Xml.Element | undefined, ...names: ReadonlyArray<string>): Xml.Element | undefined => {
  let at = element
  for (const name of names) {
    at = tag(at, name)
    if (at === undefined) return undefined
  }
  return at
}

const valAttr = (element: Xml.Element | undefined): string | undefined => element?.attributes.val

const boolVal = (element: Xml.Element | undefined): boolean | undefined => {
  if (element === undefined) return undefined
  const v = element.attributes.val
  if (v === undefined) return true
  return v === "1" || v === "true" || v === "on"
}

const numVal = (element: Xml.Element | undefined): number | undefined => {
  const v = valAttr(element)
  if (v === undefined) return undefined
  const n = Number(Str.endsWith("%")(v) ? Str.slice(0, -1)(v) : v)
  return Number.isFinite(n) ? n : undefined
}

export interface ManualLayout {
  readonly layoutTarget?: "inner" | "outer" | undefined
  readonly xMode?: "edge" | "factor" | undefined
  readonly yMode?: "edge" | "factor" | undefined
  readonly wMode?: "edge" | "factor" | undefined
  readonly hMode?: "edge" | "factor" | undefined
  readonly x?: number | undefined
  readonly y?: number | undefined
  readonly w?: number | undefined
  readonly h?: number | undefined
}

const readManualLayout = (layout: Xml.Element | undefined): ManualLayout | undefined => {
  const manual = tag(layout, "manualLayout")
  if (manual === undefined) return undefined
  const target = valAttr(tag(manual, "layoutTarget"))
  const xMode = valAttr(tag(manual, "xMode"))
  const yMode = valAttr(tag(manual, "yMode"))
  const wMode = valAttr(tag(manual, "wMode"))
  const hMode = valAttr(tag(manual, "hMode"))
  return {
    layoutTarget: target === "inner" || target === "outer" ? target : undefined,
    xMode: xMode === "edge" || xMode === "factor" ? xMode : undefined,
    yMode: yMode === "edge" || yMode === "factor" ? yMode : undefined,
    wMode: wMode === "edge" || wMode === "factor" ? wMode : undefined,
    hMode: hMode === "edge" || hMode === "factor" ? hMode : undefined,
    x: numVal(tag(manual, "x")),
    y: numVal(tag(manual, "y")),
    w: numVal(tag(manual, "w")),
    h: numVal(tag(manual, "h"))
  }
}

export interface ChartTitle {
  readonly text?: string | undefined
  readonly rich?: Xml.Element | undefined
  readonly spPr?: Xml.Element | undefined
  readonly txPr?: Xml.Element | undefined
  readonly overlay: boolean
  readonly layout?: ManualLayout | undefined
}

const maxCachePoints = 50_000

const readStringCache = (cache: Xml.Element | undefined): ReadonlyArray<string> => {
  if (cache === undefined) return []
  const pts = tags(cache, "pt")
  let maxIdx = -1
  const entries: Array<readonly [number, string]> = []
  for (const pt of pts) {
    const idx = Number(pt.attributes.idx)
    if (!Number.isInteger(idx) || idx < 0 || idx >= maxCachePoints) continue
    if (idx > maxIdx) maxIdx = idx
    entries.push([idx, ownText(tag(pt, "v"))])
  }
  const declared = numVal(tag(cache, "ptCount"))
  const rawCount = Math.max(maxIdx + 1, declared !== undefined && declared >= 0 ? declared : 0)
  const count = Math.min(rawCount, maxCachePoints)
  const out = count <= 0 ? [] : Arr.makeBy(count, () => "")
  for (const [idx, text] of entries) {
    if (idx < count) out[idx] = text
  }
  return out
}

const readNumCache = (
  cache: Xml.Element | undefined
): { readonly values: ReadonlyArray<number | null>; readonly formatCode?: string | undefined } => {
  if (cache === undefined) return { values: [] }
  const formatCode = ownText(tag(cache, "formatCode")) || undefined
  const pts = tags(cache, "pt")
  let maxIdx = -1
  const entries: Array<readonly [number, number | null]> = []
  for (const pt of pts) {
    const idx = Number(pt.attributes.idx)
    if (!Number.isInteger(idx) || idx < 0 || idx >= maxCachePoints) continue
    if (idx > maxIdx) maxIdx = idx
    const raw = Str.trim(ownText(tag(pt, "v")))
    const n = raw === "" ? Number.NaN : Number(raw)
    entries.push([idx, Number.isFinite(n) ? n : null])
  }
  const declared = numVal(tag(cache, "ptCount"))
  const rawCount = Math.max(maxIdx + 1, declared !== undefined && declared >= 0 ? declared : 0)
  const count = Math.min(rawCount, maxCachePoints)
  const values: Array<number | null> = count <= 0 ? [] : Arr.makeBy(count, () => null)
  for (const [idx, v] of entries) {
    if (idx < count) values[idx] = v
  }
  return { values, formatCode }
}

const readCategories = (
  cat: Xml.Element | undefined
): {
  readonly labels: ReadonlyArray<string>
  readonly numeric?: ReadonlyArray<number | null> | undefined
  readonly formatCode?: string | undefined
} => {
  if (cat === undefined) return { labels: [] }
  const strCache = walk(cat, "strRef", "strCache") ?? tag(cat, "strLit")
  if (strCache !== undefined) return { labels: readStringCache(strCache) }
  const multi = walk(cat, "multiLvlStrRef", "multiLvlStrCache")
  if (multi !== undefined) {
    const levels = Arr.map(tags(multi, "lvl"), (lvl) => readStringCache(lvl))
    const count = Arr.reduce(levels, 0, (m, l) => Math.max(m, l.length))
    // Combine levels from inner (first) to outer (last) with a space
    const labels = count <= 0
      ? []
      : Arr.makeBy(count, (i) =>
        Arr.join(
          Arr.filter(Arr.map(levels, (l) => l[i] ?? ""), (s) => s !== ""),
          " "
        ))
    return { labels }
  }
  const numCache = walk(cat, "numRef", "numCache") ?? tag(cat, "numLit")
  if (numCache !== undefined) {
    const { formatCode, values } = readNumCache(numCache)
    return {
      labels: Arr.map(values, (v) => v === null ? "" : String(v)),
      numeric: values,
      formatCode
    }
  }
  return { labels: [] }
}

const readSeriesName = (tx: Xml.Element | undefined): string => {
  if (tx === undefined) return ""
  const v = tag(tx, "v")
  if (v !== undefined) return ownText(v)
  const strCache = walk(tx, "strRef", "strCache")
  if (strCache !== undefined) return readStringCache(strCache)[0] ?? ""
  return ""
}

const readTitle = (el: Xml.Element | undefined): ChartTitle | undefined => {
  if (el === undefined) return undefined
  const tx = tag(el, "tx")
  const rich = tag(tx, "rich")
  let text: string | undefined
  if (rich === undefined) {
    const strCache = walk(tx, "strRef", "strCache")
    const v = tag(tx, "v")
    const s = strCache !== undefined
      ? Arr.join(readStringCache(strCache), " ")
      : v !== undefined
      ? ownText(v)
      : undefined
    if (s !== undefined && s !== "") text = s
  }
  return {
    text,
    rich,
    spPr: tag(el, "spPr"),
    txPr: tag(el, "txPr"),
    overlay: boolVal(tag(el, "overlay")) ?? false,
    layout: readManualLayout(tag(el, "layout"))
  }
}

export interface MarkerSpec {
  readonly symbol?: string | undefined
  readonly size?: number | undefined
  readonly spPr?: Xml.Element | undefined
}

const readMarker = (el: Xml.Element | undefined): MarkerSpec | undefined => {
  if (el === undefined) return undefined
  return {
    symbol: valAttr(tag(el, "symbol")),
    size: numVal(tag(el, "size")),
    spPr: tag(el, "spPr")
  }
}

export interface DataLabelSpec {
  readonly deleted?: boolean | undefined
  readonly showVal?: boolean | undefined
  readonly showCatName?: boolean | undefined
  readonly showSerName?: boolean | undefined
  readonly showPercent?: boolean | undefined
  readonly showBubbleSize?: boolean | undefined
  readonly showLegendKey?: boolean | undefined
  readonly showLeaderLines?: boolean | undefined
  readonly separator?: string | undefined
  readonly position?: string | undefined
  readonly numFmt?: { readonly formatCode: string; readonly sourceLinked: boolean } | undefined
  readonly spPr?: Xml.Element | undefined
  readonly txPr?: Xml.Element | undefined
  readonly rich?: Xml.Element | undefined
  readonly text?: string | undefined
}

const readNumFmt = (
  el: Xml.Element | undefined
): { readonly formatCode: string; readonly sourceLinked: boolean } | undefined => {
  if (el === undefined) return undefined
  const formatCode = el.attributes.formatCode
  if (formatCode === undefined) return undefined
  const linked = el.attributes.sourceLinked
  return {
    formatCode,
    sourceLinked: linked === undefined ? true : linked === "1" || linked === "true"
  }
}

const readDataLabels = (el: Xml.Element | undefined): DataLabelSpec | undefined => {
  if (el === undefined) return undefined
  const sepEl = tag(el, "separator")
  const tx = tag(el, "tx")
  const rich = tag(tx, "rich")
  let text: string | undefined
  if (rich === undefined && tx !== undefined) {
    const strCache = walk(tx, "strRef", "strCache")
    if (strCache !== undefined) {
      const vals = readStringCache(strCache)
      if (vals.length > 0) text = Arr.join(vals, " ")
    } else {
      const vEl = tag(tx, "v")
      if (vEl !== undefined) text = ownText(vEl)
    }
  }
  return {
    deleted: boolVal(tag(el, "delete")),
    showVal: boolVal(tag(el, "showVal")),
    showCatName: boolVal(tag(el, "showCatName")),
    showSerName: boolVal(tag(el, "showSerName")),
    showPercent: boolVal(tag(el, "showPercent")),
    showBubbleSize: boolVal(tag(el, "showBubbleSize")),
    showLegendKey: boolVal(tag(el, "showLegendKey")),
    showLeaderLines: boolVal(tag(el, "showLeaderLines")),
    separator: sepEl === undefined ? undefined : ownText(sepEl),
    position: valAttr(tag(el, "dLblPos")),
    numFmt: readNumFmt(tag(el, "numFmt")),
    spPr: tag(el, "spPr"),
    txPr: tag(el, "txPr"),
    rich,
    text
  }
}

export interface DataPointSpec {
  readonly idx: number
  readonly spPr?: Xml.Element | undefined
  readonly explosion?: number | undefined
  readonly invertIfNegative?: boolean | undefined
  readonly marker?: MarkerSpec | undefined
}

export interface ChartSeries {
  readonly idx: number
  readonly order: number
  readonly name: string
  readonly categories: ReadonlyArray<string>
  readonly categoryNumeric?: ReadonlyArray<number | null> | undefined
  readonly categoryFormatCode?: string | undefined
  readonly values: ReadonlyArray<number | null>
  readonly valueFormatCode?: string | undefined
  readonly xValues?: ReadonlyArray<number | null> | undefined
  readonly xFormatCode?: string | undefined
  readonly bubbleSizes?: ReadonlyArray<number | null> | undefined
  readonly spPr?: Xml.Element | undefined
  readonly marker?: MarkerSpec | undefined
  readonly smooth?: boolean | undefined
  readonly explosion?: number | undefined
  readonly invertIfNegative: boolean
  readonly points: ReadonlyMap<number, DataPointSpec>
  readonly dLbls?: DataLabelSpec | undefined
  readonly pointLabels: ReadonlyMap<number, DataLabelSpec>
  readonly cellRangeLabels?: ReadonlyArray<string> | undefined
}

const readSeries = (el: Xml.Element, fallbackIdx: number): ChartSeries => {
  const idx = numVal(tag(el, "idx")) ?? fallbackIdx
  const order = numVal(tag(el, "order")) ?? idx
  const name = readSeriesName(tag(el, "tx"))
  const cat = readCategories(tag(el, "cat"))
  const valEl = tag(el, "val") ?? tag(el, "yVal")
  const valCache = walk(valEl, "numRef", "numCache") ?? tag(valEl, "numLit")
  const { formatCode: valueFormatCode, values } = readNumCache(valCache)
  const xValEl = tag(el, "xVal")
  const xNumCache = walk(xValEl, "numRef", "numCache") ?? tag(xValEl, "numLit")
  const xStrCache = xNumCache === undefined ? (walk(xValEl, "strRef", "strCache") ?? tag(xValEl, "strLit")) : undefined
  const xRead = xNumCache !== undefined
    ? readNumCache(xNumCache)
    : xStrCache !== undefined
    ? {
      values: Arr.map(readStringCache(xStrCache), (s, i) => {
        const n = Str.trim(s) === "" ? Number.NaN : Number(s)
        return Number.isFinite(n) ? n : i + 1
      }),
      formatCode: undefined
    }
    : undefined
  const bubbleEl = tag(el, "bubbleSize")
  const bubbleCache = walk(bubbleEl, "numRef", "numCache") ?? tag(bubbleEl, "numLit")
  const bubbleSizes = bubbleCache !== undefined ? readNumCache(bubbleCache).values : undefined

  const points = new Map<number, DataPointSpec>()
  for (const dPt of tags(el, "dPt")) {
    const ptIdx = numVal(tag(dPt, "idx"))
    if (ptIdx === undefined) continue
    points.set(ptIdx, {
      idx: ptIdx,
      spPr: tag(dPt, "spPr"),
      explosion: numVal(tag(dPt, "explosion")),
      invertIfNegative: boolVal(tag(dPt, "invertIfNegative")),
      marker: readMarker(tag(dPt, "marker"))
    })
  }

  const dLblsEl = tag(el, "dLbls")
  const pointLabels = readPointLabels(dLblsEl)

  const extLst = tag(el, "extLst")
  let cellRangeLabels: ReadonlyArray<string> | undefined
  for (const ext of tags(extLst, "ext")) {
    const cache = walk(ext, "datalabelsRange", "dlblRangeCache")
    if (cache !== undefined) {
      cellRangeLabels = readStringCache(cache)
      break
    }
  }

  return {
    idx,
    order,
    name,
    categories: cat.labels,
    categoryNumeric: cat.numeric,
    categoryFormatCode: cat.formatCode,
    values,
    valueFormatCode,
    xValues: xRead?.values,
    xFormatCode: xRead?.formatCode,
    bubbleSizes,
    spPr: tag(el, "spPr"),
    marker: readMarker(tag(el, "marker")),
    smooth: boolVal(tag(el, "smooth")),
    explosion: numVal(tag(el, "explosion")),
    invertIfNegative: boolVal(tag(el, "invertIfNegative")) ?? false,
    points,
    dLbls: readDataLabels(dLblsEl),
    pointLabels,
    cellRangeLabels
  }
}

const readPointLabels = (dLblsEl: Xml.Element | undefined): ReadonlyMap<number, DataLabelSpec> => {
  const pointLabels = new Map<number, DataLabelSpec>()
  for (const dLbl of tags(dLblsEl, "dLbl")) {
    const ptIdx = numVal(tag(dLbl, "idx"))
    const spec = readDataLabels(dLbl)
    if (ptIdx !== undefined && spec !== undefined) pointLabels.set(ptIdx, spec)
  }
  return pointLabels
}

export type PlotKind =
  | "bar"
  | "line"
  | "area"
  | "pie"
  | "doughnut"
  | "scatter"
  | "bubble"
  | "radar"

export interface PlotGroup {
  readonly kind: PlotKind
  readonly is3D: boolean
  readonly barDir: "col" | "bar"
  readonly grouping: "clustered" | "stacked" | "percentStacked" | "standard"
  readonly varyColors: boolean
  readonly gapWidth: number
  readonly overlap: number
  readonly firstSliceAng: number
  readonly holeSize: number
  readonly scatterStyle: string
  readonly radarStyle: string
  readonly bubbleScale: number
  readonly sizeRepresents: "area" | "w"
  readonly showNegBubbles: boolean
  readonly showMarkers: boolean
  readonly smooth: boolean
  readonly series: ReadonlyArray<ChartSeries>
  readonly dLbls?: DataLabelSpec | undefined
  readonly pointLabels: ReadonlyMap<number, DataLabelSpec>
  readonly axIds: ReadonlyArray<string>
}

const plotTagToKind: Readonly<Record<string, readonly [PlotKind, boolean]>> = {
  barChart: ["bar", false],
  bar3DChart: ["bar", true],
  lineChart: ["line", false],
  line3DChart: ["line", true],
  areaChart: ["area", false],
  area3DChart: ["area", true],
  pieChart: ["pie", false],
  pie3DChart: ["pie", true],
  doughnutChart: ["doughnut", false],
  scatterChart: ["scatter", false],
  bubbleChart: ["bubble", false],
  radarChart: ["radar", false]
}

const byOrder = Order.mapInput(Num.Order, (s: ChartSeries) => s.order)

const readPlotGroup = (el: Xml.Element, kind: PlotKind, is3D: boolean): PlotGroup => {
  const dir = valAttr(tag(el, "barDir"))
  const barDir: "col" | "bar" = dir === "bar" ? "bar" : "col"
  const rawGrouping = valAttr(tag(el, "grouping"))
  const grouping: PlotGroup["grouping"] = rawGrouping === "stacked" || rawGrouping === "percentStacked" ||
      rawGrouping === "clustered" || rawGrouping === "standard"
    ? rawGrouping
    : kind === "bar"
    ? "clustered"
    : "standard"
  const isStacked = grouping === "stacked" || grouping === "percentStacked"
  const varyDefault = kind === "pie" || kind === "doughnut"
  const series = Arr.sort(
    Arr.map(tags(el, "ser"), (ser, i) => readSeries(ser, i)),
    byOrder
  )
  const scatterStyle = valAttr(tag(el, "scatterStyle")) ?? "lineMarker"
  const radarStyle = valAttr(tag(el, "radarStyle")) ?? "standard"
  return {
    kind,
    is3D,
    barDir,
    grouping,
    varyColors: boolVal(tag(el, "varyColors")) ?? varyDefault,
    gapWidth: numVal(tag(el, "gapWidth")) ?? 150,
    overlap: numVal(tag(el, "overlap")) ?? (isStacked ? 100 : 0),
    firstSliceAng: numVal(tag(el, "firstSliceAng")) ?? 0,
    holeSize: numVal(tag(el, "holeSize")) ?? (kind === "doughnut" ? 50 : 0),
    scatterStyle,
    radarStyle,
    bubbleScale: numVal(tag(el, "bubbleScale")) ?? 100,
    sizeRepresents: valAttr(tag(el, "sizeRepresents")) === "w" ? "w" : "area",
    showNegBubbles: boolVal(tag(el, "showNegBubbles")) ?? false,
    showMarkers: boolVal(tag(el, "marker")) ?? true,
    smooth: boolVal(tag(el, "smooth")) ?? false,
    series,
    dLbls: readDataLabels(tag(el, "dLbls")),
    pointLabels: readPointLabels(tag(el, "dLbls")),
    axIds: Arr.flatMap(tags(el, "axId"), (ax) => {
      const v = valAttr(ax)
      return v === undefined ? [] : [v]
    })
  }
}

export interface ChartAxis {
  readonly id: string
  readonly kind: "cat" | "val" | "date" | "ser"
  readonly crossAx: string
  readonly pos: "l" | "r" | "b" | "t"
  readonly deleted: boolean
  readonly reversed: boolean
  readonly min?: number | undefined
  readonly max?: number | undefined
  readonly logBase?: number | undefined
  readonly majorUnit?: number | undefined
  readonly minorUnit?: number | undefined
  readonly majorTimeUnit?: "days" | "months" | "years" | undefined
  readonly crosses: "autoZero" | "min" | "max"
  readonly crossesAt?: number | undefined
  readonly crossBetween: "between" | "midCat"
  readonly tickLblPos: "nextTo" | "low" | "high" | "none"
  readonly majorTickMark: "in" | "out" | "cross" | "none"
  readonly minorTickMark: "in" | "out" | "cross" | "none"
  readonly tickLblSkip?: number | undefined
  readonly tickMarkSkip?: number | undefined
  readonly numFmt?: { readonly formatCode: string; readonly sourceLinked: boolean } | undefined
  readonly majorGridlines?: { readonly spPr?: Xml.Element | undefined } | undefined
  readonly minorGridlines?: { readonly spPr?: Xml.Element | undefined } | undefined
  readonly spPr?: Xml.Element | undefined
  readonly txPr?: Xml.Element | undefined
  readonly title?: ChartTitle | undefined
}

const readAxis = (el: Xml.Element, kind: ChartAxis["kind"]): ChartAxis | undefined => {
  const id = valAttr(tag(el, "axId"))
  if (id === undefined) return undefined
  const posVal = valAttr(tag(el, "axPos"))
  const pos: ChartAxis["pos"] = posVal === "l" || posVal === "r" || posVal === "b" || posVal === "t" ? posVal : "b"
  const scaling = tag(el, "scaling")
  const crossesVal = valAttr(tag(el, "crosses"))
  const tickPosVal = valAttr(tag(el, "tickLblPos"))
  const majorTickVal = valAttr(tag(el, "majorTickMark"))
  const minorTickVal = valAttr(tag(el, "minorTickMark"))
  const majorGl = tag(el, "majorGridlines")
  const minorGl = tag(el, "minorGridlines")
  const majorTimeUnitVal = valAttr(tag(el, "majorTimeUnit"))
  return {
    id,
    kind,
    crossAx: valAttr(tag(el, "crossAx")) ?? "",
    pos,
    deleted: boolVal(tag(el, "delete")) ?? false,
    reversed: valAttr(tag(scaling, "orientation")) === "maxMin",
    min: numVal(tag(scaling, "min")),
    max: numVal(tag(scaling, "max")),
    logBase: numVal(tag(scaling, "logBase")),
    majorUnit: numVal(tag(el, "majorUnit")),
    minorUnit: numVal(tag(el, "minorUnit")),
    majorTimeUnit: majorTimeUnitVal === "days" || majorTimeUnitVal === "months" || majorTimeUnitVal === "years"
      ? majorTimeUnitVal
      : undefined,
    crosses: crossesVal === "min" || crossesVal === "max" ? crossesVal : "autoZero",
    crossesAt: numVal(tag(el, "crossesAt")),
    crossBetween: valAttr(tag(el, "crossBetween")) === "midCat" ? "midCat" : "between",
    tickLblPos: tickPosVal === "low" || tickPosVal === "high" || tickPosVal === "none" ? tickPosVal : "nextTo",
    majorTickMark: majorTickVal === "in" || majorTickVal === "cross" || majorTickVal === "none" ? majorTickVal : "out",
    minorTickMark: minorTickVal === "in" || minorTickVal === "out" || minorTickVal === "cross" ? minorTickVal : "none",
    tickLblSkip: numVal(tag(el, "tickLblSkip")),
    tickMarkSkip: numVal(tag(el, "tickMarkSkip")),
    numFmt: readNumFmt(tag(el, "numFmt")),
    majorGridlines: majorGl === undefined ? undefined : { spPr: tag(majorGl, "spPr") },
    minorGridlines: minorGl === undefined ? undefined : { spPr: tag(minorGl, "spPr") },
    spPr: tag(el, "spPr"),
    txPr: tag(el, "txPr"),
    title: readTitle(tag(el, "title"))
  }
}

export interface ChartLegend {
  readonly pos: "b" | "t" | "l" | "r" | "tr"
  readonly overlay: boolean
  readonly layout?: ManualLayout | undefined
  readonly spPr?: Xml.Element | undefined
  readonly txPr?: Xml.Element | undefined
  readonly hiddenEntries: ReadonlySet<number>
}

const readLegend = (el: Xml.Element | undefined): ChartLegend | undefined => {
  if (el === undefined) return undefined
  const posVal = valAttr(tag(el, "legendPos"))
  const pos: ChartLegend["pos"] = posVal === "t" || posVal === "l" || posVal === "r" || posVal === "tr" ? posVal : "b"
  const hiddenEntries = new Set<number>()
  for (const entry of tags(el, "legendEntry")) {
    const idx = numVal(tag(entry, "idx"))
    if (idx !== undefined && boolVal(tag(entry, "delete")) === true) hiddenEntries.add(idx)
  }
  return {
    pos,
    overlay: boolVal(tag(el, "overlay")) ?? false,
    layout: readManualLayout(tag(el, "layout")),
    spPr: tag(el, "spPr"),
    txPr: tag(el, "txPr"),
    hiddenEntries
  }
}

export interface ParsedChart {
  readonly date1904: boolean
  readonly roundedCorners: boolean
  readonly styleId?: number | undefined
  readonly clrMapOvr?: Xml.Element | undefined
  readonly spPr?: Xml.Element | undefined
  readonly txPr?: Xml.Element | undefined
  readonly title?: ChartTitle | undefined
  readonly autoTitleDeleted: boolean
  readonly legend?: ChartLegend | undefined
  readonly dispBlanksAs: "gap" | "zero" | "span"
  readonly plotSpPr?: Xml.Element | undefined
  readonly plotLayout?: ManualLayout | undefined
  readonly plots: ReadonlyArray<PlotGroup>
  readonly unsupportedPlots: ReadonlyArray<string>
  readonly axes: ReadonlyMap<string, ChartAxis>
}

const axisTagToKind: Readonly<Record<string, ChartAxis["kind"]>> = {
  catAx: "cat",
  valAx: "val",
  dateAx: "date",
  serAx: "ser"
}

export const parseChartXml = (root: Xml.Element): ParsedChart | undefined => {
  const chart = tag(root, "chart")
  const plotArea = tag(chart, "plotArea")
  if (chart === undefined || plotArea === undefined) return undefined

  const plots: Array<PlotGroup> = []
  const unsupportedPlots: Array<string> = []
  const axes = new Map<string, ChartAxis>()

  for (const node of elements(plotArea)) {
    const name = local(node.name)
    const mapped = plotTagToKind[name]
    if (mapped !== undefined) {
      plots.push(readPlotGroup(node, mapped[0], mapped[1]))
      continue
    }
    const axKind = axisTagToKind[name]
    if (axKind !== undefined) {
      const axis = readAxis(node, axKind)
      if (axis !== undefined) axes.set(axis.id, axis)
      continue
    }
    if (name !== "layout" && name !== "spPr" && name !== "dTable" && name !== "extLst") {
      unsupportedPlots.push(name)
    }
  }

  const blanks = valAttr(tag(chart, "dispBlanksAs"))
  return {
    date1904: boolVal(tag(root, "date1904")) ?? false,
    roundedCorners: boolVal(tag(root, "roundedCorners")) ?? false,
    styleId: numVal(tag(root, "style")),
    clrMapOvr: tag(root, "clrMapOvr"),
    spPr: tag(root, "spPr"),
    txPr: tag(root, "txPr"),
    title: readTitle(tag(chart, "title")),
    autoTitleDeleted: boolVal(tag(chart, "autoTitleDeleted")) ?? false,
    legend: readLegend(tag(chart, "legend")),
    dispBlanksAs: blanks === "zero" || blanks === "span" ? blanks : "gap",
    plotSpPr: tag(plotArea, "spPr"),
    plotLayout: readManualLayout(tag(plotArea, "layout")),
    plots,
    unsupportedPlots,
    axes
  }
}
