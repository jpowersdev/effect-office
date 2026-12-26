/**
 * Draws a DrawingML chart (`c:chartSpace`) as SVG, reusing the slide style and text engines.
 *
 * @internal
 */
import * as Arr from "effect/Array"
import * as DateTime from "effect/DateTime"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Str from "effect/String"
import type { OfficeError } from "../../OfficeError.ts"
import type { Color } from "../colorGlyphs/paint.ts"
import { formatNumber } from "../numberFormat.ts"
import { Path } from "../render/geometry.ts"
import { child } from "../xml.ts"
import {
  type ChartAxis,
  type ChartSeries,
  type ChartTitle,
  type DataLabelSpec,
  parseChartXml,
  type ParsedChart,
  type PlotGroup
} from "./chartData.ts"
import {
  type AxisScale,
  buildPlainText,
  buildRichText,
  chartGridColor,
  chartScheme,
  computeScale,
  explicitFillColor,
  manualBox,
  measureText,
  normalizeValue,
  seriesColor,
  txPrRotation
} from "./chartLayout.ts"
import { type DrawingContext, fillIn, readEffects, readLine } from "./drawingStyle.ts"
import type { TextContext } from "./drawingText.ts"
import { withEffects } from "./effect.ts"
import { type Fill, mainColor, paintWith, solid } from "./fill.ts"
import { type Line, strokeMarkup } from "./line.ts"
import { type Canvas, pathData, type Rect, rectAttributes, shown } from "./svgCanvas.ts"
import { drawText, type TextBody } from "./textBody.ts"

const defaultLine = (color: Color, width: number): Line => ({
  fill: solid(color),
  width,
  dashes: [],
  cap: "butt",
  join: "round",
  double: false
})

const solidBox = (
  canvas: Canvas,
  rect: Rect,
  fill: Fill | undefined,
  line: Line | undefined,
  rx = 0
): string => {
  const parts: Array<string> = []
  const round = rx > 0 ? ` rx="${shown(rx)}" ry="${shown(rx)}"` : ""
  if (fill !== undefined && fill._tag !== "None") {
    parts.push(`<rect${paintWith(canvas, "fill", fill, rect)}${rectAttributes(rect)}${round}/>`)
  }
  if (line !== undefined && line.fill._tag !== "None" && line.width > 0) {
    if (rx > 0) {
      parts.push(
        `<rect fill="none"${paintWith(canvas, "stroke", line.fill, rect)} stroke-width="${shown(line.width)}"${
          rectAttributes(rect)
        }${round}/>`
      )
    } else {
      const p = new Path()
      p.move(rect.x, rect.y)
      p.line(rect.x + rect.width, rect.y)
      p.line(rect.x + rect.width, rect.y + rect.height)
      p.line(rect.x, rect.y + rect.height)
      p.close()
      parts.push(strokeMarkup(canvas, p, line, rect, 0))
    }
  }
  return Arr.join(parts, "")
}

const lineSegment = (canvas: Canvas, x1: number, y1: number, x2: number, y2: number, line: Line): string => {
  const p = new Path()
  p.move(x1, y1)
  p.line(x2, y2)
  const box: Rect = {
    x: Math.min(x1, x2),
    y: Math.min(y1, y2),
    width: Math.max(1, Math.abs(x2 - x1)),
    height: Math.max(1, Math.abs(y2 - y1))
  }
  return strokeMarkup(canvas, p, line, box, 0)
}

const readSpFill = (
  spPr: Xml.Element | undefined,
  context: DrawingContext,
  fallback: Fill
): Fill => {
  if (spPr === undefined) return fallback
  const found = fillIn(spPr, context)
  return found ?? fallback
}

const readSpLine = (
  spPr: Xml.Element | undefined,
  context: DrawingContext,
  fallback: Line | undefined
): Line | undefined => {
  const ln = child(spPr, "a:ln")
  if (ln === undefined) return fallback
  if (child(ln, "a:noFill") !== undefined) return undefined
  return readLine([{ element: ln, context }]) ?? fallback
}

const resolveSeriesFill = (
  series: ChartSeries,
  pointIdx: number | undefined,
  colorIndex: number,
  context: DrawingContext
): Fill => {
  const dPt = pointIdx === undefined ? undefined : series.points.get(pointIdx)
  const ptFill = dPt?.spPr === undefined ? undefined : fillIn(dPt.spPr, context)
  if (ptFill !== undefined) return ptFill
  const serFill = series.spPr === undefined ? undefined : fillIn(series.spPr, context)
  if (serFill !== undefined) return serFill
  return solid(seriesColor(colorIndex, context.scheme))
}

const resolveSeriesLine = (
  series: ChartSeries,
  pointIdx: number | undefined,
  colorIndex: number,
  context: DrawingContext,
  defaultWidth: number | undefined
): Line | undefined => {
  const dPt = pointIdx === undefined ? undefined : series.points.get(pointIdx)
  const ptLn = child(dPt?.spPr, "a:ln")
  if (ptLn !== undefined) {
    if (child(ptLn, "a:noFill") !== undefined) return undefined
    return readLine([{ element: ptLn, context }])
  }
  const serLn = child(series.spPr, "a:ln")
  if (serLn !== undefined) {
    if (child(serLn, "a:noFill") !== undefined) return undefined
    const parsed = readLine([{ element: serLn, context }])
    if (parsed !== undefined) return parsed
    // A line element with only width/dashes takes the series color
    const color = explicitFillColor(series.spPr, context.scheme) ?? seriesColor(colorIndex, context.scheme)
    const fallbackLn: Xml.Element = {
      name: "a:ln",
      attributes: {},
      children: [
        {
          name: "a:solidFill",
          attributes: {},
          children: [
            {
              name: "a:srgbClr",
              attributes: {
                val: Arr.join(
                  Arr.map(
                    [color.red, color.green, color.blue],
                    (c) => Str.padStart(2, "0")(Math.round(Num.clamp(c, { minimum: 0, maximum: 255 })).toString(16))
                  ),
                  ""
                )
              },
              children: []
            }
          ]
        }
      ]
    }
    return readLine([{ element: serLn, context }, { element: fallbackLn, context }])
  }
  if (defaultWidth === undefined) return undefined
  const color = explicitFillColor(series.spPr, context.scheme) ?? seriesColor(colorIndex, context.scheme)
  return defaultLine(color, defaultWidth)
}

/** Auto marker symbols cycled when `marker/symbol` is `auto` or omitted. */
const autoSymbols: ReadonlyArray<string> = ["circle", "square", "diamond", "triangle", "x", "star", "plus"]

const markerMarkup = (
  canvas: Canvas,
  cx: number,
  cy: number,
  symbol: string,
  sizePt: number,
  fill: Fill,
  line: Line | undefined
): string => {
  if (symbol === "none") return ""
  const r = Math.max(0.5, sizePt / 2)
  const box: Rect = { x: cx - r, y: cy - r, width: r * 2, height: r * 2 }
  const strokeOnly = (p: Path): string => {
    if (line === undefined && fill._tag === "None") return ""
    const stroke = line ?? defaultLine(mainColor(fill) ?? { red: 68, green: 114, blue: 196, alpha: 1 }, 1.5)
    return strokeMarkup(canvas, p, stroke, box, 0)
  }
  const filledPath = (p: Path): string => {
    const d = pathData(p)
    const f = fill._tag === "None" ? "" : `<path${paintWith(canvas, "fill", fill, box)} d="${d}"/>`
    const s = line === undefined ? "" : strokeMarkup(canvas, p, line, box, 0)
    return `${f}${s}`
  }
  switch (symbol) {
    case "circle":
    case "dot": {
      const k = 0.5522847498 * r
      const p = new Path()
      p.move(cx + r, cy)
      p.cubic(cx + r, cy + k, cx + k, cy + r, cx, cy + r)
      p.cubic(cx - k, cy + r, cx - r, cy + k, cx - r, cy)
      p.cubic(cx - r, cy - k, cx - k, cy - r, cx, cy - r)
      p.cubic(cx + k, cy - r, cx + r, cy - k, cx + r, cy)
      p.close()
      return filledPath(p)
    }
    case "square": {
      const p = new Path()
      p.move(cx - r, cy - r)
      p.line(cx + r, cy - r)
      p.line(cx + r, cy + r)
      p.line(cx - r, cy + r)
      p.close()
      return filledPath(p)
    }
    case "diamond": {
      const p = new Path()
      p.move(cx, cy - r)
      p.line(cx + r, cy)
      p.line(cx, cy + r)
      p.line(cx - r, cy)
      p.close()
      return filledPath(p)
    }
    case "triangle": {
      const p = new Path()
      p.move(cx, cy - r)
      p.line(cx + r, cy + r)
      p.line(cx - r, cy + r)
      p.close()
      return filledPath(p)
    }
    case "x": {
      const p = new Path()
      p.move(cx - r, cy - r)
      p.line(cx + r, cy + r)
      p.move(cx + r, cy - r)
      p.line(cx - r, cy + r)
      return strokeOnly(p)
    }
    case "plus": {
      const p = new Path()
      p.move(cx - r, cy)
      p.line(cx + r, cy)
      p.move(cx, cy - r)
      p.line(cx, cy + r)
      return strokeOnly(p)
    }
    case "star": {
      const p = new Path()
      p.move(cx - r, cy - r)
      p.line(cx + r, cy + r)
      p.move(cx + r, cy - r)
      p.line(cx - r, cy + r)
      p.move(cx, cy - r)
      p.line(cx, cy + r)
      return strokeOnly(p)
    }
    case "dash": {
      const p = new Path()
      p.move(cx - r, cy)
      p.line(cx + r, cy)
      return strokeOnly(p)
    }
    default:
      return markerMarkup(canvas, cx, cy, "circle", sizePt, fill, line)
  }
}

/** Builds a polyline or smooth Catmull-Rom cubic Bezier path through `pts`. */
const curvePath = (pts: ReadonlyArray<readonly [number, number]>, smooth: boolean): Path => {
  const p = new Path()
  if (pts.length === 0) return p
  p.move(pts[0]![0], pts[0]![1])
  if (!smooth || pts.length < 3) {
    for (let i = 1; i < pts.length; i++) p.line(pts[i]![0], pts[i]![1])
    return p
  }
  const tension = 1 / 6
  for (let i = 0; i < pts.length - 1; i++) {
    const p0 = pts[Math.max(0, i - 1)]!
    const p1 = pts[i]!
    const p2 = pts[i + 1]!
    const p3 = pts[Math.min(pts.length - 1, i + 2)]!
    const cp1x = p1[0] + (p2[0] - p0[0]) * tension
    const cp1y = p1[1] + (p2[1] - p0[1]) * tension
    const cp2x = p2[0] - (p3[0] - p1[0]) * tension
    const cp2y = p2[1] - (p3[1] - p1[1]) * tension
    p.cubic(cp1x, cp1y, cp2x, cp2y, p2[0], p2[1])
  }
  return p
}

/** Merges chart -> series -> point `DataLabelSpec`. */
const mergeDataLabel = (
  plot: DataLabelSpec | undefined,
  series: DataLabelSpec | undefined,
  point: DataLabelSpec | undefined,
  plotPoint?: DataLabelSpec
): DataLabelSpec | undefined => {
  if (plot === undefined && series === undefined && point === undefined && plotPoint === undefined) return undefined
  const pick = <K extends keyof DataLabelSpec>(key: K): DataLabelSpec[K] =>
    point?.[key] ?? series?.[key] ?? plotPoint?.[key] ?? plot?.[key]
  const txSource = point?.rich !== undefined || point?.text !== undefined
    ? point
    : series?.rich !== undefined || series?.text !== undefined
    ? series
    : plotPoint?.rich !== undefined || plotPoint?.text !== undefined
    ? plotPoint
    : plot
  return {
    deleted: pick("deleted"),
    showVal: pick("showVal"),
    showCatName: pick("showCatName"),
    showSerName: pick("showSerName"),
    showPercent: pick("showPercent"),
    showBubbleSize: pick("showBubbleSize"),
    showLegendKey: pick("showLegendKey"),
    showLeaderLines: pick("showLeaderLines"),
    separator: pick("separator"),
    position: pick("position"),
    numFmt: pick("numFmt"),
    spPr: pick("spPr"),
    txPr: pick("txPr"),
    rich: txSource?.rich,
    text: txSource?.text
  }
}

const formatAxisNumber = (
  value: number,
  axis: ChartAxis | undefined,
  fallbackFormat: string | undefined,
  date1904: boolean
): string => {
  const fmt = axis?.numFmt !== undefined && !axis.numFmt.sourceLinked
    ? axis.numFmt.formatCode
    : fallbackFormat ?? axis?.numFmt?.formatCode ?? "General"
  return formatNumber(value, fmt, date1904)
}

const formatDataLabelText = (
  spec: DataLabelSpec,
  info: {
    readonly seriesName: string
    readonly category: string
    readonly value: number | null
    readonly percent?: number | undefined
    readonly bubbleSize?: number | null | undefined
    readonly valueFormatCode?: string | undefined
    readonly date1904: boolean
  }
): string | undefined => {
  if (spec.deleted === true) return undefined
  if (spec.text !== undefined) return spec.text
  const parts: Array<string> = []
  if (spec.showSerName === true && info.seriesName !== "") parts.push(info.seriesName)
  if (spec.showCatName === true && info.category !== "") parts.push(info.category)
  if (spec.showVal === true && info.value !== null) {
    const code = spec.numFmt !== undefined && !spec.numFmt.sourceLinked
      ? spec.numFmt.formatCode
      : info.valueFormatCode ?? spec.numFmt?.formatCode ?? "General"
    parts.push(formatNumber(info.value, code, info.date1904))
  }
  if (spec.showPercent === true && info.percent !== undefined) {
    const code = spec.numFmt !== undefined && !spec.numFmt.sourceLinked && Str.includes("%")(spec.numFmt.formatCode)
      ? spec.numFmt.formatCode
      : "0%"
    parts.push(formatNumber(info.percent, code, info.date1904))
  }
  if (spec.showBubbleSize === true && info.bubbleSize !== undefined && info.bubbleSize !== null) {
    parts.push(formatNumber(info.bubbleSize, "General", info.date1904))
  }
  if (parts.length === 0) return undefined
  return Arr.join(parts, spec.separator ?? ", ")
}

const formatSeriesCategory = (s: ChartSeries, idx: number, date1904: boolean): string => {
  const numVal = s.categoryNumeric?.[idx]
  if (numVal !== undefined && numVal !== null && Number.isFinite(numVal)) {
    return formatNumber(numVal, s.categoryFormatCode ?? "General", date1904)
  }
  return s.categories[idx] ?? String(idx + 1)
}

const chartLabelContext = (
  textCtx: TextContext,
  spec: DataLabelSpec,
  info: {
    readonly seriesName: string
    readonly category: string
    readonly value: number | null
    readonly percent?: number | undefined
    readonly bubbleSize?: number | null | undefined
    readonly cellRange?: string | undefined
    readonly valueFormatCode?: string | undefined
  },
  date1904: boolean
): TextContext => {
  const valCode = spec.numFmt !== undefined && !spec.numFmt.sourceLinked
    ? spec.numFmt.formatCode
    : info.valueFormatCode ?? spec.numFmt?.formatCode ?? "General"
  const pctCode = spec.numFmt !== undefined && !spec.numFmt.sourceLinked && Str.includes("%")(spec.numFmt.formatCode)
    ? spec.numFmt.formatCode
    : "0%"
  return {
    ...textCtx,
    field: (type) => {
      switch (type) {
        case "VALUE":
          return info.value === null ? "" : formatNumber(info.value, valCode, date1904)
        case "CATEGORYNAME":
          return info.category
        case "SERIESNAME":
          return info.seriesName
        case "PERCENTAGE":
          return info.percent === undefined ? "" : formatNumber(info.percent, pctCode, date1904)
        case "BUBBLESIZE":
          return info.bubbleSize === undefined || info.bubbleSize === null
            ? ""
            : formatNumber(info.bubbleSize, "General", date1904)
        case "CELLRANGE":
          return info.cellRange ?? ""
        default:
          return textCtx.field(type)
      }
    }
  }
}

/** Draws a text body centered at `(cx, cy)`, optionally rotated by `angleDeg` degrees. */
const drawAnchoredText = Effect.fnUntraced(function*(
  canvas: Canvas,
  body: TextBody,
  options: {
    readonly x: number
    readonly y: number
    readonly width: number
    readonly height: number
    readonly anchorX?: "left" | "center" | "right" | undefined
    readonly anchorY?: "top" | "middle" | "bottom" | undefined
    readonly angle?: number | undefined
  }
) {
  const w = Math.max(1, options.width)
  const h = Math.max(1, options.height)
  const ax = options.anchorX ?? "center"
  const ay = options.anchorY ?? "middle"
  const angle = options.angle ?? 0
  if (Math.abs(angle) < 0.01) {
    const bx = ax === "left" ? options.x : ax === "right" ? options.x - w : options.x - w / 2
    const by = ay === "top" ? options.y : ay === "bottom" ? options.y - h : options.y - h / 2
    return yield* drawText(canvas, body, { x: bx, y: by, width: w, height: h }, 0)
  }
  const drawn = yield* drawText(canvas, body, { x: -w / 2, y: -h / 2, width: w, height: h }, angle)
  if (drawn === "") return ""
  const rad = Math.abs(angle) * Math.PI / 180
  const rotW = w * Math.cos(rad) + h * Math.sin(rad)
  const rotH = w * Math.sin(rad) + h * Math.cos(rad)
  const cx = ax === "left" ? options.x + rotW / 2 : ax === "right" ? options.x - rotW / 2 : options.x
  const cy = ay === "top" ? options.y + rotH / 2 : ay === "bottom" ? options.y - rotH / 2 : options.y
  return `<g transform="translate(${shown(cx)} ${shown(cy)}) rotate(${shown(angle)})">${drawn}</g>`
})

/** Collects categories across all series of the given plots. */
const collectCategories = (plots: ReadonlyArray<PlotGroup>): ReadonlyArray<string> => {
  for (const plot of plots) {
    for (const s of plot.series) {
      if (s.categories.length > 0) return s.categories
    }
  }
  const maxLen = Arr.reduce(
    plots,
    0,
    (m, plot) => Arr.reduce(plot.series, m, (sm, s) => Math.max(sm, s.values.length))
  )
  return maxLen <= 0 ? [] : Arr.makeBy(maxLen, (i) => String(i + 1))
}

const clampFinite = (v: number): number => Number.isFinite(v) ? v : (v > 0 ? Number.MAX_VALUE : -Number.MAX_VALUE)

/** Exact Dekker two-product `a * b = hi + lo` (106-bit precision in float64). */
const twoProd = (a: number, b: number): readonly [number, number] => {
  const hi = a * b
  const c = 134217729 // 2^27 + 1
  const ac = c * a
  const aHi = ac - (ac - a)
  const aLo = a - aHi
  const bc = c * b
  const bHi = bc - (bc - b)
  const bLo = b - bHi
  const lo = ((aHi * bHi - hi) + aHi * bLo + aLo * bHi) + aLo * bLo
  return [hi, lo]
}

/** Clips a straight line segment to `[0, 1] x [0, 1]` using exact edge intersections (Cohen-Sutherland). */
const clipUnitSegment = (
  ax: number,
  ay: number,
  bx: number,
  by: number
): readonly [number, number, number, number] | undefined => {
  if (!Number.isFinite(ax) || !Number.isFinite(ay) || !Number.isFinite(bx) || !Number.isFinite(by)) {
    return undefined
  }
  const code = (x: number, y: number): number => (x < 0 ? 1 : x > 1 ? 2 : 0) | (y < 0 ? 4 : y > 1 ? 8 : 0)
  // Power-of-2 scaling is bit-exact (no rounding) and avoids overflow in twoProd
  const mag = Math.max(Math.abs(ax), Math.abs(ay), Math.abs(bx), Math.abs(by))
  const scale = mag > 1 ? 2 ** -Math.min(900, Math.floor(Math.log2(mag))) : 1
  const sx0 = ax * scale
  const sy0 = ay * scale
  const sx1 = bx * scale
  const sy1 = by * scale
  const sdx = sx1 - sx0
  const sdy = sy1 - sy0
  if (!Number.isFinite(sdx) || !Number.isFinite(sdy)) return undefined
  const [pHi, pLo] = twoProd(sx0, sy1)
  const [qHi, qLo] = twoProd(sx1, sy0)
  const cross = ((pHi - qHi) + (pLo - qLo)) / scale
  let x0 = ax
  let y0 = ay
  let x1 = bx
  let y1 = by
  let c0 = code(x0, y0)
  let c1 = code(x1, y1)
  for (let iter = 0; iter < 16; iter++) {
    if ((c0 | c1) === 0) return [x0, y0, x1, y1]
    if ((c0 & c1) !== 0) return undefined
    const out = c0 !== 0 ? c0 : c1
    const use0 = Math.max(Math.abs(x0), Math.abs(y0)) <= Math.max(Math.abs(x1), Math.abs(y1))
    const rx = use0 ? x0 : x1
    const ry = use0 ? y0 : y1
    let nx: number
    let ny: number
    if ((out & 8) !== 0) {
      ny = 1
      nx = sdy === 0 || sdx === 0 ? rx : (cross + sdx) / sdy
    } else if ((out & 4) !== 0) {
      ny = 0
      nx = sdy === 0 || sdx === 0 ? rx : cross / sdy
    } else if ((out & 2) !== 0) {
      nx = 1
      ny = sdx === 0 || sdy === 0 ? ry : (-cross + sdy) / sdx
    } else {
      nx = 0
      ny = sdx === 0 || sdy === 0 ? ry : -cross / sdx
    }
    if (!Number.isFinite(nx) || !Number.isFinite(ny)) return undefined
    if (out === c0) {
      x0 = nx
      y0 = ny
      c0 = code(x0, y0)
    } else {
      x1 = nx
      y1 = ny
      c1 = code(x1, y1)
    }
  }
  return (c0 | c1) === 0 ? [x0, y0, x1, y1] : undefined
}

const scaledShare = (raw: number, total: number, scale: number): number => {
  if (total <= 0) return 0
  return (raw / scale) / total
}

const scaledCatTotals = (
  series: ReadonlyArray<ChartSeries>,
  count: number
): ReadonlyArray<readonly [number, number]> =>
  count <= 0
    ? []
    : Arr.makeBy(count, (i) => {
      let maxAbs = 0
      for (const s of series) {
        const v = s.values[i]
        if (v !== null && v !== undefined && Number.isFinite(v)) {
          const a = Math.abs(v)
          if (a > maxAbs) maxAbs = a
        }
      }
      if (maxAbs === 0) return [0, 1] as const
      let sum = 0
      for (const s of series) {
        const v = s.values[i]
        if (v !== null && v !== undefined && Number.isFinite(v)) sum += Math.abs(v) / maxAbs
      }
      return [sum, maxAbs] as const
    })

/** Computes `[min, max]` of values for all plots sharing `axisId` on their value axis. */
const valueBoundsFor = (
  plots: ReadonlyArray<PlotGroup>,
  axisId: string,
  parsed: ParsedChart
): {
  readonly min: number
  readonly max: number
  readonly forceZero: boolean
  readonly percent: boolean
  readonly stackScale: number
  readonly formatCode?: string | undefined
} => {
  let min = Number.POSITIVE_INFINITY
  let max = Number.NEGATIVE_INFINITY
  let forceZero = false
  let percent = false
  let stackScale = 1
  let formatCode: string | undefined

  const axis = parsed.axes.get(axisId)
  const isLogAxis = axis?.logBase !== undefined && axis.logBase > 1
  const push = (v: number | null | undefined) => {
    if (v === null || v === undefined || !Number.isFinite(v)) return
    if (isLogAxis && v <= 0) return
    if (v < min) min = v
    if (v > max) max = v
  }

  // Pre-pass: check if any stacked plot on this axis would overflow Number.MAX_VALUE
  for (const plot of plots) {
    if (!plot.axIds.includes(axisId) || plot.grouping !== "stacked") continue
    const count = Arr.reduce(plot.series, 0, (m, s) => Math.max(m, s.values.length))
    let needsScale = false
    let maxValAbs = 0
    for (let i = 0; i < count; i++) {
      let pos = 0
      let neg = 0
      for (const s of plot.series) {
        const v = s.values[i]
        if (v === null || v === undefined || !Number.isFinite(v)) continue
        const a = Math.abs(v)
        if (a > maxValAbs) maxValAbs = a
        if (v >= 0) pos += v
        else neg += v
      }
      if (!Number.isFinite(pos) || !Number.isFinite(neg)) needsScale = true
    }
    if (needsScale && maxValAbs > stackScale) stackScale = maxValAbs
  }

  for (const plot of plots) {
    if (!plot.axIds.includes(axisId)) continue
    const axis = parsed.axes.get(axisId)
    if (axis === undefined || axis.kind !== "val") continue

    const isHorizontal = axis.pos === "b" || axis.pos === "t"
    const isScatterX = (plot.kind === "scatter" || plot.kind === "bubble") && isHorizontal
    if (plot.kind === "bar" || plot.kind === "area") forceZero = true
    const otherAxisOpt = Arr.findFirst(plot.axIds, (id) => id !== axisId)
    const otherAxis = otherAxisOpt._tag === "Some" ? parsed.axes.get(otherAxisOpt.value) : undefined
    const otherIsLog = otherAxis?.logBase !== undefined && otherAxis.logBase > 1

    if (isScatterX) {
      for (const s of plot.series) {
        if (formatCode === undefined && s.xFormatCode !== undefined) formatCode = s.xFormatCode
        const len = Math.min(s.xValues?.length ?? s.values.length, s.values.length)
        for (let i = 0; i < len; i++) {
          const rawY = s.values[i]
          const y = (rawY === null || rawY === undefined) && parsed.dispBlanksAs === "zero" ? 0 : rawY
          if (y === null || y === undefined || (otherIsLog && y <= 0)) continue
          if (plot.kind === "bubble" && !plot.showNegBubbles && (s.bubbleSizes?.[i] ?? 1) < 0) continue
          push(s.xValues !== undefined ? s.xValues[i] : i + 1)
        }
      }
      continue
    }

    if (plot.grouping === "percentStacked") {
      percent = true
      push(0)
      const count = Arr.reduce(plot.series, 0, (m, s) => Math.max(m, s.values.length))
      const totals = scaledCatTotals(plot.series, count)
      const signedSplit = plot.kind === "bar"
      for (let i = 0; i < count; i++) {
        const [total, scale] = totals[i]!
        if (total === 0) continue
        let posSum = 0
        let negSum = 0
        let cum = 0
        for (const s of plot.series) {
          const v = s.values[i]
          if (v === null || v === undefined || !Number.isFinite(v)) continue
          const share = (v / scale) / total
          if (signedSplit) {
            if (v >= 0) {
              posSum += share
              if (isLogAxis) push(posSum)
            } else {
              negSum += share
            }
          } else {
            cum += share
            push(cum)
          }
        }
        if (signedSplit) {
          push(posSum)
          push(negSum)
        }
      }
      continue
    }

    if (plot.grouping === "stacked") {
      const count = Arr.reduce(plot.series, 0, (m, s) => Math.max(m, s.values.length))
      const signedSplit = plot.kind === "bar"
      for (let i = 0; i < count; i++) {
        let posSum = 0
        let negSum = 0
        let cum = 0
        for (const s of plot.series) {
          if (formatCode === undefined && s.valueFormatCode !== undefined) formatCode = s.valueFormatCode
          const v = s.values[i]
          if (v === null || v === undefined || !Number.isFinite(v)) continue
          const sv = v / stackScale
          if (signedSplit) {
            if (v >= 0) {
              posSum = clampFinite(posSum + sv)
              if (isLogAxis) push(posSum)
            } else {
              negSum = clampFinite(negSum + sv)
            }
          } else {
            cum = clampFinite(cum + sv)
            push(cum)
          }
        }
        if (signedSplit) {
          push(posSum)
          push(negSum)
        }
      }
      continue
    }

    const plotCatCount = plot.kind === "scatter" || plot.kind === "bubble"
      ? 0
      : Arr.reduce(
        plot.series,
        0,
        (m, s) => Math.max(m, s.categories.length, s.categoryNumeric?.length ?? 0, s.values.length)
      )
    for (const s of plot.series) {
      if (formatCode === undefined && s.valueFormatCode !== undefined) formatCode = s.valueFormatCode
      const isScatterOrBubble = plot.kind === "scatter" || plot.kind === "bubble"
      const len = isScatterOrBubble
        ? Math.min(s.xValues?.length ?? s.values.length, s.values.length)
        : Math.max(s.values.length, plotCatCount)
      for (let i = 0; i < len; i++) {
        const xVal = isScatterOrBubble ? (s.xValues !== undefined ? s.xValues[i] : i + 1) : 1
        const hasX = !isScatterOrBubble ||
          (xVal !== null && xVal !== undefined && (!otherIsLog || xVal > 0))
        if (!hasX) continue
        if (plot.kind === "bubble" && !plot.showNegBubbles && (s.bubbleSizes?.[i] ?? 1) < 0) continue
        const v = s.values[i]
        if (v !== null && v !== undefined) {
          push(v / stackScale)
        } else if (parsed.dispBlanksAs === "zero") {
          push(0)
        }
      }
    }
  }

  if (!Number.isFinite(min) || !Number.isFinite(max)) {
    return { min: 0, max: 1, forceZero: true, percent, stackScale: 1, formatCode }
  }
  return { min, max, forceZero, percent, stackScale, formatCode }
}

/** Polar slice SVG path (pie wedge or doughnut ring sector). */
const slicePath = (
  cx: number,
  cy: number,
  outerR: number,
  innerR: number,
  startDeg: number,
  sweepDeg: number
): Path => {
  const p = new Path()
  const rad = (deg: number) => (deg - 90) * Math.PI / 180
  const pt = (r: number, deg: number): readonly [number, number] => [
    cx + r * Math.cos(rad(deg)),
    cy + r * Math.sin(rad(deg))
  ]
  const arc = (r: number, fromDeg: number, deltaDeg: number, moveFirst: boolean) => {
    const steps = Math.max(1, Math.ceil(Math.abs(deltaDeg) / 45))
    const step = deltaDeg / steps
    for (let i = 0; i < steps; i++) {
      const a0 = rad(fromDeg + i * step)
      const a1 = rad(fromDeg + (i + 1) * step)
      const alpha = (4 / 3) * Math.tan((a1 - a0) / 4)
      const x0 = cx + r * Math.cos(a0)
      const y0 = cy + r * Math.sin(a0)
      const x1 = cx + r * Math.cos(a1)
      const y1 = cy + r * Math.sin(a1)
      if (moveFirst && i === 0) p.move(x0, y0)
      p.cubic(
        x0 - alpha * r * Math.sin(a0),
        y0 + alpha * r * Math.cos(a0),
        x1 + alpha * r * Math.sin(a1),
        y1 - alpha * r * Math.cos(a1),
        x1,
        y1
      )
    }
  }

  if (sweepDeg >= 359.999) {
    arc(outerR, startDeg, 360, true)
    p.close()
    if (innerR > 0.1) {
      arc(innerR, startDeg + 360, -360, true)
      p.close()
    }
    return p
  }

  if (innerR <= 0.1) {
    p.move(cx, cy)
    p.line(...pt(outerR, startDeg))
    arc(outerR, startDeg, sweepDeg, false)
    p.close()
  } else {
    arc(outerR, startDeg, sweepDeg, true)
    p.line(...pt(innerR, startDeg + sweepDeg))
    arc(innerR, startDeg + sweepDeg, -sweepDeg, false)
    p.close()
  }
  return p
}

const resolveMarkerStyle = (
  seriesMarker: ChartSeries["marker"],
  ptMarker: ChartSeries["marker"],
  seriesFill: Fill,
  seriesLine: Line | undefined,
  cIdx: number,
  drawing: DrawingContext
): readonly [Fill, Line | undefined] => {
  const fallbackLine = seriesLine ?? defaultLine(mainColor(seriesFill) ?? seriesColor(cIdx, drawing.scheme), 1.5)
  const mFill = seriesMarker?.spPr !== undefined ? readSpFill(seriesMarker.spPr, drawing, seriesFill) : seriesFill
  const mLine = seriesMarker?.spPr !== undefined ? readSpLine(seriesMarker.spPr, drawing, fallbackLine) : seriesLine
  if (ptMarker?.spPr === undefined) return [mFill, mLine]
  const seriesSuppressesLine = seriesMarker?.spPr !== undefined &&
    child(child(seriesMarker.spPr, "a:ln"), "a:noFill") !== undefined
  return [
    readSpFill(ptMarker.spPr, drawing, mFill),
    readSpLine(ptMarker.spPr, drawing, seriesSuppressesLine ? undefined : (mLine ?? fallbackLine))
  ]
}

const resolveSeriesMarkerSymbol = (plot: PlotGroup, s: ChartSeries, cIdx: number): string | undefined => {
  if (plot.kind === "radar" && plot.radarStyle !== "marker") return undefined
  if (s.marker?.symbol === "none") return undefined
  if (s.marker !== undefined) {
    return s.marker.symbol === undefined || s.marker.symbol === "auto"
      ? autoSymbols[cIdx % autoSymbols.length]!
      : s.marker.symbol
  }
  if (plot.kind === "scatter") {
    const scatterShows = Str.includes("Marker")(plot.scatterStyle) || plot.scatterStyle === "marker"
    return scatterShows ? autoSymbols[cIdx % autoSymbols.length]! : undefined
  }
  if (plot.kind === "radar") return autoSymbols[cIdx % autoSymbols.length]!
  if (plot.kind === "line") return plot.showMarkers ? autoSymbols[cIdx % autoSymbols.length]! : undefined
  return undefined
}

interface LegendEntry {
  readonly label: string
  readonly kind: "box" | "line"
  readonly fill: Fill
  readonly line: Line | undefined
  readonly showLine?: boolean | undefined
  readonly markerSymbol?: string | undefined
  readonly markerSize?: number | undefined
  readonly markerFill?: Fill | undefined
  readonly markerLine?: Line | undefined
}

export const drawChart = (
  chartXml: Xml.Element,
  box: Rect,
  textContext: TextContext
): Effect.Effect<string, OfficeError> =>
  Effect.gen(function*() {
    const { canvas } = textContext.drawing
    const parsed = parseChartXml(chartXml)
    if (parsed === undefined || (parsed.plots.length === 0 && parsed.unsupportedPlots.length > 0)) {
      canvas.problem("a chart of a kind that cannot be drawn")
      return ""
    }
    if (parsed.unsupportedPlots.length > 0) {
      canvas.problem("part of a chart that cannot be drawn")
    }
    if (Arr.some(parsed.plots, (plot) => plot.is3D)) {
      canvas.problem("the 3-D look of a chart")
    }
    if (parsed.plots.length === 0) return ""

    const scheme = chartScheme(parsed.clrMapOvr, textContext.drawing.scheme)
    const drawing: DrawingContext = { ...textContext.drawing, scheme }
    const textCtx: TextContext = { ...textContext, drawing }
    const width = Math.max(1, box.width)
    const height = Math.max(1, box.height)
    const chartRect: Rect = { x: 0, y: 0, width, height }
    const gridColor = chartGridColor(scheme)

    const out: Array<string> = []

    // 1. Chart area background & border
    const chartFill = parsed.spPr === undefined ? undefined : fillIn(parsed.spPr, drawing)
    const chartLine = parsed.spPr === undefined
      ? undefined
      : readSpLine(parsed.spPr, drawing, undefined)
    out.push(solidBox(canvas, chartRect, chartFill, chartLine, parsed.roundedCorners ? 6 : 0))

    // Assign global series color index across all plots
    const seriesColorIndex = new Map<ChartSeries, number>()
    let nextSeriesIdx = 0
    for (const plot of parsed.plots) {
      for (const s of plot.series) seriesColorIndex.set(s, nextSeriesIdx++)
    }

    // 2. Resolve chart title (explicit or auto-title for single series)
    const allSeries = Arr.flatMap(parsed.plots, (p) => p.series)
    const autoTitleText = !parsed.autoTitleDeleted && allSeries.length === 1 && allSeries[0]!.name !== ""
      ? allSeries[0]!.name
      : undefined
    const effectiveTitle: ChartTitle | undefined = parsed.title !== undefined
      ? parsed.title.rich !== undefined || (parsed.title.text !== undefined && parsed.title.text !== "")
        ? parsed.title
        : autoTitleText !== undefined
        ? { ...parsed.title, text: autoTitleText }
        : undefined
      : autoTitleText !== undefined
      ? { text: autoTitleText, overlay: false }
      : undefined

    const titleBody = effectiveTitle === undefined
      ? undefined
      : yield* buildRichText(
        effectiveTitle,
        { size: 14, bold: false, align: "ctr", wrap: true, chartTxPr: parsed.txPr },
        textCtx
      )
    const titleMeasured = titleBody === undefined ? undefined : measureText(titleBody, Math.max(20, width - 24))

    // 3. Build legend entries
    const legendEntries: Array<LegendEntry> = []
    if (parsed.legend !== undefined) {
      const onlyPie = parsed.plots.length === 1 &&
        (parsed.plots[0]!.kind === "pie" || parsed.plots[0]!.kind === "doughnut") &&
        parsed.plots[0]!.varyColors &&
        parsed.plots[0]!.series.length > 0
      if (onlyPie) {
        const s = parsed.plots[0]!.series[0]!
        const count = Math.max(s.categories.length, s.values.length)
        for (let i = 0; i < count; i++) {
          if (parsed.legend.hiddenEntries.has(i)) continue
          legendEntries.push({
            label: formatSeriesCategory(s, i, parsed.date1904) || String(i + 1),
            kind: "box",
            fill: resolveSeriesFill(s, i, i, drawing),
            line: resolveSeriesLine(s, i, i, drawing, undefined)
          })
        }
      } else {
        let entryIdx = 0
        for (const plot of parsed.plots) {
          for (const s of plot.series) {
            const idx = entryIdx++
            if (parsed.legend.hiddenEntries.has(idx)) continue
            const cIdx = seriesColorIndex.get(s) ?? idx
            const isLine = plot.kind === "line" || plot.kind === "scatter" ||
              (plot.kind === "radar" && plot.radarStyle !== "filled")
            const markerSym = isLine ? resolveSeriesMarkerSymbol(plot, s, cIdx) : undefined
            const hasNoFillLine = child(child(s.spPr, "a:ln"), "a:noFill") !== undefined
            const scatterShowsLine = plot.kind === "scatter" && !hasNoFillLine &&
              (Str.includes("line")(plot.scatterStyle) || Str.includes("smooth")(plot.scatterStyle) ||
                child(s.spPr, "a:ln") !== undefined)
            const showLine = plot.kind === "scatter" ? scatterShowsLine : !hasNoFillLine
            const sFill = resolveSeriesFill(s, undefined, cIdx, drawing)
            const sLine = resolveSeriesLine(s, undefined, cIdx, drawing, isLine && showLine ? 2 : undefined)
            const [mFill, mLine] = resolveMarkerStyle(s.marker, undefined, sFill, sLine, cIdx, drawing)
            const mSize = s.marker?.size !== undefined ? Math.min(8, s.marker.size) : 5
            legendEntries.push({
              label: s.name || `Series ${idx + 1}`,
              kind: isLine ? "line" : "box",
              fill: sFill,
              line: sLine,
              showLine,
              markerSymbol: markerSym,
              markerSize: mSize,
              markerFill: mFill,
              markerLine: mLine
            })
          }
        }
      }
    }

    const legendMeasured: Array<
      { readonly entry: LegendEntry; readonly body: TextBody; readonly w: number; readonly h: number }
    > = []
    for (const entry of legendEntries) {
      const body = yield* buildPlainText(
        entry.label,
        { size: 9, align: "l", wrap: false, txPr: parsed.legend?.txPr, chartTxPr: parsed.txPr },
        textCtx
      )
      const m = measureText(body, Math.max(20, width * 0.4))
      legendMeasured.push({ entry, body, w: m.width, h: m.height })
    }

    // 4. Compute available interior rect after title and legend
    const pad = Math.min(12, Math.min(width, height) * 0.04)
    let availLeft = pad
    let availRight = width - pad
    let availTop = pad
    let availBottom = height - pad

    let titleBox: Rect | undefined
    if (effectiveTitle !== undefined && titleMeasured !== undefined) {
      const tw = Num.clamp(titleMeasured.width + 8, { minimum: 20, maximum: Math.max(20, width - pad * 2) })
      const th = Math.max(12, titleMeasured.height + 4)
      const autoTitleBox: Rect = { x: (width - tw) / 2, y: pad, width: tw, height: th }
      titleBox = manualBox(effectiveTitle.layout, width, height, autoTitleBox)
      if (!effectiveTitle.overlay && effectiveTitle.layout === undefined) {
        availTop = titleBox.y + titleBox.height + 6
      }
    }

    const swatchW = 10
    const swatchGap = 4
    const itemGapX = 12
    const itemGapY = 4
    let legendBox: Rect | undefined
    let legendRows: Array<Array<(typeof legendMeasured)[number]>> = []

    if (parsed.legend !== undefined && legendMeasured.length > 0) {
      const pos = parsed.legend.pos
      const horizontal = pos === "b" || pos === "t"
      if (horizontal) {
        const maxRowW = Math.max(40, width - pad * 2)
        let row: Array<(typeof legendMeasured)[number]> = []
        let rowW = 0
        for (const item of legendMeasured) {
          const itemW = swatchW + swatchGap + item.w
          if (row.length > 0 && rowW + itemGapX + itemW > maxRowW) {
            legendRows.push(row)
            row = [item]
            rowW = itemW
          } else {
            row.push(item)
            rowW += (row.length > 1 ? itemGapX : 0) + itemW
          }
        }
        if (row.length > 0) legendRows.push(row)
        const totalH = Arr.reduce(
          legendRows,
          0,
          (sum, r, i) => sum + Arr.reduce(r, 10, (mh, it) => Math.max(mh, it.h)) + (i > 0 ? itemGapY : 0)
        )
        const maxActualW = Arr.reduce(
          legendRows,
          0,
          (mw, r) =>
            Math.max(
              mw,
              Arr.reduce(r, 0, (s, it, i) => s + (i > 0 ? itemGapX : 0) + swatchW + swatchGap + it.w)
            )
        )
        const lw = Math.min(maxRowW, maxActualW + 8)
        const lh = totalH + 6
        const autoBox: Rect = pos === "t"
          ? { x: (width - lw) / 2, y: availTop, width: lw, height: lh }
          : { x: (width - lw) / 2, y: availBottom - lh, width: lw, height: lh }
        legendBox = manualBox(parsed.legend.layout, width, height, autoBox)
        if (!parsed.legend.overlay && parsed.legend.layout === undefined) {
          if (pos === "t") availTop = legendBox.y + legendBox.height + 6
          else availBottom = legendBox.y - 6
        }
      } else {
        legendRows = Arr.map(legendMeasured, (item) => [item])
        const lw = Math.min(
          width * 0.35,
          Arr.reduce(legendMeasured, 20, (mw, it) => Math.max(mw, swatchW + swatchGap + it.w)) + 10
        )
        const lh = Arr.reduce(legendMeasured, 0, (s, it, i) => s + it.h + (i > 0 ? itemGapY : 0)) + 8
        const autoBox: Rect = pos === "l"
          ? { x: availLeft, y: availTop + Math.max(0, (availBottom - availTop - lh) / 2), width: lw, height: lh }
          : pos === "tr"
          ? { x: availRight - lw, y: availTop, width: lw, height: lh }
          : { x: availRight - lw, y: availTop + Math.max(0, (availBottom - availTop - lh) / 2), width: lw, height: lh }
        legendBox = manualBox(parsed.legend.layout, width, height, autoBox)
        if (!parsed.legend.overlay && parsed.legend.layout === undefined) {
          if (pos === "l") availLeft = legendBox.x + legendBox.width + 6
          else availRight = legendBox.x - 6
        }
      }
    }

    // 5. Partition plots into polar (pie/doughnut/radar) vs cartesian
    const isPieOnly = Arr.every(parsed.plots, (p) => p.kind === "pie" || p.kind === "doughnut")
    const isRadarOnly = Arr.every(parsed.plots, (p) => p.kind === "radar")

    if (isPieOnly) {
      const plotRect = manualBox(parsed.plotLayout, width, height, {
        x: availLeft,
        y: availTop,
        width: Math.max(10, availRight - availLeft),
        height: Math.max(10, availBottom - availTop)
      })
      out.push(
        solidBox(
          canvas,
          plotRect,
          parsed.plotSpPr === undefined ? undefined : fillIn(parsed.plotSpPr, drawing),
          readSpLine(parsed.plotSpPr, drawing, undefined)
        )
      )
      const pieMarkup = yield* drawPiePlots(parsed, parsed.plots, plotRect, drawing, textCtx)
      out.push(pieMarkup)
    } else if (isRadarOnly) {
      const plotRect = manualBox(parsed.plotLayout, width, height, {
        x: availLeft,
        y: availTop,
        width: Math.max(10, availRight - availLeft),
        height: Math.max(10, availBottom - availTop)
      })
      out.push(
        solidBox(
          canvas,
          plotRect,
          parsed.plotSpPr === undefined ? undefined : fillIn(parsed.plotSpPr, drawing),
          readSpLine(parsed.plotSpPr, drawing, undefined)
        )
      )
      const radarMarkup = yield* drawRadarPlots(parsed, parsed.plots, plotRect, seriesColorIndex, drawing, textCtx)
      out.push(radarMarkup)
    } else {
      // Cartesian charts (bar, column, line, area, scatter, bubble, and combos)
      const cartesianMarkup = yield* drawCartesianPlots(
        parsed,
        {
          x: availLeft,
          y: availTop,
          width: Math.max(20, availRight - availLeft),
          height: Math.max(20, availBottom - availTop)
        },
        chartRect,
        seriesColorIndex,
        gridColor,
        drawing,
        textCtx
      )
      out.push(cartesianMarkup)
    }

    // 6. Draw chart title (on top if overlay)
    if (effectiveTitle !== undefined && titleBody !== undefined && titleBox !== undefined) {
      out.push(
        solidBox(
          canvas,
          titleBox,
          effectiveTitle.spPr === undefined ? undefined : fillIn(effectiveTitle.spPr, drawing),
          readSpLine(effectiveTitle.spPr, drawing, undefined)
        )
      )
      const drawnTitle = yield* drawText(canvas, titleBody, titleBox, 0)
      out.push(drawnTitle)
    }

    // 7. Draw legend
    if (parsed.legend !== undefined && legendBox !== undefined && legendRows.length > 0) {
      out.push(
        solidBox(
          canvas,
          legendBox,
          parsed.legend.spPr === undefined ? undefined : fillIn(parsed.legend.spPr, drawing),
          readSpLine(parsed.legend.spPr, drawing, undefined)
        )
      )
      const horizontal = parsed.legend.pos === "b" || parsed.legend.pos === "t"
      let cy = legendBox.y + 3
      for (const row of legendRows) {
        const rowH = Arr.reduce(row, 10, (mh, it) => Math.max(mh, it.h))
        const rowW = Arr.reduce(row, 0, (s, it, i) => s + (i > 0 ? itemGapX : 0) + swatchW + swatchGap + it.w)
        let cx = horizontal ? legendBox.x + Math.max(4, (legendBox.width - rowW) / 2) : legendBox.x + 5
        for (const item of row) {
          const midY = cy + rowH / 2
          if (item.entry.kind === "line") {
            if (item.entry.showLine !== false) {
              const ln = item.entry.line ?? defaultLine(mainColor(item.entry.fill) ?? seriesColor(0, scheme), 1.75)
              out.push(lineSegment(canvas, cx, midY, cx + swatchW, midY, ln))
            }
            if (item.entry.markerSymbol !== undefined) {
              out.push(
                markerMarkup(
                  canvas,
                  cx + swatchW / 2,
                  midY,
                  item.entry.markerSymbol,
                  item.entry.markerSize ?? 5,
                  item.entry.markerFill ?? item.entry.fill,
                  item.entry.markerLine
                )
              )
            }
          } else {
            const sw = 7
            const swatchRect: Rect = { x: cx + (swatchW - sw) / 2, y: midY - sw / 2, width: sw, height: sw }
            out.push(solidBox(canvas, swatchRect, item.entry.fill, item.entry.line))
          }
          const textBox: Rect = {
            x: cx + swatchW + swatchGap,
            y: cy,
            width: Num.clamp(item.w + 4, {
              minimum: 4,
              maximum: Math.max(4, legendBox.x + legendBox.width - (cx + swatchW + swatchGap))
            }),
            height: rowH
          }
          const drawnEntry = yield* drawText(canvas, item.body, textBox, 0)
          out.push(drawnEntry)
          cx += swatchW + swatchGap + item.w + itemGapX
        }
        cy += rowH + itemGapY
      }
    }

    return Arr.join(out, "")
  })

/** Renders pie and doughnut charts. */
const drawPiePlots = Effect.fnUntraced(function*(
  parsed: ParsedChart,
  plots: ReadonlyArray<PlotGroup>,
  plotRect: Rect,
  drawing: DrawingContext,
  textCtx: TextContext
) {
  const { canvas } = drawing
  const out: Array<string> = []
  const plot = plots[0]
  if (plot === undefined || plot.series.length === 0) return ""

  // Check if any data labels are outside so we leave margin
  const hasOutside = Arr.some(plot.series, (s) => {
    const merged = mergeDataLabel(plot.dLbls, s.dLbls, undefined)
    if (merged === undefined || merged.deleted === true) return false
    const any = merged.showVal || merged.showCatName || merged.showSerName || merged.showPercent
    return any === true &&
      (merged.position === "outEnd" || merged.position === "bestFit" || merged.position === undefined)
  })
  const maxExplosion = Arr.reduce(plot.series, 0, (m, s) => {
    let e = Math.max(m, s.explosion ?? 0)
    for (const pt of s.points.values()) e = Math.max(e, pt.explosion ?? 0)
    return e
  })
  const explodeFrac = Math.min(0.35, maxExplosion / 100)
  const margin = (hasOutside ? 22 : 6) + Math.min(plotRect.width, plotRect.height) * explodeFrac * 0.25
  const cx = plotRect.x + plotRect.width / 2
  const cy = plotRect.y + plotRect.height / 2
  const outerR = Math.max(8, Math.min(plotRect.width, plotRect.height) / 2 - margin)
  const holeFrac = plot.kind === "doughnut" ? Num.clamp(plot.holeSize, { minimum: 10, maximum: 90 }) / 100 : 0
  const ringCount = plot.kind === "doughnut" ? Math.max(1, plot.series.length) : 1
  const ringThickness = (outerR * (1 - holeFrac)) / ringCount

  const labelDraws: Array<() => Effect.Effect<string, OfficeError>> = []

  for (let sIdx = 0; sIdx < (plot.kind === "doughnut" ? plot.series.length : 1); sIdx++) {
    const s = plot.series[sIdx]!
    const innerR = outerR * holeFrac + sIdx * ringThickness
    const ringOuterR = innerR + ringThickness
    let maxPos = 0
    for (const v of s.values) {
      if (v !== null && v > maxPos) maxPos = v
    }
    if (maxPos <= 0) continue
    const total = Arr.reduce(s.values, 0, (sum, v) => sum + (v !== null && v > 0 ? v / maxPos : 0))
    if (total <= 0) continue

    let angle = plot.firstSliceAng
    const bgBorder = defaultLine(drawing.scheme("bg1") ?? { red: 255, green: 255, blue: 255, alpha: 1 }, 1)

    for (let i = 0; i < s.values.length; i++) {
      const v = s.values[i]
      if (v === null || v === undefined || v <= 0) continue
      const share = (v / maxPos) / total
      const sweep = share * 360
      const midDeg = angle + sweep / 2
      const midRad = (midDeg - 90) * Math.PI / 180
      const pt = s.points.get(i)
      const exp = (pt?.explosion ?? s.explosion ?? 0) / 100 * outerR * 0.3
      const sx = cx + Math.cos(midRad) * exp
      const sy = cy + Math.sin(midRad) * exp

      const fill = resolveSeriesFill(s, i, plot.varyColors ? i : sIdx, drawing)
      const explicitLine = resolveSeriesLine(s, i, plot.varyColors ? i : sIdx, drawing, undefined)
      const ptLn = child(pt?.spPr, "a:ln")
      const noBorder = ptLn !== undefined
        ? child(ptLn, "a:noFill") !== undefined
        : child(child(s.spPr, "a:ln"), "a:noFill") !== undefined
      const sliceLine = noBorder ? undefined : explicitLine ?? (s.values.length > 1 ? bgBorder : undefined)
      const path = slicePath(sx, sy, ringOuterR, innerR, angle, sweep)
      const d = pathData(path)
      const sliceBox: Rect = { x: sx - ringOuterR, y: sy - ringOuterR, width: ringOuterR * 2, height: ringOuterR * 2 }
      const effects = readEffects(child(pt?.spPr ?? s.spPr, "a:effectLst"), drawing)
      const shapeMarkup = `${
        fill._tag === "None" ? "" : `<path${paintWith(canvas, "fill", fill, sliceBox)} d="${d}"/>`
      }${sliceLine === undefined ? "" : strokeMarkup(canvas, path, sliceLine, sliceBox, 0)}`
      out.push(withEffects(canvas, shapeMarkup, effects, sliceBox, 0))

      const lblSpec = mergeDataLabel(plot.dLbls, s.dLbls, s.pointLabels.get(i), plot.pointLabels.get(i))
      if (lblSpec !== undefined && lblSpec.deleted !== true) {
        const catText = formatSeriesCategory(s, i, parsed.date1904)
        const labelText = lblSpec.rich !== undefined
          ? undefined
          : formatDataLabelText(lblSpec, {
            seriesName: s.name,
            category: catText,
            value: v,
            percent: share,
            valueFormatCode: s.valueFormatCode,
            date1904: parsed.date1904
          })
        if (labelText !== undefined || lblSpec.rich !== undefined) {
          const pos = lblSpec.position ?? "bestFit"
          const isOutside = pos === "outEnd" || (pos === "bestFit" && sweep < 25)
          const labelR = pos === "ctr"
            ? (innerR + ringOuterR) * 0.5
            : isOutside
            ? ringOuterR + 12
            : innerR + (ringOuterR - innerR) * 0.65
          const lx = sx + Math.cos(midRad) * labelR
          const ly = sy + Math.sin(midRad) * labelR
          const anchorX = isOutside
            ? Math.cos(midRad) > 0.25 ? "left" : Math.cos(midRad) < -0.25 ? "right" : "center"
            : "center"
          const labelCtx = chartLabelContext(
            textCtx,
            lblSpec,
            {
              seriesName: s.name,
              category: catText,
              value: v,
              percent: share,
              cellRange: s.cellRangeLabels?.[i],
              valueFormatCode: s.valueFormatCode
            },
            parsed.date1904
          )
          labelDraws.push(() =>
            Effect.gen(function*() {
              const body = lblSpec.rich !== undefined
                ? yield* buildRichText(
                  { rich: lblSpec.rich, txPr: lblSpec.txPr },
                  { size: 9, align: "ctr", wrap: false, chartTxPr: parsed.txPr },
                  labelCtx
                )
                : yield* buildPlainText(
                  labelText!,
                  { size: 9, align: "ctr", wrap: false, txPr: lblSpec.txPr, chartTxPr: parsed.txPr },
                  textCtx
                )
              if (body === undefined) return ""
              const m = measureText(body)
              const leader = isOutside && lblSpec.showLeaderLines !== false
                ? lineSegment(
                  canvas,
                  sx + Math.cos(midRad) * ringOuterR,
                  sy + Math.sin(midRad) * ringOuterR,
                  sx + Math.cos(midRad) * (ringOuterR + 9),
                  sy + Math.sin(midRad) * (ringOuterR + 9),
                  defaultLine(chartGridColor(drawing.scheme), 0.75)
                )
                : ""
              const drawn = yield* drawAnchoredText(canvas, body, {
                x: lx,
                y: ly,
                width: m.width + 4,
                height: m.height + 2,
                anchorX,
                anchorY: "middle"
              })
              return `${leader}${drawn}`
            })
          )
        }
      }

      angle += sweep
    }
  }

  for (const drawLbl of labelDraws) {
    const drawnLbl = yield* drawLbl()
    out.push(drawnLbl)
  }
  return Arr.join(out, "")
})

/** Renders radar charts (`standard`, `marker`, `filled`). */
const drawRadarPlots = Effect.fnUntraced(function*(
  parsed: ParsedChart,
  plots: ReadonlyArray<PlotGroup>,
  plotRect: Rect,
  seriesColorIndex: ReadonlyMap<ChartSeries, number>,
  drawing: DrawingContext,
  textCtx: TextContext
) {
  const { canvas } = drawing
  const out: Array<string> = []
  const categories = collectCategories(plots)
  const n = Math.max(
    categories.length,
    Arr.reduce(plots, 0, (m, p) => Arr.reduce(p.series, m, (sm, s) => Math.max(sm, s.values.length)))
  )
  if (n < 3) return ""

  const catAxis = Arr.findFirst(
    [...parsed.axes.values()],
    (a) => a.kind !== "val" && Arr.some(plots, (p) => Arr.contains(p.axIds, a.id))
  ).pipe((o) => (o._tag === "Some" ? o.value : undefined))
  const valAxis = Arr.findFirst([...parsed.axes.values()], (a) => a.kind === "val").pipe((o) =>
    o._tag === "Some" ? o.value : undefined
  )
  const bounds = valAxis !== undefined
    ? valueBoundsFor(plots, valAxis.id, parsed)
    : { min: 0, max: 1, forceZero: true, percent: false, formatCode: undefined }
  const scale = computeScale({
    dataMin: bounds.min,
    dataMax: bounds.max,
    axis: valAxis,
    forceZero: true
  })

  const labelPad = 24
  const cx = plotRect.x + plotRect.width / 2
  const cy = plotRect.y + plotRect.height / 2
  const radius = Math.max(12, Math.min(plotRect.width, plotRect.height) / 2 - labelPad)
  const dir = catAxis?.reversed === true ? -1 : 1
  const angleOf = (i: number) => dir * (i / n) * Math.PI * 2 - Math.PI / 2
  const defaultGrid = defaultLine(chartGridColor(drawing.scheme), 0.75)
  const valGridLine = valAxis?.majorGridlines !== undefined
    ? readSpLine(valAxis.majorGridlines.spPr, drawing, defaultGrid)
    : defaultGrid
  const catGridLine = catAxis?.majorGridlines !== undefined
    ? readSpLine(catAxis.majorGridlines.spPr, drawing, defaultGrid)
    : defaultGrid

  // Web gridlines
  if (valGridLine !== undefined) {
    for (const tick of scale.ticks) {
      const r = normalizeValue(tick, scale) * radius
      if (r <= 0.5) continue
      const p = new Path()
      for (let i = 0; i < n; i++) {
        const a = angleOf(i)
        const px = cx + Math.cos(a) * r
        const py = cy + Math.sin(a) * r
        if (i === 0) p.move(px, py)
        else p.line(px, py)
      }
      p.close()
      out.push(strokeMarkup(canvas, p, valGridLine, plotRect, 0))
    }
  }

  // Spokes + category labels
  const catSeries = Arr.findFirst(
    Arr.flatMap(plots, (p) => p.series),
    (s) => s.categories.length > 0 || (s.categoryNumeric?.length ?? 0) > 0
  ).pipe((o) => (o._tag === "Some" ? o.value : undefined))
  const showCatLabels = catAxis?.deleted !== true && catAxis?.tickLblPos !== "none"
  for (let i = 0; i < n; i++) {
    const a = angleOf(i)
    if (catGridLine !== undefined) {
      out.push(lineSegment(canvas, cx, cy, cx + Math.cos(a) * radius, cy + Math.sin(a) * radius, catGridLine))
    }
    if (!showCatLabels) continue
    const numCat = catSeries?.categoryNumeric?.[i]
    const cat = numCat !== undefined && numCat !== null && Number.isFinite(numCat)
      ? formatAxisNumber(numCat, catAxis, catSeries?.categoryFormatCode, parsed.date1904)
      : categories[i] ?? String(i + 1)
    if (cat !== "") {
      const body = yield* buildPlainText(cat, { size: 9, align: "ctr", chartTxPr: parsed.txPr }, textCtx)
      const m = measureText(body)
      const lx = cx + Math.cos(a) * (radius + 10)
      const ly = cy + Math.sin(a) * (radius + 10)
      const anchorX = Math.cos(a) > 0.25 ? "left" : Math.cos(a) < -0.25 ? "right" : "center"
      const drawnCat = yield* drawAnchoredText(canvas, body, {
        x: lx,
        y: ly,
        width: m.width + 4,
        height: m.height + 2,
        anchorX
      })
      out.push(drawnCat)
    }
  }

  // Value-axis tick labels along the 12 o'clock spoke
  const radarValueLabels: Array<string> = []
  if (valAxis?.deleted !== true && valAxis?.tickLblPos !== "none") {
    for (const tick of scale.ticks) {
      const r = normalizeValue(tick, scale) * radius
      const label = formatAxisNumber(tick, valAxis, bounds.formatCode, parsed.date1904)
      if (label === "") continue
      const body = yield* buildPlainText(
        label,
        { size: 8, align: "r", txPr: valAxis?.txPr, chartTxPr: parsed.txPr },
        textCtx
      )
      const m = measureText(body)
      const drawnTick = yield* drawAnchoredText(canvas, body, {
        x: cx - 4,
        y: cy - r,
        width: m.width + 4,
        height: m.height + 2,
        anchorX: "right",
        anchorY: "middle"
      })
      radarValueLabels.push(drawnTick)
    }
  }

  // Series polygons
  const radarDataLabels: Array<string> = []
  for (const plot of plots) {
    for (const s of plot.series) {
      const cIdx = seriesColorIndex.get(s) ?? 0
      const fill = resolveSeriesFill(s, undefined, cIdx, drawing)
      const line = resolveSeriesLine(s, undefined, cIdx, drawing, plot.radarStyle === "filled" ? undefined : 2)
      const p = new Path()
      const pts: Array<readonly [number, number] | undefined> = []
      const populated: Array<readonly [number, number]> = []
      for (let i = 0; i < n; i++) {
        const rawV = s.values[i]
        const v = (rawV === null || rawV === undefined)
          ? (parsed.dispBlanksAs === "zero" ? 0 : undefined)
          : rawV
        if (v === undefined) {
          pts.push(undefined)
          continue
        }
        const r = Num.clamp(normalizeValue(v, scale), { minimum: 0, maximum: 1 }) * radius
        const a = angleOf(i)
        const px = cx + Math.cos(a) * r
        const py = cy + Math.sin(a) * r
        pts.push([px, py])
        populated.push([px, py])
      }
      const hasGaps = parsed.dispBlanksAs === "gap" && populated.length < n
      if (hasGaps) {
        // Draw contiguous runs around the circle (including wrap-around from n-1 to 0)
        const firstGap = pts.indexOf(undefined)
        let started = false
        for (let step = 0; step < n; step++) {
          const idx = (firstGap + 1 + step) % n
          const pt = pts[idx]
          if (pt === undefined) {
            started = false
          } else if (!started) {
            p.move(pt[0], pt[1])
            started = true
          } else {
            p.line(pt[0], pt[1])
          }
        }
      } else if (populated.length > 0) {
        p.move(populated[0]![0], populated[0]![1])
        for (let i = 1; i < populated.length; i++) p.line(populated[i]![0], populated[i]![1])
        if (populated.length >= 2) p.close()
      }
      if (plot.radarStyle === "filled" && fill._tag !== "None" && populated.length >= 3) {
        const fillPath = new Path()
        fillPath.move(populated[0]![0], populated[0]![1])
        for (let i = 1; i < populated.length; i++) fillPath.line(populated[i]![0], populated[i]![1])
        fillPath.close()
        out.push(`<path${paintWith(canvas, "fill", fill, plotRect)} d="${pathData(fillPath)}"/>`)
      }
      if (line !== undefined && populated.length >= 2) out.push(strokeMarkup(canvas, p, line, plotRect, 0))
      if (plot.radarStyle === "marker") {
        const sym = s.marker?.symbol === "none"
          ? "none"
          : s.marker?.symbol === "auto" || s.marker?.symbol === undefined
          ? autoSymbols[cIdx % autoSymbols.length]!
          : s.marker.symbol
        const mSize = s.marker?.size ?? 5
        for (let i = 0; i < pts.length; i++) {
          const pt = pts[i]
          if (pt === undefined) continue
          const [px, py] = pt
          const dPt = s.points.get(i)
          const ptSym = dPt?.marker?.symbol ?? sym
          if (ptSym === "none") continue
          const resolvedSym = ptSym === "auto" ? autoSymbols[cIdx % autoSymbols.length]! : ptSym
          const [pFill, pLine] = resolveMarkerStyle(s.marker, dPt?.marker, fill, line, cIdx, drawing)
          out.push(markerMarkup(canvas, px, py, resolvedSym, dPt?.marker?.size ?? mSize, pFill, pLine))
        }
      }
      for (let i = 0; i < pts.length; i++) {
        const pt = pts[i]
        if (pt === undefined) continue
        const lblSpec = mergeDataLabel(plot.dLbls, s.dLbls, s.pointLabels.get(i), plot.pointLabels.get(i))
        if (lblSpec === undefined || lblSpec.deleted === true) continue
        const rawV = s.values[i]
        const v = (rawV === null || rawV === undefined) ? (parsed.dispBlanksAs === "zero" ? 0 : null) : rawV
        const numCat = s.categoryNumeric?.[i] ?? catSeries?.categoryNumeric?.[i]
        const catText = numCat !== undefined && numCat !== null && Number.isFinite(numCat)
          ? formatAxisNumber(numCat, catAxis, s.categoryFormatCode ?? catSeries?.categoryFormatCode, parsed.date1904)
          : s.categories[i] ?? categories[i] ?? String(i + 1)
        const labelText = lblSpec.rich !== undefined
          ? undefined
          : formatDataLabelText(lblSpec, {
            seriesName: s.name,
            category: catText,
            value: v,
            valueFormatCode: s.valueFormatCode,
            date1904: parsed.date1904
          })
        if (labelText === undefined && lblSpec.rich === undefined) continue
        const labelCtx = chartLabelContext(
          textCtx,
          lblSpec,
          {
            seriesName: s.name,
            category: catText,
            value: v,
            cellRange: s.cellRangeLabels?.[i],
            valueFormatCode: s.valueFormatCode
          },
          parsed.date1904
        )
        const body = lblSpec.rich !== undefined
          ? yield* buildRichText(
            { rich: lblSpec.rich, txPr: lblSpec.txPr },
            { size: 9, align: "ctr", wrap: false, chartTxPr: parsed.txPr },
            labelCtx
          )
          : yield* buildPlainText(
            labelText!,
            { size: 9, align: "ctr", wrap: false, txPr: lblSpec.txPr, chartTxPr: parsed.txPr },
            textCtx
          )
        if (body === undefined) continue
        const m = measureText(body)
        const drawnLbl = yield* drawAnchoredText(canvas, body, {
          x: pt[0],
          y: pt[1] - 6,
          width: m.width + 4,
          height: m.height + 2,
          anchorX: "center",
          anchorY: "bottom"
        })
        radarDataLabels.push(drawnLbl)
      }
    }
  }

  for (const vl of radarValueLabels) out.push(vl)
  for (const dl of radarDataLabels) out.push(dl)
  return Arr.join(out, "")
})

/** Renders cartesian charts (bar, column, line, area, scatter, bubble, and combos). */
const drawCartesianPlots = Effect.fnUntraced(function*(
  parsed: ParsedChart,
  avail: Rect,
  chartRect: Rect,
  seriesColorIndex: ReadonlyMap<ChartSeries, number>,
  gridColor: Color,
  drawing: DrawingContext,
  textCtx: TextContext
) {
  const { canvas } = drawing
  const out: Array<string> = []
  const plots = parsed.plots
  const categories = collectCategories(plots)

  // Compute numeric scales for all value axes
  const scales = new Map<string, AxisScale>()
  const formatByAxis = new Map<string, string | undefined>()
  const stackScaleByAxis = new Map<string, number>()
  for (const [id, axis] of parsed.axes) {
    if (axis.kind !== "val") continue
    const bounds = valueBoundsFor(plots, id, parsed)
    stackScaleByAxis.set(id, bounds.stackScale)
    scales.set(
      id,
      computeScale({
        dataMin: bounds.min,
        dataMax: bounds.max,
        axis: bounds.stackScale > 1
          ? {
            ...axis,
            min: axis.min === undefined ? undefined : axis.min / bounds.stackScale,
            max: axis.max === undefined ? undefined : axis.max / bounds.stackScale,
            majorUnit: axis.majorUnit === undefined ? undefined : axis.majorUnit / bounds.stackScale
          }
          : axis,
        forceZero: bounds.forceZero,
        percent: bounds.percent
      })
    )
    formatByAxis.set(id, bounds.percent ? "0%" : bounds.formatCode)
  }

  // Classify axes by side (l, r, b, t) and measure their labels + titles for plot area margins
  const axesList = [...parsed.axes.values()]
  const axisTitleBodies = new Map<string, { readonly body: TextBody; readonly w: number; readonly h: number }>()
  const axisTickLabels = new Map<
    string,
    ReadonlyArray<{ readonly label: string; readonly body: TextBody; readonly w: number; readonly h: number }>
  >()

  let marginL = 6
  let marginR = 6
  let marginT = 6
  let marginB = 6

  const hasCat = (s: ChartSeries): boolean =>
    s.categories.length > 0 || (s.categoryNumeric !== undefined && s.categoryNumeric.length > 0)
  const globalCatSource: ChartSeries | undefined = (() => {
    const found = Arr.findFirst(Arr.flatMap(plots, (p) => p.series), hasCat)
    return found._tag === "Some" ? found.value : undefined
  })()
  const catSourceForAxis = (axisId: string | undefined): ChartSeries | undefined => {
    if (axisId !== undefined) {
      const scopedPlots = Arr.filter(plots, (p) => p.axIds.includes(axisId))
      if (scopedPlots.length > 0) {
        const scoped = Arr.findFirst(Arr.flatMap(scopedPlots, (p) => p.series), hasCat)
        return scoped._tag === "Some" ? scoped.value : undefined
      }
    }
    return globalCatSource
  }
  const catCountForAxis = (axisId: string): number => {
    const scopedPlots = Arr.filter(plots, (p) => p.axIds.includes(axisId))
    const src = catSourceForAxis(axisId)
    const catLen = src !== undefined ? Math.max(src.categories.length, src.categoryNumeric?.length ?? 0) : 0
    const valLen = Arr.reduce(
      scopedPlots.length > 0 ? scopedPlots : plots,
      0,
      (m, p) => Arr.reduce(p.series, m, (sm, s) => Math.max(sm, s.values.length))
    )
    return Math.max(catLen, valLen, scopedPlots.length === 0 ? categories.length : 0)
  }
  const formatCategory = (i: number, axis: ChartAxis | undefined, series?: ChartSeries): string => {
    const src = series !== undefined && hasCat(series) ? series : catSourceForAxis(axis?.id)
    if (
      src !== undefined &&
      src.categoryNumeric !== undefined &&
      (axis?.kind === "date" || axis?.numFmt !== undefined || src.categoryFormatCode !== undefined)
    ) {
      const v = src.categoryNumeric[i]
      if (v !== null && v !== undefined) {
        return formatAxisNumber(v, axis, src.categoryFormatCode, parsed.date1904)
      }
    }
    if (src !== undefined && src.categories[i] !== undefined) return src.categories[i]!
    const hasScopedPlot = axis !== undefined && Arr.some(plots, (p) => p.axIds.includes(axis.id))
    return hasScopedPlot ? String(i + 1) : (categories[i] ?? String(i + 1))
  }

  const dateRangeByAxis = new Map<string, { readonly min: number; readonly max: number }>()
  for (const axis of axesList) {
    if (axis.kind !== "date") continue
    let dataMin = Infinity
    let dataMax = -Infinity
    const scopedPlots = Arr.filter(plots, (p) => p.axIds.includes(axis.id))
    const srcPlots = scopedPlots.length > 0 ? scopedPlots : plots
    for (const p of srcPlots) {
      for (const s of p.series) {
        if (s.categoryNumeric === undefined) continue
        for (const v of s.categoryNumeric) {
          if (v !== null && Number.isFinite(v)) {
            if (v < dataMin) dataMin = v
            if (v > dataMax) dataMax = v
          }
        }
      }
    }
    const dMin = axis.min !== undefined && Number.isFinite(axis.min) ? axis.min : dataMin
    const dMax = axis.max !== undefined && Number.isFinite(axis.max) ? axis.max : dataMax
    if (Number.isFinite(dMin) && Number.isFinite(dMax) && dMax > dMin) {
      dateRangeByAxis.set(axis.id, { min: dMin, max: dMax })
    }
  }

  const dateAxisTicks = (
    axis: ChartAxis,
    dateRange: { readonly min: number; readonly max: number },
    crossBetween: "between" | "midCat"
  ): ReadonlyArray<{ readonly frac: number; readonly serial: number }> => {
    const outTicks: Array<{ readonly frac: number; readonly serial: number }> = []
    const span = dateRange.max - dateRange.min
    const halfSpan = dateRange.max * 0.5 - dateRange.min * 0.5
    const slots = crossBetween === "midCat" ? span : span + 1
    if (
      (axis.majorTimeUnit === "months" || axis.majorTimeUnit === "years") &&
      Number.isFinite(slots) && slots > 0 &&
      Math.abs(dateRange.min) < 1e7 && Math.abs(dateRange.max) < 1e7
    ) {
      const epochMs = parsed.date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30)
      const serialToYmd = (serial: number): readonly [number, number, number] => {
        const s = Math.round(serial)
        if (!parsed.date1904 && s === 60) return [1900, 1, 29]
        const adj = !parsed.date1904 && s < 60 ? s + 1 : s
        const p = DateTime.toPartsUtc(DateTime.makeUnsafe(epochMs + adj * 86_400_000))
        return [p.year, p.month - 1, p.day]
      }
      const ymdToSerial = (y: number, m: number, d: number): number => {
        if (!parsed.date1904 && y === 1900 && m === 1 && d === 29) return 60
        const raw = (Date.UTC(y, m, d) - epochMs) / 86_400_000
        return !parsed.date1904 && raw <= 60 ? raw - 1 : raw
      }
      const dayFloor = Math.floor(dateRange.min)
      const fracDay = dateRange.min - dayFloor
      const [startY, startM, startD] = serialToYmd(dayFloor)
      const step = Math.max(1, Math.round(axis.majorUnit !== undefined && axis.majorUnit > 0 ? axis.majorUnit : 1))
      const limit = crossBetween === "midCat" ? dateRange.max + 1e-6 : dateRange.max + 1 + 1e-6
      const [endY, endM] = serialToYmd(Math.ceil(limit))
      const totalMonthsSpan = (endY - startY) * 12 + (endM - startM)
      const totalUnits = axis.majorTimeUnit === "years"
        ? Math.max(0, Math.ceil((endY - startY + 1) / step))
        : Math.max(0, Math.ceil((totalMonthsSpan + 1) / step))
      const stride = totalUnits > 500 ? Math.ceil(totalUnits / 500) : 1
      const daysInMonth = (y: number, m: number): number =>
        m === 1
          ? ((!parsed.date1904 && y === 1900) || (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0 ? 29 : 28)
          : m === 3 || m === 5 || m === 8 || m === 10
          ? 30
          : 31
      for (let iter = 0, k = 0; iter <= 500; iter++, k += stride) {
        const totalM = axis.majorTimeUnit === "years"
          ? (startY + k * step) * 12 + startM
          : startY * 12 + startM + k * step
        const ty = Math.floor(totalM / 12)
        const tm = totalM - ty * 12
        const td = Math.min(startD, daysInMonth(ty, tm))
        const serial = ymdToSerial(ty, tm, td) + fracDay
        if (serial > limit) break
        const rawFrac = (serial - dateRange.min) / slots
        if (Number.isFinite(rawFrac) && rawFrac >= -1e-6 && rawFrac <= 1 + 1e-6) {
          outTicks.push({ frac: axis.reversed ? 1 - rawFrac : rawFrac, serial })
        }
      }
      return outTicks
    }
    const rawStep = axis.majorUnit !== undefined && axis.majorUnit > 0
      ? axis.majorUnit
      : Number.isFinite(span)
      ? Math.max(1, Math.ceil(span / 10))
      : Math.max(1, halfSpan / 5)
    const totalRaw = Number.isFinite(slots)
      ? slots / rawStep
      : (dateRange.max / rawStep - dateRange.min / rawStep)
    const total = Number.isFinite(totalRaw) && totalRaw > 0 ? Math.floor(totalRaw + 1e-6) : 0
    const stride = total > 500 ? Math.ceil(total / 500) : 1
    for (let iter = 0, k = 0; iter <= 500 && k <= total; iter++, k += stride) {
      const rawFrac = Number.isFinite(slots) && slots > 0
        ? (k * rawStep) / slots
        : (k * (rawStep * 0.5)) / halfSpan
      if (!Number.isFinite(rawFrac) || rawFrac > 1 + 1e-6) break
      const serial = dateRange.min + k * rawStep
      outTicks.push({ frac: axis.reversed ? 1 - rawFrac : rawFrac, serial })
    }
    return outTicks
  }

  let labelL = 0
  let labelR = 0
  let labelT = 0
  let labelB = 0
  let titleL = 0
  let titleR = 0
  let titleT = 0
  let titleB = 0
  for (const axis of axesList) {
    if (axis.deleted) continue
    if (axis.title !== undefined) {
      const tb = yield* buildRichText(
        axis.title,
        { size: 10, bold: false, align: "ctr", wrap: false, chartTxPr: parsed.txPr },
        textCtx
      )
      if (tb !== undefined) {
        const m = measureText(tb)
        axisTitleBodies.set(axis.id, { body: tb, w: m.width, h: m.height })
      }
    }
    const titleInfo = axisTitleBodies.get(axis.id)
    const titlePad = titleInfo !== undefined ? titleInfo.h + 8 : 0
    if (axis.pos === "l") titleL = Math.max(titleL, titlePad)
    else if (axis.pos === "r") titleR = Math.max(titleR, titlePad)
    else if (axis.pos === "b") titleB = Math.max(titleB, titlePad)
    else if (axis.pos === "t") titleT = Math.max(titleT, titlePad)

    if (axis.tickLblPos === "none") continue
    const rot = txPrRotation(axis.txPr)
    const rad = Math.abs(rot) * Math.PI / 180
    const axisCatSource = catSourceForAxis(axis.id)
    const axisCatCount = axis.kind === "val" ? 0 : catCountForAxis(axis.id)
    const axisCategories = axisCatSource !== undefined && axisCatSource.categories.length > 0
      ? axisCatSource.categories
      : axisCatCount <= 0
      ? []
      : Arr.makeBy(axisCatCount, (i) => String(i + 1))
    const labels: Array<string> = axis.kind === "val"
      ? (() => {
        const ticks = scales.get(axis.id)?.ticks ?? []
        const axisScale = stackScaleByAxis.get(axis.id) ?? 1
        const formatTickVal = (t: number): string => {
          if (axisScale > 1) {
            if (t === 0) return "0"
            const prod = t * axisScale
            if (Number.isFinite(prod)) return formatAxisNumber(prod, axis, formatByAxis.get(axis.id), parsed.date1904)
            const exp = Math.floor(Math.log10(axisScale))
            const mant = t * (axisScale / 10 ** exp)
            const shift = mant !== 0 ? Math.floor(Math.log10(Math.abs(mant))) : 0
            const normMant = Number((mant / 10 ** shift).toPrecision(4))
            const totalExp = exp + shift
            return `${normMant}E${totalExp >= 0 ? "+" : ""}${totalExp}`
          }
          return formatAxisNumber(t, axis, formatByAxis.get(axis.id), parsed.date1904)
        }
        const formatted = Arr.map(ticks, formatTickVal)
        const fmt = axis.numFmt !== undefined && !axis.numFmt.sourceLinked
          ? axis.numFmt.formatCode
          : formatByAxis.get(axis.id) ?? axis.numFmt?.formatCode ?? "General"
        if (
          axisScale === 1 && Str.toLowerCase(fmt) === "general" && ticks.length >= 2 &&
          new Set(formatted).size < new Set(ticks).size
        ) {
          return Arr.map(ticks, (t) => String(t))
        }
        return formatted
      })()
      : axis.kind === "date" && dateRangeByAxis.has(axis.id)
      ? (() => {
        const dr = dateRangeByAxis.get(axis.id)!
        const cb = parsed.axes.get(axis.crossAx)?.crossBetween ?? axis.crossBetween
        const dTicks = dateAxisTicks(axis, dr, cb)
        return Arr.map(
          cb === "midCat" ? dTicks : Arr.filter(dTicks, (t) => t.serial <= dr.max + 1e-6),
          (t) => formatAxisNumber(t.serial, axis, axisCatSource?.categoryFormatCode, parsed.date1904)
        )
      })()
      : axisCatSource !== undefined && axisCatSource.categoryNumeric !== undefined &&
          (axis.kind === "date" || axis.numFmt !== undefined || axisCatSource.categoryFormatCode !== undefined)
      ? Arr.map(
        axisCatSource.categoryNumeric,
        (v, i) =>
          v === null
            ? (axisCategories[i] ?? "")
            : formatAxisNumber(v, axis, axisCatSource.categoryFormatCode, parsed.date1904)
      )
      : [...axisCategories]

    const measured: Array<{ readonly label: string; readonly body: TextBody; readonly w: number; readonly h: number }> =
      []
    let maxW = 0
    let maxH = 0
    for (const label of labels) {
      const body = yield* buildPlainText(
        label,
        { size: 9, align: "ctr", wrap: false, txPr: axis.txPr, chartTxPr: parsed.txPr },
        textCtx
      )
      const m = measureText(body, 200)
      const rotW = m.width * Math.cos(rad) + m.height * Math.sin(rad)
      const rotH = m.width * Math.sin(rad) + m.height * Math.cos(rad)
      if (rotW > maxW) maxW = rotW
      if (rotH > maxH) maxH = rotH
      measured.push({ label, body, w: m.width, h: m.height })
    }
    axisTickLabels.set(axis.id, measured)

    const tickPad = 6
    const cappedW = Math.min(avail.width * 0.35, maxW + tickPad)
    const cappedH = Math.min(avail.height * 0.35, maxH + tickPad)
    const labelSide = axis.pos === "l" || axis.pos === "r"
      ? (axis.tickLblPos === "high" ? "r" : axis.tickLblPos === "low" ? "l" : axis.pos)
      : (axis.tickLblPos === "high" ? "t" : axis.tickLblPos === "low" ? "b" : axis.pos)
    if (labelSide === "l") {
      labelL = Math.max(labelL, cappedW)
    } else if (labelSide === "r") {
      labelR = Math.max(labelR, cappedW)
    } else if (labelSide === "b") {
      labelB = Math.max(labelB, cappedH)
    } else if (labelSide === "t") {
      labelT = Math.max(labelT, cappedH)
    }
  }
  marginL = Math.max(marginL, labelL + titleL)
  marginR = Math.max(marginR, labelR + titleR)
  marginB = Math.max(marginB, labelB + titleB)
  marginT = Math.max(marginT, labelT + titleT)

  const autoPlotRect: Rect = {
    x: avail.x + marginL,
    y: avail.y + marginT,
    width: Math.max(16, avail.width - marginL - marginR),
    height: Math.max(16, avail.height - marginT - marginB)
  }
  const plotRect = manualBox(parsed.plotLayout, chartRect.width, chartRect.height, autoPlotRect)

  // Plot area background & border
  out.push(
    solidBox(
      canvas,
      plotRect,
      parsed.plotSpPr === undefined ? undefined : fillIn(parsed.plotSpPr, drawing),
      readSpLine(parsed.plotSpPr, drawing, undefined)
    )
  )

  const defaultGrid = defaultLine(gridColor, 0.75)
  const defaultAxisLine = defaultLine(gridColor, 0.75)

  // Helper: map value on an axis to pixel X or Y inside plotRect (clamped finite so clipped geometry stays valid)
  const mapValX = (v: number, scale: AxisScale): number =>
    plotRect.x + Num.clamp(normalizeValue(v, scale), { minimum: -1e6, maximum: 1e6 }) * plotRect.width
  const mapValY = (v: number, scale: AxisScale): number =>
    plotRect.y + (1 - Num.clamp(normalizeValue(v, scale), { minimum: -1e6, maximum: 1e6 })) * plotRect.height

  // Helper: map category index to pixel coordinate along an axis
  const catPos = (
    i: number,
    count: number,
    axis: ChartAxis | undefined,
    vertical: boolean,
    series?: ChartSeries
  ): number => {
    const rev = axis?.reversed ?? false
    // DrawingML stores `crossBetween` on the crossing value axis
    const crossBetween = (axis === undefined ? undefined : parsed.axes.get(axis.crossAx)?.crossBetween) ??
      axis?.crossBetween
    if (axis?.kind === "date") {
      const range = dateRangeByAxis.get(axis.id)
      const d = (series?.categoryNumeric ?? catSourceForAxis(axis.id)?.categoryNumeric)?.[i]
      if (range !== undefined && d !== null && d !== undefined && Number.isFinite(d)) {
        const span = range.max - range.min
        const rawFrac = Number.isFinite(span)
          ? (crossBetween === "midCat" ? (d - range.min) / span : (d - range.min + 0.5) / (span + 1))
          : (d * 0.5 - range.min * 0.5) / (range.max * 0.5 - range.min * 0.5)
        const clamped = Num.clamp(rawFrac, { minimum: -1e6, maximum: 1e6 })
        const frac = rev ? 1 - clamped : clamped
        return vertical
          ? plotRect.y + (1 - frac) * plotRect.height
          : plotRect.x + frac * plotRect.width
      }
    }
    const idx = rev ? count - 1 - i : i
    const frac = crossBetween === "midCat" && count > 1
      ? idx / (count - 1)
      : (idx + 0.5) / Math.max(1, count)
    return vertical
      ? plotRect.y + (1 - frac) * plotRect.height
      : plotRect.x + frac * plotRect.width
  }

  const minorTicksOf = (scale: AxisScale, axis: ChartAxis): ReadonlyArray<number> => {
    const out: Array<number> = []
    if (scale.logBase !== undefined && scale.logBase > 1) {
      if (scale.min <= 0 || scale.max <= scale.min) return out
      const subMax = Math.min(10, Math.floor(scale.logBase))
      const eStart = Math.floor(Math.log(scale.min) / Math.log(scale.logBase) + 1e-9)
      const eEnd = Math.floor(Math.log(scale.max) / Math.log(scale.logBase) + 1e-9)
      if (!Number.isFinite(eStart) || !Number.isFinite(eEnd) || eEnd < eStart) return out
      const eCount = eEnd - eStart + 1
      const eStride = Math.max(1, eCount > 50 ? Math.ceil(eCount / 50) : 1)
      for (let i = 0; i < 60 && out.length < 500; i++) {
        const e = eStart + i * eStride
        if (e > eEnd) break
        const base = scale.logBase ** e
        if (!Number.isFinite(base) || base <= 0) continue
        for (let k = 2; k < subMax; k++) {
          const v = base * k
          if (Number.isFinite(v) && v > scale.min && v < scale.max) out.push(v)
        }
      }
      return out
    }
    const axisDiv = stackScaleByAxis.get(axis.id) ?? 1
    const mStep = axis.minorUnit !== undefined && axis.minorUnit > 0 ? axis.minorUnit / axisDiv : scale.step / 5
    if (!(mStep > 0) || !Number.isFinite(mStep)) return out
    const rawCount = Number.isFinite(scale.max - scale.min)
      ? (scale.max - scale.min) / mStep
      : scale.max / mStep - scale.min / mStep
    if (!Number.isFinite(rawCount) || rawCount <= 0) return out
    const total = Math.floor(rawCount + 1e-6)
    const stride = total > 500 ? Math.ceil(total / 500) : 1
    const majorSet = scale.ticks
    for (let i = 1; i <= total && out.length < 500; i += stride) {
      const direct = scale.min + i * mStep
      const v = Number.isFinite(direct) ? direct : (scale.min * 0.5 + i * (mStep * 0.5)) * 2
      if (!Number.isFinite(v) || v <= scale.min || v >= scale.max) continue
      if (out.length > 0 && v <= out[out.length - 1]!) continue
      const isMajor = Arr.some(majorSet, (mt) => Math.abs(mt - v) < mStep * 1e-3)
      if (!isMajor) out.push(v)
    }
    return out
  }

  // Draw minor and major gridlines first (behind data)
  for (const axis of axesList) {
    if (axis.minorGridlines !== undefined && axis.kind === "val") {
      const scale = scales.get(axis.id)
      if (scale !== undefined) {
        const mLine = readSpLine(axis.minorGridlines.spPr, drawing, defaultGrid)
        if (mLine !== undefined) {
          const isVert = axis.pos === "l" || axis.pos === "r"
          for (const mt of minorTicksOf(scale, axis)) {
            if (isVert) {
              const y = mapValY(mt, scale)
              out.push(lineSegment(canvas, plotRect.x, y, plotRect.x + plotRect.width, y, mLine))
            } else {
              const x = mapValX(mt, scale)
              out.push(lineSegment(canvas, x, plotRect.y, x, plotRect.y + plotRect.height, mLine))
            }
          }
        }
      }
    }
    if (axis.majorGridlines === undefined) continue
    const glLine = readSpLine(axis.majorGridlines.spPr, drawing, defaultGrid)
    if (glLine === undefined) continue
    const isVert = axis.pos === "l" || axis.pos === "r"
    if (axis.kind === "val") {
      const scale = scales.get(axis.id)
      if (scale === undefined) continue
      for (const tick of scale.ticks) {
        if (isVert) {
          const y = mapValY(tick, scale)
          out.push(lineSegment(canvas, plotRect.x, y, plotRect.x + plotRect.width, y, glLine))
        } else {
          const x = mapValX(tick, scale)
          out.push(lineSegment(canvas, x, plotRect.y, x, plotRect.y + plotRect.height, glLine))
        }
      }
    } else {
      const count = catCountForAxis(axis.id)
      const crossBetween = parsed.axes.get(axis.crossAx)?.crossBetween ?? axis.crossBetween
      const dateRange = axis.kind === "date" ? dateRangeByAxis.get(axis.id) : undefined
      if (dateRange !== undefined) {
        for (const tick of dateAxisTicks(axis, dateRange, crossBetween)) {
          const pos = isVert ? plotRect.y + (1 - tick.frac) * plotRect.height : plotRect.x + tick.frac * plotRect.width
          if (isVert) {
            out.push(lineSegment(canvas, plotRect.x, pos, plotRect.x + plotRect.width, pos, glLine))
          } else {
            out.push(lineSegment(canvas, pos, plotRect.y, pos, plotRect.y + plotRect.height, glLine))
          }
        }
      } else if (crossBetween === "midCat") {
        for (let i = 0; i < count; i++) {
          const pos = catPos(i, count, axis, isVert)
          if (isVert) {
            out.push(lineSegment(canvas, plotRect.x, pos, plotRect.x + plotRect.width, pos, glLine))
          } else {
            out.push(lineSegment(canvas, pos, plotRect.y, pos, plotRect.y + plotRect.height, glLine))
          }
        }
      } else {
        for (let i = 0; i <= count; i++) {
          const frac = i / Math.max(1, count)
          if (isVert) {
            const y = plotRect.y + frac * plotRect.height
            out.push(lineSegment(canvas, plotRect.x, y, plotRect.x + plotRect.width, y, glLine))
          } else {
            const x = plotRect.x + frac * plotRect.width
            out.push(lineSegment(canvas, x, plotRect.y, x, plotRect.y + plotRect.height, glLine))
          }
        }
      }
    }
  }

  // Draw each plot group (clipped to plotRect for clean edges, data labels outside clip)
  const plotClipId = canvas.define(
    "clipPath",
    "",
    `<rect${
      rectAttributes({ x: plotRect.x - 1, y: plotRect.y - 1, width: plotRect.width + 2, height: plotRect.height + 2 })
    }/>`
  )
  const plotShapes: Array<string> = []
  const dataLabelDraws: Array<() => Effect.Effect<string, OfficeError>> = []

  const enqueueLabel = (
    spec: DataLabelSpec | undefined,
    info: {
      readonly seriesName: string
      readonly category: string
      readonly value: number | null
      readonly percent?: number | undefined
      readonly bubbleSize?: number | null | undefined
      readonly cellRange?: string | undefined
      readonly valueFormatCode?: string | undefined
      readonly x: number
      readonly y: number
      readonly anchorX?: "left" | "center" | "right" | undefined
      readonly anchorY?: "top" | "middle" | "bottom" | undefined
    }
  ) => {
    if (spec === undefined || spec.deleted === true) return
    const text = spec.rich !== undefined
      ? undefined
      : formatDataLabelText(spec, { ...info, date1904: parsed.date1904 })
    if (text === undefined && spec.rich === undefined) return
    dataLabelDraws.push(() =>
      Effect.gen(function*() {
        const labelCtx = chartLabelContext(textCtx, spec, info, parsed.date1904)
        const body = spec.rich !== undefined
          ? yield* buildRichText(
            { rich: spec.rich, txPr: spec.txPr },
            { size: 9, align: "ctr", wrap: false, chartTxPr: parsed.txPr },
            labelCtx
          )
          : yield* buildPlainText(
            text!,
            { size: 9, align: "ctr", wrap: false, txPr: spec.txPr, chartTxPr: parsed.txPr },
            labelCtx
          )
        if (body === undefined) return ""
        const m = measureText(body)
        return yield* drawAnchoredText(canvas, body, {
          x: info.x,
          y: info.y,
          width: m.width + 4,
          height: m.height + 2,
          anchorX: info.anchorX ?? "center",
          anchorY: info.anchorY ?? "middle"
        })
      })
    )
  }

  for (const plot of plots) {
    const plotAxes = Arr.flatMap(plot.axIds, (id) => {
      const a = parsed.axes.get(id)
      return a === undefined ? [] : [a]
    })
    const hAxis = Arr.findFirst(plotAxes, (a) => a.pos === "b" || a.pos === "t").pipe((o) =>
      o._tag === "Some" ? o.value : plotAxes[0]
    )
    const vAxis = Arr.findFirst(plotAxes, (a) => a.pos === "l" || a.pos === "r").pipe((o) =>
      o._tag === "Some" ? o.value : plotAxes[1]
    )

    if (plot.kind === "bar") {
      const horizontal = plot.barDir === "bar"
      const catAxis = horizontal ? vAxis : hAxis
      const valAxis = horizontal ? hAxis : vAxis
      const valScale = (valAxis === undefined ? undefined : scales.get(valAxis.id)) ??
        computeScale({ dataMin: 0, dataMax: 1, forceZero: true })
      const count = Math.max(
        catAxis === undefined ? categories.length : catCountForAxis(catAxis.id),
        Arr.reduce(plot.series, 0, (m, s) => Math.max(m, s.values.length))
      )
      if (count === 0) continue

      const isStacked = plot.grouping === "stacked" || plot.grouping === "percentStacked"
      const isPercent = plot.grouping === "percentStacked"
      const dateRange = catAxis?.kind === "date" ? dateRangeByAxis.get(catAxis.id) : undefined
      const slotCount = dateRange !== undefined ? Math.max(count, dateRange.max - dateRange.min + 1) : count
      const bandSize = (horizontal ? plotRect.height : plotRect.width) / slotCount
      const sCount = Math.max(1, plot.series.length)
      const gapFrac = Math.max(0, plot.gapWidth) / 100
      const overlapFrac = isStacked ? 1 : Num.clamp(plot.overlap, { minimum: -100, maximum: 100 }) / 100
      const barWidth = isStacked
        ? bandSize / (1 + gapFrac)
        : bandSize / Math.max(0.5, sCount - overlapFrac * (sCount - 1) + gapFrac)
      const clusterSpan = isStacked ? barWidth : barWidth * (sCount - overlapFrac * (sCount - 1))
      const baseVal = Num.clamp(0, { minimum: valScale.min, maximum: valScale.max })

      // Totals for percentStacked
      const catTotals = scaledCatTotals(plot.series, count)
      const valDiv = valAxis === undefined ? 1 : (stackScaleByAxis.get(valAxis.id) ?? 1)
      const posStack = Arr.makeBy(count, () => 0)
      const negStack = Arr.makeBy(count, () => 0)

      for (let sIdx = 0; sIdx < plot.series.length; sIdx++) {
        const s = plot.series[sIdx]!
        const cIdx = seriesColorIndex.get(s) ?? sIdx
        for (let i = 0; i < count; i++) {
          const raw = s.values[i]
          if (raw === null || raw === undefined || !Number.isFinite(raw)) continue
          const [catTotal, catScale] = catTotals[i]!
          const v = isPercent ? scaledShare(raw, catTotal, catScale) : raw / valDiv

          let v0: number
          let v1: number
          if (isStacked) {
            if (v >= 0) {
              v0 = posStack[i]!
              v1 = clampFinite(v0 + v)
              posStack[i] = v1
            } else {
              v0 = negStack[i]!
              v1 = clampFinite(v0 + v)
              negStack[i] = v1
            }
          } else {
            v0 = baseVal
            v1 = v
          }

          const center = catPos(i, count, catAxis, horizontal, s)
          const offset = isStacked
            ? -barWidth / 2
            : -clusterSpan / 2 + sIdx * barWidth * (1 - overlapFrac)

          let rect: Rect
          if (horizontal) {
            const x0 = mapValX(v0, valScale)
            const x1 = mapValX(v1, valScale)
            rect = {
              x: Math.min(x0, x1),
              y: center + offset,
              width: Math.max(0.5, Math.abs(x1 - x0)),
              height: Math.max(0.5, barWidth)
            }
          } else {
            const y0 = mapValY(v0, valScale)
            const y1 = mapValY(v1, valScale)
            rect = {
              x: center + offset,
              y: Math.min(y0, y1),
              width: Math.max(0.5, barWidth),
              height: Math.max(0.5, Math.abs(y1 - y0))
            }
          }

          const colorSlot = plot.varyColors && plot.series.length === 1 ? i : cIdx
          const pt = s.points.get(i)
          const invert = (pt?.invertIfNegative ?? s.invertIfNegative) && raw < 0 && pt?.spPr === undefined
          const fill = invert
            ? solid({ red: 255, green: 255, blue: 255, alpha: 1 })
            : resolveSeriesFill(s, i, colorSlot, drawing)
          const line = invert
            ? defaultLine(seriesColor(colorSlot, drawing.scheme), 1)
            : resolveSeriesLine(s, i, colorSlot, drawing, undefined)
          const effects = readEffects(child(pt?.spPr ?? s.spPr, "a:effectLst"), drawing)
          plotShapes.push(withEffects(canvas, solidBox(canvas, rect, fill, line), effects, rect, 0))

          const lblSpec = mergeDataLabel(plot.dLbls, s.dLbls, s.pointLabels.get(i), plot.pointLabels.get(i))
          if (lblSpec !== undefined && lblSpec.deleted !== true) {
            const pos = lblSpec.position ?? (isStacked ? "ctr" : "outEnd")
            let lx = rect.x + rect.width / 2
            let ly = rect.y + rect.height / 2
            let anchorX: "left" | "center" | "right" = "center"
            let anchorY: "top" | "middle" | "bottom" = "middle"
            const goesPositive = valScale.reversed ? raw < 0 : raw >= 0
            if (horizontal) {
              if (pos === "outEnd") {
                lx = goesPositive ? rect.x + rect.width + 4 : rect.x - 4
                anchorX = goesPositive ? "left" : "right"
              } else if (pos === "inEnd") {
                lx = goesPositive ? rect.x + rect.width - 4 : rect.x + 4
                anchorX = goesPositive ? "right" : "left"
              } else if (pos === "inBase") {
                lx = goesPositive ? rect.x + 4 : rect.x + rect.width - 4
                anchorX = goesPositive ? "left" : "right"
              }
            } else {
              if (pos === "outEnd") {
                ly = goesPositive ? rect.y - 3 : rect.y + rect.height + 3
                anchorY = goesPositive ? "bottom" : "top"
              } else if (pos === "inEnd") {
                ly = goesPositive ? rect.y + 3 : rect.y + rect.height - 3
                anchorY = goesPositive ? "top" : "bottom"
              } else if (pos === "inBase") {
                ly = goesPositive ? rect.y + rect.height - 3 : rect.y + 3
                anchorY = goesPositive ? "bottom" : "top"
              }
            }
            enqueueLabel(lblSpec, {
              seriesName: s.name,
              category: formatCategory(i, catAxis, s),
              value: raw,
              percent: isPercent ? v : undefined,
              cellRange: s.cellRangeLabels?.[i],
              valueFormatCode: s.valueFormatCode,
              x: lx,
              y: ly,
              anchorX,
              anchorY
            })
          }
        }
      }
    } else if (plot.kind === "area") {
      const valScale = (vAxis === undefined ? undefined : scales.get(vAxis.id)) ??
        computeScale({ dataMin: 0, dataMax: 1, forceZero: true })
      const count = Math.max(
        hAxis === undefined ? categories.length : catCountForAxis(hAxis.id),
        Arr.reduce(plot.series, 0, (m, s) => Math.max(m, s.values.length))
      )
      if (count === 0) continue

      const isStacked = plot.grouping === "stacked" || plot.grouping === "percentStacked"
      const isPercent = plot.grouping === "percentStacked"
      const baseVal = Num.clamp(0, { minimum: valScale.min, maximum: valScale.max })
      const catTotals = scaledCatTotals(plot.series, count)
      const areaDiv = vAxis === undefined ? 1 : (stackScaleByAxis.get(vAxis.id) ?? 1)
      const prevTop = Arr.makeBy(count, () => 0)

      for (let sIdx = 0; sIdx < plot.series.length; sIdx++) {
        const s = plot.series[sIdx]!
        const cIdx = seriesColorIndex.get(s) ?? sIdx
        const fill = resolveSeriesFill(s, undefined, cIdx, drawing)
        const line = resolveSeriesLine(s, undefined, cIdx, drawing, undefined)
        const emitAreaSeg = (
          upper: ReadonlyArray<readonly [number, number]>,
          lower: ReadonlyArray<readonly [number, number]>
        ) => {
          if (upper.length < 2) return
          const p = new Path()
          p.move(upper[0]![0], upper[0]![1])
          for (let i = 1; i < upper.length; i++) p.line(upper[i]![0], upper[i]![1])
          for (let i = lower.length - 1; i >= 0; i--) p.line(lower[i]![0], lower[i]![1])
          p.close()
          if (fill._tag !== "None") {
            plotShapes.push(`<path${paintWith(canvas, "fill", fill, plotRect)} d="${pathData(p)}"/>`)
          }
          if (line !== undefined) plotShapes.push(strokeMarkup(canvas, p, line, plotRect, 0))
        }
        let upper: Array<readonly [number, number]> = []
        let lower: Array<readonly [number, number]> = []
        for (let i = 0; i < count; i++) {
          const rawVal = s.values[i]
          if (rawVal === null || rawVal === undefined) {
            if (!isStacked && parsed.dispBlanksAs === "span") continue
            if (!isStacked && parsed.dispBlanksAs === "gap") {
              emitAreaSeg(upper, lower)
              upper = []
              lower = []
              continue
            }
          }
          const raw = rawVal ?? 0
          const [catTotal, catScale] = catTotals[i]!
          const v = isPercent ? scaledShare(raw, catTotal, catScale) : raw / areaDiv
          const y0Val = isStacked ? prevTop[i]! : baseVal
          const y1Val = isStacked ? clampFinite(y0Val + v) : v
          if (isStacked) prevTop[i] = y1Val
          const x = catPos(i, count, hAxis, false, s)
          const yUpper = mapValY(y1Val, valScale)
          const yLower = mapValY(sIdx === 0 && isStacked ? Math.max(y0Val, baseVal) : y0Val, valScale)
          upper.push([x, yUpper])
          lower.push([x, yLower])

          const lblSpec = mergeDataLabel(plot.dLbls, s.dLbls, s.pointLabels.get(i), plot.pointLabels.get(i))
          if (lblSpec !== undefined && lblSpec.deleted !== true) {
            enqueueLabel(lblSpec, {
              seriesName: s.name,
              category: formatCategory(i, hAxis, s),
              value: raw,
              percent: isPercent ? v : undefined,
              cellRange: s.cellRangeLabels?.[i],
              valueFormatCode: s.valueFormatCode,
              x,
              y: (yUpper + yLower) / 2,
              anchorX: "center",
              anchorY: "middle"
            })
          }
        }
        emitAreaSeg(upper, lower)
      }
    } else if (plot.kind === "line") {
      const valScale = (vAxis === undefined ? undefined : scales.get(vAxis.id)) ??
        computeScale({ dataMin: 0, dataMax: 1 })
      const count = Math.max(
        hAxis === undefined ? categories.length : catCountForAxis(hAxis.id),
        Arr.reduce(plot.series, 0, (m, s) => Math.max(m, s.values.length))
      )
      if (count === 0) continue
      const isStacked = plot.grouping === "stacked" || plot.grouping === "percentStacked"
      const isPercent = plot.grouping === "percentStacked"
      const catTotals = scaledCatTotals(plot.series, count)
      const lineDiv = vAxis === undefined ? 1 : (stackScaleByAxis.get(vAxis.id) ?? 1)
      const stackAcc = Arr.makeBy(count, () => 0)

      for (let sIdx = 0; sIdx < plot.series.length; sIdx++) {
        const s = plot.series[sIdx]!
        const cIdx = seriesColorIndex.get(s) ?? sIdx
        const line = resolveSeriesLine(s, undefined, cIdx, drawing, 2.25)
        const fill = resolveSeriesFill(s, undefined, cIdx, drawing)
        const smooth = s.smooth ?? plot.smooth

        const segments: Array<Array<readonly [number, number]>> = []
        let current: Array<readonly [number, number]> = []
        const allPoints: Array<{
          readonly i: number
          readonly x: number
          readonly y: number
          readonly val: number
          readonly pct?: number | undefined
        }> = []

        for (let i = 0; i < count; i++) {
          let raw = s.values[i]
          if (raw === null || raw === undefined || !Number.isFinite(raw)) {
            if (parsed.dispBlanksAs === "zero") {
              raw = 0
            } else if (parsed.dispBlanksAs === "span") {
              continue
            } else {
              if (current.length > 0) {
                segments.push(current)
                current = []
              }
              continue
            }
          }
          const [catTotal, catScale] = catTotals[i]!
          const v = isPercent ? scaledShare(raw, catTotal, catScale) : raw / lineDiv
          const plotted = isStacked ? (stackAcc[i] = clampFinite(stackAcc[i]! + v)) : v
          if (valScale.logBase !== undefined && plotted <= 0) {
            if (parsed.dispBlanksAs !== "span" && current.length > 0) {
              segments.push(current)
              current = []
            }
            continue
          }
          const x = catPos(i, count, hAxis, false, s)
          const y = mapValY(plotted, valScale)
          current.push([x, y])
          allPoints.push({ i, x, y, val: raw, pct: isPercent ? v : undefined })
        }
        if (current.length > 0) segments.push(current)

        if (line !== undefined) {
          for (const seg of segments) {
            if (seg.length >= 2) {
              plotShapes.push(strokeMarkup(canvas, curvePath(seg, smooth), line, plotRect, 0))
            }
          }
        }

        // Markers
        const sym = resolveSeriesMarkerSymbol(plot, s, cIdx) ?? "none"
        const mSize = s.marker?.size ?? 5

        for (const pt of allPoints) {
          const dPt = s.points.get(pt.i)
          const ptSym = dPt?.marker?.symbol ?? sym
          if (ptSym !== "none") {
            const [pFill, pLine] = resolveMarkerStyle(s.marker, dPt?.marker, fill, line, cIdx, drawing)
            plotShapes.push(
              markerMarkup(
                canvas,
                pt.x,
                pt.y,
                ptSym === "auto" ? autoSymbols[cIdx % autoSymbols.length]! : ptSym,
                dPt?.marker?.size ?? mSize,
                pFill,
                pLine
              )
            )
          }
          const lblSpec = mergeDataLabel(plot.dLbls, s.dLbls, s.pointLabels.get(pt.i), plot.pointLabels.get(pt.i))
          if (lblSpec !== undefined && lblSpec.deleted !== true) {
            const pos = lblSpec.position ?? "t"
            const dy = pos === "b" ? 6 : pos === "t" ? -6 : 0
            const dx = pos === "l" ? -6 : pos === "r" ? 6 : 0
            enqueueLabel(lblSpec, {
              seriesName: s.name,
              category: formatCategory(pt.i, hAxis, s),
              value: pt.val,
              percent: pt.pct,
              cellRange: s.cellRangeLabels?.[pt.i],
              valueFormatCode: s.valueFormatCode,
              x: pt.x + dx,
              y: pt.y + dy,
              anchorX: pos === "l" ? "right" : pos === "r" ? "left" : "center",
              anchorY: pos === "b" ? "top" : pos === "t" ? "bottom" : "middle"
            })
          }
        }
      }
    } else if (plot.kind === "scatter" || plot.kind === "bubble") {
      const xScale = (hAxis === undefined ? undefined : scales.get(hAxis.id)) ??
        computeScale({ dataMin: 0, dataMax: 1 })
      const yScale = (vAxis === undefined ? undefined : scales.get(vAxis.id)) ??
        computeScale({ dataMin: 0, dataMax: 1 })
      const maxBubble = plot.kind === "bubble"
        ? Arr.reduce(plot.series, 0, (m, s) => {
          const len = Math.min(s.xValues?.length ?? s.values.length, s.values.length)
          let sm = m
          for (let i = 0; i < len; i++) {
            const xVal = s.xValues !== undefined ? s.xValues[i] : i + 1
            const rawY = s.values[i]
            const yVal = (rawY === null || rawY === undefined) && parsed.dispBlanksAs === "zero" ? 0 : rawY
            if (
              xVal === null || xVal === undefined || yVal === null || yVal === undefined ||
              (xScale.logBase !== undefined && xVal <= 0) ||
              (yScale.logBase !== undefined && yVal <= 0)
            ) continue
            const b = s.bubbleSizes?.[i] ?? 1
            if (b < 0 && !plot.showNegBubbles) continue
            const mag = Math.abs(b)
            if (mag > sm) sm = mag
          }
          return sm
        })
        : 0
      const maxR = Math.min(plotRect.width, plotRect.height) * 0.14 * (plot.bubbleScale / 100)

      for (let sIdx = 0; sIdx < plot.series.length; sIdx++) {
        const s = plot.series[sIdx]!
        const cIdx = seriesColorIndex.get(s) ?? sIdx
        const fill = resolveSeriesFill(s, undefined, cIdx, drawing)
        const wantsLine = plot.kind === "scatter" &&
          (Str.includes("line")(plot.scatterStyle) || Str.includes("smooth")(plot.scatterStyle) ||
            (child(s.spPr, "a:ln") !== undefined && child(child(s.spPr, "a:ln"), "a:noFill") === undefined))
        const wantsMarker = plot.kind === "scatter" &&
          (Str.includes("Marker")(plot.scatterStyle) || plot.scatterStyle === "marker" ||
            (s.marker !== undefined && s.marker.symbol !== "none"))
        const smooth = s.smooth ?? Str.includes("smooth")(plot.scatterStyle)
        const line = wantsLine ? resolveSeriesLine(s, undefined, cIdx, drawing, 1.75) : undefined

        const xDiv = hAxis === undefined ? 1 : (stackScaleByAxis.get(hAxis.id) ?? 1)
        const yDiv = vAxis === undefined ? 1 : (stackScaleByAxis.get(vAxis.id) ?? 1)
        const pts: Array<{ readonly i: number; readonly x: number; readonly y: number }> = []
        const segments: Array<Array<readonly [number, number]>> = []
        const normSegments: Array<Array<readonly [number, number]>> = []
        let current: Array<readonly [number, number]> = []
        let currentNorm: Array<readonly [number, number]> = []
        const count = Math.min(s.xValues?.length ?? s.values.length, s.values.length)
        for (let i = 0; i < count; i++) {
          const xVal = s.xValues !== undefined ? s.xValues[i] : i + 1
          const rawY = s.values[i]
          const yVal = (rawY === null || rawY === undefined) && parsed.dispBlanksAs === "zero" ? 0 : rawY
          if (
            xVal === null || xVal === undefined || yVal === null || yVal === undefined ||
            (xScale.logBase !== undefined && xVal <= 0) ||
            (yScale.logBase !== undefined && yVal <= 0)
          ) {
            if (parsed.dispBlanksAs !== "span" && current.length > 0) {
              segments.push(current)
              normSegments.push(currentNorm)
              current = []
              currentNorm = []
            }
            continue
          }
          const nx = normalizeValue(xVal / xDiv, xScale)
          const ny = normalizeValue(yVal / yDiv, yScale)
          const px = mapValX(xVal / xDiv, xScale)
          const py = mapValY(yVal / yDiv, yScale)
          pts.push({ i, x: px, y: py })
          current.push([px, py])
          currentNorm.push([nx, ny])

          const bVal = plot.kind === "bubble" ? (s.bubbleSizes?.[i] ?? 1) : undefined
          if (plot.kind === "bubble") {
            if (bVal! < 0 && !plot.showNegBubbles) continue
            const mag = Math.abs(bVal!)
            if (mag > 0) {
              const ratio = maxBubble > 0 ? mag / maxBubble : 0.5
              const r = Math.max(2, (plot.sizeRepresents === "w" ? ratio : Math.sqrt(ratio)) * maxR)
              const ptFill = resolveSeriesFill(s, i, cIdx, drawing)
              const ptLine = resolveSeriesLine(s, i, cIdx, drawing, undefined)
              const bBox: Rect = { x: px - r, y: py - r, width: r * 2, height: r * 2 }
              plotShapes.push(
                `<circle cx="${shown(px)}" cy="${shown(py)}" r="${shown(r)}"${paintWith(canvas, "fill", ptFill, bBox)}${
                  ptLine === undefined
                    ? ""
                    : `${paintWith(canvas, "stroke", ptLine.fill, bBox)} stroke-width="${shown(ptLine.width)}"`
                }/>`
              )
            }
          }

          const lblSpec = mergeDataLabel(plot.dLbls, s.dLbls, s.pointLabels.get(i), plot.pointLabels.get(i))
          if (lblSpec !== undefined && lblSpec.deleted !== true) {
            const pos = lblSpec.position ?? (plot.kind === "bubble" ? "ctr" : "r")
            const dy = pos === "b" ? 6 : pos === "t" ? -6 : 0
            const dx = pos === "l" ? -6 : pos === "r" ? 6 : 0
            enqueueLabel(lblSpec, {
              seriesName: s.name,
              category: formatAxisNumber(xVal, hAxis, s.xFormatCode, parsed.date1904),
              value: yVal,
              bubbleSize: bVal,
              cellRange: s.cellRangeLabels?.[i],
              valueFormatCode: s.valueFormatCode,
              x: px + dx,
              y: py + dy,
              anchorX: pos === "l" ? "right" : pos === "r" ? "left" : "center",
              anchorY: pos === "b" ? "top" : pos === "t" ? "bottom" : "middle"
            })
          }
        }

        if (current.length > 0) {
          segments.push(current)
          normSegments.push(currentNorm)
        }
        if (line !== undefined) {
          if (smooth) {
            for (const seg of segments) {
              if (seg.length >= 2) {
                plotShapes.push(strokeMarkup(canvas, curvePath(seg, true), line, plotRect, 0))
              }
            }
          } else {
            for (const nSeg of normSegments) {
              if (nSeg.length < 2) continue
              const p = new Path()
              let hasSeg = false
              let prevEnd: readonly [number, number] | undefined
              for (let k = 0; k < nSeg.length - 1; k++) {
                const [ax, ay] = nSeg[k]!
                const [bx, by] = nSeg[k + 1]!
                const clipped = clipUnitSegment(ax, ay, bx, by)
                if (clipped === undefined) {
                  prevEnd = undefined
                  continue
                }
                const x0 = plotRect.x + clipped[0] * plotRect.width
                const y0 = plotRect.y + (1 - clipped[1]) * plotRect.height
                const x1 = plotRect.x + clipped[2] * plotRect.width
                const y1 = plotRect.y + (1 - clipped[3]) * plotRect.height
                if (prevEnd !== undefined && Math.abs(x0 - prevEnd[0]) < 1e-6 && Math.abs(y0 - prevEnd[1]) < 1e-6) {
                  p.line(x1, y1)
                } else {
                  p.move(x0, y0)
                  p.line(x1, y1)
                }
                prevEnd = [x1, y1]
                hasSeg = true
              }
              if (hasSeg) plotShapes.push(strokeMarkup(canvas, p, line, plotRect, 0))
            }
          }
        }
        if (wantsMarker || (plot.kind === "scatter" && s.points.size > 0)) {
          const sym = !wantsMarker || s.marker?.symbol === "none"
            ? "none"
            : s.marker?.symbol !== undefined && s.marker.symbol !== "auto"
            ? s.marker.symbol
            : autoSymbols[cIdx % autoSymbols.length]!
          const mSize = s.marker?.size ?? 5
          for (const pt of pts) {
            const dPt = s.points.get(pt.i)
            const ptSym = dPt?.marker?.symbol ?? sym
            if (ptSym === "none") continue
            const [pFill, pLine] = resolveMarkerStyle(s.marker, dPt?.marker, fill, line, cIdx, drawing)
            plotShapes.push(
              markerMarkup(
                canvas,
                pt.x,
                pt.y,
                ptSym === "auto" ? autoSymbols[cIdx % autoSymbols.length]! : ptSym,
                dPt?.marker?.size ?? mSize,
                pFill,
                pLine
              )
            )
          }
        }
      }
    }
  }

  out.push(`<g clip-path="url(#${plotClipId})">${Arr.join(plotShapes, "")}</g>`)

  // Draw axis lines, ticks, tick labels, and axis titles
  for (const axis of axesList) {
    if (axis.deleted) continue
    const isVert = axis.pos === "l" || axis.pos === "r"
    const crossAxis = parsed.axes.get(axis.crossAx)
    const crossScale = crossAxis?.kind === "val" ? scales.get(crossAxis.id) : undefined

    // Where the axis line itself sits (e.g. at zero when crossing a value axis with negative values)
    const crossDiv = crossAxis === undefined ? 1 : (stackScaleByAxis.get(crossAxis.id) ?? 1)
    let lineCoord: number
    if (isVert) {
      if (crossScale !== undefined && crossAxis?.crossesAt !== undefined) {
        lineCoord = mapValX(crossAxis.crossesAt / crossDiv, crossScale)
      } else if (crossAxis?.crosses === "max") {
        lineCoord = crossScale !== undefined
          ? mapValX(crossScale.max, crossScale)
          : crossAxis.reversed
          ? plotRect.x
          : plotRect.x + plotRect.width
      } else if (crossAxis?.crosses === "min") {
        lineCoord = crossScale !== undefined
          ? mapValX(crossScale.min, crossScale)
          : crossAxis.reversed
          ? plotRect.x + plotRect.width
          : plotRect.x
      } else if (
        crossScale !== undefined && crossAxis?.crosses === "autoZero" && crossScale.min < 0 && crossScale.max > 0
      ) {
        lineCoord = mapValX(0, crossScale)
      } else {
        lineCoord = axis.pos === "r" ? plotRect.x + plotRect.width : plotRect.x
      }
    } else {
      if (crossScale !== undefined && crossAxis?.crossesAt !== undefined) {
        lineCoord = mapValY(crossAxis.crossesAt / crossDiv, crossScale)
      } else if (crossAxis?.crosses === "max") {
        lineCoord = crossScale !== undefined
          ? mapValY(crossScale.max, crossScale)
          : crossAxis.reversed
          ? plotRect.y + plotRect.height
          : plotRect.y
      } else if (crossAxis?.crosses === "min") {
        lineCoord = crossScale !== undefined
          ? mapValY(crossScale.min, crossScale)
          : crossAxis.reversed
          ? plotRect.y
          : plotRect.y + plotRect.height
      } else if (
        crossScale !== undefined && crossAxis?.crosses === "autoZero" && crossScale.min < 0 && crossScale.max > 0
      ) {
        lineCoord = mapValY(0, crossScale)
      } else {
        lineCoord = axis.pos === "t" ? plotRect.y : plotRect.y + plotRect.height
      }
    }

    const axLine = readSpLine(axis.spPr, drawing, defaultAxisLine)
    if (axLine !== undefined) {
      if (isVert) {
        out.push(lineSegment(canvas, lineCoord, plotRect.y, lineCoord, plotRect.y + plotRect.height, axLine))
      } else {
        out.push(lineSegment(canvas, plotRect.x, lineCoord, plotRect.x + plotRect.width, lineCoord, axLine))
      }
    }

    // Tick marks & tick labels
    const tickLabels = axisTickLabels.get(axis.id) ?? []
    const rot = txPrRotation(axis.txPr)
    const labelSide: "l" | "r" | "b" | "t" = axis.tickLblPos === "low"
      ? (isVert ? "l" : "b")
      : axis.tickLblPos === "high"
      ? (isVert ? "r" : "t")
      : axis.pos

    const tickMarkRange = (
      side: "l" | "r" | "b" | "t",
      kind: "in" | "out" | "cross" | "none",
      len: number
    ): readonly [number, number] | undefined => {
      if (kind === "none") return undefined
      const dir = side === "l" || side === "t" ? -1 : 1
      if (kind === "out") return [0, dir * len]
      if (kind === "in") return [0, -dir * len]
      return [-len * 0.85, len * 0.85]
    }
    const tickRange = tickMarkRange(axis.pos, axis.majorTickMark, 3.5)
    const minorTickRange = tickMarkRange(axis.pos, axis.minorTickMark, 2)

    const labelBaseX = axis.tickLblPos === "nextTo"
      ? lineCoord
      : labelSide === "r"
      ? plotRect.x + plotRect.width
      : plotRect.x
    const labelBaseY = axis.tickLblPos === "nextTo"
      ? lineCoord
      : labelSide === "t"
      ? plotRect.y
      : plotRect.y + plotRect.height

    if (axis.kind === "val") {
      const scale = scales.get(axis.id)
      if (scale !== undefined) {
        if (minorTickRange !== undefined && axLine !== undefined) {
          for (const mt of minorTicksOf(scale, axis)) {
            if (isVert) {
              const y = mapValY(mt, scale)
              out.push(lineSegment(canvas, lineCoord + minorTickRange[0], y, lineCoord + minorTickRange[1], y, axLine))
            } else {
              const x = mapValX(mt, scale)
              out.push(lineSegment(canvas, x, lineCoord + minorTickRange[0], x, lineCoord + minorTickRange[1], axLine))
            }
          }
        }
        for (let i = 0; i < scale.ticks.length; i++) {
          const t = scale.ticks[i]!
          const lbl = tickLabels[i]
          if (isVert) {
            const y = mapValY(t, scale)
            if (tickRange !== undefined && axLine !== undefined) {
              out.push(lineSegment(canvas, lineCoord + tickRange[0], y, lineCoord + tickRange[1], y, axLine))
            }
            if (lbl !== undefined && axis.tickLblPos !== "none") {
              const lx = labelSide === "r" ? labelBaseX + 5 : labelBaseX - 5
              const drawnLbl = yield* drawAnchoredText(canvas, lbl.body, {
                x: lx,
                y,
                width: lbl.w + 4,
                height: lbl.h + 2,
                anchorX: labelSide === "r" ? "left" : "right",
                anchorY: "middle",
                angle: rot
              })
              out.push(drawnLbl)
            }
          } else {
            const x = mapValX(t, scale)
            if (tickRange !== undefined && axLine !== undefined) {
              out.push(lineSegment(canvas, x, lineCoord + tickRange[0], x, lineCoord + tickRange[1], axLine))
            }
            if (lbl !== undefined && axis.tickLblPos !== "none") {
              const ly = labelSide === "t" ? labelBaseY - 5 : labelBaseY + 5
              const drawnLbl = yield* drawAnchoredText(canvas, lbl.body, {
                x,
                y: ly,
                width: lbl.w + 4,
                height: lbl.h + 2,
                anchorX: "center",
                anchorY: labelSide === "t" ? "bottom" : "top",
                angle: rot
              })
              out.push(drawnLbl)
            }
          }
        }
      }
    } else {
      const count = catCountForAxis(axis.id)
      const skip = Math.max(1, Math.round(axis.tickLblSkip ?? 1))
      const markSkip = Math.max(1, Math.round(axis.tickMarkSkip ?? 1))
      const dateRange = axis.kind === "date" ? dateRangeByAxis.get(axis.id) : undefined
      if (tickRange !== undefined && axLine !== undefined && count > 0) {
        const crossBetween = parsed.axes.get(axis.crossAx)?.crossBetween ?? axis.crossBetween
        if (dateRange !== undefined) {
          const dTicks = dateAxisTicks(axis, dateRange, crossBetween)
          for (let idx = 0; idx < dTicks.length; idx += markSkip) {
            const frac = dTicks[idx]!.frac
            const pos = isVert ? plotRect.y + (1 - frac) * plotRect.height : plotRect.x + frac * plotRect.width
            if (isVert) {
              out.push(lineSegment(canvas, lineCoord + tickRange[0], pos, lineCoord + tickRange[1], pos, axLine))
            } else {
              out.push(lineSegment(canvas, pos, lineCoord + tickRange[0], pos, lineCoord + tickRange[1], axLine))
            }
          }
        } else if (crossBetween === "midCat") {
          for (let i = 0; i < count; i += markSkip) {
            const pos = catPos(i, count, axis, isVert)
            if (isVert) {
              out.push(lineSegment(canvas, lineCoord + tickRange[0], pos, lineCoord + tickRange[1], pos, axLine))
            } else {
              out.push(lineSegment(canvas, pos, lineCoord + tickRange[0], pos, lineCoord + tickRange[1], axLine))
            }
          }
        } else {
          for (let i = 0; i <= count; i += markSkip) {
            if (isVert) {
              const frac = axis.reversed ? i / count : 1 - i / count
              const y = plotRect.y + frac * plotRect.height
              out.push(lineSegment(canvas, lineCoord + tickRange[0], y, lineCoord + tickRange[1], y, axLine))
            } else {
              const frac = axis.reversed ? 1 - i / count : i / count
              const x = plotRect.x + frac * plotRect.width
              out.push(lineSegment(canvas, x, lineCoord + tickRange[0], x, lineCoord + tickRange[1], axLine))
            }
          }
        }
      }
      if (dateRange !== undefined) {
        const crossBetween = parsed.axes.get(axis.crossAx)?.crossBetween ?? axis.crossBetween
        const allTicks = dateAxisTicks(axis, dateRange, crossBetween)
        const labelTicks = crossBetween === "midCat"
          ? allTicks
          : Arr.filter(allTicks, (t) => t.serial <= dateRange.max + 1e-6)
        const span = dateRange.max - dateRange.min
        for (let i = 0; i < labelTicks.length; i += skip) {
          const lbl = tickLabels[i]
          if (lbl === undefined || axis.tickLblPos === "none") continue
          const tick = labelTicks[i]!
          const rawFrac = crossBetween === "midCat"
            ? (axis.reversed ? 1 - tick.frac : tick.frac)
            : Number.isFinite(span)
            ? (tick.serial - dateRange.min + 0.5) / (span + 1)
            : (axis.reversed ? 1 - tick.frac : tick.frac)
          const frac = axis.reversed ? 1 - rawFrac : rawFrac
          if (isVert) {
            const y = plotRect.y + (1 - frac) * plotRect.height
            const lx = labelSide === "r" ? labelBaseX + 5 : labelBaseX - 5
            const drawnLbl = yield* drawAnchoredText(canvas, lbl.body, {
              x: lx,
              y,
              width: lbl.w + 4,
              height: lbl.h + 2,
              anchorX: labelSide === "r" ? "left" : "right",
              anchorY: "middle",
              angle: rot
            })
            out.push(drawnLbl)
          } else {
            const x = plotRect.x + frac * plotRect.width
            const ly = labelSide === "t" ? labelBaseY - 5 : labelBaseY + 5
            const diagRot = rot !== 0 && Math.abs(Math.abs(rot) - 90) >= 1
            const drawnLbl = yield* drawAnchoredText(canvas, lbl.body, {
              x,
              y: ly,
              width: lbl.w + 4,
              height: lbl.h + 2,
              anchorX: diagRot ? ((rot < 0) === (labelSide === "t") ? "left" : "right") : "center",
              anchorY: labelSide === "t" ? "bottom" : "top",
              angle: rot
            })
            out.push(drawnLbl)
          }
        }
      } else {
        for (let i = 0; i < count; i += skip) {
          const lbl = tickLabels[i]
          if (lbl === undefined || axis.tickLblPos === "none") continue
          if (isVert) {
            const y = catPos(i, count, axis, true)
            const lx = labelSide === "r" ? labelBaseX + 5 : labelBaseX - 5
            const drawnLbl = yield* drawAnchoredText(canvas, lbl.body, {
              x: lx,
              y,
              width: lbl.w + 4,
              height: lbl.h + 2,
              anchorX: labelSide === "r" ? "left" : "right",
              anchorY: "middle",
              angle: rot
            })
            out.push(drawnLbl)
          } else {
            const x = catPos(i, count, axis, false)
            const ly = labelSide === "t" ? labelBaseY - 5 : labelBaseY + 5
            const diagRot = rot !== 0 && Math.abs(Math.abs(rot) - 90) >= 1
            const drawnLbl = yield* drawAnchoredText(canvas, lbl.body, {
              x,
              y: ly,
              width: lbl.w + 4,
              height: lbl.h + 2,
              anchorX: diagRot ? ((rot < 0) === (labelSide === "t") ? "left" : "right") : "center",
              anchorY: labelSide === "t" ? "bottom" : "top",
              angle: rot
            })
            out.push(drawnLbl)
          }
        }
      }
    }

    // Axis title
    const titleInfo = axisTitleBodies.get(axis.id)
    if (titleInfo !== undefined) {
      const drawnTitle = axis.pos === "l"
        ? yield* drawAnchoredText(canvas, titleInfo.body, {
          x: avail.x + titleInfo.h / 2 + 2,
          y: plotRect.y + plotRect.height / 2,
          width: titleInfo.w + 6,
          height: titleInfo.h + 2,
          angle: -90
        })
        : axis.pos === "r"
        ? yield* drawAnchoredText(canvas, titleInfo.body, {
          x: avail.x + avail.width - titleInfo.h / 2 - 2,
          y: plotRect.y + plotRect.height / 2,
          width: titleInfo.w + 6,
          height: titleInfo.h + 2,
          angle: 90
        })
        : axis.pos === "b"
        ? yield* drawAnchoredText(canvas, titleInfo.body, {
          x: plotRect.x + plotRect.width / 2,
          y: avail.y + avail.height - titleInfo.h / 2 - 2,
          width: titleInfo.w + 6,
          height: titleInfo.h + 2
        })
        : yield* drawAnchoredText(canvas, titleInfo.body, {
          x: plotRect.x + plotRect.width / 2,
          y: avail.y + titleInfo.h / 2 + 2,
          width: titleInfo.w + 6,
          height: titleInfo.h + 2
        })
      out.push(drawnTitle)
    }
  }

  // Draw data labels on top of everything
  for (const drawLbl of dataLabelDraws) {
    const drawnLbl = yield* drawLbl()
    out.push(drawnLbl)
  }

  return Arr.join(out, "")
})
