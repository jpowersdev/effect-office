import * as Arr from "effect/Array"
import type * as Xml from "effect/encoding/Xml"
import * as Num from "effect/Number"
import * as Option from "effect/Option"
import * as Order from "effect/Order"
import * as Rec from "effect/Record"
import * as Str from "effect/String"
import type * as Chart from "../Chart.ts"
import { OfficeError, Unsupported } from "../OfficeError.ts"
import { columnName } from "./cells.ts"
import { child, childrenNamed, descend, descendants, el, elements, ownText, sanitizeXml10 } from "./xml.ts"

export const chartNs = "http://schemas.openxmlformats.org/drawingml/2006/chart"
const drawingNs = "http://schemas.openxmlformats.org/drawingml/2006/main"
const relationshipsNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
export const chartContentType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"

/** Whether an object built from optional fields has none of them. */
const isEmpty = (value: object): boolean => Rec.isEmptyReadonlyRecord(value as Readonly<Record<string, unknown>>)

const unsupported = (message: string): OfficeError => OfficeError.make({ reason: Unsupported.make({ message }) })

// -- the data table ----------------------------------------------------------

/** A cell of the table a chart's data is kept in. */
export interface TableCell {
  readonly value: string | number | null
  readonly format?: string | undefined
}

/** Where the table starts: the sheet and the cell at its top left (1-based). */
export interface Source {
  readonly sheet: string
  readonly column: number
  readonly row: number
}

/**
 * The chart's data as rows of cells: series names along the top, categories down
 * the left. A scatter series takes two columns, its `x` and its values.
 */
export const tableOf = (chart: Chart.Chart): ReadonlyArray<ReadonlyArray<TableCell>> => {
  if (chart.type === "scatter") {
    const height = Arr.reduce(chart.series, 0, (max, series) => Math.max(max, series.values.length))
    const header = Arr.flatMap(chart.series, (series): ReadonlyArray<TableCell> => [
      { value: "X" },
      { value: series.name }
    ])
    const body = Arr.makeBy(height, (row) =>
      Arr.flatMap(chart.series, (series): ReadonlyArray<TableCell> => [
        { value: series.x?.[row] ?? null },
        { value: series.values[row] ?? null, format: series.numberFormat }
      ]))
    return [header, ...body]
  }
  const categories = chart.categories ?? []
  const header: ReadonlyArray<TableCell> = [{ value: null }, ...Arr.map(chart.series, (s) => ({ value: s.name }))]
  const body = Arr.map(categories, (category, row): ReadonlyArray<TableCell> => [
    { value: category },
    ...Arr.map(chart.series, (series) => ({ value: series.values[row] ?? null, format: series.numberFormat }))
  ])
  return [header, ...body]
}

const quoteSheet = (sheet: string): string =>
  /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet) && !/^[A-Za-z]{1,3}\d+$/.test(sheet)
    ? sheet
    : `'${Str.replaceAll("'", "''")(sheet)}'`

const rangeRef = (source: Source, column: number, first: number, last: number): string => {
  const col = columnName(source.column + column)
  const start = `$${col}$${source.row + first}`
  return first === last
    ? `${quoteSheet(source.sheet)}!${start}`
    : `${quoteSheet(source.sheet)}!${start}:$${col}$${source.row + last}`
}

// -- validation --------------------------------------------------------------

const chartTypes: ReadonlyArray<Chart.ChartType> = ["column", "bar", "line", "area", "pie", "doughnut", "scatter"]
const comboTypes: ReadonlyArray<string> = ["column", "line", "area"]
const secondaryTypes: ReadonlyArray<string> = ["column", "bar", "line", "area"]
const markerSymbols: ReadonlyArray<string> = [
  "circle",
  "square",
  "diamond",
  "triangle",
  "x",
  "star",
  "plus",
  "dash",
  "dot"
]

const dashes: { readonly [dash in Chart.LineDash]: string } = {
  solid: "solid",
  dot: "sysDot",
  dash: "dash",
  dashDot: "dashDot",
  longDash: "lgDash",
  longDashDot: "lgDashDot",
  longDashDotDot: "lgDashDotDot"
}

const positions: { readonly [position: string]: string } = {
  center: "ctr",
  insideEnd: "inEnd",
  insideBase: "inBase",
  outsideEnd: "outEnd",
  bestFit: "bestFit",
  left: "l",
  right: "r",
  above: "t",
  below: "b"
}

/** The type a series is drawn as. */
const typeOf = (chart: Chart.Chart, series: Chart.Series): Chart.ChartType => series.type ?? chart.type

const checkColor = (color: string | undefined, what: string): void => {
  if (color !== undefined && !/^[0-9A-Fa-f]{6}$/.test(color)) {
    throw unsupported(`${what} is a hex RGB color, got "${color}"`)
  }
}

const checkNumber = (value: number | undefined, what: string, minimum: number, maximum: number): void => {
  if (value !== undefined && !(Number.isFinite(value) && Num.between(value, { minimum, maximum }))) {
    throw unsupported(`${what} is from ${minimum} to ${maximum}, got ${value}`)
  }
}

const checkText = (style: Chart.TextStyle | undefined, what: string): void => {
  if (style === undefined) return
  checkColor(style.color, `The color of ${what}`)
  checkNumber(style.size, `The size of ${what}`, 1, 400)
}

const labelPositions = (type: Chart.ChartType, stacked: boolean): ReadonlyArray<string> => {
  switch (type) {
    case "column":
    case "bar":
      return stacked ? ["center", "insideEnd", "insideBase"] : ["center", "insideEnd", "insideBase", "outsideEnd"]
    case "line":
    case "scatter":
      return ["center", "left", "right", "above", "below"]
    case "pie":
      return ["center", "insideEnd", "outsideEnd", "bestFit"]
    case "area":
    case "doughnut":
      return []
  }
}

const checkLabels = (
  labels: Chart.DataLabels | undefined,
  type: Chart.ChartType,
  stacked: boolean,
  what: string
): void => {
  if (labels === undefined) return
  checkText(labels, what)
  if (labels.percent === true && type !== "pie" && type !== "doughnut") {
    throw unsupported(`Only pies and doughnuts label points with their percent, not a ${type} series`)
  }
  if (labels.position !== undefined) {
    const allowed = labelPositions(type, stacked)
    if (!Arr.contains(allowed, labels.position)) {
      throw unsupported(
        allowed.length === 0
          ? `A ${type} series has no data label positions, got "${labels.position}"`
          : `A ${stacked ? "stacked " : ""}${type} series puts data labels at ${
            Arr.join(allowed, ", ")
          }, not "${labels.position}"`
      )
    }
  }
}

const checkLine = (line: Chart.Line | undefined, what: string): void => {
  if (line === undefined) return
  checkColor(line.color, `${what} color`)
  checkNumber(line.width, `${what} width`, 0, 1584)
  if (line.dash !== undefined && !(line.dash in dashes)) {
    throw unsupported(`Unknown line dash "${String(line.dash)}"`)
  }
}

const checkAxis = (axis: Chart.Axis | undefined, what: string): void => {
  if (axis === undefined) return
  checkText(axis.text, `the ${what} labels`)
  if (typeof axis.title === "object") checkText(axis.title, `the ${what} title`)
  if (typeof axis.gridlines === "object") checkLine(axis.gridlines, `The ${what} gridlines'`)
  if (typeof axis.line === "object") checkLine(axis.line, `The ${what} line's`)
  for (const [name, value] of [["min", axis.min], ["max", axis.max], ["majorUnit", axis.majorUnit]] as const) {
    if (value !== undefined && !Number.isFinite(value)) throw unsupported(`The ${what} ${name} is not finite`)
  }
  if (axis.majorUnit !== undefined && axis.majorUnit <= 0) {
    throw unsupported(`The ${what} majorUnit must be positive, got ${axis.majorUnit}`)
  }
  if (axis.min !== undefined && axis.max !== undefined && axis.min >= axis.max) {
    throw unsupported(`The ${what} min (${axis.min}) must be below its max (${axis.max})`)
  }
  checkNumber(axis.logBase, `The ${what} logBase`, 2, 1000)
  checkNumber(axis.labelRotation, `The ${what} labelRotation`, -90, 90)
}

const checkValues = (values: ReadonlyArray<number | null>, what: string): void => {
  for (const value of values) {
    if (value !== null && !Number.isFinite(value)) {
      throw unsupported(`${what} has a value that is not a finite number: ${value}`)
    }
  }
}

export const validate = (chart: Chart.Chart): void => {
  const type = chart.type
  if (!Arr.contains(chartTypes, type)) throw unsupported(`Unknown chart type "${String(type)}"`)
  if (chart.series.length === 0) throw unsupported(`A ${type} chart needs at least one series`)
  const isPie = type === "pie" || type === "doughnut"
  const stackable = type === "column" || type === "bar" || type === "line" || type === "area"
  if (type === "pie" && chart.series.length > 1) {
    throw unsupported(`A pie has one series, got ${chart.series.length}; use a doughnut for rings`)
  }
  if (chart.stacking !== undefined) {
    if (!stackable) throw unsupported(`A ${type} chart cannot be stacked`)
    if (chart.stacking !== "normal" && chart.stacking !== "percent") {
      throw unsupported(`Unknown stacking "${String(chart.stacking)}"`)
    }
  }
  if (type === "scatter") {
    if (chart.categories !== undefined) {
      throw unsupported("A scatter chart places points with each series' x, not categories")
    }
  } else if (chart.categories === undefined) {
    throw unsupported(`A ${type} chart needs categories`)
  }
  if (
    chart.legend !== undefined && !Arr.contains(["top", "bottom", "left", "right", "none"], chart.legend)
  ) {
    throw unsupported(`Unknown legend position "${String(chart.legend)}"`)
  }
  if (chart.blanks !== undefined && !Arr.contains(["gap", "zero", "span"], chart.blanks)) {
    throw unsupported(`Unknown blanks "${String(chart.blanks)}"`)
  }
  if (typeof chart.title === "object") checkText(chart.title, "the title")
  checkText(chart.text, "the chart's text")
  const hasBars = type === "column" || type === "bar" || Arr.some(chart.series, (s) => s.type === "column")
  if (chart.gapWidth !== undefined && !hasBars) throw unsupported(`A ${type} chart has no bars to set gapWidth for`)
  if (chart.overlap !== undefined && !hasBars) throw unsupported(`A ${type} chart has no bars to set overlap for`)
  checkNumber(chart.gapWidth, "gapWidth", 0, 500)
  checkNumber(chart.overlap, "overlap", -100, 100)
  if (chart.holeSize !== undefined && type !== "doughnut") throw unsupported("Only a doughnut has a holeSize")
  checkNumber(chart.holeSize, "holeSize", 10, 90)
  if (chart.firstSliceAngle !== undefined && !isPie) {
    throw unsupported("Only a pie or doughnut has a firstSliceAngle")
  }
  checkNumber(chart.firstSliceAngle, "firstSliceAngle", 0, 360)
  if (isPie && (chart.categoryAxis !== undefined || chart.valueAxis !== undefined)) {
    throw unsupported(`A ${type} has no axes`)
  }
  const secondary = Arr.filter(chart.series, (s) => s.secondary === true)
  if (chart.secondaryAxis !== undefined && secondary.length === 0) {
    throw unsupported("A secondaryAxis needs a series with secondary: true")
  }
  if (secondary.length === chart.series.length) {
    throw unsupported("At least one series must be on the primary value axis")
  }
  checkAxis(chart.categoryAxis, type === "scatter" ? "x axis" : "category axis")
  checkAxis(chart.valueAxis, "value axis")
  checkAxis(chart.secondaryAxis, "secondary axis")
  if (chart.categoryAxis?.logBase !== undefined && type !== "scatter") {
    throw unsupported("A category axis cannot be logarithmic")
  }
  const count = chart.categories?.length ?? 0
  for (const category of chart.categories ?? []) {
    if (typeof category === "number" && !Number.isFinite(category)) {
      throw unsupported(`A category is not a finite number: ${category}`)
    }
  }
  Arr.forEach(chart.series, (series, index) => {
    const what = `Series ${index + 1} ("${series.name}")`
    const drawn = typeOf(chart, series)
    if (series.type !== undefined) {
      if (!Arr.contains(comboTypes, type)) {
        throw unsupported(`${what}: only series of a column, line or area chart can be drawn as another type`)
      }
      if (!Arr.contains(comboTypes, series.type)) {
        throw unsupported(`${what}: a series is drawn as a column, line or area, not "${String(series.type)}"`)
      }
    }
    if (series.secondary === true && !Arr.contains(secondaryTypes, type)) {
      throw unsupported(`${what}: only a column, bar, line or area chart has a secondary axis`)
    }
    checkValues(series.values, what)
    if (type === "scatter") {
      if (series.x === undefined) throw unsupported(`${what}: a scatter series needs x values`)
      checkValues(series.x, `${what} x`)
      if (series.x.length !== series.values.length) {
        throw unsupported(`${what} has ${series.values.length} values but ${series.x.length} x values`)
      }
    } else {
      if (series.x !== undefined) throw unsupported(`${what}: only a scatter series has x values`)
      if (series.values.length !== count) {
        throw unsupported(`${what} has ${series.values.length} values for ${count} categories`)
      }
    }
    checkColor(series.color, `${what}'s color`)
    for (const color of series.pointColors ?? []) checkColor(color, `${what}'s point color`)
    if (
      series.pointColors !== undefined && !Arr.contains(["column", "bar", "pie", "doughnut"], drawn)
    ) {
      throw unsupported(`${what}: only bars and slices have point colors, not a ${drawn} series`)
    }
    if (series.pointColors !== undefined && series.pointColors.length > series.values.length) {
      throw unsupported(`${what} has more point colors than values`)
    }
    checkLine(series.line, `${what}'s line`)
    if (series.marker !== undefined) {
      if (drawn !== "line" && drawn !== "scatter") {
        throw unsupported(`${what}: only line and scatter series have markers, not a ${drawn} series`)
      }
      if (series.marker.symbol !== undefined && !Arr.contains(markerSymbols, series.marker.symbol)) {
        throw unsupported(`Unknown marker symbol "${String(series.marker.symbol)}"`)
      }
      checkNumber(series.marker.size, `${what}'s marker size`, 2, 72)
      checkColor(series.marker.color, `${what}'s marker color`)
    }
    if (series.smooth !== undefined && drawn !== "line" && drawn !== "scatter") {
      throw unsupported(`${what}: only line and scatter series are smooth, not a ${drawn} series`)
    }
    const stacked = drawn === type && chart.stacking !== undefined
    checkLabels(series.dataLabels, drawn, stacked, `${what}'s data labels`)
    checkLabels(chart.dataLabels, drawn, stacked, "The chart's data labels")
  })
}

// -- writing -----------------------------------------------------------------

const val = (name: string, value: string | number | boolean): Xml.Element =>
  el(name, { val: typeof value === "boolean" ? (value ? "1" : "0") : String(value) })

const solidFill = (color: string): Xml.Element => el("a:solidFill", {}, [el("a:srgbClr", { val: color })])

const runProperties = (name: string, style: Chart.TextStyle | undefined, extra: Record<string, string> = {}) =>
  el(name, {
    ...extra,
    ...(style?.size === undefined ? {} : { sz: String(Math.round(style.size * 100)) }),
    ...(style?.bold === undefined ? {} : { b: style.bold ? "1" : "0" }),
    ...(style?.italic === undefined ? {} : { i: style.italic ? "1" : "0" })
  }, [
    ...(style?.color === undefined ? [] : [solidFill(style.color)]),
    ...(style?.font === undefined ? [] : [el("a:latin", { typeface: style.font })])
  ])

const textProperties = (style: Chart.TextStyle | undefined, rotation?: number): Xml.Element =>
  el("c:txPr", {}, [
    el("a:bodyPr", rotation === undefined ? {} : { rot: String(Math.round(-rotation * 60_000)), vert: "horz" }),
    el("a:lstStyle"),
    el("a:p", {}, [el("a:pPr", {}, [runProperties("a:defRPr", style)]), el("a:endParaRPr", { lang: "en-US" })])
  ])

const titleOf = (title: string | Chart.Title): Chart.Title => typeof title === "string" ? { text: title } : title

const titleElement = (title: string | Chart.Title, defaults: Chart.TextStyle, rotation?: number): Xml.Element => {
  const { text, ...given } = titleOf(title)
  const style = { ...defaults, ...given }
  const lines = Str.split(text, "\n")
  return el("c:title", {}, [
    el("c:tx", {}, [
      el("c:rich", {}, [
        el("a:bodyPr", rotation === undefined ? {} : { rot: String(rotation * 60_000), vert: "horz" }),
        el("a:lstStyle"),
        ...Arr.map(lines, (line) =>
          el("a:p", {}, [
            el("a:pPr", {}, [runProperties("a:defRPr", style)]),
            el("a:r", {}, [runProperties("a:rPr", style, { lang: "en-US" }), el("a:t", {}, [sanitizeXml10(line)])])
          ]))
      ])
    ]),
    val("c:overlay", false)
  ])
}

const lineElement = (line: Chart.Line | undefined, color: string | undefined, round: boolean): Xml.Element =>
  el(
    "a:ln",
    {
      ...(line?.width === undefined ? {} : { w: String(Math.round(line.width * 12_700)) }),
      ...(round ? { cap: "rnd" } : {})
    },
    [
      ...((line?.color ?? color) === undefined ? [] : [solidFill((line?.color ?? color)!)]),
      ...(line?.dash === undefined || line.dash === "solid" ? [] : [el("a:prstDash", { val: dashes[line.dash] })]),
      ...(round ? [el("a:round")] : [])
    ]
  )

/** The shape properties of a series or point drawn as `type`. */
const seriesShape = (
  type: Chart.ChartType,
  color: string | undefined,
  line: Chart.Line | undefined
): ReadonlyArray<Xml.Element> => {
  if (type === "line") {
    return color === undefined && line === undefined ? [] : [el("c:spPr", {}, [lineElement(line, color, true)])]
  }
  if (type === "scatter") {
    // Points are drawn alone unless the series has a line
    return [
      el("c:spPr", {}, [
        line === undefined ? el("a:ln", { w: "19050" }, [el("a:noFill")]) : lineElement(line, color, true)
      ])
    ]
  }
  if (color === undefined && line === undefined) return []
  return [
    el("c:spPr", {}, [
      ...(color === undefined ? [] : [solidFill(color)]),
      ...(line === undefined ? [] : [lineElement(line, color, false)])
    ])
  ]
}

const markerElement = (series: Chart.Series, type: Chart.ChartType): ReadonlyArray<Xml.Element> => {
  if (type !== "line" && type !== "scatter") return []
  const marker = series.marker
  if (marker === undefined && type === "line") return [el("c:marker", {}, [val("c:symbol", "none")])]
  const color = marker?.color ?? series.color
  // Without a symbol, the application picks one
  if (marker === undefined && color === undefined) return []
  return [
    el("c:marker", {}, [
      ...(marker?.symbol === undefined ? [] : [val("c:symbol", marker.symbol)]),
      ...(marker?.size === undefined ? [] : [val("c:size", Math.round(marker.size))]),
      ...(color === undefined ? [] : [el("c:spPr", {}, [solidFill(color), el("a:ln", {}, [solidFill(color)])])])
    ])
  ]
}

const labelsElement = (labels: Chart.DataLabels, format: string | undefined): Xml.Element => {
  const numberFormat = labels.numberFormat ?? format
  const styled = labels.font !== undefined || labels.size !== undefined || labels.color !== undefined ||
    labels.bold !== undefined || labels.italic !== undefined
  return el("c:dLbls", {}, [
    ...(numberFormat === undefined
      ? []
      : [el("c:numFmt", { formatCode: numberFormat, sourceLinked: labels.numberFormat === undefined ? "1" : "0" })]),
    el("c:spPr", {}, [el("a:noFill"), el("a:ln", {}, [el("a:noFill")])]),
    ...(styled ? [textProperties(labels)] : []),
    ...(labels.position === undefined ? [] : [val("c:dLblPos", positions[labels.position]!)]),
    val("c:showLegendKey", false),
    val("c:showVal", labels.value === true),
    val("c:showCatName", labels.category === true),
    val("c:showSerName", labels.series === true),
    val("c:showPercent", labels.percent === true),
    val("c:showBubbleSize", false),
    ...(labels.separator === undefined ? [] : [el("c:separator", {}, [labels.separator])])
  ])
}

const pointsOf = (cache: string, values: ReadonlyArray<string | number | null>, format?: string) =>
  el(cache, {}, [
    ...(format === undefined ? [] : [el("c:formatCode", {}, [format])]),
    val("c:ptCount", values.length),
    ...Arr.flatMap(
      values,
      (value, idx) =>
        value === null
          ? []
          : [
            el("c:pt", { idx: String(idx) }, [
              el("c:v", {}, [typeof value === "string" ? sanitizeXml10(value) : String(value)])
            ])
          ]
    )
  ])

const numbers = (
  values: ReadonlyArray<number | null>,
  format: string | undefined,
  formula: string | undefined
): Xml.Element =>
  formula === undefined
    ? pointsOf("c:numLit", values, format ?? "General")
    : el("c:numRef", {}, [el("c:f", {}, [formula]), pointsOf("c:numCache", values, format ?? "General")])

const labelsOfCategories = (
  categories: ReadonlyArray<string | number>,
  formula: string | undefined
): Xml.Element => {
  const numeric = Arr.every(categories, (category) => typeof category === "number")
  if (numeric) return numbers(categories as ReadonlyArray<number>, undefined, formula)
  const texts = Arr.map(categories, String)
  return formula === undefined
    ? pointsOf("c:strLit", texts)
    : el("c:strRef", {}, [el("c:f", {}, [formula]), pointsOf("c:strCache", texts)])
}

interface Plot {
  readonly type: Chart.ChartType
  readonly secondary: boolean
  readonly series: ReadonlyArray<readonly [Chart.Series, number]>
}

const plotsOf = (chart: Chart.Chart): ReadonlyArray<Plot> => {
  const plots: Array<{ type: Chart.ChartType; secondary: boolean; series: Array<readonly [Chart.Series, number]> }> = []
  Arr.forEach(chart.series, (series, index) => {
    const type = typeOf(chart, series)
    const secondary = series.secondary === true
    const plot = Arr.findFirst(plots, (p) => p.type === type && p.secondary === secondary)
    if (plot._tag === "Some") plot.value.series.push([series, index])
    else plots.push({ type, secondary, series: [[series, index]] })
  })
  // Plots on the primary axes come first, so the axes they define are the primary ones
  return [...Arr.filter(plots, (p) => !p.secondary), ...Arr.filter(plots, (p) => p.secondary)]
}

const axisIds = { category: "1001", value: "1002", secondaryCategory: "1003", secondaryValue: "1004" }

const groupingOf = (chart: Chart.Chart, plot: Plot, standard: string): string =>
  plot.type !== chart.type || chart.stacking === undefined
    ? standard
    : chart.stacking === "normal"
    ? "stacked"
    : "percentStacked"

const seriesElement = (
  chart: Chart.Chart,
  plotType: Chart.ChartType,
  series: Chart.Series,
  index: number,
  source: Source | undefined,
  rows: number
): Xml.Element => {
  const scatter = plotType === "scatter"
  // The table's columns: one for categories, then one for each series, or two for each scatter series
  const valueColumn = scatter ? index * 2 + 1 : index + 1
  // A scatter series' ranges cover its own points; other series have one for each category
  const count = scatter ? series.values.length : rows
  const name = source === undefined
    ? el("c:tx", {}, [el("c:v", {}, [sanitizeXml10(series.name)])])
    : el("c:tx", {}, [
      el("c:strRef", {}, [
        el("c:f", {}, [rangeRef(source, valueColumn, 0, 0)]),
        pointsOf("c:strCache", [series.name])
      ])
    ])
  const valuesRef = source === undefined || count === 0 ? undefined : rangeRef(source, valueColumn, 1, count)
  const labels = series.dataLabels ?? chart.dataLabels
  const isBar = plotType === "column" || plotType === "bar"
  const points = Arr.flatMap(series.pointColors ?? [], (color, idx) =>
    color === undefined ? [] : [
      el("c:dPt", {}, [
        val("c:idx", idx),
        ...(isBar ? [val("c:invertIfNegative", false)] : []),
        val("c:bubble3D", false),
        ...seriesShape(plotType, color, series.line)
      ])
    ])
  const data = scatter
    ? [
      el("c:xVal", {}, [
        numbers(
          series.x ?? [],
          undefined,
          source === undefined || count === 0 ? undefined : rangeRef(source, valueColumn - 1, 1, count)
        )
      ]),
      el("c:yVal", {}, [numbers(series.values, series.numberFormat, valuesRef)])
    ]
    : [
      el("c:cat", {}, [
        labelsOfCategories(
          chart.categories ?? [],
          source === undefined || rows === 0 ? undefined : rangeRef(source, 0, 1, rows)
        )
      ]),
      el("c:val", {}, [numbers(series.values, series.numberFormat, valuesRef)])
    ]
  return el("c:ser", {}, [
    val("c:idx", index),
    val("c:order", index),
    name,
    ...seriesShape(plotType, series.color, series.line),
    ...(isBar ? [val("c:invertIfNegative", false)] : []),
    ...markerElement(series, plotType),
    ...points,
    ...(labels === undefined ? [] : [labelsElement(labels, series.numberFormat)]),
    ...data,
    ...(plotType === "line" || scatter ? [val("c:smooth", series.smooth === true)] : [])
  ])
}

const plotElement = (chart: Chart.Chart, plot: Plot, source: Source | undefined, rows: number): Xml.Element => {
  // Labels for the whole chart are set on each plot, and on each series for applications that only read those
  const series = [
    ...Arr.map(plot.series, ([s, index]) => seriesElement(chart, plot.type, s, index, source, rows)),
    ...(chart.dataLabels === undefined ? [] : [labelsElement(chart.dataLabels, undefined)])
  ]
  const axes = plot.secondary
    ? [val("c:axId", axisIds.secondaryCategory), val("c:axId", axisIds.secondaryValue)]
    : [val("c:axId", axisIds.category), val("c:axId", axisIds.value)]
  switch (plot.type) {
    case "column":
    case "bar": {
      const grouping = groupingOf(chart, plot, "clustered")
      const overlap = grouping === "clustered" ? chart.overlap : 100
      return el("c:barChart", {}, [
        val("c:barDir", plot.type === "column" ? "col" : "bar"),
        val("c:grouping", grouping),
        val("c:varyColors", false),
        ...series,
        val("c:gapWidth", Math.round(chart.gapWidth ?? 150)),
        ...(overlap === undefined ? [] : [val("c:overlap", Math.round(overlap))]),
        ...axes
      ])
    }
    case "line":
      return el("c:lineChart", {}, [
        val("c:grouping", groupingOf(chart, plot, "standard")),
        val("c:varyColors", false),
        ...series,
        val("c:marker", true),
        ...axes
      ])
    case "area":
      return el("c:areaChart", {}, [
        val("c:grouping", groupingOf(chart, plot, "standard")),
        val("c:varyColors", false),
        ...series,
        ...axes
      ])
    case "pie":
      return el("c:pieChart", {}, [
        val("c:varyColors", true),
        ...series,
        val("c:firstSliceAng", Math.round(chart.firstSliceAngle ?? 0))
      ])
    case "doughnut":
      return el("c:doughnutChart", {}, [
        val("c:varyColors", true),
        ...series,
        val("c:firstSliceAng", Math.round(chart.firstSliceAngle ?? 0)),
        val("c:holeSize", Math.round(chart.holeSize ?? 50))
      ])
    case "scatter":
      return el("c:scatterChart", {}, [
        val("c:scatterStyle", "lineMarker"),
        val("c:varyColors", false),
        ...series,
        ...axes
      ])
  }
}

// The strokes of an axis and its gridlines where the chart doesn't say
const axisStroke = { color: "BFBFBF", width: 0.75 }
const gridStroke = { color: "D9D9D9", width: 0.75 }

/** The shape properties of an axis or its gridlines, with `defaults` for what `line` leaves out. */
const strokeShape = (line: boolean | Chart.Line, defaults: typeof axisStroke): Xml.Element =>
  el("c:spPr", {}, [
    line === false
      ? el("a:ln", {}, [el("a:noFill")])
      : lineElement(
        line === true ? defaults : { ...line, width: line.width ?? defaults.width },
        defaults.color,
        false
      )
  ])

interface AxisLayout {
  readonly id: string
  readonly cross: string
  readonly position: "b" | "l" | "r" | "t"
  readonly deleted: boolean
  readonly crosses: "autoZero" | "max"
}

const axisHead = (
  axis: Chart.Axis | undefined,
  layout: AxisLayout,
  gridDefault: boolean,
  text: Chart.TextStyle | undefined,
  titleRotation: number | undefined
): ReadonlyArray<Xml.Element> => [
  val("c:axId", layout.id),
  el("c:scaling", {}, [
    ...(axis?.logBase === undefined ? [] : [val("c:logBase", axis.logBase)]),
    val("c:orientation", axis?.reverse === true ? "maxMin" : "minMax"),
    ...(axis?.max === undefined ? [] : [val("c:max", axis.max)]),
    ...(axis?.min === undefined ? [] : [val("c:min", axis.min)])
  ]),
  val("c:delete", layout.deleted || axis?.visible === false),
  val("c:axPos", layout.position),
  ...((axis?.gridlines ?? gridDefault) === false
    ? []
    : [el("c:majorGridlines", {}, [strokeShape(axis?.gridlines ?? true, gridStroke)])]),
  ...(axis?.title === undefined ? [] : [titleElement(axis.title, text ?? {}, titleRotation)])
]

const axisTail = (axis: Chart.Axis | undefined, layout: AxisLayout, text: Chart.TextStyle | undefined) => [
  val("c:majorTickMark", "out"),
  val("c:minorTickMark", "none"),
  val("c:tickLblPos", "nextTo"),
  strokeShape(axis?.line ?? true, axisStroke),
  ...(axis?.text !== undefined || axis?.labelRotation !== undefined || text !== undefined
    ? [textProperties({ ...text, ...axis?.text }, axis?.labelRotation)]
    : []),
  val("c:crossAx", layout.cross),
  val("c:crosses", layout.crosses)
]

const numberFormatElement = (format: string | undefined, linked: string | undefined): Xml.Element =>
  format !== undefined
    ? el("c:numFmt", { formatCode: format, sourceLinked: "0" })
    : el("c:numFmt", { formatCode: linked ?? "General", sourceLinked: "1" })

const categoryAxisElement = (axis: Chart.Axis | undefined, layout: AxisLayout, text: Chart.TextStyle | undefined) =>
  el("c:catAx", {}, [
    ...axisHead(axis, layout, false, text, layout.position === "l" || layout.position === "r" ? -90 : undefined),
    ...(axis?.numberFormat === undefined ? [] : [numberFormatElement(axis.numberFormat, undefined)]),
    ...axisTail(axis, layout, text),
    val("c:auto", true),
    val("c:lblAlgn", "ctr"),
    val("c:lblOffset", 100),
    val("c:noMultiLvlLbl", false)
  ])

const valueAxisElement = (
  axis: Chart.Axis | undefined,
  layout: AxisLayout,
  text: Chart.TextStyle | undefined,
  options: { readonly grid: boolean; readonly between: "between" | "midCat"; readonly linked: string | undefined }
) =>
  el("c:valAx", {}, [
    ...axisHead(
      axis,
      layout,
      options.grid,
      text,
      layout.position === "l" || layout.position === "r" ? -90 : undefined
    ),
    numberFormatElement(axis?.numberFormat, options.linked),
    ...axisTail(axis, layout, text),
    val("c:crossBetween", options.between),
    ...(axis?.majorUnit === undefined ? [] : [val("c:majorUnit", axis.majorUnit)])
  ])

const axesOf = (chart: Chart.Chart, plots: ReadonlyArray<Plot>): ReadonlyArray<Xml.Element> => {
  const text = chart.text
  if (chart.type === "pie" || chart.type === "doughnut") return []
  const formatOn = (secondary: boolean): string | undefined =>
    chart.stacking === "percent" && !secondary
      ? "0%"
      : Arr.filter(chart.series, (s) => (s.secondary === true) === secondary)[0]?.numberFormat
  if (chart.type === "scatter") {
    return [
      valueAxisElement(
        chart.categoryAxis,
        {
          id: axisIds.category,
          cross: axisIds.value,
          position: "b",
          deleted: false,
          crosses: "autoZero"
        },
        text,
        { grid: false, between: "midCat", linked: undefined }
      ),
      valueAxisElement(
        chart.valueAxis,
        {
          id: axisIds.value,
          cross: axisIds.category,
          position: "l",
          deleted: false,
          crosses: "autoZero"
        },
        text,
        { grid: true, between: "midCat", linked: formatOn(false) }
      )
    ]
  }
  const horizontal = chart.type === "bar"
  const between = plots[0]?.type === "area" && plots.length === 1 ? "midCat" : "between"
  const primary = [
    categoryAxisElement(chart.categoryAxis, {
      id: axisIds.category,
      cross: axisIds.value,
      position: horizontal ? "l" : "b",
      deleted: false,
      crosses: "autoZero"
    }, text),
    valueAxisElement(
      chart.valueAxis,
      {
        id: axisIds.value,
        cross: axisIds.category,
        position: horizontal ? "b" : "l",
        deleted: false,
        // With the categories reversed, the values stay where they were
        crosses: chart.categoryAxis?.reverse === true ? "max" : "autoZero"
      },
      text,
      { grid: true, between, linked: formatOn(false) }
    )
  ]
  if (!Arr.some(plots, (plot) => plot.secondary)) return primary
  return [
    ...primary,
    categoryAxisElement(
      { reverse: chart.categoryAxis?.reverse },
      {
        id: axisIds.secondaryCategory,
        cross: axisIds.secondaryValue,
        position: horizontal ? "l" : "b",
        deleted: true,
        crosses: "autoZero"
      },
      text
    ),
    valueAxisElement(
      chart.secondaryAxis,
      {
        id: axisIds.secondaryValue,
        cross: axisIds.secondaryCategory,
        position: horizontal ? "t" : "r",
        deleted: false,
        // The far end of the categories, which is their start when they are reversed
        crosses: chart.categoryAxis?.reverse === true ? "autoZero" : "max"
      },
      text,
      { grid: false, between, linked: formatOn(true) }
    )
  ]
}

const legendPositions = { top: "t", bottom: "b", left: "l", right: "r" } as const

/**
 * The `c:chartSpace` of a chart. With a `source`, the chart's data refers to the
 * table at that place; without one, the data is written into the chart alone.
 */
export const chartSpace = (
  chart: Chart.Chart,
  options: { readonly source?: Source | undefined; readonly externalData?: string | undefined }
): Xml.Element => {
  validate(chart)
  const plots = plotsOf(chart)
  const rows = chart.type === "scatter"
    ? Arr.reduce(chart.series, 0, (max, series) => Math.max(max, series.values.length))
    : chart.categories?.length ?? 0
  const legend = chart.legend ?? "bottom"
  const text = chart.text
  return el("c:chartSpace", { "xmlns:c": chartNs, "xmlns:a": drawingNs, "xmlns:r": relationshipsNs }, [
    val("c:date1904", false),
    val("c:lang", "en-US"),
    val("c:roundedCorners", false),
    el("c:chart", {}, [
      ...(chart.title === undefined
        ? [val("c:autoTitleDeleted", true)]
        : [titleElement(chart.title, text ?? {}), val("c:autoTitleDeleted", false)]),
      el("c:plotArea", {}, [
        el("c:layout"),
        ...Arr.map(plots, (plot) => plotElement(chart, plot, options.source, rows)),
        ...axesOf(chart, plots)
      ]),
      ...(legend === "none"
        ? []
        : [
          el("c:legend", {}, [
            val("c:legendPos", legendPositions[legend]),
            val("c:overlay", false),
            ...(text === undefined ? [] : [textProperties(text)])
          ])
        ]),
      val("c:plotVisOnly", true),
      val("c:dispBlanksAs", chart.blanks ?? "gap")
    ]),
    el("c:spPr", {}, [solidFill("FFFFFF"), el("a:ln", {}, [el("a:noFill")])]),
    ...(text === undefined ? [] : [textProperties(text)]),
    ...(options.externalData === undefined
      ? []
      : [el("c:externalData", { "r:id": options.externalData }, [val("c:autoUpdate", false)])])
  ])
}

// -- reading -----------------------------------------------------------------

/** Reads the values of a formula from the cells it refers to, when the chart keeps no copy. */
export type Resolve = (formula: string) => ReadonlyArray<string | number | null> | undefined

const isTrue = (value: string): boolean => value === "1" || value === "true"

// CT_Boolean is true when `val` is left out
const flag = (element: Xml.Element | undefined): boolean | undefined =>
  element === undefined ? undefined : element.attributes.val === undefined ? true : isTrue(element.attributes.val)

const valueOf = (element: Xml.Element | undefined): string | undefined => element?.attributes.val

const numberOf = (element: Xml.Element | undefined): number | undefined => {
  const raw = valueOf(element)
  if (raw === undefined) return undefined
  const n = Number(raw)
  return Number.isFinite(n) ? n : undefined
}

const pointValues = (cache: Xml.Element): ReadonlyArray<string | undefined> => {
  const count = numberOf(child(cache, "c:ptCount")) ?? 0
  const out: Array<string | undefined> = Arr.makeBy(
    Num.clamp(count, { minimum: 0, maximum: 1_048_576 }),
    () => undefined
  )
  for (const pt of childrenNamed(cache, "c:pt")) {
    const idx = Number(pt.attributes.idx)
    if (Number.isInteger(idx) && idx >= 0) out[idx] = ownText(child(pt, "c:v"))
  }
  return out
}

const toNumbers = (values: ReadonlyArray<string | number | null | undefined>): ReadonlyArray<number | null> =>
  Arr.map(values, (value) => {
    if (value === undefined || value === null || value === "") return null
    const n = typeof value === "number" ? value : Number(value)
    return Number.isFinite(n) ? n : null
  })

interface DataRead {
  readonly values: ReadonlyArray<string | number | null | undefined>
  readonly format: string | undefined
  readonly numeric: boolean
}

/** Reads the points of `c:cat`, `c:val`, `c:xVal` or `c:yVal`. */
const readData = (holder: Xml.Element | undefined, resolve: Resolve | undefined): DataRead | undefined => {
  if (holder === undefined) return undefined
  for (const source of elements(holder)) {
    const numeric = source.name === "c:numRef" || source.name === "c:numLit"
    if (source.name === "c:numLit" || source.name === "c:strLit") {
      return { values: pointValues(source), format: ownText(child(source, "c:formatCode")) || undefined, numeric }
    }
    if (source.name === "c:numRef" || source.name === "c:strRef" || source.name === "c:multiLvlStrRef") {
      const cache = child(
        source,
        source.name === "c:numRef" ? "c:numCache" : source.name === "c:strRef"
          ? "c:strCache"
          : "c:multiLvlStrCache"
      )
      if (cache !== undefined && source.name === "c:multiLvlStrRef") {
        const level = child(cache, "c:lvl")
        const count = numberOf(child(cache, "c:ptCount")) ?? 0
        return level === undefined ? undefined : {
          values: pointValues(withCount(level, count)),
          format: undefined,
          numeric: false
        }
      }
      if (cache !== undefined) {
        return { values: pointValues(cache), format: ownText(child(cache, "c:formatCode")) || undefined, numeric }
      }
      const formula = ownText(child(source, "c:f"))
      const resolved = formula === "" || resolve === undefined ? undefined : resolve(formula)
      if (resolved !== undefined) return { values: resolved, format: undefined, numeric }
      return undefined
    }
  }
  return undefined
}

const withCount = (level: Xml.Element, count: number): Xml.Element =>
  el(level.name, level.attributes, [val("c:ptCount", count), ...level.children])

const colorIn = (element: Xml.Element | undefined): string | undefined => {
  const fill = child(element, "a:solidFill")
  const rgb = child(fill, "a:srgbClr")?.attributes.val
  return rgb !== undefined && /^[0-9A-Fa-f]{6}$/.test(rgb) ? Str.toUpperCase(rgb) : undefined
}

const dashNames = new Map(Arr.map(Rec.toEntries(dashes), ([name, code]) => [code, name as Chart.LineDash] as const))
dashNames.set("sysDash", "dash")
dashNames.set("sysDashDot", "dashDot")
dashNames.set("sysDashDotDot", "longDashDotDot")

const readLine = (ln: Xml.Element | undefined): Chart.Line | undefined => {
  if (ln === undefined || child(ln, "a:noFill") !== undefined) return undefined
  const width = ln.attributes.w === undefined ? undefined : Number(ln.attributes.w) / 12_700
  const dash = dashNames.get(valueOf(child(ln, "a:prstDash")) ?? "solid")
  const color = colorIn(ln)
  const line: Chart.Line = {
    ...(color === undefined ? {} : { color }),
    ...(width === undefined || !Number.isFinite(width) ? {} : { width }),
    ...(dash === undefined || dash === "solid" ? {} : { dash })
  }
  return isEmpty(line) ? undefined : line
}

const readStyle = (properties: Xml.Element | undefined): Chart.TextStyle => {
  if (properties === undefined) return {}
  const size = properties.attributes.sz === undefined ? undefined : Number(properties.attributes.sz) / 100
  const color = colorIn(properties)
  const font = child(properties, "a:latin")?.attributes.typeface
  const bold = properties.attributes.b === undefined ? undefined : isTrue(properties.attributes.b)
  const italic = properties.attributes.i === undefined ? undefined : isTrue(properties.attributes.i)
  return {
    ...(font === undefined || Str.startsWith("+")(font) ? {} : { font }),
    ...(size === undefined || !Number.isFinite(size) ? {} : { size }),
    ...(color === undefined ? {} : { color }),
    ...(bold === undefined ? {} : { bold }),
    ...(italic === undefined ? {} : { italic })
  }
}

const textStyleOf = (txPr: Xml.Element | undefined): Chart.TextStyle | undefined => {
  const style = readStyle(descend(txPr, "a:p", "a:pPr", "a:defRPr"))
  return isEmpty(style) ? undefined : style
}

/**
 * A title's text and look. A title linked to a cell shows the cell's text, and a
 * title without text shows what the application puts there, `auto`.
 */
const readTitle = (
  title: Xml.Element | undefined,
  resolve: Resolve | undefined,
  auto: string
): string | Chart.Title | undefined => {
  if (title === undefined) return undefined
  const tx = child(title, "c:tx")
  const rich = child(tx, "c:rich")
  if (tx === undefined) return auto
  if (rich === undefined) {
    const linked = readData(tx, resolve)
    return linked === undefined
      ? auto
      : Arr.join(Arr.map(linked.values, (v) => v === null || v === undefined ? "" : String(v)), "")
  }
  const paragraphs = childrenNamed(rich, "a:p")
  const text = Arr.join(
    Arr.map(paragraphs, (p) => Arr.join(Arr.map(descendants(p, "a:t"), (t) => ownText(t)), "")),
    "\n"
  )
  const first = paragraphs[0]
  const style = {
    ...readStyle(descend(first, "a:pPr", "a:defRPr")),
    ...readStyle(first === undefined ? undefined : descend(childrenNamed(first, "a:r")[0], "a:rPr"))
  }
  return isEmpty(style) ? text : { text, ...style }
}

const positionNames = new Map(Arr.map(Rec.toEntries(positions), ([name, code]) => [code, name] as const))

/** The labels a `c:dLbls` shows, `"off"` when it turns them off, or `undefined` when there is none. */
const readLabels = (dLbls: Xml.Element | undefined): Chart.DataLabels | "off" | undefined => {
  if (dLbls === undefined) return undefined
  if (flag(child(dLbls, "c:delete")) === true) return "off"
  const numFmt = child(dLbls, "c:numFmt")
  const position = positionNames.get(valueOf(child(dLbls, "c:dLblPos")) ?? "")
  const separator = child(dLbls, "c:separator")
  const labels = {
    ...(flag(child(dLbls, "c:showVal")) === true ? { value: true } : {}),
    ...(flag(child(dLbls, "c:showCatName")) === true ? { category: true } : {}),
    ...(flag(child(dLbls, "c:showSerName")) === true ? { series: true } : {}),
    ...(flag(child(dLbls, "c:showPercent")) === true ? { percent: true } : {})
  }
  if (isEmpty(labels)) return "off"
  return {
    ...labels,
    ...(numFmt === undefined || numFmt.attributes.sourceLinked === "1"
      ? {}
      : { numberFormat: numFmt.attributes.formatCode ?? "General" }),
    ...(separator === undefined ? {} : { separator: ownText(separator) }),
    ...(position === undefined ? {} : { position: position as NonNullable<Chart.DataLabels["position"]> }),
    ...textStyleOf(child(dLbls, "c:txPr"))
  }
}

/** Drops the points at the end of a scatter series that have neither an x nor a value, which some producers pad with. */
const trimPoints = (
  values: ReadonlyArray<number | null>,
  x: ReadonlyArray<number | null> | undefined
): { readonly values: ReadonlyArray<number | null>; readonly x: ReadonlyArray<number | null> | undefined } => {
  if (x === undefined) return { values, x }
  let length = Math.max(values.length, x.length)
  while (length > 0 && (values[length - 1] ?? null) === null && (x[length - 1] ?? null) === null) length--
  const fit = (list: ReadonlyArray<number | null>) => Arr.makeBy(length, (i) => list[i] ?? null)
  return { values: fit(values), x: fit(x) }
}

const sameLabels = (a: Chart.DataLabels, b: Chart.DataLabels): boolean => {
  const left = a as Readonly<Record<string, unknown>>
  const right = b as Readonly<Record<string, unknown>>
  const keys = new Set([...Rec.keys(left), ...Rec.keys(right)])
  return Arr.every([...keys], (key) => left[key] === right[key])
}

const plotTypes: { readonly [name: string]: Chart.ChartType | "bar?" } = {
  "c:barChart": "bar?",
  "c:bar3DChart": "bar?",
  "c:lineChart": "line",
  "c:line3DChart": "line",
  "c:areaChart": "area",
  "c:area3DChart": "area",
  "c:pieChart": "pie",
  "c:pie3DChart": "pie",
  "c:doughnutChart": "doughnut",
  "c:scatterChart": "scatter"
}

const plotTypeOf = (plot: Xml.Element): Chart.ChartType | undefined => {
  const type = plotTypes[plot.name]
  if (type === "bar?") return valueOf(child(plot, "c:barDir")) === "bar" ? "bar" : "column"
  return type
}

/** How an axis or its gridlines are drawn: not at all, plainly, or with what differs from `defaults`. */
const readStroke = (element: Xml.Element | undefined, defaults: typeof axisStroke): boolean | Chart.Line => {
  const ln = descend(element, "c:spPr", "a:ln")
  if (child(ln, "a:noFill") !== undefined) return false
  const line = readLine(ln)
  if (line === undefined) return true
  const { color, width, ...rest } = line
  const styled: Chart.Line = {
    ...(color === undefined || color === defaults.color ? {} : { color }),
    ...(width === undefined || width === defaults.width ? {} : { width }),
    ...rest
  }
  return isEmpty(styled) ? true : styled
}

const readAxis = (
  axis: Xml.Element | undefined,
  resolve: Resolve | undefined,
  defaults: { readonly gridlines: boolean; readonly linked: boolean }
): Chart.Axis | undefined => {
  if (axis === undefined) return undefined
  const scaling = child(axis, "c:scaling")
  const numFmt = child(axis, "c:numFmt")
  const title = readTitle(child(axis, "c:title"), resolve, "Axis Title")
  // Excel writes -60000000 for a rotation it leaves to itself
  const rawRotation = descend(axis, "c:txPr", "a:bodyPr")?.attributes.rot
  const parsedRotation = rawRotation === undefined ? undefined : Number(rawRotation)
  const rotation = parsedRotation !== undefined && Number.isFinite(parsedRotation) &&
      Num.between(parsedRotation, { minimum: -5_400_000, maximum: 5_400_000 })
    ? parsedRotation
    : undefined
  const majorGridlines = child(axis, "c:majorGridlines")
  const gridlines = majorGridlines === undefined ? false : readStroke(majorGridlines, gridStroke)
  const line = readStroke(axis, axisStroke)
  const min = numberOf(child(scaling, "c:min"))
  const max = numberOf(child(scaling, "c:max"))
  const majorUnit = numberOf(child(axis, "c:majorUnit"))
  const logBase = numberOf(child(scaling, "c:logBase"))
  const text = textStyleOf(child(axis, "c:txPr"))
  const read: Chart.Axis = {
    ...(title === undefined ? {} : { title }),
    ...(numFmt === undefined || numFmt.attributes.sourceLinked === "1" || numFmt.attributes.formatCode === undefined
      ? {}
      : { numberFormat: numFmt.attributes.formatCode }),
    ...(min === undefined ? {} : { min }),
    ...(max === undefined ? {} : { max }),
    ...(majorUnit === undefined ? {} : { majorUnit }),
    ...(logBase === undefined ? {} : { logBase }),
    ...(gridlines === defaults.gridlines ? {} : { gridlines }),
    ...(line === true ? {} : { line }),
    ...(valueOf(child(scaling, "c:orientation")) === "maxMin" ? { reverse: true } : {}),
    ...(flag(child(axis, "c:delete")) === true ? { visible: false } : {}),
    ...(rotation === undefined || !Number.isFinite(rotation) || rotation === 0
      ? {}
      : { labelRotation: -rotation / 60_000 }),
    ...(text === undefined ? {} : { text })
  }
  return isEmpty(read) ? undefined : read
}

const readSeries = (
  ser: Xml.Element,
  plotType: Chart.ChartType,
  markersOn: boolean,
  plotLabels: Chart.DataLabels | undefined,
  resolve: Resolve | undefined
): { readonly series: Chart.Series; readonly categories: DataRead | undefined } => {
  const tx = child(ser, "c:tx")
  const nameRead = child(tx, "c:v") === undefined ? readData(tx, resolve) : undefined
  const name = child(tx, "c:v") !== undefined
    ? ownText(child(tx, "c:v"))
    : String(nameRead?.values[0] ?? "")
  const scatter = plotType === "scatter"
  const values = readData(child(ser, scatter ? "c:yVal" : "c:val"), resolve)
  const x = scatter ? readData(child(ser, "c:xVal"), resolve) : undefined
  const categories = scatter ? undefined : readData(child(ser, "c:cat"), resolve)
  const spPr = child(ser, "c:spPr")
  const lineLike = plotType === "line" || scatter
  const color = lineLike ? colorIn(child(spPr, "a:ln")) : colorIn(spPr)
  const ln = child(spPr, "a:ln")
  const stroke = readLine(ln)
  const withoutColor: Chart.Line | undefined = stroke === undefined
    ? undefined
    : {
      ...(stroke.width === undefined ? {} : { width: stroke.width }),
      ...(stroke.dash === undefined ? {} : { dash: stroke.dash })
    }
  // A scatter series is joined by a line unless its line has no fill
  const line = plotType === "line"
    ? withoutColor
    : scatter
    ? (ln !== undefined && child(ln, "a:noFill") !== undefined ? undefined : withoutColor ?? {})
    : stroke
  const markerElement = child(ser, "c:marker")
  const symbol = valueOf(child(markerElement, "c:symbol"))
  const markerSize = numberOf(child(markerElement, "c:size"))
  const markerColor = colorIn(child(markerElement, "c:spPr"))
  // A line shows markers unless they are turned off; a scatter series always does
  const shown: Chart.Marker | undefined = !lineLike || symbol === "none" || (plotType === "line" && !markersOn)
    ? undefined
    : {
      ...(symbol === undefined || !Arr.contains(markerSymbols, symbol)
        ? {}
        : { symbol: symbol as NonNullable<Chart.Marker["symbol"]> }),
      ...(markerSize === undefined ? {} : { size: markerSize }),
      ...(markerColor === undefined || markerColor === color ? {} : { color: markerColor })
    }
  const marker = scatter && shown !== undefined && isEmpty(shown) ? undefined : shown
  const pointColors: Array<string | undefined> = []
  for (const dPt of childrenNamed(ser, "c:dPt")) {
    const idx = numberOf(child(dPt, "c:idx"))
    const pointColor = colorIn(child(dPt, "c:spPr"))
    if (idx === undefined || pointColor === undefined || idx < 0 || idx > 1_048_576) continue
    while (pointColors.length < idx) pointColors.push(undefined)
    pointColors[idx] = pointColor
  }
  const points = trimPoints(toNumbers(values?.values ?? []), x === undefined ? undefined : toNumbers(x.values))
  // A series sets its own labels when they differ from the plot's, including none at all
  const own = readLabels(child(ser, "c:dLbls"))
  const labels = own === undefined
    ? undefined
    : own === "off"
    ? (plotLabels === undefined ? undefined : {})
    : plotLabels !== undefined && sameLabels(own, plotLabels)
    ? undefined
    : own
  const format = values?.format === undefined || values.format === "General" ? undefined : values.format
  const series: Chart.Series = {
    name,
    values: points.values,
    ...(points.x === undefined ? {} : { x: points.x }),
    ...(color === undefined ? {} : { color }),
    ...(pointColors.length === 0 ? {} : { pointColors }),
    ...(line === undefined || (!scatter && isEmpty(line)) ? {} : { line }),
    ...(marker === undefined ? {} : { marker }),
    ...(lineLike && flag(child(ser, "c:smooth")) === true ? { smooth: true } : {}),
    ...(labels === undefined ? {} : { dataLabels: labels }),
    ...(format === undefined ? {} : { numberFormat: format })
  }
  return { series, categories }
}

/**
 * Reads a `c:chartSpace` into a chart, or `undefined` when none of its plots is a
 * kind the model has (radar, bubble, stock and surface charts).
 */
export const readChart = (chartSpace: Xml.Element, resolve?: Resolve): Chart.Chart | undefined => {
  const chartElement = child(chartSpace, "c:chart")
  const plotArea = child(chartElement, "c:plotArea")
  if (plotArea === undefined) return undefined
  const plots = Arr.flatMap(elements(plotArea), (plot) => {
    const type = plotTypeOf(plot)
    return type === undefined ? [] : [{ plot, type, axes: Arr.map(childrenNamed(plot, "c:axId"), valueOf) }]
  })
  const axesById = new Map(
    Arr.flatMap(
      elements(plotArea),
      (axis) =>
        axis.name === "c:catAx" || axis.name === "c:valAx" || axis.name === "c:dateAx"
          ? [[valueOf(child(axis, "c:axId")), axis] as const]
          : []
    )
  )
  // The primary plot is the first whose value axis is not on the right or along the top, or, when the
  // file does not say where, does not cross at the far end
  const main = Arr.findFirst(plots, (plot) => {
    const axis = axesById.get(plot.axes[1])
    const position = valueOf(child(axis, "c:axPos"))
    return position === undefined ? valueOf(child(axis, "c:crosses")) !== "max" : position !== "r" && position !== "t"
  }).pipe(Option.getOrElse(() => plots[0]))
  if (main === undefined) return undefined
  const type = main.type
  const primaryValue = main.axes[1]
  // Labels set for the whole plot apply to series that have none
  const readPlotLabels = readLabels(child(main.plot, "c:dLbls"))
  const plotLabels = readPlotLabels === "off" ? undefined : readPlotLabels
  let categories: DataRead | undefined
  const series: Array<readonly [number, Chart.Series]> = []
  let secondaryValue: string | undefined
  // Plots the model cannot draw with the primary one, such as a line over horizontal bars, are left out
  const kept = Arr.filter(
    plots,
    (plot) =>
      plot === main || plot.type === type || (Arr.contains(comboTypes, plot.type) && Arr.contains(comboTypes, type))
  )
  for (const { plot, type: plotType, axes } of [main, ...Arr.filter(kept, (p) => p !== main)]) {
    const secondary = Arr.contains(secondaryTypes, type) && axes[1] !== undefined && axes[1] !== primaryValue
    if (secondary) secondaryValue = axes[1]
    const comboType = plotType === type ? undefined : plotType as "column" | "line" | "area"
    // Labels another plot sets for all its series become theirs
    const ownPlotLabels = plot === main.plot ? undefined : readLabels(child(plot, "c:dLbls"))
    for (const ser of childrenNamed(plot, "c:ser")) {
      const read = readSeries(ser, plotType, flag(child(plot, "c:marker")) !== false, plotLabels, resolve)
      categories ??= read.categories
      const order = numberOf(child(ser, "c:order")) ?? series.length
      const inherited = read.series.dataLabels !== undefined || ownPlotLabels === undefined
        ? undefined
        : ownPlotLabels === "off"
        ? (plotLabels === undefined ? undefined : {})
        : plotLabels !== undefined && sameLabels(ownPlotLabels, plotLabels)
        ? undefined
        : ownPlotLabels
      series.push([order, {
        ...read.series,
        ...(inherited === undefined ? {} : { dataLabels: inherited }),
        ...(comboType === undefined ? {} : { type: comboType }),
        ...(secondary ? { secondary: true } : {})
      }])
    }
  }
  const ordered = Arr.map(
    Arr.sort(series, Order.mapInput(Num.Order, ([order]: readonly [number, Chart.Series]) => order)),
    ([, s]) => s
  )
  const isPie = type === "pie" || type === "doughnut"
  const grouping = valueOf(child(main.plot, "c:grouping"))
  const stacking = grouping === "stacked" ? "normal" : grouping === "percentStacked" ? "percent" : undefined
  const legendElement = child(chartElement, "c:legend")
  const legendPos = valueOf(child(legendElement, "c:legendPos")) ?? "r"
  const legend = legendElement === undefined
    ? "none"
    : legendPos === "t"
    ? "top"
    : legendPos === "l"
    ? "left"
    : legendPos === "b"
    ? "bottom"
    : "right"
  const blanks = valueOf(child(chartElement, "c:dispBlanksAs"))
  const text = textStyleOf(child(chartSpace, "c:txPr"))
  // An automatic title shows the name of a chart's only series
  const title = withoutStyle(
    readTitle(
      child(chartElement, "c:title"),
      resolve,
      ordered.length === 1 ? ordered[0]!.name : "Chart Title"
    ),
    text
  )
  const categoryAxisElement = axesById.get(main.axes[0])
  const valueAxisElement = axesById.get(main.axes[1])
  const categoryAxis = isPie
    ? undefined
    : axisWithoutStyle(readAxis(categoryAxisElement, resolve, { gridlines: false, linked: true }), text)
  const valueAxis = isPie
    ? undefined
    : axisWithoutStyle(readAxis(valueAxisElement, resolve, { gridlines: true, linked: true }), text)
  const secondaryAxis = secondaryValue === undefined
    ? undefined
    : axisWithoutStyle(readAxis(axesById.get(secondaryValue), resolve, { gridlines: false, linked: true }), text)
  const gapWidth = numberOf(child(main.plot, "c:gapWidth"))
  const overlap = numberOf(child(main.plot, "c:overlap"))
  const holeSize = numberOf(child(main.plot, "c:holeSize"))
  const firstSliceAngle = numberOf(child(main.plot, "c:firstSliceAng"))
  const categoryValues = categories === undefined
    ? undefined
    : categories.numeric
    ? Arr.map(toNumbers(categories.values), (n) => n ?? "")
    : Arr.map(categories.values, (value) => value === undefined || value === null ? "" : value)
  const count = Arr.reduce(ordered, 0, (max, s) => Math.max(max, s.values.length))
  return {
    type,
    ...(type === "scatter"
      ? {}
      : {
        categories: categoryValues ??
          Arr.makeBy(count, Num.increment)
      }),
    series: type === "scatter" ? ordered : Arr.map(ordered, (s) => padValues(s, categoryValues?.length ?? count)),
    ...(title === undefined ? {} : { title }),
    ...(stacking === undefined || !Arr.contains(["column", "bar", "line", "area"], type) ? {} : { stacking }),
    ...(legend === "bottom" ? {} : { legend }),
    ...(plotLabels === undefined ? {} : { dataLabels: plotLabels }),
    ...(categoryAxis === undefined ? {} : { categoryAxis }),
    ...(valueAxis === undefined ? {} : { valueAxis }),
    ...(secondaryAxis === undefined ? {} : { secondaryAxis }),
    ...(blanks === "zero" ? { blanks: "zero" as const } : blanks === "span" ? { blanks: "span" as const } : {}),
    ...(gapWidth === undefined || gapWidth === 150 || (type !== "column" && type !== "bar") ? {} : { gapWidth }),
    ...(overlap === undefined || stacking !== undefined || overlap === 0 || (type !== "column" && type !== "bar")
      ? {}
      : { overlap }),
    ...(holeSize === undefined || type !== "doughnut" || holeSize === 50 ? {} : { holeSize }),
    ...(firstSliceAngle === undefined || !isPie || firstSliceAngle === 0 ? {} : { firstSliceAngle }),
    ...(text === undefined ? {} : { text })
  }
}

/** Drops the parts of a style that only repeat the chart's text style, which the writer copies into titles and axes. */
const styleWithout = (style: Chart.TextStyle, base: Chart.TextStyle | undefined): Chart.TextStyle =>
  base === undefined ? style : Rec.filter(
    style as Readonly<Record<string, unknown>>,
    (value, key) => (base as Readonly<Record<string, unknown>>)[key] !== value
  ) as Chart.TextStyle

const withoutStyle = (
  title: string | Chart.Title | undefined,
  base: Chart.TextStyle | undefined
): string | Chart.Title | undefined => {
  if (title === undefined || typeof title === "string") return title
  const { text, ...style } = title
  const rest = styleWithout(style, base)
  return isEmpty(rest) ? text : { text, ...rest }
}

const axisWithoutStyle = (axis: Chart.Axis | undefined, base: Chart.TextStyle | undefined): Chart.Axis | undefined => {
  if (axis === undefined || base === undefined) return axis
  const { text, title, ...rest } = axis
  const labels = text === undefined ? undefined : styleWithout(text, base)
  const titled = withoutStyle(title, base)
  const read: Chart.Axis = {
    ...rest,
    ...(titled === undefined ? {} : { title: titled }),
    ...(labels === undefined || isEmpty(labels) ? {} : { text: labels })
  }
  return isEmpty(read) ? undefined : read
}

/** Series of a file can have fewer points than there are categories. */
const padValues = (series: Chart.Series, count: number): Chart.Series =>
  series.values.length >= count
    ? series.values.length === count ? series : { ...series, values: series.values.slice(0, count) }
    : { ...series, values: [...series.values, ...Arr.makeBy(count - series.values.length, () => null)] }
