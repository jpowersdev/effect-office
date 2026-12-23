/**
 * Charts for slides and worksheets: one model that `Pptx` and `Xlsx` both write
 * and read back.
 *
 * **Details**
 *
 * A chart holds its own data: the category labels along one axis, and a series of
 * numbers for each line, set of bars or ring of slices. `Pptx` also writes the data
 * into a workbook kept inside the presentation, so PowerPoint's Edit Data opens it,
 * and `Xlsx.addChart` can write it into the worksheet's cells.
 *
 * Colors are hex RGB, such as `"4472C4"`, sizes are in points, and a series or
 * point without a color takes the next color of the file's theme.
 *
 * @stability experimental
 * @since 0.6.0
 */

/**
 * The kind of chart: vertical bars (`"column"`), horizontal bars (`"bar"`),
 * lines, filled areas, a pie, a doughnut, or points placed by two values
 * (`"scatter"`).
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type ChartType = "column" | "bar" | "line" | "area" | "pie" | "doughnut" | "scatter"

/**
 * How a line is drawn: solid, or with dots and dashes.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export type LineDash = "solid" | "dot" | "dash" | "dashDot" | "longDash" | "longDashDot" | "longDashDotDot"

/**
 * How text in a chart looks: `font` is the name of a typeface, `size` is in points,
 * and `color` is hex RGB.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface TextStyle {
  readonly font?: string | undefined
  readonly size?: number | undefined
  readonly color?: string | undefined
  readonly bold?: boolean | undefined
  readonly italic?: boolean | undefined
}

/**
 * A title over a chart or beside an axis, with the look of its text.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Title extends TextStyle {
  readonly text: string
}

/**
 * The stroke of a series (the line of a line or scatter series, or the border of
 * bars, areas and slices), of an axis, or of its gridlines.
 *
 * **Details**
 *
 * `width` is in points. `color` defaults to the series' color, or to light gray for an
 * axis and its gridlines.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Line {
  readonly color?: string | undefined
  readonly width?: number | undefined
  readonly dash?: LineDash | undefined
}

/**
 * The shape drawn at each point of a line or scatter series.
 *
 * **Details**
 *
 * `size` is from 2 to 72 points (default 5), and `color` defaults to the series'
 * color.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Marker {
  readonly symbol?: "circle" | "square" | "diamond" | "triangle" | "x" | "star" | "plus" | "dash" | "dot" | undefined
  readonly size?: number | undefined
  readonly color?: string | undefined
}

/**
 * The labels written at the data points: the value, the category, the series name,
 * and, for pies and doughnuts, the share of the whole.
 *
 * **Details**
 *
 * `numberFormat` is an Excel number format for the values, such as `"0.0%"`, and
 * defaults to the series' format. `separator` goes between the parts of a label
 * (default `", "`). Where a label sits depends on the chart:
 *
 * - column and bar charts: `"center"`, `"insideEnd"`, `"insideBase"`, and, when
 *   the bars are not stacked, `"outsideEnd"`
 * - line and scatter charts: `"center"`, `"left"`, `"right"`, `"above"`,
 *   `"below"`
 * - pies: `"center"`, `"insideEnd"`, `"outsideEnd"`, `"bestFit"`
 * - areas and doughnuts: no positions; the application places them
 *
 * **Gotchas**
 *
 * A position the chart does not have, or `percent` outside a pie or doughnut,
 * throws an `OfficeError`, because PowerPoint and Excel would refuse to open the
 * file.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface DataLabels extends TextStyle {
  readonly value?: boolean | undefined
  readonly category?: boolean | undefined
  readonly series?: boolean | undefined
  readonly percent?: boolean | undefined
  readonly numberFormat?: string | undefined
  readonly separator?: string | undefined
  readonly position?:
    | "center"
    | "insideEnd"
    | "insideBase"
    | "outsideEnd"
    | "bestFit"
    | "left"
    | "right"
    | "above"
    | "below"
    | undefined
}

/**
 * One axis of a chart.
 *
 * **Details**
 *
 * `min`, `max` and `majorUnit` fix the scale of a value axis, which the
 * application otherwise works out from the data; `logBase` makes it logarithmic.
 * `numberFormat` is an Excel number format for the labels, and `labelRotation`
 * turns them, in degrees. `gridlines` draws a line across the plot at each label
 * (default: on for a value axis, off for categories), and `line` draws the axis
 * itself (default: on); give either a `Line` to set how it looks. `reverse` runs the axis the
 * other way; reversing the categories of a bar chart lists them from the top, and
 * keeps the values along the bottom. `visible: false` hides the axis line and
 * labels but keeps the scale.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Axis {
  readonly title?: string | Title | undefined
  readonly numberFormat?: string | undefined
  readonly min?: number | undefined
  readonly max?: number | undefined
  readonly majorUnit?: number | undefined
  readonly logBase?: number | undefined
  readonly gridlines?: boolean | Line | undefined
  readonly line?: boolean | Line | undefined
  readonly reverse?: boolean | undefined
  readonly visible?: boolean | undefined
  readonly labelRotation?: number | undefined
  readonly text?: TextStyle | undefined
}

/**
 * One set of numbers in a chart, with its name and look.
 *
 * **Details**
 *
 * `values` has one number for each category; `null` is a missing value, drawn as
 * the chart's `blanks` say. A scatter series places its points with `x`, which has
 * one number for each value.
 *
 * `color` fills bars, areas and slices, and draws lines; `pointColors` colors
 * single bars or slices, with `undefined` for those that keep the series' color.
 * `numberFormat` is the Excel number format of the values, used by the value axis
 * and the labels unless they have their own.
 *
 * In a column, line or area chart a series can be drawn as another of those three
 * kinds with `type`. In those charts and bar charts, `secondary` measures a series
 * on a second value axis, on the right (along the top of a bar chart).
 *
 * A line series is drawn without markers unless it has a `marker`; a scatter
 * series is drawn as markers, joined by a line only when it has a `line`. `smooth`
 * curves the line through the points.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Series {
  readonly name: string
  readonly values: ReadonlyArray<number | null>
  readonly x?: ReadonlyArray<number | null> | undefined
  readonly type?: "column" | "line" | "area" | undefined
  readonly secondary?: boolean | undefined
  readonly color?: string | undefined
  readonly pointColors?: ReadonlyArray<string | undefined> | undefined
  readonly line?: Line | undefined
  readonly marker?: Marker | undefined
  readonly smooth?: boolean | undefined
  readonly dataLabels?: DataLabels | undefined
  readonly numberFormat?: string | undefined
}

/**
 * A chart: its kind, its data, and how it is labeled.
 *
 * **Details**
 *
 * `categories` label the points of every series, except in a scatter chart,
 * whose series place their points with `x`. `stacking` piles the series of a
 * column, bar, line or area chart on each other, as they are (`"normal"`) or as
 * shares of each category's total (`"percent"`); series drawn as another kind with
 * `Series.type` are not stacked.
 *
 * `legend` is where the series names are listed (default `"bottom"`), or
 * `"none"`. `dataLabels` labels the points of every series that has no labels of
 * its own. `categoryAxis` is the axis of the categories, or of `x` in a scatter
 * chart, `valueAxis` the axis of the values, and `secondaryAxis` the axis on the
 * right for `secondary` series. `blanks` draws a missing value as a gap (the
 * default), as zero, or, for lines, by joining the points on either side
 * (`"span"`).
 *
 * `gapWidth` is the space between groups of bars, as a percentage of a bar's width
 * (0 to 500, default 150), and `overlap` how much the bars of a group overlap (-100
 * to 100; stacked bars always overlap fully). `holeSize` is the hole of a doughnut,
 * as a percentage of its size (10 to 90, default 50), and `firstSliceAngle` turns
 * a pie or doughnut, in degrees clockwise from the top. `text` is the look of all
 * the chart's text.
 *
 * **Gotchas**
 *
 * Writing a chart throws an `OfficeError` when it has no series, a series has more
 * or fewer values than there are categories (or than its `x`), a number is not
 * finite, a pie has more than one series, or an option is given to a kind of chart
 * that does not have it.
 *
 * @stability experimental
 * @category models
 * @since 0.6.0
 */
export interface Chart {
  readonly type: ChartType
  readonly categories?: ReadonlyArray<string | number> | undefined
  readonly series: ReadonlyArray<Series>
  readonly title?: string | Title | undefined
  readonly stacking?: "normal" | "percent" | undefined
  readonly legend?: "top" | "bottom" | "left" | "right" | "none" | undefined
  readonly dataLabels?: DataLabels | undefined
  readonly categoryAxis?: Axis | undefined
  readonly valueAxis?: Axis | undefined
  readonly secondaryAxis?: Axis | undefined
  readonly blanks?: "gap" | "zero" | "span" | undefined
  readonly gapWidth?: number | undefined
  readonly overlap?: number | undefined
  readonly holeSize?: number | undefined
  readonly firstSliceAngle?: number | undefined
  readonly text?: TextStyle | undefined
}
