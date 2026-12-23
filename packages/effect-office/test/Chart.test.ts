import { assert, describe, it } from "@effect/vitest"
import * as Arr from "effect/Array"
import * as Effect from "effect/Effect"
import type * as Xml from "effect/encoding/Xml"
import type * as Chart from "../src/Chart.ts"
import { readChart } from "../src/internal/chartXml.ts"
import { child, descend, descendants, parse } from "../src/internal/xml.ts"
import { OfficeError } from "../src/OfficeError.ts"
import * as Opc from "../src/Opc.ts"
import * as Pptx from "../src/Pptx.ts"
import * as Xlsx from "../src/Xlsx.ts"

const months = ["Jan", "Feb", "Mar"]

const column: Chart.Chart = {
  type: "column",
  categories: months,
  series: [{ name: "Admissions", values: [12, 15, 9] }]
}

/** A one-slide presentation with a chart on it. */
const slideWith = (chart: Chart.Chart) =>
  Pptx.empty.pipe(
    Pptx.append([Pptx.slide("Blank", { shapes: [Pptx.chart(chart, { x: 1, y: 1, width: 8, height: 4.5 })] })])
  )

/** The charts on the first slide, once written and read again. */
const pptxRoundTrip = (chart: Chart.Chart) =>
  Pptx.encode(slideWith(chart)).pipe(
    Effect.flatMap(Pptx.decode),
    Effect.map((presentation) => Pptx.charts(presentation, Pptx.nodes(presentation)[0]!))
  )

const chartPart = (pkg: Opc.Package): Xml.Element => {
  const path = Arr.filter([...pkg.parts.keys()], (p) => /charts\/chart\d+\.xml$/.test(p))[0]!
  return Opc.getXml(pkg, path)!
}

const sheet = Xlsx.empty.pipe(Xlsx.addSheet("Census", []))

describe("Chart", () => {
  describe("round trips", () => {
    const charts: ReadonlyArray<readonly [string, Chart.Chart]> = [
      ["clustered columns with labels, point colors and axes", {
        type: "column",
        categories: months,
        series: [
          {
            name: "North",
            values: [12, 15, null],
            color: "1F4E79",
            pointColors: [undefined, "C00000"],
            dataLabels: { value: true, position: "outsideEnd", numberFormat: "0.0", size: 8 },
            numberFormat: "#,##0"
          },
          { name: "South", values: [8, 11, 14], line: { color: "000000", width: 1 } }
        ],
        title: { text: "Admissions", size: 16, bold: true },
        legend: "right",
        valueAxis: { title: "Patients", min: 0, max: 30, majorUnit: 5, numberFormat: "0" },
        categoryAxis: { title: "Month", labelRotation: -45, gridlines: true, line: { color: "333333", width: 1.5 } },
        gapWidth: 80,
        overlap: -10,
        blanks: "zero",
        text: { font: "Arial", size: 9 }
      }],
      ["stacked bars listed from the top", {
        type: "bar",
        categories: ["ICU", "Med/Surg"],
        stacking: "normal",
        series: [{ name: "Filled", values: [5, 7] }, { name: "Open", values: [2, 1] }],
        categoryAxis: { reverse: true },
        valueAxis: { gridlines: { color: "EEF1F5", width: 0.5, dash: "dot" }, line: false },
        legend: "top"
      }],
      ["percent stacked areas", {
        type: "area",
        categories: months,
        stacking: "percent",
        series: [{ name: "Day", values: [1, 2, 3] }, { name: "Night", values: [3, 2, 1] }],
        legend: "none"
      }],
      ["lines with markers, dashes, smoothing and gaps spanned", {
        type: "line",
        categories: [2024, 2025, 2026],
        series: [
          { name: "Actual", values: [10, null, 15], marker: { symbol: "circle", size: 7 }, color: "2E75B6" },
          { name: "Target", values: [11, 13, 15], line: { width: 1.5, dash: "dash" }, smooth: true }
        ],
        blanks: "span",
        valueAxis: { logBase: 10, visible: false }
      }],
      ["a pie with percent labels", {
        type: "pie",
        categories: ["Met", "Missed"],
        series: [{ name: "Goal", values: [80, 20], dataLabels: { percent: true, category: true, separator: "\n" } }],
        firstSliceAngle: 90
      }],
      ["a doughnut of two rings", {
        type: "doughnut",
        categories: ["Met", "Missed"],
        series: [{ name: "2025", values: [80, 20] }, { name: "2026", values: [70, 30] }],
        holeSize: 65,
        dataLabels: { value: true }
      }],
      ["a scatter with a joined series", {
        type: "scatter",
        series: [
          { name: "Points", x: [1, 2.5, 4], values: [2, 4, 3], marker: { symbol: "diamond" } },
          { name: "Fit", x: [0, 5], values: [1.5, 4.5], line: { dash: "dot" }, smooth: true }
        ],
        categoryAxis: { min: 0, max: 5 }
      }],
      ["reversed bars with bars on a secondary axis", {
        type: "bar",
        categories: months,
        series: [{ name: "Beds", values: [20, 24, 22] }, { name: "Rate", values: [0.8, 0.9, 0.85], secondary: true }],
        categoryAxis: { reverse: true }
      }],
      ["a series that turns off the chart's labels", {
        type: "column",
        categories: months,
        dataLabels: { value: true },
        series: [{ name: "A", values: [1, 2, 3] }, { name: "B", values: [3, 2, 1], dataLabels: {} }]
      }],
      ["columns with a line on a secondary axis", {
        type: "column",
        categories: months,
        series: [
          { name: "Revenue", values: [120, 135, 128], numberFormat: "$#,##0" },
          { name: "Margin", values: [0.21, 0.24, 0.19], type: "line", secondary: true, numberFormat: "0%" }
        ],
        secondaryAxis: { title: "Margin", max: 0.4 }
      }]
    ]

    it.effect.each(charts)("%s, in a presentation", ([, chart]) =>
      Effect.gen(function*() {
        const [read] = yield* pptxRoundTrip(chart)
        assert.deepStrictEqual(read?.chart, chart)
      }))

    it.effect.each(charts)("%s, in a workbook", ([, chart]) =>
      Effect.gen(function*() {
        const bytes = yield* Xlsx.encode(sheet.pipe(Xlsx.addChart("Census", chart, { address: "B2", data: "K1" })))
        const decoded = yield* Xlsx.decode(bytes)
        const [read] = Xlsx.charts(decoded, "Census")
        assert.deepStrictEqual(read?.chart, chart)
      }))
  })

  describe("Pptx", () => {
    it("gives a copied slide its own chart and workbook", () => {
      const presentation = slideWith(column)
      const node = Pptx.nodes(presentation)[0]!
      const copied = Pptx.flatMap(presentation, (slide) => [slide, slide])
      const [first, second] = Pptx.nodes(copied)
      const chartsOf = (slide: Pptx.Node) => Opc.related(copied.package, slide.path, "chart")
      const workbookOf = (chart: string) => Opc.related(copied.package, chart, "package")
      assert.notStrictEqual(chartsOf(first!)[0], chartsOf(second!)[0])
      assert.notStrictEqual(workbookOf(chartsOf(first!)[0]!)[0], workbookOf(chartsOf(second!)[0]!)[0])
      assert.deepStrictEqual(Pptx.charts(copied, second!)[0]?.chart, Pptx.charts(presentation, node)[0]?.chart)
    })

    it("places a chart where it is put, named, with its box", () => {
      const presentation = Pptx.empty.pipe(Pptx.append([
        Pptx.slide("Blank", { shapes: [Pptx.chart(column, { x: 1, y: 1.5, width: 8, height: 4, name: "Census" })] })
      ]))
      const [read] = Pptx.charts(presentation, Pptx.nodes(presentation)[0]!)
      assert.deepStrictEqual(
        { name: read?.name, x: read?.x, y: read?.y, width: read?.width, height: read?.height },
        { name: "Census", x: 1, y: 1.5, width: 8, height: 4 }
      )
    })

    it.effect("keeps the data in a workbook that opens to the same table", () =>
      Effect.gen(function*() {
        const chart: Chart.Chart = {
          ...column,
          series: [{ name: "Admissions", values: [12, null, 9], numberFormat: "0.0" }]
        }
        const bytes = yield* Pptx.encode(slideWith(chart))
        const pkg = yield* Opc.decode(bytes)
        const embedded = Arr.filter([...pkg.parts], ([path]) => path.startsWith("ppt/embeddings/"))
        assert.strictEqual(embedded.length, 1)
        const workbook = yield* Xlsx.decode(embedded[0]![1].bytes!)
        assert.deepStrictEqual(Xlsx.rows(workbook, "Sheet1"), [
          [null, "Admissions"],
          ["Jan", 12],
          ["Feb"],
          ["Mar", 9]
        ])
        assert.strictEqual(Xlsx.text(workbook, "Sheet1", "B2"), "12.0")
        const xml = yield* parse("chart", pkg.parts.get(Opc.related(pkg, "ppt/slides/slide1.xml", "chart")[0]!)!.bytes!)
        const values = descend(descendants(xml, "c:val")[0], "c:numRef", "c:f")
        assert.deepStrictEqual(values?.children, ["Sheet1!$B$2:$B$4"])
        assert.isDefined(child(xml, "c:externalData"))
      }))

    it("fills a layout placeholder with a chart, in the placeholder's box", () => {
      const presentation = Pptx.empty.pipe(
        Pptx.append([Pptx.slide("Title and Content", { placeholders: { "1": Pptx.placeholderChart(column) } })])
      )
      const [read] = Pptx.charts(presentation, Pptx.nodes(presentation)[0]!)
      const box = Pptx.layoutInfo(presentation).find((layout) => layout.name === "Title and Content")!
        .slots.find((slot) => slot.idx === 1)!.box!
      assert.deepStrictEqual({ x: read?.x, y: read?.y, width: read?.width, height: read?.height }, box)
    })

    it("refuses a chart in a placeholder for text", () =>
      assert.throws(
        () =>
          Pptx.empty.pipe(
            Pptx.append([Pptx.slide("Title Only", { placeholders: { title: Pptx.placeholderChart(column) } })])
          ),
        OfficeError,
        /cannot hold a chart/
      ))

    it("refuses a chart without a size", () =>
      assert.throws(
        () =>
          Pptx.empty.pipe(
            Pptx.append([Pptx.slide("Blank", { shapes: [Pptx.chart(column, { x: 1, y: 1, width: 0, height: 4 })] })])
          ),
        OfficeError,
        /width and height positive/
      ))
  })

  describe("Xlsx", () => {
    it("keeps the data in the chart alone without a place for it", () => {
      const workbook = Xlsx.addChart(sheet, "Census", column, { address: "B2" })
      const xml = chartPart(workbook.package)
      assert.isDefined(descend(descendants(xml, "c:val")[0], "c:numLit"))
      assert.deepStrictEqual(Xlsx.rows(workbook, "Census"), [])
      assert.deepStrictEqual(Xlsx.charts(workbook, "Census")[0]?.chart, column)
    })

    it("writes the data into cells, and draws the chart from them", () => {
      const workbook = Xlsx.addChart(sheet, "Census", column, { address: "B2", data: "H3" })
      assert.deepStrictEqual(Xlsx.rows(workbook, "Census").slice(2), [
        [null, null, null, null, null, null, null, null, "Admissions"],
        [null, null, null, null, null, null, null, "Jan", 12],
        [null, null, null, null, null, null, null, "Feb", 15],
        [null, null, null, null, null, null, null, "Mar", 9]
      ])
      const xml = chartPart(workbook.package)
      assert.deepStrictEqual(descend(descendants(xml, "c:cat")[0], "c:strRef", "c:f")?.children, ["Census!$H$4:$H$6"])
    })

    it("writes the data on another sheet, quoting its name", () => {
      const workbook = sheet.pipe(
        Xlsx.addSheet("Chart data", []),
        Xlsx.addChart("Census", column, { address: "B2", data: "'Chart data'!A1" })
      )
      assert.deepStrictEqual(Xlsx.rows(workbook, "Chart data")[1], ["Jan", 12])
      const xml = chartPart(workbook.package)
      assert.deepStrictEqual(
        descend(descendants(xml, "c:val")[0], "c:numRef", "c:f")?.children,
        ["'Chart data'!$B$2:$B$4"]
      )
    })

    it("writes the data over cells that already hold it", () => {
      const filled = Xlsx.addSheet(Xlsx.empty, "Census", [[null, "Admissions"], ["Jan", 12], ["Feb", 15], ["Mar", 9]])
      const workbook = Xlsx.addChart(filled, "Census", column, { address: "D2", data: "A1" })
      assert.deepStrictEqual(Xlsx.rows(workbook, "Census"), Xlsx.rows(filled, "Census"))
    })

    it("refuses to write the data over other cells", () =>
      assert.throws(
        () =>
          Xlsx.empty.pipe(
            Xlsx.addSheet("Census", [["Note"]]),
            Xlsx.addChart("Census", column, { address: "D2", data: "A1" })
          ),
        OfficeError,
        /would overwrite A1/
      ))

    it("gives a workbook without a theme one, so series take its colors", () => {
      const workbook = Xlsx.addChart(sheet, "Census", column, { address: "B2" })
      assert.strictEqual(Opc.related(workbook.package, workbook.main, "theme").length, 1)
      const twice = Xlsx.addChart(workbook, "Census", column, { address: "B20" })
      assert.strictEqual(Opc.related(twice.package, twice.main, "theme").length, 1)
    })

    it("anchors the chart at its cell with its size", () => {
      const workbook = Xlsx.addChart(sheet, "Census", column, { address: "C4", width: 400, height: 250, name: "Beds" })
      const drawing = Opc.getXml(
        workbook.package,
        Opc.related(workbook.package, "xl/worksheets/sheet1.xml", "drawing")[0]!
      )!
      const anchor = child(drawing, "xdr:oneCellAnchor")!
      assert.deepStrictEqual(child(anchor, "xdr:ext")?.attributes, { cx: "5080000", cy: "3175000" })
      assert.deepStrictEqual(Xlsx.charts(workbook, "Census").map(({ address, name }) => ({ address, name })), [
        { address: "C4", name: "Beds" }
      ])
    })

    it("reads the data from the cells of a chart that keeps no copy", () => {
      const workbook = Xlsx.addChart(sheet, "Census", column, { address: "B2", data: "H1" })
      const path = Opc.related(
        workbook.package,
        Opc.related(workbook.package, "xl/worksheets/sheet1.xml", "drawing")[0]!,
        "chart"
      )[0]!
      const strip = (node: Xml.Element): Xml.Element => ({
        ...node,
        children: Arr.flatMap(
          node.children,
          (c): ReadonlyArray<Xml.Element | string> =>
            typeof c === "string" ? [c] : c.name === "c:numCache" || c.name === "c:strCache" ? [] : [strip(c)]
        )
      })
      const stripped = Xlsx.asWorkbook({
        ...workbook,
        package: Opc.setXml(workbook.package, path, strip(Opc.getXml(workbook.package, path)!))
      })
      assert.deepStrictEqual(Xlsx.charts(stripped, "Census")[0]?.chart, column)
    })
  })

  it("keeps a reversed chart's secondary values on the right", () => {
    const workbook = Xlsx.addChart(
      sheet,
      "Census",
      {
        ...column,
        series: [...column.series, { name: "Rate", values: [0.1, 0.2, 0.3], type: "line", secondary: true }],
        categoryAxis: { reverse: true }
      },
      { address: "B2" }
    )
    const [, secondary] = descendants(chartPart(workbook.package), "c:valAx")
    assert.deepStrictEqual(
      [child(secondary, "c:axPos")?.attributes.val, child(secondary, "c:crosses")?.attributes.val],
      ["r", "autoZero"]
    )
  })

  it("writes whole numbers for gaps, overlaps and marker sizes", () => {
    const workbook = Xlsx.addChart(
      sheet,
      "Census",
      {
        type: "column",
        categories: months,
        gapWidth: 150.5,
        overlap: 10.25,
        series: [
          { name: "A", values: [1, 2, 3] },
          { name: "B", values: [1, 2, 3], type: "line", marker: { size: 5.5 } }
        ]
      },
      { address: "B2" }
    )
    const xml = chartPart(workbook.package)
    assert.deepStrictEqual(
      ["c:gapWidth", "c:overlap", "c:size"].map((name) => descendants(xml, name)[0]?.attributes.val),
      ["151", "10", "6"]
    )
  })

  it("refers each scatter series to its own points", () => {
    const workbook = Xlsx.addChart(
      sheet,
      "Census",
      { type: "scatter", series: [{ name: "A", x: [1, 2, 3], values: [1, 2, 3] }, { name: "B", x: [1], values: [4] }] },
      { address: "B2", data: "K5" }
    )
    const formulas = descendants(chartPart(workbook.package), "c:f").map((f) => f.children[0])
    assert.deepStrictEqual(formulas, [
      "Census!$L$5",
      "Census!$K$6:$K$8",
      "Census!$L$6:$L$8",
      "Census!$N$5",
      "Census!$M$6",
      "Census!$N$6"
    ])
  })

  describe("validation", () => {
    const cases: ReadonlyArray<readonly [string, Chart.Chart, RegExp]> = [
      ["no series", { type: "column", categories: months, series: [] }, /at least one series/],
      ["values that do not match the categories", {
        type: "column",
        categories: months,
        series: [{ name: "A", values: [1, 2] }]
      }, /2 values for 3 categories/],
      ["a value that is not finite", {
        type: "line",
        categories: months,
        series: [{ name: "A", values: [1, Number.NaN, 3] }]
      }, /not a finite number/],
      ["a pie of two series", {
        type: "pie",
        categories: months,
        series: [{ name: "A", values: [1, 2, 3] }, { name: "B", values: [1, 2, 3] }]
      }, /use a doughnut/],
      ["a scatter series without x", { type: "scatter", series: [{ name: "A", values: [1] }] }, /needs x values/],
      ["categories on a scatter", {
        type: "scatter",
        categories: ["a"],
        series: [{ name: "A", x: [1], values: [1] }]
      }, /not categories/],
      ["a label position the chart lacks", {
        type: "column",
        categories: months,
        stacking: "normal",
        series: [{ name: "A", values: [1, 2, 3], dataLabels: { value: true, position: "outsideEnd" } }]
      }, /stacked column series puts data labels at center, insideEnd, insideBase/],
      ["a label position on a doughnut", {
        type: "doughnut",
        categories: months,
        series: [{ name: "A", values: [1, 2, 3], dataLabels: { value: true, position: "center" } }]
      }, /no data label positions/],
      ["percent labels on columns", {
        type: "column",
        categories: months,
        dataLabels: { percent: true },
        series: [{ name: "A", values: [1, 2, 3] }]
      }, /Only pies and doughnuts/],
      ["a series drawn as another type in a bar chart", {
        type: "bar",
        categories: months,
        series: [{ name: "A", values: [1, 2, 3] }, { name: "B", values: [1, 2, 3], type: "line" }]
      }, /only series of a column, line or area chart/],
      ["every series on the secondary axis", {
        type: "line",
        categories: months,
        series: [{ name: "A", values: [1, 2, 3], secondary: true }]
      }, /primary value axis/],
      ["markers on a column series", {
        type: "column",
        categories: months,
        series: [{ name: "A", values: [1, 2, 3], marker: { symbol: "circle" } }]
      }, /only line and scatter series have markers/],
      ["a color that is not hex RGB", {
        type: "column",
        categories: months,
        series: [{ name: "A", values: [1, 2, 3], color: "red" }]
      }, /hex RGB/],
      ["a hole outside a doughnut", { ...column, holeSize: 50 }, /Only a doughnut/],
      ["axes on a pie", {
        type: "pie",
        categories: months,
        series: [{ name: "A", values: [1, 2, 3] }],
        valueAxis: { min: 0 }
      }, /has no axes/],
      ["an axis whose min is above its max", { ...column, valueAxis: { min: 5, max: 1 } }, /must be below its max/]
    ]
    it.each(cases)(
      "refuses %s",
      (_, chart, message) => assert.throws(() => Xlsx.addChart(sheet, "Census", chart, { address: "B2" }), message)
    )
  })

  describe("reading charts made elsewhere", () => {
    const c = (inner: string) =>
      parse(
        "chart",
        new TextEncoder().encode(
          `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ` +
            `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>${inner}</c:chart></c:chartSpace>`
        )
      )
    const pts = (values: ReadonlyArray<string>) =>
      `<c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join("")}`
    const ser = (name: string, values: ReadonlyArray<string>, extra = "") =>
      `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>${name}</c:v></c:tx>${extra}` +
      `<c:cat><c:strLit>${pts(["a", "b"])}</c:strLit></c:cat><c:val><c:numLit>${pts(values)}</c:numLit></c:val></c:ser>`
    const axes = `<c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx>` +
      `<c:valAx><c:axId val="2"/><c:crossAx val="1"/><c:crosses val="autoZero"/></c:valAx>`

    it.effect("reads a 3-D column chart as columns, and labels set for the plot", () =>
      Effect.gen(function*() {
        const xml = yield* c(
          `<c:plotArea><c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser("A", ["1", "2"])}` +
            `<c:dLbls><c:showVal/></c:dLbls><c:axId val="1"/><c:axId val="2"/></c:bar3DChart>${axes}</c:plotArea>`
        )
        const chart = readChart(xml)
        assert.strictEqual(chart?.type, "column")
        assert.deepStrictEqual(chart?.dataLabels, { value: true })
        assert.strictEqual(chart?.legend, "none")
      }))

    it.effect("takes the first level of labels of multi-level categories", () =>
      Effect.gen(function*() {
        const xml = yield* c(
          `<c:plotArea><c:lineChart><c:grouping val="standard"/><c:ser><c:idx val="0"/><c:order val="0"/>` +
            `<c:cat><c:multiLvlStrRef><c:f>S!$A$1:$B$2</c:f><c:multiLvlStrCache><c:ptCount val="2"/>` +
            `<c:lvl><c:pt idx="0"><c:v>Day</c:v></c:pt><c:pt idx="1"><c:v>Night</c:v></c:pt></c:lvl>` +
            `<c:lvl><c:pt idx="0"><c:v>ICU</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>` +
            `<c:val><c:numLit>${pts(["1", "2"])}</c:numLit></c:val></c:ser>` +
            `<c:axId val="1"/><c:axId val="2"/></c:lineChart>${axes}</c:plotArea>`
        )
        assert.deepStrictEqual(readChart(xml)?.categories, ["Day", "Night"])
      }))

    it.effect("finds the primary plot when the secondary one comes first", () =>
      Effect.gen(function*() {
        const xml = yield* c(
          `<c:plotArea><c:lineChart><c:grouping val="standard"/>${ser("Rate", ["0.1", "0.2"])}` +
            `<c:axId val="3"/><c:axId val="4"/></c:lineChart>` +
            `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser("Count", ["10", "20"])}` +
            `<c:axId val="1"/><c:axId val="2"/></c:barChart>${axes}` +
            `<c:catAx><c:axId val="3"/><c:delete val="1"/><c:crossAx val="4"/></c:catAx>` +
            `<c:valAx><c:axId val="4"/><c:crossAx val="3"/><c:crosses val="max"/></c:valAx></c:plotArea>`
        )
        const chart = readChart(xml)
        assert.strictEqual(chart?.type, "column")
        assert.deepStrictEqual(
          chart?.series.map((s) => [s.name, s.type, s.secondary]),
          [["Count", undefined, undefined], ["Rate", "line", true]]
        )
      }))

    it.effect("leaves out a chart of a kind the model has not", () =>
      Effect.gen(function*() {
        const xml = yield* c(
          `<c:plotArea><c:radarChart><c:radarStyle val="marker"/>${ser("A", ["1", "2"])}` +
            `<c:axId val="1"/><c:axId val="2"/></c:radarChart>${axes}</c:plotArea>`
        )
        assert.isUndefined(readChart(xml))
      }))

    it.effect("drops the empty points a scatter series is padded with", () =>
      Effect.gen(function*() {
        const xml = yield* c(
          `<c:plotArea><c:scatterChart><c:scatterStyle val="lineMarker"/><c:ser><c:idx val="0"/><c:order val="0"/>` +
            `<c:xVal><c:numLit><c:ptCount val="4"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt>` +
            `</c:numLit></c:xVal><c:yVal><c:numLit><c:ptCount val="4"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit>` +
            `</c:yVal></c:ser><c:axId val="1"/><c:axId val="2"/></c:scatterChart></c:plotArea>`
        )
        const [series] = readChart(xml)?.series ?? []
        assert.deepStrictEqual([series?.x, series?.values], [[1, 2], [5, null]])
      }))

    it.effect("leaves the label rotation that Excel leaves to itself unset", () =>
      Effect.gen(function*() {
        const xml = yield* c(
          `<c:plotArea><c:barChart><c:barDir val="col"/>${ser("A", ["1", "2"])}<c:axId val="1"/><c:axId val="2"/>` +
            `</c:barChart><c:catAx><c:axId val="1"/><c:txPr><a:bodyPr rot="-60000000" vert="horz"/></c:txPr>` +
            `<c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx></c:plotArea>`
        )
        assert.isUndefined(readChart(xml)?.categoryAxis)
      }))

    it.effect("leaves out a line plot over horizontal bars", () =>
      Effect.gen(function*() {
        const xml = yield* c(
          `<c:plotArea><c:barChart><c:barDir val="bar"/>${ser("Count", ["10", "20"])}` +
            `<c:axId val="1"/><c:axId val="2"/></c:barChart>` +
            `<c:lineChart>${ser("Rate", ["0.1", "0.2"])}<c:axId val="1"/><c:axId val="2"/></c:lineChart>${axes}` +
            `</c:plotArea>`
        )
        assert.deepStrictEqual(readChart(xml)?.series.map((s) => s.name), ["Count"])
      }))

    it.effect("reads a series' deleted labels as none, under labels for the plot", () =>
      Effect.gen(function*() {
        const xml = yield* c(
          `<c:plotArea><c:barChart><c:barDir val="col"/>${ser("A", ["1", "2"])}` +
            `${ser("B", ["1", "2"], `<c:dLbls><c:delete val="1"/></c:dLbls>`)}` +
            `<c:dLbls><c:showVal val="1"/></c:dLbls><c:axId val="1"/><c:axId val="2"/></c:barChart>${axes}</c:plotArea>`
        )
        assert.deepStrictEqual(readChart(xml)?.series.map((s) => s.dataLabels), [undefined, {}])
      }))

    it.effect("reads an automatic title as the only series' name", () =>
      Effect.gen(function*() {
        const xml = yield* c(
          `<c:title><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:pieChart>` +
            `${ser("Census", ["1", "2"])}</c:pieChart></c:plotArea>`
        )
        assert.strictEqual(readChart(xml)?.title, "Census")
      }))

    it.effect("reads a title linked to a cell as the cell's text", () =>
      Effect.gen(function*() {
        const xml = yield* c(
          `<c:title><c:tx><c:strRef><c:f>S!$A$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Beds</c:v>` +
            `</c:pt></c:strCache></c:strRef></c:tx></c:title><c:plotArea><c:pieChart>${ser("A", ["1", "2"])}` +
            `</c:pieChart></c:plotArea>`
        )
        assert.strictEqual(readChart(xml)?.title, "Beds")
      }))

    it.effect("reads bold written as true", () =>
      Effect.gen(function*() {
        const xml = yield* parse(
          "chart",
          new TextEncoder().encode(
            `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ` +
              `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:pieChart>` +
              `${ser("A", ["1", "2"])}</c:pieChart></c:plotArea></c:chart><c:txPr><a:bodyPr/><a:p><a:pPr>` +
              `<a:defRPr b="true"/></a:pPr></a:p></c:txPr></c:chartSpace>`
          )
        )
        assert.deepStrictEqual(readChart(xml)?.text, { bold: true })
      }))

    it.effect("reads a value-less smooth flag as on", () =>
      Effect.gen(function*() {
        const xml = yield* c(
          `<c:plotArea><c:lineChart><c:grouping val="standard"/>${
            ser("A", ["1", "2"]).replace("</c:ser>", "<c:smooth/></c:ser>")
          }<c:axId val="1"/><c:axId val="2"/></c:lineChart>${axes}</c:plotArea>`
        )
        assert.isTrue(readChart(xml)?.series[0]?.smooth)
      }))
  })

  it("keeps the values of a reversed category axis along the bottom", () => {
    const workbook = Xlsx.addChart(
      sheet,
      "Census",
      { type: "bar", categories: months, series: [{ name: "A", values: [1, 2, 3] }], categoryAxis: { reverse: true } },
      { address: "B2" }
    )
    const valueAxis = descendants(chartPart(workbook.package), "c:valAx")[0]
    assert.strictEqual(child(valueAxis, "c:crosses")?.attributes.val, "max")
  })

  it("shows a percent stack's axis in percent, and overlaps stacked bars fully", () => {
    const workbook = Xlsx.addChart(
      sheet,
      "Census",
      {
        type: "column",
        categories: months,
        stacking: "percent",
        overlap: -20,
        series: [{ name: "A", values: [1, 2, 3] }, { name: "B", values: [3, 2, 1] }]
      },
      { address: "B2" }
    )
    const xml = chartPart(workbook.package)
    assert.strictEqual(descend(descendants(xml, "c:valAx")[0], "c:numFmt")?.attributes.formatCode, "0%")
    assert.strictEqual(descend(descendants(xml, "c:barChart")[0], "c:overlap")?.attributes.val, "100")
  })

  it.effect("zips a package kept inside another", () =>
    Effect.gen(function*() {
      const inner = Xlsx.addSheet(Xlsx.empty, "Data", [["x"]])
      const [outer] = Opc.addPackage(Opc.empty, "", {
        prefix: "embeddings/book",
        extension: "xlsx",
        type: "package",
        contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        package: inner.package
      })
      const bytes = yield* Opc.encode(outer)
      const decoded = yield* Opc.decode(bytes)
      const book = yield* Xlsx.decode(decoded.parts.get("embeddings/book1.xlsx")!.bytes!)
      assert.deepStrictEqual(Xlsx.rows(book, "Data"), [["x"]])
    }))
})
