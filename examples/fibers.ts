import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Xlsx } from "@jpowersdev/effect-office"
import { Array as Arr, Console, DateTime, Effect, FileSystem, Schema } from "effect"

const ServiceMetrics = Schema.Struct({
  Service: Schema.String,
  Migrated: Schema.DateTimeUtc,
  Forked: Schema.Finite,
  Interrupted: Schema.Finite,
  Leaked: Schema.Finite,
  "P99 (ms)": Schema.Finite
})

const header = (align: "left" | "center" | "right" = "left"): Xlsx.CellStyle => ({
  bold: true,
  color: "FFFFFF",
  fill: "0F172A",
  align,
  border: { bottom: "334155" }
})

const rowStyle = (row: number, overrides: Xlsx.CellStyle = {}): Xlsx.CellStyle => ({
  fill: row % 2 === 1 ? "F8FAFC" : undefined,
  border: { bottom: "E2E8F0" },
  ...overrides
})

const totalStyle = (overrides: Xlsx.CellStyle = {}): Xlsx.CellStyle => ({
  bold: true,
  color: "0F172A",
  fill: "F1F5F9",
  border: { top: "0F172A", bottom: "0F172A" },
  ...overrides
})

const services = [
  {
    Service: "api-gateway",
    Migrated: DateTime.makeUnsafe("2026-01-14"),
    Forked: 412_850,
    Interrupted: 6_410,
    Leaked: 0,
    "P99 (ms)": 14.2
  },
  {
    Service: "checkout-worker",
    Migrated: DateTime.makeUnsafe("2026-02-09"),
    Forked: 89_340,
    Interrupted: 412,
    Leaked: 0,
    "P99 (ms)": 42.8
  },
  {
    Service: "search-indexer",
    Migrated: DateTime.makeUnsafe("2026-03-22"),
    Forked: 264_910,
    Interrupted: 118_720,
    Leaked: 0,
    "P99 (ms)": 28.5
  },
  {
    Service: "webhook-fanout",
    Migrated: DateTime.makeUnsafe("2026-05-04"),
    Forked: 531_200,
    Interrupted: 9_845,
    Leaked: 0,
    "P99 (ms)": 63.1
  },
  {
    Service: "report-renderer",
    Migrated: DateTime.makeUnsafe("2026-07-19"),
    Forked: 18_640,
    Interrupted: 230,
    Leaked: 0,
    "P99 (ms)": 118.4
  },
  {
    Service: "nightly-reconcile",
    Migrated: DateTime.makeUnsafe("2026-09-01"),
    Forked: 1_240,
    Interrupted: 12,
    Leaked: 0,
    "P99 (ms)": 84.0
  }
] as const

const migrations = [
  ["try / catch (err: any)", "Effect.catchTag", 84, 19],
  ["Hand-rolled retry loops", "Schedule.exponential", 14, 7],
  ["AbortController plumbing", "Structured interruption", 31, 11],
  ["vi.mock(global.fetch)", "Layer.succeed", 52, 6],
  ["Manual finally cleanup", "Effect.acquireRelease", 23, 9],
  ["Unhandled rejections", "Typed E channel", 47, 14]
] as const

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem

  let workbook = yield* Xlsx.empty.pipe(
    Xlsx.addSheet("Fibers", [
      [
        Xlsx.styled("Service", header("left")),
        Xlsx.styled("Migrated", header("center")),
        Xlsx.styled("Forked", header("right")),
        Xlsx.styled("Interrupted", header("right")),
        Xlsx.styled("Leaked", header("center")),
        Xlsx.styled("P99 (ms)", header("right")),
        Xlsx.styled("Cancel %", header("right"))
      ]
    ]),
    Xlsx.appendRecords("Fibers", ServiceMetrics, services)
  )

  const rowCells: Record<string, Xlsx.Input> = {}
  for (const [index, entry] of services.entries()) {
    const row = index + 2
    rowCells[`A${row}`] = Xlsx.styled(entry.Service, rowStyle(row, { bold: true, color: "0F172A" }))
    rowCells[`B${row}`] = Xlsx.styled(entry.Migrated, rowStyle(row, { align: "center", format: "yyyy-mm-dd" }))
    rowCells[`C${row}`] = Xlsx.styled(entry.Forked, rowStyle(row, { align: "right", format: "#,##0" }))
    rowCells[`D${row}`] = Xlsx.styled(entry.Interrupted, rowStyle(row, { align: "right", format: "#,##0" }))
    rowCells[`E${row}`] = Xlsx.styled(
      entry.Leaked,
      rowStyle(row, { align: "center", bold: true, color: "166534", fill: "DCFCE7", format: "#,##0" })
    )
    rowCells[`F${row}`] = Xlsx.styled(entry["P99 (ms)"], rowStyle(row, { align: "right", format: "#,##0.0" }))
    rowCells[`G${row}`] = Xlsx.styled(
      Xlsx.formula(`D${row}/C${row}`),
      rowStyle(row, { align: "right", color: "475569", format: "0.0%" })
    )
  }

  workbook = workbook.pipe(
    Xlsx.setMetadata({ title: "Effect Fiber Metrics", author: "Effect Team" }),
    Xlsx.setCells("Fibers", {
      ...rowCells,
      A8: Xlsx.styled("Total / Avg", totalStyle({ align: "left" })),
      B8: Xlsx.styled("6 services", totalStyle({ align: "center", italic: true, bold: false, color: "475569" })),
      C8: Xlsx.styled(Xlsx.formula("SUM(C2:C7)"), totalStyle({ align: "right", format: "#,##0" })),
      D8: Xlsx.styled(Xlsx.formula("SUM(D2:D7)"), totalStyle({ align: "right", format: "#,##0" })),
      E8: Xlsx.styled(Xlsx.formula("SUM(E2:E7)"), totalStyle({ align: "center", color: "166534", format: "#,##0" })),
      F8: Xlsx.styled(Xlsx.formula("AVERAGE(F2:F7)"), totalStyle({ align: "right", format: "#,##0.0" })),
      G8: Xlsx.styled(Xlsx.formula("D8/C8"), totalStyle({ align: "right", format: "0.0%" }))
    }),
    Xlsx.setColumns("Fibers", { A: 22, B: 14, C: 14, D: 14, E: 11, F: 12, G: 12 }),
    Xlsx.freezePanes("Fibers", { rows: 1 }),
    Xlsx.setAutoFilter("Fibers", "A1:G7"),
    Xlsx.addConditionalFormat("Fibers", { range: "F2:F7", type: "dataBar", color: "0F766E" }),
    Xlsx.addDataValidation("Fibers", { range: "E2:E7", type: "whole", operator: "equal", min: 0 }),
    Xlsx.setComment("Fibers", "E8", "Zero leaked fibers across all six production services.", "Effect Team"),
    Xlsx.setPrintSetup("Fibers", { orientation: "landscape", fitToWidth: 1, fitToHeight: 0 }),
    Xlsx.addSheet("Migration", [
      [
        Xlsx.styled("Pattern Retired", header("left")),
        Xlsx.styled("Effect Replacement", header("left")),
        Xlsx.styled("Files", header("right")),
        Xlsx.styled("Bugs Closed", header("right"))
      ],
      ...Arr.map(migrations, ([retired, replacement, files, bugs], index) => {
        const row = index + 2
        return [
          Xlsx.styled(retired, rowStyle(row, { color: "1E293B" })),
          Xlsx.styled(replacement, rowStyle(row, { bold: true, color: "0F766E" })),
          Xlsx.styled(files, rowStyle(row, { align: "right", format: "#,##0" })),
          Xlsx.styled(bugs, rowStyle(row, { align: "right", format: "#,##0" }))
        ]
      }),
      [
        Xlsx.styled("Total", totalStyle({ align: "left" })),
        Xlsx.styled("", totalStyle()),
        Xlsx.styled(Xlsx.formula("SUM(C2:C7)"), totalStyle({ align: "right", format: "#,##0" })),
        Xlsx.styled(Xlsx.formula("SUM(D2:D7)"), totalStyle({ align: "right", format: "#,##0" }))
      ]
    ]),
    Xlsx.setColumns("Migration", { A: 28, B: 26, C: 11, D: 14 }),
    Xlsx.freezePanes("Migration", { rows: 1 })
  )

  const bytes = yield* Xlsx.encode(workbook)
  yield* fs.writeFile(`${import.meta.dirname}/fibers.xlsx`, bytes)

  const broken = workbook.pipe(Xlsx.setCells("Fibers", { C3: "loads" }))
  const error = yield* broken.pipe(Xlsx.records("Fibers", ServiceMetrics), Effect.flip)
  yield* Console.log(error.message)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
