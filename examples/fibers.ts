import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Xlsx } from "@jpowersdev/effect-office"
import { Console, DateTime, Effect, FileSystem, Schema } from "effect"

// Usage numbers from Fiber & Sons, a company that does not exist
const Usage = Schema.Struct({
  Team: Schema.String,
  Adopted: Schema.DateTimeUtc,
  Forked: Schema.Finite,
  Interrupted: Schema.Finite,
  Leaked: Schema.Finite
})

const count = { format: "#,##0" }
const total = { bold: true, format: "#,##0" }

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const workbook = yield* Xlsx.empty.pipe(
    Xlsx.addSheet("Fibers", []),
    Xlsx.appendRecords("Fibers", Usage, [
      { Team: "Checkout", Adopted: DateTime.makeUnsafe("2026-02-03"), Forked: 48210, Interrupted: 312, Leaked: 0 },
      { Team: "Search", Adopted: DateTime.makeUnsafe("2026-05-18"), Forked: 190455, Interrupted: 88021, Leaked: 0 },
      { Team: "Cron job", Adopted: DateTime.makeUnsafe("2026-11-30"), Forked: 1, Interrupted: 0, Leaked: 0 }
    ])
  )
  const bytes = yield* workbook.pipe(
    Xlsx.setCells("Fibers", {
      C2: Xlsx.styled(48210, count),
      C3: Xlsx.styled(190456, count), // Found one more
      D3: Xlsx.styled(88021, count),
      A5: Xlsx.styled("Total", { bold: true }),
      C5: Xlsx.styled(Xlsx.formula("SUM(C2:C4)"), total),
      D5: Xlsx.styled(Xlsx.formula("SUM(D2:D4)"), total),
      E5: Xlsx.styled(Xlsx.formula("SUM(E2:E4)"), total)
    }),
    Xlsx.addSheet("Incidents", [
      ["Cause", "Count"],
      ["Forgot the * in yield*", 41],
      ["Forgot to run the Effect", 17],
      ["Unhandled rejection", 0]
    ]),
    Xlsx.encode
  )
  yield* fs.writeFile(`${import.meta.dirname}/fibers.xlsx`, bytes)

  // Someone typed text into a number column
  const broken = workbook.pipe(Xlsx.setCells("Fibers", { C3: "loads" }))
  const error = yield* broken.pipe(Xlsx.records("Fibers", Usage), Effect.flip)
  yield* Console.log(error.message)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
