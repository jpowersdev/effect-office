import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Xlsx } from "@jpowersdev/effect-office"
import { Console, DateTime, Effect, FileSystem, Schema } from "effect"

const Sale = Schema.Struct({
  Region: Schema.String,
  Closed: Schema.DateTimeUtc,
  Amount: Schema.Finite
})

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const workbook = yield* Xlsx.empty.pipe(
    Xlsx.addSheet("Sales", []),
    Xlsx.appendRecords("Sales", Sale, [
      { Region: "North", Closed: DateTime.makeUnsafe("2026-10-02"), Amount: 1200 },
      { Region: "South", Closed: DateTime.makeUnsafe("2026-11-14"), Amount: 980.5 }
    ])
  )
  const bytes = yield* workbook.pipe(
    Xlsx.setCells("Sales", {
      C2: Xlsx.styled(1340, { format: "#,##0.00" }),
      B4: Xlsx.styled("Total", { bold: true }),
      C4: Xlsx.styled(Xlsx.formula("SUM(C2:C3)"), { bold: true, format: "#,##0.00" })
    }),
    Xlsx.addSheet("Targets", [["Region", "Target"], ["North", 1500], ["South", 1000]]),
    Xlsx.encode
  )
  yield* fs.makeDirectory("out", { recursive: true })
  yield* fs.writeFile("out/sales.xlsx", bytes)

  // Someone typed text into a number column
  const broken = workbook.pipe(Xlsx.setCells("Sales", { C3: "n/a" }))
  const error = yield* broken.pipe(Xlsx.records("Sales", Sale), Effect.flip)
  yield* Console.log(error.message)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
