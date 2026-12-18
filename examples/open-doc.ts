import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Odt } from "@jpowersdev/effect-office"
import { Effect, FileSystem } from "effect"

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem

  const doc = Odt.empty.pipe(
    Odt.append([
      Odt.heading(1, "Effect Release Checklist — {{version}}"),
      Odt.paragraph("Immutable OpenDocument text built with effect-office."),
      Odt.bullets(["Run full typecheck and lint", "Verify generated examples", "Tag and publish"]),
      Odt.table([
        ["Format", "Module"],
        ["OpenDocument Text", "Odt"],
        ["OpenDocument Spreadsheet", "Ods"],
        ["OpenDocument Presentation", "Odp"]
      ])
    ]),
    Odt.replaceText("{{version}}", "0.1.0")
  )

  const bytes = yield* Odt.encode(doc)
  yield* fs.writeFile(`${import.meta.dirname}/open-doc.odt`, bytes)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
