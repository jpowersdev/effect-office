import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Odt } from "@jpowersdev/effect-office"
import { Effect, FileSystem } from "effect"

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem

  const doc = Odt.empty.pipe(
    Odt.setMetadata({ title: "Effect Release Checklist", author: "Effect Team" }),
    Odt.setHeader("Effect Office {{version}}"),
    Odt.setFooter("OpenDocument 1.2 · Generated with effect-office"),
    Odt.append([
      Odt.heading(1, "Effect Release Checklist — {{version}}"),
      Odt.paragraph([
        "Immutable OpenDocument text built with ",
        Odt.link("effect-office", "https://jpowersdev.github.io/effect-office/"),
        ".",
        Odt.footnote("1", "Zero runtime dependencies outside effect.")
      ]),
      Odt.bullets([
        { text: "Run full typecheck, lint, and circular checks", items: ["pnpm check", "pnpm lint"] },
        "Verify generated examples",
        "Tag and publish via Changesets"
      ]),
      Odt.table([
        [Odt.cell("OpenDocument Modules", { colSpan: 2 })],
        ["Format", "Module"],
        ["OpenDocument Text", "Odt"],
        ["OpenDocument Spreadsheet", "Ods"],
        ["OpenDocument Presentation", "Odp"]
      ], { header: true })
    ]),
    Odt.replaceText("{{version}}", "0.2.0")
  )

  const bytes = yield* Odt.encode(doc)
  yield* fs.writeFile(`${import.meta.dirname}/open-doc.odt`, bytes)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
