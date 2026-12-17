import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Pdf } from "@jpowersdev/effect-office"
import { Array as Arr, Effect, FileSystem } from "effect"

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const mark = yield* fs.readFile(`${import.meta.dirname}/effect-mark.png`)

  const draft = Pdf.empty.pipe(
    Pdf.setMetadata({ title: "Effect 4.2 Quick Reference", author: "effect-office" }),
    Pdf.append([
      Pdf.page([
        Pdf.image(mark, { width: 28, spaceAfter: 8 }),
        Pdf.title("Effect 4.2 Quick Reference"),
        Pdf.paragraph("Core primitives, combinators, and encoding modules on one page.", {
          italic: true,
          color: "475569",
          spaceAfter: 10
        }),
        Pdf.rule({ color: "CBD5E1", spaceAfter: 12 }),
        Pdf.heading(1, "Common combinators"),
        Pdf.table([
          ["Combinator", "What it does"],
          ["Effect.gen", "Write sequential effects with yield*"],
          ["Effect.retry", "Re-run on typed failures using a Schedule"],
          ["Effect.timeout", "Interrupt if work runs past a Duration"],
          ["Effect.provide", "Supply service implementations via Layer"],
          ["Effect.acquireRelease", "Guarantee cleanup when a Scope closes"]
        ], {
          header: true,
          headerFill: "0F172A",
          headerColor: "FFFFFF",
          stripeFill: "F8FAFC",
          widths: [160, 344]
        }),
        Pdf.heading(1, "Composing a resilient call"),
        Pdf.paragraph(
          Arr.join([
            "const fetchUser = (id: string) =>",
            "  Database.findUser(id).pipe(",
            "    Effect.retry({ times: 3 }),",
            "    Effect.timeout(\"2 seconds\"),",
            "    Effect.withSpan(\"users.fetch\")",
            "  )"
          ], "\n"),
          { font: "mono", size: 9, fill: "F8FAFC", leftBorder: "0F766E", spaceAfter: 12 }
        ),
        Pdf.heading(1, "Built-in effect/encoding modules"),
        Pdf.bullets([
          "Csv, Json5, Jsonc, Ndjson, Toml, Yaml, Ini, and Xml",
          "Zip and Tar streaming archive codecs",
          "Base64, Base64Url, Hex, Sse, and SchemaBinary"
        ])
      ]),
      Pdf.page([Pdf.title("Draft scratch page")])
    ])
  )

  // Round-trip edit: decode the generated PDF and strip the draft second page
  const bytes = yield* Pdf.encode(draft)
  const reopened = yield* Pdf.decode(bytes)
  const finalDoc = reopened.pipe(
    Pdf.flatMap((page) => page.index === 1 ? [] : [page])
  )
  const edited = yield* Pdf.encode(finalDoc)
  yield* fs.writeFile(`${import.meta.dirname}/cheatsheet.pdf`, edited)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
