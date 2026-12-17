import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Docx } from "@jpowersdev/effect-office"
import { Effect, FileSystem } from "effect"

const template = Docx.empty.pipe(
  Docx.append([
    Docx.title("Quarterly report"),
    Docx.paragraph(["Prepared for ", Docx.text("{{customer}}", { bold: true }), " by the platform team."]),
    Docx.heading(1, "Highlights"),
    Docx.bullets([
      ["Revenue grew ", Docx.text("12%", { bold: true, color: "2E7D32" })],
      "Two new regions launched"
    ]),
    Docx.heading(1, "Numbers"),
    Docx.table([
      ["Region", "Q3", "Q4"],
      ["North", "120", "134"],
      ["South", "98", "110"]
    ], { header: true }),
    Docx.heading(1, "Next steps"),
    Docx.numbered(["Hire two engineers", "Open the west region"])
  ])
)

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const bytes = yield* Docx.encode(template)

  // Open it again as if someone else had sent it
  const received = yield* Docx.decode(bytes)
  const report = received.pipe(
    Docx.replaceText("{{customer}}", "Acme & Sons"),
    Docx.flatMap((node) =>
      node.text === "Numbers" ? [node, Docx.paragraph("All figures are in thousands of dollars.")] : [node]
    )
  )
  const edited = yield* Docx.encode(report)
  yield* fs.makeDirectory("out", { recursive: true })
  yield* fs.writeFile("out/report.docx", edited)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
