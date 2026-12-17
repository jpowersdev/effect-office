import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Docx } from "@jpowersdev/effect-office"
import { Effect, FileSystem } from "effect"

const template = Docx.empty.pipe(
  Docx.setStyle("Normal", { font: "Arial", size: 10.5, spaceAfter: 8, lineHeight: 1.15 }),
  Docx.setStyle("heading 1", {
    basedOn: "Normal",
    next: "Normal",
    size: 16,
    color: "0F4761",
    spaceBefore: 16,
    spaceAfter: 4,
    keepWithNext: true,
    outlineLevel: 0
  }),
  Docx.setStyle("Table Text", { basedOn: "Normal", spaceBefore: 2, spaceAfter: 2 }),
  Docx.append([
    Docx.title("Quarterly report"),
    Docx.paragraph(["Prepared for ", Docx.text("{{customer}}", { bold: true }), " by the platform team."]),
    Docx.heading(1, "Highlights"),
    Docx.bullets([
      ["Revenue grew ", Docx.text("12%", { bold: true, color: "2E7D32" })],
      "Two new regions launched"
    ]),
    Docx.paragraph(["Skip to the ", Docx.link("next steps", "#next-steps"), "."]),
    Docx.heading(1, "Numbers"),
    Docx.table([
      ["Region", "Q3", "Q4"],
      ["North", "120", "134"],
      ["South", "98", "110"]
    ], {
      header: true,
      headerFill: "EAF0F6",
      widths: [200, 80, 80],
      border: { color: "BFBFBF", width: 0.5 },
      padding: { left: 5, right: 5 },
      cell: { style: "Table Text" }
    }),
    Docx.bookmark("next-steps", [
      Docx.heading(1, "Next steps"),
      Docx.numbered([
        "Hire two engineers",
        ["Open the west region, as ", Docx.link("planned", "https://example.com/plan")]
      ])
    ])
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
  yield* fs.writeFile(`${import.meta.dirname}/report.docx`, edited)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
