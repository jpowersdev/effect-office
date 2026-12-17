import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Docx } from "@jpowersdev/effect-office"
import { Effect, FileSystem } from "effect"

const code = (source: string) => Docx.text(source, { style: "Code" })

const draft = Docx.empty.pipe(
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
  Docx.setStyle("Code", { type: "character", font: "Courier New", size: 9.5 }),
  Docx.append([
    Docx.title("Why Effect?"),
    Docx.paragraph(["By {{author}}, who only wanted to ", Docx.text("fetch a user", { italic: true }), "."]),
    Docx.heading(1, "It started with a Promise"),
    Docx.paragraph([
      "The function was called ",
      code("getUser"),
      " and it returned ",
      code("Promise<User>"),
      ". That was true on most days. Nobody wrote down what it did on the others."
    ]),
    Docx.heading(1, "What the types say"),
    Docx.table([
      ["Question", "Promise", "Effect"],
      ["What do I get?", code("User"), code("User")],
      ["How can it fail?", "Surprise!", code("UserNotFound")],
      ["What does it need?", "Read the imports", code("Database")],
      ["Has it started already?", "Yes, sorry", "Not until you say so"]
    ], {
      header: true,
      headerFill: "EAF0F6",
      widths: [150, 120, 150],
      border: { color: "BFBFBF", width: 0.5 },
      padding: { left: 5, right: 5 },
      cell: { style: "Table Text" }
    }),
    Docx.heading(1, "Then someone asked for retries"),
    Docx.paragraph("In the old code this was a new file, two flags and a meeting. Here it is two lines:"),
    Docx.paragraph(code("getUser(\"ada\").pipe(\n\tEffect.retry({ times: 3 }),\n\tEffect.timeout(\"1 second\")\n)")),
    Docx.paragraph(["Convinced? Skip to ", Docx.link("the side effects", "#side-effects"), "."]),
    Docx.bookmark("side-effects", [
      Docx.heading(1, "Known side effects"),
      Docx.numbered([
        ["You will type ", code("yield*"), " in places that are not generators."],
        "You will say “it’s just a value” at dinner.",
        [
          "You will write a Word document with it. The ",
          Docx.link("docs", "https://effect.website"),
          " are less strange."
        ]
      ])
    ])
  ])
)

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const bytes = yield* Docx.encode(draft)

  // Open it again as if an editor had sent it back
  const received = yield* Docx.decode(bytes)
  const post = received.pipe(
    Docx.replaceText("{{author}}", "Fiber & Sons"),
    Docx.flatMap((node) =>
      node.text === "What the types say"
        ? [node, Docx.paragraph("Both versions fetch the same user. Only one of them tells you about the rest.")]
        : [node]
    )
  )
  const edited = yield* Docx.encode(post)
  yield* fs.writeFile(`${import.meta.dirname}/why-effect.docx`, edited)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
