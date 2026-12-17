import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Pptx } from "@jpowersdev/effect-office"
import { Effect, FileSystem } from "effect"

const template = Pptx.empty.pipe(
  Pptx.append([
    Pptx.slide("Title Slide", { title: "Quarterly review", body: ["Prepared for {{customer}}"] }),
    Pptx.slide("Title and Content", {
      title: "Highlights",
      body: [
        ["Revenue grew ", Pptx.text("12%", { bold: true, color: "2E7D32" })],
        "Two new regions launched"
      ],
      shapes: [
        Pptx.textBox({ x: 8, y: 5.5, width: 4, height: 1 }, [Pptx.text("Unaudited", { italic: true, size: 14 })])
      ]
    }),
    Pptx.slide("Title Only", { title: "Scratch" })
  ])
)

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const bytes = yield* Pptx.encode(template)

  const received = yield* Pptx.decode(bytes)
  const deck = received.pipe(
    Pptx.replaceText("{{customer}}", "Acme & Sons"),
    Pptx.flatMap((node) =>
      node.title === "Scratch"
        ? []
        : node.title === "Highlights"
        ? [node, Pptx.slide("Title and Content", { title: "Next steps", body: ["Hire two engineers"] })]
        : [node]
    )
  )
  const edited = yield* Pptx.encode(deck)
  yield* fs.makeDirectory("out", { recursive: true })
  yield* fs.writeFile("out/review.pptx", edited)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
