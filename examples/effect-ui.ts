import { NodeRuntime, NodeServices } from "@effect/platform-node"
import { Pptx } from "@jpowersdev/effect-office"
import { Effect, FileSystem } from "effect"

const draft = Pptx.empty.pipe(
  Pptx.append([
    Pptx.slide("Title Slide", { title: "effect/ui", body: ["A short talk for {{audience}}"] }),
    Pptx.slide("Title and Content", {
      title: "A component is a value",
      body: [
        "Schemas for its props, model, messages and events",
        ["init, update and view are ", Pptx.text("pure functions", { bold: true, color: "2E7D32" })],
        "Side effects are Commands, and update returns them as data"
      ],
      shapes: [
        Pptx.textBox({ x: 7, y: 5.5, width: 5.5, height: 1 }, [
          Pptx.text("No dependency arrays were harmed", { italic: true, size: 14 })
        ])
      ]
    }),
    Pptx.slide("Title and Content", {
      title: "The renderer has never met your browser",
      body: [
        "It only talks to a Host",
        "Switching target is a Layer swap",
        "Somebody is going to try Qt"
      ]
    }),
    Pptx.slide("Title Only", { title: "TODO: funny cat slide" })
  ])
)

const program = Effect.gen(function*() {
  const fs = yield* FileSystem.FileSystem
  const bytes = yield* Pptx.encode(draft)

  // The night before the talk
  const received = yield* Pptx.decode(bytes)
  const deck = received.pipe(
    Pptx.replaceText("{{audience}}", "people recovering from useEffect"),
    Pptx.flatMap((slide) =>
      slide.title === "TODO: funny cat slide"
        ? [Pptx.slide("Title and Content", { title: "Questions?", body: ["Effect<Answer, NoIdea, Coffee>"] })]
        : [slide]
    )
  )
  const edited = yield* Pptx.encode(deck)
  yield* fs.writeFile(`${import.meta.dirname}/effect-ui.pptx`, edited)
})

program.pipe(Effect.provide(NodeServices.layer), NodeRuntime.runMain)
